#!/usr/bin/env python3
"""Desktop GUI for checking .docx / .odt church scripts (RCUV1 神版 only)."""

from __future__ import annotations

from collections import Counter
import os
from pathlib import Path
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, scrolledtext, ttk
from typing import Optional

from checker.cantonese import CantoneseChecker
from checker.models import DocumentReport
from checker.rcuv import RcuvClient
from script_check import process_file


OUTPUT_SUFFIX = "-chked"
BIBLE_VERSION = "RCUV1"
SUPPORTED_EXTS = {".docx", ".odt"}
DEFAULT_SUFFIX_CHOICES = ("-chked", "-approved", ".checked")
_KNOWN_OUTPUT_SUFFIXES = ("-chked", "-approved", ".checked")
_INVALID_SUFFIX_CHARS = set('<>:"/\\|?*')

_CATEGORY_LABELS = {
    "verse": "經文核對",
    "cantonese": "粵語用字",
    "punctuation": "全形標點",
}

_HELP_TEXT = """【一分鐘快速上手】
1. 加入講稿：按「加入檔案...」或「加入資料夾...」，可選取多份 Word（.docx）或 LibreOffice（.odt）講稿。
2. 確認檢查項目：系統固定使用《和合本修訂版》神版（RCUV1）核對經文，您可依需要開關經文、粵語、標點檢查及自動修訂。
3. 開始檢查：完成後不會覆蓋原檔，而是產生帶有「批註」與「追蹤修訂」的新檔（預設檔名為 原檔名-chked.docx / .odt）。

【如何處理「追蹤修訂」與「批註」？】
• 自動修正（追蹤修訂）：粵語常見錯別字及全形標點會直接套用修改，並以「追蹤修訂」記錄。
  - 在 Microsoft Word：於上方「校閱」分頁可逐項按「接受」或「拒絕」。
  - 在 LibreOffice Writer：於「編輯 → 追蹤修訂」可逐項接受或拒絕修改；若某處屬於書面語而不應改動，按「拒絕變更」即可一鍵還原。
• 批註（Comments）：經文差異、不確定引文對照及粵語修改原因會附在右側批註欄，審閱完畢後可刪除批註。

【常見選項說明】
• 經文「嚴謹模式」：
  - 關閉（預設，建議）：除了標出經文錯字，遇到未加引號或格式較自由的經文引用時，也會附上 RCUV1 原文方便人工核對。
  - 開啟：只在確定有誤或找不到出處時才加批註，畫面較精簡。
• 離線模式：不連線至香港聖經公會網站（rcuv.hkbs.org.hk），只使用本機先前已快取的經文。
• 輸出檔名後綴：決定新檔名結尾（預設 -chked，例如 講稿.docx 會儲存為 講稿-chked.docx）。"""


def normalize_output_suffix(raw: str) -> str:
    """Normalize an output filename suffix and reject invalid filename characters."""
    cleaned = raw.strip()
    if not cleaned:
        return OUTPUT_SUFFIX
    if any(ch in _INVALID_SUFFIX_CHARS for ch in cleaned):
        raise ValueError("輸出檔名後綴不可包含 < > : \" / \\ | ? * 等字元。")
    if not cleaned.startswith(("-", ".", "_")):
        return f"-{cleaned}"
    return cleaned


def resolve_output_path(
    input_path: Path,
    suffix: str = OUTPUT_SUFFIX,
    output_dir: Optional[Path] = None,
) -> Path:
    """Build output file path from input path, suffix, and optional target directory."""
    norm_suffix = normalize_output_suffix(suffix)
    target_dir = output_dir if output_dir is not None else input_path.parent
    return target_dir / f"{input_path.stem}{norm_suffix}{input_path.suffix}"


def _is_ignored_script_name(path: Path, extra_suffix: Optional[str] = None) -> bool:
    if path.name.startswith("~$") or path.name.startswith(".~lock."):
        return True
    suffixes = list(_KNOWN_OUTPUT_SUFFIXES)
    if extra_suffix:
        try:
            norm = normalize_output_suffix(extra_suffix)
            if norm not in suffixes:
                suffixes.append(norm)
        except ValueError:
            pass
    return any(path.stem.endswith(s) for s in suffixes)


def collect_scripts_from_folder(folder: Path, extra_suffix: Optional[str] = None) -> list[Path]:
    """Collect .docx and .odt script files in a folder, skipping temp/already-checked files."""
    files: list[Path] = []
    for child in sorted(folder.iterdir()):
        if (
            child.is_file()
            and child.suffix.lower() in SUPPORTED_EXTS
            and not _is_ignored_script_name(child, extra_suffix=extra_suffix)
        ):
            files.append(child)
    return files


def collect_docx_from_folder(folder: Path) -> list[Path]:
    """Backwards-compatible helper collecting .docx files in a folder."""
    return [p for p in collect_scripts_from_folder(folder) if p.suffix.lower() == ".docx"]


def _open_path(target: Path) -> None:
    if os.name == "nt":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def _enable_windows_hidpi() -> None:
    """Enable Per-Monitor / System DPI awareness on Windows so the GUI is crisp on HiDPI screens."""
    if os.name != "nt":
        return
    try:
        import ctypes

        try:
            user32 = ctypes.windll.user32
            user32.SetProcessDpiAwarenessContext.argtypes = [ctypes.c_void_p]
            if user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)):
                return
        except Exception:
            pass
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
            return
        except Exception:
            pass
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


class ScriptCheckerApp:
    """Tkinter GUI tailored for co-workers (.docx / .odt, fixed RCUV1 神版)."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("教會講稿檢查工具（《和合本修訂版》神版）")
        self.scale = 1.0
        if os.name == "nt":
            try:
                self.scale = max(1.0, root.winfo_fpixels("1i") / 96.0)
            except Exception:
                self.scale = 1.0
        self.root.geometry(f"{int(860 * self.scale)}x{int(740 * self.scale)}")
        self.root.minsize(int(720 * self.scale), int(600 * self.scale))

        self.selected_files: list[Path] = []
        self.output_map: dict[Path, Path] = {}
        self.last_output: Optional[Path] = None
        self._msg_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._running = False
        self._totals = Counter()
        self._files_done = 0

        # Check toggles (Bible version RCUV1 is intentionally fixed and not configurable)
        self.var_check_verses = tk.BooleanVar(value=True)
        self.var_strict_verse = tk.BooleanVar(value=False)
        self.var_offline = tk.BooleanVar(value=False)
        self.var_check_canto = tk.BooleanVar(value=True)
        self.var_fix_canto = tk.BooleanVar(value=True)
        self.var_check_punct = tk.BooleanVar(value=True)
        self.var_fix_punct = tk.BooleanVar(value=True)

        # Output settings
        self.var_suffix = tk.StringVar(value=OUTPUT_SUFFIX)
        self.var_suffix_preview = tk.StringVar()
        self.var_output_mode = tk.StringVar(value="same")
        self.var_output_dir = tk.StringVar(value="")
        self.var_author = tk.StringVar(value="Script Checker")

        # Status / summary labels
        self.var_files_count = tk.StringVar(value="尚未選擇檔案")
        self.var_status = tk.StringVar(value="就緒")
        self.var_summary = tk.StringVar(value="尚未開始檢查。請先加入 .docx 或 .odt 講稿。")

        self._configure_styles()
        self._build_ui()
        self._bind_traces()
        self._update_suffix_preview()
        self._sync_option_states()
        self.root.after(120, self._poll_queue)

    def _configure_styles(self) -> None:
        style = ttk.Style()
        if os.name == "nt":
            base_family = "Microsoft JhengHei UI"
        else:
            try:
                base_family = tkfont.nametofont("TkDefaultFont").actual("family")
            except tk.TclError:
                base_family = "sans-serif"
        self._base_font_family = base_family
        style.configure("Title.TLabel", font=(base_family, 12, "bold"))
        style.configure("Hint.TLabel", foreground="#555555", font=(base_family, 9))
        style.configure("SectionHint.TLabel", foreground="#1a4e8a", font=(base_family, 9, "bold"))
        style.configure("Summary.TLabel", foreground="#222222", font=(base_family, 9, "bold"))

    def _build_ui(self) -> None:
        pad = {"padx": 12, "pady": 5}

        # Top quick-guide header
        header = ttk.Frame(self.root, padding=(12, 10, 12, 2))
        header.pack(fill="x")
        header_top = ttk.Frame(header)
        header_top.pack(fill="x")
        ttk.Label(
            header_top,
            text="使用流程：① 加入講稿（.docx / .odt） → ② 設定檢查項目 → ③ 按「開始檢查」",
            style="Title.TLabel",
        ).pack(side="left")
        ttk.Button(
            header_top,
            text="使用說明 / 審閱教學",
            command=self._show_help_dialog,
        ).pack(side="right")
        ttk.Label(
            header,
            text="聖經版本固定為《和合本修訂版》神版（RCUV1）。檢查完成後會另存新檔，不會修改原本講稿。",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        # 1. File selection
        top_frame = ttk.LabelFrame(self.root, text="1. 選擇要檢查的講稿（支援 .docx / .odt）", padding=10)
        top_frame.pack(fill="x", **pad)

        btn_row = ttk.Frame(top_frame)
        btn_row.pack(fill="x")
        ttk.Button(btn_row, text="加入檔案...", command=self._choose_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="加入整個資料夾...", command=self._choose_folder).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="移除所選", command=self._remove_selected_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="清空清單", command=self._clear_files).pack(side="left")
        ttk.Label(btn_row, textvariable=self.var_files_count, style="SectionHint.TLabel").pack(side="right")

        list_wrap = ttk.Frame(top_frame)
        list_wrap.pack(fill="x", pady=(8, 2))
        self.file_listbox = tk.Listbox(
            list_wrap,
            height=4,
            selectmode="extended",
            activestyle="dotbox",
            font=("Microsoft JhengHei UI", 9) if os.name == "nt" else None,
        )
        list_scroll = ttk.Scrollbar(list_wrap, orient="vertical", command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=list_scroll.set)
        self.file_listbox.pack(side="left", fill="both", expand=True)
        list_scroll.pack(side="right", fill="y")
        self.file_listbox.bind("<Double-Button-1>", self._on_listbox_double_click)

        ttk.Label(
            top_frame,
            text="提示：可多次加入不同資料夾的講稿；檢查完成後，雙擊清單項目可直接開啟對應的輸出檔。",
            style="Hint.TLabel",
        ).pack(anchor="w")

        # 2. Check options & output settings
        opt_frame = ttk.LabelFrame(
            self.root,
            text="2. 檢查項目與輸出設定（經文固定使用《和合本修訂版》神版・RCUV1）",
            padding=10,
        )
        opt_frame.pack(fill="x", **pad)

        # Verse checks
        self.chk_verses = ttk.Checkbutton(
            opt_frame,
            text="核對《和合本修訂版》神版經文（自動比對引用經文與出處）",
            variable=self.var_check_verses,
            command=self._sync_option_states,
        )
        self.chk_verses.pack(anchor="w")

        verse_sub = ttk.Frame(opt_frame, padding=(24, 0, 0, 4))
        verse_sub.pack(fill="x")
        self.chk_strict = ttk.Checkbutton(
            verse_sub,
            text="嚴謹經文模式（抓不到引文時不額外附上標準經文對照）",
            variable=self.var_strict_verse,
        )
        self.chk_strict.pack(anchor="w")
        self.chk_offline = ttk.Checkbutton(
            verse_sub,
            text="離線模式（不連線查詢，僅使用本機先前已快取的經文）",
            variable=self.var_offline,
        )
        self.chk_offline.pack(anchor="w")

        # Cantonese checks
        self.chk_canto = ttk.Checkbutton(
            opt_frame,
            text="檢查香港粵語用字／錯別字（如：佢地→佢哋、既→嘅、左→咗）",
            variable=self.var_check_canto,
            command=self._sync_option_states,
        )
        self.chk_canto.pack(anchor="w")

        canto_sub = ttk.Frame(opt_frame, padding=(24, 0, 0, 4))
        canto_sub.pack(fill="x")
        self.chk_fix_canto = ttk.Checkbutton(
            canto_sub,
            text="以「追蹤修訂」自動改字，並保留批註方便在 Word／LibreOffice 逐項拒絕",
            variable=self.var_fix_canto,
        )
        self.chk_fix_canto.pack(anchor="w")

        # Punctuation checks
        self.chk_punct = ttk.Checkbutton(
            opt_frame,
            text="檢查中文全形標點（偵測中文句內半形逗號、句號、冒號、引號等）",
            variable=self.var_check_punct,
            command=self._sync_option_states,
        )
        self.chk_punct.pack(anchor="w")

        punct_sub = ttk.Frame(opt_frame, padding=(24, 0, 0, 4))
        punct_sub.pack(fill="x")
        self.chk_fix_punct = ttk.Checkbutton(
            punct_sub,
            text="以「追蹤修訂」自動將半形標點轉為全形（略過經文 3:16、時間與網址）",
            variable=self.var_fix_punct,
        )
        self.chk_fix_punct.pack(anchor="w")

        ttk.Separator(opt_frame, orient="horizontal").pack(fill="x", pady=6)

        # Output settings grid
        out_grid = ttk.Frame(opt_frame)
        out_grid.pack(fill="x")

        row_suffix = ttk.Frame(out_grid)
        row_suffix.pack(fill="x", pady=2)
        ttk.Label(row_suffix, text="輸出檔名後綴：").pack(side="left")
        self.cmb_suffix = ttk.Combobox(
            row_suffix,
            textvariable=self.var_suffix,
            values=DEFAULT_SUFFIX_CHOICES,
            width=12,
        )
        self.cmb_suffix.pack(side="left", padx=(0, 8))
        ttk.Label(row_suffix, textvariable=self.var_suffix_preview, style="Hint.TLabel").pack(side="left", padx=(0, 18))

        ttk.Label(row_suffix, text="批註／修訂顯示名稱：").pack(side="left")
        ttk.Entry(row_suffix, textvariable=self.var_author, width=18).pack(side="left")

        row_dir = ttk.Frame(out_grid)
        row_dir.pack(fill="x", pady=(4, 0))
        ttk.Label(row_dir, text="輸出位置：").pack(side="left")
        ttk.Radiobutton(
            row_dir,
            text="與原檔案同一資料夾（預設）",
            value="same",
            variable=self.var_output_mode,
            command=self._sync_option_states,
        ).pack(side="left", padx=(0, 10))
        ttk.Radiobutton(
            row_dir,
            text="指定資料夾：",
            value="custom",
            variable=self.var_output_mode,
            command=self._sync_option_states,
        ).pack(side="left")
        self.entry_output_dir = ttk.Entry(row_dir, textvariable=self.var_output_dir, width=28)
        self.entry_output_dir.pack(side="left", fill="x", expand=True, padx=(4, 6))
        self.btn_browse_output_dir = ttk.Button(
            row_dir,
            text="瀏覽...",
            command=self._choose_output_dir,
        )
        self.btn_browse_output_dir.pack(side="left")

        # Action row
        action_frame = ttk.Frame(self.root, padding=(12, 4))
        action_frame.pack(fill="x")

        self.btn_run = ttk.Button(action_frame, text="開始檢查並產生批註檔", command=self._start_run)
        self.btn_run.pack(side="left", padx=(0, 8))

        self.btn_open_file = ttk.Button(
            action_frame, text="開啟結果檔案", command=self._open_selected_or_last_file, state="disabled"
        )
        self.btn_open_file.pack(side="left", padx=(0, 8))

        self.btn_open_dir = ttk.Button(
            action_frame, text="開啟輸出資料夾", command=self._open_last_dir, state="disabled"
        )
        self.btn_open_dir.pack(side="left")

        progress_wrap = ttk.Frame(action_frame)
        progress_wrap.pack(side="right")
        ttk.Label(progress_wrap, textvariable=self.var_status, style="Hint.TLabel").pack(side="left", padx=(0, 8))
        self.progress = ttk.Progressbar(progress_wrap, mode="determinate", length=int(160 * self.scale))
        self.progress.pack(side="right")

        # 3. Results log
        log_frame = ttk.LabelFrame(self.root, text="3. 檢查結果", padding=8)
        log_frame.pack(fill="both", expand=True, **pad)

        ttk.Label(log_frame, textvariable=self.var_summary, style="Summary.TLabel").pack(anchor="w", pady=(0, 6))

        self.log_box = scrolledtext.ScrolledText(
            log_frame,
            wrap="word",
            font=("Microsoft JhengHei UI", 10) if os.name == "nt" else None,
        )
        self.log_box.pack(fill="both", expand=True)
        self.log_box.tag_configure("header", foreground="#1a4e8a", font=(self._base_font_family, 10, "bold"))
        self.log_box.tag_configure("ok", foreground="#1b7a3d")
        self.log_box.tag_configure("fixed", foreground="#136f63")
        self.log_box.tag_configure("error", foreground="#b42318")
        self.log_box.tag_configure("warning", foreground="#9a5b00")
        self.log_box.tag_configure("info", foreground="#1d5b8c")
        self.log_box.tag_configure("dim", foreground="#555555")
        self.log_box.configure(state="disabled")

    def _bind_traces(self) -> None:
        self.var_suffix.trace_add("write", lambda *_: self._update_suffix_preview())

    def _update_suffix_preview(self) -> None:
        raw = self.var_suffix.get()
        try:
            norm = normalize_output_suffix(raw)
            self.var_suffix_preview.set(f"範例：講稿.docx → 講稿{norm}.docx")
        except ValueError:
            self.var_suffix_preview.set("後綴包含不合法檔名字元")

    def _sync_option_states(self) -> None:
        verse_state = "normal" if self.var_check_verses.get() else "disabled"
        self.chk_strict.configure(state=verse_state)
        self.chk_offline.configure(state=verse_state)

        canto_state = "normal" if self.var_check_canto.get() else "disabled"
        self.chk_fix_canto.configure(state=canto_state)

        punct_state = "normal" if self.var_check_punct.get() else "disabled"
        self.chk_fix_punct.configure(state=punct_state)

        dir_state = "normal" if self.var_output_mode.get() == "custom" else "disabled"
        self.entry_output_dir.configure(state=dir_state)
        self.btn_browse_output_dir.configure(state=dir_state)

    def _show_help_dialog(self) -> None:
        win = tk.Toplevel(self.root)
        win.title("使用說明與審閱教學")
        win.geometry(f"{int(620 * self.scale)}x{int(460 * self.scale)}")
        win.transient(self.root)

        txt = scrolledtext.ScrolledText(
            win,
            wrap="word",
            padx=12,
            pady=10,
            font=("Microsoft JhengHei UI", 10) if os.name == "nt" else None,
        )
        txt.pack(fill="both", expand=True, padx=10, pady=(10, 6))
        txt.insert("1.0", _HELP_TEXT)
        txt.configure(state="disabled")

        ttk.Button(win, text="關閉", command=win.destroy).pack(pady=(0, 10))

    def _add_files(self, paths: list[Path]) -> int:
        existing = {p.resolve() for p in self.selected_files}
        added = 0
        for p in paths:
            if p.suffix.lower() not in SUPPORTED_EXTS:
                continue
            rp = p.resolve()
            if rp not in existing:
                self.selected_files.append(p)
                existing.add(rp)
                added += 1
        self._refresh_file_list()
        return added

    def _choose_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="加入 .docx 或 .odt 講稿",
            filetypes=[
                ("支援的講稿 (*.docx *.odt)", "*.docx *.odt"),
                ("Word 文件 (*.docx)", "*.docx"),
                ("LibreOffice 文件 (*.odt)", "*.odt"),
            ],
        )
        if paths:
            self._add_files([Path(p) for p in paths])

    def _choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="選擇包含 .docx / .odt 講稿的資料夾")
        if folder:
            found = collect_scripts_from_folder(Path(folder), extra_suffix=self.var_suffix.get())
            if not found:
                messagebox.showinfo("提示", "這個資料夾裡沒有可檢查的 .docx 或 .odt 檔案（已略過輸出檔與暫存檔）。")
                return
            self._add_files(found)

    def _remove_selected_files(self) -> None:
        indices = list(self.file_listbox.curselection())
        if not indices:
            return
        for idx in reversed(indices):
            removed = self.selected_files.pop(idx)
            self.output_map.pop(removed, None)
        self._refresh_file_list()

    def _clear_files(self) -> None:
        self.selected_files = []
        self.output_map.clear()
        self._refresh_file_list()

    def _refresh_file_list(self) -> None:
        self.file_listbox.delete(0, "end")
        for fpath in self.selected_files:
            prefix = "✓ " if fpath in self.output_map else ""
            self.file_listbox.insert("end", f"{prefix}{fpath.name}  —  {fpath.parent}")
        if not self.selected_files:
            self.var_files_count.set("尚未選擇檔案")
        else:
            self.var_files_count.set(f"共 {len(self.selected_files)} 個檔案")

    def _choose_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="選擇輸出檔案存放資料夾")
        if folder:
            self.var_output_dir.set(folder)

    def _append_log(self, text: str, tag: Optional[str] = None) -> None:
        self.log_box.configure(state="normal")
        if tag:
            self.log_box.insert("end", text + "\n", tag)
        else:
            self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _start_run(self) -> None:
        if self._running:
            return
        if not self.selected_files:
            messagebox.showwarning("請先選取檔案", "請先加入至少一個 .docx 或 .odt 檔案。")
            return

        check_verses = self.var_check_verses.get()
        check_canto = self.var_check_canto.get()
        check_punct = self.var_check_punct.get()
        if not (check_verses or check_canto or check_punct):
            messagebox.showwarning("未選擇檢查項目", "請至少勾選一項檢查項目（經文、粵語或標點）。")
            return

        try:
            suffix = normalize_output_suffix(self.var_suffix.get())
        except ValueError as exc:
            messagebox.showwarning("檔名後綴無效", str(exc))
            return

        output_dir: Optional[Path] = None
        if self.var_output_mode.get() == "custom":
            raw_dir = self.var_output_dir.get().strip()
            if not raw_dir:
                messagebox.showwarning("請選擇輸出資料夾", "您選擇了「指定資料夾」，請先瀏覽並選擇輸出位置。")
                return
            output_dir = Path(raw_dir)
            planned = [resolve_output_path(p, suffix=suffix, output_dir=output_dir).resolve() for p in self.selected_files]
            if len(planned) != len(set(planned)):
                messagebox.showwarning(
                    "輸出檔名重複",
                    "有兩個以上不同資料夾的檔案同名，輸出到同一資料夾會互相覆蓋，請改用「與原檔案同一資料夾」或分批處理。",
                )
                return

        self._running = True
        self.last_output = None
        self.output_map.clear()
        self._totals = Counter()
        self._files_done = 0
        self._refresh_file_list()

        self.btn_run.configure(state="disabled")
        self.btn_open_file.configure(state="disabled")
        self.btn_open_dir.configure(state="disabled")
        self.progress.configure(maximum=max(1, len(self.selected_files)), value=0)
        self.var_status.set(f"準備檢查（0/{len(self.selected_files)}）")
        self.var_summary.set("檢查進行中，請稍候...")
        self._clear_log()
        if check_verses and not self.var_offline.get():
            self._append_log("正在檢查中，首次查詢新章節時會連線 rcuv.hkbs.org.hk 並快取經文...\n", "dim")
        else:
            self._append_log("正在檢查中...\n", "dim")

        worker = threading.Thread(
            target=self._run_worker,
            args=(
                list(self.selected_files),
                check_verses,
                "strict" if self.var_strict_verse.get() else "assist",
                self.var_offline.get(),
                check_canto,
                self.var_fix_canto.get(),
                check_punct,
                self.var_fix_punct.get(),
                suffix,
                output_dir,
                self.var_author.get().strip() or "Script Checker",
            ),
            daemon=True,
        )
        worker.start()

    def _run_worker(
        self,
        files: list[Path],
        check_verses_flag: bool,
        verse_mode: str,
        offline: bool,
        check_canto_flag: bool,
        fix_canto: bool,
        check_punct_flag: bool,
        fix_punct: bool,
        suffix: str,
        output_dir: Optional[Path],
        author: str,
    ) -> None:
        try:
            canto_checker = CantoneseChecker() if check_canto_flag else None
            rcuv_client = RcuvClient(version=BIBLE_VERSION, offline=offline) if check_verses_flag else None
            last_out: Optional[Path] = None
            total = len(files)

            for idx, fpath in enumerate(files, start=1):
                self._msg_queue.put(("progress", (idx, total, fpath.name)))
                out_path = resolve_output_path(fpath, suffix=suffix, output_dir=output_dir)
                rep = process_file(
                    input_path=fpath,
                    output_path=out_path,
                    cantonese_checker=canto_checker,
                    rcuv_client=rcuv_client,
                    check_punct=check_punct_flag,
                    fix_punctuation=fix_punct,
                    author=author,
                    verse_mode=verse_mode,
                    fix_cantonese=fix_canto,
                )
                last_out = out_path
                self._msg_queue.put(("report", (fpath, out_path, rep)))

            self._msg_queue.put(("done", last_out))
        except Exception as exc:
            self._msg_queue.put(("error", str(exc)))

    def _render_report(self, rep: DocumentReport) -> None:
        counts = Counter(iss.category for iss in rep.issues)
        self._append_log(f"檢查結果：{rep.input_path}", "header")
        self._append_log(
            f"  已檢查段落：{rep.paragraphs_checked} ｜ 偵測經文出處：{rep.verse_citations_found} ｜ "
            f"發現問題：{len(rep.issues)}（經文 {counts['verse']} / 粵語 {counts['cantonese']} / 標點 {counts['punctuation']}）",
            "dim",
        )
        if rep.punctuation_fixed_count:
            self._append_log(f"  已自動修正全形標點：{rep.punctuation_fixed_count} 處（追蹤修訂）", "fixed")
        if rep.cantonese_fixed_count:
            self._append_log(f"  已自動修正粵語用字：{rep.cantonese_fixed_count} 處（追蹤修訂＋保留批註）", "fixed")
        if rep.output_path:
            self._append_log(f"  已輸出批註檔：{rep.output_path}", "dim")
        for warn in rep.warnings:
            self._append_log(f"  [警告] {warn}", "warning")

        if not rep.issues:
            self._append_log("  ✓ 未發現問題。\n", "ok")
            return

        self._append_log("")
        for idx, iss in enumerate(rep.issues, start=1):
            cat = _CATEGORY_LABELS.get(iss.category, iss.category)
            tag = iss.severity if iss.severity in ("error", "warning", "info") else "info"
            snippet = iss.matched_text.replace("\n", " ")
            if len(snippet) > 40:
                snippet = snippet[:37] + "..."
            self._append_log(f"  {idx:>2}. [{iss.location}] [{cat}] 「{snippet}」", tag)
            for mline in iss.message.splitlines():
                self._append_log(f"      {mline}")
            if iss.suggestion and iss.category != "verse":
                self._append_log(f"      建議：{iss.suggestion}", "fixed")
        self._append_log("")

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self._msg_queue.get_nowait()
                if kind == "progress":
                    idx, total, fname = payload  # type: ignore[misc]
                    self.var_status.set(f"正在檢查 ({idx}/{total})：{fname}")
                elif kind == "report":
                    fpath, out_path, rep = payload  # type: ignore[misc]
                    self.output_map[fpath] = out_path
                    self._files_done += 1
                    self.progress.configure(value=self._files_done)
                    counts = Counter(iss.category for iss in rep.issues)
                    self._totals["verse"] += counts["verse"]
                    self._totals["cantonese"] += counts["cantonese"]
                    self._totals["punctuation"] += counts["punctuation"]
                    self._totals["fixed_canto"] += rep.cantonese_fixed_count
                    self._totals["fixed_punct"] += rep.punctuation_fixed_count
                    self._refresh_file_list()
                    self._render_report(rep)
                elif kind == "done":
                    self._finish_run(payload if isinstance(payload, Path) else None, None)
                elif kind == "error":
                    self._finish_run(None, str(payload))
        except queue.Empty:
            pass
        self.root.after(120, self._poll_queue)

    def _finish_run(self, last_out: Optional[Path], error_msg: Optional[str]) -> None:
        self._running = False
        self.btn_run.configure(state="normal")
        if error_msg:
            self.var_status.set("發生錯誤")
            self.var_summary.set(f"執行時發生錯誤：{error_msg}")
            self._append_log(f"執行時發生錯誤：{error_msg}", "error")
            messagebox.showerror("錯誤", error_msg)
            return

        self.last_output = last_out
        if last_out is not None and last_out.exists():
            self.btn_open_file.configure(state="normal")
            self.btn_open_dir.configure(state="normal")
        total_files = len(self.selected_files)
        self.progress.configure(value=total_files)
        self.var_status.set(f"已完成 ({self._files_done}/{total_files})")
        self.var_summary.set(
            f"完成 {self._files_done} 個檔案 ｜ "
            f"經文問題 {self._totals['verse']} ｜ "
            f"粵語建議 {self._totals['cantonese']}（已修訂 {self._totals['fixed_canto']}）｜ "
            f"標點問題 {self._totals['punctuation']}（已修訂 {self._totals['fixed_punct']}）"
        )
        self._append_log("全部檢查完成！", "ok")

    def _get_target_output(self) -> Optional[Path]:
        sel = self.file_listbox.curselection()
        if sel:
            fpath = self.selected_files[sel[0]]
            out = self.output_map.get(fpath)
            if out and out.exists():
                return out
        if self.last_output and self.last_output.exists():
            return self.last_output
        return None

    def _on_listbox_double_click(self, _event: tk.Event) -> None:  # type: ignore[type-arg]
        target = self._get_target_output()
        if target is not None:
            _open_path(target)

    def _open_selected_or_last_file(self) -> None:
        target = self._get_target_output()
        if target is not None:
            _open_path(target)

    def _open_last_dir(self) -> None:
        target = self._get_target_output()
        if target is not None:
            _open_path(target.parent)


def main() -> int:
    _enable_windows_hidpi()
    root = tk.Tk()
    if os.name == "nt":
        try:
            ttk.Style().theme_use("vista")
        except tk.TclError:
            pass
        for fname in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont"):
            try:
                tkfont.nametofont(fname).configure(family="Microsoft JhengHei UI", size=10)
            except tk.TclError:
                pass
    ScriptCheckerApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
