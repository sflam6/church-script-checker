#!/usr/bin/env python3
"""Modern desktop GUI for ordinary Windows Word users (.docx only, fixed RCUV1 神版)."""

from __future__ import annotations

from collections import Counter
import json
import os
from pathlib import Path
import queue
import subprocess
import sys
import threading
from tkinter import filedialog, messagebox
from typing import Optional

import customtkinter as ctk

from checker.cantonese import CantoneseChecker
from checker.models import DocumentReport
from checker.rcuv import RcuvClient
from script_check import process_file


OUTPUT_SUFFIX = "-chked"
BIBLE_VERSION = "RCUV1"
SUPPORTED_EXTS = {".docx"}
DEFAULT_SUFFIX_CHOICES = ("-chked", "-approved", ".checked")
_KNOWN_OUTPUT_SUFFIXES = ("-chked", "-approved", ".checked")
_INVALID_SUFFIX_CHARS = set('<>:"/\\|?*')

SCALE_CHOICES = ("自動", "100%", "125%", "150%", "175%", "200%")
_SCALE_VALUES = {
    "100%": 1.0,
    "125%": 1.25,
    "150%": 1.5,
    "175%": 1.75,
    "200%": 2.0,
}

_CATEGORY_LABELS = {
    "verse": "經文核對",
    "cantonese": "粵語用字",
    "punctuation": "全形標點",
}

_PALETTE = {
    "bg": "#F3F5F9",
    "card": "#FFFFFF",
    "card_border": "#E2E8F0",
    "subtle_bg": "#F8FAFC",
    "text": "#0F172A",
    "muted": "#64748B",
    "primary": "#2563EB",
    "primary_hover": "#1D4ED8",
    "secondary": "#E2E8F0",
    "secondary_hover": "#CBD5E1",
    "danger_text": "#DC2626",
    "success_bg": "#ECFDF5",
    "success_border": "#A7F3D0",
    "success_text": "#065F46",
    "warn_bg": "#FFFBEB",
    "warn_border": "#FDE68A",
    "warn_text": "#92400E",
    "error_bg": "#FEF2F2",
    "error_border": "#FECACA",
    "error_text": "#991B1B",
}

_HELP_TEXT = """【三步驟輕鬆檢查 Word 講稿】
1. 加入講稿：按「+ 加入檔案」或「+ 加入資料夾」，選取一份或多份 Microsoft Word（.docx）講稿。
2. 確認項目：工具固定使用《和合本修訂版》神版（RCUV1）核對經文，並預設自動修正粵語錯別字及中文全形標點。
3. 開始檢查：檢查後不會修改原檔，而是在旁另存一份新檔（預設檔名為「原檔名-chked.docx」）。

【如何在 Microsoft Word 檢視與處理結果？】
• 自動改字（追蹤修訂）：
  粵語錯別字與全形標點會直接套用修改，並以 Word「追蹤修訂」記錄。
  打開 *-chked.docx 後，點選 Word 上方「校閱」分頁，即可逐項按「接受」或「拒絕」（若某處屬書面語而不應改動，按「拒絕」即可一鍵還原）。
• 批註（註解）：
  經文差異、標準經文對照及粵語修改原因會附在右側批註欄，審閱完畢後可刪除批註。

【進階設定說明】
• 經文「嚴謹模式」：
  關閉（預設）時，遇到未加引號或格式較自由的經文引用，會附上 RCUV1 原文方便人工核對；開啟後則只在確定出錯時才加批註。
• 離線模式：
  不連線至香港聖經公會網站（rcuv.hkbs.org.hk），只使用本機先前已快取的經文。
• 畫面太小／太大？
  可在視窗右上角切換「縮放」倍率（如 150%、175%、200%），設定會自動記住。"""


def _prefs_file_path() -> Path:
    if os.name == "nt" and os.environ.get("LOCALAPPDATA"):
        base = Path(os.environ["LOCALAPPDATA"]) / "church-script-checker"
    else:
        base = Path.home() / ".config" / "church-script-checker"
    return base / "ui_prefs.json"


def load_ui_prefs(prefs_path: Optional[Path] = None) -> dict[str, str]:
    path = prefs_path or _prefs_file_path()
    try:
        if path.exists():
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {str(k): str(v) for k, v in data.items()}
    except Exception:
        pass
    return {}


def save_ui_prefs(prefs: dict[str, str], prefs_path: Optional[Path] = None) -> None:
    path = prefs_path or _prefs_file_path()
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(prefs, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def compute_adaptive_scale(
    choice: str,
    screen_width: int,
    screen_height: int,
    dpi_scale: float,
) -> float:
    """Compute extra widget/window scaling multiplier without double-scaling OS HiDPI."""
    safe_dpi = max(1.0, float(dpi_scale))
    if choice in _SCALE_VALUES:
        desired_total = _SCALE_VALUES[choice]
        return max(0.85, min(2.6, desired_total / safe_dpi))

    # "自動": on 4K / QHD displays where OS or Wine still reports ~96 DPI (dpi_scale ~ 1.0),
    # boost scaling proportionally to screen dimensions so text stays crisp and readable.
    target_total = safe_dpi
    if screen_width >= 2560 or screen_height >= 1440:
        res_scale = max(screen_width / 1920.0, screen_height / 1080.0)
        target_total = max(safe_dpi, min(2.2, res_scale))
    return max(1.0, target_total / safe_dpi)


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


def _is_ignored_docx_name(path: Path, extra_suffix: Optional[str] = None) -> bool:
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


def collect_docx_from_folder(folder: Path, extra_suffix: Optional[str] = None) -> list[Path]:
    """Collect .docx files in a folder, skipping temp/already-checked files."""
    files: list[Path] = []
    for child in sorted(folder.iterdir()):
        if (
            child.is_file()
            and child.suffix.lower() in SUPPORTED_EXTS
            and not _is_ignored_docx_name(child, extra_suffix=extra_suffix)
        ):
            files.append(child)
    return files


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
    """Modern card-based GUI for Windows Word (.docx) script checking."""

    def __init__(self, root: ctk.CTk) -> None:
        self.root = root
        self.root.title("教會講稿檢查工具（和合本修訂版・神版）")
        self.root.configure(fg_color=_PALETTE["bg"])

        self._prefs = load_ui_prefs()
        saved_scale = self._prefs.get("scale", "自動")
        if saved_scale not in SCALE_CHOICES:
            saved_scale = "自動"
        self.var_scale = ctk.StringVar(value=saved_scale)

        try:
            self._screen_w = int(self.root.winfo_screenwidth())
            self._screen_h = int(self.root.winfo_screenheight())
            self._dpi_scale = max(1.0, float(self.root.winfo_fpixels("1i")) / 96.0)
        except Exception:
            self._screen_w, self._screen_h, self._dpi_scale = 1920, 1080, 1.0

        self._apply_scale(saved_scale, resize_window=True)

        self.selected_files: list[Path] = []
        self.file_status: dict[Path, str] = {}
        self.output_map: dict[Path, Path] = {}
        self.last_output: Optional[Path] = None
        self._msg_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._running = False
        self._totals: Counter[str] = Counter()
        self._files_done = 0
        self._advanced_open = False
        self._log_open = False

        # Main simple options
        self.var_check_verses = ctk.BooleanVar(value=True)
        self.var_check_canto = ctk.BooleanVar(value=True)
        self.var_check_punct = ctk.BooleanVar(value=True)

        # Advanced options
        self.var_strict_verse = ctk.BooleanVar(value=False)
        self.var_offline = ctk.BooleanVar(value=False)
        self.var_fix_canto = ctk.BooleanVar(value=True)
        self.var_fix_punct = ctk.BooleanVar(value=True)
        self.var_suffix = ctk.StringVar(value=OUTPUT_SUFFIX)
        self.var_suffix_preview = ctk.StringVar()
        self.var_output_mode = ctk.StringVar(value="same")
        self.var_output_dir = ctk.StringVar(value="")
        self.var_author = ctk.StringVar(value="Script Checker")

        # Status strings
        self.var_files_badge = ctk.StringVar(value="尚未選取檔案")
        self.var_status = ctk.StringVar(value="就緒")
        self.var_result_title = ctk.StringVar(value="完成後會於講稿旁另存 *-chked.docx，不會改動原檔")
        self.var_result_detail = ctk.StringVar(value="可直接使用 Microsoft Word「校閱」接受或拒絕修改")

        self._init_fonts()
        self._build_ui()
        self._bind_traces()
        self._update_suffix_preview()
        self._sync_option_states()
        self._render_file_rows()
        self.root.after(120, self._poll_queue)

    def _font(self, size: int, weight: str = "normal") -> ctk.CTkFont:
        family = "Microsoft JhengHei UI" if os.name == "nt" else None
        return ctk.CTkFont(family=family, size=size, weight=weight)

    def _init_fonts(self) -> None:
        self.f_title = self._font(20, "bold")
        self.f_h2 = self._font(15, "bold")
        self.f_body = self._font(13, "normal")
        self.f_body_bold = self._font(13, "bold")
        self.f_small = self._font(12, "normal")
        self.f_btn_lg = self._font(15, "bold")

    def _apply_scale(self, choice: str, resize_window: bool = False) -> None:
        factor = compute_adaptive_scale(choice, self._screen_w, self._screen_h, self._dpi_scale)
        ctk.set_widget_scaling(factor)
        ctk.set_window_scaling(factor)
        if resize_window:
            total = max(1.0, factor * self._dpi_scale)
            max_logical_w = max(540, int((self._screen_w * 0.92) / total))
            max_logical_h = max(460, int((self._screen_h * 0.88) / total))
            win_w = min(760, max_logical_w)
            win_h = min(680, max_logical_h)
            min_w = min(620, max_logical_w)
            min_h = min(500, max_logical_h)
            self.root.geometry(f"{win_w}x{win_h}")
            self.root.minsize(min_w, min_h)

    def _on_scale_change(self, choice: str) -> None:
        self._apply_scale(choice, resize_window=True)
        self._prefs["scale"] = choice
        save_ui_prefs(self._prefs)

    def _build_ui(self) -> None:
        # Pinned top bar
        topbar = ctk.CTkFrame(self.root, fg_color=_PALETTE["card"], corner_radius=0, border_width=0)
        topbar.pack(fill="x")

        top_inner = ctk.CTkFrame(topbar, fg_color="transparent")
        top_inner.pack(fill="x", padx=20, pady=12)

        title_col = ctk.CTkFrame(top_inner, fg_color="transparent")
        title_col.pack(side="left", fill="x", expand=True)

        title_row = ctk.CTkFrame(title_col, fg_color="transparent")
        title_row.pack(anchor="w")
        ctk.CTkLabel(
            title_row,
            text="教會講稿檢查工具",
            font=self.f_title,
            text_color=_PALETTE["text"],
        ).pack(side="left")
        ctk.CTkLabel(
            title_row,
            text="  和合本修訂版・神版（RCUV1）  ",
            font=self.f_small,
            text_color="#1E40AF",
            fg_color="#DBEAFE",
            corner_radius=8,
        ).pack(side="left", padx=(10, 0))

        ctk.CTkLabel(
            title_col,
            text="為 Word 講稿自動核對經文、粵語正字與全形標點",
            font=self.f_small,
            text_color=_PALETTE["muted"],
        ).pack(anchor="w", pady=(2, 0))

        controls_col = ctk.CTkFrame(top_inner, fg_color="transparent")
        controls_col.pack(side="right")

        ctk.CTkLabel(controls_col, text="縮放", font=self.f_small, text_color=_PALETTE["muted"]).pack(
            side="left", padx=(0, 6)
        )
        ctk.CTkOptionMenu(
            controls_col,
            values=list(SCALE_CHOICES),
            variable=self.var_scale,
            command=self._on_scale_change,
            font=self.f_small,
            width=92,
            height=30,
            fg_color=_PALETTE["subtle_bg"],
            button_color=_PALETTE["secondary"],
            button_hover_color=_PALETTE["secondary_hover"],
            text_color=_PALETTE["text"],
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            controls_col,
            text="使用說明",
            command=self._show_help_dialog,
            font=self.f_small,
            width=88,
            height=30,
            fg_color=_PALETTE["secondary"],
            hover_color=_PALETTE["secondary_hover"],
            text_color=_PALETTE["text"],
        ).pack(side="left")

        ctk.CTkFrame(self.root, height=1, fg_color=_PALETTE["card_border"]).pack(fill="x")

        # Main scrollable body so nothing clips at 200% scale or when panels expand
        self.body = ctk.CTkScrollableFrame(self.root, fg_color="transparent")
        self.body.pack(fill="both", expand=True, padx=16, pady=12)

        # Card 1: Files
        card_files = ctk.CTkFrame(
            self.body,
            fg_color=_PALETTE["card"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            corner_radius=12,
        )
        card_files.pack(fill="x", pady=(0, 12))

        files_hdr = ctk.CTkFrame(card_files, fg_color="transparent")
        files_hdr.pack(fill="x", padx=16, pady=(14, 8))

        hdr_left = ctk.CTkFrame(files_hdr, fg_color="transparent")
        hdr_left.pack(side="left")
        ctk.CTkLabel(hdr_left, text="1. 選擇 Word 講稿（.docx）", font=self.f_h2, text_color=_PALETTE["text"]).pack(
            side="left"
        )
        ctk.CTkLabel(
            hdr_left,
            textvariable=self.var_files_badge,
            font=self.f_small,
            text_color=_PALETTE["muted"],
        ).pack(side="left", padx=(10, 0))

        hdr_btns = ctk.CTkFrame(files_hdr, fg_color="transparent")
        hdr_btns.pack(side="right")
        ctk.CTkButton(
            hdr_btns,
            text="+ 加入檔案",
            command=self._choose_files,
            font=self.f_small,
            height=32,
            width=102,
            fg_color=_PALETTE["primary"],
            hover_color=_PALETTE["primary_hover"],
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            hdr_btns,
            text="+ 加入資料夾",
            command=self._choose_folder,
            font=self.f_small,
            height=32,
            width=112,
            fg_color=_PALETTE["secondary"],
            hover_color=_PALETTE["secondary_hover"],
            text_color=_PALETTE["text"],
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            hdr_btns,
            text="清空",
            command=self._clear_files,
            font=self.f_small,
            height=32,
            width=64,
            fg_color="transparent",
            hover_color=_PALETTE["secondary"],
            text_color=_PALETTE["muted"],
            border_width=1,
            border_color=_PALETTE["card_border"],
        ).pack(side="left")

        self.files_list_frame = ctk.CTkScrollableFrame(
            card_files,
            height=115,
            fg_color=_PALETTE["subtle_bg"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            corner_radius=8,
        )
        self.files_list_frame.pack(fill="x", padx=16, pady=(0, 14))

        # Card 2: Options
        card_opts = ctk.CTkFrame(
            self.body,
            fg_color=_PALETTE["card"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            corner_radius=12,
        )
        card_opts.pack(fill="x", pady=(0, 12))

        opts_hdr = ctk.CTkFrame(card_opts, fg_color="transparent")
        opts_hdr.pack(fill="x", padx=16, pady=(14, 8))
        ctk.CTkLabel(opts_hdr, text="2. 檢查項目", font=self.f_h2, text_color=_PALETTE["text"]).pack(side="left")
        self.btn_adv_toggle = ctk.CTkButton(
            opts_hdr,
            text="進階設定 ▾",
            command=self._toggle_advanced,
            font=self.f_small,
            height=28,
            width=104,
            fg_color="transparent",
            hover_color=_PALETTE["secondary"],
            text_color=_PALETTE["primary"],
        )
        self.btn_adv_toggle.pack(side="right")

        main_opts = ctk.CTkFrame(card_opts, fg_color="transparent")
        main_opts.pack(fill="x", padx=16, pady=(0, 12))

        self.sw_verses = ctk.CTkSwitch(
            main_opts,
            text="核對聖經經文（自動比對引用經文，並附上 RCUV1 神版對照）",
            variable=self.var_check_verses,
            command=self._sync_option_states,
            font=self.f_body,
            text_color=_PALETTE["text"],
        )
        self.sw_verses.pack(anchor="w", pady=5)

        self.sw_canto = ctk.CTkSwitch(
            main_opts,
            text="檢查粵語正字並自動修正（如：佢地→佢哋，以 Word 追蹤修訂標示）",
            variable=self.var_check_canto,
            command=self._sync_option_states,
            font=self.f_body,
            text_color=_PALETTE["text"],
        )
        self.sw_canto.pack(anchor="w", pady=5)

        self.sw_punct = ctk.CTkSwitch(
            main_opts,
            text="檢查中文全形標點並自動修正（略過經文 3:16、時間與網址）",
            variable=self.var_check_punct,
            command=self._sync_option_states,
            font=self.f_body,
            text_color=_PALETTE["text"],
        )
        self.sw_punct.pack(anchor="w", pady=5)

        # Collapsible Advanced Panel (hidden by default)
        self.adv_panel = ctk.CTkFrame(
            card_opts,
            fg_color=_PALETTE["subtle_bg"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            corner_radius=8,
        )

        adv_inner = ctk.CTkFrame(self.adv_panel, fg_color="transparent")
        adv_inner.pack(fill="x", padx=14, pady=12)

        self.chk_strict = ctk.CTkCheckBox(
            adv_inner,
            text="嚴謹經文模式（抓不到引文時不額外附上標準經文對照）",
            variable=self.var_strict_verse,
            font=self.f_small,
            text_color=_PALETTE["text"],
        )
        self.chk_strict.pack(anchor="w", pady=3)

        self.chk_offline = ctk.CTkCheckBox(
            adv_inner,
            text="離線模式（不連線查詢，只使用本機先前已快取的經文）",
            variable=self.var_offline,
            font=self.f_small,
            text_color=_PALETTE["text"],
        )
        self.chk_offline.pack(anchor="w", pady=3)

        self.chk_fix_canto = ctk.CTkCheckBox(
            adv_inner,
            text="粵語用字直接以「追蹤修訂」改字（取消則只加批註不改動內文）",
            variable=self.var_fix_canto,
            font=self.f_small,
            text_color=_PALETTE["text"],
        )
        self.chk_fix_canto.pack(anchor="w", pady=3)

        self.chk_fix_punct = ctk.CTkCheckBox(
            adv_inner,
            text="全形標點直接以「追蹤修訂」改字（取消則只加批註不改動內文）",
            variable=self.var_fix_punct,
            font=self.f_small,
            text_color=_PALETTE["text"],
        )
        self.chk_fix_punct.pack(anchor="w", pady=3)

        ctk.CTkFrame(adv_inner, height=1, fg_color=_PALETTE["card_border"]).pack(fill="x", pady=8)

        row_suffix = ctk.CTkFrame(adv_inner, fg_color="transparent")
        row_suffix.pack(fill="x", pady=3)
        ctk.CTkLabel(row_suffix, text="輸出後綴：", font=self.f_small, text_color=_PALETTE["text"]).pack(side="left")
        ctk.CTkComboBox(
            row_suffix,
            variable=self.var_suffix,
            values=list(DEFAULT_SUFFIX_CHOICES),
            font=self.f_small,
            width=120,
            height=30,
        ).pack(side="left", padx=(4, 10))
        ctk.CTkLabel(
            row_suffix,
            textvariable=self.var_suffix_preview,
            font=self.f_small,
            text_color=_PALETTE["muted"],
        ).pack(side="left")

        row_author = ctk.CTkFrame(adv_inner, fg_color="transparent")
        row_author.pack(fill="x", pady=3)
        ctk.CTkLabel(row_author, text="批註名稱：", font=self.f_small, text_color=_PALETTE["text"]).pack(side="left")
        ctk.CTkEntry(
            row_author,
            textvariable=self.var_author,
            font=self.f_small,
            width=200,
            height=30,
        ).pack(side="left", padx=(4, 0))

        row_dir = ctk.CTkFrame(adv_inner, fg_color="transparent")
        row_dir.pack(fill="x", pady=(6, 0))
        ctk.CTkLabel(row_dir, text="輸出位置：", font=self.f_small, text_color=_PALETTE["text"]).pack(side="left")
        ctk.CTkRadioButton(
            row_dir,
            text="原檔案資料夾",
            value="same",
            variable=self.var_output_mode,
            command=self._sync_option_states,
            font=self.f_small,
        ).pack(side="left", padx=(4, 12))
        ctk.CTkRadioButton(
            row_dir,
            text="指定資料夾：",
            value="custom",
            variable=self.var_output_mode,
            command=self._sync_option_states,
            font=self.f_small,
        ).pack(side="left")
        self.entry_output_dir = ctk.CTkEntry(
            row_dir,
            textvariable=self.var_output_dir,
            font=self.f_small,
            height=30,
        )
        self.entry_output_dir.pack(side="left", fill="x", expand=True, padx=(4, 6))
        self.btn_browse_output_dir = ctk.CTkButton(
            row_dir,
            text="瀏覽",
            command=self._choose_output_dir,
            font=self.f_small,
            width=64,
            height=30,
            fg_color=_PALETTE["secondary"],
            hover_color=_PALETTE["secondary_hover"],
            text_color=_PALETTE["text"],
        )
        self.btn_browse_output_dir.pack(side="left")

        # Card 3: Action & Result Summary
        card_run = ctk.CTkFrame(
            self.body,
            fg_color=_PALETTE["card"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            corner_radius=12,
        )
        card_run.pack(fill="x", pady=(0, 8))

        run_inner = ctk.CTkFrame(card_run, fg_color="transparent")
        run_inner.pack(fill="x", padx=16, pady=14)

        action_top = ctk.CTkFrame(run_inner, fg_color="transparent")
        action_top.pack(fill="x")

        self.btn_run = ctk.CTkButton(
            action_top,
            text="開始檢查 Word 講稿",
            command=self._start_run,
            font=self.f_btn_lg,
            height=44,
            corner_radius=10,
            fg_color=_PALETTE["primary"],
            hover_color=_PALETTE["primary_hover"],
        )
        self.btn_run.pack(side="left", fill="x", expand=True, padx=(0, 12))

        ctk.CTkLabel(
            action_top,
            textvariable=self.var_status,
            font=self.f_small,
            text_color=_PALETTE["muted"],
        ).pack(side="right")

        self.progress = ctk.CTkProgressBar(run_inner, mode="determinate", height=8)
        self.progress.set(0.0)
        self.progress.pack(fill="x", pady=(10, 12))

        # Result summary banner
        self.result_card = ctk.CTkFrame(
            run_inner,
            fg_color=_PALETTE["subtle_bg"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            corner_radius=10,
        )
        self.result_card.pack(fill="x")

        res_inner = ctk.CTkFrame(self.result_card, fg_color="transparent")
        res_inner.pack(fill="x", padx=14, pady=12)

        res_text_col = ctk.CTkFrame(res_inner, fg_color="transparent")
        res_text_col.pack(side="left", fill="x", expand=True)
        self.lbl_res_title = ctk.CTkLabel(
            res_text_col,
            textvariable=self.var_result_title,
            font=self.f_body_bold,
            text_color=_PALETTE["text"],
            anchor="w",
        )
        self.lbl_res_title.pack(anchor="w")
        self.lbl_res_detail = ctk.CTkLabel(
            res_text_col,
            textvariable=self.var_result_detail,
            font=self.f_small,
            text_color=_PALETTE["muted"],
            anchor="w",
        )
        self.lbl_res_detail.pack(anchor="w", pady=(2, 0))

        res_btns = ctk.CTkFrame(res_inner, fg_color="transparent")
        res_btns.pack(side="right", padx=(10, 0))
        self.btn_open_file = ctk.CTkButton(
            res_btns,
            text="開啟 Word 結果",
            command=self._open_last_file,
            state="disabled",
            font=self.f_small,
            height=34,
            width=126,
            fg_color=_PALETTE["primary"],
            hover_color=_PALETTE["primary_hover"],
        )
        self.btn_open_file.pack(side="left", padx=(0, 6))
        self.btn_open_dir = ctk.CTkButton(
            res_btns,
            text="開啟資料夾",
            command=self._open_last_dir,
            state="disabled",
            font=self.f_small,
            height=34,
            width=96,
            fg_color=_PALETTE["secondary"],
            hover_color=_PALETTE["secondary_hover"],
            text_color=_PALETTE["text"],
        )
        self.btn_open_dir.pack(side="left")

        # Collapsible Detailed Log (hidden by default!)
        log_toggle_row = ctk.CTkFrame(run_inner, fg_color="transparent")
        log_toggle_row.pack(fill="x", pady=(10, 0))
        self.btn_log_toggle = ctk.CTkButton(
            log_toggle_row,
            text="查看詳細紀錄 ▾",
            command=self._toggle_log,
            font=self.f_small,
            height=28,
            width=130,
            fg_color="transparent",
            hover_color=_PALETTE["secondary"],
            text_color=_PALETTE["muted"],
        )
        self.btn_log_toggle.pack(side="left")

        self.log_box = ctk.CTkTextbox(
            run_inner,
            height=190,
            wrap="word",
            font=self._font(12),
            fg_color=_PALETTE["subtle_bg"],
            border_width=1,
            border_color=_PALETTE["card_border"],
            text_color=_PALETTE["text"],
        )
        self.log_box.tag_config("header", foreground="#1E40AF")
        self.log_box.tag_config("ok", foreground="#065F46")
        self.log_box.tag_config("fixed", foreground="#0F766E")
        self.log_box.tag_config("error", foreground="#B91C1C")
        self.log_box.tag_config("warning", foreground="#B45309")
        self.log_box.tag_config("info", foreground="#1D4ED8")
        self.log_box.tag_config("dim", foreground="#64748B")
        self.log_box.configure(state="disabled")

    def _bind_traces(self) -> None:
        self.var_suffix.trace_add("write", lambda *_: self._update_suffix_preview())

    def _update_suffix_preview(self) -> None:
        try:
            norm = normalize_output_suffix(self.var_suffix.get())
            self.var_suffix_preview.set(f"範例：講稿.docx → 講稿{norm}.docx")
        except ValueError:
            self.var_suffix_preview.set("後綴包含不合法檔名字元")

    def _toggle_advanced(self) -> None:
        self._advanced_open = not self._advanced_open
        if self._advanced_open:
            self.adv_panel.pack(fill="x", padx=16, pady=(0, 14))
            self.btn_adv_toggle.configure(text="進階設定 ▴")
        else:
            self.adv_panel.pack_forget()
            self.btn_adv_toggle.configure(text="進階設定 ▾")

    def _toggle_log(self) -> None:
        self._log_open = not self._log_open
        if self._log_open:
            self.log_box.pack(fill="x", pady=(6, 0))
            self.btn_log_toggle.configure(text="收合詳細紀錄 ▴")
        else:
            self.log_box.pack_forget()
            self.btn_log_toggle.configure(text="查看詳細紀錄 ▾")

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
        win = ctk.CTkToplevel(self.root)
        win.title("使用說明")
        win.configure(fg_color=_PALETTE["bg"])
        win.geometry("620x480")
        win.transient(self.root)

        txt = ctk.CTkTextbox(
            win,
            wrap="word",
            font=self._font(13),
            fg_color=_PALETTE["card"],
            text_color=_PALETTE["text"],
            border_width=1,
            border_color=_PALETTE["card_border"],
        )
        txt.pack(fill="both", expand=True, padx=16, pady=(16, 10))
        txt.insert("1.0", _HELP_TEXT)
        txt.configure(state="disabled")

        ctk.CTkButton(
            win,
            text="關閉",
            command=win.destroy,
            font=self.f_body_bold,
            width=100,
            height=34,
            fg_color=_PALETTE["primary"],
            hover_color=_PALETTE["primary_hover"],
        ).pack(pady=(0, 14))

    def _render_file_rows(self) -> None:
        for child in self.files_list_frame.winfo_children():
            child.destroy()

        if not self.selected_files:
            self.var_files_badge.set("尚未選取檔案")
            ctk.CTkLabel(
                self.files_list_frame,
                text="請按「+ 加入檔案」或「+ 加入資料夾」選取要檢查的 Word 講稿（.docx）",
                font=self.f_small,
                text_color=_PALETTE["muted"],
            ).pack(pady=34)
            return

        self.var_files_badge.set(f"已選 {len(self.selected_files)} 份講稿")
        for fpath in self.selected_files:
            row = ctk.CTkFrame(
                self.files_list_frame,
                fg_color=_PALETTE["card"],
                border_width=1,
                border_color=_PALETTE["card_border"],
                corner_radius=8,
            )
            row.pack(fill="x", pady=3, padx=2)

            info_col = ctk.CTkFrame(row, fg_color="transparent")
            info_col.pack(side="left", fill="x", expand=True, padx=10, pady=6)
            ctk.CTkLabel(
                info_col,
                text=fpath.name,
                font=self.f_body_bold,
                text_color=_PALETTE["text"],
                anchor="w",
            ).pack(anchor="w")
            ctk.CTkLabel(
                info_col,
                text=str(fpath.parent),
                font=self.f_small,
                text_color=_PALETTE["muted"],
                anchor="w",
            ).pack(anchor="w")

            right_col = ctk.CTkFrame(row, fg_color="transparent")
            right_col.pack(side="right", padx=8)

            status_text = self.file_status.get(fpath, "待檢查")
            out_path = self.output_map.get(fpath)
            if out_path and out_path.exists():
                ctk.CTkButton(
                    right_col,
                    text="開啟結果",
                    command=lambda p=out_path: _open_path(p),
                    font=self.f_small,
                    height=26,
                    width=78,
                    fg_color=_PALETTE["success_bg"],
                    hover_color="#D1FAE5",
                    text_color=_PALETTE["success_text"],
                    border_width=1,
                    border_color=_PALETTE["success_border"],
                ).pack(side="left", padx=(0, 6))
            else:
                ctk.CTkLabel(
                    right_col,
                    text=status_text,
                    font=self.f_small,
                    text_color=_PALETTE["primary"] if "中" in status_text else _PALETTE["muted"],
                ).pack(side="left", padx=(0, 8))

            ctk.CTkButton(
                right_col,
                text="✕",
                command=lambda p=fpath: self._remove_file(p),
                font=self.f_small,
                width=28,
                height=26,
                fg_color="transparent",
                hover_color="#FEE2E2",
                text_color=_PALETTE["muted"],
            ).pack(side="left")

    def _add_files(self, paths: list[Path]) -> None:
        existing = {p.resolve() for p in self.selected_files}
        for p in paths:
            if p.suffix.lower() not in SUPPORTED_EXTS:
                continue
            rp = p.resolve()
            if rp not in existing:
                self.selected_files.append(p)
                self.file_status[p] = "待檢查"
                existing.add(rp)
        self._render_file_rows()

    def _choose_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="加入 Word 講稿 (.docx)",
            filetypes=[("Word 文件 (*.docx)", "*.docx")],
        )
        if paths:
            self._add_files([Path(p) for p in paths])

    def _choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="選擇包含 .docx 講稿的資料夾")
        if folder:
            found = collect_docx_from_folder(Path(folder), extra_suffix=self.var_suffix.get())
            if not found:
                messagebox.showinfo("提示", "這個資料夾裡沒有可檢查的 .docx 檔案（已略過輸出檔與暫存檔）。")
                return
            self._add_files(found)

    def _remove_file(self, fpath: Path) -> None:
        if self._running:
            return
        if fpath in self.selected_files:
            self.selected_files.remove(fpath)
        self.file_status.pop(fpath, None)
        self.output_map.pop(fpath, None)
        self._render_file_rows()

    def _clear_files(self) -> None:
        if self._running:
            return
        self.selected_files.clear()
        self.file_status.clear()
        self.output_map.clear()
        self._render_file_rows()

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

    def _set_result_style(self, kind: str) -> None:
        if kind == "success":
            self.result_card.configure(fg_color=_PALETTE["success_bg"], border_color=_PALETTE["success_border"])
            self.lbl_res_title.configure(text_color=_PALETTE["success_text"])
            self.lbl_res_detail.configure(text_color=_PALETTE["success_text"])
        elif kind == "error":
            self.result_card.configure(fg_color=_PALETTE["error_bg"], border_color=_PALETTE["error_border"])
            self.lbl_res_title.configure(text_color=_PALETTE["error_text"])
            self.lbl_res_detail.configure(text_color=_PALETTE["error_text"])
        else:
            self.result_card.configure(fg_color=_PALETTE["subtle_bg"], border_color=_PALETTE["card_border"])
            self.lbl_res_title.configure(text_color=_PALETTE["text"])
            self.lbl_res_detail.configure(text_color=_PALETTE["muted"])

    def _start_run(self) -> None:
        if self._running:
            return
        if not self.selected_files:
            messagebox.showwarning("請先選取檔案", "請先加入至少一個 Word（.docx）講稿。")
            return

        check_verses = self.var_check_verses.get()
        check_canto = self.var_check_canto.get()
        check_punct = self.var_check_punct.get()
        if not (check_verses or check_canto or check_punct):
            messagebox.showwarning("未選擇檢查項目", "請至少開啟一項檢查項目（經文、粵語或標點）。")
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
                    "有兩個以上不同資料夾的檔案同名，輸出到同一資料夾會互相覆蓋，請改用「原檔案資料夾」或分批處理。",
                )
                return

        self._running = True
        self.last_output = None
        self.output_map.clear()
        self._totals = Counter()
        self._files_done = 0
        for p in self.selected_files:
            self.file_status[p] = "等待中"
        self._render_file_rows()

        self.btn_run.configure(state="disabled")
        self.btn_open_file.configure(state="disabled")
        self.btn_open_dir.configure(state="disabled")
        self.progress.set(0.0)
        self.var_status.set(f"0 / {len(self.selected_files)}")
        self._set_result_style("neutral")
        self.var_result_title.set("正在檢查講稿，請稍候...")
        self.var_result_detail.set(
            "首次查詢新經文章節時會連線 rcuv.hkbs.org.hk 下載並快取經文"
            if (check_verses and not self.var_offline.get())
            else "正在進行本地檢查並產生批註檔"
        )
        self._clear_log()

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
                self._msg_queue.put(("progress", (idx, total, fpath)))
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
            f"  段落：{rep.paragraphs_checked} ｜ 經文出處：{rep.verse_citations_found} ｜ "
            f"問題：{len(rep.issues)}（經文 {counts['verse']} / 粵語 {counts['cantonese']} / 標點 {counts['punctuation']}）",
            "dim",
        )
        if rep.punctuation_fixed_count:
            self._append_log(f"  已自動修正全形標點：{rep.punctuation_fixed_count} 處（追蹤修訂）", "fixed")
        if rep.cantonese_fixed_count:
            self._append_log(f"  已自動修正粵語用字：{rep.cantonese_fixed_count} 處（追蹤修訂＋保留批註）", "fixed")
        if rep.output_path:
            self._append_log(f"  輸出檔案：{rep.output_path}", "dim")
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
                    idx, total, fpath = payload  # type: ignore[misc]
                    self.file_status[fpath] = "檢查中..."
                    self.var_status.set(f"{idx} / {total}：{fpath.name}")
                    self._render_file_rows()
                elif kind == "report":
                    fpath, out_path, rep = payload  # type: ignore[misc]
                    self.output_map[fpath] = out_path
                    self.file_status[fpath] = "已完成"
                    self._files_done += 1
                    total = max(1, len(self.selected_files))
                    self.progress.set(self._files_done / total)
                    counts = Counter(iss.category for iss in rep.issues)
                    self._totals["verse"] += counts["verse"]
                    self._totals["cantonese"] += counts["cantonese"]
                    self._totals["punctuation"] += counts["punctuation"]
                    self._totals["fixed_canto"] += rep.cantonese_fixed_count
                    self._totals["fixed_punct"] += rep.punctuation_fixed_count
                    self._render_file_rows()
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
            self._set_result_style("error")
            self.var_result_title.set("檢查時發生錯誤")
            self.var_result_detail.set(error_msg)
            self._append_log(f"執行時發生錯誤：{error_msg}", "error")
            messagebox.showerror("錯誤", error_msg)
            return

        self.last_output = last_out
        if last_out is not None and last_out.exists():
            self.btn_open_file.configure(state="normal")
            self.btn_open_dir.configure(state="normal")

        total_files = len(self.selected_files)
        self.progress.set(1.0)
        self.var_status.set(f"完成 ({self._files_done}/{total_files})")
        self._set_result_style("success")

        if self._files_done == 1 and last_out is not None:
            self.var_result_title.set(f"✓ 檢查完成！已產生 {last_out.name}")
        else:
            self.var_result_title.set(f"✓ 已完成檢查 {self._files_done} 份講稿！")
        self.var_result_detail.set(
            f"經文批註 {self._totals['verse']} ｜ "
            f"粵語建議 {self._totals['cantonese']}（已修訂 {self._totals['fixed_canto']}）｜ "
            f"標點問題 {self._totals['punctuation']}（已修訂 {self._totals['fixed_punct']}）"
        )
        self._append_log("全部檢查完成！", "ok")

    def _open_last_file(self) -> None:
        if self.last_output and self.last_output.exists():
            _open_path(self.last_output)

    def _open_last_dir(self) -> None:
        if self.last_output:
            _open_path(self.last_output.parent)


def main() -> int:
    _enable_windows_hidpi()
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    root = ctk.CTk()
    ScriptCheckerApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
