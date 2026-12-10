#!/usr/bin/env python3
"""Simple desktop GUI for checking .docx church scripts (RCUV1 神版 only, outputs *-chked.docx)."""

from __future__ import annotations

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
from checker.rcuv import RcuvClient
from checker.report import format_terminal_report
from script_check import process_file


OUTPUT_SUFFIX = "-chked"
BIBLE_VERSION = "RCUV1"


def _open_path(target: Path) -> None:
    if os.name == "nt":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def collect_docx_from_folder(folder: Path) -> list[Path]:
    files: list[Path] = []
    for child in sorted(folder.iterdir()):
        if (
            child.is_file()
            and child.suffix.lower() == ".docx"
            and not child.stem.endswith("-chked")
            and not child.stem.endswith("-approved")
            and not child.stem.endswith(".checked")
            and not child.name.startswith("~$")
        ):
            files.append(child)
    return files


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
    """Tkinter GUI tailored for Windows co-workers (.docx only, RCUV1, *-chked.docx)."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("教會講稿檢查工具（和合本修訂版・神版）")
        scale = 1.0
        if os.name == "nt":
            try:
                scale = max(1.0, root.winfo_fpixels("1i") / 96.0)
            except Exception:
                scale = 1.0
        self.root.geometry(f"{int(780 * scale)}x{int(600 * scale)}")
        self.root.minsize(int(640 * scale), int(480 * scale))

        self.selected_files: list[Path] = []
        self.last_output: Optional[Path] = None
        self._msg_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._running = False

        self.var_fix_punct = tk.BooleanVar(value=True)
        self.var_fix_canto = tk.BooleanVar(value=True)
        self.var_strict_verse = tk.BooleanVar(value=False)
        self.var_offline = tk.BooleanVar(value=False)
        self.var_author = tk.StringVar(value="Script Checker")
        self.var_files_summary = tk.StringVar(value="尚未選擇任何 .docx 檔案")

        self._build_ui()
        self.root.after(120, self._poll_queue)

    def _build_ui(self) -> None:
        pad = {"padx": 12, "pady": 6}

        top_frame = ttk.LabelFrame(self.root, text="1. 選擇要檢查的 Word 講稿（.docx）", padding=10)
        top_frame.pack(fill="x", **pad)

        btn_row = ttk.Frame(top_frame)
        btn_row.pack(fill="x")
        ttk.Button(btn_row, text="選擇 .docx 檔案...", command=self._choose_files).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="選擇整個資料夾...", command=self._choose_folder).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="清除選擇", command=self._clear_files).pack(side="left")

        ttk.Label(top_frame, textvariable=self.var_files_summary, wraplength=700).pack(
            anchor="w", pady=(8, 0)
        )

        opt_frame = ttk.LabelFrame(self.root, text="2. 檢查選項（固定使用《和合本修訂版》神版，輸出 *-chked.docx）", padding=10)
        opt_frame.pack(fill="x", **pad)

        ttk.Checkbutton(
            opt_frame,
            text="自動修正中文全形標點（以追蹤修訂標示）",
            variable=self.var_fix_punct,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_frame,
            text="自動修正粵語用字（以追蹤修訂標示，並保留批註方便拒絕修改）",
            variable=self.var_fix_canto,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_frame,
            text="嚴謹經文模式（抓不到引文時不附上標準經文對照）",
            variable=self.var_strict_verse,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_frame,
            text="離線模式（只使用先前已快取的經文）",
            variable=self.var_offline,
        ).pack(anchor="w", pady=2)

        author_row = ttk.Frame(opt_frame)
        author_row.pack(fill="x", pady=(6, 0))
        ttk.Label(author_row, text="批註／修訂顯示名稱：").pack(side="left")
        ttk.Entry(author_row, textvariable=self.var_author, width=24).pack(side="left")

        action_frame = ttk.Frame(self.root)
        action_frame.pack(fill="x", padx=12, pady=4)

        self.btn_run = ttk.Button(action_frame, text="開始檢查並產生 *-chked.docx", command=self._start_run)
        self.btn_run.pack(side="left", padx=(0, 8))

        self.btn_open_file = ttk.Button(
            action_frame, text="開啟結果檔案", command=self._open_last_file, state="disabled"
        )
        self.btn_open_file.pack(side="left", padx=(0, 8))

        self.btn_open_dir = ttk.Button(
            action_frame, text="開啟輸出資料夾", command=self._open_last_dir, state="disabled"
        )
        self.btn_open_dir.pack(side="left")

        self.progress = ttk.Progressbar(action_frame, mode="indeterminate", length=160)
        self.progress.pack(side="right")

        log_frame = ttk.LabelFrame(self.root, text="3. 檢查結果", padding=8)
        log_frame.pack(fill="both", expand=True, **pad)

        self.log_box = scrolledtext.ScrolledText(
            log_frame,
            wrap="word",
            font=("Microsoft JhengHei UI", 10) if os.name == "nt" else None,
        )
        self.log_box.pack(fill="both", expand=True)
        self.log_box.configure(state="disabled")

    def _choose_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="選擇 .docx 講稿",
            filetypes=[("Word 文件 (*.docx)", "*.docx")],
        )
        if paths:
            self.selected_files = [Path(p) for p in paths if p.lower().endswith(".docx")]
            self._refresh_file_label()

    def _choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="選擇包含 .docx 講稿的資料夾")
        if folder:
            self.selected_files = collect_docx_from_folder(Path(folder))
            self._refresh_file_label()
            if not self.selected_files:
                messagebox.showinfo("提示", "這個資料夾裡沒有可檢查的 .docx 檔案。")

    def _clear_files(self) -> None:
        self.selected_files = []
        self._refresh_file_label()

    def _refresh_file_label(self) -> None:
        if not self.selected_files:
            self.var_files_summary.set("尚未選擇任何 .docx 檔案")
        elif len(self.selected_files) == 1:
            self.var_files_summary.set(f"已選取：{self.selected_files[0]}")
        else:
            names = "、".join(p.name for p in self.selected_files[:4])
            more = f" 等共 {len(self.selected_files)} 個檔案" if len(self.selected_files) > 4 else f"（共 {len(self.selected_files)} 個檔案）"
            self.var_files_summary.set(f"已選取：{names}{more}")

    def _append_log(self, text: str) -> None:
        self.log_box.configure(state="normal")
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
            messagebox.showwarning("請先選取檔案", "請先選擇至少一個 .docx 檔案或資料夾。")
            return

        self._running = True
        self.last_output = None
        self.btn_run.configure(state="disabled")
        self.btn_open_file.configure(state="disabled")
        self.btn_open_dir.configure(state="disabled")
        self.progress.start(12)
        self._clear_log()
        self._append_log("正在檢查中，第一次查閱新章節時會連線 rcuv.hkbs.org.hk...\n")

        worker = threading.Thread(
            target=self._run_worker,
            args=(
                list(self.selected_files),
                self.var_fix_punct.get(),
                self.var_fix_canto.get(),
                "strict" if self.var_strict_verse.get() else "assist",
                self.var_offline.get(),
                self.var_author.get().strip() or "Script Checker",
            ),
            daemon=True,
        )
        worker.start()

    def _run_worker(
        self,
        files: list[Path],
        fix_punct: bool,
        fix_canto: bool,
        verse_mode: str,
        offline: bool,
        author: str,
    ) -> None:
        try:
            canto_checker = CantoneseChecker()
            rcuv_client = RcuvClient(version=BIBLE_VERSION, offline=offline)
            last_out: Optional[Path] = None

            for fpath in files:
                out_path = fpath.with_name(f"{fpath.stem}{OUTPUT_SUFFIX}{fpath.suffix}")
                rep = process_file(
                    input_path=fpath,
                    output_path=out_path,
                    cantonese_checker=canto_checker,
                    rcuv_client=rcuv_client,
                    check_punct=True,
                    fix_punctuation=fix_punct,
                    author=author,
                    verse_mode=verse_mode,
                    fix_cantonese=fix_canto,
                )
                last_out = out_path
                self._msg_queue.put(("log", format_terminal_report(rep, use_color=False) + "\n"))

            self._msg_queue.put(("done", last_out))
        except Exception as exc:
            self._msg_queue.put(("error", str(exc)))

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self._msg_queue.get_nowait()
                if kind == "log":
                    self._append_log(str(payload))
                elif kind == "done":
                    self._finish_run(payload if isinstance(payload, Path) else None, None)
                elif kind == "error":
                    self._finish_run(None, str(payload))
        except queue.Empty:
            pass
        self.root.after(120, self._poll_queue)

    def _finish_run(self, last_out: Optional[Path], error_msg: Optional[str]) -> None:
        self._running = False
        self.progress.stop()
        self.btn_run.configure(state="normal")
        if error_msg:
            self._append_log(f"執行時發生錯誤：{error_msg}")
            messagebox.showerror("錯誤", error_msg)
            return
        self.last_output = last_out
        if last_out is not None and last_out.exists():
            self.btn_open_file.configure(state="normal")
            self.btn_open_dir.configure(state="normal")
        self._append_log("全部檢查完成！")

    def _open_last_file(self) -> None:
        if self.last_output and self.last_output.exists():
            _open_path(self.last_output)

    def _open_last_dir(self) -> None:
        if self.last_output:
            _open_path(self.last_output.parent)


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
