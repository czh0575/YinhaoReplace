# -*- coding: utf-8 -*-
"""
图形界面入口（tkinter）。

功能：
  - 选择一个或多个 docx 文件 / 文件夹
  - 选择字体策略（按引号内文字 / 统一字体 / 段落正文字体）
  - 指定输出方式（另存为 / 原地覆盖 / 输出到指定目录）
  - 实时日志与统计
"""

from __future__ import annotations

import os
import queue
import sys
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .core import FixOptions, FixReport
from .docx_io import fix_docx
from .fonts import COMMON_CN_FONTS


class QuoteFixerApp:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Word 中文引号字体修复工具")
        self.root.geometry("860x680")
        self.root.minsize(760, 600)

        self.files: list = []
        self.msg_queue: "queue.Queue[str]" = queue.Queue()
        self.worker: threading.Thread | None = None
        self._running = False

        self._build_ui()
        self.root.after(100, self._poll_queue)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        pad = 10

        # ---- 文件区 ----
        file_frame = ttk.LabelFrame(self.root, text=" 1. 选择文档 ")
        file_frame.pack(fill="x", padx=pad, pady=(pad, 4))

        btn_row = ttk.Frame(file_frame)
        btn_row.pack(fill="x", padx=6, pady=4)

        ttk.Button(btn_row, text="添加文件…", command=self._add_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="添加文件夹…", command=self._add_folder).pack(side="left", padx=2)
        ttk.Button(btn_row, text="移除选中", command=self._remove_selected).pack(side="left", padx=2)
        ttk.Button(btn_row, text="清空", command=self._clear_files).pack(side="left", padx=2)

        list_frame = ttk.Frame(file_frame)
        list_frame.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        self.listbox = tk.Listbox(list_frame, height=7, selectmode="extended")
        scroll = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        # ---- 策略区 ----
        opt_frame = ttk.LabelFrame(self.root, text=" 2. 引号字体策略 ")
        opt_frame.pack(fill="x", padx=pad, pady=4)

        self.strategy = tk.StringVar(value="auto")
        self.unified_font = tk.StringVar(value="宋体")
        self.handle_single = tk.BooleanVar(value=True)
        self.handle_straight = tk.BooleanVar(value=False)
        self.keep_format = tk.BooleanVar(value=True)

        row1 = ttk.Frame(opt_frame)
        row1.pack(fill="x", padx=8, pady=4)

        ttk.Radiobutton(row1, text="按引号内文字自动匹配（推荐）",
                        variable=self.strategy, value="auto").pack(side="left", padx=(0, 16))
        ttk.Radiobutton(row1, text="统一使用指定字体：",
                        variable=self.strategy, value="unify").pack(side="left")
        self.font_combo = ttk.Combobox(row1, textvariable=self.unified_font,
                                       values=COMMON_CN_FONTS, width=16)
        self.font_combo.pack(side="left", padx=(4, 0))

        row2 = ttk.Frame(opt_frame)
        row2.pack(fill="x", padx=8, pady=4)

        ttk.Radiobutton(row2, text="跟随所在段落的正文字体",
                        variable=self.strategy, value="para").pack(side="left", padx=(0, 16))
        ttk.Checkbutton(row2, text="处理单引号 ‘’", variable=self.handle_single).pack(side="left", padx=8)
        ttk.Checkbutton(row2, text="处理半角直引号 \" '", variable=self.handle_straight).pack(side="left", padx=8)
        ttk.Checkbutton(row2, text="保留字号/颜色等格式", variable=self.keep_format).pack(side="left", padx=8)

        # ---- 输出区 ----
        out_frame = ttk.LabelFrame(self.root, text=" 3. 输出方式 ")
        out_frame.pack(fill="x", padx=pad, pady=4)

        self.out_mode = tk.StringVar(value="suffix")
        row3 = ttk.Frame(out_frame)
        row3.pack(fill="x", padx=8, pady=4)

        ttk.Radiobutton(row3, text="另存为（原名_fixed.docx）",
                        variable=self.out_mode, value="suffix").pack(side="left", padx=(0, 12))
        ttk.Radiobutton(row3, text="原地覆盖原文件",
                        variable=self.out_mode, value="inplace").pack(side="left", padx=12)
        ttk.Radiobutton(row3, text="输出到指定目录：",
                        variable=self.out_mode, value="dir").pack(side="left", padx=12)

        self.out_dir = tk.StringVar()
        row4 = ttk.Frame(out_frame)
        row4.pack(fill="x", padx=8, pady=(0, 6))
        self.out_entry = ttk.Entry(row4, textvariable=self.out_dir)
        self.out_entry.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(row4, text="浏览…", command=self._pick_outdir).pack(side="right")

        # ---- 运行区 ----
        run_frame = ttk.Frame(self.root)
        run_frame.pack(fill="x", padx=pad, pady=4)

        self.start_btn = ttk.Button(run_frame, text="开始修复", command=self._start)
        self.start_btn.pack(side="left", padx=2)
        self.cancel_btn = ttk.Button(run_frame, text="停止", command=self._cancel,
                                     state="disabled")
        self.cancel_btn.pack(side="left", padx=2)
        ttk.Button(run_frame, text="打开输出文件夹", command=self._open_outdir).pack(side="left", padx=2)

        self.progress = ttk.Progressbar(run_frame, mode="determinate", length=200)
        self.progress.pack(side="right", padx=4)

        # ---- 日志区 ----
        log_frame = ttk.LabelFrame(self.root, text=" 日志 ")
        log_frame.pack(fill="both", expand=True, padx=pad, pady=(4, pad))

        self.log = tk.Text(log_frame, height=12, wrap="word", state="disabled")
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll.pack(side="right", fill="y")

        self.status = ttk.Label(self.root, text="就绪", anchor="w")
        self.status.pack(fill="x", padx=pad, pady=(0, 4))

    # ------------------------------------------------------------------
    def _log(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # ------------------------------------------------------------------
    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择 Word 文档",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        for p in paths:
            if p not in self.files:
                self.files.append(p)
        self._refresh_list()

    def _add_folder(self) -> None:
        d = filedialog.askdirectory(title="选择文件夹")
        if not d:
            return
        found = []
        for root, _dirs, files in os.walk(d):
            for f in sorted(files):
                if f.lower().endswith(".docx") and not f.startswith("~$"):
                    found.append(os.path.join(root, f))
        for p in found:
            if p not in self.files:
                self.files.append(p)
        self._refresh_list()

    def _remove_selected(self) -> None:
        for idx in reversed(self.listbox.curselection()):
            del self.files[idx]
        self._refresh_list()

    def _clear_files(self) -> None:
        self.files = []
        self._refresh_list()

    def _refresh_list(self) -> None:
        self.listbox.delete(0, "end")
        for p in self.files:
            self.listbox.insert("end", p)
        self.status.config(text="已选择 %d 个文件" % len(self.files))

    def _pick_outdir(self) -> None:
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.out_dir.set(d)

    def _open_outdir(self) -> None:
        target = self.out_dir.get().strip()
        if not target:
            target = os.path.dirname(self.files[0]) if self.files else os.getcwd()
        try:
            os.startfile(target)  # type: ignore[attr-defined]
        except Exception:
            messagebox.showinfo("提示", "输出目录：%s" % target)

    # ------------------------------------------------------------------
    def _build_options(self) -> FixOptions:
        return FixOptions(
            strategy=self.strategy.get(),
            unified_font=self.unified_font.get().strip() or "宋体",
            handle_single_quotes=self.handle_single.get(),
            handle_straight_quotes=self.handle_straight.get(),
            preserve_other_format=self.keep_format.get(),
        )

    def _start(self) -> None:
        if self._running:
            return
        if not self.files:
            messagebox.showwarning("提示", "请先添加要处理的文档")
            return
        if self.out_mode.get() == "dir" and not self.out_dir.get().strip():
            messagebox.showwarning("提示", "请选择输出目录")
            return

        self._running = True
        self.start_btn.configure(state="disabled")
        self.cancel_btn.configure(state="normal")
        self.progress["value"] = 0
        self._log("=" * 52)
        self._log("开始处理 %d 个文件……" % len(self.files))

        self.worker = threading.Thread(target=self._worker_main, daemon=True)
        self.worker.start()

    def _cancel(self) -> None:
        if self._running:
            self._running = False
            self._log("已请求停止，当前文件处理完后结束。")

    # ------------------------------------------------------------------
    def _worker_main(self) -> None:
        options = self._build_options()
        files = list(self.files)
        total_report = FixReport()
        ok = 0
        fail = 0

        for i, src in enumerate(files):
            if not self._running:
                self.msg_queue.put(("log", "已停止。"))
                break
            try:
                dst = self._compute_dst(src)
                report, dst = fix_docx(src, dst, options)
                total_report.merge(report)
                ok += 1
                self.msg_queue.put(("log", "✓ %s → %s\n    引号 %d 个，修复 %d 个"
                                    % (os.path.basename(src), os.path.basename(dst),
                                       report.total_quotes, report.fixed_quotes)))
                if report.by_font:
                    dist = "，".join("%s×%d" % (k, v)
                                     for k, v in sorted(report.by_font.items(),
                                                        key=lambda kv: -kv[1])[:6])
                    self.msg_queue.put(("log", "    字体分布：%s" % dist))
            except Exception as exc:
                fail += 1
                self.msg_queue.put(("log", "✗ %s 处理失败：%s" % (os.path.basename(src), exc)))
                self.msg_queue.put(("log", traceback.format_exc(limit=3)))
            finally:
                self.msg_queue.put(("progress", (i + 1) / len(files) * 100))

        self.msg_queue.put(("log", "-" * 52))
        self.msg_queue.put(("log", "完成：成功 %d，失败 %d；共检测引号 %d，修复 %d"
                            % (ok, fail, total_report.total_quotes, total_report.fixed_quotes)))
        self.msg_queue.put(("done", (ok, fail)))

    def _compute_dst(self, src: str) -> str:
        mode = self.out_mode.get()
        if mode == "inplace":
            return src
        if mode == "dir":
            d = self.out_dir.get().strip()
            base = os.path.splitext(os.path.basename(src))[0]
            os.makedirs(d, exist_ok=True)
            return os.path.join(d, base + "_fixed.docx")
        base, ext = os.path.splitext(src)
        return base + "_fixed" + ext

    # ------------------------------------------------------------------
    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "progress":
                    self.progress["value"] = payload
                elif kind == "done":
                    ok, fail = payload
                    self._running = False
                    self.start_btn.configure(state="normal")
                    self.cancel_btn.configure(state="disabled")
                    self.status.config(text="完成：成功 %d，失败 %d" % (ok, fail))
                    if fail:
                        messagebox.showwarning("完成", "成功 %d 个，失败 %d 个，详见日志。" % (ok, fail))
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _on_close(self) -> None:
        self._running = False
        self.root.destroy()

    def run(self) -> None:
        self.root.mainloop()


def main() -> int:
    try:
        app = QuoteFixerApp()
    except Exception as exc:
        print("无法启动图形界面：%s" % exc, file=sys.stderr)
        return 1
    app.run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
