#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
底稿资料整理 — 图形界面入口。

双击 exe 后打开窗口：选择目标文件夹即可生成 A4 竖向汇总 PDF。
命令行用法（打包后仍可用）：
    底稿资料整理.exe "目标文件夹" [-o 输出目录] [--toc] [--footer] ...
"""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import traceback

import organize_to_pdf


class _QueueWriter:
    """把 print 输出转发到 GUI 日志队列。"""

    def __init__(self, q: "queue.Queue"):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(s)

    def flush(self):
        pass


class App:
    def __init__(self, root):
        import tkinter as tk
        from tkinter import ttk

        self.tk = tk
        self.ttk = ttk
        self.root = root
        root.title("底稿资料整理")
        root.geometry("780x600")
        root.minsize(680, 520)

        self.q: "queue.Queue" = queue.Queue()
        self.running = False
        self.last_output_dir = None

        pad = {"padx": 8, "pady": 4}
        main = ttk.Frame(root, padding=10)
        main.pack(fill="both", expand=True)

        # 目标文件夹
        row1 = ttk.Frame(main)
        row1.pack(fill="x", **pad)
        ttk.Label(row1, text="目标文件夹：").pack(side="left")
        self.target_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.target_var).pack(
            side="left", fill="x", expand=True, padx=6
        )
        ttk.Button(row1, text="浏览…", command=self.pick_target).pack(side="left")

        # 输出目录
        row2 = ttk.Frame(main)
        row2.pack(fill="x", **pad)
        ttk.Label(row2, text="输出目录（可选）：").pack(side="left")
        self.outdir_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.outdir_var).pack(
            side="left", fill="x", expand=True, padx=6
        )
        ttk.Button(row2, text="浏览…", command=self.pick_outdir).pack(side="left")

        # 选项
        opts = ttk.LabelFrame(main, text="选项", padding=6)
        opts.pack(fill="x", **pad)
        self.toc_var = tk.BooleanVar(value=False)
        self.footer_var = tk.BooleanVar(value=False)
        self.norot_pdf_var = tk.BooleanVar(value=False)
        self.norot_img_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text="生成目录页", variable=self.toc_var).pack(
            side="left", padx=6
        )
        ttk.Checkbutton(opts, text="生成页脚（页码）", variable=self.footer_var).pack(
            side="left", padx=6
        )
        ttk.Checkbutton(
            opts, text="横向 PDF 页面不旋转", variable=self.norot_pdf_var
        ).pack(side="left", padx=6)
        ttk.Checkbutton(
            opts, text="横向图片不旋转", variable=self.norot_img_var
        ).pack(side="left", padx=6)

        # Office 转换引擎
        eng = ttk.Frame(main)
        eng.pack(fill="x", **pad)
        ttk.Label(eng, text="Office 转换引擎：").pack(side="left")
        self.engine_var = tk.StringVar(value="ms")
        ttk.Radiobutton(
            eng, text="微软 Office（默认，推荐）", value="ms", variable=self.engine_var
        ).pack(side="left", padx=6)
        ttk.Radiobutton(
            eng, text="自动（回退 LibreOffice）", value="auto", variable=self.engine_var
        ).pack(side="left", padx=6)
        ttk.Radiobutton(
            eng, text="LibreOffice", value="lo", variable=self.engine_var
        ).pack(side="left", padx=6)

        # 按钮
        btns = ttk.Frame(main)
        btns.pack(fill="x", **pad)
        self.start_btn = ttk.Button(btns, text="开始整理", command=self.start)
        self.start_btn.pack(side="left")
        self.open_btn = ttk.Button(
            btns, text="打开输出位置", command=self.open_output, state="disabled"
        )
        self.open_btn.pack(side="left", padx=6)
        self.status_var = tk.StringVar(value="请选择目标文件夹")
        ttk.Label(btns, textvariable=self.status_var).pack(side="left", padx=10)

        # 日志
        log_frame = ttk.LabelFrame(main, text="运行日志", padding=4)
        log_frame.pack(fill="both", expand=True, **pad)
        self.log_text = tk.Text(
            log_frame, wrap="word", height=18, state="disabled", font=("Consolas", 9)
        )
        scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---- 文件选择 ----
    def pick_target(self):
        from tkinter import filedialog

        d = filedialog.askdirectory(title="选择目标文件夹")
        if d:
            self.target_var.set(os.path.normpath(d))

    def pick_outdir(self):
        from tkinter import filedialog

        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.outdir_var.set(os.path.normpath(d))

    # ---- 日志 ----
    def append_log(self, s: str):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", s)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def poll(self):
        done = None
        try:
            while True:
                item = self.q.get_nowait()
                if isinstance(item, tuple) and item[0] == "done":
                    done = item[1]
                elif isinstance(item, tuple) and item[0] == "error":
                    self.append_log(item[1])
                    done = 1
                else:
                    self.append_log(item)
        except queue.Empty:
            pass
        if done is not None:
            self.running = False
            self.start_btn.configure(state="normal")
            self.status_var.set("完成" if done == 0 else f"结束（代码 {done}）")
            self.root.after(50, lambda: self.finish(done))
            return
        self.root.after(100, self.poll)

    def finish(self, rc: int):
        from tkinter import messagebox

        if rc == 0:
            msg = "整理完成。\n\n输出位置：\n" + (self.last_output_dir or "")
            messagebox.showinfo("底稿资料整理", msg)
        else:
            messagebox.showwarning(
                "底稿资料整理", f"处理结束，但有错误（代码 {rc}）。\n请查看运行日志。"
            )

    # ---- 运行 ----
    def start(self):
        from tkinter import messagebox

        if self.running:
            return
        target = self.target_var.get().strip().strip('"')
        if not target or not os.path.isdir(target):
            messagebox.showwarning("底稿资料整理", "请选择有效的目标文件夹。")
            return
        argv = [target]
        outdir = self.outdir_var.get().strip().strip('"')
        if outdir:
            argv += ["-o", outdir]
        argv += ["--engine", self.engine_var.get()]
        if self.toc_var.get():
            argv.append("--toc")
        if self.footer_var.get():
            argv.append("--footer")
        if self.norot_pdf_var.get():
            argv.append("--no-rotate-pdf")
        if self.norot_img_var.get():
            argv.append("--no-rotate-images")

        self.last_output_dir = os.path.normpath(outdir) if outdir else os.path.normpath(target)
        self.running = True
        self.start_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.status_var.set("正在整理…")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self.append_log(" ".join(argv) + "\n\n")

        t = threading.Thread(target=self._work, args=(argv,), daemon=True)
        t.start()
        self.root.after(100, self.poll)

    def _work(self, argv):
        old_out, old_err = sys.stdout, sys.stderr
        writer = _QueueWriter(self.q)
        sys.stdout = writer
        sys.stderr = writer
        rc = 1
        try:
            rc = organize_to_pdf.main(argv)
        except SystemExit as e:
            try:
                rc = int(e.code) if e.code is not None else 0
            except Exception:
                rc = 1
        except Exception:
            self.q.put(("error", "\n" + traceback.format_exc()))
            rc = 1
        finally:
            sys.stdout, sys.stderr = old_out, old_err
            self.q.put(("done", rc))

    # ---- 其他 ----
    def open_output(self):
        d = self.last_output_dir
        if not d or not os.path.isdir(d):
            return
        try:
            if sys.platform == "win32":
                os.startfile(d)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", d])
            else:
                subprocess.Popen(["xdg-open", d])
        except Exception as e:
            from tkinter import messagebox

            messagebox.showwarning("底稿资料整理", f"无法打开目录：{e}")

    def on_close(self):
        if self.running:
            from tkinter import messagebox

            if not messagebox.askyesno("底稿资料整理", "正在处理中，确定要退出吗？"):
                return
        self.root.destroy()


def _enable_dpi_awareness():
    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:
            pass


def _fix_std_streams():
    # 打包为无控制台程序时 sys.stdout / sys.stderr 可能为 None
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")


def main():
    _fix_std_streams()
    # 带命令行参数时按命令行模式运行（便于脚本调用 / 自动化测试）
    if len(sys.argv) > 1:
        return organize_to_pdf.main(sys.argv[1:])

    _enable_dpi_awareness()
    import tkinter as tk

    root = tk.Tk()
    try:
        style = tk.ttk.Style(root)
        style.theme_use("vista")
    except Exception:
        pass
    App(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
