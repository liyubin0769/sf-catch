#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""顺丰香港网点抓取工具 - 图形界面版（双击即可使用）。

直接运行：python sf_hk_gui.py
打包后运行：双击「顺丰网点抓取.exe」
"""

from __future__ import annotations

import queue
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import sf_hk_scraper as sf


def app_dir() -> Path:
    """exe 所在目录；源码运行时为脚本所在目录。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("顺丰香港网点抓取工具  v1.0")
        self.root.geometry("780x680")
        self.root.minsize(700, 600)
        self.root.configure(bg="#F5F6F8")

        style = ttk.Style()
        style.configure("TFrame", background="#F5F6F8")
        style.configure("TLabelframe", background="#F5F6F8")
        style.configure("TLabelframe.Label", background="#F5F6F8", foreground="#C62828")
        style.configure("TCheckbutton", background="#F5F6F8")
        style.configure("TRadiobutton", background="#F5F6F8")

        self.queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.running = False

        self.var_store = tk.BooleanVar(value=True)
        self.var_locker = tk.BooleanVar(value=True)
        self.var_partner = tk.BooleanVar(value=True)
        self.var_section = tk.StringVar(value="2")
        self.var_regions = {name: tk.BooleanVar(value=name != "澳門")
                            for name in ("香港島", "九龍", "新界", "離島", "澳門")}
        self.var_xlsx = tk.BooleanVar(value=True)
        self.var_csv = tk.BooleanVar(value=True)
        self.var_json = tk.BooleanVar(value=True)
        self.var_out = tk.StringVar(value=str(app_dir() / "sf_data"))

        self._build_ui()
        self.root.after(120, self._drain_queue)

    def _build_ui(self) -> None:
        root = self.root

        header = tk.Frame(root, bg="#C62828", height=76)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header,
            text="顺丰香港网点数据抓取工具",
            font=("Microsoft YaHei UI", 18, "bold"),
            fg="white",
            bg="#C62828",
        ).pack(anchor="w", padx=20, pady=(12, 0))
        tk.Label(
            header,
            text="一键抓取顺丰站 / 自助柜 / 合作点地址，结果保存为 Excel 和 CSV",
            font=("Microsoft YaHei UI", 10),
            fg="#FFEBEE",
            bg="#C62828",
        ).pack(anchor="w", padx=20, pady=(2, 0))

        main = ttk.Frame(root, padding=12)
        main.pack(fill="both", expand=True)

        # 网点类型
        box1 = ttk.LabelFrame(main, text=" ① 选择要抓取的网点 ", padding=10)
        box1.pack(fill="x", pady=(0, 8))
        for text, var in (
            ("顺丰站地址", self.var_store),
            ("顺丰自助柜地址", self.var_locker),
            ("顺丰合作点地址（PDF）", self.var_partner),
        ):
            ttk.Checkbutton(box1, text=text, variable=var).pack(side="left", padx=(0, 22))

        # 合作点章节
        box2 = ttk.LabelFrame(main, text=" ② 合作点章节（仅勾选合作点时有效） ", padding=10)
        box2.pack(fill="x", pady=(0, 8))
        ttk.Radiobutton(
            box2,
            text="小型連鎖店及個體商店（默认，即截图中的 4 个地区）",
            variable=self.var_section,
            value="2",
        ).pack(anchor="w")
        ttk.Radiobutton(
            box2,
            text="全部章节（再加 OK便利店）",
            variable=self.var_section,
            value="all",
        ).pack(anchor="w")
        ttk.Radiobutton(
            box2, text="仅 OK便利店", variable=self.var_section, value="1"
        ).pack(anchor="w")

        # 地区
        box3 = ttk.LabelFrame(main, text=" ③ 地区筛选（默认只要香港 4 区；全不选 = 不筛选） ", padding=10)
        box3.pack(fill="x", pady=(0, 8))
        row = ttk.Frame(box3)
        row.pack(fill="x")
        for name in ("香港島", "九龍", "新界", "離島", "澳門"):
            ttk.Checkbutton(row, text=name, variable=self.var_regions[name]).pack(
                side="left", padx=(0, 24)
            )

        # 输出设置
        box4 = ttk.LabelFrame(main, text=" ④ 输出设置 ", padding=10)
        box4.pack(fill="x", pady=(0, 8))
        fmt_row = ttk.Frame(box4)
        fmt_row.pack(fill="x")
        ttk.Label(fmt_row, text="格式：").pack(side="left")
        for text, var in (("Excel (.xlsx)", self.var_xlsx), ("CSV (.csv)", self.var_csv),
                          ("JSON（按地区分组，原始表头）", self.var_json)):
            ttk.Checkbutton(fmt_row, text=text, variable=var).pack(side="left", padx=(4, 14))

        path_row = ttk.Frame(box4)
        path_row.pack(fill="x", pady=(8, 0))
        ttk.Label(path_row, text="保存到：").pack(side="left")
        ttk.Entry(path_row, textvariable=self.var_out).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(path_row, text="浏览…", command=self._choose_dir, width=8).pack(side="left")

        # 按钮区
        btn_row = ttk.Frame(main)
        btn_row.pack(fill="x", pady=(4, 8))
        self.start_btn = tk.Button(
            btn_row,
            text="▶  开始抓取",
            command=self._start,
            bg="#C62828",
            fg="white",
            activebackground="#B71C1C",
            activeforeground="white",
            font=("Microsoft YaHei UI", 11, "bold"),
            height=2,
            cursor="hand2",
        )
        self.start_btn.pack(side="left", fill="x", expand=True)
        ttk.Button(btn_row, text="打开结果文件夹", command=self._open_folder).pack(
            side="left", padx=(10, 0), ipady=10
        )
        ttk.Button(btn_row, text="清空日志", command=self._clear_log).pack(
            side="left", padx=(10, 0), ipady=10
        )

        # 日志
        box5 = ttk.LabelFrame(main, text=" 运行日志 ", padding=6)
        box5.pack(fill="both", expand=True)
        self.log_text = tk.Text(
            box5,
            height=12,
            font=("Consolas", 9),
            bg="white",
            fg="#263238",
            wrap="word",
            state="disabled",
        )
        scrollbar = ttk.Scrollbar(box5, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        self.status = tk.Label(
            root, text="就绪 · 点击「开始抓取」即可", anchor="w", bg="#ECEFF1",
            fg="#37474F", font=("Microsoft YaHei UI", 9),
        )
        self.status.pack(fill="x", side="bottom")

        self._append_log("使用步骤：① 选网点类型 → ② 选章节 → ③ 选地区 → ④ 选格式和保存位置 → 点「开始抓取」。")
        self._append_log("提示：JSON 默认按地区分组、字段名沿用网页原始繁体表头；CSV/Excel 仍为统一字段。")
        self._append_log("提示：首次运行需要联网；合作点章节会下载 5 个 PDF 并缓存在结果文件夹的 pdf_cache 里。")

    def _append_log(self, text: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", text + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _choose_dir(self) -> None:
        chosen = filedialog.askdirectory(initialdir=self.var_out.get() or str(app_dir()))
        if chosen:
            self.var_out.set(chosen)

    def _open_folder(self) -> None:
        path = Path(self.var_out.get())
        if not path.exists():
            messagebox.showinfo("提示", f"文件夹还不存在：\n{path}\n请先抓取一次。")
            return
        try:
            if sys.platform == "win32":
                import os
                os.startfile(str(path))  # noqa: S606 - Windows 打开文件夹
            elif sys.platform == "darwin":
                import subprocess
                subprocess.run(["open", str(path)], check=False)
            else:
                import subprocess
                subprocess.run(["xdg-open", str(path)], check=False)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开", str(exc))

    def _start(self) -> None:
        if self.running:
            return
        types = []
        if self.var_store.get():
            types.append("store")
        if self.var_locker.get():
            types.append("locker")
        if self.var_partner.get():
            types.append("partner")
        if not types:
            messagebox.showwarning("未选择", "请至少勾选一种网点类型。")
            return

        formats = []
        if self.var_xlsx.get():
            formats.append("xlsx")
        if self.var_csv.get():
            formats.append("csv")
        if self.var_json.get():
            formats.append("json")
        if not formats:
            messagebox.showwarning("未选择", "请至少勾选一种输出格式。")
            return

        regions = [name for name, var in self.var_regions.items() if var.get()]
        sections = [self.var_section.get()]

        self.running = True
        self.start_btn.configure(state="disabled", text="抓取中…请稍候")
        self.status.configure(text="正在抓取，请勿关闭窗口…")
        self._clear_log()

        def worker() -> None:
            try:
                sf.set_log_callback(lambda msg: self.queue.put(("log", msg)))
                rows, status = sf.run_scrape(
                    types=types,
                    sections=sections,
                    regions=regions,
                    formats=formats,
                    out_dir=Path(self.var_out.get()),
                )
                self.queue.put(("done", (status, len(rows), str(Path(self.var_out.get()).resolve()))))
            except Exception:  # noqa: BLE001
                self.queue.put(("error", traceback.format_exc()))
            finally:
                sf.set_log_callback(None)

        threading.Thread(target=worker, daemon=True).start()

    def _drain_queue(self) -> None:
        while True:
            try:
                kind, payload = self.queue.get_nowait()
            except queue.Empty:
                break
            if kind == "log":
                self._append_log(str(payload))
            elif kind == "done":
                status, count, out = payload  # type: ignore[misc]
                self.running = False
                self.start_btn.configure(state="normal", text="▶  开始抓取")
                if status == 0:
                    self.status.configure(text=f"完成 · 共 {count} 条记录")
                    if messagebox.askyesno(
                        "抓取完成",
                        f"共抓取 {count} 条记录，已保存到：\n{out}\n\n现在打开结果文件夹吗？",
                    ):
                        self._open_folder()
                else:
                    self.status.configure(text="未完成 · 没有抓取到数据")
                    messagebox.showwarning(
                        "未完成", "没有抓取到数据。可能是网络问题或页面改版，请查看日志。"
                    )
            elif kind == "error":
                self.running = False
                self.start_btn.configure(state="normal", text="▶  开始抓取")
                self.status.configure(text="出错 · 请查看日志")
                self._append_log("[错误] " + str(payload))
                messagebox.showerror("抓取出错", "发生错误，详情见运行日志。")
        self.root.after(120, self._drain_queue)


def selftest() -> int:
    """打包后用 --selftest 验证关键依赖是否完整（无窗口）。"""
    import io
    import tempfile

    marker = Path(tempfile.gettempdir()) / "sf_gui_selftest.txt"
    try:
        from openpyxl import Workbook
        from pypdf import PdfReader, PdfWriter

        workbook = Workbook()
        workbook.active["A1"] = "test"
        workbook.save(str(marker.with_suffix(".xlsx")))

        writer = PdfWriter()
        writer.add_blank_page(width=200, height=200)
        buffer = io.BytesIO()
        writer.write(buffer)
        buffer.seek(0)
        assert len(PdfReader(buffer).pages) == 1
        marker.write_text("OK", encoding="utf-8")
        return 0
    except Exception as exc:  # noqa: BLE001
        marker.write_text("FAIL: " + repr(exc), encoding="utf-8")
        return 1


def main() -> None:
    if "--selftest" in sys.argv:
        raise SystemExit(selftest())
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
