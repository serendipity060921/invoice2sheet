#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一键生成报销单 —— 图形界面

用法：双击桌面快捷方式
     1. 选择放票据的文件夹（PDF 平铺即可，不用分月份）
     2. 选择输出文件夹、填文件名（会记住上次的选择）
     3. 点「生成 Excel」
"""
import json
import glob
import os
import queue
import subprocess
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

BASE = Path(__file__).parent
sys.path.insert(0, str(BASE))
import scan_folder  # noqa: E402

APP_TITLE = "打车费报销单生成器"
PAD = 12
CONFIG = BASE / "config.json"
DEFAULT_NAME = "打车费报销单.xlsx"
DEFAULT_INPUT = BASE.parent / "票据"        # 票据文件夹
DEFAULT_OUTDIR = BASE.parent / "报销单"     # 生成的 Excel 放这里


# ---------------------------------------------------------------- 配置 --
def load_config():
    try:
        return json.loads(CONFIG.read_text(encoding="utf-8"))
    except Exception:                       # noqa: BLE001
        return {}


def save_config(data):
    try:
        CONFIG.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:                       # noqa: BLE001
        pass


def _find_wps():
    """找 WPS 表格 et.exe（取版本号最大的那个）"""
    patterns = [
        os.path.expandvars(r"%LOCALAPPDATA%\Kingsoft\WPS Office\*\office6\et.exe"),
        os.path.expandvars(r"%ProgramFiles%\WPS Office\*\office6\et.exe"),
        os.path.expandvars(r"%ProgramFiles(x86)%\WPS Office\*\office6\et.exe"),
    ]
    for pat in patterns:
        hits = sorted(glob.glob(pat))
        if hits:
            return hits[-1]
    return None


def launch_file(path):
    """
    打开文件，依次尝试：系统默认程序 -> WPS -> 在资源管理器里定位。
    返回 (是否成功, 用了哪种方式)
    """
    # 1) 系统默认程序
    try:
        os.startfile(path)                  # noqa: S606
        return True, "默认程序"
    except Exception:                       # noqa: BLE001
        pass

    # 2) WPS（很多机器默认关联指向 Excel，但 Excel 没激活会启动失败）
    wps = _find_wps()
    if wps:
        try:
            subprocess.Popen([wps, path])
            return True, "WPS"
        except Exception:                   # noqa: BLE001
            pass

    # 3) 退而求其次：打开所在文件夹并选中文件
    try:
        subprocess.Popen(["explorer", f"/select,{path}"])
        return True, "资源管理器"
    except Exception:                       # noqa: BLE001
        pass

    return False, None


class App:
    def __init__(self, root):
        self.root = root
        self.queue = queue.Queue()
        self.running = False
        self.last_output = None

        root.title(APP_TITLE)
        root.geometry("780x600")
        root.minsize(700, 480)

        self._build_ui()
        self._restore()
        self.root.after(100, self._drain_queue)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ------------------------------------------------------------ UI --
    def _build_ui(self):
        top = tk.Frame(self.root, padx=PAD, pady=PAD)
        top.pack(fill="x")
        top.columnconfigure(1, weight=1)

        # 票据文件夹
        tk.Label(top, text="票据文件夹", anchor="w").grid(row=0, column=0, sticky="w", pady=5)
        self.var_input = tk.StringVar()
        tk.Entry(top, textvariable=self.var_input, state="readonly").grid(
            row=0, column=1, sticky="we", padx=8, pady=5)
        tk.Button(top, text="选择…", width=8, command=self.choose_input).grid(row=0, column=2, pady=5)

        # 输出文件夹
        tk.Label(top, text="输出文件夹", anchor="w").grid(row=1, column=0, sticky="w", pady=5)
        self.var_outdir = tk.StringVar()
        tk.Entry(top, textvariable=self.var_outdir, state="readonly").grid(
            row=1, column=1, sticky="we", padx=8, pady=5)
        tk.Button(top, text="选择…", width=8, command=self.choose_outdir).grid(row=1, column=2, pady=5)

        # 文件名
        tk.Label(top, text="文件名", anchor="w").grid(row=2, column=0, sticky="w", pady=5)
        self.var_name = tk.StringVar(value=DEFAULT_NAME)
        tk.Entry(top, textvariable=self.var_name).grid(
            row=2, column=1, sticky="we", padx=8, pady=5)
        tk.Label(top, text=".xlsx 可省略", fg="#888").grid(row=2, column=2, sticky="w")

        # 操作按钮
        btns = tk.Frame(self.root, padx=PAD)
        btns.pack(fill="x")
        self.btn_run = tk.Button(btns, text="生成 Excel", height=2, command=self.start)
        self.btn_run.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.btn_open = tk.Button(btns, text="打开生成的表格", height=2, width=16,
                                  state="disabled", command=self.open_output)
        self.btn_open.pack(side="left")

        # 日志
        frame = tk.Frame(self.root, padx=PAD, pady=PAD)
        frame.pack(fill="both", expand=True)
        tk.Label(frame, text="运行日志", anchor="w").pack(fill="x")
        self.log = scrolledtext.ScrolledText(frame, height=16, wrap="word",
                                             state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True)

        self.status = tk.StringVar(value="请先选择票据文件夹")
        tk.Label(self.root, textvariable=self.status, anchor="w",
                 relief="sunken", padx=8).pack(fill="x", side="bottom")

    def _restore(self):
        cfg = load_config()
        if cfg.get("input") and os.path.isdir(cfg["input"]):
            self.var_input.set(cfg["input"])
        elif DEFAULT_INPUT.is_dir():
            self.var_input.set(str(DEFAULT_INPUT))
        if cfg.get("outdir") and os.path.isdir(cfg["outdir"]):
            self.var_outdir.set(cfg["outdir"])
        elif DEFAULT_OUTDIR.is_dir():
            self.var_outdir.set(str(DEFAULT_OUTDIR))
        if cfg.get("name"):
            self.var_name.set(cfg["name"])
        if self.var_input.get():
            self.status.set(f"票据：{self.var_input.get()}  →  输出：{self.var_outdir.get()}")

    # ------------------------------------------------------- 选择路径 --
    def choose_input(self):
        d = filedialog.askdirectory(title="选择放票据的文件夹")
        if not d:
            return
        self.var_input.set(d)
        if not self.var_outdir.get():           # 输出默认跟输入同目录
            self.var_outdir.set(d)
        self.status.set(f"已选择票据文件夹：{d}")

    def choose_outdir(self):
        d = filedialog.askdirectory(title="选择 Excel 输出的文件夹")
        if not d:
            return
        self.var_outdir.set(d)
        self.status.set(f"已选择输出文件夹：{d}")

    # ------------------------------------------------------------ 运行 --
    def _resolve_output(self):
        src = self.var_input.get().strip()
        outdir = self.var_outdir.get().strip() or src
        name = self.var_name.get().strip() or DEFAULT_NAME
        if not name.lower().endswith(".xlsx"):
            name += ".xlsx"
        return src, str(Path(outdir) / name)

    def start(self):
        if self.running:
            return
        src, dst = self._resolve_output()
        if not src:
            messagebox.showwarning(APP_TITLE, "请先选择票据文件夹")
            return
        if not os.path.isdir(src):
            messagebox.showerror(APP_TITLE, f"票据文件夹不存在：\n{src}")
            return
        if not os.path.isdir(str(Path(dst).parent)):
            messagebox.showerror(APP_TITLE, f"输出文件夹不存在：\n{Path(dst).parent}")
            return

        save_config({"input": src, "outdir": str(Path(dst).parent),
                     "name": Path(dst).name})

        self.running = True
        self.btn_run.config(state="disabled", text="生成中…")
        self.btn_open.config(state="disabled")
        self._clear_log()
        self._log(f"票据文件夹：{src}")
        self._log(f"输出文件  ：{dst}\n")

        threading.Thread(target=self._worker, args=(src, dst), daemon=True).start()

    def _worker(self, src, dst):
        try:
            def log(msg=""):
                self.queue.put(("log", str(msg)))

            records = scan_folder.generate(src, dst, log=log)
            if records:
                self.queue.put(("done", (dst, len(records), sum(r["amount"] for r in records))))
            else:
                self.queue.put(("empty", dst))
        except Exception:                                   # noqa: BLE001
            self.queue.put(("error", traceback.format_exc()))

    # ------------------------------------------------------------ 队列 --
    def _drain_queue(self):
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "done":
                    dst, n, total = payload
                    self.last_output = dst
                    self._log(f"\n完成：{n} 笔，合计 {total:.2f} 元")
                    self.status.set(f"已生成：{dst}")
                    self.btn_open.config(state="normal")
                    self._finish()
                elif kind == "empty":
                    self._log("\n没有生成任何记录，请检查票据格式")
                    self.status.set("没有可用的票据")
                    self._finish()
                elif kind == "error":
                    self._log("\n[错误]\n" + payload)
                    self.status.set("出错了，详见日志")
                    self._finish()
        except queue.Empty:
            pass
        self.root.after(100, self._drain_queue)

    def _finish(self):
        self.running = False
        self.btn_run.config(state="normal", text="生成 Excel")

    # ------------------------------------------------------------ 杂项 --
    def _log(self, text):
        self.log.config(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def _clear_log(self):
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")

    def open_output(self):
        if not self.last_output or not os.path.exists(self.last_output):
            messagebox.showwarning(APP_TITLE, "还没有生成文件，或文件已被移动")
            return
        ok, how = launch_file(self.last_output)
        if not ok:
            messagebox.showinfo(
                APP_TITLE,
                "系统里没有能打开 xlsx 的程序。\n\n"
                f"文件已经生成在这里，请手动打开：\n{self.last_output}")
        elif how != "默认程序":
            self.status.set(f"已用 {how} 打开")

    def on_close(self):
        save_config({"input": self.var_input.get(),
                     "outdir": self.var_outdir.get(),
                     "name": self.var_name.get()})
        self.root.destroy()


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
