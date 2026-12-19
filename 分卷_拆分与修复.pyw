"""双击启动分卷。请将本文件与四个 Python 模块放在同一目录。"""
import sys
from tkinter import messagebox

if __name__ == "__main__":
    try:
        from splitter import gui, run_cli
    except ImportError as exc:
        if sys.argv[1:2] == ["--cli"]:
            raise
        messagebox.showerror("分卷", f"未能载入组件。\n{exc}\n请检查源码是否完整，并安装 requirements.txt 中的依赖。")
        raise SystemExit(1)
    if sys.argv[1:2] == ["--cli"]:
        raise SystemExit(run_cli())
    gui()
