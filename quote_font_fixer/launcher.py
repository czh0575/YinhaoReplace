# -*- coding: utf-8 -*-
"""
一键启动入口：
    python launcher.py          → 图形界面
    python launcher.py 文档.docx → 命令行处理
"""

from __future__ import annotations

import os
import sys


def _bootstrap():
    """确保包可导入。

    本文件位于 quote_font_fixer/ 包目录内，
    需要把包的父目录加入 sys.path 才能 `import quote_font_fixer`。
    """
    here = os.path.dirname(os.path.abspath(__file__))
    parent = os.path.dirname(here)
    if parent not in sys.path:
        sys.path.insert(0, parent)
    # 也支持直接 `python quote_font_fixer/launcher.py` 这种相对路径调用
    if here not in sys.path:
        sys.path.insert(0, here)


def main() -> int:
    _bootstrap()
    args = sys.argv[1:]

    if args and args[0] in ("-h", "--help"):
        from quote_font_fixer.cli import main as cli_main
        return cli_main(["--help"])

    if args:
        from quote_font_fixer.cli import main as cli_main
        return cli_main(args)

    # 无参数 → 图形界面
    try:
        from quote_font_fixer.gui import main as gui_main
        return gui_main()
    except Exception as exc:
        print("图形界面启动失败：%s" % exc, file=sys.stderr)
        print("提示：图形界面需要系统 Python（含 tkinter）。")
        print("命令行用法：python launcher.py 你的文档.docx")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
