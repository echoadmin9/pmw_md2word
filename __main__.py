# -*- coding: utf-8 -*-
"""python -m pmw_md2word 入口（与 pmw / pmw.bat / make_word.py 等价）。

本文件只负责启动：定位包内的核心命令行模块并把参数原样转交。
"""

import importlib
import os
import sys

_ROOT = os.path.dirname(os.path.abspath(__file__))

if __package__ in (None, ""):
    # 直接运行本文件（python pmw_md2word/__main__.py）时没有包上下文，
    # 把包目录的上级插入 sys.path；以 python -m pmw_md2word 运行时
    # 包已可导入，此分支不会命中。
    sys.path.insert(0, os.path.dirname(_ROOT))
    _package = os.path.basename(_ROOT)
else:
    _package = __package__

main = importlib.import_module(_package + ".core.cli").main


if __name__ == "__main__":
    sys.exit(main())
