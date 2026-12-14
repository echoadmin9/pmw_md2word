# -*- coding: utf-8 -*-
"""python -m pmw_md2word 入口（与 pmw / pmw.bat 等价）。"""

import os
import sys

# 直接运行本文件（python pmw_md2word/__main__.py）时没有包上下文，
# 需要把包目录的父目录插入 sys.path；以 python -m pmw_md2word 运行时
# 包已可导入，此分支不会命中。
if __package__ in (None, ""):
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    from pmw_md2word.make_word import main
else:
    from .make_word import main

if __name__ == "__main__":
    sys.exit(main())
