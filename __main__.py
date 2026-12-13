# -*- coding: utf-8 -*-
"""python -m pmw_md2word 入口（与 pmw 命令等价）。"""

import os
import sys

# 把包目录的父目录插入 sys.path：
# 以 `python -m pmw_md2word` 运行时，Python 只保证当前目录在 sys.path 中；
# 若当前目录不是包目录的父目录，下面的绝对导入会失败。
# 插入父目录后，无论从哪里运行都能找到 pmw_md2word 包。
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pmw_md2word.make_word import main

if __name__ == "__main__":
    sys.exit(main())
