#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
make_word.py —— 入口文件（python make_word.py / pip 安装后的 pmw 命令）

本文件只负责启动：定位核心模块并把命令行参数原样转交。转换逻辑、
命令行解析与插件调度都在 core/ 与 plugins/ 中：

  make_word.py / __main__.py / pmw / pmw.bat    入口
    → core/cli.py                               命令行（参数 / 退出码）
    → core/make_word.py                         流程（MakeWord）
    → plugins/1..4_*.lua、5_table_style.py、6_symbol_font.py  插件

用法：
  python make_word.py [选项] [项目目录/文件名.md]

  选项（顺序不限，均可省略；相对路径相对当前目录）：
    -input 路径    输入 Markdown（也可用 -i；与位置参数二选一，
                   默认：包内示例 dir_pmw_test/test.md）
    -bib 路径      参考文献文件（默认：项目目录/导出的条目.bib，缺失回退 dir_pmw_test）
    -csl 路径      CSL 样式文件（默认：项目目录/ref.csl，缺失回退包内）
    -yaml 路径     元数据文件（默认：项目目录/ref.yaml，缺失回退包内）
    -docx 路径     Word 样式模板（默认：项目目录/ref.docx，缺失回退包内）
    -output 名字.docx
                   输出 Word 文件名（也可用 -o；默认：输入文件基名.docx；
                   无 .docx 后缀时自动补上）
    -svg 后端      SVG→PNG 转换后端：rsvg-convert / resvg
                   （默认：Linux 按 rsvg-convert → resvg 自动选择；
                   其他系统用 resvg。rsvg-convert 仅 Linux 默认提供；
                   resvg 即 pip 包 resvg-py，自带渲染引擎，无需系统运行库）
    -encoding 编码 终端输出编码（默认自动识别；如 utf-8 / gbk）

  示例：
  python make_word.py test/main.md
  python make_word.py -i test/main.md -o paper.docx
  python make_word.py test/main.md -svg resvg
  python make_word.py test/main.md -encoding gbk
  python -m pmw_md2word test/main.md              # 等价入口
"""

import importlib
import os
import sys

_ROOT = os.path.dirname(os.path.abspath(__file__))

if __package__ in (None, ""):
    # 直接运行本文件：把包目录的上级加入 sys.path，按包名导入核心模块
    # （包名取自目录名，克隆到其它名字时同样可用）
    sys.path.insert(0, os.path.dirname(_ROOT))
    _package = os.path.basename(_ROOT)
else:
    _package = __package__

main = importlib.import_module(_package + ".core.cli").main


if __name__ == "__main__":
    sys.exit(main())
