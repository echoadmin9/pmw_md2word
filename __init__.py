# -*- coding: utf-8 -*-
"""
pmw_md2word —— 跨平台 Markdown → Word 转换包（基于 pandoc）

结构（入口 → 核心 → 插件）：

  入口       pmw / pmw.bat / pmw_md2word.sh / make_word.py / __main__.py
  核心       core/cli.py（命令行）、core/make_word.py（流程）、
             core/restore_svg.py（恢复 SVG）、core/helper.py、core/console.py
  插件       plugins/1..4_*.lua（pandoc Lua 插件）、
             plugins/5_table_style.py（经典三线表 + 1.25 倍行距）、
             plugins/6_symbol_font.py（科学符号字体）

对外暴露：
  MakeWord       转换器类（检查 → pandoc → 恢复 SVG → docx 后处理）
  MakeWordError  转换错误（items 属性可携带缺失的命令/文件列表）

用法示例：
  from pmw_md2word import MakeWord
  MakeWord("test/test.md").convert()   # test 为任意项目目录
"""

from .core.make_word import MakeWord, MakeWordError

__version__ = "1.0.0"
__all__ = ["MakeWord", "MakeWordError"]
