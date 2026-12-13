# -*- coding: utf-8 -*-
"""
pmw_md2word —— 跨平台 Markdown → Word 转换包（基于 pandoc）

对外暴露：
  MakeWord       转换器类（检查 → pandoc → 恢复 SVG 的完整流程）
  MakeWordError  转换错误（items 属性可携带缺失的命令/文件列表）

用法示例：
  from pmw_md2word import MakeWord
  MakeWord("test/test.md").convert()   # test 代表任意测试项目
"""

from .make_word import MakeWord, MakeWordError

__version__ = "1.0.0"
__all__ = ["MakeWord", "MakeWordError"]
