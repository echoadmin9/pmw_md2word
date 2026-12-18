# -*- coding: utf-8 -*-
"""
pmw_md2word 的配置文件（可选）

位置与优先级
  · 包根（与 pmw 同级）的这份 config.py 是包自带的默认配置；
  · 如果输入 md 所在的项目目录里也有 config.py，那份优先，只覆盖它写了的项；
  · 两处都没有 config.py 也能正常运行（使用代码内置默认值，不报错）；
  · 命令行选项与 MakeWord(...) 参数仍然优先于本文件。

写在下面的都是当前默认值，可以直接改；不需要改的项删掉即可（删掉 = 用内置默认）。
启动时日志里会有一行，说明实际读到的是哪份配置：
  [CONFIG  ] config.py     : pmw_md2word/config.py
  [CONFIG  ] config.py     : 项目目录/config.py 的绝对路径
  [CONFIG  ] config.py     : 使用内置默认

只认下面这些全大写名字；其它全大写名会打一行 [WARNING] 提醒，小写名会被忽略。
"""

# ============================================================
# 1) 插件开关
#   全 True = 全部启用（默认）；可以改成 False 关掉某个插件，
#   也可以写成列表只启用列出的，例如：PLUGINS = ["table_style", "symbol_font"]
#   短名与作用见 plugins/__init__.py
#   （svg_cache 关掉时，步骤 ③ 的恢复 SVG 也会一并跳过）
# ============================================================
PLUGINS = {
    "fix_etal": True,        # 1_fix_etal.lua        英文文献 et al. 与全角标点修正
    "breaks": True,          # 2_breaks.lua          分页符 / 分节符 / 换行符 / 横向页
    "replace_nbsp": True,    # 3_replace_nbsp.lua    不间断空格 → 普通空格
    "svg_cache": True,       # 4_svg_cache_portable.lua  SVG→PNG 并行缓存 + manifest
    "table_style": True,     # 5_table_style.py      经典三线表 + 行距
    "symbol_font": True,     # 6_symbol_font.py      科学符号字体
}

# ============================================================
# 2) 插件参数：5_table_style（经典三线表 + 行距）
#   边框单位 pt（0 = 该线不画）；line_spacing 是行距倍数（1.25 = 1.25 倍）
# ============================================================
TABLE_STYLE = {
    "top_border_pt": 1.5,        # 上边框
    "header_border_pt": 0.75,    # 表头行下边框（三线表的中间细线）
    "bottom_border_pt": 1.5,     # 下边框
    "line_spacing": 1.25,        # 单元格段落行距（倍）
}

# ============================================================
# 3) 插件参数：6_symbol_font（科学符号字体）
#   font / lang：命中符号的西文字体与校对语言（en-US 让 Word 用西文字体槽）
#   extra_symbols：追加到内置 97 个码位之外的符号（每个元素必须是一个字符）
#   symbols：若给出，则完全替换内置清单（优先于 extra_symbols）
# ============================================================
SYMBOL_FONT = {
    "font": "Times New Roman",
    "lang": "en-US",
    "extra_symbols": [],         # 例：["‡", "℃"]；默认不追加
    # "symbols": ["Δ", "±"],     # 例：只处理这几个符号（默认不写）
}

# ============================================================
# 4) SVG → PNG 转换（对应命令行没有的两个量）
#    SVG_DPI  分辨率（正整数）
#    SVG_JOBS 并行转换线程数（正整数）
# ============================================================
SVG_DPI = 300
SVG_JOBS = 256
