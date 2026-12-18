# -*- coding: utf-8 -*-
"""
plugins —— pmw_md2word 的插件包

约定（详见 README「plugins/」）：
  - 一个插件一个文件，全部平铺在本目录（无子目录）；
  - 文件名 `数字_名称` 的数字前缀 = 逻辑顺序 = 执行顺序；
  - 公共模块不编号，也不在插件开关之列（pmw_common.lua、docx_common.py）。

下方 PLUGINS 是唯一数据源（顺序即执行顺序）：

  短名          文件                         类型    做什么
  fix_etal      1_fix_etal.lua               lua     英文文献 et al. 与全角标点修正
  breaks        2_breaks.lua                 lua     分页符 / 分节符 / 换行符 / 横向页
  replace_nbsp  3_replace_nbsp.lua           lua     不间断空格 → 普通空格
  svg_cache     4_svg_cache_portable.lua     lua     SVG→PNG 并行缓存 + manifest
  table_style   5_table_style.py             docx    经典三线表 + 1.25 倍行距
  symbol_font   6_symbol_font.py             docx    科学符号字体（Times New Roman + en-US）

  （4_svg_cache.lua 是 svg_cache 的 Linux 加速版，仅 pmw_md2word.sh 在
    rsvg-convert + GNU parallel + sha256sum 齐全时选用。）

核心（core/make_word.py 的 MakeWord）按本清单调度：
  - 启用 / 关闭：写在 config.py 的 PLUGINS（见 core/config.py），或用
    MakeWord(..., plugins=[...]) / {"短名": False}；构造后也能改
    plugin_enabled[短名] / set_plugin_enabled(短名, False)。默认全部启用。
  - 参数：Plugin.config 把「插件自己的关键字参数」映射到 MakeWord 的
    属性名（table_style 四条、symbol_font 四条，默认值见 MakeWord 类属性）。
    config.py 的 TABLE_STYLE / SYMBOL_FONT 走的就是这张表。
"""

from dataclasses import dataclass, field
from pathlib import Path

# 各 Lua 插件共用的日志模块（相对包根目录；核心 check() 时确认存在）
LUA_COMMON = "plugins/pmw_common.lua"


@dataclass(frozen=True)
class Plugin:
    """一个插件的元数据：短名、文件、类型、参数映射。"""

    name: str        # 短名：配置、日志与 plugins= 参数里使用
    filename: str    # plugins/ 下的文件名（数字前缀即执行顺序）
    kind: str        # "lua" = pandoc Lua 插件；"docx" = docx 后处理插件
    # config：{插件关键字参数名: MakeWord 属性名}（目前只有 docx 插件用）
    config: dict = field(default_factory=dict)

    @property
    def path(self):
        """相对包根目录的路径（如 plugins/5_table_style.py）。"""
        return f"plugins/{self.filename}"

    def module(self):
        """导入 docx 插件的 Python 模块（Lua 插件返回 None）。

        模块名 = 文件名主名（含数字前缀，如 5_table_style）——importlib 支持
        用字符串导入以数字开头的模块名；包名取自本模块的 __package__，
        包目录改名后依然可用。
        """
        if self.kind != "docx":
            return None

        import importlib

        return importlib.import_module(
            f"{__package__}.{Path(self.filename).stem}"
        )


# 插件清单：顺序 = 逻辑顺序 = pandoc / docx 后处理的执行顺序
PLUGINS = [
    Plugin("fix_etal", "1_fix_etal.lua", "lua"),
    Plugin("breaks", "2_breaks.lua", "lua"),
    Plugin("replace_nbsp", "3_replace_nbsp.lua", "lua"),
    Plugin("svg_cache", "4_svg_cache_portable.lua", "lua"),
    Plugin(
        "table_style",
        "5_table_style.py",
        "docx",
        config={
            "top_border_pt": "table_top_border_pt",
            "header_border_pt": "table_header_border_pt",
            "bottom_border_pt": "table_bottom_border_pt",
            "line_spacing": "table_line_spacing",
        },
    ),
    Plugin(
        "symbol_font",
        "6_symbol_font.py",
        "docx",
        config={
            "font": "symbol_font_name",
            "lang": "symbol_font_lang",
            "extra_symbols": "symbol_extra_symbols",
            "symbols": "symbol_symbols",
        },
    ),
]

PLUGIN_NAMES = [plugin.name for plugin in PLUGINS]
PLUGIN_BY_NAME = {plugin.name: plugin for plugin in PLUGINS}


def _check_known(names):
    """有未知短名就抛 ValueError（消息里带上可选值）。"""
    unknown = sorted(str(name) for name in names if name not in PLUGIN_BY_NAME)
    if unknown:
        raise ValueError(
            f"未知插件: {' / '.join(unknown)}"
            f"（可选: {' / '.join(PLUGIN_NAMES)}）"
        )


def resolve_enabled(spec=None):
    """把 MakeWord 的 plugins= 参数规范化为 {短名: 是否启用}（默认全部启用）。

    接受三种写法：
      None                                   全部启用（默认）
      ["table_style", ...] / "table_style"   只启用列出的插件
      {"symbol_font": False, ...}            逐个指定
    未知短名抛 ValueError（MakeWord 会包成 MakeWordError 并列出可选项）。
    """
    enabled = {name: True for name in PLUGIN_NAMES}

    if spec is None:
        return enabled
    if isinstance(spec, str):
        spec = [spec]

    if isinstance(spec, dict):
        _check_known(spec)
        for name, flag in spec.items():
            enabled[name] = bool(flag)
        return enabled

    if not hasattr(spec, "__iter__"):
        raise ValueError(
            f"plugins 必须是 None、插件名（序列）或 {{名称: 布尔}} 映射: {spec!r}"
        )

    chosen = set(spec)
    _check_known(chosen)
    return {name: name in chosen for name in PLUGIN_NAMES}


__all__ = [
    "LUA_COMMON",
    "Plugin",
    "PLUGINS",
    "PLUGIN_BY_NAME",
    "PLUGIN_NAMES",
    "resolve_enabled",
]
