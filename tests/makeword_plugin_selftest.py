#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""MakeWord 的插件开关 / 插件参数 / 插件信息行自检（不跑 pandoc）。

    python3 tests/makeword_plugin_selftest.py

覆盖：默认启用全部插件、plugins= 的三种写法、未知插件报错、
set_plugin_enabled、类属性与构造参数覆盖四个参数、_plugin_options 映射、
[PLUGIN] 信息行格式（启用 / 未启用）。
"""

from __future__ import annotations

import importlib
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fixture as F  # noqa: E402

ROOT = F.ROOT
sys.path.insert(0, str(ROOT.parent))
PKG = ROOT.name
MakeWord = importlib.import_module(f"{PKG}.core.make_word").MakeWord
MakeWordError = importlib.import_module(f"{PKG}.core.make_word").MakeWordError
plugins = importlib.import_module(f"{PKG}.plugins")

PLUGIN_NAMES = ["fix_etal", "breaks", "replace_nbsp", "svg_cache",
                "table_style", "symbol_font"]


def main():
    """校验插件开关 / 参数 / [PLUGIN] 信息行，全部通过返回 0。"""
    tmpdir = Path(tempfile.mkdtemp(prefix="pmw_makeword_plugin_selftest_"))
    try:
        md = tmpdir / "proj" / "main.md"
        md.parent.mkdir(parents=True)
        md.write_text("# t\n", encoding="utf-8")

        print("1) 默认：全部插件启用，参数取默认值")
        F.check("插件清单顺序", plugins.PLUGIN_NAMES == PLUGIN_NAMES,
                str(plugins.PLUGIN_NAMES))

        mw = MakeWord(str(md))
        F.check("默认全部启用",
                mw.plugin_enabled == {n: True for n in PLUGIN_NAMES},
                str(mw.plugin_enabled))
        F.check("四个插件参数默认值",
                (mw.table_top_border_pt, mw.table_header_border_pt,
                 mw.table_bottom_border_pt, mw.table_line_spacing)
                == (1.5, 0.75, 1.5, 1.25))
        F.check("类属性也能直接读到默认值",
                (MakeWord.table_top_border_pt, MakeWord.table_header_border_pt,
                 MakeWord.table_bottom_border_pt, MakeWord.table_line_spacing)
                == (1.5, 0.75, 1.5, 1.25))
        F.check("enabled_plugins() 按类型筛选",
                [p.name for p in mw.enabled_plugins("lua")]
                == ["fix_etal", "breaks", "replace_nbsp", "svg_cache"]
                and [p.name for p in mw.enabled_plugins("docx")]
                == ["table_style", "symbol_font"])

        print("2) plugins= 的三种写法")
        only = MakeWord(str(md), plugins=["table_style"])
        F.check("只启用列出的插件",
                only.plugin_enabled["table_style"]
                and not only.plugin_enabled["symbol_font"]
                and not only.plugin_enabled["fix_etal"],
                str(only.plugin_enabled))

        mapping = MakeWord(str(md), plugins={"symbol_font": False})
        F.check("映射写法只关掉指定的插件",
                not mapping.plugin_enabled["symbol_font"]
                and mapping.plugin_enabled["table_style"]
                and mapping.plugin_enabled["svg_cache"])

        single = MakeWord(str(md), plugins="symbol_font")
        F.check("传单个名字也接受",
                single.plugin_enabled == {n: n == "symbol_font"
                                          for n in PLUGIN_NAMES})

        try:
            MakeWord(str(md), plugins=["no_such_plugin"])
            F.check("未知插件应报错", False)
        except MakeWordError as exc:
            F.check("未知插件报错并列出可选项",
                    "no_such_plugin" in str(exc) and "table_style" in str(exc),
                    str(exc))

        print("3) 构造后开关插件")
        mw.set_plugin_enabled("svg_cache", False)
        F.check("set_plugin_enabled 可关闭",
                mw.plugin_enabled["svg_cache"] is False)
        mw.set_plugin_enabled("svg_cache")
        F.check("set_plugin_enabled 可重新开启",
                mw.plugin_enabled["svg_cache"] is True)
        try:
            mw.set_plugin_enabled("nope", False)
            F.check("未知插件名应报错", False)
        except MakeWordError:
            F.check("set_plugin_enabled 拒绝未知插件", True)

        print("4) 插件参数可在构造时覆盖")
        custom = MakeWord(
            str(md),
            table_top_border_pt=2.0,
            table_header_border_pt=1.0,
            table_bottom_border_pt=3.0,
            table_line_spacing=1.5,
        )
        F.check("四个参数写入实例属性",
                (custom.table_top_border_pt, custom.table_header_border_pt,
                 custom.table_bottom_border_pt, custom.table_line_spacing)
                == (2.0, 1.0, 3.0, 1.5))
        plugin = plugins.PLUGIN_BY_NAME["table_style"]
        F.check("参数正确映射为插件关键字参数",
                custom._plugin_options(plugin)
                == {"top_border_pt": 2.0, "header_border_pt": 1.0,
                    "bottom_border_pt": 3.0, "line_spacing": 1.5},
                str(custom._plugin_options(plugin)))
        F.check("符号插件参数取自类属性（默认值）",
                custom._plugin_options(plugins.PLUGIN_BY_NAME["symbol_font"])
                == {"font": "Times New Roman", "lang": "en-US",
                    "extra_symbols": [], "symbols": None},
                str(custom._plugin_options(
                    plugins.PLUGIN_BY_NAME["symbol_font"])))

        for bad in ({"table_top_border_pt": -1}, {"table_line_spacing": 0}):
            try:
                MakeWord(str(md), **bad)
                F.check(f"非法参数应被拒绝: {bad}", False)
            except MakeWordError:
                F.check(f"非法参数被拒绝: {bad}", True)

        print("5) [PLUGIN] 信息行")
        _, out, err = F.capture(custom._print_plugin_info)
        lines = [line for line in out.splitlines() if line.startswith("[PLUGIN")]
        F.check("每个插件一行", len(lines) == len(PLUGIN_NAMES), f"{len(lines)} 行")
        F.check("每个插件行只有『短名 : 启用』",
                lines == [
                    "[PLUGIN  ] fix_etal      : 启用",
                    "[PLUGIN  ] breaks        : 启用",
                    "[PLUGIN  ] replace_nbsp  : 启用",
                    "[PLUGIN  ] svg_cache     : 启用",
                    "[PLUGIN  ] table_style   : 启用",
                    "[PLUGIN  ] symbol_font   : 启用",
                ], str(lines))

        disabled = MakeWord(str(md), plugins={"symbol_font": False, "breaks": False})
        _, out2, _ = F.capture(disabled._print_plugin_info)
        lines2 = out2.splitlines()
        F.check("关闭的插件显示未启用",
                lines2[1] == "[PLUGIN  ] breaks        : 未启用"
                and lines2[5] == "[PLUGIN  ] symbol_font   : 未启用",
                f"{lines2[1]!r} / {lines2[5]!r}")

        print("\n全部自检通过 ✓")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
