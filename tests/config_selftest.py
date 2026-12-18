#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""config.py 读取 / 合并 / 校验的自检（不跑 pandoc，全部在临时目录里）。

    python3 tests/config_selftest.py

覆盖：两处 config.py 都不存在时的内置默认、只有包根、项目覆盖包根（逐项合并）、
PLUGINS 两种写法、[CONFIG] 行显示文本、未知项提醒、非法值与语法错误、
shell 变量输出（main）、MakeWord 的四层优先级、config 参数传到两个插件、
SVG_DPI/SVG_JOBS 生效、内置默认与 config.py 里示例值一致。
"""

from __future__ import annotations

import importlib
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fixture as F  # noqa: E402

ROOT = F.ROOT
sys.path.insert(0, str(ROOT.parent))
PKG = ROOT.name
config = importlib.import_module(f"{PKG}.core.config")
make_word_mod = importlib.import_module(f"{PKG}.core.make_word")
MakeWord = make_word_mod.MakeWord
MakeWordError = make_word_mod.MakeWordError
helper = importlib.import_module(f"{PKG}.core.helper")
plugins = importlib.import_module(f"{PKG}.plugins")
table_mod = F.load_plugin("5_table_style.py")
symbol_mod = F.load_plugin("6_symbol_font.py")


def write_config(directory, text):
    """在目录里写一份 config.py，返回它的路径。"""
    path = Path(directory) / "config.py"
    path.write_text(text, encoding="utf-8")
    return path


def main():
    """校验 config.py 的读取 / 合并 / 校验 / main() 输出，全部通过返回 0。"""
    tmpdir = Path(tempfile.mkdtemp(prefix="pmw_config_selftest_"))
    try:
        print("1) 两处都没有 config.py → 使用内置默认（不报错）")
        empty_root = tmpdir / "empty_root"
        empty_root.mkdir()
        project = tmpdir / "proj"
        project.mkdir()
        settings = config.load(project, root=empty_root)
        F.check("[CONFIG] 显示文本", settings.display == "使用内置默认",
                settings.display)
        F.check("没有提醒", settings.warnings == [], str(settings.warnings))
        F.check("默认全部插件启用",
                settings.plugins == {name: True for name in plugins.PLUGIN_NAMES})
        F.check("dpi / jobs 默认 300 / 256",
                (settings.svg_dpi, settings.svg_jobs) == (300, 256))
        F.check("插件参数没有显式覆盖",
                settings.table_style == {} and settings.symbol_font == {})

        print("2) 只有包根 config.py → 显示 <包目录名>/config.py")
        pkg_root = tmpdir / "pkgroot"
        pkg_root.mkdir()
        write_config(pkg_root, '''
PLUGINS = {"symbol_font": False}
TABLE_STYLE = {"top_border_pt": 2.0, "line_spacing": 1.5}
SYMBOL_FONT = {"font": "Arial"}
SVG_DPI = 600
''')
        settings = config.load(project, root=pkg_root)
        F.check("[CONFIG] 显示文本", settings.display == "pkgroot/config.py",
                settings.display)
        F.check("包根取值生效",
                settings.plugins["symbol_font"] is False
                and settings.plugins["table_style"] is True
                and settings.table_style == {"top_border_pt": 2.0,
                                            "line_spacing": 1.5}
                and settings.symbol_font == {"font": "Arial"}
                and (settings.svg_dpi, settings.svg_jobs) == (600, 256))

        print("3) 项目目录 config.py 覆盖包根（逐项合并）")
        proj_cfg = write_config(project, '''
TABLE_STYLE = {"line_spacing": 1.25}
PLUGINS = {"symbol_font": True}
''')
        settings = config.load(project, root=pkg_root)
        F.check("[CONFIG] 显示项目 config.py 的绝对路径",
                settings.display == str(proj_cfg.resolve()), settings.display)
        F.check("逐项合并：写了才覆盖",
                settings.table_style == {"top_border_pt": 2.0,
                                         "line_spacing": 1.25},
                str(settings.table_style))
        F.check("开关按层叠加（项目可改回启用）",
                settings.plugins["symbol_font"] is True)
        F.check("未写到的项沿用包根",
                settings.symbol_font == {"font": "Arial"}
                and settings.svg_dpi == 600)

        print("4) PLUGINS 还可写「只启用列出的」")
        write_config(project, 'PLUGINS = ["table_style", "symbol_font"]\n')
        settings = config.load(project, root=empty_root)
        F.check("list 写法只启用列出的",
                settings.plugins == {name: name in ("table_style", "symbol_font")
                                     for name in plugins.PLUGIN_NAMES},
                str(settings.plugins))

        print("5) 非法取值 / 语法错误 → 报错（带文件名与项名）")
        bad_cases = [
            ("TABLE_STYLE = {'top_border_pt': -1}\n", "TABLE_STYLE.top_border_pt"),
            ("TABLE_STYLE = {'line_spacing': 0}\n", "TABLE_STYLE.line_spacing"),
            ("SVG_DPI = 'x'\n", "SVG_DPI"),
            ("SVG_JOBS = 0\n", "SVG_JOBS"),
            ("PLUGINS = {'nope': True}\n", "nope"),
            ("SYMBOL_FONT = {'font': ''}\n", "SYMBOL_FONT.font"),
            ("SYMBOL_FONT = {'extra_symbols': ['ab']}\n", "extra_symbols"),
        ]
        for text, needle in bad_cases:
            path = write_config(project, text)
            try:
                config.load(project, root=empty_root)
                F.check(f"应报错: {needle}", False)
            except config.ConfigError as exc:
                F.check(f"报错含 {needle} 与文件名",
                        needle in str(exc) and str(path) in str(exc), str(exc))

        write_config(project, "def broken(:\n")
        try:
            config.load(project, root=empty_root)
            F.check("语法错误应报错", False)
        except config.ConfigError as exc:
            F.check("语法错误报错带文件名",
                    "config.py 配置错误" in str(exc) and "config.py" in str(exc))

        print("6) 未知项 → 提醒不中断")
        write_config(project, '''
UNKNOWN_KEY = 1
TABLE_STYLE = {"nope": 1}
SYMBOL_FONT = {"nope": 1}
''')
        settings = config.load(project, root=empty_root)
        joined = "\n".join(settings.warnings)
        F.check("三条未知项提醒",
                len(settings.warnings) == 3
                and "UNKNOWN_KEY" in joined
                and "TABLE_STYLE.nope" in joined
                and "SYMBOL_FONT.nope" in joined, joined)

        print("7) main() 输出（pmw_md2word.sh 读的变量）")
        write_config(project, '''
PLUGINS = {"symbol_font": False}
SVG_DPI = 600
SVG_JOBS = 8
UNKNOWN_KEY = 1
''')
        import contextlib
        import io
        buf, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(err):
            status = config.main([str(project)])
        F.check("main() 返回 0", status == 0)
        lines = buf.getvalue().splitlines()
        F.check("含显示文本 / dpi / jobs / 六个插件开关 / 警告数组",
                "CFG_CONFIG_DISPLAY=" + lines[0].split("=", 1)[1] == lines[0]
                and "CFG_SVG_DPI=600" in lines and "CFG_SVG_JOBS=8" in lines
                and "CFG_PLUGIN_symbol_font=0" in lines
                and "CFG_PLUGIN_table_style=1" in lines
                and any(l.startswith("CFG_WARNINGS=(") for l in lines), str(lines))
        F.check("显示文本是项目 config.py 的绝对路径",
                lines[0] == f"CFG_CONFIG_DISPLAY={project.resolve() / 'config.py'}",
                lines[0])

        write_config(project, "SVG_DPI = -5\n")
        buf, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(err):
            status = config.main([str(project)])
        F.check("出错返回 1，原因写 stderr（不带 [ERROR] 前缀）",
                status == 1 and "SVG_DPI" in err.getvalue()
                and "[ERROR" not in err.getvalue(), err.getvalue())

        print("7b) 边界：md 就在包根目录里（项目目录 == 包根）→ 只读一份")
        write_config(project, "UNKNOWN_A = 1\n")
        merged_root = tmpdir / "same_root"
        merged_root.mkdir()
        write_config(merged_root, "UNKNOWN_A = 1\n")
        settings = config.load(merged_root, root=merged_root)
        F.check("同一份文件不重复读（提醒只有一条）",
                len(settings.warnings) == 1, str(settings.warnings))
        F.check("显示走包根规则（<包目录名>/config.py）",
                settings.display == "same_root/config.py", settings.display)

        print("8) MakeWord：config < 构造参数；[CONFIG] 行取项目 config.py")
        project.mkdir(exist_ok=True)
        md = project / "main.md"
        md.write_text("# t\n", encoding="utf-8")
        write_config(project, '''
PLUGINS = {"breaks": False}
TABLE_STYLE = {"line_spacing": 1.5, "header_border_pt": 1.0}
SYMBOL_FONT = {"font": "Arial", "extra_symbols": ["‡"]}
SVG_DPI = 600
SVG_JOBS = 4
''')
        mw = MakeWord(str(md))
        F.check("config 的插件开关生效",
                mw.plugin_enabled["breaks"] is False
                and mw.plugin_enabled["table_style"] is True)
        F.check("config 的插件参数生效",
                (mw.table_line_spacing, mw.table_header_border_pt,
                 mw.table_top_border_pt) == (1.5, 1.0, 1.5)
                and mw.symbol_font_name == "Arial"
                and mw.symbol_extra_symbols == ["‡"])
        F.check("config 的 SVG_DPI / SVG_JOBS 生效",
                (mw.dpi, mw.jobs) == (600, 4))
        F.check("[CONFIG] 显示文本来自 MakeWord",
                mw._settings.display == str((project / "config.py").resolve()))

        mw2 = MakeWord(str(md), table_line_spacing=2.0, dpi=450,
                       symbol_font_name="Courier New",
                       plugins={"breaks": True})
        F.check("构造参数优先于 config",
                (mw2.table_line_spacing, mw2.dpi, mw2.symbol_font_name) ==
                (2.0, 450, "Courier New")
                and mw2.plugin_enabled["breaks"] is True,
                f"{mw2.table_line_spacing} {mw2.dpi} {mw2.symbol_font_name}")

        try:
            MakeWord(str(md), symbol_extra_symbols="‡")
            F.check("非法 symbol_extra_symbols 应报错", False)
        except MakeWordError:
            F.check("非法 symbol_extra_symbols 被拒绝", True)

        print("9) 插件：符号清单可追加 / 可替换")
        F.check("extra_symbols 追加",
                "‡" in symbol_mod.active_symbols(extra_symbols=["‡"])
                and "Δ" in symbol_mod.active_symbols(extra_symbols=["‡"]))
        F.check("symbols 完全替换",
                symbol_mod.active_symbols(symbols=["Δ"]) == ("Δ",))
        src = F.build(tmpdir / "edge.docx")
        stats = F.silenced(symbol_mod.process, src, tmpdir / "only_delta.docx",
                           symbols=["Δ"])
        F.check("只处理 Δ 时符号数为 1", stats["symbols"] == 1, str(stats))
        stats = F.silenced(symbol_mod.process, src, tmpdir / "with_font.docx",
                           font="Arial", lang="en-GB")
        doc = zipfile.ZipFile(tmpdir / "with_font.docx").read("word/document.xml")
        F.check("font / lang 参数生效",
                b'w:ascii="Arial"' in doc and b'w:val="en-GB"' in doc)

        print("10) 5_table_style 单独运行时读 config.py")
        table_dir = tmpdir / "table_proj"
        table_dir.mkdir()
        write_config(table_dir, 'TABLE_STYLE = {"top_border_pt": 2.0}\n')
        docx_in = table_dir / "in.docx"
        F.build(docx_in)
        F.silenced(table_mod.main, [str(docx_in)])
        root = ET.fromstring(zipfile.ZipFile(docx_in).read("word/document.xml"))
        tbl = next(root.iter(F.W + "tbl"))
        top = tbl.find(F.W + "tblPr").find(F.W + "tblBorders").find(F.W + "top")
        F.check("main() 用上了项目 config 的 top_border_pt=2.0（sz=16）",
                top.get(F.W + "sz") == "16", top.get(F.W + "sz"))

        print("11) 内置默认与包根 config.py 的示例值一致（防漂移）")
        pkg_settings = config.load(empty_root)      # root=ROOT（仓库包根）
        F.check("包根 config.py 的四条三线表参数 = 插件默认",
                pkg_settings.table_style == {
                    "top_border_pt": table_mod.DEFAULT_TOP_BORDER_PT,
                    "header_border_pt": table_mod.DEFAULT_HEADER_BORDER_PT,
                    "bottom_border_pt": table_mod.DEFAULT_BOTTOM_BORDER_PT,
                    "line_spacing": table_mod.DEFAULT_LINE_SPACING,
                }, str(pkg_settings.table_style))
        F.check("包根 config.py 的字体 = 插件默认",
                pkg_settings.symbol_font.get("font") == symbol_mod.SYMBOL_FONT
                and pkg_settings.symbol_font.get("lang") == symbol_mod.SYMBOL_LANG)
        F.check("包根 config.py 的 dpi/jobs = helper 默认",
                (pkg_settings.svg_dpi, pkg_settings.svg_jobs)
                == (helper.DEFAULT_DPI, helper.DEFAULT_JOBS))
        F.check("config.PLUGIN_NAMES 与插件注册表一致",
                tuple(config.PLUGIN_NAMES) == tuple(plugins.PLUGIN_NAMES))
        F.check("MakeWord 类属性默认 = 插件默认",
                (MakeWord.table_top_border_pt, MakeWord.table_header_border_pt,
                 MakeWord.table_bottom_border_pt, MakeWord.table_line_spacing)
                == (table_mod.DEFAULT_TOP_BORDER_PT,
                    table_mod.DEFAULT_HEADER_BORDER_PT,
                    table_mod.DEFAULT_BOTTOM_BORDER_PT,
                    table_mod.DEFAULT_LINE_SPACING)
                and MakeWord.symbol_font_name == symbol_mod.SYMBOL_FONT
                and MakeWord.symbol_font_lang == symbol_mod.SYMBOL_LANG)

        print("\n全部自检通过 ✓")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
