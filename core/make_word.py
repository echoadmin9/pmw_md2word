# -*- coding: utf-8 -*-
"""
core/make_word.py —— 核心：Markdown → Word 转换流程

本模块是 pmw_md2word 的核心代码，不直接作为命令行入口；
命令行入口见 core/cli.py，并由各入口文件（pmw / pmw.bat / make_word.py /
__main__.py）转发。

流程（MakeWord.convert）：
  ② pandoc    Markdown → 中间 docx（pandoc-crossref + citeproc +
              插件 plugins/1..4_*.lua 的 4 个 Lua 过滤器，其中 SVG 缓存过滤器
              把 SVG 并行转 PNG 并缓存）
  ③ restore   core/restore_svg.py 按 manifest 把中间 docx 里的 PNG 还原为 SVG
  ④ style     插件 plugins/5_table_style.py（经典三线表 + 行距）与
              plugins/6_symbol_font.py（科学符号字体）依次对输出 docx 做后处理

  ②③④ 之间用项目目录 tmp/ 下的中间文件衔接；最终输出 项目目录/文件名.docx。
  可选配置文件 config.py（见 core/config.py；两处都缺也能跑）决定插件开关、
  插件参数与 SVG_DPI / SVG_JOBS：项目目录（md 所在目录）> 包根 > 内置默认。

资源与插件路径（相对包根目录 ROOT，可用构造参数覆盖；绝对路径直接使用）：
  core/helper.py              编码协商 / 后端探测 / 并行转换辅助（核心与插件共用）
  core/restore_svg.py         步骤 ③
  plugins/1..4_*.lua          pandoc Lua 插件（数字前缀即执行顺序）
  plugins/5_table_style.py    步骤 ④：经典三线表 + 1.25 倍行距
  plugins/6_symbol_font.py    步骤 ④：科学符号字体
"""

import codecs
import os
import re
import shutil
import struct
import subprocess
import sys
import threading
import time
from pathlib import Path

from . import config as _config
from . import helper as _helper
from . import restore_svg as _restore_svg
from .console import (
    STDERR_COLOR,
    print_error,
    print_error_item,
    print_info,
    print_separator,
    print_warn,
)
from .. import plugins as _plugins

# 包根目录（core/ 的上一级）：内置资源、模板与插件的基准位置
ROOT = Path(__file__).resolve().parent.parent

# 无参数运行时的默认输入（包内示例，任意目录下可用）
DEFAULT_MARKDOWN_INPUT = "dir_pmw_test/test.md"

# 资源默认文件名：项目目录优先，缺失时回退包根目录；
# 参考文献额外回退 FALLBACK_BIBLIOGRAPHY_DIR 下的同名文件
BIBLIOGRAPHY_FILENAME = "导出的条目.bib"
FALLBACK_BIBLIOGRAPHY_DIR = "dir_pmw_test"

CSL_STYLE_FILENAME = "ref.csl"
REFERENCE_DOC_FILENAME = "ref.docx"
METADATA_FILENAME = "ref.yaml"

# 核心脚本（相对包根目录）
RESTORE_SVG_SCRIPT_FILENAME = "core/restore_svg.py"
HELPER_FILENAME = "core/helper.py"

# 插件：清单、顺序、参数映射全部来自 plugins/__init__.py 的 PLUGINS
# （路径相对包根目录）；核心只按清单调度，不含任何插件的实现细节


def _pump_pipe(stream, target):
    """把 pandoc / Lua 的输出流增量解码后写入 target。

    - 增量解码：按 4096 字节切块可能截断多字节汉字，逐块 decode 会
      产生 U+FFFD（显示为"锟斤拷"）；增量解码器会跨块拼接字符。
    - 换行归一：pandoc 在 Windows 上输出 CRLF，文本流写入时 "\\n"
      又会被翻译为 CRLF，不归一就会出现 "\\r\\r\\n"（日志每行多个
      空行）；被切在块边界的 "\\r\\n" 用 pending_cr 跨块拼回。
    """
    decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
    pending_cr = False

    while True:
        chunk = stream.read(4096)
        text = decoder.decode(chunk, final=not chunk)

        if pending_cr:
            text = "\r" + text
            pending_cr = False

        text = text.replace("\r\n", "\n")

        # 末尾的 "\r" 可能与下一块的 "\n" 组成 CRLF，留到下一轮判断
        if text.endswith("\r"):
            pending_cr = True
            text = text[:-1]

        if text:
            target.write(text)
            target.flush()

        if not chunk:
            break

    if pending_cr:
        target.write("\r")
        target.flush()


class MakeWordError(Exception):
    """转换错误；items 用于一次性列出缺失的命令/文件。"""

    def __init__(self, message, items=None):
        """初始化错误；items 为需要逐条列出的缺失命令/文件。"""
        super().__init__(message)
        self.items = list(items or [])


def _display_path(path):
    """文件缺失列表中优先显示相对包根目录的路径。"""
    try:
        relative = os.path.relpath(path, ROOT)
    except ValueError:
        return str(path)
    if relative.startswith(".."):
        return str(path)
    return relative


# ------------------------------------------------------------
# MakeWord 类
# ------------------------------------------------------------

class MakeWord:
    """Markdown → Word 转换器。

    实例属性（派生路径）：
      md_input / project_name / markdown_filename / markdown_basename
      project_dir / markdown_path / output_docx / using_test_example
      cache_dir（项目目录/tmp） / intermediate_docx / manifest_path
      bibliography_path / csl_path / metadata_path / reference_doc_path
      root（包根目录）
    可调配置：
      pandoc / pandoc_crossref（可执行文件名或路径）
      资源文件名：BIBLIOGRAPHY_FILENAME / FALLBACK_BIBLIOGRAPHY_DIR
        CSL_STYLE_FILENAME / REFERENCE_DOC_FILENAME / METADATA_FILENAME
        RESTORE_SVG_SCRIPT_FILENAME / HELPER_FILENAME
        资源文件优先 *.md 所在项目目录下的同名文件（按文件名匹配），
        缺失时回退包根目录；绝对路径直接使用
      dpi（SVG → PNG 分辨率） / jobs（并行转换线程数）：None 表示用
        config.py 的 SVG_DPI / SVG_JOBS（默认 300 / 256）
      可选配置 config.py（core/config.py；两处都缺也能跑）：
        项目目录 > 包根 > 内置默认，只含 插件开关 PLUGINS、插件参数
        TABLE_STYLE / SYMBOL_FONT、SVG_DPI / SVG_JOBS
      插件开关与参数（清单见 plugins/__init__.py 的 PLUGINS）：
        plugins=None                用 config.py 的 PLUGINS（默认全部启用）
        plugins=["table_style"]     只启用列出的插件
        plugins={"symbol_font": False}
        构造后也可用 plugin_enabled[短名] / set_plugin_enabled(短名, False) 改；
        插件参数是类属性（子类、实例或构造参数同名覆盖）：
          table_top_border_pt=1.5     table_header_border_pt=0.75
          table_bottom_border_pt=1.5  table_line_spacing=1.25
          symbol_font_name="Times New Roman"  symbol_font_lang="en-US"
          symbol_extra_symbols=()             symbol_symbols=None
      命令行覆盖（对应 -input/-i、-bib / -csl / -yaml / -docx、
        -output/-o / -svg / -encoding）：
        md_input 为首个参数（也可由 -input/-i 指定）；bib / csl / yaml /
        docx / output / svg / encoding 为构造参数，None 表示不覆盖；
        指定后直接使用（相对路径相对当前目录），不再走项目目录优先/
        回退逻辑；解析结果分别存于 bibliography_path / csl_path /
        metadata_path / reference_doc_path / word_output_filename /
        svg_backend / encoding。svg 未指定时按平台默认优先级自动选择；
        encoding 未指定时自动识别（见 helper.resolve_output_encoding）
    """

    # ------------------------------------------------------------
    # 插件参数的默认值（类属性）
    # 取值优先级：类属性（内置默认）< config.py < 构造参数
    #   table_style（plugins/5_table_style.py）：三线表三条线的粗细（pt）
    #     + 单元格段落行距（倍数）
    #   symbol_font（plugins/6_symbol_font.py）：西文字体、校对语言、
    #     符号清单（追加 extra_symbols / 整体替换 symbols）
    # ------------------------------------------------------------

    table_top_border_pt = 1.5        # 表格上边框（pt）
    table_header_border_pt = 0.75    # 表头行下边框（pt）
    table_bottom_border_pt = 1.5     # 表格下边框（pt）
    table_line_spacing = 1.25        # 单元格段落行距（倍）

    symbol_font_name = "Times New Roman"   # 命中符号的西文字体
    symbol_font_lang = "en-US"             # 命中符号的校对语言
    symbol_extra_symbols = ()              # 追加到内置 97 个码位之外
    symbol_symbols = None                  # 给了就完全替换内置清单

    def __init__(
        self,
        md_input=DEFAULT_MARKDOWN_INPUT,
        *,
        pandoc="pandoc",
        pandoc_crossref="pandoc-crossref",
        dpi=None,
        jobs=None,
        BIBLIOGRAPHY_FILENAME=BIBLIOGRAPHY_FILENAME,
        FALLBACK_BIBLIOGRAPHY_DIR=FALLBACK_BIBLIOGRAPHY_DIR,
        CSL_STYLE_FILENAME=CSL_STYLE_FILENAME,
        REFERENCE_DOC_FILENAME=REFERENCE_DOC_FILENAME,
        METADATA_FILENAME=METADATA_FILENAME,
        RESTORE_SVG_SCRIPT_FILENAME=RESTORE_SVG_SCRIPT_FILENAME,
        HELPER_FILENAME=HELPER_FILENAME,
        plugins=None,
        table_top_border_pt=None,
        table_header_border_pt=None,
        table_bottom_border_pt=None,
        table_line_spacing=None,
        symbol_font_name=None,
        symbol_font_lang=None,
        symbol_extra_symbols=None,
        symbol_symbols=None,
        bib=None,
        csl=None,
        yaml=None,
        docx=None,
        output=None,
        svg=None,
        encoding=None,
    ):
        """解析输入、资源与命令行覆盖项，建立派生路径（不执行检查/转换）。"""
        self.md_input = md_input
        self.pandoc = pandoc
        self.pandoc_crossref = pandoc_crossref
        self.root = ROOT
        # 启动阶段（config 提醒 / check / 后端选择 / 包内示例）产生的警告暂存于此，
        # 由 convert() 在全部资源行打印完后统一输出，避免打断信息块。
        self._warnings = []

        # dpi / jobs：None 表示沿用配置（config.py 的 SVG_DPI / SVG_JOBS，默认 300 / 256）
        for name, value in (("dpi", dpi), ("jobs", jobs)):
            if value is not None and (
                isinstance(value, bool) or not isinstance(value, int) or value <= 0
            ):
                raise MakeWordError(f"{name} 必须为正整数: {value!r}")

        # -svg：只校验名称是否为已知后端；是否已安装在 convert() 中
        # 由 helper.resolve_backend() 按实际环境检测并给出准确提示
        if svg is not None and svg not in _helper.BACKEND_NAMES:
            raise MakeWordError(
                f"未知的 SVG 后端: {svg}"
                f"（可选: {' / '.join(_helper.BACKEND_NAMES)}）"
            )
        self.svg_backend = svg

        # -encoding：编码名在此校验并规范化为标准名（如 cp936 → gbk）；
        # 实际应用在 convert() 开始时（早于任何输出）
        if encoding is not None:
            normalized = _helper.normalize_encoding(encoding)
            if normalized is None:
                raise MakeWordError(
                    f"未知的输出编码: {encoding}（例如 utf-8 / gbk）"
                )
            encoding = normalized
        self.encoding = encoding

        self.BIBLIOGRAPHY_FILENAME = BIBLIOGRAPHY_FILENAME
        self.FALLBACK_BIBLIOGRAPHY_DIR = FALLBACK_BIBLIOGRAPHY_DIR
        self.CSL_STYLE_FILENAME = CSL_STYLE_FILENAME
        self.REFERENCE_DOC_FILENAME = REFERENCE_DOC_FILENAME
        self.METADATA_FILENAME = METADATA_FILENAME
        self.RESTORE_SVG_SCRIPT_FILENAME = RESTORE_SVG_SCRIPT_FILENAME
        self.HELPER_FILENAME = HELPER_FILENAME

        (
            self.project_dir,
            self.markdown_path,
            self.project_name,
            self.markdown_filename,
            self.using_test_example,
        ) = self._normalize_input(md_input)
        self.markdown_basename = Path(self.markdown_filename).stem

        # 读可选配置 config.py（项目目录 > 包根 > 内置默认），
        # 再用它补齐 dpi / jobs 与插件开关、插件参数的默认值
        try:
            self._settings = _config.load(self.project_dir)
        except _config.ConfigError as exc:
            raise MakeWordError(str(exc))
        self.dpi = dpi if dpi is not None else self._settings.svg_dpi
        self.jobs = jobs if jobs is not None else self._settings.svg_jobs

        self._init_plugins(
            plugins,
            {
                "table_top_border_pt": table_top_border_pt,
                "table_header_border_pt": table_header_border_pt,
                "table_bottom_border_pt": table_bottom_border_pt,
                "table_line_spacing": table_line_spacing,
                "symbol_font_name": symbol_font_name,
                "symbol_font_lang": symbol_font_lang,
                "symbol_extra_symbols": symbol_extra_symbols,
                "symbol_symbols": symbol_symbols,
            },
        )

        self.word_output_filename = f"{self.markdown_basename}.docx"
        self.intermediate_docx_filename = (
            f"{self.markdown_basename}_intermediate.docx"
        )
        self.svg_manifest_filename = f"{self.markdown_basename}_manifest.json"

        # -output/-o 输出名：取 basename（输出始终在项目目录），无 .docx
        # 后缀时自动补上。中间 docx 与 manifest 仍按输入基名命名，位于项目目录/tmp/。
        if output is not None:
            self.word_output_filename = Path(str(output)).name
            if not self.word_output_filename.lower().endswith(".docx"):
                self.word_output_filename += ".docx"

        self.output_docx = self.project_dir / self.word_output_filename

        self.cache_dir = self.project_dir / "tmp"
        self.intermediate_docx = self.cache_dir / self.intermediate_docx_filename
        self.manifest_path = self.cache_dir / self.svg_manifest_filename

        # 参考文献：-bib 指定时直接使用；否则项目目录优先、
        # 缺失时回退 FALLBACK_BIBLIOGRAPHY_DIR（回退在 check() 中完成）
        self.bib_from_cli = bib is not None
        if bib is not None:
            self.bibliography_path = self._resolve_cli_resource(bib)
        else:
            self.bibliography_path = (
                self.project_dir / self.BIBLIOGRAPHY_FILENAME
            )

        # CSL / 元数据 / 模板：-csl / -yaml / -docx 指定时直接使用；
        # 否则优先项目目录下的同名文件，缺失时回退包根目录
        if csl is not None:
            self.csl_path = self._resolve_cli_resource(csl)
        else:
            self.csl_path = self._resolve_project_resource(
                self.CSL_STYLE_FILENAME
            )
        if yaml is not None:
            self.metadata_path = self._resolve_cli_resource(yaml)
        else:
            self.metadata_path = self._resolve_project_resource(
                self.METADATA_FILENAME
            )
        if docx is not None:
            self.reference_doc_path = self._resolve_cli_resource(docx)
        else:
            self.reference_doc_path = self._resolve_project_resource(
                self.REFERENCE_DOC_FILENAME
            )

    def _init_plugins(self, plugins, overrides):
        """初始化插件开关与插件参数（取值优先级见下）。

        plugins   → 构造参数 plugins=（None / 名称序列 / {短名: bool}）；
                    None 时沿用 config.py 的 PLUGINS，再回退「全部启用」
        overrides → {MakeWord 属性名: 构造参数值}，None 表示不覆盖

        插件参数的优先级（由低到高）：
          1. 类属性（内置默认，见类顶部的 table_* / symbol_* 属性）
          2. config.py 的 TABLE_STYLE / SYMBOL_FONT（只覆盖写了的项）
          3. 构造参数（本方法的 overrides）
        属性名与插件关键字参数的对应关系写在 plugins/__init__.py 的
        Plugin.config 里（例如 top_border_pt → table_top_border_pt）。
        """
        # ---- 1) 插件开关 ----
        spec = plugins if plugins is not None else self._settings.plugins
        try:
            self.plugin_enabled = _plugins.resolve_enabled(spec)
        except ValueError as exc:
            raise MakeWordError(str(exc))

        # ---- 2) 插件参数：config.py 覆盖类属性 ----
        for plugin_name, options in self._settings.plugin_overrides().items():
            plugin = _plugins.PLUGIN_BY_NAME[plugin_name]
            for keyword, value in options.items():
                setattr(self, plugin.config[keyword], value)

        # ---- 3) 构造参数覆盖上面的一切 ----
        for name, value in overrides.items():
            if value is not None:
                setattr(self, name, value)

        # ---- 4) 校验 ----
        # 三线表：三边为非负 pt、行距为正数倍
        for name in ("table_top_border_pt", "table_header_border_pt",
                     "table_bottom_border_pt"):
            value = getattr(self, name)
            if isinstance(value, bool) or not isinstance(value, (int, float)) \
                    or value < 0:
                raise MakeWordError(f"{name} 必须为非负数（pt）: {value!r}")
        spacing = self.table_line_spacing
        if isinstance(spacing, bool) or not isinstance(spacing, (int, float)) \
                or spacing <= 0:
            raise MakeWordError(
                f"table_line_spacing 必须为正数（倍数）: {spacing!r}"
            )
        # 符号字体：字体/语言为非空字符串，符号清单为单字符列表（或 None）
        for name in ("symbol_font_name", "symbol_font_lang"):
            value = getattr(self, name)
            if not isinstance(value, str) or not value.strip():
                raise MakeWordError(f"{name} 必须为非空字符串: {value!r}")
        for name in ("symbol_extra_symbols", "symbol_symbols"):
            value = getattr(self, name)
            if value is None:
                continue
            if isinstance(value, str) or not isinstance(value, (list, tuple)):
                raise MakeWordError(
                    f"{name} 必须是单字符字符串的列表（或 None）: {value!r}"
                )
            for item in value:
                if not isinstance(item, str) or len(item) != 1:
                    raise MakeWordError(
                        f"{name} 里有非单字符项: {item!r}"
                    )

    # ------------------------------------------------------------
    # 输入路径：规范化 → 返回（项目目录、Markdown 路径、项目名、
    # Markdown 文件名、是否使用包内示例）
    # 相对路径只检查当前目录下是否存在该文件；
    # 绝对路径直接使用（项目目录 = 文件所在目录）
    # ------------------------------------------------------------

    def _normalize_input(self, raw):
        """把输入路径规范化为（项目目录、Markdown 路径、项目名、文件名、是否包内示例）。

        规则：
          - 绝对路径（POSIX / 或 Windows 盘符）：直接使用，项目目录 = 文件所在目录；
          - 相对路径：只检查当前目录下是否存在该文件；
          - 输入恰为包内示例（dir_pmw_test/test.md）时，
            任意目录下运行均直接使用包里的测试，并标记 using_test_example。
        """
        path = str(raw).replace("\\", "/")

        while path.startswith("./"):
            path = path[2:]

        if not path:
            raise MakeWordError(f"路径不能为空: {raw}")

        # 绝对路径（POSIX / Windows 盘符）：项目可位于任意位置
        if path.startswith("/") or re.match(r"^[A-Za-z]:/", path):
            return self._project_from_file(Path(path), raw, False)

        # 相对路径：只检查当前目录下是否存在该文件
        if "//" in "/" + path + "/" or "/./" in "/" + path + "/":
            raise MakeWordError(f"路径不能包含多余的 ./ 或 //: {raw}")

        # 包内示例：任意目录下运行均直接使用包里的测试
        is_test_input = path == DEFAULT_MARKDOWN_INPUT or (
            os.name == "nt"
            and os.path.normcase(path)
            == os.path.normcase(DEFAULT_MARKDOWN_INPUT)
        )

        if is_test_input:
            return self._project_from_file(self.root / path, raw, True)

        candidate = Path.cwd() / path

        if not candidate.is_file():
            raise MakeWordError(
                "找不到 Markdown 文件（相对当前目录）: "
                + _display_path(candidate)
            )

        return self._project_from_file(candidate, raw, False)

    def _project_from_file(self, md_path, raw, using_test_example):
        """由 Markdown 文件位置推导项目目录/项目名/文件名。"""
        resolved = md_path.resolve()
        project_dir = resolved.parent
        project_name = project_dir.name

        if not project_name:
            raise MakeWordError(f"无法确定项目目录: {raw}")

        return (
            project_dir,
            resolved,
            project_name,
            resolved.name,
            using_test_example,
        )

    # ------------------------------------------------------------
    # 资源路径：绝对路径直接使用，相对路径相对包根目录
    # ------------------------------------------------------------

    def _resolve_resource(self, value):
        """资源路径：绝对路径直接使用，相对路径相对包根目录。"""
        path = Path(str(value))

        if path.is_absolute():
            return path

        return self.root / path

    def _resolve_cli_resource(self, value):
        """命令行指定资源的路径：相对路径相对当前目录，绝对路径直接使用。

        与 _resolve_resource（相对包根）不同：-bib/-csl/-yaml/-docx
        由用户在调用处给出，自然以调用时的当前目录为基准。
        """
        path = Path(str(value))

        if path.is_absolute():
            return path

        return Path.cwd() / path

    def _resolve_project_resource(self, value):
        """项目资源路径：优先项目目录下的同名文件，缺失时回退包根目录。

        只按文件名（value 的 basename）在 *.md 所在项目目录下匹配，
        与 value 的目录部分无关，保证项目自带 ref.csl / ref.yaml /
        ref.docx 时优先使用项目版本、未自带时静默回退包内默认版本。
        """
        candidate = self.project_dir / Path(str(value)).name

        if candidate.is_file():
            return candidate

        return self._resolve_resource(value)

    # ------------------------------------------------------------
    # 检查：命令与文件，缺失的一次性列出
    # ------------------------------------------------------------

    def check(self):
        """检查命令与必需文件，缺失的一次性列出（抛 MakeWordError）。

        顺序：外部命令（pandoc、pandoc-crossref）→ 参考文献回退 →
        输入与全部资源文件（CSL、元数据、模板、核心脚本、启用的插件文件）。
        参考文献回退等警告暂存到 _warnings，由 convert() 统一在末尾输出。
        """
        missing_commands = [
            command
            for command in (self.pandoc, self.pandoc_crossref)
            if shutil.which(command) is None
        ]
        if missing_commands:
            raise MakeWordError("缺少以下命令，请先安装:", missing_commands)

        # 参考文献：-bib 指定时直接检查存在性；
        # 否则项目目录优先、缺失时回退 FALLBACK_BIBLIOGRAPHY_DIR
        if self.bib_from_cli:
            if not self.bibliography_path.is_file():
                raise MakeWordError(
                    "缺少以下文件:", [_display_path(self.bibliography_path)]
                )
        elif not self.bibliography_path.is_file():
            fallback = self._resolve_resource(
                Path(self.FALLBACK_BIBLIOGRAPHY_DIR)
                / self.BIBLIOGRAPHY_FILENAME
            )
            if fallback.is_file():
                # 暂不输出：统一放到资源行之后的 [WARNING] 区
                self._warnings.append(
                    f"项目目录下不存在 {self.BIBLIOGRAPHY_FILENAME}，"
                    f"改用: {self.FALLBACK_BIBLIOGRAPHY_DIR}/"
                    f"{self.BIBLIOGRAPHY_FILENAME}"
                )
                self.bibliography_path = fallback
            else:
                raise MakeWordError(
                    f"项目目录和 {self.FALLBACK_BIBLIOGRAPHY_DIR}/ 目录下均不存在 "
                    f"{self.BIBLIOGRAPHY_FILENAME}",
                    [
                        _display_path(
                            self.project_dir / self.BIBLIOGRAPHY_FILENAME
                        ),
                        _display_path(fallback),
                    ],
                )

        required_files = [
            self.markdown_path,
            self.bibliography_path,
            self.csl_path,
            self.metadata_path,
            self.reference_doc_path,
            self._resolve_resource(self.RESTORE_SVG_SCRIPT_FILENAME),
            self._resolve_resource(self.HELPER_FILENAME),
        ]
        # 只检查「启用的插件」的文件：关掉的插件即使缺文件也不报错
        for plugin in self.enabled_plugins():
            required_files.append(self._resolve_resource(plugin.path))
        if self.enabled_plugins("lua"):
            required_files.append(
                self._resolve_resource(_plugins.LUA_COMMON)
            )

        missing_files = [
            _display_path(path) for path in required_files if not path.is_file()
        ]
        if missing_files:
            raise MakeWordError("缺少以下文件:", missing_files)

    # ------------------------------------------------------------
    # 插件：启用开关、参数与信息行
    # ------------------------------------------------------------

    def enabled_plugins(self, kind=None):
        """启用的插件列表（保持 plugins/__init__.py 的清单顺序）。

        kind=None 为全部插件；"lua" 只要 pandoc Lua 插件；
        "docx" 只要 docx 后处理插件。
        """
        return [
            plugin
            for plugin in _plugins.PLUGINS
            if self.plugin_enabled[plugin.name]
            and (kind is None or plugin.kind == kind)
        ]

    def set_plugin_enabled(self, name, enabled=True):
        """开 / 关某个插件（name 为 plugins/__init__.py 里的短名）。"""
        if name not in self.plugin_enabled:
            raise MakeWordError(
                f"未知插件: {name}"
                f"（可选: {' / '.join(_plugins.PLUGIN_NAMES)}）"
            )
        self.plugin_enabled[name] = bool(enabled)
        return self

    def _plugin_options(self, plugin):
        """取某插件当前的参数：{插件关键字参数: MakeWord 属性值}。"""
        return {
            keyword: getattr(self, attribute)
            for keyword, attribute in plugin.config.items()
        }

    def _print_plugin_info(self):
        """输出插件信息行：`[PLUGIN  ] 短名 : 启用/未启用`（每个插件一行）。"""
        for plugin in _plugins.PLUGINS:
            state = "启用" if self.plugin_enabled[plugin.name] else "未启用"
            print_info("PLUGIN", _helper.format_option(plugin.name, state))

    # ------------------------------------------------------------
    # 完整转换流程
    # ------------------------------------------------------------

    def convert(self):
        """完整转换流程：① 检查 → ② pandoc → ③ 恢复 SVG → ④ docx 后处理插件。

        启动时输出全部资源（INPUT 与 -bib/-csl/-yaml/-docx 选项行，
        路径均为绝对路径；-svg 行为选定的后端名）；启动阶段的警告统一
        排在 [OUTPUT] 之后；总耗时用 TIME 标签输出。
        """
        start = time.monotonic()

        # 应用输出编码（-encoding 优先，否则沿用启动时的自动判定），并在开头
        # 打印运行环境、实际编码与乱码时的覆盖方法
        try:
            output_encoding, encoding_note = (
                _helper.configure_stdio_encoding(self.encoding)
            )
        except ValueError as exc:
            raise MakeWordError(str(exc))
        print_info(
            "ENCODING",
            _helper.format_option(
                "-encoding", output_encoding, encoding_note
            ),
        )
        # 解释器信息：pip 安装与 pmw / pmw.bat 运行可能不是同一个
        # Python，"装了的包却检测不到"时先对比这里与 pip 的路径
        print_info(
            "PYTHON",
            _helper.format_option(
                "python path",
                sys.executable,
                f"版本：{sys.version.split()[0]}-"
                f"{struct.calcsize('P') * 8}bit",
            ),
        )

        # check() 只把回退类警告暂存到 _warnings，等资源行全部打印后再输出
        self._warnings.clear()
        # config.py 的提醒（未知配置项等）排在其它启动警告之前
        self._warnings.extend(self._settings.warnings)
        self.check()

        # 资源行：输入行只显示 Markdown 路径，输出由下一行 [OUTPUT] 单独给出
        print_info(
            "INPUT",
            _helper.format_option(
                "-input/-i", str(self.markdown_path.resolve())
            ),
        )
        print_info(
            "BIB",
            _helper.format_option("-bib", str(self.bibliography_path)),
        )
        print_info(
            "CSL",
            _helper.format_option("-csl", str(self.csl_path)),
        )
        print_info(
            "YAML",
            _helper.format_option("-yaml", str(self.metadata_path)),
        )
        print_info(
            "DOCX",
            _helper.format_option("-docx", str(self.reference_doc_path)),
        )

        # SVG→PNG 后端：detect_backends() 取状态表，resolve_backend() 按
        # -svg 或平台默认顺序选择；显示即所用，指定后端不可用/未知时报错。
        status = _helper.detect_backends()
        try:
            selected, _ = _helper.resolve_backend(self.svg_backend, status)
        except ValueError as exc:
            raise MakeWordError(str(exc))

        if selected is None:
            self._warnings.append(
                "未检测到 SVG→PNG 后端：pip install resvg-py"
                "（自带渲染引擎，无需系统运行库）"
            )
        else:
            print_info(
                "SVG",
                _helper.format_option(
                    "-svg",
                    selected,
                    "自动选择" if self.svg_backend is None else "-svg 指定",
                ),
            )

        if self.using_test_example:
            # “使用包内示例”为 6 个汉字，占 12 个终端显示列；
            # 补 2 个空格凑满 14 列，使冒号与资源选项行的冒号对齐
            self._warnings.append(
                f"使用包内示例  : {DEFAULT_MARKDOWN_INPUT}"
            )

        # 输出路径行：两个入口（pmw / pmw.bat 与 pmw_md2word.sh）都始终打印，
        # 保证不同环境的输出结构一致
        print_info(
            "OUTPUT",
            _helper.format_option(
                "-output/-o", str(self.output_docx.resolve())
            ),
        )

        # 配置文件来源一行：读到哪份 config.py（或「使用内置默认」）
        print_info(
            "CONFIG",
            _helper.format_option("config.py", self._settings.display),
        )

        # 所有启动阶段警告统一放在信息块最后
        for warning in self._warnings:
            print_warn(warning)

        # 警告之后输出插件信息：每个插件一行，标明 启用 / 未启用
        self._print_plugin_info()

        # 两个后端的可用性一并列出，便于确认 -svg 与自动选择的环境前提；
        # rsvg-convert 后固定两个空格，与 README / ARCHITECTURE 示例一致
        print_info(
            "BACKEND",
            f"rsvg-convert  : {'可用' if status['rsvg-convert'] else '不可用'}；"
            f"resvg : {'可用' if status['resvg'] else '不可用'}",
        )

        self.cache_dir.mkdir(parents=True, exist_ok=True)

        env = os.environ.copy()
        # 以下变量名由两个 SVG 缓存过滤器共用，不可随意改名。
        # SVG_PYTHON/SVG_HELPER 让 Lua 侧无需自行探测解释器与脚本位置。
        env["SVG_PROJECT_NAME"] = self.project_name
        env["SVG_MD_BASENAME"] = self.markdown_basename
        env["SVG_PYTHON"] = sys.executable
        env["SVG_HELPER"] = str(
            self._resolve_resource(self.HELPER_FILENAME)
        )
        env["SVG_DPI"] = str(self.dpi)
        env["SVG_JOBS"] = str(self.jobs)
        # 选定后端经环境变量传给插件（经 core/helper.py），保证转换阶段与启动显示一致
        if selected is not None:
            env["SVG_BACKEND"] = selected
        # Lua 过滤器据此决定是否输出 ANSI 颜色（stderr 非终端时纯文本）
        env["PMW_COLOR"] = "1" if STDERR_COLOR else "0"

        self._run_pandoc(env)

        print_separator()
        print_info("DONE", "pandoc done!")

        if self.plugin_enabled["svg_cache"]:
            self._restore_svg()
        else:
            print_warn("插件 svg_cache 已关闭，跳过步骤 ③ 的恢复 SVG。")

        self._apply_docx_plugins()

        print_separator()
        print_info("DONE", "all done!")
        print_separator()
        print_info("TIME", f"{time.monotonic() - start:.2f}s")

    # ------------------------------------------------------------
    # 步骤 ②: pandoc 转换 Markdown → 中间 docx
    # ------------------------------------------------------------

    def _run_pandoc(self, env):
        """步骤 ②：pandoc 转换 Markdown → 中间 docx。

        env 中携带 SVG_* 环境变量，供 SVG 缓存过滤器读取（项目名、
        Markdown 基名、Python 路径、core/helper.py 路径、dpi/jobs、选定后端），
        PMW_COLOR 控制 Lua 侧是否输出 ANSI 颜色。

        pandoc 与 Lua 过滤器的输出经管道捕获后由本进程重新写出：
        两者始终以 UTF-8 输出，直接透传时伪终端/Cygwin 等环境会按
        系统代码页（如 GBK）解释字节而显示乱码；统一经本进程的流
        输出后，字节编码与本进程协商结果一致
        （编码协商见 helper.configure_stdio_encoding）。
        """
        args = [
            self.pandoc,
            str(self.metadata_path),
            "--metadata", "link-citations=true",
            "--metadata", "subtitle=",
            "--metadata", "author=",
            "--metadata", "reference-section-title=References",
            str(self.markdown_path),
            f"--output={self.intermediate_docx}",
            f"--bibliography={self.bibliography_path}",
            f"--csl={self.csl_path}",
            "--table-of-contents=false",
            "--verbose",
            "--from=markdown+subscript+raw_html+all_symbols_escapable",
            f"--filter={self.pandoc_crossref}",
            "--citeproc",
        ]
        for plugin in self.enabled_plugins("lua"):
            args.append(f"--lua-filter={self._resolve_resource(plugin.path)}")
        args.append(
            f"--reference-doc={self.reference_doc_path}"
        )

        # cwd 为项目父目录：Lua 过滤器以此为基准解析项目内路径。
        # 包内项目（父目录 = 包根目录）与绝对路径项目行为一致。
        proc = subprocess.Popen(
            args,
            cwd=str(self.project_dir.parent),
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )

        threads = [
            threading.Thread(
                target=_pump_pipe, args=(proc.stdout, sys.stdout), daemon=True
            ),
            threading.Thread(
                target=_pump_pipe, args=(proc.stderr, sys.stderr), daemon=True
            ),
        ]
        for thread in threads:
            thread.start()

        try:
            returncode = proc.wait()
        except KeyboardInterrupt:
            proc.kill()
            raise

        for thread in threads:
            thread.join()

        if returncode != 0:
            raise subprocess.CalledProcessError(returncode, args)

    # ------------------------------------------------------------
    # 步骤 ③: 根据 manifest 把中间 docx 中的 PNG 还原为 SVG
    # core/restore_svg.py 自动选用 lxml（更快）或纯标准库，输出等价
    # ------------------------------------------------------------

    def _restore_svg(self):
        """步骤 ③：根据 manifest 把中间 docx 中的 PNG 还原为 SVG。"""
        _restore_svg.restore(
            self.intermediate_docx.resolve(),
            self.output_docx.resolve(),
            self.manifest_path.resolve(),
        )

    # ------------------------------------------------------------
    # 步骤 ④: docx 后处理插件（plugins/5_table_style.py、
    # plugins/6_symbol_font.py），按插件清单顺序依次原地改写输出 docx
    # 与 pmw_md2word.sh 以子进程调用的同一份实现，输出逐行一致
    # ------------------------------------------------------------

    def _apply_docx_plugins(self):
        """步骤 ④：依次调用启用的 docx 后处理插件（原地改写输出 docx）。"""
        for plugin in self.enabled_plugins("docx"):
            module = plugin.module()
            module.process(
                self.output_docx.resolve(),
                None,
                **self._plugin_options(plugin),
            )

