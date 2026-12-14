#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
make_word.py —— 跨平台 Markdown → Word 转换器（Python 入口）

与 pmw_md2word.sh 等价：
  1. 校验输入路径（相对路径相对当前目录，绝对路径直接使用；
     包内示例任意目录下运行均可）
  2. 检查 pandoc、pandoc-crossref 与必需文件，缺失时一次性列出
  3. pandoc 转换 Markdown → 中间 docx（pandoc-crossref + citeproc + 4 个 Lua 过滤器，
     其中 4_svg_cache_portable.lua 把 SVG 并行转 PNG 并缓存）
  4. 恢复 SVG 矢量图 → 最终 docx

临时文件（中间 docx、manifest、PNG 缓存、任务文件）位于项目目录的 tmp/ 子目录。
最终输出：项目目录/文件名.docx

用法：
  pmw [选项] [项目目录/文件名.md]          （Linux / macOS）
  pmw.bat [选项] [项目目录/文件名.md]      （Windows）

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
    -encoding 编码      终端输出编码（默认自动识别；如 utf-8 / gbk）。
                   等价于设置环境变量 PMW_ENCODING，但优先级更高

  示例：
  pmw test/main.md                     # 相对路径：相对当前目录（test 为任意测试项目）
  pmw -i test/main.md                  # 指定输入（等价于位置参数）
  pmw -input /任意目录/项目/main.md     # 绝对路径：项目目录可位于任意位置
  pmw test/main.md -o paper.docx       # 指定输出（等价于 -output）
  pmw test/main.md -svg resvg          # 显式指定 SVG→PNG 转换后端
  pmw test/main.md -encoding gbk       # 强制终端输出编码（乱码时排查用）
  pmw test/main.md -bib ref.bib -csl ref.csl -yaml ref.yaml -docx ref.docx -o paper.docx
  python -m pmw_md2word [选项] [项目目录/文件名.md]
  python make_word.py [选项] [项目目录/文件名.md]  # 或直接运行脚本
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

# 包根目录：内置资源与回退文件的基准位置
ROOT = Path(__file__).resolve().parent

# 无参数运行时的默认输入（包内示例，任意目录下可用）
DEFAULT_MARKDOWN_INPUT = "dir_pmw_test/test.md"

# 资源默认文件名：项目目录优先，缺失时回退包根目录；
# 参考文献额外回退 FALLBACK_BIBLIOGRAPHY_DIR 下的同名文件
BIBLIOGRAPHY_FILENAME = "导出的条目.bib"
FALLBACK_BIBLIOGRAPHY_DIR = "dir_pmw_test"

CSL_STYLE_FILENAME = "ref.csl"
REFERENCE_DOC_FILENAME = "ref.docx"
METADATA_FILENAME = "ref.yaml"
RESTORE_SVG_SCRIPT_FILENAME = "restore_svg.py"
HELPER_FILENAME = "helper.py"

# Lua 过滤器：顺序即 Pandoc 执行顺序（跨平台流程）
LUA_FILTER_FILENAMES = [
    "1_fix_etal.lua",
    "2_breaks.lua",
    "3_replace_nbsp.lua",
    "4_svg_cache_portable.lua",
]

try:
    from . import restore_svg as _restore_svg
except ImportError:
    import restore_svg as _restore_svg

try:
    from . import helper as _helper
except ImportError:
    import helper as _helper


# 输出编码协商（跨平台防乱码，详见 helper.resolve_output_encoding）：
#   真实控制台 / Git Bash / VS Code → UTF-8（并切控制台代码页 65001）；
#   MobaXterm / Cygwin 伪终端、管道、重定向 → 系统代码页（中文 = GBK）；
#   -encoding 参数（其次 PMW_ENCODING / PYTHONIOENCODING）可强制指定。
# 代码页与输出字节始终一致，因此不再依赖 bat 里的 chcp 65001。
# 导入时先应用一次自动判定，保证 convert() 之前的输出编码已就位。
_helper.configure_stdio_encoding()


# ------------------------------------------------------------
# 日志：与 pmw_md2word.sh 一致的彩色输出
# ------------------------------------------------------------

class C:
    """包装层 ANSI 配色（与 pmw_md2word.sh 的转义序列保持一致）。"""

    RESET = "\033[0m"
    BOLD = "\033[1m"
    RED = "\033[38;2;189;0;38m"       # #BD0026 错误信息
    PURPLE = "\033[38;2;139;32;138m"   # #8B208A，包装层信息、警告与分割线统一紫色


# 颜色仅在终端启用：重定向到文件/管道时输出纯文本，
# 避免日志中出现转义序列乱码（检测逻辑见 helper.py）。
_STDOUT_COLOR = _helper.stream_supports_color(sys.stdout)
_STDERR_COLOR = _helper.stream_supports_color(sys.stderr)


def print_error(message):
    """输出一行红色 ERROR（#BD0026，写到 stderr）。"""
    if _STDERR_COLOR:
        sys.stderr.write(
            f"{C.BOLD}{C.RED}[{'ERROR':<8}]{C.RESET} {C.RED}{message}{C.RESET}\n"
        )
    else:
        sys.stderr.write(f"[{'ERROR':<8}] {message}\n")
    sys.stderr.flush()


def print_error_item(message):
    """输出缺失项明细（4 空格缩进 + 短横线），用于命令/文件清单。"""
    if _STDERR_COLOR:
        sys.stderr.write(f"{C.RED}    - {message}{C.RESET}\n")
    else:
        sys.stderr.write(f"    - {message}\n")
    sys.stderr.flush()


def print_warn(message):
    """输出紫色 WARNING（#8B208A）。

    启动阶段警告与资源信息行同走 stdout：这样即使调用方把 stdout/stderr
    分开捕获，警告仍排在信息块最后，而不会因 stderr 被先展示而跑到开头。
    """
    print_info("WARNING", message)


def print_info(tag, message):
    """输出包装层信息（紫色，写到 stdout；flush 保证与子进程输出顺序一致）。"""
    # flush：重定向/管道下 Python stdout 全缓冲，若不 flush，
    # 启动信息会排到 pandoc 子进程输出之后（终端下行缓冲无此问题）。
    # 包装层的启动/结束信息统一紫色（#8B208A），插件层的
    # FILTER/DONE 红、中间 INFO 绿由各插件自己控制。
    if _STDOUT_COLOR:
        print(f"{C.PURPLE}{C.BOLD}[{tag:<8}]{C.RESET} {C.PURPLE}{message}{C.RESET}", flush=True)
    else:
        print(f"[{tag:<8}] {message}", flush=True)


def print_separator():
    """输出 88 字符紫色分割线（与 Lua 过滤器/restore_svg.py 一致）。"""
    if _STDOUT_COLOR:
        print(f"{C.PURPLE}{'─' * 88}{C.RESET}", flush=True)
    else:
        print("─" * 88, flush=True)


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
      dpi（SVG → PNG 分辨率） / jobs（并行转换线程数）
      资源文件名：BIBLIOGRAPHY_FILENAME / FALLBACK_BIBLIOGRAPHY_DIR
        CSL_STYLE_FILENAME / REFERENCE_DOC_FILENAME / METADATA_FILENAME
        RESTORE_SVG_SCRIPT_FILENAME / HELPER_FILENAME
        LUA_FILTER_FILENAMES
        资源文件优先 *.md 所在项目目录下的同名文件（按文件名匹配），
        缺失时回退包根目录；绝对路径直接使用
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

    def __init__(
        self,
        md_input=DEFAULT_MARKDOWN_INPUT,
        *,
        pandoc="pandoc",
        pandoc_crossref="pandoc-crossref",
        dpi=_helper.DEFAULT_DPI,
        jobs=_helper.DEFAULT_JOBS,
        BIBLIOGRAPHY_FILENAME=BIBLIOGRAPHY_FILENAME,
        FALLBACK_BIBLIOGRAPHY_DIR=FALLBACK_BIBLIOGRAPHY_DIR,
        CSL_STYLE_FILENAME=CSL_STYLE_FILENAME,
        REFERENCE_DOC_FILENAME=REFERENCE_DOC_FILENAME,
        METADATA_FILENAME=METADATA_FILENAME,
        RESTORE_SVG_SCRIPT_FILENAME=RESTORE_SVG_SCRIPT_FILENAME,
        HELPER_FILENAME=HELPER_FILENAME,
        LUA_FILTER_FILENAMES=LUA_FILTER_FILENAMES,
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
        self.dpi = dpi
        self.jobs = jobs
        self.root = ROOT
        # 启动阶段（check/后端选择/包内示例）产生的警告暂存于此，
        # 由 convert() 在全部资源行打印完后统一输出，避免打断信息块。
        self._warnings = []

        # 参数校验：避免错误值在深层（helper/Lua/pandoc）以晦涩报错暴露
        for name, value in (("dpi", dpi), ("jobs", jobs)):
            if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
                raise MakeWordError(f"{name} 必须为正整数: {value!r}")

        if (
            isinstance(LUA_FILTER_FILENAMES, (str, bytes))
            or not LUA_FILTER_FILENAMES
        ):
            raise MakeWordError(
                "LUA_FILTER_FILENAMES 必须为非空序列: "
                f"{LUA_FILTER_FILENAMES!r}"
            )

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
        self.LUA_FILTER_FILENAMES = list(LUA_FILTER_FILENAMES)

        (
            self.project_dir,
            self.markdown_path,
            self.project_name,
            self.markdown_filename,
            self.using_test_example,
        ) = self._normalize_input(md_input)
        self.markdown_basename = Path(self.markdown_filename).stem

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
        输入与全部资源文件（CSL、元数据、模板、恢复脚本、Lua 过滤器）。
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

        required_files = (
            [
                self.markdown_path,
                self.bibliography_path,
                self.csl_path,
                self.metadata_path,
                self.reference_doc_path,
            ]
            + [
                self._resolve_resource(name)
                for name in (
                    self.RESTORE_SVG_SCRIPT_FILENAME,
                    self.HELPER_FILENAME,
                )
            ]
            + [
                self._resolve_resource(name)
                for name in self.LUA_FILTER_FILENAMES
            ]
        )

        missing_files = [
            _display_path(path) for path in required_files if not path.is_file()
        ]
        if missing_files:
            raise MakeWordError("缺少以下文件:", missing_files)

    # ------------------------------------------------------------
    # 完整转换流程
    # ------------------------------------------------------------

    def convert(self):
        """完整转换流程：检查 → pandoc（含交叉引用与 SVG→PNG 缓存）→ 恢复 SVG。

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

        # 所有启动阶段警告统一放在信息块最后
        for warning in self._warnings:
            print_warn(warning)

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
        # 选定后端经环境变量传给 helper.py，保证转换阶段与启动显示一致
        if selected is not None:
            env["SVG_BACKEND"] = selected
        # Lua 过滤器据此决定是否输出 ANSI 颜色（stderr 非终端时纯文本）
        env["PMW_COLOR"] = "1" if _STDERR_COLOR else "0"

        self._run_pandoc(env)

        print_separator()
        print_info("DONE", "pandoc done!")
        print_separator()

        self._restore_svg()

        print_separator()
        print_info("DONE", "all done!")
        print_separator()
        print_info("TIME", f"{time.monotonic() - start:.2f}s")

    # ------------------------------------------------------------
    # 步骤 1: pandoc 转换 Markdown → 中间 docx
    # ------------------------------------------------------------

    def _run_pandoc(self, env):
        """步骤 1：pandoc 转换 Markdown → 中间 docx。

        env 中携带 SVG_* 环境变量，供 SVG 缓存过滤器读取（项目名、
        Markdown 基名、Python 路径、helper.py 路径、dpi/jobs、选定后端），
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
        for name in self.LUA_FILTER_FILENAMES:
            args.append(f"--lua-filter={self._resolve_resource(name)}")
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
    # 步骤 2: 根据 manifest 把中间 docx 中的 PNG 还原为 SVG
    # restore_svg.py 自动选用 lxml（更快）或纯标准库，输出等价
    # ------------------------------------------------------------

    def _restore_svg(self):
        """步骤 2：根据 manifest 把中间 docx 中的 PNG 还原为 SVG。"""
        _restore_svg.restore(
            self.intermediate_docx.resolve(),
            self.output_docx.resolve(),
            self.manifest_path.resolve(),
        )


# ------------------------------------------------------------
# CLI 入口
# ------------------------------------------------------------

def main(argv=None):
    """CLI 入口：pmw / pmw.bat [选项] [项目目录/文件名.md]；无位置参数时用包内示例。

    选项（顺序不限，空格分隔取值）：-input/-i、-bib、-csl、-yaml、
    -docx、-output/-o、-svg、-encoding。
    返回码：0 成功；1 转换/校验失败；130 用户中断（Ctrl-C）。
    """
    argv = list(sys.argv[1:] if argv is None else argv)

    option_keys = {
        "-input": "input",
        "-i": "input",
        "-bib": "bib",
        "-csl": "csl",
        "-yaml": "yaml",
        "-docx": "docx",
        "-output": "output",
        "-o": "output",
        "-svg": "svg",
        "-encoding": "encoding",
    }

    md_input = None
    overrides = {}

    i = 0
    while i < len(argv):
        arg = argv[i]

        if arg in option_keys:
            if i + 1 >= len(argv) or not argv[i + 1]:
                print_error(f"选项 {arg} 缺少参数值")
                return 1
            key = option_keys[arg]
            if key == "input":
                if md_input is not None:
                    print_error(
                        "输入已指定（位置参数与 -input 不能同时使用）"
                    )
                    return 1
                md_input = argv[i + 1]
            else:
                overrides[key] = argv[i + 1]
            i += 2
        elif arg.startswith("-"):
            print_error(f"未知选项: {arg}")
            return 1
        else:
            if md_input is not None:
                print_error(
                    "参数过多，用法: pmw / pmw.bat / pmw_md2word.sh "
                    "[选项] [项目目录/文件名.md]"
                )
                return 1
            md_input = arg
            i += 1

    if md_input is None:
        md_input = DEFAULT_MARKDOWN_INPUT

    try:
        MakeWord(md_input, **overrides).convert()
    except MakeWordError as exc:
        print_error(str(exc))
        for item in exc.items:
            print_error_item(item)
        return 1
    except subprocess.CalledProcessError as exc:
        print_error(f"pandoc 执行失败（返回码 {exc.returncode}）")
        return 1
    except KeyboardInterrupt:
        return 130
    except Exception as exc:
        print_error(str(exc))
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
