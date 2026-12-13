#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
make_word.py —— 跨平台 Markdown → Word 转换器（Python 入口）

与 pmw_md2word.sh 等价：
  1. 校验输入路径（相对路径相对当前目录，绝对路径直接使用；
     包内测试例子任意目录下运行均可）
  2. 检查 pandoc、pandoc-crossref 与必需文件，缺失时一次性列出
  3. pandoc 转换 Markdown → 中间 docx（pandoc-crossref + citeproc + 4 个 Lua 过滤器，
     其中 4_svg_cache_portable.lua 把 SVG 并行转 PNG 并缓存）
  4. 恢复 SVG 矢量图 → 最终 docx

临时文件（中间 docx、manifest、PNG 缓存、任务文件）位于项目目录的 tmp/ 子目录。
最终输出：项目目录/文件名.docx

用法：
  pmw [选项] [项目目录/文件名.md]

  选项（顺序不限，均可省略；相对路径相对当前目录）：
    -bib 路径      参考文献文件（默认：项目目录/导出的条目.bib，缺失回退 dir_pmw_test）
    -csl 路径      CSL 样式文件（默认：项目目录/ref.csl，缺失回退包内）
    -yaml 路径     元数据文件（默认：项目目录/ref.yaml，缺失回退包内）
    -docx 路径     Word 样式模板（默认：项目目录/ref.docx，缺失回退包内）
    -o 名字.docx   输出 Word 文件名（默认：输入文件基名.docx；无 .docx 后缀时自动补上）

  示例：
  pmw test/main.md                     # 相对路径：相对当前目录（test 为任意测试项目）
  pmw /任意目录/项目/main.md            # 绝对路径：项目目录可位于任意位置
  pmw test/main.md -bib ref.bib -csl ref.csl -yaml ref.yaml -docx ref.docx -o paper.docx
  python -m pmw_md2word [选项] [项目目录/文件名.md]
  python make_word.py [选项] [项目目录/文件名.md]  # 或直接运行脚本
"""

import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent

DEFAULT_MARKDOWN_INPUT = "dir_pmw_test/test.md"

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


# Windows 默认编码（如 cp1252）可能无法输出中文等字符，
# 统一改为 UTF-8 + 替换策略，避免 UnicodeEncodeError。
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


# ------------------------------------------------------------
# 日志：与 pmw_md2word.sh 一致的彩色输出
# ------------------------------------------------------------

class C:
    RESET = "\033[0m"
    BOLD = "\033[1m"
    RED = "\033[38;2;189;0;38m"       # #BD0026 错误信息
    PURPLE = "\033[38;2;139;32;138m"   # #8B208A，包装层信息、警告与分割线统一紫色


def print_error(message):
    # 错误统一红色（#BD0026）
    sys.stderr.write(
        f"{C.BOLD}{C.RED}[{'ERROR':<8}]{C.RESET} {C.RED}{message}{C.RESET}\n"
    )
    sys.stderr.flush()


def print_error_item(message):
    sys.stderr.write(f"{C.RED}    - {message}{C.RESET}\n")
    sys.stderr.flush()


def print_warn(message):
    # 包装层警告统一紫色（#8B208A），与启动/结束信息一致；
    # 插件层日志（FILTER/DONE 红、INFO 绿、WARNING 红）由各插件自己控制。
    sys.stderr.write(
        f"{C.PURPLE}{C.BOLD}[{'WARNING':<8}]{C.RESET} {C.PURPLE}{message}{C.RESET}\n"
    )
    sys.stderr.flush()


def print_info(tag, message):
    # flush：重定向/管道下 Python stdout 全缓冲，若不 flush，
    # 启动信息会排到 pandoc 子进程输出之后（终端下行缓冲无此问题）。
    # 包装层的启动/结束信息统一紫色（#8B208A），插件层的
    # FILTER/DONE 红、中间 INFO 绿由各插件自己控制。
    print(f"{C.PURPLE}{C.BOLD}[{tag:<8}]{C.RESET} {C.PURPLE}{message}{C.RESET}", flush=True)


def print_separator():
    print(f"{C.PURPLE}{'─' * 88}{C.RESET}", flush=True)


class MakeWordError(Exception):
    """转换错误；items 用于一次性列出缺失的命令/文件。"""

    def __init__(self, message, items=None):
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
      命令行覆盖（对应 -bib / -csl / -yaml / -docx / -o）：
        bib / csl / yaml / docx / output
        None 表示不覆盖；指定后直接使用（相对路径相对当前目录），
        不再走项目目录优先/回退逻辑
    """

    def __init__(
        self,
        md_input=DEFAULT_MARKDOWN_INPUT,
        *,
        pandoc="pandoc",
        pandoc_crossref="pandoc-crossref",
        dpi=300,
        jobs=256,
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
    ):
        self.md_input = md_input
        self.pandoc = pandoc
        self.pandoc_crossref = pandoc_crossref
        self.dpi = dpi
        self.jobs = jobs
        self.root = ROOT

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

        # -o 输出名：取 basename（输出始终在项目目录），无 .docx 后缀时自动补上。
        # 中间 docx 与 manifest 仍按输入基名命名，位于项目目录/tmp/。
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
    # Markdown 文件名、是否使用包内测试例子）
    # 相对路径只检查当前目录下是否存在该文件；
    # 绝对路径直接使用（项目目录 = 文件所在目录）
    # ------------------------------------------------------------

    def _normalize_input(self, raw):
        """把输入路径规范化为（项目目录、Markdown 路径、项目名、文件名、是否测试例子）。

        规则：
          - 绝对路径（POSIX / 或 Windows 盘符）：直接使用，项目目录 = 文件所在目录；
          - 相对路径：只检查当前目录下是否存在该文件；
          - 输入恰为包内测试例子（dir_pmw_test/test.md）时，
            任意目录下运行均直接使用包里的测试，并标记 using_test_example。
        """
        path = str(raw).replace("\\", "/")

        while path.startswith("./"):
            path = path[2:]

        if not path:
            raise MakeWordError(f"路径不能为空: {raw!r}")

        # 绝对路径（POSIX / Windows 盘符）：项目可位于任意位置
        if path.startswith("/") or re.match(r"^[A-Za-z]:/", path):
            return self._project_from_file(Path(path), raw, False)

        # 相对路径：只检查当前目录下是否存在该文件
        if "//" in "/" + path + "/" or "/./" in "/" + path + "/":
            raise MakeWordError(f"路径不能包含多余的 ./ 或 //: {raw}")

        # 包内测试例子：任意目录下运行均直接使用包里的测试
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
                print_warn(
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

        启动时输出全部资源文件路径（INPUT/BIB/CSL/YAML/DOCX）与
        SVG 转换后端检测结果（各后端可用性 + 实际选用项）；
        总耗时用 TIME 标签输出；使用包内测试例子时额外提示输出路径。
        """
        start = time.monotonic()

        self.check()

        print_info(
            "INPUT",
            f"{self.project_name}/{self.markdown_filename} -> "
            f"{self.project_name}/{self.word_output_filename}",
        )
        print_info("BIB", str(self.bibliography_path))
        print_info("CSL", str(self.csl_path))
        print_info("YAML", str(self.metadata_path))
        print_info("DOCX", str(self.reference_doc_path))

        # SVG→PNG 后端检测：列出全部后端可用性与实际选用项。
        # 检测函数与 helper.py 转换时的选择逻辑共用，显示即所用。
        selected, status = _helper.detect_backends()
        status_text = " / ".join(
            f"{name} {'可用' if ok else '不可用'}"
            for name, ok in status.items()
        )
        print_info("SVG", f"转换后端检测: {status_text}")

        if selected is None:
            print_warn(
                "未找到可用的 SVG → PNG 转换后端；"
                "文档不含 SVG 时可忽略，含 SVG 时转换将失败"
            )
        else:
            print_info("SVG", f"使用后端: {selected}")

        if self.using_test_example:
            print_warn(f"使用的是包内测试例子: {DEFAULT_MARKDOWN_INPUT}")
            print_info("OUTPUT", str(self.output_docx))

        self.cache_dir.mkdir(parents=True, exist_ok=True)

        env = os.environ.copy()
        # 变量名由 4_svg_cache_portable.lua 读取，不可随意改名。
        # SVG_PYTHON/SVG_HELPER 让 Lua 侧无需自行探测解释器与脚本位置。
        env["SVG_PROJECT_NAME"] = self.project_name
        env["SVG_MD_BASENAME"] = self.markdown_basename
        env["SVG_PYTHON"] = sys.executable
        env["SVG_HELPER"] = str(
            self._resolve_resource(self.HELPER_FILENAME)
        )
        env["SVG_DPI"] = str(self.dpi)
        env["SVG_JOBS"] = str(self.jobs)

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

        env 中携带 SVG_* 环境变量，供 4_svg_cache_portable.lua 读取
        （项目名、Markdown 基名、Python 路径、helper.py 路径、dpi/jobs）。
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
        subprocess.run(
            args,
            cwd=str(self.project_dir.parent),
            env=env,
            check=True,
        )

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
    """CLI 入口：pmw [选项] [项目目录/文件名.md]；无位置参数时用包内测试例子。

    选项（顺序不限，空格分隔取值）：-bib / -csl / -yaml / -docx / -o。
    返回码：0 成功；1 转换/校验失败；130 用户中断（Ctrl-C）。
    """
    argv = list(sys.argv[1:] if argv is None else argv)

    option_keys = {
        "-bib": "bib",
        "-csl": "csl",
        "-yaml": "yaml",
        "-docx": "docx",
        "-o": "output",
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
            overrides[option_keys[arg]] = argv[i + 1]
            i += 2
        elif arg.startswith("-"):
            print_error(f"未知选项: {arg}")
            return 1
        else:
            if md_input is not None:
                print_error("参数过多，用法: pmw [选项] [项目目录/文件名.md]")
                return 1
            md_input = arg
            i += 1

    md_input = md_input if md_input is not None else DEFAULT_MARKDOWN_INPUT

    try:
        MakeWord(md_input, **overrides).convert()
    except MakeWordError as exc:
        print_error(str(exc))
        for item in exc.items:
            print_error_item(item)
        return 1
    except subprocess.CalledProcessError as exc:
        print_error(f"命令执行失败: {exc}")
        return 1
    except KeyboardInterrupt:
        return 130
    except Exception as exc:
        print_error(str(exc))
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
