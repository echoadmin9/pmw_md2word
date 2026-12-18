#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
helper.py —— 核心与插件共用的辅助程序（跨平台）

两类用途：

1) 供 plugins/4_svg_cache_portable.lua 调用的本地辅助程序（命令行子命令）
   4_svg_cache_portable.lua（pandoc Lua 插件）只有标准 Lua 库，
   无法跨平台地计算 SHA-256、并行调用 SVG→PNG 转换后端，
   因此把这些能力封装在本程序中，由 Lua 过滤器通过命令行调用：

     helper.py sha256 <文件>...      输出每个文件的 SHA-256（每行 "摘要<TAB>路径"，
                                     一次调用可传多个文件，避免逐文件启动进程）
     helper.py parallel <任务文件>    并行执行任务文件（JSON Lines，每行
                                     {"svg": ..., "png": ..., "dpi": ...}）

2) 供核心（core/console.py、core/make_word.py、core/restore_svg.py）
   与插件（plugins/5_table_style.py、plugins/6_symbol_font.py）导入的公共函数：

     输出编码协商    configure_stdio_encoding / resolve_output_encoding
     选项行格式      format_option（14 列对齐）
     日志            log / log_warning / log_error / separator
                     （滤镜与插件统一格式：[TAG     ] 消息；
                      TAG_COLORS：FILTER/DONE/WARNING/ERROR 红，
                      INFO/TABLE/SYMBOL 绿）
     相对路径显示    script_label（[FILTER] 行统一显示 plugins/xxx、core/xxx）

SVG → PNG 后端选择（仅 parallel 子命令触发）：
  默认按平台优先级自动选择——Linux: rsvg-convert → resvg；
  其他系统（Windows/macOS）: resvg。
  其中 resvg 来自 pip 包 resvg-py：wheel 自带渲染引擎，不需要任何系统库，
  各平台（含 Windows 32/64 位）都能直接 pip 安装。
  core/make_word.py 的 -svg 参数可显式指定后端，选中的后端经 SVG_BACKEND
  环境变量传入，保证启动显示的"选用后端"与实际转换所用一致。
"""

import argparse
import codecs
import hashlib
import json
import locale
import os
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

# 默认转换参数：分辨率 300 dpi；最多 256 个并行转换任务
DEFAULT_DPI = 300
DEFAULT_JOBS = 256

# 选项行统一格式：冒号前的标签左对齐到固定 14 列（最长标签
# "python path" + 3 列），冒号用英文 ":"，冒号后紧跟一个空格；
# 值本身不再补空格，说明直接跟在值后的全角分号之后。
OPTION_NAME_WIDTH = 14


def format_option(option, value, note=None):
    """把选项与其值排成统一格式：`标签(14列): 值；说明`。

    note 为 None 时不追加分号与说明；值本身不做任何补齐。
    """
    line = f"{option:<{OPTION_NAME_WIDTH}}: {value}"
    if note is not None:
        line += f"；{note}"
    return line


# sha256 子命令的 stdout 是供 Lua 读取的协议通道（"摘要<TAB>路径"），
# 始终 UTF-8，不参与终端编码协商；parallel 成功时不写 stdout。
# make_word.py / restore_svg.py 的终端输出编码由
# configure_stdio_encoding() 按运行环境协商（见下文）。


def stream_supports_color(stream):
    """判断输出流是否应启用 ANSI 颜色（make_word.py / restore_svg.py 共用）。

    仅当流是终端时才用色：重定向到文件/管道时输出纯文本，
    避免日志中出现转义序列乱码。Windows 传统控制台（conhost）
    默认不解析 ANSI 转义，需先开启 VT 处理；开启失败（如句柄
    不是控制台）时禁用颜色。
    """
    try:
        if not stream.isatty():
            return False
    except Exception:
        return False

    if os.name != "nt":
        return True

    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32
        # -11 / -12 = STD_OUTPUT_HANDLE / STD_ERROR_HANDLE
        handle = kernel32.GetStdHandle(
            -11 if stream is sys.stdout else -12
        )
        mode = ctypes.c_uint32()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False
        ENABLE_VIRTUAL_TERMINAL_PROCESSING = 0x0004
        return bool(
            kernel32.SetConsoleMode(
                handle, mode.value | ENABLE_VIRTUAL_TERMINAL_PROCESSING
            )
        )
    except Exception:
        return False


# ============================================================
# 日志层：Lua 过滤器、插件与核心共用同一套配色与格式
# ============================================================

# ANSI 颜色码：配色与 Lua 过滤器统一（分割线紫色 #8B208A，
# FILTER/DONE/WARNING 红色 #BD0026，中间信息绿色 #37AB78）
class C:
    """ANSI 配色（色值与 Lua 过滤器、core/console.py 相同）。"""

    RESET = "\033[0m"
    BOLD = "\033[1m"
    PURPLE = "\033[38;2;139;32;138m"   # #8B208A 分割线
    GREEN = "\033[38;2;55;171;120m"    # #37AB78
    RED = "\033[38;2;189;0;38m"        # #BD0026


# 标签 → 颜色（与 Lua 插件配色统一：FILTER/DONE/WARNING 红色，
# 中间的 INFO/SVG/TABLE/SYMBOL 等信息输出绿色，消息不配色）
TAG_COLORS = {
    "FILTER": C.RED,
    "INFO": C.GREEN,
    "TABLE": C.GREEN,
    "SYMBOL": C.GREEN,
    "DONE": C.RED,
    "WARNING": C.RED,
    "ERROR": C.RED,
}

# 包根目录（core/ 的上一级）：用于把脚本/插件路径显示成相对路径
PACKAGE_ROOT = Path(__file__).resolve().parent.parent


def script_label(path):
    """脚本 / 插件路径的显示形式：能相对包根目录时用相对路径。

    例如 /…/pmw_md2word/plugins/5_table_style.py → plugins/5_table_style.py；
    包外路径原样返回。日志里的 [FILTER] 行统一用它。
    """
    resolved = Path(path).resolve()
    try:
        return resolved.relative_to(PACKAGE_ROOT).as_posix()
    except ValueError:
        return str(resolved)

# 88 字符分割线，与 Lua 过滤器及包装层输出保持一致
SEPARATOR = "─" * 88

_STDOUT_COLOR = stream_supports_color(sys.stdout)
_STDERR_COLOR = stream_supports_color(sys.stderr)


def separator():
    """输出 88 字符紫色分割线（#8B208A，与包装层统一）。"""
    if _STDOUT_COLOR:
        print(f"{C.PURPLE}{SEPARATOR}{C.RESET}", flush=True)
    else:
        print(SEPARATOR, flush=True)


def log(message, tag="INFO"):
    """输出一行日志：标签按 TAG_COLORS 配色加粗，消息不配色。"""
    label = f"[{tag:<8}]"
    if _STDOUT_COLOR:
        print(
            f"{TAG_COLORS.get(tag, C.PURPLE)}{C.BOLD}{label}{C.RESET} "
            f"{message}",
            flush=True,
        )
    else:
        print(f"{label} {message}", flush=True)


def log_warning(message):
    """输出红色 WARNING 标签的日志（#BD0026，与 FILTER/DONE 同色）。"""
    log(message, tag="WARNING")


def log_error(message):
    """输出红色 ERROR 标签的日志到 stderr。"""
    label = f"[{'ERROR':<8}]"
    if _STDERR_COLOR:
        print(
            f"{TAG_COLORS['ERROR']}{C.BOLD}{label}{C.RESET} {message}",
            file=sys.stderr,
            flush=True,
        )
    else:
        print(f"{label} {message}", file=sys.stderr, flush=True)


# ============================================================
# 输出编码协商（跨平台防乱码）
#
# 乱码的本质是"写出去的字节编码"与"终端解释字节的方式"不一致：
# 中文 Windows 的系统代码页是 GBK(936)，UTF-8 字节被按 GBK 解读
# 就会显示为 "瀵煎嚭" 之类的乱码。因此这里不强行使用 UTF-8，
# 而是按运行环境选出与终端一致的编码：
#
#   -encoding 参数（make_word.py）或 PMW_ENCODING（其次 PYTHONIOENCODING）
#                                                用户显式指定，优先
#   真实控制台（cmd / PowerShell / ConPTY）       UTF-8 + 代码页切 65001
#   Git Bash / MSYS2 / VS Code 终端               UTF-8（代码页切 65001）
#   MobaXterm / Cygwin 伪终端、管道、重定向文件   系统 ANSI 代码页（如 GBK）
#   非 Windows（Linux / macOS）                   UTF-8
#
# 关键点：代码页只在按 UTF-8 输出时才切换；按 GBK 输出时绝不碰
# 代码页——这正是 pmw.bat 不再执行 chcp 65001 的原因。
# ============================================================

# 覆盖输出编码的环境变量（值为 Python 认识的编码名，如 utf-8 / gbk）
ENCODING_ENV = "PMW_ENCODING"

# configure_stdio_encoding() 的结果缓存：(编码名, 提示)
_configured_encoding = None


def normalize_encoding(name):
    """把编码名规范化为 Python 查找表中的标准名（如 cp936 → gbk）。

    非法编码名返回 None。支持 PYTHONIOENCODING 的
    "编码:错误处理" 写法（只取冒号前部分）。
    """
    if not name:
        return None

    try:
        return codecs.lookup(str(name).split(":", 1)[0].strip()).name
    except (LookupError, ValueError):
        return None


def _stream_is_console(stream):
    """判断输出流是否绑定真实 Windows 控制台（可用宽字符 API 写入）。

    GetConsoleMode 对管道/文件句柄失败；Cygwin / MobaXterm 等伪终端
    给原生程序的是管道，因此同样返回 False。非 Windows 恒为 False。
    """
    if os.name != "nt":
        return False

    try:
        import ctypes
        import msvcrt

        handle = msvcrt.get_osfhandle(stream.fileno())
        mode = ctypes.c_uint32()
        return bool(
            ctypes.windll.kernel32.GetConsoleMode(
                handle, ctypes.byref(mode)
            )
        )
    except Exception:
        return False


def _windows_ansi_encoding():
    """当前 Windows 系统 ANSI 代码页对应的编码名（中文系统为 gbk）。"""
    try:
        import ctypes

        acp = int(ctypes.windll.kernel32.GetACP())
        return codecs.lookup(f"cp{acp}").name
    except Exception:
        pass

    try:
        return codecs.lookup(locale.getpreferredencoding(False)).name
    except Exception:
        return "utf-8"


def _set_console_codepage(codepage):
    """Windows：把本进程控制台的输入/输出代码页切换为指定值。

    作用于进程已附着的控制台（含 mintty 分配的控制台），与 std 句柄
    无关；进程无控制台（重定向到文件）时为无害空操作。
    """
    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32
        kernel32.SetConsoleOutputCP(codepage)
        kernel32.SetConsoleCP(codepage)
    except Exception:
        pass


def _auto_output_encoding(stream, prefix=""):
    """按平台与终端类型自动判定输出编码，返回 (编码名, 精简说明)。

    说明由 format_option 拼接为 `-encoding     : 值；说明`
    （标签补齐到 14 列、英文冒号加一个空格，值后直接跟全角分号与说明）。
    """
    if os.name != "nt":
        return "utf-8", f"{prefix}环境：Linux/macOS"

    # 真实控制台：Python 走宽字符 API，UTF-8 最稳妥
    if _stream_is_console(stream):
        return "utf-8", f"{prefix}环境：真实控制台"

    # Git Bash / MSYS2、VS Code 集成终端：原生程序输出按 UTF-8 解释
    if os.environ.get("MSYSTEM"):
        return "utf-8", f"{prefix}环境：Git Bash/MSYS2"
    if os.environ.get("TERM_PROGRAM") == "vscode":
        return "utf-8", f"{prefix}环境：VS Code"

    # 其余（MobaXterm / Cygwin 伪终端、管道、重定向）：终端会按
    # 系统 ANSI 代码页解释字节，因此按代码页输出（GBK 等）
    encoding = _windows_ansi_encoding()
    return encoding, (
        f"{prefix}环境：伪终端/管道；乱码可改 -encoding utf-8"
    )


def resolve_output_encoding(stream=None):
    """判定终端输出应使用的编码，返回 (编码名, 精简说明)。

    优先级：PMW_ENCODING → PYTHONIOENCODING → 自动判定
    （见 _auto_output_encoding）。说明由 format_option 拼接为
    `-encoding     : 值；说明`（标签 14 列 + 英文冒号与空格），调用方打印
    一行 [ENCODING]。
    """
    if stream is None:
        stream = sys.stdout

    explicit = os.environ.get(ENCODING_ENV)
    if explicit:
        name = normalize_encoding(explicit)
        if name:
            return name, f"来源：环境变量 {ENCODING_ENV}"
        return _auto_output_encoding(
            stream, prefix=f"{ENCODING_ENV} 值无效；"
        )

    io_encoding = os.environ.get("PYTHONIOENCODING")
    if io_encoding:
        name = normalize_encoding(io_encoding)
        if name:
            return name, "来源：环境变量 PYTHONIOENCODING"
        return _auto_output_encoding(
            stream, prefix="PYTHONIOENCODING 值无效；"
        )

    return _auto_output_encoding(stream)


def configure_stdio_encoding(override=None):
    """配置本进程 stdout/stderr 的编码，返回 (编码名, 环境说明)。

    make_word.py 与 restore_svg.py 共用。override 为命令行 -encoding 的值
    （优先于环境变量与自动判定，每次调用都会重新应用）；未指定时沿用
    首次自动判定的结果。按 UTF-8 输出时顺带把 Windows 控制台代码页切到
    65001，保证控制台显示与字节编码一致；按 GBK 输出时不动代码页。
    """
    global _configured_encoding

    if override is None:
        if _configured_encoding is not None:
            return _configured_encoding
        encoding, note = resolve_output_encoding(sys.stdout)
    else:
        encoding = normalize_encoding(override)
        if encoding is None:
            raise ValueError(
                f"未知的输出编码: {override}（例如 utf-8 / gbk）"
            )
        note = "来源：命令行"

    if os.name == "nt" and encoding == "utf-8":
        _set_console_codepage(65001)

    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding=encoding, errors="replace")
        except Exception:
            pass

    result = (encoding, note)
    # 自动结果缓存；显式 override 会覆盖当前流的编码，缓存的自动结果
    # 随即失效，下一次自动调用会重新应用
    _configured_encoding = result if override is None else None
    return result


def _positive_int(value):
    """argparse type 函数：解析为正整数，否则报错（供 --dpi/--jobs 使用）。

    在参数解析阶段就拦截非法值，避免深层（线程池/转换后端）报出晦涩错误。
    """
    ivalue = int(value)

    if ivalue < 1:
        raise argparse.ArgumentTypeError(f"必须为正整数: {value}")

    return ivalue


def sha256_file(path):
    """分块读取文件计算 SHA-256，避免大文件一次性载入内存。"""
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _convert_rsvg(svg, png, dpi):
    """后端 1：rsvg-convert 外部命令（Linux 发行版通常自带）。

    png 是 convert_one() 传入的 .part.png 临时路径；-d/-p 分别为
    x/y 方向 dpi，转换成功后再由 convert_one() 原子替换正式缓存文件。
    """
    subprocess.run(
        [
            "rsvg-convert",
            "-f", "png",
            "-d", str(dpi),
            "-p", str(dpi),
            "-o", png,
            svg,
        ],
        check=True,
    )


def _convert_resvg(svg, png, dpi):
    """后端 2：resvg（pip 包 resvg-py，wheel 自带渲染引擎，无系统依赖）。

    png 同样是 convert_one() 传入的 .part.png 临时路径。
    """
    import resvg_py

    data = resvg_py.svg_to_bytes(svg_path=svg, dpi=float(dpi))
    with open(png, "wb") as fh:
        fh.write(data)


# 全部合法后端名（-svg 参数可取的值）
BACKEND_NAMES = ("rsvg-convert", "resvg")

# 默认优先级：Linux 系统自带 rsvg-convert 优先，其次 resvg（pip wheel
# 自带渲染引擎，任何平台装上即用）；其他系统只有 resvg
LINUX_BACKEND_ORDER = ("rsvg-convert", "resvg")
OTHER_BACKEND_ORDER = ("resvg",)

# 后端名 → 导入的 Python 模块名（resvg 的 pip 包名为 resvg-py）
BACKEND_MODULES = {"resvg": "resvg_py"}

# 后端名 → 转换函数：仅由 _pick_backend() 按 resolve_backend() 的结果查表
_BACKEND_FUNCS = {
    "rsvg-convert": _convert_rsvg,
    "resvg": _convert_resvg,
}

# 各后端不可用时的安装提示（-svg 指定后不可用的报错内容）
BACKEND_INSTALL_HINTS = {
    "rsvg-convert": (
        "rsvg-convert 不可用（该后端仅 Linux 默认提供）：Linux 用包管理器安装"
        "（Arch: pacman -S librsvg，Debian/Ubuntu: apt install librsvg2-bin，"
        "Fedora: dnf install librsvg2-tools）；Windows 可用 MSYS2 的"
        " mingw-w64-x86_64-librsvg 提供 rsvg-convert.exe"
    ),
    "resvg": (
        "resvg 不可用：pip install resvg-py"
        "（wheel 自带渲染引擎，无需任何系统运行库）"
    ),
}


def _probe_module(name):
    """尝试导入模块，成功返回 None，失败返回异常对象。"""
    try:
        __import__(name)
    except Exception as exc:
        return exc
    return None


def _backend_error_text(name, exc):
    """把导入失败的异常转成用户可读的原因与修复提示。"""
    module = BACKEND_MODULES.get(name, name)
    pip_name = "resvg-py" if name == "resvg" else name

    if isinstance(exc, ModuleNotFoundError):
        if getattr(exc, "name", None) == module:
            return f"未安装（{exc}）：pip install {pip_name}"
        return f"导入失败（{exc}）：pip install --upgrade {pip_name}"

    return f"{type(exc).__name__}: {exc}"


def probe_backends():
    """检测全部 SVG→PNG 后端，返回 {后端名: None 可用 / 失败原因}。

    rsvg-convert 由 shutil.which 在 PATH 中查找；resvg 以能否导入
    resvg_py 为准，失败时保留异常信息与安装提示。
    """
    errors = {}

    if shutil.which("rsvg-convert") is None:
        errors["rsvg-convert"] = (
            "PATH 中未找到 rsvg-convert 可执行文件"
            "（该后端仅 Linux 默认提供）"
        )
    else:
        errors["rsvg-convert"] = None

    for name in OTHER_BACKEND_ORDER:
        exc = _probe_module(BACKEND_MODULES[name])
        errors[name] = None if exc is None else _backend_error_text(name, exc)

    return errors


def default_backend_order():
    """当前平台的默认后端优先级。

    Linux 优先使用系统自带的 rsvg-convert，其次 resvg（pip wheel
    自带全部依赖）；其他系统（Windows / macOS）只有 resvg。
    命令行 -svg 可绕过此默认顺序显式指定后端。
    """
    if sys.platform.startswith("linux"):
        return LINUX_BACKEND_ORDER
    return OTHER_BACKEND_ORDER


def detect_backends():
    """检测全部 SVG→PNG 后端的可用性，返回 {后端名: 是否可用}。

    判定依据同 probe_backends()；需要失败原因时直接调用后者。
    resolve_backend() 未显式传入状态时内部调用。
    """
    return {
        name: reason is None for name, reason in probe_backends().items()
    }


def resolve_backend(requested=None, status=None):
    """选择实际使用的 SVG→PNG 后端，返回 (选中后端名, 状态表)。

    requested 为命令行 -svg 指定的后端名：
      - 未指定：按平台默认顺序（default_backend_order）取第一个
        可用者；全部不可用时选中为 None，由调用方决定提示或报错；
      - 指定：必须是 BACKEND_NAMES 之一且当前机器可用，否则抛出
        ValueError（未知名称列出可选值，不可用给出准确安装提示）。
    """
    if status is None:
        status = detect_backends()

    if requested is not None:
        if requested not in BACKEND_NAMES:
            raise ValueError(
                f"未知的 SVG 后端: {requested}"
                f"（可选: {' / '.join(BACKEND_NAMES)}）"
            )
        if not status[requested]:
            raise ValueError(BACKEND_INSTALL_HINTS[requested])
        return requested, status

    selected = next(
        (name for name in default_backend_order() if status[name]), None
    )
    return selected, status


def _pick_backend():
    """确定转换实际所用后端，返回转换函数。

    make_word.py 经 -svg 或平台默认策略选定后端后，通过 SVG_BACKEND
    环境变量传给 pandoc / Lua 过滤器，再由本程序读取，保证转换阶段
    与启动时显示的选择一致；未设置时按平台默认顺序探测。
    全部缺失时给出安装提示。
    """
    selected, _ = resolve_backend(os.environ.get("SVG_BACKEND") or None)

    if selected is None:
        raise RuntimeError(
            "未找到可用的 SVG → PNG 转换后端，请任选其一安装:\n"
            "  1. pip install resvg-py"
            "（推荐：wheel 自带渲染引擎，无需任何系统运行库）\n"
            "  2. rsvg-convert（Linux 发行版通常自带，"
            "也可用包管理器安装，如 pacman -S librsvg / apt install librsvg2-bin）"
        )

    return _BACKEND_FUNCS[selected]


# 延迟选择后端：只有真正转换 SVG 时才检测，避免 sha256 子命令误报
_backend = None


# PNG 文件签名（8 字节魔数），用于校验渲染结果是否为有效 PNG
_PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


def _is_valid_png(path):
    """校验 PNG：文件头魔数正确且紧跟 IHDR 块。

    原 Lua 侧 valid_png 用 io.open 读取，Windows 上中文路径会因
    ANSI 代码页打不开；改在 Python 侧校验（UTF-8 路径原生支持），
    Lua 侧缓存有效性改由哈希一致性保证。

    不设文件大小下限：极小的 SVG（如 1×1 图形）转出的 PNG 可能
    不足 100 字节，魔数 + IHDR 已足以排除空文件与残缺文件。
    """
    try:
        with open(path, "rb") as handle:
            head = handle.read(16)
    except OSError:
        return False

    return (
        len(head) == 16
        and head[:8] == _PNG_SIGNATURE
        and head[12:16] == b"IHDR"
    )


def convert_one(job):
    """转换单个任务（job: {"svg", "png", "dpi"}），线程池 worker。

    先写入 .part.png 临时文件，校验为有效 PNG 后再 os.replace
    原子替换，保证缓存中永远不会出现写了一半或损坏的 PNG。
    """
    global _backend

    if _backend is None:
        _backend = _pick_backend()

    svg = job["svg"]
    png = job["png"]
    dpi = int(job.get("dpi", DEFAULT_DPI))

    parent = os.path.dirname(png)
    if parent:
        os.makedirs(parent, exist_ok=True)

    part = png + ".part.png"
    _backend(svg, part, dpi)

    if not _is_valid_png(part):
        # 后端可能根本没写出文件；删除失败不应掩盖真正的错误
        try:
            os.remove(part)
        except OSError:
            pass
        raise RuntimeError(f"SVG 转换输出不是有效 PNG: {svg}")

    os.replace(part, png)
    return svg


def cmd_parallel(args):
    """parallel 子命令：读取 JSON Lines 任务文件，用线程池并行转换。

    任务文件由 4_svg_cache_portable.lua 写入（每行一个 JSON 对象）。
    每条任务的 dpi 缺省时使用 --dpi，线程数由 --jobs 决定。
    """
    with open(args.jobfile, "r", encoding="utf-8") as handle:
        jobs = [json.loads(line) for line in handle if line.strip()]

    if not jobs:
        return 0

    # 任务文件由过滤器生成，通常每条都带 dpi；--dpi 仅作为缺省值，
    # 让命令行选项在手工构造任务文件时同样生效。
    for job in jobs:
        job.setdefault("dpi", args.dpi)

    with ThreadPoolExecutor(max_workers=args.jobs) as pool:
        for _ in pool.map(convert_one, jobs):
            pass

    return 0


def main(argv=None):
    """命令行入口：sha256 / parallel 两个子命令。

    sha256 子命令的 stdout 是供 Lua 读取的协议通道（"摘要<TAB>路径"），
    始终 UTF-8，不参与终端编码协商——否则中文路径的哈希匹配会失败、
    缓存失效；parallel 成功时不写 stdout。
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(
        description="SVG 本地辅助程序（由 4_svg_cache_portable.lua 调用）"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # sha256 <文件>...：每行输出 "摘要<TAB>路径"。
    # 支持一次传多个文件：Lua 过滤器批量计算哈希时只启动一次进程，
    # 避免每个文件一次 Python 冷启动（大项目可省数秒）。
    sha = sub.add_parser("sha256", help="输出一个或多个文件的 SHA-256")
    sha.add_argument("paths", nargs="+", help="文件路径（可多个）")

    # parallel <任务文件> [--dpi N] [--jobs N]：批量并行转换。
    # --dpi 是任务未带 dpi 时的默认分辨率，--jobs 是线程池大小。
    parallel = sub.add_parser("parallel", help="并行执行 JSON Lines 任务文件")
    parallel.add_argument("jobfile")
    parallel.add_argument("--dpi", type=_positive_int, default=DEFAULT_DPI)
    parallel.add_argument("--jobs", type=_positive_int, default=DEFAULT_JOBS)

    args = parser.parse_args(argv)

    if args.command == "sha256":
        for path in args.paths:
            print(f"{sha256_file(path)}\t{path}")
        return 0

    # argparse 的 required=True 保证只剩 parallel 一种可能
    return cmd_parallel(args)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
