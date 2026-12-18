# -*- coding: utf-8 -*-
"""
core/console.py —— 终端输出层（包装层日志、颜色、编码协商入口）

职责单一：把 make_word 流程的启动信息、警告、错误与分割线按统一格式
写到终端，配色与 pmw_md2word.sh 的转义序列保持一致。

  C                ANSI 配色常量
  print_info       紫色信息行（[TAG     ] 后紧跟内容）
  print_warn       紫色 WARNING（与信息行走同一个流）
  print_error      红色 ERROR（写 stderr）
  print_error_item 缺失项明细（4 空格缩进 + 短横线）
  print_separator  88 字符分割线

插件的日志（FILTER / DONE 红、中间 INFO 绿）由插件自己输出，
共用实现在 core/helper.py（log / log_error / separator）。
"""

import sys

from . import helper as _helper

# 输出编码协商（跨平台防乱码，详见 core/helper.resolve_output_encoding）：
#   真实控制台 / Git Bash / VS Code → UTF-8（并切控制台代码页 65001）；
#   MobaXterm / Cygwin 伪终端、管道、重定向 → 系统代码页（中文 = GBK）；
#   -encoding 参数（其次 PMW_ENCODING / PYTHONIOENCODING）可强制指定。
# 代码页与输出字节始终一致，因此不再依赖 bat 里的 chcp 65001。
# 导入时先应用一次自动判定，保证任何输出之前编码已就位。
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
# 避免日志中出现转义序列乱码（检测逻辑见 core/helper.py）。
_STDOUT_COLOR = _helper.stream_supports_color(sys.stdout)
_STDERR_COLOR = _helper.stream_supports_color(sys.stderr)

# 供核心读取的别名（PMW_COLOR：Lua 插件据此决定是否输出 ANSI 颜色）
STDERR_COLOR = _STDERR_COLOR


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
    """输出 88 字符紫色分割线（与 Lua 过滤器/插件一致）。"""
    if _STDOUT_COLOR:
        print(f"{C.PURPLE}{'─' * 88}{C.RESET}", flush=True)
    else:
        print("─" * 88, flush=True)
