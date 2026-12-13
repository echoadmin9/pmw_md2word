#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
helper.py —— 供 4_svg_cache_portable.lua 调用的本地辅助程序（跨平台）

4_svg_cache_portable.lua（pandoc Lua 过滤器）只有标准 Lua 库，
无法跨平台地计算 SHA-256、并行调用 SVG→PNG 转换后端，
因此把这些能力封装在本程序中，由 Lua 过滤器通过命令行调用：

  helper.py sha256 <文件>...      输出每个文件的 SHA-256（每行 "摘要<TAB>路径"，
                                  一次调用可传多个文件，避免逐文件启动进程）
  helper.py parallel <任务文件>    并行执行任务文件（JSON Lines，每行
                                   {"svg": ..., "png": ..., "dpi": ...}）

SVG → PNG 后端按可用性自动选择（仅 parallel 子命令触发）：
  rsvg-convert（可执行文件）→ cairosvg → svglib
"""

import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

# 默认转换参数：分辨率 300 dpi；最多 256 个并行转换任务
DEFAULT_DPI = 300
DEFAULT_JOBS = 256


# Windows 默认编码（如 cp1252）可能无法输出中文等字符，
# 统一改为 UTF-8 + 替换策略，避免 UnicodeEncodeError。
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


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

    -d/-p 分别为 x/y 方向 dpi；输出先写到 png（.part.png 临时文件）。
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


def _convert_cairosvg(svg, png, dpi):
    """后端 2：cairosvg（pip 包，延迟导入以加快非转换场景的启动）。"""
    import cairosvg
    cairosvg.svg2png(url=svg, write_to=png, dpi=dpi)


def _convert_svglib(svg, png, dpi):
    """后端 3：svglib + reportlab（pip 包，同为延迟导入）。"""
    from svglib.svglib import svg2rlg
    from reportlab.graphics import renderPM

    drawing = svg2rlg(svg)
    if drawing is None:
        raise RuntimeError(f"svglib 无法解析 SVG: {svg}")
    renderPM.drawToFile(drawing, png, fmt="PNG", dpi=dpi)


# 后端名称列表：顺序即选择优先级（rsvg-convert → cairosvg → svglib）
BACKEND_NAMES = ("rsvg-convert", "cairosvg", "svglib")

# 后端名 → 转换函数：仅由 _pick_backend() 按 detect_backends() 的结果查表
_BACKEND_FUNCS = {
    "rsvg-convert": _convert_rsvg,
    "cairosvg": _convert_cairosvg,
    "svglib": _convert_svglib,
}


def _module_available(name):
    """探测 Python 模块是否可导入（对应 cairosvg / svglib 两个后端）。"""
    try:
        __import__(name)
    except ImportError:
        return False
    return True


def detect_backends():
    """检测全部 SVG→PNG 后端的可用性，返回 (选中后端名, {后端名: 可用性})。

    选中项按 BACKEND_NAMES 优先级取第一个可用者，全部缺失时为 None。
    make_word.py 启动时调用本函数输出检测结果；转换时 _pick_backend()
    复用同一检测，保证启动显示的"使用后端"与实际转换所用一致。
    """
    status = {
        "rsvg-convert": shutil.which("rsvg-convert") is not None,
        "cairosvg": _module_available("cairosvg"),
        "svglib": _module_available("svglib"),
    }

    selected = next(
        (name for name in BACKEND_NAMES if status[name]), None
    )

    return selected, status


def _pick_backend():
    """按优先级探测可用的 SVG→PNG 后端，全部缺失时给出安装提示。"""
    selected, _ = detect_backends()

    if selected is None:
        raise RuntimeError(
            "未找到可用的 SVG → PNG 转换后端，请任选其一安装:\n"
            "  1. rsvg-convert（推荐；Linux 发行版通常自带，"
            "也可用包管理器安装，如 apt install librsvg2-bin）\n"
            "  2. pip install cairosvg\n"
            "  3. pip install svglib"
        )

    return _BACKEND_FUNCS[selected]


# 延迟选择后端：只有真正转换 SVG 时才检测，避免 sha256 子命令误报
_backend = None


def convert_one(job):
    """转换单个任务（job: {"svg", "png", "dpi"}），线程池 worker。

    先写入 .part.png 临时文件再 os.replace 原子替换，
    保证 Lua 侧 valid_png 校验永远不会读到写了一半的 PNG。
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
    os.replace(part, png)
    return svg


def cmd_parallel(args):
    """parallel 子命令：读取 JSON Lines 任务文件，用线程池并行转换。

    任务文件由 4_svg_cache_portable.lua 写入（每行一个 JSON 对象）。
    """
    with open(args.jobfile, "r", encoding="utf-8") as handle:
        jobs = [json.loads(line) for line in handle if line.strip()]

    if not jobs:
        return 0

    with ThreadPoolExecutor(max_workers=args.jobs) as pool:
        for _ in pool.map(convert_one, jobs):
            pass

    return 0


def main(argv=None):
    """命令行入口：sha256 / parallel 两个子命令。"""
    parser = argparse.ArgumentParser(
        description="SVG 本地辅助程序（由 4_svg_cache_portable.lua 调用）"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # sha256 <文件>...：每行输出 "摘要<TAB>路径"。
    # 支持一次传多个文件：Lua 过滤器批量计算哈希时只启动一次进程，
    # 避免每个文件一次 Python 冷启动（大项目可省数秒）。
    sha = sub.add_parser("sha256", help="输出一个或多个文件的 SHA-256")
    sha.add_argument("paths", nargs="+", help="文件路径（可多个）")

    # parallel <任务文件> [--dpi N] [--jobs N]：批量并行转换
    parallel = sub.add_parser("parallel", help="并行执行 JSON Lines 任务文件")
    parallel.add_argument("jobfile")
    parallel.add_argument("--dpi", type=_positive_int, default=DEFAULT_DPI)
    parallel.add_argument("--jobs", type=_positive_int, default=DEFAULT_JOBS)

    args = parser.parse_args(argv)

    if args.command == "sha256":
        for path in args.paths:
            print(f"{sha256_file(path)}\t{path}")
        return 0

    if args.command == "parallel":
        return cmd_parallel(args)

    return 2


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
