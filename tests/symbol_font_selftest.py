#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""plugins/6_symbol_font.py 的自检：全部在临时目录里跑，不碰任何外部文件。

    python3 tests/symbol_font_selftest.py

覆盖：符号 run 拆分、Times New Roman + en-US、去掉 eastAsia hint、
斜体 / 上下标 / 超链接下划线保留、域代码与换行符保留、普通 run 不动、
文本零丢失、嵌套表格内的符号、扩充后的符号清单、幂等、原地写回、
无符号时字节复制、仅改 document.xml、ZIP 完整性。
"""

from __future__ import annotations

import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fixture as F  # noqa: E402

W = F.W
S = F.load_plugin("6_symbol_font.py")


def run(src, dst):
    """静默调用 symbol_font.process（自检只关心断言结果）。"""
    return F.silenced(S.process, src, dst)


def main():
    """依次跑 5 组断言，全部通过返回 0。"""
    tmpdir = Path(tempfile.mkdtemp(prefix="pmw_symbol_font_selftest_"))
    try:
        src = F.build(tmpdir / "edge.docx")
        dst = tmpdir / "edge_styled.docx"
        stats = run(src, dst)

        print("1) 符号 run")
        data = zipfile.ZipFile(dst).read("word/document.xml")
        root = ET.fromstring(data)
        sym_runs = []
        for r in root.iter(W + "r"):
            text = "".join(t.text or "" for t in r.findall(W + "t"))
            if not text:
                continue
            has_sym = any(ch in S._SYMBOL_SET for ch in text)
            rpr = r.find(W + "rPr")
            fonts = rpr.find(W + "rFonts") if rpr is not None else None
            lang = rpr.find(W + "lang") if rpr is not None else None
            if has_sym:
                F.check(f"符号 run 已拆分: {text!r}",
                        all(ch in S._SYMBOL_SET for ch in text))
                F.check("西文字体 Times New Roman 且无 eastAsia hint",
                        fonts is not None
                        and fonts.get(W + "ascii") == "Times New Roman"
                        and fonts.get(W + "hAnsi") == "Times New Roman"
                        and fonts.get(W + "hint") is None)
                F.check("校对语言 en-US",
                        lang is not None and lang.get(W + "val") == "en-US"
                        and lang.get(W + "eastAsia") == "en-US")
                sym_runs.append(text)
            else:
                F.check("普通 run 未被加 lang", lang is None)

        F.check(
            "符号 run 覆盖扩充后的清单",
            set(sym_runs) >= {"Δ", "±", "μ", "∑", "∞", "†", "°", "Å", "Π",
                              "∂", "≈", "≤", "→"},
            f"{len(sym_runs)} 个: {sym_runs}",
        )
        F.check("统计：13 个符号分布在 7 个 run",
                (stats["symbols"], stats["runs"], stats["runs_split"])
                == (13, 7, 7),
                f"符号 {stats['symbols']} 个，run {stats['runs']} 个，"
                f"拆分 {stats['runs_split']} 个")

        F.check("超链接的下划线保留",
                any(r.find(W + "rPr") is not None
                    and r.find(W + "rPr").find(W + "u") is not None
                    for r in root.iter(W + "r")))
        F.check("域代码 w:instrText 保持原样", " PAGE " in F.part_text(data))
        F.check("换行符 w:br 保留", sum(1 for _ in root.iter(W + "br")) == 1)
        F.check("嵌套表格内的符号也处理了",
                any(r.find(W + "rPr") is not None
                    and r.find(W + "rPr").find(W + "lang") is not None
                    for tc in root.iter(W + "tc") for r in tc.iter(W + "r")))

        print("2) 逐符号位置行（[SYMBOL] / [DONE]）")
        _, out, _ = F.capture(S.process, src, tmpdir / "out.docx")
        F.check("块首是 88 字符分隔线",
                out.splitlines()[0].startswith("─" * 88), out.splitlines()[:1])
        sym_lines = [l for l in out.splitlines() if l.startswith("[SYMBOL")]
        expected = [
            "[SYMBOL  ] Δ：第 1 段第 3 列",
            "[SYMBOL  ] ±：第 1 段第 7 列",
            "[SYMBOL  ] μ：第 2 段第 4 列",
            "[SYMBOL  ] ∑：第 3 段第 1 列",
            "[SYMBOL  ] ∞：第 3 段第 6 列",
            "[SYMBOL  ] †：第 3 段第 8 列",
            "[SYMBOL  ] °：第 3 段第 13 列",
            "[SYMBOL  ] Å：第 3 段第 19 列",
            "[SYMBOL  ] Π：第 4 段第 4 列",
            "[SYMBOL  ] ∂：第 6 段第 1 列",
            "[SYMBOL  ] ≈：第 7 段第 4 列",
            "[SYMBOL  ] ≤：第 8 段第 3 列",
            "[SYMBOL  ] →：第 8 段第 7 列",
        ]
        F.check("[SYMBOL] 每个符号一行，段号/列号正确",
                sym_lines == expected,
                f"{len(sym_lines)} 行；首行 {sym_lines[:1]}，末行 {sym_lines[-1:]}")
        done = [l for l in out.splitlines() if l.startswith("[DONE")]
        F.check("[DONE] 精简为 1 行",
                done == ["[DONE    ] 符号字体：共 13 个符号"
                         "（Times New Roman + en-US）"],
                str(done))
        F.check("不再输出 输入/输出 DOCX 的 INFO 行",
                "[INFO    ]" not in out, out[:200])

        print("3) 不改内容、只改正文")
        a = F.part_text(zipfile.ZipFile(src).read("word/document.xml"))
        b = F.part_text(data)
        F.check("文本逐字符一致（零丢失）", a == b, f"{len(a)} 字符")
        F.check("输入文件未被修改",
                zipfile.ZipFile(src).read("word/document.xml").decode() == F.DOCUMENT)
        zf = zipfile.ZipFile(dst)
        F.check("ZIP 完整性", zf.testzip() is None)
        changed = [n for n in zf.namelist()
                   if zf.read(n) != zipfile.ZipFile(src).read(n)]
        F.check("只改了 document.xml", changed == ["word/document.xml"], str(changed))
        F.check("页眉部件保持原样",
                "rFonts" not in zf.read("word/header1.xml").decode())

        print("4) 幂等 / 原地 / 空操作")
        run(dst, tmpdir / "twice.docx")
        x1 = zipfile.ZipFile(dst).read("word/document.xml")
        x2 = zipfile.ZipFile(tmpdir / "twice.docx").read("word/document.xml")
        F.check("二次处理结果完全一致（幂等）", x1 == x2)

        inplace = tmpdir / "inplace.docx"
        shutil.copyfile(src, inplace)
        run(inplace, None)
        F.check("省略输出路径时原地写回",
                zipfile.ZipFile(inplace).read("word/document.xml") == x1)

        plain = F.build_plain(tmpdir / "plain.docx")
        plain_out = tmpdir / "plain_out.docx"
        run(plain, plain_out)
        F.check("无符号时按字节复制", plain.read_bytes() == plain_out.read_bytes())

        print("5) 文本处理与配置")
        segs = S.split_segments("E=Δ*E*±1")
        F.check("split_segments 拆分正确",
                segs == [("E=", False), ("Δ", True), ("*E*", False),
                         ("±", True), ("1", False)], str(segs))
        F.check("符号清单已扩充（≥ 90 个码位）", len(S.SYMBOLS) >= 90,
                f"{len(S.SYMBOLS)} 个")
        F.check("参数摘要文本",
                S.summary() == "Times New Roman + en-US", S.summary())
        F.check("字体/语言可覆盖",
                S.summary(font="Arial") == "Arial + en-US"
                and S.summary(lang="zh-CN") == "Times New Roman + zh-CN")

        print("\n全部自检通过 ✓")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
