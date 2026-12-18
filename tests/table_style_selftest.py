#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""plugins/5_table_style.py 的自检：全部在临时目录里跑，不碰任何外部文件。

    python3 tests/table_style_selftest.py

覆盖：默认三线（1.5 / 0.75 / 1.5 pt）、其它边框清空、100% 宽度与居中、
单元格垂直居中与段落居中、1.25 倍行距、跨页重复表头保留、嵌套表格、
四个参数的覆盖、0 pt = 不画线、幂等、原地写回、无表格时字节复制、
仅改 document.xml、ZIP 完整性。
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
S = F.load_plugin("5_table_style.py")


def run(src, dst, **options):
    """静默调用 table_style.process（自检只关心断言结果）。"""
    return F.silenced(S.process, src, dst, **options)


def main():
    """依次跑 5 组断言，全部通过返回 0。"""
    tmpdir = Path(tempfile.mkdtemp(prefix="pmw_table_style_selftest_"))
    try:
        src = F.build(tmpdir / "edge.docx")
        dst = tmpdir / "edge_styled.docx"
        stats = run(src, dst)

        print("1) 默认三线表")
        data = zipfile.ZipFile(dst).read("word/document.xml")
        root = ET.fromstring(data)
        tables = list(root.iter(W + "tbl"))
        F.check("表格数（含嵌套）", len(tables) == 2, str(len(tables)))
        F.check("统计：行/单元格数", (stats["rows"], stats["cells"]) == (3, 5),
                f"{stats['rows']} 行 {stats['cells']} 格")

        for tbl in tables:
            pr = tbl.find(W + "tblPr")
            b = pr.find(W + "tblBorders")
            F.check("上边框 1.5 pt（sz=12）",
                    b.find(W + "top").get(W + "val") == "single"
                    and b.find(W + "top").get(W + "sz") == "12")
            F.check("下边框 1.5 pt（sz=12）",
                    b.find(W + "bottom").get(W + "val") == "single"
                    and b.find(W + "bottom").get(W + "sz") == "12")
            for side in ("left", "right", "insideH", "insideV"):
                F.check(f"{side} 边框为 none",
                        b.find(W + side).get(W + "val") == "none")
            F.check("tblW = 100%",
                    pr.find(W + "tblW").get(W + "type") == "pct"
                    and pr.find(W + "tblW").get(W + "w") == "5000")
            F.check("tblLayout = autofit",
                    pr.find(W + "tblLayout").get(W + "type") == "autofit")
            F.check("表格居中", pr.find(W + "jc").get(W + "val") == "center")
            rows = tbl.findall(W + "tr")
            for ri, tr in enumerate(rows):
                for tc in tr.findall(W + "tc"):
                    tcpr = tc.find(W + "tcPr")
                    F.check("单元格垂直居中",
                            tcpr.find(W + "vAlign").get(W + "val") == "center")
                    tcb = tcpr.find(W + "tcBorders")
                    if ri == 0:
                        F.check("表头行下边框 0.75 pt（sz=6）",
                                tcb.find(W + "bottom").get(W + "sz") == "6"
                                and len(tcb) == 1)
                    else:
                        F.check("非表头行无单元格边框", tcb is None)
                    for p in tc.iter(W + "p"):
                        ppr = p.find(W + "pPr")
                        F.check("段落居中",
                                ppr.find(W + "jc").get(W + "val") == "center")
                        sp = ppr.find(W + "spacing")
                        F.check("行距 1.25 倍",
                                (sp.get(W + "line"), sp.get(W + "lineRule"))
                                == ("300", "auto"))
                        kids = [c.tag for c in ppr]
                        F.check("pPr 子元素顺序合法",
                                kids.index(W + "spacing") < kids.index(W + "jc"))

        first_row_pr = tables[0].find(W + "tr").find(W + "trPr")
        F.check("跨页重复表头保留（w:tblHeader 未删除）",
                first_row_pr.find(W + "tblHeader") is not None)
        F.check("trPr 其它属性 cantSplit 保留",
                first_row_pr.find(W + "cantSplit") is not None)
        F.check("参数摘要文本",
                S.summary() == "上 1.5 pt / 表头 0.75 pt / 下 1.5 pt，行距 1.25 倍",
                S.summary())

        print("2) 逐表信息行（[TABLE] / [DONE]）")
        out_docx = tmpdir / "out.docx"
        _, out, _ = F.capture(S.process, src, out_docx)
        lines = [l[len("[TABLE   ] "):] if l.startswith("[TABLE   ] ") else l
                 for l in out.splitlines()]
        F.check("块首是 88 字符分隔线",
                out.splitlines()[0].startswith("─" * 88), out.splitlines()[:1])
        table_lines = [l for l in out.splitlines() if l.startswith("[TABLE")]
        F.check("[TABLE] 每个表格一行", len(table_lines) == 2, f"{len(table_lines)} 行")
        F.check("[TABLE] 第 1 个表格：2 行 × 2 列（第 3 段之后）",
                table_lines[0] == "[TABLE   ] 第 1 个表格：2 行 × 2 列（第 3 段之后）",
                table_lines[0])
        F.check("[TABLE] 嵌套表：1 行 × 1 列（第 6 段之后）",
                table_lines[1] == "[TABLE   ] 第 2 个表格：1 行 × 1 列（第 6 段之后）",
                table_lines[1])
        done = [l for l in out.splitlines() if l.startswith("[DONE")]
        F.check("[DONE] 精简为 1 行且带参数摘要",
                done == ["[DONE    ] 三线表：共 2 个表格"
                         "（上 1.5 pt / 表头 0.75 pt / 下 1.5 pt，行距 1.25 倍）"],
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
                "rPr" not in zf.read("word/header1.xml").decode()
                and "vAlign" not in zf.read("word/header1.xml").decode())

        print("4) 参数可配（四个属性 → 各自生效）")
        run(src, tmpdir / "custom.docx",
            top_border_pt=2.0, header_border_pt=1.0,
            bottom_border_pt=3.0, line_spacing=1.5)
        d = zipfile.ZipFile(tmpdir / "custom.docx").read("word/document.xml")
        r2 = ET.fromstring(d)
        t0 = next(r2.iter(W + "tbl"))
        bd = t0.find(W + "tblPr").find(W + "tblBorders")
        F.check("上边框 2 pt → sz=16", bd.find(W + "top").get(W + "sz") == "16")
        F.check("下边框 3 pt → sz=24", bd.find(W + "bottom").get(W + "sz") == "24")
        tc0 = t0.findall(W + "tr")[0].findall(W + "tc")[0]
        F.check("表头线 1 pt → sz=8",
                tc0.find(W + "tcPr").find(W + "tcBorders")
                .find(W + "bottom").get(W + "sz") == "8")
        sp = next(t0.iter(W + "p")).find(W + "pPr").find(W + "spacing")
        F.check("行距 1.5 倍 → line=360",
                (sp.get(W + "line"), sp.get(W + "lineRule")) == ("360", "auto"))
        F.check("摘要随参数变化",
                S.summary(2.0, 1.0, 3.0, 1.5)
                == "上 2 pt / 表头 1 pt / 下 3 pt，行距 1.5 倍",
                S.summary(2.0, 1.0, 3.0, 1.5))

        run(src, tmpdir / "zero.docx", top_border_pt=0, header_border_pt=0)
        d = zipfile.ZipFile(tmpdir / "zero.docx").read("word/document.xml")
        t0 = next(ET.fromstring(d).iter(W + "tbl"))
        bd = t0.find(W + "tblPr").find(W + "tblBorders")
        F.check("0 pt = 该线不画",
                bd.find(W + "top").get(W + "val") == "none"
                and bd.find(W + "top").get(W + "sz") == "0")

        print("5) 幂等 / 原地 / 空操作")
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
        F.check("无表格时按字节复制", plain.read_bytes() == plain_out.read_bytes())

        print("\n全部自检通过 ✓")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
