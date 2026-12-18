# -*- coding: utf-8 -*-
"""
plugins/5_table_style.py —— 插件 table_style：经典三线表 + 1.25 倍行距

核心步骤 ④（docx 后处理）的第一个插件，只做一件事：把文档里的所有表格
处理成经典三线表。

  清空全部边框 → 画三条线：上边框 / 表头行下边框 / 下边框
  → 自适应窗口宽度（100%）→ 表格居中、单元格垂直居中、单元格段落居中
  → 跨页重复表头（pandoc 写入的 w:trPr/w:tblHeader）保持原样，不动
  → 单元格段落行距按倍数设置

四个可配置参数（MakeWord 的同名类属性 / 构造参数，也可直接传关键字参数；
也写在 config.py 的 TABLE_STYLE 里 —— 单独运行本插件时同样会读 config.py）：

  top_border_pt     上边框粗细（pt，默认 1.5）
  header_border_pt  表头行下边框粗细（pt，默认 0.75）
  bottom_border_pt  下边框粗细（pt，默认 1.5）
  line_spacing      单元格段落行距倍数（默认 1.25，即 1.25 倍行距）

  任一边框给 0 表示该线不画；写入 OOXML 时 pt → w:sz（1/8 pt），
  倍数 → w:line（1/240 行，lineRule="auto"）。

只处理正文主文档 word/document.xml（与 Word 的 doc.Tables 范围一致），
其余部件逐字节保留。

日志（每处理一个表格给出一行位置信息）：
  ────────（88 字符分隔线，一个步骤/插件独占一块）
  [FILTER  ] plugins/5_table_style.py 开始处理
  [TABLE   ] 第 1 个表格：3 行 × 2 列（第 57 段之后）
  [DONE    ] 三线表：共 1 个表格（上 1.5 pt / 表头 0.75 pt / 下 1.5 pt，行距 1.25 倍）
  「第 N 段之后」= 文档中该表之前有多少个段落（含表格单元格内段落）——
  Word 里表格不属于某个段落，用它表示表格在正文里的位置。

独立运行（等价于流水线步骤 ④ 的第一个插件）：

  python plugins/5_table_style.py [--no-banner] 输入.docx [输出.docx]

  省略输出路径时原地写回（原子替换）；--no-banner 约定同 core/restore_svg.py
  （只关掉 [ENCODING] 说明行与块尾分隔线，块首分隔线仍然打印）。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

try:  # 作为包内插件被核心加载
    from . import docx_common as D
except ImportError:  # 直接以脚本运行（pmw_md2word.sh / 手工调用）
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import docx_common as D

helper = D.helper
q = D.q
find_child = D.find_child
remove_children = D.remove_children
insert_ordered = D.insert_ordered
set_element = D.set_element

# ============================================================
# 默认参数（经典三线表 + 1.25 倍行距）
# ============================================================

DEFAULT_TOP_BORDER_PT = 1.5
DEFAULT_HEADER_BORDER_PT = 0.75
DEFAULT_BOTTOM_BORDER_PT = 1.5
DEFAULT_LINE_SPACING = 1.25

BORDER_COLOR = "000000"     # 黑色
LINE_RULE = "auto"          # 行距按倍数（w:line 单位 1/240 行）

# tblBorders 里六条边的写出顺序（OOXML schema 顺序）
SIDES = ("top", "left", "bottom", "right", "insideH", "insideV")


# ============================================================
# 配置与统计
# ============================================================

class Options:
    """本插件的四个配置（单位分别是 pt 与倍数），并换算成 OOXML 单位。"""

    def __init__(
        self,
        top_border_pt=DEFAULT_TOP_BORDER_PT,
        header_border_pt=DEFAULT_HEADER_BORDER_PT,
        bottom_border_pt=DEFAULT_BOTTOM_BORDER_PT,
        line_spacing=DEFAULT_LINE_SPACING,
    ):
        for name, value in (
            ("top_border_pt", top_border_pt),
            ("header_border_pt", header_border_pt),
            ("bottom_border_pt", bottom_border_pt),
        ):
            if isinstance(value, bool) or not isinstance(value, (int, float)) or value < 0:
                raise ValueError(f"{name} 必须为非负数（pt）: {value!r}")

        if (
            isinstance(line_spacing, bool)
            or not isinstance(line_spacing, (int, float))
            or line_spacing <= 0
        ):
            raise ValueError(f"line_spacing 必须为正数（倍数）: {line_spacing!r}")

        self.top_border_pt = float(top_border_pt)
        self.header_border_pt = float(header_border_pt)
        self.bottom_border_pt = float(bottom_border_pt)
        self.line_spacing = float(line_spacing)

        # 写入 OOXML 的规范单位：边框 1/8 pt（0 = 无线），行距 1/240 行
        self.top_sz = D.pt_to_sz(self.top_border_pt)
        self.header_sz = D.pt_to_sz(self.header_border_pt)
        self.bottom_sz = D.pt_to_sz(self.bottom_border_pt)
        self.line = D.multiple_to_line(self.line_spacing)


def summary(
    top_border_pt=DEFAULT_TOP_BORDER_PT,
    header_border_pt=DEFAULT_HEADER_BORDER_PT,
    bottom_border_pt=DEFAULT_BOTTOM_BORDER_PT,
    line_spacing=DEFAULT_LINE_SPACING,
):
    """[DONE] 行括号里的参数摘要（文本须与 pmw_md2word.sh 的同名行一致）。"""
    return (
        f"上 {D.format_number(top_border_pt)} pt / "
        f"表头 {D.format_number(header_border_pt)} pt / "
        f"下 {D.format_number(bottom_border_pt)} pt，"
        f"行距 {D.format_number(line_spacing)} 倍"
    )


def new_stats():
    """统计与位置信息（process 的返回值）。"""
    return {
        "tables_total": 0,
        "tables_styled": 0,
        "rows": 0,
        "cells": 0,
        "tables": [],       # 每个表格：{index, rows, cols, after_paragraph}
        "errors": [],       # 单表失败的报错文本
    }


# ============================================================
# XML 小工具（只服务本插件）
# ============================================================

def _table_props(tbl):
    """取表格的 <w:tblPr>，没有就建一个（必须是 tbl 的第一个子元素）。"""
    tblPr = find_child(tbl, "tblPr")
    if tblPr is None:
        tblPr = D.ET.Element(q("tblPr"))
        tbl.insert(0, tblPr)
    return tblPr


def _cell_props(tc):
    """取单元格的 <w:tcPr>，没有就建一个（必须是 tc 的第一个子元素）。"""
    tcPr = find_child(tc, "tcPr")
    if tcPr is None:
        tcPr = D.ET.Element(q("tcPr"))
        tc.insert(0, tcPr)
    return tcPr


def _rows(tbl):
    """表格的直接行元素（w:tr）。"""
    return [child for child in tbl if child.tag == q("tr")]


def _edge(parent, side, sz, order):
    """写一条边框：sz 为 0/none 表示无线，否则单实线 sz/8 pt、黑色。"""
    edge = D.ET.Element(q(side))
    if not sz:
        edge.set(q("val"), "none")
        edge.set(q("sz"), "0")
        edge.set(q("space"), "0")
        edge.set(q("color"), "auto")
    else:
        edge.set(q("val"), "single")
        edge.set(q("sz"), str(sz))
        edge.set(q("space"), "0")
        edge.set(q("color"), BORDER_COLOR)
    insert_ordered(parent, edge, order)
    return edge


def _preceding_paragraphs(root):
    """按文档顺序给出每个表格之前的段落数（含表格单元格内的段落）。

    用于 [TABLE] 行的「第 N 段之后」——Word 里表格不属于某个段落，
    用它表示表格在正文里的位置。
    """
    counts = []
    paragraphs = 0
    for element in root.iter():
        if element.tag == q("p"):
            paragraphs += 1
        elif element.tag == q("tbl"):
            counts.append(paragraphs)
    return counts


# ============================================================
# 三线表的每一步
# ============================================================

def _clear_borders(tbl):
    """清空边框：单元格级直接边框优先级高于表格边框，必须一并清掉，
    否则原文档里手画的框线会残留（表级边框下面会整体重写）。
    """
    for tc in tbl.iter(q("tc")):
        tcPr = find_child(tc, "tcPr")
        if tcPr is not None:
            remove_children(tcPr, "tcBorders")


def _write_three_lines(tblPr, options):
    """写表级边框：上 / 下是三条线的两条粗线，左 / 右 / 内部框线为 none。"""
    borders = set_element(tblPr, "tblBorders", order=D.TBLPR_ORDER)
    widths = {
        "top": options.top_sz,
        "bottom": options.bottom_sz,
    }
    for side in SIDES:
        _edge(borders, side, widths.get(side, 0), D.TBLBORDERS_ORDER)


def _set_fit_and_alignment(tblPr):
    """表格宽度自适应窗口（100%）并居中。"""
    set_element(tblPr, "tblW", {"type": "pct", "w": "5000"}, D.TBLPR_ORDER)
    set_element(tblPr, "tblLayout", {"type": "autofit"}, D.TBLPR_ORDER)
    set_element(tblPr, "jc", {"val": "center"}, D.TBLPR_ORDER)


def _style_cells(rows, options, stats):
    """单元格：表头行每格写下边框（三线表的中间那条细线），全部居中。

    跨页重复表头（w:trPr/w:tblHeader）保持 pandoc 的原样，这里不动 trPr。
    """
    for row_index, tr in enumerate(rows):
        for tc in (c for c in tr if c.tag == q("tc")):
            tcPr = _cell_props(tc)

            if row_index == 0:
                header_borders = set_element(
                    tcPr, "tcBorders", order=D.TCPR_ORDER
                )
                _edge(
                    header_borders,
                    "bottom",
                    options.header_sz,
                    D.TBLBORDERS_ORDER,
                )

            set_element(tcPr, "vAlign", {"val": "center"}, D.TCPR_ORDER)
            stats["cells"] += 1

        stats["rows"] += 1


def _style_cell_paragraphs(tbl, options):
    """单元格内的每个段落：居中，行距设为指定倍数。

    行距只改 w:spacing 的 line / lineRule，原有的 before / after 等属性保留。
    """
    for p in tbl.iter(q("p")):
        pPr = find_child(p, "pPr")
        if pPr is None:
            pPr = D.ET.Element(q("pPr"))
            p.insert(0, pPr)

        spacing = find_child(pPr, "spacing")
        if spacing is None:
            spacing = set_element(pPr, "spacing", order=D.PPR_ORDER)
        spacing.set(q("line"), str(options.line))
        spacing.set(q("lineRule"), LINE_RULE)

        set_element(pPr, "jc", {"val": "center"}, D.PPR_ORDER)


def _report_table(index, rows, after_paragraph, stats):
    """记下这个表格的位置，并输出一行 [TABLE]。"""
    cols = max((len(tr.findall(q("tc"))) for tr in rows), default=0)
    info = {
        "index": index,
        "rows": len(rows),
        "cols": cols,
        "after_paragraph": after_paragraph,
    }
    stats["tables"].append(info)
    helper.log(
        f"第 {index} 个表格：{info['rows']} 行 × {info['cols']} 列"
        f"（第 {after_paragraph} 段之后）",
        tag="TABLE",
    )


def style_tables(root, options, stats):
    """把 root 下所有 w:tbl 处理成三线表（逐表 try/except，失败不影响其余表）。"""
    tables = list(root.iter(q("tbl")))
    stats["tables_total"] += len(tables)
    locations = _preceding_paragraphs(root)

    for index, tbl in enumerate(tables, start=1):
        step = "初始化"

        try:
            step = "清空边框"
            tblPr = _table_props(tbl)
            _clear_borders(tbl)

            step = "绘制三线"
            _write_three_lines(tblPr, options)

            step = "设置宽度与对齐"
            _set_fit_and_alignment(tblPr)

            step = "设置表头线与单元格对齐"
            rows = _rows(tbl)
            _style_cells(rows, options, stats)

            step = "设置段落行距"
            _style_cell_paragraphs(tbl, options)

            stats["tables_styled"] += 1
            _report_table(
                index,
                rows,
                locations[index - 1] if index - 1 < len(locations) else 0,
                stats,
            )

        except Exception as exc:  # 单表失败只影响该表
            stats["errors"].append(
                f"第 {index} 个表格在“{step}”环节失败：{exc}"
            )


# ============================================================
# 主流程
# ============================================================

def process(
    input_docx,
    output_docx=None,
    *,
    top_border_pt=DEFAULT_TOP_BORDER_PT,
    header_border_pt=DEFAULT_HEADER_BORDER_PT,
    bottom_border_pt=DEFAULT_BOTTOM_BORDER_PT,
    line_spacing=DEFAULT_LINE_SPACING,
):
    """读入 docx → 表格改三线表 + 行距 → 写出（output_docx 省略时原地写回）。"""
    options = Options(
        top_border_pt=top_border_pt,
        header_border_pt=header_border_pt,
        bottom_border_pt=bottom_border_pt,
        line_spacing=line_spacing,
    )
    stats = new_stats()

    archive = D.DocxArchive(input_docx)
    D.log_start(__file__)

    root = archive.document()
    style_tables(root, options, stats)

    helper.log(
        f"三线表：共 {stats['tables_styled']} 个表格"
        f"（{summary(top_border_pt, header_border_pt, bottom_border_pt, line_spacing)}）",
        tag="DONE",
    )

    for message in stats["errors"]:
        helper.log_error(message)

    if stats["tables_total"]:
        archive.commit(root)

    archive.save(output_docx)
    return stats


# ============================================================
# 命令行入口（单独运行；流水线里由核心调用 process()）
# ============================================================

def main(argv=None):
    """命令行入口：读 config.py 取本插件参数 → process() 改写 docx。"""
    parser = argparse.ArgumentParser(
        description="docx 后处理插件 table_style：经典三线表"
                    "（1.5 / 0.75 / 1.5 pt）+ 1.25 倍行距"
    )
    parser.add_argument("input_docx", type=Path, help="输入 DOCX")
    parser.add_argument(
        "output_docx", type=Path, nargs="?", help="输出 DOCX（省略则原地写回）",
    )
    parser.add_argument("--no-banner", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args(argv)

    # --no-banner 供 pmw_md2word.sh 使用：外壳流程已经打印过编码行。
    # 块首分隔线由 log_start 打印（两个入口都要），只有块尾分隔线属于
    # “单独运行时的收尾”。
    show_banner = not args.no_banner
    if show_banner:
        D.log_encoding_banner()

    # 单独运行（pmw_md2word.sh 也走这里）时从 config.py 取本插件参数：
    # 项目目录 = 输入 docx 所在目录（无 config.py 就用内置默认）
    try:
        settings = D.config.load(args.input_docx.resolve().parent)
        process(
            args.input_docx.resolve(),
            args.output_docx,
            **settings.table_style,
        )
    except Exception as exc:
        helper.log_error(str(exc))
        if show_banner:
            helper.separator()
        return 1

    if show_banner:
        helper.separator()
    return 0


if __name__ == "__main__":
    sys.exit(main())
