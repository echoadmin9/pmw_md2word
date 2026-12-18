# -*- coding: utf-8 -*-
"""
plugins/6_symbol_font.py —— 插件 symbol_font：科学符号字体

核心步骤 ④（docx 后处理）的第二个插件，只做一件事：让希腊字母与常用数学 /
单位 / 箭头符号按西文字体显示，不再被 Word 的中文字体槽接管。

  逐字符切分 run → 命中字符单独成 run
  → rFonts ascii/hAnsi = "Times New Roman"（并删掉 hint="eastAsia"，
    它会强制 Word 用中文字体槽）
  → w:lang val="en-US" eastAsia="en-US"（校对语言 = 英文(美国)）

  未命中片段与原 run 属性（斜体、上下标、超链接下划线等）一并保留，
  文档文本零改动；数学公式（OMML，m:oMath）不在 w:r 里，天然不受影响。

符号清单见 SYMBOLS（97 个码位，要增删只改这一处）：
  希腊字母 Α-Ω / α-ω、µ ± ∓ × ÷ ∑ ∏ √ ∝ ∞ ∂ ∫ ∮ ∇ ∠ ⊥ ∥ ∈ ∉ ⊂ ⊃ ∪ ∩
  ≤ ≥ ≠ ≈ ≡ ≅ ∼ ∆ −、Å ° ‰ ′ ″ ℃ † ‡、→ ← ↑ ↓ ↔ ⇒ ⇔

可配置项（config.py 的 SYMBOL_FONT、MakeWord 的 symbol_* 属性或 process 的关键字）：

  font            西文字体（默认 "Times New Roman"）
  lang            校对语言（默认 "en-US"）
  extra_symbols   追加到内置清单之外的符号（单字符列表；默认空）
  symbols         给了非空列表就完全替换内置清单（优先于 extra_symbols）

只处理正文主文档 word/document.xml，其余部件逐字节保留。

日志（每处理一个符号给出一行位置信息）：
  ────────（88 字符分隔线，一个步骤/插件独占一块）
  [FILTER  ] plugins/6_symbol_font.py 开始处理
  [SYMBOL  ] Δ：第 23 段第 4 列
  [DONE    ] 符号字体：共 6 个符号（Times New Roman + en-US）
  段号 = 全文第几个段落（含表格单元格内段落，按文档顺序，1 起算）；
  列号 = 该段可见文本中的第几个字符（按该段 w:t 拼接计算，1 起算）。

独立运行（等价于流水线步骤 ④ 的第二个插件）：

  python plugins/6_symbol_font.py [--no-banner] 输入.docx [输出.docx]

  省略输出路径时原地写回（原子替换）；--no-banner 约定同 core/restore_svg.py
  （只关掉 [ENCODING] 说明行与块尾分隔线，块首分隔线仍然打印）。
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from functools import lru_cache
from pathlib import Path

try:  # 作为包内插件被核心加载
    from . import docx_common as D
except ImportError:  # 直接以脚本运行（pmw_md2word.sh / 手工调用）
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import docx_common as D

helper = D.helper
q = D.q
find_child = D.find_child
insert_ordered = D.insert_ordered


# ============================================================
# 符号清单与字体参数
# ============================================================

# 西文字体（对应 Word 的 NameAscii / NameOther）与校对语言（LanguageID = 英语(美国)）
SYMBOL_FONT = "Times New Roman"
SYMBOL_LANG = "en-US"

# 目标符号清单（逐字符处理；要增删符号只改这里）。
# 收录原则：正文里出现时容易被 Word 按中文字体槽渲染的非 CJK 符号。
SYMBOLS = (
    # 希腊字母：大写 Α-Ω、小写 α-ω
    tuple(chr(code) for code in range(0x0391, 0x03AA))
    + tuple(chr(code) for code in range(0x03B1, 0x03CA))
    # 数学/物理符号
    + ("\u00b5", "\u00b1", "\u2213", "\u00d7", "\u00f7",   # µ ± ∓ × ÷
       "\u2211", "\u220f", "\u221a", "\u221d",            # ∑ ∏ √ ∝
       "\u221e", "\u2202", "\u222b", "\u222e",            # ∞ ∂ ∫ ∮
       "\u2207", "\u2220", "\u22a5", "\u2225",            # ∇ ∠ ⊥ ∥
       "\u2208", "\u2209", "\u2282", "\u2283",            # ∈ ∉ ⊂ ⊃
       "\u222a", "\u2229", "\u2264", "\u2265",            # ∪ ∩ ≤ ≥
       "\u2260", "\u2248", "\u2261", "\u2245", "\u223c",  # ≠ ≈ ≡ ≅ ∼
       "\u2206", "\u2212")                                # ∆ −
    # 单位与角度、文献标注
    + ("\u00c5", "\u00b0", "\u2030", "\u2032", "\u2033", "\u2103",
       "\u2020", "\u2021")                                # Å ° ‰ ′ ″ ℃ † ‡
    # 箭头
    + ("\u2192", "\u2190", "\u2191", "\u2193",
       "\u2194", "\u21d2", "\u21d4")                      # → ← ↑ ↓ ↔ ⇒ ⇔
)

_SYMBOL_SET = frozenset(SYMBOLS)


@lru_cache(maxsize=16)
def _pattern(chars):
    """把符号清单编译成逐字符匹配的正则（清单变了就另编一份，缓存复用）。"""
    return re.compile("[" + "".join(re.escape(ch) for ch in chars) + "]")


_SYMBOL_RE = _pattern(SYMBOLS)


def _char_list(value, name):
    """校验配置里的符号清单：None → ()，否则每个元素必须是一个字符。"""
    if value is None:
        return ()
    if isinstance(value, str) or not isinstance(value, (list, tuple)):
        raise ValueError(f"{name} 必须是单字符字符串的列表: {value!r}")
    for item in value:
        if not isinstance(item, str) or len(item) != 1:
            raise ValueError(f"{name} 里有非单字符项: {item!r}")
    return tuple(value)


def active_symbols(extra_symbols=None, symbols=None):
    """算出本次生效的符号清单。

    symbols 给了（非空）就完全替换内置清单，否则用内置 SYMBOLS；
    extra_symbols 再往上面追加（去重、保持顺序）。
    """
    base = _char_list(symbols, "symbols") or tuple(SYMBOLS)
    return tuple(
        dict.fromkeys(base + _char_list(extra_symbols, "extra_symbols"))
    )


def summary(font=SYMBOL_FONT, lang=SYMBOL_LANG):
    """[DONE] 行括号里的参数摘要（须与 pmw_md2word.sh 的同名文本一致）。"""
    return f"{font} + {lang}"


def new_stats():
    """统计（process 的返回值）。"""
    return {
        "symbols": 0,       # 命中并处理的符号个数
        "runs": 0,          # 含符号、被改写的 run 数
        "runs_split": 0,    # 其中被拆成多个 run 的个数
    }


# ============================================================
# 文本切分
# ============================================================

def split_segments(text, pattern=None):
    """把 text 切成 [(片段, 是否命中符号)]，命中部分为单个字符。

    例："E=Δ*E*±1" → [("E=", False), ("Δ", True), ("*E*", False),
                       ("±", True), ("1", False)]
    pattern 省略时用内置清单；给了就用给定清单编译的正则。
    """
    pattern = pattern or _SYMBOL_RE
    if not pattern.search(text):
        return [(text, False)]

    segments = []
    pos = 0
    for match in pattern.finditer(text):
        if match.start() > pos:
            segments.append((text[pos:match.start()], False))
        segments.append((match.group(0), True))
        pos = match.end()
    if pos < len(text):
        segments.append((text[pos:], False))
    return segments


# ============================================================
# run 与 rPr
# ============================================================

def _copy_props(rPr):
    """复制原 run 的属性（None 就返回 None）。"""
    return copy.deepcopy(rPr) if rPr is not None else None


def _new_run(src_run, rPr, text=None):
    """按原 run 的属性建一个新 run；给了 text 就追加一个 <w:t>。

    run 元素自身的属性（w:rsidR 等）照抄 src_run。
    """
    run = D.ET.Element(q("r"))
    for key, value in src_run.attrib.items():
        run.set(key, value)
    if rPr is not None:
        run.append(rPr)
    if text is not None:
        _append_text(run, text)
    return run


def _append_text(run, text):
    """往 run 追加一个 <w:t>；首尾有空白时加 xml:space="preserve" 保住空格。"""
    t = D.ET.SubElement(run, q("t"))
    t.text = text
    if text[:1].isspace() or text[-1:].isspace():
        t.set(D.XML_SPACE, "preserve")


def _symbol_props(rPr, font, lang_id):
    """原 run 的 rPr 再叠加：西文字体 + 英文校对语言（去掉 eastAsia hint）。"""
    rPr = _copy_props(rPr)
    if rPr is None:
        rPr = D.ET.Element(q("rPr"))

    # 西文字体：ascii / hAnsi（对应 Word 的 NameAscii / NameOther）
    rFonts = find_child(rPr, "rFonts")
    if rFonts is None:
        rFonts = insert_ordered(rPr, D.ET.Element(q("rFonts")), D.RPR_ORDER)
    rFonts.set(q("ascii"), font)
    rFonts.set(q("hAnsi"), font)
    rFonts.attrib.pop(q("hint"), None)

    # 校对语言（Word 自己设“英文(美国)”时同时写 val 与 eastAsia）
    lang = find_child(rPr, "lang")
    if lang is None:
        lang = insert_ordered(rPr, D.ET.Element(q("lang")), D.RPR_ORDER)
    lang.set(q("val"), lang_id)
    lang.set(q("eastAsia"), lang_id)

    return rPr


# ============================================================
# 段落内的遍历（不深入嵌套段落 / 文本框，那里由它自己处理）
# ============================================================

def _walk_descendants(node):
    """深度优先给出 node 的后代元素，遇到嵌套的 w:p 就不往里走。"""
    for child in list(node):
        if child.tag == q("p"):
            continue
        yield child
        yield from _walk_descendants(child)


def _paragraph_text_nodes(para):
    """该段落自身的 w:t 节点（文档顺序）——用来算段内列号。"""
    return [el for el in _walk_descendants(para) if el.tag == q("t")]


def _child_runs(para):
    """该段落自己的（父元素, run）对——先收集再改，拆 run 会插入兄弟节点。"""
    pairs = []

    def walk(node):
        for child in list(node):
            if child.tag == q("p"):
                continue
            if child.tag == q("r"):
                pairs.append((node, child))
                continue
            walk(child)

    walk(para)
    return pairs


# ============================================================
# 处理单个 run 与整篇文档
# ============================================================

def _replace_run(parent, run, new_runs):
    """用 new_runs 替换 parent 里的 run（保持原来的先后位置）。"""
    position = list(parent).index(run)
    parent.remove(run)
    for offset, new_run in enumerate(new_runs):
        parent.insert(position + offset, new_run)


def _style_run(parent, run, stats, font, lang_id, pattern=_SYMBOL_RE):
    """单个 run：含目标符号时拆成「普通片段 run / 单符号 run」并替换回原位置。

    - 普通片段沿用原 run 的 rPr；非文本子元素（w:br / w:tab / w:drawing…）
      原样挪进普通 run，顺序不变；
    - 每个符号单独成一个 run，rPr 在原属性基础上叠加西文字体 + 英文校对语言。
    """
    rPr = find_child(run, "rPr")
    children = [c for c in run if c.tag != q("rPr")]

    if not any(c.tag == q("t") and pattern.search(c.text or "") for c in children):
        return  # 这个 run 里没有目标符号，原样不动

    new_runs = []
    plain = None          # 正在累积的普通 run

    def plain_run():
        """拿到（必要时新建）当前普通 run，继承原 run 的属性和位置。"""
        nonlocal plain
        if plain is None:
            plain = _new_run(run, _copy_props(rPr))
            new_runs.append(plain)
        return plain

    for child in children:
        if child.tag != q("t"):
            # 非文本内容（换行 / 制表符 / 图片等）：放进普通 run，保持顺序
            plain_run().append(child)
            continue

        for segment, is_symbol in split_segments(child.text or "", pattern):
            if not segment:
                continue
            if is_symbol:
                stats["symbols"] += 1
                new_runs.append(
                    _new_run(run, _symbol_props(rPr, font, lang_id), segment)
                )
                plain = None      # 符号 run 之后的片段另起一个普通 run
            else:
                _append_text(plain_run(), segment)

    _replace_run(parent, run, new_runs)

    stats["runs"] += 1
    if len(new_runs) > 1:
        stats["runs_split"] += 1


def style_symbols(root, stats, font=SYMBOL_FONT, lang_id=SYMBOL_LANG,
                  symbols=SYMBOLS):
    """给含目标符号的 run 套上西文字体与英文校对语言（必要时拆分 run）。

    symbols 是本次生效的符号清单（默认内置 SYMBOLS，可由 config 追加/替换）。
    返回 [(段落号, 列号, 符号)]（按文档顺序，均从 1 起算）：
    段落号 = 全文第几个 w:p（含表格单元格内的段落）；
    列号 = 该段落可见文本中的第几个字符。
    """
    pattern = _pattern(tuple(symbols))
    items = []
    paragraph_no = 0

    for para in root.iter(q("p")):
        paragraph_no += 1
        text = "".join(el.text or "" for el in _paragraph_text_nodes(para))
        matches = list(pattern.finditer(text))
        if not matches:
            continue

        for match in matches:
            items.append((paragraph_no, match.start() + 1, match.group(0)))

        for parent, run in _child_runs(para):
            _style_run(parent, run, stats, font, lang_id, pattern)

    return items


# ============================================================
# 主流程
# ============================================================

def process(
    input_docx,
    output_docx=None,
    *,
    font=SYMBOL_FONT,
    lang=SYMBOL_LANG,
    extra_symbols=None,
    symbols=None,
):
    """读入 docx → 符号 run 设西文字体 + 英文校对语言 → 写出。

    extra_symbols / symbols 来自 config.py（可选）；省略时用内置 97 个码位。
    """
    stats = new_stats()
    chars = active_symbols(extra_symbols=extra_symbols, symbols=symbols)

    archive = D.DocxArchive(input_docx)
    D.log_start(__file__)

    root = archive.document()
    items = style_symbols(root, stats, font, lang, chars)

    # 每个符号一行位置：段号 = 全文第几段，列号 = 该段第几个字符
    for paragraph_no, column, symbol in items:
        helper.log(f"{symbol}：第 {paragraph_no} 段第 {column} 列", tag="SYMBOL")

    helper.log(
        f"符号字体：共 {len(items)} 个符号（{summary(font, lang)}）", tag="DONE"
    )

    if stats["runs"]:
        archive.commit(root)

    archive.save(output_docx)
    return stats


# ============================================================
# 命令行入口（单独运行；流水线里由核心调用 process()）
# ============================================================

def main(argv=None):
    """命令行入口：读 config.py 取本插件参数 → process() 改写 docx。"""
    parser = argparse.ArgumentParser(
        description=(
            "docx 后处理插件 symbol_font：科学符号字体"
            f"（{len(SYMBOLS)} 个码位 → {SYMBOL_FONT} + {SYMBOL_LANG}）"
        )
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
            **settings.symbol_font,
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
