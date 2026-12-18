# -*- coding: utf-8 -*-
"""
plugins/docx_common.py —— 两个 docx 后处理插件共用的公共模块（不是插件）

  5_table_style.py  经典三线表 + 1.25 倍行距
  6_symbol_font.py  科学符号字体（Times New Roman + 校对语言 en-US）

两者都要：解析 docx 的 word/document.xml、按 OOXML schema 顺序改子元素、
原子重写 ZIP 并自检，日志走 core/helper.py 的统一输出。这些公共部分放在
这里，插件里只保留各自的业务逻辑。

主要接口：
  DocxArchive(path)          读入 docx，取/改正文 XML，再 save() 原子写出
  log_start(script)          块首分隔线 + `[FILTER  ] <相对路径> 开始处理`
  log_encoding_banner()      独立运行时的 [ENCODING] 说明行
  config.load(project_dir)   读 config.py（插件单独运行时取本插件参数）
  q / find_child / set_element / insert_ordered / remove_children …
                             WordprocessingML 元素小工具（lxml 与标准库通用）
  parse_xml / xml_bytes      XML 解析与序列化（优先 lxml，回退标准库）
  TBLPR_ORDER / PPR_ORDER / TCPR_ORDER / RPR_ORDER / TBLBORDERS_ORDER
                             各元素子节点的 schema 顺序表（写错了 Word 会报错）
  pt_to_sz / multiple_to_line / format_number
                             配置单位换算与显示（pt → 1/8 pt；倍数 → 1/240 行）
"""

from __future__ import annotations

import os
import sys
import tempfile
import zipfile
from pathlib import Path

# 单文件直跑（pmw_md2word.sh 的子进程调用）时没有包上下文：
# 把 core/ 加入 sys.path 才能 import helper；以包内模块身份被核心加载时
# 走相对导入（core/helper.py 是核心与插件共用的辅助层）。
try:
    from ..core import helper as _helper
except ImportError:  # pragma: no cover - 直接以脚本运行时命中
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "core"))
    import helper as _helper

# 公开别名：插件里统一写 D.helper.log(...)
helper = _helper

# 可选配置读取（core/config.py）：插件的命令行入口单独运行时用它读 config.py
try:
    from ..core import config as config
except ImportError:  # 直接以脚本运行时，core/ 已在上面加入 sys.path
    import config

# ============================================================
# XML 库自动选择：优先 lxml，未安装回退标准库（输出等价）
# ============================================================

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

try:
    from lxml import etree as ET

    _LXML_PARSER = ET.XMLParser(
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
        dtd_validation=False,
        attribute_defaults=False,
        remove_blank_text=False,
    )
    _HAS_LXML = True
except ImportError:  # pragma: no cover - 无 lxml 的环境走标准库
    from xml.etree import ElementTree as ET

    # 注册常用 OOXML 前缀：ElementTree 默认的 ns0/ns1 序列化会让
    # mc:Ignorable 引用失效，Word 会报文档损坏。
    for _prefix, _uri in (
        ("w", W_NS),
        ("m", "http://schemas.openxmlformats.org/officeDocument/2006/math"),
        ("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
        ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
        ("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
        ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
        ("wp14", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"),
        ("o", "urn:schemas-microsoft-com:office:office"),
        ("v", "urn:schemas-microsoft-com:vml"),
        ("w10", "urn:schemas-microsoft-com:office:word"),
        ("w14", "http://schemas.microsoft.com/office/word/2010/wordml"),
        ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"),
        ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
        ("asvg", "http://schemas.microsoft.com/office/drawing/2016/SVG/main"),
    ):
        ET.register_namespace(_prefix, _uri)

    _LXML_PARSER = None
    _HAS_LXML = False


# 处理范围：正文主文档部件（与 Word 的 doc.Content / doc.Tables 一致）
MAIN_PART = "word/document.xml"

# 重写 ZIP 时不再二次压缩的媒体格式（PNG/JPG 本身已是压缩数据）
STORE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}


# ============================================================
# OOXML 子元素顺序（schema 规定，顺序错了 Word 会报错/忽略）
# ============================================================

TBLPR_ORDER = (
    "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize "
    "tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook "
    "tblCaption tblDescription"
).split()

TBLBORDERS_ORDER = "top left bottom right insideH insideV tl2br tr2bl".split()

PPR_ORDER = (
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr "
    "suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap "
    "overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
    "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc "
    "textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr "
    "sectPr pPrChange"
).split()

TCPR_ORDER = (
    "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar "
    "textDirection tcFitText vAlign hideMark"
).split()

RPR_ORDER = (
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow "
    "emboss imprint noProof snapToGrid vanish webHidden color spacing w kern "
    "position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em "
    "lang eastAsianLayout specVanish oMath"
).split()


# ============================================================
# WordprocessingML 元素小工具（对 lxml 与标准库都成立）
# ============================================================

def q(name):
    """WordprocessingML 限定名。"""
    return f"{{{W_NS}}}{name}"


def local_name(el):
    """元素标签的本地名（去掉 {命名空间} 前缀）；注释等非元素返回 ""。"""
    tag = el.tag
    if isinstance(tag, str) and "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag if isinstance(tag, str) else ""


def find_child(parent, name):
    """取直接子元素（按本地名匹配）。"""
    target = q(name)
    for child in parent:
        if child.tag == target:
            return child
    return None


def remove_children(parent, name):
    """删除全部同名直接子元素，返回删除个数。"""
    target = q(name)
    removed = 0
    for child in list(parent):
        if child.tag == target:
            parent.remove(child)
            removed += 1
    return removed


def insert_ordered(parent, elem, order):
    """按 schema 顺序把 elem 插入 parent。"""
    name = local_name(elem)
    idx = order.index(name) if name in order else len(order)
    pos = len(parent)
    for i, child in enumerate(parent):
        cname = local_name(child)
        if cname in order and order.index(cname) > idx:
            pos = i
            break
    parent.insert(pos, elem)
    return elem


def set_element(parent, name, attrs=None, order=None):
    """取得（或新建）同名子元素：清空原有属性/子节点后写入 attrs。"""
    el = find_child(parent, name)
    if el is None:
        el = ET.Element(q(name))
        if order is None:
            parent.append(el)
        else:
            insert_ordered(parent, el, order)
    else:
        el.attrib.clear()
        for child in list(el):
            el.remove(child)
    for key, value in (attrs or {}).items():
        el.set(q(key), str(value))
    return el


def parse_xml(data, name):
    """仅解析本地 XML：lxml 用安全解析器，标准库拒绝 DOCTYPE/ENTITY。"""
    if _HAS_LXML:
        try:
            return ET.fromstring(data, _LXML_PARSER)
        except ET.XMLSyntaxError as exc:
            raise RuntimeError(f"XML 解析失败: {name}: {exc}") from exc

    upper = data.upper()
    if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper:
        raise RuntimeError(f"XML 包含 DOCTYPE/ENTITY，拒绝解析: {name}")

    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise RuntimeError(f"XML 解析失败: {name}: {exc}") from exc


def xml_bytes(root):
    """序列化为带 XML 声明的 UTF-8 字节串。"""
    if _HAS_LXML:
        return ET.tostring(
            root, encoding="UTF-8", xml_declaration=True, standalone=True
        )
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


# ============================================================
# 单位换算（配置用用户友好的单位，写入 OOXML 用规范单位）
# ============================================================

def pt_to_sz(pt):
    """边框粗细：pt → w:sz（1/8 pt）。返回 0 表示无线（val="none"）。"""
    return int(round(float(pt) * 8))


def multiple_to_line(multiple):
    """行距倍数 → w:line（1/240 行，lineRule="auto"）。"""
    return int(round(float(multiple) * 240))


def format_number(value):
    """配置值的显示格式：1.5 → "1.5"，2.0 → "2"（与 pmw_md2word.sh 一致）。"""
    return f"{float(value):g}"


# ============================================================
# DOCX 读写（原子重写 + 写后自检）
# ============================================================

class DocxArchive:
    """读入 docx，改写正文 XML，再原子写出。

    用法：
        archive = DocxArchive(输入 docx)
        root = archive.document()
        ... 改 root ...
        archive.commit(root)          # 标记 document.xml 已改动
        archive.save(输出 docx)        # 未改动时按字节复制；否则重写 ZIP
    """

    def __init__(self, input_docx):
        self.input_docx = Path(input_docx)
        if not self.input_docx.is_file():
            raise FileNotFoundError(f"找不到输入文件: {self.input_docx}")

        with zipfile.ZipFile(self.input_docx, "r") as zin:
            self.infos = zin.infolist()
            self.comment = zin.comment
            self.content = {
                info.filename: zin.read(info.filename) for info in self.infos
            }

        if MAIN_PART not in self.content:
            raise RuntimeError(f"不是有效的 DOCX：缺少 {MAIN_PART}")

        self._root = None
        self.changed = set()

    def document(self):
        """解析并返回正文主文档的根元素（同一实例只解析一次）。"""
        if self._root is None:
            self._root = parse_xml(self.content[MAIN_PART], MAIN_PART)
        return self._root

    def commit(self, root=None):
        """把修改后的正文 XML 序列化回内存（由调用方确认确实有改动后调用）。"""
        target = self._root if root is None else root
        self.content[MAIN_PART] = xml_bytes(target)
        self.changed.add(MAIN_PART)

    def save(self, output_docx=None):
        """写出 docx：无改动按字节复制（同名则不动），有改动则原子重写。"""
        output_docx = Path(output_docx) if output_docx else self.input_docx
        output_docx.parent.mkdir(parents=True, exist_ok=True)

        if not self.changed:
            if output_docx != self.input_docx:
                output_docx.write_bytes(self.input_docx.read_bytes())
            return output_docx

        with tempfile.NamedTemporaryFile(
            prefix=f".{output_docx.name}.",
            suffix=".tmp",
            dir=output_docx.parent,
            delete=False,
        ) as handle:
            temp_path = Path(handle.name)

        try:
            with zipfile.ZipFile(
                temp_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1
            ) as zout:
                zout.comment = self.comment

                for info in self.infos:
                    if Path(info.filename).suffix.lower() in STORE_SUFFIXES:
                        zout.writestr(
                            info,
                            self.content[info.filename],
                            compress_type=zipfile.ZIP_STORED,
                        )
                    else:
                        zout.writestr(info, self.content[info.filename])

            # 写出后自检：只校验本次改动过的部件（读取即触发 CRC 校验）
            with zipfile.ZipFile(temp_path, "r") as zf:
                for name in sorted(self.changed):
                    with zf.open(name) as handle:
                        while handle.read(1 << 20):
                            pass
                missing = self.changed - set(zf.namelist())
                if missing:
                    raise RuntimeError(f"输出 DOCX 缺少部件: {sorted(missing)}")

            # NamedTemporaryFile 默认 0600，沿用输入文件的权限位
            try:
                os.chmod(temp_path, self.input_docx.stat().st_mode & 0o777)
            except OSError:
                pass

            os.replace(temp_path, output_docx)

        finally:
            if temp_path.exists():
                temp_path.unlink()

        return output_docx


# ============================================================
# 插件命令行（独立运行）的公共部分
# ============================================================

def log_encoding_banner():
    """独立运行时打印 [ENCODING] 说明行（经核心调用时核心已打印）。"""
    encoding, note = _helper.configure_stdio_encoding()
    if note:
        _helper.log(
            _helper.format_option("-encoding", encoding, note), tag="ENCODING"
        )


def log_start(script_path):
    """插件的通用起始日志：分隔线 + `[FILTER  ] <相对路径> 开始处理`。

    每个步骤 / 插件独占一块输出，块首一条 88 字符分隔线（与 Lua 插件、
    core/restore_svg.py 的写法一致）。路径显示为相对包根目录的形式
    （plugins/5_table_style.py）；输入/输出路径由核心在启动信息里已经
    打印过，插件这里不再重复。
    """
    _helper.separator()
    _helper.log(f"{_helper.script_label(script_path)} 开始处理", tag="FILTER")
