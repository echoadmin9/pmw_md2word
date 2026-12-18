# -*- coding: utf-8 -*-
"""两个 docx 后处理插件自检共用的测试夹具（不是插件，只给 tests/ 用）。

build(path) 生成一份最小 docx：正文有普通段落（含希腊字母、上下标、超链接、
域代码、换行符）、一张带旧边框与 w:tblHeader 的两行表（含嵌套表），
另有一个页眉部件用来验证「只处理正文」。
"""

from __future__ import annotations

import contextlib
import importlib.util
import io
from pathlib import Path
from xml.etree import ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parent.parent
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org" TargetMode="External"/>
</Relationships>"""

DOCUMENT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>
<w:p><w:pPr><w:spacing w:before="120" w:after="240"/></w:pPr>
<w:r><w:t>前段Δ</w:t><w:br/><w:t>换行后±文本</w:t></w:r></w:p>
<w:p><w:hyperlink r:id="rId2"><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>链接 μ 文字</w:t></w:r></w:hyperlink></w:p>
<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>∑ 求和 ∞ † 标注 ° 1.5 Å</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>
<w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="double" w:sz="8"/>
<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>
<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders>
<w:tblLayout w:type="fixed"/></w:tblPr>
<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>
 <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders><w:bottom w:val="dashed" w:sz="6"/>
  <w:top w:val="single" w:sz="4"/></w:tcBorders><w:vAlign w:val="bottom"/></w:tcPr>
  <w:p><w:r><w:t>表头 Π</w:t></w:r></w:p></w:tc>
 <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>
  <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>
<w:tr>
 <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>∂ 内层</w:t></w:r></w:p>
  <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>
  <w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>嵌套 ≈ 表</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc>
 <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>
  <w:p><w:r><w:t>C ≤ 3 → 2</w:t></w:r></w:p></w:tc></w:tr>
</w:tbl>
<w:p><w:r><w:t>普通文本无符号。</w:t></w:r></w:p>
<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>
</w:body></w:document>"""

HEADER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:p><w:r><w:t>页眉 Ω 测试 ± 页眉</w:t></w:r></w:p></w:hdr>"""


def build(path):
    """写出一份测试 docx，返回路径。"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/document.xml", DOCUMENT)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/header1.xml", HEADER)
    return path


def build_plain(path):
    """写出一份既没有表格也没有符号的最小 docx。"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p><w:r><w:t>纯文本</w:t></w:r></w:p></w:body></w:document>',
        )
    return path


def load_plugin(filename):
    """按文件路径加载 plugins/ 下的插件模块。

    既避免依赖包目录名，也顺便验证插件「单文件直跑」时的导入回退分支
    （插件以脚本方式被 pmw_md2word.sh 调用时就是这样 import docx_common 的）。
    """
    path = ROOT / "plugins" / filename
    spec = importlib.util.spec_from_file_location(path.stem, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def part_text(data):
    """取出部件里的全部文本节点（w:t / w:instrText / w:delText）。"""
    root = ET.fromstring(data)
    return "".join(
        el.text or ""
        for el in root.iter()
        if el.tag in (W + "t", W + "instrText", W + "delText")
    )


def check(name, condition, detail=""):
    """断言一项并在失败时抛 AssertionError（打印 [ok]/[FAIL]）。"""
    status = "ok" if condition else "FAIL"
    print(f"  [{status}] {name}" + (f" — {detail}" if detail else ""))
    if not condition:
        raise AssertionError(name)


def silenced(func, *args, **kwargs):
    """调用插件函数并静默其 stdout/stderr。"""
    sink = io.StringIO()
    with contextlib.redirect_stdout(sink), contextlib.redirect_stderr(sink):
        return func(*args, **kwargs)


def capture(func, *args, **kwargs):
    """调用函数并返回 (返回值, 捕获到的 stdout, 捕获到的 stderr)。"""
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        result = func(*args, **kwargs)
    return result, out.getvalue(), err.getvalue()
