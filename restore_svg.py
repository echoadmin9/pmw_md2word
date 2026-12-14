#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
restore_svg.py —— 将 SVG 矢量数据恢复到 DOCX

XML 库自动选择：优先 lxml（解析与序列化更快），未安装时回退
纯标准库 xml.etree.ElementTree，两种模式下输出等价。

纯本地处理，不发送网络请求。

- 只为 Manifest 中匹配到的 SVG 图片添加 SVG 矢量数据。
- PNG、JPG、GIF 等其他图片保持原样。
- 如果 DOCX 中没有匹配到 SVG，按字节复制原 DOCX，不重写图片或文档内容。

用法：
    python restore_svg.py 输入.docx 输出.docx manifest.json

    --no-banner 为内部选项（供 pmw_md2word.sh 调用）：不再重复打印
    编码行与首尾分隔线，由外壳脚本统一输出。
"""

import argparse
import hashlib
import json
import os
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

# Windows 默认编码（如 cp1252 / GBK）与终端解释方式不一致会导致中文
# 乱码；统一走 helper 的编码协商（与 make_word.py 同一入口），
# 单独运行本脚本与经 pmw / pmw.bat 运行时表现一致。
try:
    from . import helper as _helper
except ImportError:
    import helper as _helper

_OUTPUT_ENCODING, _ENCODING_NOTE = _helper.configure_stdio_encoding()


# ============================================================
# XML 命名空间
# ============================================================

# Office 文档内使用的 XML 命名空间（固定 URI，不可更改）
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"          # a:blip / a:extLst
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"  # r:embed
NS_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"    # asvg:svgBlip
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"  # .rels 部件
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"   # [Content_Types].xml


# ============================================================
# XML 库自动选择：优先 lxml，未安装回退标准库（输出等价）
# ============================================================

try:
    from lxml import etree as ET

    # lxml 专用安全解析器：不解析外部实体、禁止网络访问
    _LXML_PARSER = ET.XMLParser(
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
        dtd_validation=False,
        attribute_defaults=False,
        remove_blank_text=False,
    )
    _HAS_LXML = True
except ImportError:
    from xml.etree import ElementTree as ET

    # 注册标准 OOXML 前缀。pandoc 的 docx 读取器无法解析 ElementTree
    # 默认生成的 ns0/ns1 匿名前缀序列化，必须用标准前缀写出
    # （lxml 保留文档原有前缀，无需注册）。
    for _prefix, _uri in (
        ("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
        ("m", "http://schemas.openxmlformats.org/officeDocument/2006/math"),
        ("r", NS_R),
        ("o", "urn:schemas-microsoft-com:office:office"),
        ("v", "urn:schemas-microsoft-com:vml"),
        ("w10", "urn:schemas-microsoft-com:office:word"),
        ("a", NS_A),
        ("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
        ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
        ("asvg", NS_ASVG),
        ("", NS_REL),
        ("", NS_CT),
    ):
        ET.register_namespace(_prefix, _uri)

    _LXML_PARSER = None
    _HAS_LXML = False

# 图片关系类型（.rels 中 Relationship/@Type 的固定值）
IMAGE_REL_TYPE = (
    "http://schemas.openxmlformats.org/"
    "officeDocument/2006/relationships/image"
)

# Office 2016+ SVG 扩展的固定 URI（svgext 列表项使用）
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F7}"

# 重写 ZIP 时不再二次压缩的媒体格式：这些格式本身已是压缩数据，
# zlib 再压一遍几乎无收益（PNG 约 0.96-0.99），直接存储可大幅提速。
STORE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}


# ============================================================
# 日志
# ============================================================

# ANSI 颜色码：配色与 Lua 过滤器统一（分割线紫色 #8B208A，
# FILTER/DONE/WARNING 红色 #BD0026，中间信息绿色 #37AB78）
class C:
    """ANSI 配色（色值与 Lua 过滤器、make_word.py 相同）。"""

    RESET = "\033[0m"
    BOLD = "\033[1m"
    PURPLE = "\033[38;2;139;32;138m"   # #8B208A 分割线
    GREEN = "\033[38;2;55;171;120m"    # #37AB78
    RED = "\033[38;2;189;0;38m"        # #BD0026


# 标签 → 颜色（与 Lua 过滤器配色统一：FILTER/DONE/WARNING 红色，
# 中间的 INFO/SVG 等信息输出绿色，消息不配色）
TAG_COLORS = {
    "FILTER": C.RED,
    "INFO": C.GREEN,
    "DONE": C.RED,
    "WARNING": C.RED,
    "ERROR": C.RED,
}


# 颜色仅在终端启用：重定向到文件/管道时输出纯文本，
# 避免日志中出现转义序列乱码（检测逻辑见 helper.py）。
_STDOUT_COLOR = _helper.stream_supports_color(sys.stdout)
_STDERR_COLOR = _helper.stream_supports_color(sys.stderr)


# 88 字符分割线，与 Lua 过滤器及包装层输出保持一致
SEPARATOR = "─" * 88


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
# 通用工具
# ============================================================

def sha256(data):
    """计算字节数据的 SHA-256 十六进制摘要（用于以内容哈希命名 SVG 缓存文件）。"""
    return hashlib.sha256(data).hexdigest()


def resolve_manifest_asset(value, base):
    """将 Manifest 中的路径解析为本地绝对路径。

    Manifest 中的路径现在通常由 Lua 过滤器写成绝对路径；早期/相对
    形式则以 pandoc 工作目录（项目父目录）为基准，base 由 manifest
    文件位置推导。
    """
    path = Path(str(value)).expanduser()

    if not path.is_absolute():
        path = base / path

    return path.resolve()


def decode_local_path(value):
    """
    解码关系文件中的 %xx 路径编码。

    仅在本地解码字符串，不进行任何网络访问。
    """
    raw = value.encode("utf-8")

    decoded = re.sub(
        rb"%([0-9a-fA-F]{2})",
        lambda match: bytes((int(match.group(1), 16),)),
        raw,
    )

    return os.fsdecode(decoded)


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
    """把元素树序列化为带 XML 声明的 UTF-8 字节串。

    lxml 额外补齐 standalone 声明；两种库的输出对 Word/pandoc 等价。
    """
    if _HAS_LXML:
        return ET.tostring(
            root,
            encoding="UTF-8",
            xml_declaration=True,
            standalone=True,
        )

    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def relationship_part(part):
    """由部件路径推导其关系文件路径。

    OOXML 约定：word/document.xml 的关系文件位于 word/_rels/document.xml.rels。
    """
    return posixpath.join(
        posixpath.dirname(part),
        "_rels",
        posixpath.basename(part) + ".rels",
    )


def resolve_target(part, target):
    """解析 DOCX 内部的本地关系路径，不访问网络。"""
    target = decode_local_path(target.replace("\\", "/"))

    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))

    return posixpath.normpath(
        posixpath.join(posixpath.dirname(part), target)
    )


def relative_target(part, media_path):
    """计算 media_path 相对 part 所在目录的关系路径（写入 .rels 的 Target 值）。"""
    return posixpath.relpath(
        media_path,
        posixpath.dirname(part),
    )


def is_word_xml_part(name):
    """判断是否为 Word 正文/页眉等 XML 部件（排除关系文件与媒体文件）。"""
    return (
        name.startswith("word/")
        and name.endswith(".xml")
        and "/_rels/" not in name
    )


def copy_local_file(source, destination):
    """在本地原样复制文件，并通过临时文件安全替换目标。"""
    destination.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.NamedTemporaryFile(
        prefix=f".{destination.name}.",
        suffix=".tmp",
        dir=destination.parent,
        delete=False,
    ) as temp_file:
        temp_path = Path(temp_file.name)

    try:
        with source.open("rb") as src, temp_path.open("wb") as dst:
            shutil.copyfileobj(src, dst)

        os.replace(temp_path, destination)
    finally:
        if temp_path.exists():
            temp_path.unlink()


# ============================================================
# 读取并校验 SVG Manifest
# ============================================================

def load_manifest(manifest_path):
    """读取并校验 Manifest，返回（PNG 内容哈希 → SVG 路径, 全部 SVG 路径集合）。

    Manifest 不存在时返回空表（只做普通 DOCX 转换，不恢复 SVG）；
    Manifest 中的路径相对 pandoc 工作目录（项目父目录）解析，并逐个
    校验 SVG/PNG 的 SHA-256，防止缓存文件被改动后错挂矢量图。
    """
    if not manifest_path.is_file():
        log_warning(
            "Manifest 不存在；不会恢复 SVG，DOCX 图片将保持原样。"
        )
        return {}, set()

    # Manifest 位于 <项目父目录>/<项目>/tmp/<名称>_manifest.json。
    # 其中路径通常是绝对路径；相对路径按 pandoc 工作目录（项目父目录）解析。
    base = manifest_path.resolve().parents[2]

    try:
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise RuntimeError(
            f"无法读取 Manifest: {manifest_path}: {exc}"
        ) from exc

    if not isinstance(manifest, dict):
        raise RuntimeError(f"Manifest 必须是 JSON 对象: {manifest_path}")

    png_to_svg = {}
    manifest_svg_paths = set()

    for source, item in manifest.items():
        if not isinstance(item, dict):
            raise RuntimeError(f"无效的 Manifest 条目: {source}")

        if not item.get("svg") or not item.get("png"):
            raise RuntimeError(
                f"Manifest 条目缺少 svg 或 png 路径: {source}"
            )

        svg_path = resolve_manifest_asset(item["svg"], base)
        png_path = resolve_manifest_asset(item["png"], base)

        if svg_path.suffix.lower() != ".svg":
            raise RuntimeError(f"Manifest 中的文件不是 SVG: {svg_path}")

        if not svg_path.is_file():
            raise FileNotFoundError(f"SVG 文件不存在: {svg_path}")

        if not png_path.is_file():
            raise FileNotFoundError(f"PNG 缓存文件不存在: {png_path}")

        svg_data = svg_path.read_bytes()
        png_data = png_path.read_bytes()

        expected_svg_hash = str(item.get("sha256", "")).lower()
        expected_png_hash = str(item.get("png_sha256", "")).lower()

        if not expected_svg_hash:
            raise RuntimeError(f"Manifest 缺少 SVG SHA-256: {svg_path}")

        if not expected_png_hash:
            raise RuntimeError(f"Manifest 缺少 PNG SHA-256: {png_path}")

        actual_svg_hash = sha256(svg_data)
        actual_png_hash = sha256(png_data)

        if actual_svg_hash != expected_svg_hash:
            raise RuntimeError(f"SVG SHA-256 不匹配: {svg_path}")

        if actual_png_hash != expected_png_hash:
            raise RuntimeError(f"PNG SHA-256 不匹配: {png_path}")

        previous_svg = png_to_svg.get(actual_png_hash)

        if previous_svg is not None:
            previous_hash = sha256(previous_svg.read_bytes())

            if previous_hash != actual_svg_hash:
                raise RuntimeError(
                    "不同 SVG 对应相同 PNG，无法安全恢复:\n"
                    f"{previous_svg}\n{svg_path}"
                )

        png_to_svg[actual_png_hash] = svg_path
        manifest_svg_paths.add(str(svg_path))

    log(f"Manifest SVG 条目: {len(png_to_svg)}")

    return png_to_svg, manifest_svg_paths


# ============================================================
# Word 图片关系检查
# ============================================================

def audit_image_references(content):
    """统计 DOCX 内嵌图片，并检查对应媒体文件是否存在。"""
    image_references = 0
    missing_media = []

    for part, data in content.items():
        if not is_word_xml_part(part):
            continue

        rels_name = relationship_part(part)

        if rels_name not in content:
            continue

        root = parse_xml(data, part)
        rel_root = parse_xml(content[rels_name], rels_name)

        relationships = {
            rel.get("Id"): rel
            for rel in rel_root
        }

        for blip in root.iter(f"{{{NS_A}}}blip"):
            rid = blip.get(f"{{{NS_R}}}embed")

            if not rid:
                continue

            rel = relationships.get(rid)

            if rel is None:
                continue

            if rel.get("Type") != IMAGE_REL_TYPE:
                continue

            if rel.get("TargetMode") == "External":
                continue

            target = rel.get("Target")

            if not target:
                continue

            image_path = resolve_target(part, target)
            image_references += 1

            if image_path not in content:
                missing_media.append(f"{part} → {image_path}")

    return image_references, missing_media


# ============================================================
# 添加 SVG 图片关系
# ============================================================

def next_relationship_id(relationships):
    """在现有关系集中找一个未被占用的 rIdSvgN 编号（N 从 1 起递增）。"""
    used_ids = {
        rel.get("Id")
        for rel in relationships.values()
        if rel.get("Id")
    }

    number = 1

    while f"rIdSvg{number}" in used_ids:
        number += 1

    return f"rIdSvg{number}"


def add_svg_relationship(rel_root, relationships, part, svg_zip_path):
    """在关系文件中新增一条指向 SVG 媒体文件的图片关系，返回新 Id。"""
    rid = next_relationship_id(relationships)

    rel = ET.SubElement(
        rel_root,
        f"{{{NS_REL}}}Relationship",
    )

    rel.set("Id", rid)
    rel.set("Type", IMAGE_REL_TYPE)
    rel.set("Target", relative_target(part, svg_zip_path))

    relationships[rid] = rel

    return rid


def ensure_svg_blip(blip, rel_root, relationships, part, svg_zip_path):
    """给匹配到的 SVG 图片添加矢量图关系（Office 2016+ 的 SVG 嵌入结构）。

    OOXML 中 SVG 替代数据挂在 <a:blip><a:extLst><a:ext uri="{SVG_EXT_URI}">
    下的 <asvg:svgBlip r:embed="...">。若已有 svgBlip：
      - 指向同一 SVG 则返回 False（无需改动）；
      - 指向不同目标则替换其关系为新 SVG。
    """

    existing_svg_blip = blip.find(f".//{{{NS_ASVG}}}svgBlip")

    if existing_svg_blip is not None:
        existing_rid = existing_svg_blip.get(f"{{{NS_R}}}embed")
        existing_rel = relationships.get(existing_rid)

        if existing_rel is not None:
            existing_target = existing_rel.get("Target")
            existing_path = (
                resolve_target(part, existing_target)
                if existing_target
                else None
            )

            if (
                existing_rel.get("Type") == IMAGE_REL_TYPE
                and existing_rel.get("TargetMode") != "External"
                and existing_path == svg_zip_path
            ):
                return False

        rid = add_svg_relationship(
            rel_root,
            relationships,
            part,
            svg_zip_path,
        )
        existing_svg_blip.set(f"{{{NS_R}}}embed", rid)

        return True

    ext_list = blip.find(f"{{{NS_A}}}extLst")

    if ext_list is None:
        ext_list = ET.SubElement(
            blip,
            f"{{{NS_A}}}extLst",
        )

    ext = None

    for candidate in ext_list.findall(f"{{{NS_A}}}ext"):
        if candidate.get("uri") == SVG_EXT_URI:
            ext = candidate
            break

    if ext is None:
        ext = ET.SubElement(
            ext_list,
            f"{{{NS_A}}}ext",
        )
        ext.set("uri", SVG_EXT_URI)

    rid = add_svg_relationship(
        rel_root,
        relationships,
        part,
        svg_zip_path,
    )

    # lxml：显式给出 asvg 前缀；标准库前缀已在 import 时全局注册
    svg_blip_kwargs = {"nsmap": {"asvg": NS_ASVG}} if _HAS_LXML else {}
    svg_blip = ET.SubElement(
        ext,
        f"{{{NS_ASVG}}}svgBlip",
        **svg_blip_kwargs,
    )
    svg_blip.set(f"{{{NS_R}}}embed", rid)

    return True


# ============================================================
# Content Types
# ============================================================

def ensure_svg_content_type(content):
    """确保 [Content_Types].xml 声明了 svg 扩展名，返回是否实际修改。

    已有 svg 声明时不重写该部件（保留原始字节，也避免把未改动
    条目算进写出后的 CRC 自检）。
    """
    types_name = "[Content_Types].xml"

    if types_name not in content:
        raise RuntimeError("DOCX 缺少 [Content_Types].xml")

    root = parse_xml(content[types_name], types_name)

    has_svg = any(
        (node.get("Extension") or "").lower() == "svg"
        for node in root.findall(f"{{{NS_CT}}}Default")
    )

    if has_svg:
        return False

    node = ET.SubElement(
        root,
        f"{{{NS_CT}}}Default",
    )
    node.set("Extension", "svg")
    node.set("ContentType", "image/svg+xml")

    content[types_name] = xml_bytes(root)
    return True


# ============================================================
# 恢复 SVG
# ============================================================

def restore(input_docx, output_docx, manifest_path):
    """完整恢复流程：读入中间 DOCX → 按 Manifest 匹配 → 嵌入 SVG → 写出。

    流程要点：
      1. 校验输入与 Manifest（含 SHA-256 完整性检查）；
      2. 统计中间 DOCX 的图片引用，关系存在但媒体缺失则报错；
      3. 遍历各 word/*.xml 部件，把命中 Manifest 的 PNG 的 blip
         挂上 asvg:svgBlip 关系，SVG 以内容哈希命名写入 word/media/；
      4. 未命中任何 SVG 时按字节复制原文件（不重写 ZIP）；
      5. 重写 ZIP 时，已压缩格式的媒体（PNG 等）直接存储不再二次压缩，
         其余部件用压缩级别 1（详见 STORE_SUFFIXES 与写出段注释）；
      6. 写完后复查引用数量一致、本次修改/新增条目的 CRC 校验通过、
         SVG 均已嵌入，再原子替换输出。

    性能说明（对恢复速度影响最大的两点）：
      - 中间 DOCX 里的 PNG 本身已是压缩数据，zlib 再压一遍几乎无收益
        却要消耗大量时间，因此写出时按扩展名直接 ZIP_STORED；
      - 其余文本部件（XML/SVG）改用 zlib 级别 1，压缩率损失约 5-10%、
        速度提升数倍。
    """
    input_docx = Path(input_docx)
    output_docx = Path(output_docx)
    manifest_path = Path(manifest_path)

    if not input_docx.is_file():
        raise FileNotFoundError(input_docx)

    log(f"{Path(__file__).resolve()} 开始处理", tag="FILTER")
    log(f"中间 DOCX: {input_docx}")
    log(f"输出 DOCX: {output_docx}")
    log(f"Manifest: {manifest_path}")

    png_to_svg, manifest_svg_paths = load_manifest(manifest_path)

    with zipfile.ZipFile(input_docx, "r") as zin:
        infos = zin.infolist()
        archive_comment = zin.comment
        content = {
            info.filename: zin.read(info.filename)
            for info in infos
        }

    # 处理前审计：任何"有引用但媒体缺失"的部件都是 pandoc 输出的异常，
    # 直接报错而不是带病继续。
    original_image_refs, original_missing = audit_image_references(content)

    if original_missing:
        details = "\n".join(original_missing[:20])
        raise RuntimeError(
            "中间 DOCX 中存在图片关系，但对应图片文件缺失:\n"
            + details
        )

    log(f"中间 DOCX 图片引用: {original_image_refs}")

    if original_image_refs == 0:
        log_warning("中间 DOCX 中没有检测到内嵌图片。")

    svg_references = 0
    raster_references = 0
    # SVG 路径 → SHA-256：写出后的嵌入自检直接复用这里的哈希，
    # 避免再次读取全部 SVG 源文件（几十 MB）重复计算。
    restored_svg_hashes = {}
    # SVG 路径 → 文件内容：同一张 SVG 被多处引用时只读一次文件、
    # 只算一次哈希（读取 + 哈希各 50MB 级数据，去重收益明显）。
    svg_data_cache = {}
    # 本次修改/新增的 ZIP 条目名：写出后只对这些条目做 CRC 校验，
    # 未修改条目在读入时已全量解压校验过（pandoc 刚生成的产物）。
    changed_names = set()

    # 遍历每个 Word XML 部件：解析正文与关系文件，
    # 只给命中 Manifest 的 PNG 对应的 blip 挂 SVG 关系，其余图片不动。
    for part in list(content):
        if not is_word_xml_part(part):
            continue

        rels_name = relationship_part(part)

        if rels_name not in content:
            continue

        root = parse_xml(content[part], part)
        rel_root = parse_xml(content[rels_name], rels_name)

        relationships = {
            rel.get("Id"): rel
            for rel in rel_root
        }

        part_changed = False

        for blip in root.iter(f"{{{NS_A}}}blip"):
            png_rid = blip.get(f"{{{NS_R}}}embed")

            if not png_rid:
                continue

            rel = relationships.get(png_rid)

            if rel is None or rel.get("Type") != IMAGE_REL_TYPE:
                continue

            if rel.get("TargetMode") == "External":
                continue

            target = rel.get("Target")

            if not target:
                continue

            png_zip_path = resolve_target(part, target)
            png_data = content.get(png_zip_path)

            if png_data is None:
                continue

            # 按 PNG 内容哈希反查 Manifest：命中才说明该 PNG
            # 是本流程由 SVG 转换而来，需要恢复矢量图。
            svg_path = png_to_svg.get(sha256(png_data))

            # 只有 Manifest 中匹配到的 SVG 转换 PNG 才会被处理。
            # PNG、JPG、GIF 等其他图片保持原样。
            if svg_path is None:
                raster_references += 1
                continue

            svg_data = svg_data_cache.get(svg_path)

            if svg_data is None:
                svg_data = svg_path.read_bytes()
                svg_data_cache[svg_path] = svg_data

            svg_hash = sha256(svg_data)
            svg_zip_path = f"word/media/cached_{svg_hash}.svg"

            previous_data = content.get(svg_zip_path)

            if previous_data is not None and previous_data != svg_data:
                raise RuntimeError(
                    f"DOCX 内 SVG 缓存文件冲突: {svg_zip_path}"
                )

            content[svg_zip_path] = svg_data
            changed_names.add(svg_zip_path)

            changed = ensure_svg_blip(
                blip=blip,
                rel_root=rel_root,
                relationships=relationships,
                part=part,
                svg_zip_path=svg_zip_path,
            )

            part_changed = part_changed or changed
            svg_references += 1
            restored_svg_hashes[str(svg_path)] = svg_hash

        if part_changed:
            content[part] = xml_bytes(root)
            content[rels_name] = xml_bytes(rel_root)
            changed_names.add(part)
            changed_names.add(rels_name)

    log(f"SVG 图片引用已恢复: {svg_references}", tag="DONE")
    log(f"非 SVG 图片引用保持原样: {raster_references}", tag="DONE")

    unused_svg = manifest_svg_paths - set(restored_svg_hashes)

    if unused_svg:
        log_warning(
            f"Manifest 中有 {len(unused_svg)} 个 SVG 未在 DOCX 中匹配到 PNG。"
        )

    # 没有匹配到 SVG 时，直接按字节复制，不重写 DOCX。
    if svg_references == 0:
        log("没有匹配到 SVG；按字节复制 DOCX，图片不做处理。")
        copy_local_file(input_docx, output_docx)
        log(f"DOCX 已生成: {output_docx}", tag="DONE")
        return

    # 写盘前的最终审计：图片引用数量必须与处理前完全一致，
    # 防止多挂或漏挂关系导致文档损坏。
    if ensure_svg_content_type(content):
        changed_names.add("[Content_Types].xml")

    final_image_refs, final_missing = audit_image_references(content)

    if final_missing:
        details = "\n".join(final_missing[:20])
        raise RuntimeError(
            "输出 DOCX 中存在缺失的图片文件:\n" + details
        )

    if final_image_refs != original_image_refs:
        raise RuntimeError(
            "处理前后图片引用数量发生变化："
            f"{original_image_refs} → {final_image_refs}"
        )

    output_docx.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.NamedTemporaryFile(
        prefix=f".{output_docx.name}.",
        suffix=".tmp",
        dir=output_docx.parent,
        delete=False,
    ) as temp_file:
        temp_path = Path(temp_file.name)

    try:
        original_names = set()

        with zipfile.ZipFile(
            temp_path,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            # level 1 对文本（XML/SVG）压缩率仅比 6 低约 5-10%，速度快数倍；
            # 媒体（PNG 等）已按 STORE_SUFFIXES 直接存储，不经过压缩。
            compresslevel=1,
        ) as zout:
            zout.comment = archive_comment

            # 沿用原 ZIP 条目顺序与元数据（info），只替换被修改过的
            # 部件内容。已压缩格式的媒体（PNG/JPG 等，见 STORE_SUFFIXES）
            # 直接存储，避免 zlib 二次压缩白费时间。
            for info in infos:
                original_names.add(info.filename)

                if Path(info.filename).suffix.lower() in STORE_SUFFIXES:
                    zout.writestr(
                        info,
                        content[info.filename],
                        compress_type=zipfile.ZIP_STORED,
                    )
                else:
                    zout.writestr(info, content[info.filename])

            # 只将新增的 SVG 文件写入 DOCX。
            for name in sorted(set(content) - original_names):
                zout.writestr(
                    name,
                    content[name],
                    compress_type=zipfile.ZIP_DEFLATED,
                )

        # 写出后自检：只校验本次修改/新增的条目（未修改条目直接
        # 来自 pandoc 刚生成的中间 DOCX，可信任），并确认每个恢复的
        # SVG 都确实嵌入。zf.open 完整读取会触发 CRC 校验。
        with zipfile.ZipFile(temp_path, "r") as zf:
            for name in sorted(changed_names):
                with zf.open(name) as handle:
                    while handle.read(1 << 20):
                        pass

            names = set(zf.namelist())

            for svg_hash in restored_svg_hashes.values():
                embedded_path = f"word/media/cached_{svg_hash}.svg"

                if embedded_path not in names:
                    raise RuntimeError(
                        f"DOCX 缺少嵌入的 SVG: {embedded_path}"
                    )

        os.replace(temp_path, output_docx)

    finally:
        if temp_path.exists():
            temp_path.unlink()

    log(f"DOCX 已生成: {output_docx}", tag="DONE")


# ============================================================
# 主程序
# ============================================================

def main():
    """命令行入口：python restore_svg.py [--no-banner] 输入.docx 输出.docx manifest.json"""
    parser = argparse.ArgumentParser(
        description="仅恢复 SVG 图片；其他图片保持原样，不访问网络"
    )

    parser.add_argument(
        "input_docx",
        type=Path,
        help="Pandoc 生成的中间 DOCX",
    )
    parser.add_argument(
        "output_docx",
        type=Path,
        help="最终 DOCX",
    )
    parser.add_argument(
        "manifest",
        type=Path,
        help="SVG 缓存 manifest.json",
    )
    parser.add_argument(
        "--no-banner",
        action="store_true",
        help=argparse.SUPPRESS,
    )

    args = parser.parse_args()

    # --no-banner 供 pmw_md2word.sh 使用：外壳流程已经打印过编码行并自行
    # 管理分隔线，这里不再重复，保证两个入口的输出逐行一致。
    # 单独运行本脚本时（无此参数）仍打印编码依据与首尾分隔线。
    show_banner = not args.no_banner

    if show_banner:
        # 编码为自动判定时说明依据（经 make_word.py 调用时由后者打印，
        # 单独运行本脚本时在这里打印，避免重复）
        if _ENCODING_NOTE:
            log(
                _helper.format_option(
                    "-encoding", _OUTPUT_ENCODING, _ENCODING_NOTE
                ),
                tag="ENCODING",
            )

        separator()

    try:
        restore(
            input_docx=args.input_docx.resolve(),
            output_docx=args.output_docx.resolve(),
            manifest_path=args.manifest.resolve(),
        )
    except Exception as exc:
        log_error(str(exc))
        if show_banner:
            separator()
        sys.exit(1)

    if show_banner:
        separator()


if __name__ == "__main__":
    main()
