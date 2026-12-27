"""Format in place in memory, copy every other package member byte-for-byte."""

import re
from collections import Counter
from zipfile import ZipFile, is_zipfile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.run import Run
from flow import box, center_check, crowded_header, flow, manage_table, table_sections
from layout import assigned, chain, page_layout, paragraph_style, typography
from lxml import etree as ET

MAIN = "word/document.xml"


def inspect_package(src):
    if src.suffix.lower() != ".docx" or not is_zipfile(src):
        raise ValueError("需要有效的 DOCX。旧版 DOC 或 WPS 请先另存为 DOCX。")
    with ZipFile(src) as z:
        members = z.namelist()
        if (
            len(members) > 5000
            or sum(item.file_size for item in z.infolist()) > 256 * 1024 * 1024
        ):
            raise ValueError("文档解压大小或部件数超限，请拆分后处理")
        if len(members) != len(set(members)):
            raise ValueError("文档内有重复部件")
        if any(
            n.lower().startswith("_xmlsignatures/")
            or n.lower().endswith("vbaproject.bin")
            for n in members
        ):
            raise ValueError("含数字签名或宏，请使用无签名、无宏的工作副本")
        if MAIN not in members:
            raise ValueError("缺少 DOCX 主文档")


def open_doc(src):
    inspect_package(src)
    return Document(src)


def content_signature(data):
    """Ignore only the formatting nodes changed by this tool, keep ordered XML events."""
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    for tag in ("gridCol", "tcW", "tblW"):
        for el in root.iter(qn("w:" + tag)):
            el.attrib.pop(qn("w:w"), None)
    for el in root.iter(qn("w:trHeight")):
        if el.get(qn("w:hRule")) in ("atLeast", "exact"):
            el.set(qn("w:hRule"), "atLeast")
    for prop, keys in [
        (
            "pPr",
            "ind spacing contextualSpacing snapToGrid jc keepNext keepLines widowControl outlineLvl",
        ),
        ("rPr", "rFonts sz szCs color spacing b"),
        ("tblPr", "jc tblInd"),
        ("tcPr", "shd vAlign"),
        ("trPr", "tblHeader cantSplit jc"),
        ("sectPr", "pgSz pgMar"),
    ]:
        allowed = {qn("w:" + k) for k in keys.split()}
        for obj in root.iter(qn("w:" + prop)):
            for child in list(obj):
                if child.tag in allowed:
                    obj.remove(child)
            if len(obj) == 0 and not obj.attrib and prop != "sectPr":
                obj.getparent().remove(obj)

    def sig(el):
        return (
            el.tag,
            sorted(el.attrib.items()),
            el.text if len(el) == 0 else None,
            tuple(sig(c) for c in el if isinstance(c.tag, str)),
        )

    return sig(root)


def compare(a, b):
    inspect_package(a)
    inspect_package(b)
    with ZipFile(a) as old, ZipFile(b) as new:
        if sorted(old.namelist()) != sorted(new.namelist()):
            raise ValueError("文档部件清单有变化")
        for n in old.namelist():
            if n == MAIN:
                if content_signature(old.read(n)) != content_signature(new.read(n)):
                    raise ValueError("正文、表格、域或其他受保护结构发生变化")
            elif old.read(n) != new.read(n):
                raise ValueError("非正文部件发生变化 " + n)
        return {"内容及结构核对": "通过", "其余部件逐字节一致": len(old.namelist()) - 1}


def protected(p):
    if p._p.xpath(
        ".//w:drawing|.//w:pict|.//w:object|.//w:fldChar|.//w:fldSimple|.//w:sdt|.//w:ins|.//w:del|.//m:oMath|.//w:moveFrom|.//w:moveTo"
    ):
        return True
    if any(
        s.element.xpath("./w:pPr/w:numPr")
        or re.match(r"^(TOC|目录|List|列表)", s.name, re.IGNORECASE)
        for s in chain(p.style)
    ):
        return True
    return bool(p._p.xpath("./w:pPr/w:numPr"))


def paint(p, role, r):
    paragraph_style(p, role, r)
    preserve_emphasis = role == "body" and len(p.runs) > 1
    for el in p._p.xpath("./w:r[w:t]"):
        if el.xpath("w:rPr/w:rStyle|w:rPr/w:vertAlign|w:rPr/w:vanish"):
            continue
        typography(Run(el, p), r, inline=preserve_emphasis)


def reformat(
    src,
    out,
    cfg,
    first_title=True,
    keep_page=False,
    tables=False,
    overrides=None,
    header_rows=None,
    smart=True,
):
    doc = open_doc(src)
    if doc.settings.element.xpath(
        './w:documentProtection[not(@w:enforcement="0" or @w:enforcement="false" or @w:enforcement="off")]'
    ):
        raise ValueError("原文件有限制编辑设置，请使用可编辑副本")
    counts = Counter()
    warnings = []
    if not keep_page and len(doc.sections) == 1:
        page_layout(doc.sections[0], cfg["page"])
    elif len(doc.sections) > 1:
        warnings.append("含多个节，已保留各节原页面尺寸及方向")
    overrides = dict(overrides or {})
    roles = {}
    skip = set()
    for idx, p, k in assigned(doc, first_title):
        k = overrides.pop(str(idx), k)
        if k == "skip" or protected(p):
            skip.add(idx)
            counts["保留原格式"] += 1
            continue
        roles[idx] = k
        paint(p, k, cfg["roles"][k])
        counts[k] += 1
    if overrides:
        raise ValueError("段落序号不存在或为空段 " + ",".join(overrides))
    hints = flow(doc, skip, roles, first_title) if smart else {}
    layouts = []

    def format_cell(p, role):
        if protected(p):
            return False
        if p.text.strip():
            paint(p, role, cfg["roles"][role])
            counts[role] += 1
        return True

    if tables or header_rows is not None:
        for no, (table, sec) in enumerate(table_sections(doc), 1):
            record = manage_table(table, sec, cfg, header_rows, format_cell)
            if record.get("shrunk"):
                counts["缩窄表格"] += 1
            warnings.extend(f"表{no} {msg}" for msg in record["warnings"])
            layouts.append(record)
    xml = ET.tostring(
        doc._element, encoding="UTF-8", standalone=True, xml_declaration=True
    )
    with ZipFile(src) as old, ZipFile(out, "w") as new:
        for item in old.infolist():
            new.writestr(item, xml if item.filename == MAIN else old.read(item))
    result = compare(src, out)
    result.update(
        {
            "已处理段落": dict(counts),
            "提示": warnings,
            "分页处理": hints,
            "表格处理": layouts,
        }
    )
    return result


def audit(doc, first_title=True):
    roles = Counter()
    warnings = []
    last = 0
    for idx, p, role in assigned(doc, first_title):
        roles[role] += 1
        if re.fullmatch("h[1-5]", role):
            level = int(role[1])
            if level > last + 1:
                warnings.append(f"第{idx}段疑似标题跳级")
            last = level
        if re.search(r"待填写|待补充|待确认|\{\{[^}]+\}\}", p.text):
            warnings.append(f"第{idx}段有待填项")
    root = doc._element
    if root.xpath(".//w:ins|.//w:del|.//w:moveFrom|.//w:moveTo"):
        warnings.append("有修订，已保留，请复核")
    if root.xpath('.//w:instrText[contains(.,"TOC")]'):
        warnings.append("有目录域，请在目标软件更新后复核")
    if root.xpath(".//w:txbxContent|.//w:sdt"):
        warnings.append("有文本框或内容控件，需单独检查")
    centering = []
    for n, (t, sec) in enumerate(table_sections(doc), 1):
        centering.append(center_check(t))
        pair = crowded_header(t)
        if pair:
            row, col = pair
            warnings.append(
                f"表{n}第{row}行第{col}列和第{col + 1}列表头均向分隔线对齐，文字可能过近"
            )
        available, _ = box(sec)
        if available > 0 and sum(
            (c.width or 0) for c in t.columns
        ) > available * 635 + Pt(1):
            warnings.append(f"表{n}列宽总和可能超出版心")
        if t._tbl.xpath(".//w:gridSpan|.//w:vMerge"):
            warnings.append(f"表{n}含合并单元格，请复核分栏与跨页效果")
    if len(doc.sections) == 1:
        available, _height = box(doc.sections[0])
        for n, img in enumerate(doc.inline_shapes, 1):
            if available > 0 and img.width > available * 635 + Pt(1):
                warnings.append(f"行内图{n}宽于版心")
    return {
        "段落": len(doc.paragraphs),
        "识别": dict(roles),
        "节": len(doc.sections),
        "表格": len(doc.tables),
        "表格居中": centering,
        "行内图片": len(doc.inline_shapes),
        "复核项": warnings,
        "检查范围": "DOCX 结构，未验证实际分页及字体替换",
    }
