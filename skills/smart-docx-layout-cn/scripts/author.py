"""Author editable DOCX with a small, explicit Markdown subset."""

import re

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from flow import flow, manage_table, units
from layout import NAMES, classify, node, page_layout, setup_styles, typography


def field(p, code, cache):
    def marker(kind):
        node(p.add_run()._r, "fldChar", fldCharType=kind)

    marker("begin")
    inst = OxmlElement("w:instrText")
    inst.set(qn("xml:space"), "preserve")
    inst.text = " " + code + " "
    p.add_run()._r.append(inst)
    marker("separate")
    p.add_run(cache)
    marker("end")


def merges(rows, heads):
    origins = {}
    groups = {}
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            key = (i, j)
            if value in ("[[left]]", "[[up]]"):
                link = (i, j - 1) if value == "[[left]]" else (i - 1, j)
                if link not in origins or (i == heads and value == "[[up]]"):
                    raise ValueError("合并标记越界或跨越表头边界")
                key = origins[link]
                row[j] = ""
            origins[i, j] = key
            groups.setdefault(key, []).append((i, j))
    for (i, j), group in groups.items():
        if len(group) == 1:
            continue
        end = max(a for a, b in group)
        right = max(b for a, b in group)
        if len(group) != (end - i + 1) * (right - j + 1):
            raise ValueError("单元格合并区域必须是矩形")
        yield (i, j), (end, right)


def table(doc, rows, width, cfg, heads, merge_cells):
    cols = len(rows[0])
    if any(len(row) != cols for row in rows):
        raise ValueError("表格各行列数应相同")
    if heads > len(rows) or (heads == len(rows) and heads > 1):
        raise ValueError("表头行数无效")
    spans = list(merges(rows, heads)) if merge_cells else []
    t = doc.add_table(rows=len(rows), cols=cols)
    t.autofit = False
    margins = node(t._tbl.tblPr, "tblCellMar")
    t._tbl.tblPr.insert_element_before(margins, "w:tblLook")
    for side in ("left", "right"):
        node(margins, side, w=120, type="dxa")
    borders = node(t._tbl.tblPr, "tblBorders")
    t._tbl.tblPr.insert_element_before(borders, "w:tblLayout", "w:tblLook")
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        node(borders, side, val="single", sz=4, color="CFDCE2")
    weights = [
        min(24, max(5, max(units(s) for s in col))) ** 0.68 for col in zip(*rows)
    ]
    sizes = [Mm(width * w / sum(weights)) for w in weights]
    for j, col in enumerate(t.columns):
        col.width = sizes[j]
    for i, row in enumerate(t.rows):
        for j, cell in enumerate(row.cells):
            cell.width = sizes[j]
            if i < heads or (i - heads) % 2 == 1:
                node(
                    cell._tc.get_or_add_tcPr(),
                    "shd",
                    fill=cfg["header_fill"] if i < heads else "F3F7F8",
                )
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.style = NAMES["head" if i < heads else "cell"]
            if rows[i][j]:
                p.add_run(rows[i][j])
    for first, last in spans:
        t.cell(*first).merge(t.cell(*last))
    return manage_table(t, doc.sections[0], cfg, heads)


def generate(
    src,
    cfg,
    title=None,
    first_title=True,
    pages=True,
    images=False,
    header_rows=None,
    merge_cells=False,
    smart=True,
    report=None,
):
    layouts = []
    doc = Document()
    doc.core_properties.author = ""
    doc.core_properties.comments = ""
    setup_styles(doc, cfg)
    sec = doc.sections[0]
    page = cfg["page"]
    page_layout(sec, page)
    width = page["width"] - page["left"] - page["right"]
    if pages:
        sec.footer_distance = Mm(15)
        p = sec.footer.paragraphs[0]
        p.alignment = Align.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        if cfg["base"] == "official":
            p.add_run("— ")
        field(p, "PAGE", "1")
        if cfg["base"] == "official":
            p.add_run(" —")
        for run in p.runs:
            typography(
                run,
                dict(cfg["roles"]["cell"], pt=14 if cfg["base"] == "official" else 10),
            )

    def para(text, role, rich=False):
        p = doc.add_paragraph(style=NAMES[role])
        if role == "title":
            doc.core_properties.title = text[:250]
        for frag in re.split(r"(\*\*[^*]+\*\*)", text) if rich else [text]:
            if rich and frag.startswith("**") and frag.endswith("**") and len(frag) > 4:
                p.add_run(frag[2:-2]).bold = True
            elif frag:
                p.add_run(frag)
        return p

    if title:
        para(title, "title")
    md = src.suffix.lower() == ".md"
    lines = src.read_text(encoding="utf-8-sig").splitlines()
    first = not title and first_title
    i = 0
    while i < len(lines):
        line = lines[i].strip() if md else lines[i]
        i += 1
        if not line.strip():
            continue
        if (
            md
            and line.startswith("|")
            and line.endswith("|")
            and i < len(lines)
            and re.fullmatch(r"\|(?:\s*:?-{3,}:?\s*\|)+", lines[i].strip())
        ):
            rows = [[x.strip() for x in line[1:-1].split("|")]]
            i += 1
            while i < len(lines) and re.fullmatch(r"\|.*\|", lines[i].strip()):
                rows.append([x.strip() for x in lines[i].strip()[1:-1].split("|")])
                i += 1
            layouts.append(
                table(
                    doc,
                    rows,
                    width,
                    cfg,
                    1 if header_rows is None else header_rows,
                    merge_cells,
                )
            )
            first = False
            continue
        if md and line == "[TOC]":
            p = doc.add_paragraph()
            field(p, r'TOC \o "1-5" \h \z \u', "请更新目录域")
            continue
        if md and line == "[PAGE]":
            doc.add_page_break()
            continue
        img = re.fullmatch(r"!\[(.*?)\]\((.+)\)", line) if md else None
        if img:
            if not images:
                raise ValueError("含本地图片，请核对文件后启用 --images")
            imgpath = (src.parent / img[2]).resolve()
            if not imgpath.is_relative_to(
                src.parent.resolve()
            ) or imgpath.suffix.lower() not in (".png", ".jpg", ".jpeg"):
                raise ValueError("只允许稿件目录内的 PNG 或 JPEG")
            p = doc.add_paragraph()
            p.alignment = Align.CENTER
            pf = p.paragraph_format
            pf.line_spacing = 1.0
            pf.first_line_indent = Pt(0)
            pf.keep_with_next = bool(img[1])
            shape = p.add_run().add_picture(str(imgpath))
            scale = min(
                1,
                Mm(width) / shape.width,
                Mm(page["height"] - page["top"] - page["bottom"] - 20) / shape.height,
            )
            shape.width, shape.height = (
                int(shape.width * scale),
                int(shape.height * scale),
            )
            if img[1]:
                para(img[1], "caption")
            first = False
            continue
        m = re.fullmatch(r"(#{1,6})\s+(.+)", line) if md else None
        if m:
            role = "title" if len(m[1]) == 1 else "h" + str(len(m[1]) - 1)
            line = m[2]
        elif md and line.startswith(("- ", "* ")):
            p = para(line[2:], "body", True)
            p.style = "List Bullet"
            p.paragraph_format.first_line_indent = Pt(-12)
            p.paragraph_format.left_indent = Pt(20)
            first = False
            continue
        elif md and line.startswith(("[署名]", "[日期]", "[正文]")):
            role = {"署名": "sign", "日期": "date", "正文": "body"}[line[1:3]]
            line = line[4:].lstrip()
        else:
            role = classify(line, first)
        para(line, role, md)
        first = False
    if not doc.paragraphs and not doc.tables:
        raise ValueError("稿件为空")
    hints = flow(doc, first_title=first_title) if smart else {}
    if report is not None:
        report.update(
            {
                "分页处理": hints,
                "表格处理": layouts,
                "提示": [
                    f"表{i} {w}"
                    for i, r in enumerate(layouts, 1)
                    for w in r["warnings"]
                ],
            }
        )
    return doc
