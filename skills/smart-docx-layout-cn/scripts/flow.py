"""Page-flow hints and grid-aware table handling, without rebuilding existing tables."""

import itertools
import math
import re
import unicodedata
from collections import Counter

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from layout import assigned, chain, node

NUM = re.compile(
    r"^(?:[¥￥$]?\s*[-+−]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?[%％]?|[—-])$"
)


def flow(doc, skip=(), roles=None, first_title=True):
    """Use native pagination constraints. Never insert or remove a page break."""
    labels = {p._p: (roles or {}).get(i, k) for i, p, k in assigned(doc, first_title)}
    blocks = list(doc.iter_inner_content())
    changes = Counter()
    paragraphs = {p._p: i for i, p in enumerate(doc.paragraphs, 1)}
    for i, p in enumerate(blocks):
        if not isinstance(p, Paragraph) or paragraphs[p._p] in skip:
            continue
        if p._p.xpath(
            './/w:br[@w:type="page"]|./w:pPr/w:sectPr|.//w:fldChar|.//w:ins|.//w:del'
        ):
            continue
        role = labels.get(p._p)
        fmt = p.paragraph_format
        nxt = blocks[i + 1] if i + 1 < len(blocks) else None
        next_role = labels.get(nxt._p) if isinstance(nxt, Paragraph) else None
        manual = isinstance(nxt, Paragraph) and (
            nxt.paragraph_format.page_break_before
            or nxt._p.xpath('./w:r[1]/w:br[@w:type="page"]')
        )
        if role in ("title", "h1", "h2", "h3", "h4", "h5"):
            fmt.keep_together = True
            fmt.keep_with_next = bool(nxt is not None and not manual)
            changes["headings"] += 1
        elif role == "sign" and next_role == "date" and not manual:
            fmt.keep_together = fmt.keep_with_next = True
            changes["signatures"] += 1
        elif role == "caption" or (
            isinstance(nxt, Table)
            and re.match(r"^表\s*[0-9一二三四五六七八九十]", p.text.strip())
        ):
            fmt.keep_together = True
            fmt.keep_with_next = isinstance(nxt, Table) or (
                isinstance(nxt, Paragraph)
                and bool(nxt._p.xpath(".//w:drawing"))
                and not manual
            )
            changes["captions"] += 1
        elif (
            p._p.xpath(".//w:drawing/wp:inline")
            and next_role == "caption"
            and not manual
        ):
            fmt.keep_with_next = True
            changes["figures"] += 1
        elif role == "body" and p.text.strip() and not p._p.xpath("./w:pPr/w:numPr"):
            fmt.widow_control = True
            if (
                not manual
                and len(p.text.strip()) <= 52
                and p.text.rstrip().endswith(("：", ":"))
                and nxt is not None
            ):
                fmt.keep_with_next = True
                changes["introductions"] += 1
    return dict(changes)


def table_sections(doc):
    sections = list(doc.sections)
    idx = 0
    for block in doc.iter_inner_content():
        if isinstance(block, Table):
            yield block, sections[idx] if idx < len(sections) else None
        elif block._p.xpath("./w:pPr/w:sectPr"):
            idx += 1


def box(sec):
    if sec is None or any(
        x is None
        for x in (
            sec.page_width,
            sec.left_margin,
            sec.right_margin,
            sec.page_height,
            sec.top_margin,
            sec.bottom_margin,
        )
    ):
        return 0, 0
    if sec._sectPr.xpath("./w:cols[number(@w:num)>1]"):
        return 0, 0
    return (
        round(
            (sec.page_width - sec.left_margin - sec.right_margin - (sec.gutter or 0))
            / 635
        ),
        round((sec.page_height - sec.top_margin - sec.bottom_margin) / 635),
    )


def units(s):
    return sum(1 if unicodedata.east_asian_width(c) in "WFA" else 0.56 for c in s)


def grid(t):
    """Map physical cells to their actual grid spans including vMerge continuations."""
    tbl = t._tbl
    if tbl.xpath(
        ".//w:tbl|.//w:hMerge|.//w:gridBefore|.//w:gridAfter|.//w:tblpPr|.//w:trPr/w:ins|.//w:trPr/w:del|.//w:tcPr/w:cellMerge|.//w:sdt|.//w:customXml"
    ):
        return None
    widths = [c.width.twips if c.width else 0 for c in t.columns]
    if not widths or min(widths) <= 0 or len(widths) > 128:
        return None
    rows = []
    previous = set()
    for tr in tbl.tr_lst:
        cells = []
        offset = 0
        open_merges = set()
        for tc in tr.tc_lst:
            span = tc.grid_span
            if span <= 0 or offset + span > len(widths):
                return None
            merge = tc.vMerge
            if merge == "continue" and (offset, span) not in previous:
                return None
            if merge:
                open_merges.add((offset, span))
            paras = [Paragraph(p, t) for p in tc.p_lst]
            value = "\n".join(p.text.strip() for p in paras)
            cells.append((tc, offset, span, paras, value))
            offset += span
        if offset != len(widths):
            return None
        previous = open_merges
        rows.append((tr, cells))
    return (widths, rows) if rows else None


def existing_headers(rows):
    count = 0
    for tr, _ in rows:
        if not tr.xpath(
            './w:trPr/w:tblHeader[not(@w:val="0" or @w:val="false" or @w:val="off")]'
        ):
            break
        count += 1
    return count


def center_check(t):
    """Count explicit centering in saved DOCX markup, excluding blank continuations."""
    checked = horizontal = vertical = 0
    for tr in t._tbl.tr_lst:
        for tc in tr.tc_lst:
            if tc.vMerge == "continue":
                continue
            paragraphs = [p for p in tc.p_lst if p.text.strip()]
            if not paragraphs:
                continue
            checked += 1
            if all(p.alignment == Align.CENTER for p in paragraphs):
                horizontal += 1
            if (
                tc.tcPr is not None
                and tc.tcPr.vAlign_val == WD_CELL_VERTICAL_ALIGNMENT.CENTER
            ):
                vertical += 1
    return {
        "table_centered": t.alignment == WD_TABLE_ALIGNMENT.CENTER,
        "text_cells": checked,
        "horizontal": horizontal,
        "vertical": vertical,
    }


def crowded_header(t):
    """Return the first inward-facing pair, including headers spanning several rows."""
    if not t._tbl.xpath("./w:tr[1]/w:trPr/w:tblHeader"):
        return None
    previous = {}
    for i, tr in enumerate(t._tbl.tr_lst, 1):
        if not existing_headers([(tr, None)]):
            break
        current = {}
        col = 0
        last = None
        for tc in tr.tc_lst:
            if tc.vMerge == "continue":
                align = previous.get(col)
            else:
                p = next(
                    (
                        p
                        for p in (Paragraph(el, t) for el in tc.p_lst)
                        if p.text.strip()
                    ),
                    None,
                )
                align = (
                    None
                    if p is None
                    else next(
                        (
                            s.paragraph_format.alignment
                            for s in [p, *chain(p.style)]
                            if s.paragraph_format.alignment is not None
                        ),
                        Align.LEFT,
                    )
                )
            if last == Align.RIGHT and align == Align.LEFT:
                return i, col
            current[col] = last = align
            col += tc.grid_span
        previous = current
    return None


def vertical_groups(rows, start):
    """Ranges joined by vertical spans, counting overlapping spans only once."""
    first = start
    for i in range(start + 1, len(rows) + 1):
        if i < len(rows) and any(cell[0].vMerge == "continue" for cell in rows[i][1]):
            continue
        if i > first + 1:
            yield first, i
        first = i


def manage_table(t, sec, cfg, requested=None, paint=None):
    info = grid(t)
    if not info:
        return {"skipped": True, "warnings": ["嵌套、浮动、修订或不规则表格保留原布局"]}
    widths, rows = info
    available, height = box(sec)
    warnings = []
    heads = requested if requested is not None else (existing_headers(rows) or 1)
    if heads > len(rows):
        raise ValueError("指定表头行数超过表格行数")
    if requested is None:
        while 0 < heads < min(len(rows), 8) and any(
            c[0].vMerge == "continue" for c in rows[heads][1]
        ):
            heads += 1
    if 0 < heads < len(rows) and any(c[0].vMerge == "continue" for c in rows[heads][1]):
        return {
            "skipped": True,
            "warnings": ["表头边界穿过纵向合并单元格，请调整表头行数"],
        }
    if heads == len(rows) and len(rows) > 1:
        return {
            "skipped": True,
            "warnings": ["表头覆盖整表，保留原布局，请确认数据起始行"],
        }
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for indent in t._tbl.xpath("./w:tblPr/w:tblInd"):
        indent.set(qn("w:w"), "0")
        indent.set(qn("w:type"), "dxa")
    for jc in t._tbl.xpath("./w:tr/w:trPr/w:jc"):
        jc.set(qn("w:val"), "center")
    data = [[] for _ in widths]
    for _, cells in rows[heads:]:
        for tc, col, span, _, text in cells:
            if span == 1 and text.strip():
                data[col].append(text.strip())
    numeric = {
        col
        for col, vals in enumerate(data)
        if vals
        and all(NUM.fullmatch(v) for v in vals)
        and any(re.search(r"\d", v) for v in vals)
    }
    total = sum(widths)
    shrink = available > 0 and total > available + 10
    if shrink:
        # Use cumulative rounding to make the final grid exactly the available width.
        edges = [
            round(available * sum(widths[:i]) / total) for i in range(len(widths) + 1)
        ]
        target = [b - a for a, b in itertools.pairwise(edges)]
        if min(target) < 360 or t._tbl.xpath(".//w:drawing|.//w:pict"):
            warnings.append("缩窄会影响图片或导致列过窄，保留原列宽")
            shrink = False
        else:
            widths = target
            for col, w in zip(t._tbl.tblGrid.gridCol_lst, widths):
                col.set(qn("w:w"), str(w))
            for w in t._tbl.xpath('./w:tblPr/w:tblW[@w:type="dxa"]'):
                w.set(qn("w:w"), str(available))
    if available <= 0:
        warnings.append("栏宽或节尺寸不确定，保留原列宽")
    tall = relaxed = merges = 0
    heights = []
    eligible = []
    for i, (tr, cells) in enumerate(rows):
        is_head = i < heads
        role = "head" if is_head else "cell"
        spec = cfg["roles"][role]
        trpr = tr.get_or_add_trPr()
        header = node(trpr, "tblHeader", val=int(is_head))
        trpr.insert_element_before(
            header, "w:tblCellSpacing", "w:jc", "w:hidden", "w:trPrChange"
        )
        largest = 0
        row_paras = []
        for tc, col, span, paras, text in cells:
            cell_width = sum(widths[col : col + span])
            if span > 1 or tc.vMerge == "restart":
                merges += 1
            if shrink:
                for w in tc.xpath('./w:tcPr/w:tcW[@w:type="dxa"]'):
                    w.set(qn("w:w"), str(cell_width))
            tc.get_or_add_tcPr().vAlign_val = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if is_head and paint:
                pr = tc.get_or_add_tcPr()
                shd = node(pr, "shd", fill=cfg["header_fill"])
                pr.insert_element_before(
                    shd,
                    "w:noWrap",
                    "w:tcMar",
                    "w:textDirection",
                    "w:tcFitText",
                    "w:vAlign",
                    "w:tcPrChange",
                )
            if tc.vMerge == "continue":
                continue
            cap = max(1, (cell_width / 20 - 12) / spec["pt"])
            lines = sum(
                max(1, math.ceil(units(line) / cap)) for line in text.split("\n")
            )
            linept = spec["line"] * (spec["pt"] * 1.3 if spec["multiple"] else 1)
            largest = max(
                largest, lines * linept + (spec["before"] + spec["after"]) * len(paras)
            )
            for p in paras:
                if paint and not paint(p, role):
                    continue
                if is_head:
                    p.paragraph_format.keep_with_next = i < len(rows) - 1
                # Header labels must not inherit alignment from the numbers below.
                if is_head or spec["align"] == "center":
                    p.alignment = Align.CENTER
                    p.paragraph_format.first_line_indent = 0
                    p.paragraph_format.left_indent = 0
                    p.paragraph_format.right_indent = 0
                row_paras.append(p)
        fixed = tr.xpath("./w:trPr/w:trHeight/@w:val")
        heights.append(max(largest, float(fixed[0]) / 20 if fixed else 0))
        eligible.append(row_paras)
        if tr.xpath(".//w:drawing|.//w:pict|.//w:object"):
            heights[-1] = math.inf
            continue
        large = bool(height and largest > height / 20 * 0.62)
        split = node(trpr, "cantSplit", val=int(not large))
        trpr.insert_element_before(
            split,
            "w:trHeight",
            "w:tblHeader",
            "w:tblCellSpacing",
            "w:jc",
            "w:hidden",
            "w:trPrChange",
        )
        if large:
            tall += 1
        for h in tr.xpath('./w:trPr/w:trHeight[@w:hRule="exact"]'):
            h.set(qn("w:hRule"), "atLeast")
            relaxed += 1
    grouped = 0
    for first, end in vertical_groups(rows, heads):
        if not height or sum(heights[first:end]) > 0.42 * height / 20:
            continue
        for group in eligible[first : end - 1]:
            for p in group:
                p.paragraph_format.keep_with_next = True
        grouped += 1
    if heads > 1:
        warnings.append("已启用多行表头，请核对续页表头与首条数据")
    if tall:
        warnings.append("长行已允许跨页，需检查实际断行")
    if t._tbl.xpath(".//w:vMerge"):
        warnings.append("含纵向合并，需复核跨页边界")
    return {
        "rows": len(rows),
        "columns": len(widths),
        "header_rows": heads,
        "kept_groups": grouped,
        "merged": merges,
        "shrunk": shrink,
        "splittable_rows": tall,
        "relaxed_heights": relaxed,
        "numeric_columns": sorted(i + 1 for i in numeric),
        "warnings": warnings,
    }
