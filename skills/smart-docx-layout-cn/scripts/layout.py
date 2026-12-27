"""Chinese paragraph roles, native styles, and reusable, text-free profiles."""

import json
import re
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path

from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

PRESETS = ("office", "official", "business", "academic")
ALIGN = {
    "left": Align.LEFT,
    "center": Align.CENTER,
    "right": Align.RIGHT,
    "justify": Align.JUSTIFY,
}
NAMES = {
    "title": "Title",
    "body": "Normal",
    "caption": "Caption",
    "sign": "SD Sign",
    "date": "SD Date",
    "head": "SD Table Header",
    "cell": "SD Cell",
    **{f"h{i}": f"Heading {i}" for i in range(1, 6)},
}


def node(el, name, **attrs):
    t = el.find(qn("w:" + name))
    if t is None:
        t = OxmlElement("w:" + name)
        el.append(t)
    for k, v in attrs.items():
        t.set(qn("w:" + k), str(v))
    return t


def drop(el, *names):
    for name in names:
        for x in el.findall(qn("w:" + name)):
            el.remove(x)


def preset(name):
    gov, biz, acad = name == "official", name == "business", name == "academic"
    page = {
        "width": 210,
        "height": 297,
        "top": 25,
        "bottom": 24,
        "left": 26,
        "right": 26,
    }
    if gov:
        page.update(top=37, bottom=35, left=28, right=26)
    ink = "143853" if biz else "000000"
    accent = "006B69" if biz else ink
    base = 16 if gov else 12

    def spec(
        font,
        pt,
        bold=False,
        color="000000",
        align="left",
        before=0,
        after=0,
        indent=0,
        line=None,
    ):
        return {
            "font": font,
            "latin": "Arial" if biz else "Times New Roman",
            "pt": pt,
            "bold": bold,
            "color": color,
            "align": align,
            "before": before,
            "after": after,
            "indent": indent,
            "line": line or max(18, pt + 9),
            "multiple": False,
        }

    roles = {
        "body": spec(
            "仿宋" if gov else "宋体",
            base,
            False,
            "233744" if biz else "000000",
            "justify",
            0,
            0 if gov else 5,
            0 if biz else base * 2,
            29 if gov else 21,
        ),
        "title": spec(
            "宋体" if gov or acad else "微软雅黑",
            22 if not biz else 24,
            True,
            ink,
            "center" if not biz else "left",
            0,
            18,
            0,
            36,
        ),
        "caption": spec("宋体", 10.5, False, ink, "center", 4, 6),
        "head": spec(
            "微软雅黑" if biz else "黑体",
            10.5,
            True,
            "FFFFFF" if biz else ink,
            "center",
            3,
            3,
        ),
        "cell": spec("宋体", 10.5, False, ink, "center", 3, 3),
    }
    for i in range(1, 6):
        font = (
            ("黑体", "楷体", "仿宋", "仿宋", "仿宋")[i - 1]
            if gov
            else ("微软雅黑" if biz else "黑体")
        )
        roles[f"h{i}"] = spec(
            font,
            16 if gov else [16, 14, 13, 12, 12][i - 1],
            not gov,
            accent if i == 1 else ink,
            "left",
            0 if gov else 11,
            0 if gov else 5,
            32 if gov else 0,
            29 if gov else None,
        )
    for k in ["sign", "date"]:
        roles[k] = dict(
            roles["body"],
            align="right",
            indent=0,
            before=12 if k == "sign" else 0,
            after=0,
        )
    return {
        "version": 1,
        "base": name,
        "page": page,
        "roles": roles,
        "header_fill": "17435B" if biz else "E6EDF2",
    }


def profile(name):
    if name in PRESETS:
        return preset(name)
    data = json.loads(Path(name).read_text(encoding="utf-8-sig"))
    if data.get("version", 1) != 1 or data.get("base") not in PRESETS:
        raise ValueError("配置版本或 base 无效")
    result = preset(data["base"])
    if "samples" in data:
        result["samples"] = data["samples"]
    result["page"].update(data.get("page", {}))
    result["header_fill"] = data.get("header_fill", result["header_fill"])
    for k, values in data.get("roles", {}).items():
        if set(values) - set(result["roles"][k]):
            raise ValueError("未知格式参数 " + k)
        result["roles"][k].update(values)
    p = result["page"]
    if (
        min(p.values()) < 0
        or p["left"] + p["right"] >= p["width"]
        or p["top"] + p["bottom"] >= p["height"]
    ):
        raise ValueError("页面设置无效")
    for r in result["roles"].values():
        if r["align"] not in ALIGN or not 1 <= r["pt"] <= 500 or r["line"] <= 0:
            raise ValueError("字号、行距或对齐方式无效")
    return result


def page_layout(sec, settings):
    sec.orientation = (
        WD_ORIENT.LANDSCAPE
        if settings["width"] > settings["height"]
        else WD_ORIENT.PORTRAIT
    )
    sec.page_width, sec.page_height = Mm(settings["width"]), Mm(settings["height"])
    for side in ("left", "top", "right", "bottom"):
        setattr(sec, side + "_margin", Mm(settings[side]))


def classify(text, first=False, name=""):
    s = text.strip()
    name = name.lower().replace(" ", "")
    if name in ("title", "标题", "sdtitle"):
        return "title"
    m = re.fullmatch(r"(?:heading|标题|sdh)([1-5])", name)
    if m:
        return "h" + m[1]
    if name in ("caption", "题注", "sdcaption"):
        return "caption"
    if name in ("sdsign", "sddate", "sdbody"):
        return name[2:]
    if re.fullmatch(r"[〇零一二三四五六七八九\d]{4}年.{1,3}月.{1,3}日", s):
        return "date"
    if len(s) <= 60 and not re.search("[。！？；]$", s):
        if re.match(r"^(图|表)\s*\d+([.－\-]\d+)*\s+", s):
            return "caption"
        for i, pat in enumerate(
            [
                r"^(第[一二三四五六七八九十百零\d]+章|[一二三四五六七八九十百零]+、)",
                r"^(第[一二三四五六七八九十百零\d]+节|[（(][一二三四五六七八九十百零]+[)）])",
                r"^\d+[、.．](?!\d)",
                r"^[（(]\d+[）)]",
                r"^[①-⑳]",
            ],
            1,
        ):
            if re.match(pat, s):
                return f"h{i}"
        m = re.match(r"^(\d+(?:\.\d+){1,4})\s+", s)
        if m:
            return "h" + str(m[1].count(".") + 1)
        if first and len(s) <= 42 and not re.search("[，,：:、；;。！？.!?]", s):
            return "title"
    return "body"


def chain(style):
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style
        style = style.base_style


def assigned(doc, first_title=True):
    paras = doc.paragraphs
    first = True
    for idx, p in enumerate(paras, 1):
        if not p.text.strip():
            continue
        name = p.style.name if p.style else ""
        role = classify(p.text, first and first_title, name)
        lvl = p._p.xpath("./w:pPr/w:outlineLvl/@w:val")
        if lvl and lvl[0] in ("0", "1", "2", "3", "4"):
            role = "h" + str(int(lvl[0]) + 1)
        if (
            role == "body"
            and idx < len(paras)
            and len(p.text.strip()) <= 32
            and classify(paras[idx].text) == "date"
        ):
            role = "sign"
        first = False
        yield idx, p, role


def sample(p):
    """Prefer a long run to isolated emphasis. Resolve explicit, inherited properties."""
    vals = {}
    run = max(p.runs, key=lambda r: len(r.text.strip()), default=None)
    sources = ([run, *chain(run.style)] if run else []) + list(chain(p.style))
    for src in sources:
        font = src.font
        fonts = src._element.find(qn("w:rPr") + "/" + qn("w:rFonts"))
        if fonts is not None and fonts.get(qn("w:eastAsia")):
            vals.setdefault("font", fonts.get(qn("w:eastAsia")))
        if font.name:
            vals.setdefault("latin", font.name)
        if font.size:
            vals.setdefault("pt", font.size.pt)
        if font.bold is not None:
            vals.setdefault("bold", font.bold)
        if font.color.rgb is not None:
            vals.setdefault("color", str(font.color.rgb))
    for src in [p, *chain(p.style)]:
        pf = src.paragraph_format
        for dest, key in [
            ("indent", "first_line_indent"),
            ("before", "space_before"),
            ("after", "space_after"),
        ]:
            v = getattr(pf, key)
            if v is not None:
                vals.setdefault(dest, v.pt)
        if pf.alignment in ALIGN.values():
            vals.setdefault(
                "align", next(k for k, v in ALIGN.items() if v == pf.alignment)
            )
        v = pf.line_spacing
        if v is not None and v > 0 and "line" not in vals:
            vals.update(
                multiple=isinstance(v, float), line=v if isinstance(v, float) else v.pt
            )
    return vals


def learn(doc, base, first_title=True):
    cfg = deepcopy(base)
    sec = doc.sections[0]
    for k in cfg["page"]:
        v = getattr(sec, "page_" + k if k in ("width", "height") else k + "_margin")
        if v is not None:
            cfg["page"][k] = round(v.mm, 2)
    samples = defaultdict(list)
    for _, p, k in assigned(doc, first_title):
        samples[k].append(sample(p))
    if doc.tables:
        table = doc.tables[0]
        for i, row in enumerate(table.rows[:12]):
            for cell in row.cells:
                if cell.text.strip():
                    samples["cell" if i else "head"].append(sample(cell.paragraphs[0]))
        if table.rows and table.rows[0].cells:
            tc = table.rows[0].cells[0]._tc
            fill = tc.xpath("./w:tcPr/w:shd/@w:fill")
            if fill and re.fullmatch("[A-Fa-f0-9]{6}", fill[0]):
                cfg["header_fill"] = fill[0]
    for k, rows in samples.items():
        for field in cfg["roles"][k]:
            found = Counter(row[field] for row in rows if field in row)
            if found:
                cfg["roles"][k][field] = found.most_common(1)[0][0]
    cfg["samples"] = {k: len(rows) for k, rows in samples.items()}
    return cfg


def typography(obj, r, inline=False):
    pr = obj._element.get_or_add_rPr()
    drop(pr, "rFonts", "sz", "szCs", "color", "spacing")
    f = obj.font
    f.name = r["latin"]
    pr.rFonts.set(qn("w:eastAsia"), r["font"])
    f.size = Pt(r["pt"])
    f.color.rgb = RGBColor.from_string(r["color"])
    if not inline or r["bold"]:
        f.bold = r["bold"]


def paragraph_style(obj, role, r):
    props = obj._element.get_or_add_pPr()
    drop(props, "ind", "spacing", "contextualSpacing", "snapToGrid")
    fmt = obj.paragraph_format
    fmt.alignment = ALIGN[r["align"]]
    fmt.first_line_indent = Pt(r["indent"])
    fmt.space_before, fmt.space_after = Pt(r["before"]), Pt(r["after"])
    fmt.line_spacing = float(r["line"]) if r["multiple"] else Pt(r["line"])
    heading = role in ("h1", "h2", "h3", "h4", "h5")
    fmt.keep_with_next = heading or role in ("title", "sign", "head")
    fmt.keep_together = heading or role == "title"
    fmt.widow_control = True
    if heading:
        lvl = node(props, "outlineLvl", val=int(role[1]) - 1)
        props.insert_element_before(
            lvl, "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange"
        )
    grid = OxmlElement("w:snapToGrid")
    grid.set(qn("w:val"), "0")
    props.insert_element_before(
        grid, "w:spacing", "w:ind", "w:jc", "w:outlineLvl", "w:sectPr"
    )


def setup_styles(doc, cfg):
    for k, name in NAMES.items():
        style = (
            doc.styles[name]
            if name in doc.styles
            else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        )
        if k != "body":
            style.base_style = doc.styles["Normal"]
        props = style.element.get_or_add_pPr()
        drop(props, "pBdr")
        style.font.italic = False
        paragraph_style(style, k, cfg["roles"][k])
        typography(style, cfg["roles"][k])
