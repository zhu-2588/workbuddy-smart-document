"""Optional visual QA. Each PDFium run uses its own process, including under MCP."""

import itertools
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from flow import existing_headers, grid, vertical_groups
from layout import assigned
from protect import open_doc

MAX_PAGES = 100
MAX_PDF = 64 * 1024 * 1024


def unavailable(code):
    return {"state": "unavailable", "reason": code, "pages_checked": 0}


def renderer():
    configured = os.environ.get("SMART_DOCUMENT_SOFFICE")
    if configured:
        binary = Path(configured)
        return binary if binary.is_absolute() and binary.is_file() else None
    for folder in os.get_exec_path():
        if not Path(folder).is_absolute():
            continue
        for name in (
            ("soffice.com", "soffice.exe")
            if os.name == "nt"
            else ("soffice", "libreoffice")
        ):
            path = Path(folder) / name
            if path.is_file() and os.access(path, os.X_OK):
                return path
    return None


def may_render(doc):
    from lxml import etree as ET

    for part in doc.part.package.parts:
        if any(
            r.is_external and not r.reltype.endswith("/hyperlink")
            for r in part.rels.values()
        ):
            return False
        if part.partname.startswith(("/word/embeddings/", "/word/activeX/")):
            return False
        if not part.partname.endswith(".xml"):
            continue
        el = ET.fromstring(
            part.blob, ET.XMLParser(no_network=True, resolve_entities=False)
        )
        if el.xpath(
            '//*[local-name()="altChunk" or local-name()="object" or local-name()="OLEObject"]'
        ):
            return False
        instructions = "".join(
            el.xpath(
                '//*[local-name()="instrText"]/text()|//*[local-name()="fldSimple"]/@*[local-name()="instr"]'
            )
        )
        if re.search(
            r"DDE|INCLUDETEXT|INCLUDEPICTURE|DATABASE|LINK\s+Excel",
            instructions,
            re.IGNORECASE,
        ):
            return False
    return True


def convert(doc, src, work):
    exe = renderer()
    if not exe:
        return "NO_RENDERER"
    if not may_render(doc):
        return "EXTERNAL_CONTENT"
    shutil.copyfile(src, work / "input.docx")
    profile = work / "profile"
    (profile / "user").mkdir(parents=True)
    (profile / "user/registrymodifications.xcu").write_text(
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry">'
        '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
        '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>'
        "</oor:items>",
        encoding="utf8",
    )
    cmd = [
        str(exe),
        "-env:UserInstallation=" + profile.as_uri(),
        "--headless",
        "--norestore",
        "--nodefault",
        "--nofirststartwizard",
        "--convert-to",
        "pdf:writer_pdf_Export",
        "--outdir",
        str(work),
        str(work / "input.docx"),
    ]
    try:
        run = subprocess.run(
            cmd,
            env={**os.environ, "SAL_DISABLESKIA": "1"},
            cwd=work,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
            timeout=95,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except OSError:
        return "RENDER_FAILED"
    if run.returncode or not (work / "input.pdf").is_file():
        return "RENDER_FAILED"
    return None


def normalize(s):
    return re.sub(r"\s+", "", s).casefold()


def table_marks(doc):
    """Locate continuation headers and merged groups by distinctive row labels."""
    result = []
    remaining = 1000
    for number, t in enumerate(doc.tables, 1):
        if remaining <= 0:
            break
        info = grid(t)
        if not info:
            continue
        _, rows = info
        heads = existing_headers(rows)
        header = [
            normalize(v)[:32]
            for _, cells in rows[:heads]
            for *_, v in cells
            if v.strip()
        ]
        labels = []
        for _, cells in rows[heads : heads + remaining]:
            vals = [
                normalize(v)[:32]
                for tc, _, _, _, v in cells
                if not tc.vMerge and v.strip()
            ]
            labels.append(
                next((v for v in vals if len(v) >= 3 and not v.isdigit()), "")
            )
        remaining -= len(labels) + 1
        groups = [
            (a - heads, b - heads)
            for a, b in vertical_groups(rows, heads)
            if b - heads <= len(labels)
        ]
        result.append(
            {
                "number": number,
                "header": header[:24],
                "labels": labels,
                "groups": groups,
                "heads": heads,
            }
        )
    return result


def inspect_pages(src, pdf=None, previews=None):
    doc = open_doc(src)
    if previews and previews.exists():
        raise FileExistsError("预览目录已存在")
    if pdf and (not pdf.is_file() or pdf.suffix.lower() != ".pdf"):
        return unavailable("INVALID_PDF")
    try:
        with tempfile.TemporaryDirectory(prefix="sd-visual-") as name:
            work = Path(name).resolve()
            if pdf is None:
                error = convert(doc, src, work)
                if error:
                    return unavailable(error)
            elif pdf.stat().st_size <= MAX_PDF:
                shutil.copyfile(pdf, work / "input.pdf")
            else:
                return unavailable("PDF_LIMIT")
            if (work / "input.pdf").stat().st_size > MAX_PDF:
                return unavailable("PDF_LIMIT")
            refs = [
                (i, k, normalize(p.text)[:48])
                for i, p, k in assigned(doc)
                if p.text.strip()
            ]
            if not refs:
                refs = [
                    (0, "cell", normalize(t)[:48])
                    for t in doc._element.xpath(".//w:tc//w:t/text()")
                    if t.strip()
                ][:250]
            plan = {
                "refs": refs[:10000],
                "tables": table_marks(doc),
                "external": bool(pdf),
                "previews": bool(previews),
            }
            (work / "plan.json").write_text(json.dumps(plan), encoding="utf8")
            proc = subprocess.run(
                [sys.executable, "-B", str(Path(__file__).resolve()), str(work)],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=120,
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            if proc.returncode or not (work / "result.json").is_file():
                return unavailable("PDF_FAILED")
            result = json.loads((work / "result.json").read_text(encoding="utf8"))
            result["renderer"] = "supplied_pdf" if pdf else "LibreOffice"
            if previews and result["state"] != "unavailable":
                previews.mkdir(parents=True, exist_ok=False)
                for img in sorted(work.glob("page-*.png")):
                    with (
                        (previews / img.name).open("xb") as f,
                        img.open("rb") as source,
                    ):
                        shutil.copyfileobj(source, f)
                result["previews"] = str(previews.resolve())
            return result
    except subprocess.TimeoutExpired:
        return unavailable("TIMEOUT")


def scan(work):
    try:
        import pypdfium2 as pdfium
        from PIL import ImageOps
    except ImportError:
        return unavailable("MISSING_VISUAL_DEPS")
    plan = json.loads((work / "plan.json").read_text(encoding="utf8"))
    issues = []
    pages = []
    texts = []

    def flag(code, num, detail, **meta):
        if len(issues) < 150:
            issues.append({"page": num, "code": code, "message": detail, **meta})

    with pdfium.PdfDocument(work / "input.pdf") as pdf:
        if not 0 < len(pdf) <= MAX_PAGES:
            return unavailable("PAGE_LIMIT")
        for idx in range(len(pdf)):
            page = pdf[idx]
            w, h = page.get_size()
            if not (30 <= w <= 3600 and 30 <= h <= 3600):
                return unavailable("PAGE_SIZE")
            tp = page.get_textpage()
            if tp.count_chars() > 50000:
                return unavailable("TEXT_LIMIT")
            text = normalize(tp.get_text_bounded())
            texts.append(text)
            tp.close()
            bmp = page.render(scale=min(1.5, 1700 / max(w, h)))
            img = bmp.to_pil().convert("RGB")
            bmp.close()
            page.close()
            n = idx + 1
            if plan["previews"]:
                img.save(work / f"page-{n:03}.png", optimize=False)
            mask = ImageOps.grayscale(img).point(lambda p: 255 if p < 200 else 0)
            width, height = mask.size
            bounds = mask.getbbox()
            top = int(height * 0.08)
            bottom = int(height * 0.91)
            body = mask.crop((0, top, width, bottom)).getbbox()
            info = {
                "page": n,
                "size_pt": [round(w), round(h)],
                "text_chars": len(text),
                "ink_bounds_pct": [
                    round(100 * x / v, 1)
                    for x, v in zip(bounds, (width, height, width, height))
                ]
                if bounds
                else None,
            }
            if not body and (
                not text
                or re.fullmatch("[0-9一二三四五六七八九十共第页—–-]{1,14}", text)
            ):
                flag("BLANK_PAGE", n, "页面无正文墨迹或仅含页码，请检查空白页")
            elif not body:
                flag("EMPTY_BODY", n, "正文区域无明显内容，请核对页眉页脚")
            elif body[3] - body[1] < height * 0.12 and len(text) < 160:
                flag(
                    "SPARSE_PAGE", n, "正文垂直跨度不足页面的 12%，请检查孤行或单独落款"
                )
            if (
                bounds
                and min(bounds[0], bounds[1], width - bounds[2], height - bounds[3])
                <= 2
            ):
                flag("EDGE_INK", n, "墨迹触及纸边，可能裁切或为出血设计")
            if "\ufffd" in text or "\u25a1" in text:
                flag("GLYPH", n, "出现替代字符或空心方框，请检查字体或复选框")
            if not text and body:
                flag("NO_TEXT_LAYER", n, "缺少可提取文字，无法核对标题和落款")
            pages.append(info)
    combined = "".join(texts)
    refs = plan["refs"]
    samples = [s for _, _, s in refs if len(s) >= 3] or [s for _, _, s in refs if s]
    samples.extend(v for t in plan["tables"] for v in t["labels"] if v)
    samples = samples[:: max(1, len(samples) // 60)][:80]
    matched = sum(s in combined for s in samples)
    if plan["external"] and (not samples or matched < len(samples) * 0.6):
        return unavailable("PDF_MISMATCH")
    if samples and matched < len(samples) * 0.9:
        flag("TEXT_COVERAGE", 1, "部分稿件片段未能定位，请核对 PDF 版本、字体和分页")
    tables = []
    for t in plan["tables"]:
        located = []
        for v in t["labels"]:
            hits = [j for j, text in enumerate(texts, 1) if v and v in text]
            located.append(hits[0] if len(hits) == 1 else 0)
        present = sorted(set(located) - {0})
        header_pages = []
        for j in present:
            if t["header"] and all(token in texts[j - 1] for token in t["header"]):
                header_pages.append(j)
            elif j != present[0] and t["header"]:
                flag(
                    "HEADER_NOT_FOUND",
                    j,
                    "续页未完整定位表头文字，请复核",
                    table=t["number"],
                )
        for a, b in t["groups"]:
            spans = sorted(set(located[a:b]) - {0})
            if len(spans) > 1:
                start = a
                while start > 0 and located[start - 1] == spans[0]:
                    start -= 1
                flag(
                    "MERGED_GROUP_SPLIT",
                    spans[0],
                    "纵向合并的行组跨页，请复核续页标签",
                    table=t["number"],
                    row=a + t["heads"] + 1,
                    previous_rows=a - start,
                    split_rows=located[a:b].count(spans[0]),
                )
        tables.append(
            {
                "table": t["number"],
                "located_pages": present,
                "header_pages": header_pages,
                "located_rows": sum(bool(x) for x in located),
            }
        )
    for (i, role, s), (_, following, next_text) in itertools.pairwise(refs):
        if (
            role not in ("title", "h1", "h2", "h3", "h4", "h5", "sign", "caption")
            or not s
            or not next_text
        ):
            continue
        if role == "sign" and following != "date":
            continue
        loc = [j for j, t in enumerate(texts) if s in t]
        if len(loc) != 1:
            continue
        j = loc[0]
        if j + 1 >= len(texts):
            continue
        tail = texts[j].rsplit(s, 1)[-1]
        if len(tail) > 12 or next_text[:10] not in texts[j + 1]:
            continue
        if role == "sign":
            flag("SPLIT_SIGNATURE", j + 1, "署名与日期可能分离", paragraph=i)
        elif role != "caption":
            flag("ORPHAN_HEADING", j + 1, "标题与后文可能分离", paragraph=i)
    return {
        "state": "review" if issues else "clear",
        "pages_checked": len(pages),
        "pages": pages,
        "tables": tables,
        "issues": issues,
        "sample_matches": matched,
        "sample_count": len(samples),
        "issue_limit_reached": len(issues) >= 150,
    }


def balance(path):
    """One bounded reflow trial. Commit only when a second render is better."""
    from zipfile import ZipFile

    from docx.shared import Pt
    from layout import chain
    from lxml import etree as ET
    from protect import MAIN, compare, protected

    before = inspect_pages(path)
    summary = {
        "applied": False,
        "state": before["state"],
        "pages": before["pages_checked"],
    }
    if before["state"] == "unavailable":
        summary["reason"] = before["reason"]
        return summary
    summary["issues_before"] = summary["issues_after"] = len(before["issues"])
    doc = open_doc(path)
    trials = []
    seen = set()
    for issue in before["issues"]:
        if issue["code"] != "MERGED_GROUP_SPLIT":
            continue
        count = issue["previous_rows"]
        n = issue["table"]
        if count < 5 or n in seen:
            continue
        seen.add(n)
        _, rows = grid(doc.tables[n - 1])
        end = issue["row"] - 1
        extra = min(6, round(26 * (issue["split_rows"] + 0.5) / count, 1))
        for _, cells in rows[end - count : end]:
            for tc, _, _, paras, _ in cells:
                if tc.vMerge == "continue":
                    continue
                for p in paras:
                    if not p.text.strip() or protected(p):
                        continue
                    for key in ("space_before", "space_after"):
                        inherited = next(
                            (
                                getattr(x.paragraph_format, key)
                                for x in [p, *chain(p.style)]
                                if getattr(x.paragraph_format, key) is not None
                            ),
                            Pt(0),
                        )
                        setattr(p.paragraph_format, key, Pt(inherited.pt + extra / 2))
        trials.append({"table": n, "rows": count, "added_spacing_pt": extra})
    if not trials:
        return summary
    candidate = path.with_name("candidate.docx")
    xml = ET.tostring(
        doc._element, encoding="utf-8", xml_declaration=True, standalone=True
    )
    with ZipFile(path) as old, ZipFile(candidate, "x") as new:
        for file in old.infolist():
            new.writestr(file, xml if file.filename == MAIN else old.read(file))
    compare(path, candidate)
    after = inspect_pages(candidate)

    def signatures(report):
        return {
            (x["code"], x.get("table"), x.get("row"), x.get("paragraph"), x["page"])
            for x in report["issues"]
        }

    if (
        after["state"] != "unavailable"
        and after["pages_checked"] <= before["pages_checked"]
        and after["sample_matches"] >= before["sample_matches"]
        and [t["located_rows"] for t in after["tables"]]
        == [t["located_rows"] for t in before["tables"]]
        and len(after["issues"]) < len(before["issues"])
        and signatures(after) < signatures(before)
        and not before["issue_limit_reached"]
        and not after["issue_limit_reached"]
    ):
        candidate.replace(path)
        summary.update(
            applied=True,
            state=after["state"],
            pages=after["pages_checked"],
            issues_after=len(after["issues"]),
            changes=trials,
        )
    else:
        summary["reason"] = "NO_VERIFIED_IMPROVEMENT"
    return summary


if __name__ == "__main__":
    base = Path(sys.argv[1])
    result = scan(base)
    with (base / "result.json").open("x", encoding="utf8") as out:
        json.dump(result, out)
