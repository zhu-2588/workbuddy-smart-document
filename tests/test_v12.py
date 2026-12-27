"""V1.2 integration tests. ReportLab is only used to produce controlled PDF fixtures."""

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.enum.table import (
    WD_CELL_VERTICAL_ALIGNMENT,
    WD_ROW_HEIGHT_RULE,
    WD_TABLE_ALIGNMENT,
)
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.shared import Mm, Pt
from reportlab.pdfgen.canvas import Canvas

SCRIPTS = (
    Path(
        os.environ.get(
            "SMARTDOC_TEST_PACKAGE",
            Path(__file__).resolve().parents[1] / "skills" / "smart-docx-layout-cn",
        )
    )
    / "scripts"
)
sys.path.insert(0, str(SCRIPTS.resolve()))
from agent import execute
from protect import compare
from visual import inspect_pages

DRAFT = """# 盘点汇总
## 一、图书
表1 盘点清单
| 书区 | 数量 | [[left]] |
| --- | --- | --- |
| [[up]] | 期初 | 期末 |
| 文学 | 24 | 36 |
| [[up]] | 55 | 76 |
[署名] 综合组
[日期] 2026年4月21日"""


class Version12(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.src = self.root / "input.docx"
        self.out = self.root / "output.docx"

    def send(self, action, **params):
        return execute(self.root, action, params)

    def test_adjacent_headers(self):
        draft = "# 盘点\n| 数量 | [[left]] | 跟进事项 |\n| --- | --- | --- |\n| 在架 | 已借 | [[up]] |\n| 68 | 6 | 核对 |"
        self.send(
            "create",
            content=draft,
            header_rows=2,
            merge_cells=True,
            output=self.src.name,
        )
        doc = Document(self.src)
        t = doc.tables[0]

        def verify(table):
            self.assertEqual(table.alignment, WD_TABLE_ALIGNMENT.CENTER)
            for row in table.rows:
                for cell in row.cells:
                    self.assertEqual(
                        cell.vertical_alignment, WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    )
                    self.assertEqual(cell.paragraphs[0].alignment, Align.CENTER)

        verify(t)
        self.assertEqual(doc.sections[0].left_margin, doc.sections[0].right_margin)
        t.cell(2, 0).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        t.cell(2, 1).paragraphs[0].alignment = Align.RIGHT
        t.cell(2, 2).paragraphs[0].alignment = Align.LEFT
        t.cell(2, 2).paragraphs[0].paragraph_format.left_indent = Pt(12)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.cell(1, 1).paragraphs[0].alignment = Align.RIGHT
        t.cell(0, 2).paragraphs[0].alignment = Align.LEFT
        t.cell(0, 2).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        doc.save(self.src)
        self.assertIn(
            "分隔线", str(self.send("check", source=self.src.name)["warnings"])
        )
        result = self.send(
            "format", source=self.src.name, output=self.out.name, tables=True
        )
        self.assertTrue(result["content_verified"])
        self.assertNotIn("分隔线", str(result["warnings"]))
        self.assertEqual(
            result["table_centering"],
            [{"table_centered": True, "text_cells": 7, "horizontal": 7, "vertical": 7}],
        )
        fixed = Document(self.out).tables[0]
        verify(fixed)
        self.assertEqual(fixed.cell(2, 2).paragraphs[0].paragraph_format.left_indent, 0)

    def test_cell_alignment_override(self):
        profile = self.root / "left.json"
        profile.write_text(
            '{"base":"business","roles":{"cell":{"align":"left"}}}', encoding="utf8"
        )
        self.send(
            "create",
            content=DRAFT,
            merge_cells=True,
            header_rows=2,
            output=self.src.name,
            profile=profile.name,
        )
        t = Document(self.src).tables[0]
        self.assertEqual(t.cell(1, 1).paragraphs[0].alignment, Align.CENTER)
        para = t.cell(2, 1).paragraphs[0]
        self.assertIsNone(para.alignment)
        self.assertEqual(para.style.paragraph_format.alignment, Align.LEFT)

    def test_header_merge_and_width(self):
        result = self.send(
            "create",
            content=DRAFT,
            header_rows=2,
            merge_cells=True,
            output=self.src.name,
        )
        self.assertEqual(
            result["pagination"], {"headings": 2, "captions": 1, "signatures": 1}
        )
        doc = Document(self.src)
        self.assertTrue(doc.paragraphs[2].paragraph_format.keep_with_next)
        self.assertTrue(doc.paragraphs[-2].paragraph_format.keep_with_next)
        t = doc.tables[0]
        self.assertEqual(t.cell(0, 1).text, "数量")
        self.assertEqual(t.cell(1, 0).text, "书区")
        t.rows[2].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        t.rows[2].height = Pt(9)
        for col in t.columns:
            col.width = Mm(80)
        doc.save(self.src)
        result = self.send(
            "format", source=self.src.name, output=self.out.name, tables=True
        )
        self.assertTrue(result["content_verified"])
        record = result["table_layouts"][0]
        self.assertEqual(record["header_rows"], 2)
        self.assertEqual(record["numeric_columns"], [2, 3])
        self.assertEqual(record["relaxed_heights"], 1)
        doc = Document(self.out)
        table = doc.tables[0]
        self.assertTrue(record["shrunk"])
        self.assertEqual(
            table.cell(0, 1).width, sum(c.width for c in list(table.columns)[1:])
        )
        self.assertEqual(table.rows[2].height_rule, WD_ROW_HEIGHT_RULE.AT_LEAST)
        self.assertEqual(len(table._tbl.xpath('.//w:tblHeader[@w:val="1"]')), 2)
        table.cell(0, 1)._tc.grid_span = 1
        doc.save(self.out)
        with self.assertRaises(ValueError):
            compare(self.src, self.out)

    def test_wrong_boundary_and_invalid_merge(self):
        bad = self.send(
            "create",
            content=DRAFT,
            merge_cells=True,
            header_rows=1,
            output=self.src.name,
        )
        self.assertEqual(bad["status"], "error")
        self.assertFalse(self.src.exists())
        self.assertEqual(
            self.send("create", content=DRAFT, header_rows=True, output=self.src.name)[
                "code"
            ],
            "INVALID_REQUEST",
        )
        self.send(
            "create",
            content=DRAFT,
            merge_cells=True,
            header_rows=2,
            output=self.src.name,
        )
        result = self.send(
            "format", source=self.src.name, header_rows=1, output=self.out.name
        )
        self.assertTrue(result["table_layouts"][0]["skipped"])
        self.assertTrue(result["content_verified"])

    def test_long_and_nested(self):
        doc = Document()
        t = doc.add_table(3, 2)
        t.cell(1, 0).text = "长文" * 250
        t.cell(2, 0).text = "短行"
        second = doc.add_table(2, 2)
        second.cell(1, 0).add_table(2, 2)
        doc.add_page_break()
        doc.add_section()
        doc.add_paragraph("下一节正文。")
        doc.save(self.src)
        result = self.send(
            "format", source=self.src.name, output=self.out.name, tables=True
        )
        self.assertTrue(result["table_layouts"][1]["skipped"])
        self.assertEqual(result["table_layouts"][0]["splittable_rows"], 1)
        t = Document(self.out).tables[0]
        self.assertTrue(t.rows[1]._tr.xpath('./w:trPr/w:cantSplit[@w:val="0"]'))
        self.assertTrue(t.rows[2]._tr.xpath('./w:trPr/w:cantSplit[@w:val="1"]'))
        compare(self.src, self.out)

    def fixture(self):
        d = Document()
        d.add_heading("Known heading", 1)
        d.add_paragraph("Known next paragraph.")
        d.save(self.src)
        file = self.root / "test.pdf"
        c = Canvas(str(file), pagesize=(480, 660))
        c.drawString(60, 80, "Known heading")
        c.showPage()
        c.drawString(60, 550, "Known next paragraph.")
        c.rect(0, 100, 14, 30, fill=1)
        c.showPage()
        c.showPage()
        c.save()
        return file

    def test_visual(self):
        pdf = self.fixture()
        result = self.send(
            "visual", source=self.src.name, pdf=pdf.name, previews="预览"
        )
        visual = result["visual"]
        self.assertEqual(visual["state"], "review")
        self.assertEqual(visual["pages_checked"], 3)
        self.assertEqual(len(list((self.root / "预览").glob("*.png"))), 3)
        codes = {(f["page"], f["code"]) for f in visual["issues"]}
        self.assertTrue(
            {(1, "ORPHAN_HEADING"), (2, "EDGE_INK"), (3, "BLANK_PAGE")} <= codes, codes
        )
        self.assertNotIn("Known", json.dumps(result))
        self.assertEqual(
            self.send("visual", source=self.src.name, pdf=pdf.name, previews="预览")[
                "code"
            ],
            "CONFLICT",
        )
        self.assertEqual(
            self.send("visual", source=self.src.name, pdf=pdf.name, previews="../out")[
                "code"
            ],
            "INVALID_PATH",
        )

    def test_pdf_mismatch(self):
        pdf = self.fixture()
        d = Document()
        d.add_paragraph("Different document entirely.")
        d.save(self.src)
        result = self.send("visual", source=self.src.name, pdf=pdf.name)
        self.assertEqual(result["code"], "PDF_MISMATCH")
        self.assertEqual(result["status"], "error")
        self.assertEqual(result["visual"]["pages_checked"], 0)

    def test_missing_renderer(self):
        self.fixture()
        with patch.dict(os.environ, {"SMART_DOCUMENT_SOFFICE": "nonexistent"}):
            self.assertEqual(inspect_pages(self.src)["reason"], "NO_RENDERER")

    def test_reflow_requires_improvement(self):
        draft = "# Results\n| Area | Reference |\n| --- | --- |\n" + "\n".join(
            f"| {'[[up]]' if i == 7 else 'zone'} | REF-{i} |" for i in range(8)
        )
        base = {
            "state": "review",
            "pages_checked": 2,
            "sample_matches": 8,
            "tables": [{"located_rows": 8}],
            "issue_limit_reached": False,
            "issues": [
                {
                    "code": "MERGED_GROUP_SPLIT",
                    "previous_rows": 6,
                    "page": 1,
                    "split_rows": 1,
                    "table": 1,
                    "row": 8,
                }
            ],
        }
        for pages in (3, 2):
            after = {**base, "pages_checked": pages, "state": "clear", "issues": []}
            with patch("visual.inspect_pages", side_effect=[base, after]):
                result = self.send(
                    "create",
                    content=draft,
                    merge_cells=True,
                    balance_groups=True,
                    output=f"{pages}.docx",
                )
            self.assertEqual(result["balance"]["applied"], pages == 2)
        compare(self.root / "3.docx", self.root / "2.docx")
        self.assertNotEqual(
            (self.root / "3.docx").read_bytes(), (self.root / "2.docx").read_bytes()
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
