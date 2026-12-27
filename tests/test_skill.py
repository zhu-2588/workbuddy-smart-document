"""Behavioral regression tests. Run from workspace with the bundled Python."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.shared import Mm, Pt
from PIL import Image

SCRIPTS = (
    Path(
        os.environ.get(
            "SMARTDOC_TEST_PACKAGE",
            Path(__file__).resolve().parents[1] / "skills" / "smart-docx-layout-cn",
        )
    ).resolve()
    / "scripts"
)
sys.path.insert(0, str(SCRIPTS))
from author import generate
from layout import assigned, preset, profile
from protect import audit, compare, open_doc, reformat


class SkillTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.dir = Path(temp.name)
        self.src = self.dir / "中文.docx"
        self.out = self.dir / "成稿.docx"
        self.md = self.dir / "稿件.md"
        self.md.write_text(
            "# 工作纪要\n## 一、任务\n请**按时**提交。\n### （一）核查\n| 项目 | 金额 |\n| --- | --- |\n| 物品 | 123.50 |\n[署名] 办公室\n[日期] 2026年4月5日",
            encoding="utf8",
        )
        generate(self.md, preset("business")).save(self.src)

    def cli(self, *args, code=0):
        p = subprocess.run(
            [sys.executable, "-B", SCRIPTS / "document.py", *args],
            check=False,
            capture_output=True,
            encoding="utf8",
        )
        self.assertEqual(p.returncode, code, p.stderr + p.stdout)
        return json.loads(p.stdout) if p.stdout else p.stderr

    def test_roundtrip(self):
        initial = self.src.read_bytes()
        report = reformat(self.src, self.out, preset("official"), tables=True)
        self.assertEqual(initial, self.src.read_bytes())
        self.assertEqual(report["已处理段落"]["缩窄表格"], 1)
        doc = open_doc(self.out)
        self.assertFalse(audit(doc)["复核项"])
        self.assertEqual(doc.paragraphs[2].text, "请按时提交。")
        self.assertTrue(doc.paragraphs[2].runs[1].bold)
        self.assertEqual(doc.tables[0].cell(1, 1).text, "123.50")
        self.assertAlmostEqual(doc.sections[0].left_margin.mm, 28, 1)
        self.assertIn("PAGE", doc.sections[0].footer._element.xml)
        self.assertEqual(doc.paragraphs[2].runs[0].font.size.pt, 16)
        self.assertEqual(doc.paragraphs[1].runs[0].bold, False)
        self.assertEqual(
            [k for _, _, k in assigned(doc)],
            ["title", "h1", "body", "h2", "sign", "date"],
        )

    def test_detect_changed_content(self):
        for target in ("body", "table", "footer"):
            with self.subTest(target=target):
                doc = open_doc(self.src)
                p = {
                    "body": doc.paragraphs[2],
                    "table": doc.tables[0].cell(1, 0).paragraphs[0],
                    "footer": doc.sections[0].footer.paragraphs[0],
                }[target]
                p.add_run("改")
                doc.save(self.out)
                with self.assertRaises(ValueError):
                    compare(self.src, self.out)

    def test_template(self):
        doc = open_doc(self.src)
        p = doc.paragraphs[2]
        for r in p.runs:
            r.font.size = Pt(13.5)
        doc.save(self.src)
        saved = self.dir / "样式.json"
        self.cli("learn", self.src, saved)
        cfg = profile(saved)
        self.assertNotIn("工作纪要", saved.read_text(encoding="utf8"))
        self.assertEqual(cfg["roles"]["body"]["pt"], 13.5)
        self.assertEqual(cfg["roles"]["title"]["font"], "微软雅黑")
        self.cli("create", self.md, self.out, "--profile", saved)
        self.assertEqual(open_doc(self.out).styles["Normal"].font.size.pt, 13.5)

    def test_no_overwrite_and_partial_batch(self):
        before = self.src.read_bytes()
        self.cli("format", self.src, self.src, code=2)
        self.assertEqual(before, self.src.read_bytes())
        (self.dir / "坏.docx").write_bytes(b"invalid")
        (self.dir / "~$锁.docx").write_bytes(b"locked")
        results = self.cli("batch", self.dir, self.dir / "输出", code=1)
        self.assertEqual((results["成功"], results["失败"]), (1, 1))
        compare(self.src, self.dir / "输出" / self.src.name)
        self.assertFalse((self.dir / "输出" / "坏.docx").exists())

    def test_missing_roles(self):
        sample = self.dir / "样稿.docx"
        brief = Document()
        brief.add_paragraph("样本标题", "Title")
        brief.add_paragraph("样本正文。")
        brief.save(sample)
        saved = self.dir / "单位.json"
        self.cli("learn", sample, saved)
        result = self.cli("format", self.src, self.out, "--profile", saved)
        self.assertIn("h2", result["样稿缺少的样式"]["角色"])
        self.assertNotIn("body", result["样稿缺少的样式"]["角色"])

    def test_images_fields_sections(self):
        Image.new("RGB", (80, 80), "navy").save(self.dir / "图.png")
        self.md.write_text(
            "# 图文\n[TOC]\n## 第一章\n![图1 记录](图.png)\n- 项目\n[PAGE]\n后文。",
            encoding="utf8",
        )
        with self.assertRaises(ValueError):
            generate(self.md, preset("office"))
        doc = generate(self.md, preset("office"), images=True)
        doc.add_section().page_width = Mm(255)
        doc.save(self.src)
        reformat(self.src, self.out, preset("academic"))
        new = open_doc(self.out)
        self.assertEqual(len(new.inline_shapes), 1)
        self.assertEqual(len(new.sections), 2)
        self.assertAlmostEqual(new.sections[-1].page_width.mm, 255, 1)
        self.assertIn("TOC ", new._element.xml)
        self.assertEqual(new.paragraphs[5].style.name, "List Bullet")
        compare(self.src, self.out)

    def test_merged_table_and_blank(self):
        doc = open_doc(self.src)
        doc.tables[0].cell(1, 0).merge(doc.tables[0].cell(1, 1))
        doc.add_paragraph()
        doc.add_paragraph("  附件\t一\n下一行 ")
        doc.save(self.src)
        reformat(
            self.src, self.out, preset("official"), tables=True, overrides={"1": "skip"}
        )
        after = open_doc(self.out)
        self.assertEqual(doc.paragraphs[-1].text, after.paragraphs[-1].text)
        self.assertEqual(doc.paragraphs[0]._p.xml, after.paragraphs[0]._p.xml)
        self.assertTrue(audit(after)["复核项"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
