"""Run the installed WorkBuddy entry point, with no shell interpolation."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

SKILL = Path(
    os.environ.get(
        "SMARTDOC_TEST_PACKAGE",
        Path(__file__).resolve().parents[1] / "skills/smart-docx-layout-cn",
    )
).resolve()


class WorkBuddy(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name) / "归档 测试"
        self.root.mkdir()

    def invoke(self, *args, status=0):
        result = subprocess.run(
            [sys.executable, "-B", str(SKILL / "scripts/workbuddy.py"), *args],
            cwd=self.root,
            check=False,
            capture_output=True,
            timeout=60,
        )
        self.assertEqual(
            result.returncode, status, result.stderr.decode(errors="replace")
        )
        return json.loads(result.stdout.decode("utf-8"))

    def request(self, data, status=0):
        request = self.root / "任务 甲.json"
        request.write_text(data, encoding="utf-8-sig")
        return self.invoke(
            "--root", str(self.root), "--request", request.name, status=status
        )

    def test_doctor(self):
        self.assertTrue(self.invoke("--doctor")["core"])

    def test_chinese_example(self):
        text = (SKILL / "SKILL.md").read_text(encoding="utf-8")
        data = text.split("```json\n")[1].split("```")[0]
        result = self.request(data)
        self.assertEqual(result["status"], "ok")
        doc = Document(self.root / result["output"])
        self.assertIn("本周完成资料归档。", [p.text for p in doc.paragraphs])
        self.assertEqual(self.request(data, 2)["code"], "CONFLICT")

    def test_invalid(self):
        result = self.invoke(
            "--root", str(self.root), "--request", "../私有.json", status=2
        )
        self.assertEqual(result["code"], "INVALID_PATH")
        self.assertEqual(self.request("未完成的请求", 2)["code"], "INVALID_REQUEST")
        self.assertEqual(
            self.request('{"action":"batch"}', 2)["code"], "INVALID_REQUEST"
        )


if __name__ == "__main__":
    unittest.main()
