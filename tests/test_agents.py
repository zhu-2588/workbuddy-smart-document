"""Black-box JSON, concurrency and end-to-end MCP tests using public client APIs."""

import asyncio
import json
import os
import subprocess
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from docx import Document
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

SCRIPTS = (
    Path(
        os.environ.get(
            "SMARTDOC_TEST_PACKAGE",
            Path(__file__).resolve().parents[1] / "skills" / "smart-docx-layout-cn",
        )
    ).resolve()
    / "scripts"
)
DRAFT = "# 行动计划\n## 一、安排\n请于周五归档。\n| 人员 | 任务 |\n| --- | --- |\n| 张三 | 整理 |"


class Tests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve() / "项目 甲"
        self.root.mkdir()

    def send(self, action, **params):
        proc = subprocess.run(
            [sys.executable, "-B", str(SCRIPTS / "agent.py"), "--root", str(self.root)],
            input=json.dumps(
                {"action": action, "arguments": params}, ensure_ascii=False
            ),
            capture_output=True,
            encoding="utf-8",
            check=False,
            timeout=40,
        )
        self.assertNotIn(str(self.root), proc.stdout)
        result = json.loads(proc.stdout)
        self.assertEqual(
            proc.returncode, {"ok": 0, "partial": 1, "error": 2}[result["status"]]
        )
        return result

    def test_paths(self):
        for path in [
            "../outside.docx",
            "C:/outside.docx",
            r"\\host\share\file.docx",
            "/tmp/no.docx",
            "x:stream.docx",
            "aux.docx",
        ]:
            self.assertEqual(
                self.send("create", content=DRAFT, output=path)["code"], "INVALID_PATH"
            )
        self.assertEqual(self.send("check", source="missing.docx")["code"], "NOT_FOUND")
        self.assertEqual(
            self.send("check", source="x.docx", outline="False")["code"],
            "INVALID_REQUEST",
        )
        self.assertEqual(
            self.send("create", content=DRAFT, source="x.md", output="y.docx")["code"],
            "INVALID_REQUEST",
        )
        self.assertFalse(list(self.root.iterdir()))

    def test_process_race(self):
        def write(i):
            return self.send(
                "create", content=f"# 智能体{i}\n正文内容。", output="成稿/报告.docx"
            )

        with ThreadPoolExecutor(max_workers=4) as pool:
            results = list(pool.map(write, range(4)))
        self.assertEqual(len({r["request_id"] for r in results}), 4)
        self.assertEqual(sum(r.get("code") == "CONFLICT" for r in results), 3)
        winner = next(i for i, r in enumerate(results) if r["status"] == "ok")
        self.assertEqual(
            Document(self.root / "成稿/报告.docx").paragraphs[0].text, f"智能体{winner}"
        )
        self.assertEqual(self.send("check", source="成稿/报告.docx")["paragraphs"], 2)

    def test_batch(self):
        self.send("create", content=DRAFT, output="in/素材.docx")
        (self.root / "in/错误.docx").write_bytes(b"broken")
        reply = self.send("batch", source="in", output="out")
        self.assertEqual(
            (reply["status"], reply["succeeded"], reply["failed"]), ("partial", 1, 1)
        )
        self.assertTrue((self.root / "out/素材.docx").exists())
        self.assertFalse((self.root / "out/错误.docx").exists())

    def test_mcp(self):
        asyncio.run(self.protocol())

    async def protocol(self):
        params = StdioServerParameters(
            command=sys.executable,
            env={"SMART_DOCUMENT_SOFFICE": os.environ["SMART_DOCUMENT_SOFFICE"]}
            if os.environ.get("SMART_DOCUMENT_SOFFICE")
            else None,
            args=["-B", str(SCRIPTS / "mcp_server.py"), "--root", str(self.root)],
        )
        async with (
            stdio_client(params) as (reader, writer),
            ClientSession(reader, writer) as client,
        ):
            info = await client.initialize()
            self.assertEqual(info.serverInfo.name, "smart-docx-layout-cn")
            names = {t.name for t in (await client.list_tools()).tools}
            self.assertEqual(
                names,
                {
                    "document_" + k
                    for k in ("check", "learn", "create", "format", "batch", "visual")
                },
            )

            async def tool(action, **kwargs):
                answer = await client.call_tool("document_" + action, kwargs)
                self.assertFalse(answer.isError, str(answer.content))
                self.assertEqual(
                    answer.structuredContent, json.loads(answer.content[0].text)
                )
                return answer.structuredContent

            made = await asyncio.gather(
                *(
                    tool(
                        "create",
                        content=DRAFT,
                        output=f"in/{i}.docx",
                        profile="business",
                    )
                    for i in range(3)
                )
            )
            sample = made[0]["output"]
            cfg = await tool("learn", source=sample, output="profiles/单位.json")
            out = await tool(
                "format",
                source=sample,
                output="成稿.docx",
                profile=cfg["output"],
                tables=True,
            )
            self.assertTrue(out["content_verified"])
            checked = await tool("check", source=out["output"], against=sample)
            self.assertTrue(checked["content_verified"])
            if os.environ.get("SMART_DOCUMENT_SOFFICE"):
                review = await tool("visual", source=out["output"])
                self.assertGreater(review["visual"]["pages_checked"], 0)
                self.assertIn(review["visual"]["state"], ("clear", "review"))
            self.assertNotIn("outline", checked)
            self.assertEqual(
                (await tool("batch", source="in", output="out"))["succeeded"], 3
            )
            failure = await client.call_tool(
                "document_check", {"source": "../secret.docx"}
            )
            self.assertTrue(failure.isError)
            self.assertEqual(failure.structuredContent["code"], "INVALID_PATH")


if __name__ == "__main__":
    unittest.main(verbosity=2)
