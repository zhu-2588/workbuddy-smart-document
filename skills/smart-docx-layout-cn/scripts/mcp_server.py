"""Local MCP stdio server. The host selects the workspace before the client connects."""

import argparse
import asyncio
import json
from pathlib import Path

from agent import VERSION, execute, manifest
from mcp import types
from mcp.server.lowlevel import Server
from mcp.server.stdio import stdio_server


async def serve(root):
    server = Server("smart-docx-layout-cn", version=VERSION)
    slots = asyncio.Semaphore(2)
    catalog = {t["name"]: types.Tool(**t) for t in manifest()["tools"]}

    @server.list_tools()
    async def list_tools():
        return list(catalog.values())

    @server.call_tool(validate_input=False)
    async def call_tool(name, arguments):
        # Validate at the shared boundary to avoid echoing the supplied content on errors.
        action = name.removeprefix("document_") if name in catalog else ""
        async with slots:
            result = await asyncio.to_thread(execute, root, action, arguments)
        return types.CallToolResult(
            content=[
                types.TextContent(
                    type="text", text=json.dumps(result, ensure_ascii=False)
                )
            ],
            structuredContent=result,
            isError=result["status"] != "ok",
        )

    async with stdio_server() as (reader, writer):
        await server.run(reader, writer, server.create_initialization_options())


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, required=True)
    root = parser.parse_args().root.resolve(strict=True)
    if not root.is_dir() or root == root.parent:
        parser.error("Use an existing dedicated workspace")
    asyncio.run(serve(root))
