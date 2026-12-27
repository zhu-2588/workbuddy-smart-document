"""WorkBuddy file adapter. Keep Chinese text out of shell arguments and pipelines."""

import argparse
import importlib
import json
import sys
from pathlib import Path


def probe(module):
    try:
        importlib.import_module(module)
        return True
    except (ImportError, OSError, RuntimeError, ValueError):
        return False


def doctor():
    core = sys.version_info >= (3, 10) and probe("agent")
    pdf = sys.version_info >= (3, 11) and probe("pypdfium2") and probe("PIL.Image")
    office = False
    if core:
        from visual import renderer

        office = bool(renderer())
    return {
        "status": "ok" if core else "error",
        "python": ".".join(map(str, sys.version_info[:3])),
        "core": core,
        "pdf_check": core and pdf,
        "libreoffice_detected": office,
        "docx_render_check": core and pdf and office,
        "mcp_import": core and probe("mcp_server") and probe("mcp.server"),
    }


def process(root, request):
    try:
        from agent import LIMIT, RequestError, execute, file_input
    except (ImportError, OSError):
        return {
            "status": "error",
            "code": "MISSING_CORE",
            "message": "检查 requirements.txt 依赖",
        }
    try:
        root = root.resolve(strict=True)
        if root == root.parent or not root.is_dir():
            raise RequestError("INVALID_PATH", "请指定独立工作目录")
        path = file_input(root, request, {".json"})
        with path.open("rb") as handle:
            data = handle.read(LIMIT + 1)
        if len(data) > LIMIT:
            raise RequestError("LIMIT", "请求过大")
        message = json.loads(data.decode("utf-8-sig"))
        if not isinstance(message, dict) or set(message) != {"action", "arguments"}:
            raise ValueError
        return execute(root, message["action"], message["arguments"])
    except RequestError as exc:
        return {"status": "error", "code": exc.code, "message": str(exc)}
    except OSError:
        return {
            "status": "error",
            "code": "READ_ERROR",
            "message": "无法读取工作目录或请求文件",
        }
    except (ValueError, RecursionError):
        return {
            "status": "error",
            "code": "INVALID_REQUEST",
            "message": "请检查 UTF-8 JSON 请求",
        }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--doctor", action="store_true")
    group.add_argument("--request", help="workspace-relative JSON filename")
    parser.add_argument("--root", type=Path)
    args = parser.parse_args()
    if args.doctor:
        result = doctor()
    elif args.root:
        result = process(args.root, args.request)
    else:
        parser.error("--request requires --root")
    sys.stdout.buffer.write(
        (json.dumps(result, ensure_ascii=False) + "\n").encode("utf-8")
    )
    return {"ok": 0, "partial": 1, "error": 2}[result["status"]]


if __name__ == "__main__":
    sys.exit(main())
