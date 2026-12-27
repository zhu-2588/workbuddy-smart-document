"""Versioned JSON boundary shared by tool runners and MCP. No model credentials needed."""

import argparse
import json
import re
import sys
import tempfile
import uuid
from pathlib import Path, PureWindowsPath

from document import run
from layout import PRESETS

VERSION = "1.2.3"
LIMIT = 4 * 1024 * 1024
TOOLS = {
    "visual": (
        "Check actual DOCX page rendering. Optionally use a matching exported PDF or request page images. Read visual.state before accepting.",
        "pdf previews",
    ),
    "create": (
        "Create an editable DOCX from UTF-8 Markdown text or a .md/.txt file. Provide exactly one of content and source.",
        "content title no_pages template merge_cells basic_flow header_rows balance_groups",
    ),
    "format": (
        "Format a DOCX copy and verify protected content against the source.",
        "template tables keep_page basic_flow header_rows roles balance_groups",
    ),
    "batch": (
        "Format every DOCX directly in a directory, producing per-file results.",
        "template tables keep_page basic_flow header_rows",
    ),
    "learn": (
        "Extract common styles from a reference DOCX into a reusable JSON profile.",
        "",
    ),
    "check": (
        "Inspect DOCX structure. Set against to compare with the original DOCX.",
        "against outline",
    ),
}
FIELDS = {
    "balance_groups": "Try one render-verified adjustment for split vertical groups. Enable tables on existing DOCX.",
    "pdf": "Optional matching PDF exported locally from source. Otherwise use host LibreOffice.",
    "previews": "New directory for PNGs containing document text. Omit unless authorized.",
    "header_rows": "Number of header rows (0 to 8). Enables table formatting.",
    "basic_flow": "Disable enhanced paragraph pagination hints.",
    "merge_cells": "Interpret [[left]] and [[up]] as Markdown cell merge markers.",
    "source": "Input file, or input directory for batch.",
    "output": "New .docx file, .json for learn, or directory for batch. Never overwrite.",
    "content": "Inline Markdown. # title, ## heading, one paragraph per line. No image references.",
    "profile": "office, business, official, academic, or relative .json profile file.",
    "template": "Reference .docx to sample styles from.",
    "roles": "Relative .json file with paragraph role overrides.",
    "title": "Optional additional document title.",
    "against": "Original .docx to check against.",
    "no_title": "Disable title inference from the first paragraph.",
    "no_pages": "Omit page numbers.",
    "keep_page": "Keep page size and margins.",
    "tables": "Format supported tables, centering headers and data by default. Preserve existing header counts or infer from the first row.",
    "outline": "Include short paragraph excerpts. Only enable if authorized.",
}
FLAGS = {
    "balance_groups",
    "basic_flow",
    "merge_cells",
    "no_title",
    "no_pages",
    "keep_page",
    "tables",
    "outline",
}


def schema(action):
    names = ["source", "no_title", *TOOLS[action][1].split()]
    required = [] if action == "create" else ["source"]
    if action not in ("check", "visual"):
        required.append("output")
        names.extend(["output", "profile"])
    props = {
        k: {"type": "boolean" if k in FLAGS else "string", "description": FIELDS[k]}
        for k in names
    }
    for key, spec in props.items():
        if key == "header_rows":
            spec.update(type="integer", minimum=0, maximum=8)
        elif key not in FLAGS:
            spec.update(minLength=1, maxLength=1000000 if key == "content" else 512)
    result = {
        "type": "object",
        "properties": props,
        "required": required,
        "additionalProperties": False,
    }
    if action == "create":
        result["oneOf"] = [{"required": ["source"]}, {"required": ["content"]}]
    return result


def manifest():
    return {
        "version": VERSION,
        "api_version": "1",
        "tools": [
            {
                "name": "document_" + k,
                "description": v[0]
                + " Paths must be relative to the configured workspace.",
                "inputSchema": schema(k),
            }
            for k, v in TOOLS.items()
        ],
    }


class RequestError(ValueError):
    def __init__(self, code, message):
        super().__init__(message)
        self.code = code


def safe_path(root, value):
    """Accept portable relative paths only. Workspace must be controlled by host."""
    win = PureWindowsPath(value)
    parts = value.replace("\\", "/").split("/")
    if (
        win.drive
        or win.root
        or any(
            x in ("", ".", "..")
            or x[-1] in " ."
            or re.search(r'[<>:"|?*\x00-\x1f]', x)
            or re.fullmatch(
                r"(CON|NUL|AUX|PRN|COM[0-9¹²³]|LPT[0-9¹²³])(?:\..*)?", x, re.IGNORECASE
            )
            for x in parts
        )
    ):
        raise RequestError("INVALID_PATH", "需要工作区内的相对路径")
    path = root
    for part in parts:
        path = path / part
        if path.is_symlink() or (hasattr(path, "is_junction") and path.is_junction()):
            raise RequestError("INVALID_PATH", "不接受链接路径")
    if not path.resolve().is_relative_to(root):
        raise RequestError("INVALID_PATH", "路径超出指定工作区")
    return path


def file_input(root, value, suffixes):
    path = safe_path(root, value)
    if path.suffix.lower() not in suffixes:
        raise RequestError("INVALID_INPUT", "文件类型与操作不匹配")
    if not path.is_file():
        raise RequestError("NOT_FOUND", "输入文件不存在")
    if path.stat().st_size > (
        64 * 1024 * 1024 if path.suffix.lower() in (".docx", ".pdf") else LIMIT
    ):
        raise RequestError("LIMIT", "输入文件超出大小限制")
    return path


def arguments(root, action, params, tmp):
    spec = schema(action)
    properties = spec["properties"]
    if (
        not isinstance(params, dict)
        or set(params) - set(properties)
        or set(spec["required"]) - set(params)
    ):
        raise RequestError("INVALID_REQUEST", "缺少参数或参数不在接口定义内")
    for k, v in params.items():
        if k == "header_rows":
            if type(v) is not int or not 0 <= v <= 8:
                raise RequestError("INVALID_REQUEST", "表头行数应为 0 至 8 的整数")
        elif k in FLAGS:
            if type(v) is not bool:
                raise RequestError("INVALID_REQUEST", "布尔参数类型不正确")
        elif not isinstance(v, str) or not 0 < len(v) <= properties[k]["maxLength"]:
            raise RequestError("INVALID_REQUEST", "字符串参数类型或长度不正确")
    arg = argparse.Namespace(
        cmd=action,
        images=False,
        header_rows=params.get("header_rows"),
        pdf=None,
        previews=None,
        title=params.get("title"),
        template=None,
        roles=None,
        against=None,
        profile=params.get("profile", "office"),
        **{k: params.get(k, False) for k in FLAGS},
    )
    if action == "create" and ("source" in params) == ("content" in params):
        raise RequestError("INVALID_REQUEST", "请在 content 和 source 中选择一项")
    if "content" in params:
        arg.source = Path(tmp) / "draft.md"
        arg.source.write_text(params["content"], encoding="utf-8")
    elif action == "batch":
        arg.source = safe_path(root, params["source"])
        if not arg.source.is_dir():
            raise RequestError("NOT_FOUND", "输入目录不存在")
        items = []
        for child in arg.source.iterdir():
            if child.suffix.lower() == ".docx" and not child.name.startswith("~$"):
                if len(items) >= 100:
                    raise RequestError("LIMIT", "单批最多 100 份文件")
                items.append(
                    file_input(root, child.relative_to(root).as_posix(), {".docx"})
                )
        if not items:
            raise RequestError("NOT_FOUND", "未找到待处理文档")
        arg.batch_items = sorted(items)
    else:
        arg.source = file_input(
            root, params["source"], {".md", ".txt"} if action == "create" else {".docx"}
        )
    if "pdf" in params:
        arg.pdf = file_input(root, params["pdf"], {".pdf"})
    if "previews" in params:
        arg.previews = safe_path(root, params["previews"])
    if arg.profile not in PRESETS:
        arg.profile = file_input(root, arg.profile, {".json"})
    for key in ("roles", "template", "against"):
        if key in params:
            setattr(
                arg,
                key,
                file_input(root, params[key], {".json" if key == "roles" else ".docx"}),
            )
    if action not in ("check", "visual"):
        arg.output = safe_path(root, params["output"])
        if action == "batch":
            if arg.output == arg.source or (
                arg.output.exists() and not arg.output.is_dir()
            ):
                raise RequestError("INVALID_PATH", "批量输出应为另一目录")
        elif arg.output.suffix.lower() != (".json" if action == "learn" else ".docx"):
            raise RequestError("INVALID_PATH", "输出扩展名不正确")
    return arg


def summarize(root, item):
    if "错误" in item:
        return {"source": item["文件"], "status": "error", "code": "FILE_FAILED"}
    output = item.get("输出") or item.get("保存")
    result = {
        "status": "ok",
        "warnings": list(item.get("复核项", [])) + list(item.get("提示", [])),
    }
    if output:
        result["output"] = Path(output).relative_to(root).as_posix()
    for key, field in (
        ("pagination", "分页处理"),
        ("balance", "分组复排"),
        ("table_layouts", "表格处理"),
        ("paragraphs", "段落"),
        ("tables", "表格"),
        ("table_centering", "表格居中"),
        ("images", "行内图片"),
        ("sections", "节"),
        ("outline", "大纲"),
        ("samples", "样本段数"),
        ("roles", "识别"),
        ("processed", "已处理段落"),
    ):
        if field in item:
            result[key] = item[field]
    if "内容及结构核对" in item:
        result["content_verified"] = True
    if "公文提示" in item:
        result["warnings"].append(item["公文提示"])
    if "样稿缺少的样式" in item:
        fallback = item["样稿缺少的样式"]
        result["warnings"].append(
            "样稿未覆盖 "
            + ", ".join(fallback["角色"])
            + "，已采用 "
            + fallback["使用基础预设"]
        )
    return result


def execute(root, action, params):
    reply = {
        "api_version": "1",
        "version": VERSION,
        "request_id": uuid.uuid4().hex,
        "status": "error",
    }
    if not isinstance(action, str) or action not in TOOLS:
        return {**reply, "code": "INVALID_REQUEST", "message": "未知操作"}
    reply["action"] = action
    try:
        root = Path(root).resolve(strict=True)
        if not root.is_dir() or root == root.parent:
            raise RequestError("INVALID_PATH", "请指定独立工作目录")
        with tempfile.TemporaryDirectory(prefix="smartdoc-") as tmp:
            args = arguments(root, action, params, tmp)
            raw = run(args)
        if action == "visual":
            report = raw["视觉质检"]
            if "previews" in report:
                report["previews"] = (
                    Path(report["previews"]).relative_to(root).as_posix()
                )
            reply.update(status="ok", visual=report)
            if report["state"] == "unavailable":
                reply.update(
                    status="error",
                    code=report["reason"],
                    message="未完成视觉质检，请检查依赖、渲染器或配套 PDF",
                )
        elif action == "batch":
            items = [summarize(root, r) for r in raw["明细"]]
            reply.update(
                status="partial" if raw["失败"] else "ok",
                succeeded=raw["成功"],
                failed=raw["失败"],
                items=items,
            )
        else:
            reply.update(summarize(root, raw))
    except RequestError as exc:
        reply.update(code=exc.code, message=str(exc))
    except FileExistsError:
        reply.update(code="CONFLICT", message="目标已存在，请选择新文件名")
    except FileNotFoundError:
        reply.update(code="NOT_FOUND", message="找不到工作区或输入文件")
    except PermissionError:
        reply.update(code="ACCESS_DENIED", message="文件不可读写或被占用")
    except Exception:  # noqa: BLE001 - avoid exposing private paths, excerpts or traceback
        reply.update(
            code="PROCESSING_FAILED", message="处理失败，请核实文件、样式或原文一致性"
        )
    return reply


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path)
    parser.add_argument("--schema", action="store_true")
    args = parser.parse_args()
    if args.schema:
        print(json.dumps(manifest(), ensure_ascii=True, indent=2))
        return 0
    if not args.root:
        parser.error("--root is required")
    data = sys.stdin.buffer.read(LIMIT + 1)
    try:
        message = json.loads(data.decode("utf-8-sig")) if len(data) <= LIMIT else None
        if not isinstance(message, dict) or set(message) != {"action", "arguments"}:
            raise ValueError
    except (ValueError, RecursionError):
        message = {"action": None, "arguments": {}}
    result = execute(args.root, message["action"], message["arguments"])
    sys.stdout.buffer.write(
        (json.dumps(result, ensure_ascii=False) + "\n").encode("utf8")
    )
    return {"ok": 0, "partial": 1, "error": 2}[result["status"]]


if __name__ == "__main__":
    sys.exit(main())
