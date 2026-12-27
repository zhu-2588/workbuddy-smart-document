"""smart-docx-layout-cn | Chinese DOCX authoring, styling and independent verification."""

import argparse
import json
import os
import sys
import tempfile
from pathlib import Path

from author import generate
from layout import assigned, learn, profile
from protect import audit, compare, open_doc, reformat


def output_json(data):
    return json.dumps(data, ensure_ascii=False, indent=2)


def fresh(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        raise FileExistsError(f"保留已有文件，请换输出名 {path}")


def publish(temp, dest):
    """Same-volume, exclusive publication. Readers only see finished files."""
    try:
        if os.name == "nt":
            os.rename(temp, dest)
        else:
            os.link(temp, dest)
    except FileExistsError:
        raise FileExistsError(f"输出已存在 {dest}") from None


def save_json(data, path):
    if path.suffix.lower() != ".json":
        raise ValueError("配置或报告扩展名应为 .json")
    fresh(path)
    with tempfile.TemporaryDirectory(dir=path.parent, prefix=".smart-") as tmp:
        stage = Path(tmp) / "result.json"
        stage.write_text(output_json(data) + "\n", encoding="utf-8")
        publish(stage, path)


def make_one(args, src, dest, cfg):
    if dest.suffix.lower() != ".docx":
        raise ValueError("输出请使用 .docx 扩展名")
    fresh(dest)
    with tempfile.TemporaryDirectory(dir=dest.parent, prefix=".smart-") as tmp:
        path = Path(tmp) / "result.docx"
        result = {"输出": str(dest.resolve())}
        if args.cmd == "create":
            if src.suffix.lower() not in (".txt", ".md"):
                raise ValueError("创建仅支持 UTF-8 的 MD 或 TXT 文件")
            doc = generate(
                src,
                cfg,
                args.title,
                not args.no_title,
                not args.no_pages,
                args.images,
                args.header_rows,
                args.merge_cells,
                not args.basic_flow,
                result,
            )
            doc.save(path)
        else:
            mapping = (
                json.loads(args.roles.read_text(encoding="utf-8-sig"))
                if getattr(args, "roles", None)
                else {}
            )
            result.update(
                reformat(
                    src,
                    path,
                    cfg,
                    not args.no_title,
                    args.keep_page,
                    args.tables,
                    mapping,
                    args.header_rows,
                    not args.basic_flow,
                )
            )
        if getattr(args, "balance_groups", False):
            from protect import compare
            from visual import balance

            if args.cmd == "format" and not (
                args.tables or args.header_rows is not None
            ):
                raise ValueError("复排已有文档需启用表格处理")
            if any(record.get("skipped") for record in result.get("表格处理", [])):
                summary = {
                    "state": "unavailable",
                    "applied": False,
                    "reason": "SKIPPED_TABLE",
                }
            else:
                summary = balance(path)
            result["分组复排"] = summary
            if summary["state"] != "clear":
                result.setdefault("提示", []).append(
                    "分组复排尚有待核验项，请检查视觉报告"
                )
            if args.cmd == "format" and summary["applied"]:
                result.update(compare(src, path))
        result.update(audit(open_doc(path), not args.no_title))
        if "samples" in cfg:
            used = set(result.get("已处理段落", result["识别"])) & set(cfg["roles"])
            if args.cmd == "create" and result["表格"]:
                used.update(["head", "cell"])
            missing = sorted(used - set(cfg["samples"]))
            if missing:
                result["样稿缺少的样式"] = {
                    "使用基础预设": cfg["base"],
                    "角色": missing,
                }
        if cfg["base"] == "official":
            result["公文提示"] = (
                "基础预设标题用宋体加粗代替小标宋。版头、版记、网格和单双页页码需按单位要求复核。"
            )
        publish(path, dest)
    return result


def run(args):
    src = args.source
    first = not args.no_title
    if args.cmd == "visual":
        from visual import inspect_pages

        return {"视觉质检": inspect_pages(src, args.pdf, args.previews)}
    if args.cmd == "check":
        doc = open_doc(src)
        result = audit(doc, first)
        if args.against:
            result.update(compare(args.against, src))
        if args.outline:
            result["大纲"] = [(i, k, p.text[:48]) for i, p, k in assigned(doc, first)]
        return result
    cfg = profile(args.profile)
    if args.cmd == "learn":
        cfg = learn(open_doc(src), cfg, first)
        save_json(cfg, args.output)
        return {
            "保存": str(args.output.resolve()),
            "样本段数": cfg["samples"],
            "说明": "仅提取可解析的版式参数，缺少的角色沿用基础预设",
        }
    if args.template:
        cfg = learn(open_doc(args.template), cfg, first)
    if args.cmd != "batch":
        return make_one(args, src, args.output, cfg)
    if not src.is_dir() or src.resolve() == args.output.resolve():
        raise ValueError("批处理请指定不同的输入和输出目录")
    items = getattr(args, "batch_items", None) or sorted(
        f
        for f in src.iterdir()
        if f.is_file() and f.suffix.lower() == ".docx" and not f.name.startswith("~$")
    )
    if not items:
        raise ValueError("本层没有 DOCX 文件")
    results = []
    for file in items:
        try:
            results.append(make_one(args, file, args.output / file.name, cfg))
        except Exception as e:  # noqa: BLE001 - isolate failures per input file
            results.append({"文件": file.name, "错误": str(e)})
    failed = sum("错误" in x for x in results)
    return {"成功": len(items) - failed, "失败": failed, "明细": results}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="cmd", required=True)
    for cmd, helptext in [
        ("create", "从 MD / TXT 生成文档"),
        ("format", "保护原文并排版"),
        ("batch", "批量排版 DOCX"),
        ("learn", "提取 DOCX 版式为 JSON"),
        ("visual", "实际渲染或检查配套 PDF 的页面"),
        ("check", "检查结构或与原件核对"),
    ]:
        p = commands.add_parser(cmd, help=helptext)
        p.add_argument("source", type=Path)
        p.add_argument("--no-title", action="store_true", help="关闭首段标题推断")
        p.add_argument("--report", type=Path, help="另存 JSON 检查报告")
        if cmd == "visual":
            p.add_argument("--pdf", type=Path, help="可选的配套 PDF")
            p.add_argument("--previews", type=Path, help="保存逐页预览到新目录")
        if cmd not in ("check", "visual"):
            p.add_argument("output", type=Path)
            p.add_argument(
                "--profile",
                default="office",
                help="office / business / official / academic / JSON 文件",
            )
        if cmd in ("format", "create"):
            p.add_argument(
                "--balance-groups",
                action="store_true",
                help="基于两次渲染试调跨页合并行组",
            )
        if cmd in ("format", "batch", "create"):
            p.add_argument("--basic-flow", action="store_true", help="关闭增强段落分页")
            p.add_argument(
                "--header-rows",
                type=int,
                choices=range(9),
                help="统一表头行数，0 表示无表头，启用表格排版",
            )
            p.add_argument("--template", type=Path, help="直接参考另一份 DOCX 的格式")
        if cmd in ("format", "batch"):
            p.add_argument("--keep-page", action="store_true", help="保留原页面")
            p.add_argument(
                "--tables",
                action="store_true",
                help="统一表格文字并按首行为表头设置格式",
            )
        if cmd == "format":
            p.add_argument("--roles", type=Path, help="段号到角色的 JSON 映射")
        if cmd == "create":
            p.add_argument(
                "--merge-cells", action="store_true", help="启用 Markdown 表格合并标记"
            )
            p.add_argument("--title")
            p.add_argument("--no-pages", action="store_true")
            p.add_argument("--images", action="store_true")
        if cmd == "check":
            p.add_argument("--against", type=Path)
            p.add_argument("--outline", action="store_true")
    args = parser.parse_args()
    try:
        if args.report:
            if args.report.suffix.lower() != ".json" or (
                hasattr(args, "output")
                and args.output.resolve() == args.report.resolve()
            ):
                raise ValueError("请指定独立的 JSON 报告路径")
            fresh(args.report)
        result = run(args)
        if args.report:
            save_json(result, args.report)
        print(output_json(result))
        if args.cmd == "visual" and result["视觉质检"]["state"] == "unavailable":
            return 2
        return 1 if result.get("失败") else 0
    except Exception as exc:  # noqa: BLE001 - report CLI errors without tracebacks
        print("未完成：" + str(exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    sys.exit(main())
