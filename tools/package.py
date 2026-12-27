"""Build the WorkBuddy download from an explicit file list. Requires PyYAML."""

import ast
import hashlib
import re
import zipfile
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
SLUG = "smart-docx-layout-cn"
SKILL = ROOT / "skills" / SLUG
FILES = [
    "SKILL.md",
    "LICENSE.md",
    "requirements.txt",
    "requirements-mcp.txt",
    "requirements-visual.txt",
    "references/usage.md",
    "references/quality.md",
    "references/integration.md",
] + [
    f"scripts/{name}.py"
    for name in (
        "agent",
        "author",
        "document",
        "flow",
        "layout",
        "mcp_server",
        "protect",
        "visual",
        "workbuddy",
    )
]


def validate():
    front, body = (SKILL / "SKILL.md").read_text(encoding="utf-8").split("---\n", 2)[1:]
    meta = yaml.safe_load(front)
    required = "slug name version displayName display_name display_name_en description description_zh description_en author"
    for name in required.split():
        if not isinstance(meta.get(name), str) or not meta[name].strip():
            raise ValueError(name)
    if not (
        meta["name"] == meta["slug"] == SLUG
        and meta["displayName"] == meta["display_name"]
    ):
        raise ValueError("Inconsistent identifiers")
    if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", SLUG) or not 2 <= len(SLUG) <= 128:
        raise ValueError("Invalid slug")
    version = meta["version"]
    if not re.fullmatch(r"(?:0|[1-9]\d*)(?:\.(?:0|[1-9]\d*)){2}", version):
        raise ValueError("Expected a stable SemVer release")
    for name in FILES:
        path = SKILL / name
        if (
            not path.is_file()
            or path.is_symlink()
            or not path.resolve().is_relative_to(SKILL.resolve())
        ):
            raise ValueError(name)
        if name.endswith(".py"):
            ast.parse(path.read_text(encoding="utf-8"))
    for name in re.findall(r"@(references/[\w.-]+)", body):
        if name not in FILES:
            raise ValueError(name)
    if (SKILL / "LICENSE.md").read_bytes() != (ROOT / "LICENSE.md").read_bytes():
        raise ValueError("License mismatch")
    code = (SKILL / "scripts/agent.py").read_text(encoding="utf-8")
    if f'VERSION = "{version}"' not in code.splitlines():
        raise ValueError("Version mismatch")
    return version


def build():
    version = validate()
    dest = ROOT / "dist" / f"{SLUG}-{version}.zip"
    dest.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(dest, "w") as archive:
        for name in sorted(FILES):
            info = zipfile.ZipInfo(f"{SLUG}/{name}")
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            data = (SKILL / name).read_text(encoding="utf-8").encode()
            archive.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
    digest = hashlib.sha256(dest.read_bytes()).hexdigest()
    line = f"{digest}  {dest.name}\n"
    dest.with_suffix(".zip.sha256").write_text(line, encoding="ascii", newline="\n")
    print(line.strip())


if __name__ == "__main__":
    build()
