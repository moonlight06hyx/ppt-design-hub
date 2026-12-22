"""Inspect optional presentation-tooling capabilities without installing anything."""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import platform
import shutil
import sys
from pathlib import Path
from typing import Any

SKILL_NAMES = (
    "ppt-master", "yu-apple", "diagram-design", "humanizer-zh", "stop-slop", "anti-defensive-writing",
)
SKILL_ENTRYPOINTS = {
    "ppt-master": ("SKILL.md", "scripts/pptx_to_svg.py"),
    "yu-apple": ("SKILL.md", "scripts/deck.mjs"),
    "diagram-design": ("SKILL.md", "scripts/export_svg.py"),
    "humanizer-zh": ("SKILL.md",),
    "stop-slop": ("SKILL.md",),
    "anti-defensive-writing": ("SKILL.md",),
}


def _skill_roots() -> list[Path]:
    roots = []
    configured = os.environ.get("PPT_DESIGN_HUB_SKILLS_DIR")
    if configured:
        roots.append(Path(configured).expanduser())
    if sys.platform == "win32":
        roots.extend((Path(r"D:\Antigravity\skills"), Path(r"D:\Antigravity\skill"), Path(r"D:\Codex\skills")))
    roots.extend((Path.home() / ".gemini/config/skills", Path.home() / ".codex/skills"))
    return list(dict.fromkeys(root for root in roots if root.exists()))


def _find_skill(name: str, roots: list[Path]) -> Path | None:
    candidates = []
    for root in roots:
        candidates.extend((root / name, root / "skills" / name, root / "agents" / name))
    for candidate in candidates:
        if (candidate / "SKILL.md").is_file():
            return candidate
        nested = candidate / "skill"
        if (nested / "SKILL.md").is_file():
            return nested
    return None


def _font_files() -> list[Path]:
    roots = []
    if sys.platform == "win32":
        windows_dir = os.environ.get("WINDIR")
        if windows_dir:
            roots.append(Path(windows_dir) / "Fonts")
    elif sys.platform == "darwin":
        roots.extend((Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library/Fonts"))
    else:
        roots.extend((Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".local/share/fonts"))
    matches = []
    terms = ("yahei", "msyh", "pingfang", "notosanscjk", "sourcehansans", "wenquanyi", "deng")
    for root in roots:
        if root.exists():
            try:
                matches.extend(path for path in root.rglob("*") if path.is_file() and any(term in path.name.lower().replace(" ", "") for term in terms))
            except OSError:
                continue
    return sorted(set(matches))


def _powerpoint_com_available(pywin32_available: bool) -> bool:
    if sys.platform != "win32" or not pywin32_available:
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"):
            return True
    except OSError:
        return False


def inspect_environment() -> dict[str, Any]:
    package_names = {"Pillow": "PIL", "python-pptx": "pptx", "pymupdf": "pymupdf", "matplotlib": "matplotlib", "pytest": "pytest", "pywin32": "win32com"}
    dependencies = {name: importlib.util.find_spec(module) is not None for name, module in package_names.items()}
    dependencies["tomli"] = sys.version_info >= (3, 11) or importlib.util.find_spec("tomli") is not None
    tools = {name: shutil.which(command) for name, command in (("soffice", "soffice"), ("pdftoppm", "pdftoppm"))}
    tools["PowerPoint COM"] = _powerpoint_com_available(dependencies["pywin32"])

    font_files = _font_files()
    microsoft_yahei = any("yahei" in path.name.lower() or "msyh" in path.name.lower() for path in font_files)
    cjk_fonts = [path.name for path in font_files[:12]]
    skill_roots = _skill_roots()
    skills = {}
    for name in SKILL_NAMES:
        location = _find_skill(name, skill_roots)
        expected = SKILL_ENTRYPOINTS[name]
        found = [entry for entry in expected if location is not None and (location / entry).is_file()]
        skills[name] = {
            "available": location is not None,
            "path": str(location) if location else None,
            "entrypoints": found,
            "missing_entrypoints": [entry for entry in expected if entry not in found],
        }

    degradations = []
    if not dependencies["pymupdf"]:
        degradations.append("PDF 质检不可用，预览 PDF 转逐页 PNG 需要安装 preview 可选依赖。")
    if not tools["soffice"] and not tools["PowerPoint COM"]:
        degradations.append("PPTX 无法转换为 PDF，安装 LibreOffice 或在 Windows 安装 PowerPoint 与 pywin32。")
    elif not tools["pdftoppm"] and not dependencies["pymupdf"]:
        degradations.append("LibreOffice/PowerPoint 可生成 PDF，逐页 PNG 转换需要安装 Poppler pdftoppm 或 pymupdf。")
    if not dependencies["matplotlib"]:
        degradations.append("生成侧图表主题与公式 PNG 不可用，安装 plot 可选依赖。")
    if sys.platform in {"darwin", "linux", "linux2"} and not microsoft_yahei:
        degradations.append("本机没有 Microsoft YaHei，CJK 替代字体可能带来字宽与行高差异。")
    missing_skills = [name for name, result in skills.items() if not result["available"] or result["missing_entrypoints"]]
    if missing_skills:
        degradations.append("配套技能入口缺失或不完整：" + ", ".join(missing_skills))

    return {
        "python": {"version": platform.python_version(), "supported": sys.version_info >= (3, 10)},
        "dependencies": dependencies,
        "tools": tools,
        "cjk_fonts": {"microsoft_yahei": microsoft_yahei, "found": cjk_fonts},
        "skills": skills,
        "degradations": degradations,
    }


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="Inspect ppt-design-hub tooling and companion-skill capabilities.")
    parser.add_argument("--json", action="store_true", help="Print the capability matrix as JSON")
    args = parser.parse_args()
    result = inspect_environment()
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0

    print(f"Python {result['python']['version']} ({'supported' if result['python']['supported'] else 'requires 3.10+'})")
    print("Capability matrix")
    for group in ("dependencies", "tools"):
        for name, available in result[group].items():
            state = "available" if available else "missing"
            detail = f" — {available}" if isinstance(available, str) else ""
            print(f"  {name}: {state}{detail}")
    print(f"CJK fonts: {', '.join(result['cjk_fonts']['found']) or 'none detected'}")
    for name, skill in result["skills"].items():
        state = "available" if skill["available"] and not skill["missing_entrypoints"] else "missing/incomplete"
        print(f"  {name}: {state}")
    for message in result["degradations"]:
        print(f"Fallback: {message}")
    return 0
