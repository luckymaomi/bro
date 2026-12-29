#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
拼根目录英文大礼包 ALL_DOCS.md：
  README → AGENTS → PRD → HISTORY → 技能库(core，按 manifest，不含已前置的根文件) → 历史任务
无合集抬头；篇与篇之间不插 ===== 分隔符。
用法：
  python scripts/build_skills_pack.py
  python scripts/build_skills_pack.py --check
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import OrderedDict, Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "manifest.json"
PACK_NAME = "ALL_DOCS.md"
PACK_PATH = ROOT / PACK_NAME
HISTORY_DIR = ROOT / "历史任务"
# 已在大礼包前段单独收录，技能段不再重复
FRONT_PATHS = frozenset({"README.md", "AGENTS.md", "PRD.md", "HISTORY.md"})
FRONT_IDS = frozenset({"AGENTS"})
# 技能段开头优先
LEAD_SKILL_IDS = ("分身",)


def load_manifest() -> dict:
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def pack_ordered_skills(manifest: dict) -> list[dict]:
    files = list(manifest.get("files") or [])
    skills = [
        f
        for f in files
        if f.get("id") not in FRONT_IDS
        and str(f.get("path") or "").replace("\\", "/") not in FRONT_PATHS
    ]
    by_id = {f["id"]: f for f in skills}
    lead = [by_id[i] for i in LEAD_SKILL_IDS if i in by_id]
    lead_ids = {f["id"] for f in lead}
    others = [f for f in skills if f["id"] not in lead_ids]
    groups: OrderedDict[str, list[dict]] = OrderedDict()
    for f in others:
        groups.setdefault(f.get("group") or "未分组", []).append(f)
    ordered = list(lead)
    for group_files in groups.values():
        ordered.extend(group_files)
    return ordered


def history_files() -> list[Path]:
    if not HISTORY_DIR.is_dir():
        return []
    # 根目录 md + 子目录（如 随机相关/）内 md；00_总索引优先
    files = list(HISTORY_DIR.glob("*.md")) + list(HISTORY_DIR.glob("*/*.md"))
    return sorted(
        files,
        key=lambda p: (
            0 if p.name.startswith("00_") else 1,
            p.relative_to(HISTORY_DIR).as_posix(),
        ),
    )


def read_md(path: Path) -> str:
    if not path.is_file():
        raise FileNotFoundError(f"missing: {path.relative_to(ROOT).as_posix()}")
    return path.read_text(encoding="utf-8").strip()


def source_sections(manifest: dict) -> list[tuple[str, str]]:
    """(相对路径, 正文) 按大礼包顺序。"""
    out: list[tuple[str, str]] = [
        ("README.md", read_md(ROOT / "README.md")),
        ("AGENTS.md", read_md(ROOT / "AGENTS.md")),
        ("PRD.md", read_md(ROOT / "PRD.md")),
        ("HISTORY.md", read_md(ROOT / "HISTORY.md")),
    ]
    for f in pack_ordered_skills(manifest):
        rel = str(f["path"]).replace("\\", "/")
        out.append((rel, read_md(ROOT / rel)))
    for p in history_files():
        rel = p.relative_to(ROOT).as_posix()
        out.append((rel, read_md(p)))
    return out


def build_pack_text(manifest: dict) -> str:
    parts: list[str] = []
    for _rel, body in source_sections(manifest):
        parts.append(body)
        parts.append("")
    return "\n".join(parts).rstrip() + "\n"


def verify_pack(manifest: dict, pack_text: str) -> list[str]:
    errors: list[str] = []
    sections = source_sections(manifest)
    paths = [rel for rel, _ in sections]
    for rel, n in Counter(paths).items():
        if n > 1:
            errors.append(f"duplicate section path: {rel} x{n}")
    for rel, body in sections:
        if body and body not in pack_text:
            errors.append(f"pack missing body: {rel}")
    agents = read_md(ROOT / "AGENTS.md")
    if agents:
        if pack_text.count(agents) != 1:
            errors.append(
                f"AGENTS.md body must appear exactly once (got {pack_text.count(agents)})"
            )
    if pack_text.lstrip().startswith("# 小弟-合集"):
        errors.append("pack must not start with 小弟-合集 header")
    readme = read_md(ROOT / "README.md")
    if readme and not pack_text.startswith(readme):
        errors.append("pack must start with README.md body")
    return errors


def write_pack(text: str) -> None:
    PACK_PATH.write_text(text, encoding="utf-8", newline="\n")


def main_build(*, quiet: bool = False) -> int:
    manifest = load_manifest()
    fresh = build_pack_text(manifest)
    errors = verify_pack(manifest, fresh)
    if errors:
        for e in errors:
            print(f"[bro] {e}", file=sys.stderr)
        return 1
    write_pack(fresh)
    if not quiet:
        print(f"[bro] wrote {PACK_NAME} ({len(source_sections(manifest))} sections)")
    return 0


def main_check(*, quiet: bool = False) -> int:
    manifest = load_manifest()
    fresh = build_pack_text(manifest)
    if not PACK_PATH.is_file():
        print(f"[bro] missing {PACK_NAME}; run build first.", file=sys.stderr)
        return 1
    existing = PACK_PATH.read_text(encoding="utf-8")
    errors = verify_pack(manifest, existing)
    if existing != fresh:
        errors.append(f"{PACK_NAME} stale vs current sources")
    if errors:
        for e in errors:
            print(f"[bro] {e}", file=sys.stderr)
        return 1
    if not quiet:
        print(f"[bro] {PACK_NAME} OK: {len(source_sections(manifest))} sections")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Build or verify ALL_DOCS.md")
    parser.add_argument("--check", action="store_true")
    args = parser.parse_args()
    return main_check() if args.check else main_build()


if __name__ == "__main__":
    raise SystemExit(main())
