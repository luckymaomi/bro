#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
拼根目录英文大礼包 ALL_DOCS.md：
  AGENTS → README → 技能库(core，按 manifest) → 历史任务 → PRD
抬头仅「小弟-合集」；篇与篇之间不插 ===== 分隔符。
用法：
  python scripts/build_skills_pack.py
  python scripts/build_skills_pack.py --check
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import OrderedDict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "manifest.json"
PACK_NAME = "ALL_DOCS.md"
PACK_PATH = ROOT / PACK_NAME
HISTORY_DIR = ROOT / "历史任务"
COMMON_IDS = ("AGENTS", "分身")


def load_manifest() -> dict:
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def pack_ordered_skills(manifest: dict) -> list[dict]:
    files = list(manifest.get("files") or [])
    by_id = {f["id"]: f for f in files}
    common = [by_id[i] for i in COMMON_IDS if i in by_id]
    common_ids = {f["id"] for f in common}
    others = [f for f in files if f["id"] not in common_ids]
    groups: OrderedDict[str, list[dict]] = OrderedDict()
    for f in others:
        groups.setdefault(f.get("group") or "未分组", []).append(f)
    ordered = list(common)
    for group_files in groups.values():
        ordered.extend(group_files)
    return ordered


def history_files() -> list[Path]:
    if not HISTORY_DIR.is_dir():
        return []
    return sorted(HISTORY_DIR.glob("*.md"), key=lambda p: (0 if p.name.startswith("00_") else 1, p.name))


def read_md(path: Path) -> str:
    if not path.is_file():
        raise FileNotFoundError(f"missing: {path.relative_to(ROOT).as_posix()}")
    return path.read_text(encoding="utf-8").strip()


def source_sections(manifest: dict) -> list[tuple[str, str]]:
    """(相对路径, 正文) 按大礼包顺序。"""
    out: list[tuple[str, str]] = [
        ("AGENTS.md", read_md(ROOT / "AGENTS.md")),
        ("README.md", read_md(ROOT / "README.md")),
    ]
    for f in pack_ordered_skills(manifest):
        rel = f["path"]
        out.append((rel, read_md(ROOT / rel)))
    for p in history_files():
        rel = p.relative_to(ROOT).as_posix()
        out.append((rel, read_md(p)))
    out.append(("PRD.md", read_md(ROOT / "PRD.md")))
    return out


def build_pack_text(manifest: dict) -> str:
    name = str(manifest.get("name") or "小弟").strip()
    parts: list[str] = [f"# {name}-合集", ""]
    for _rel, body in source_sections(manifest):
        parts.append(body)
        parts.append("")
    return "\n".join(parts).rstrip() + "\n"


def verify_pack(manifest: dict, pack_text: str) -> list[str]:
    errors: list[str] = []
    for rel, body in source_sections(manifest):
        # 正文须完整落入合集（允许首尾空白差异已在 read_md strip）
        if body and body not in pack_text:
            errors.append(f"pack missing body: {rel}")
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
