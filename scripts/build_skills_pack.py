#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
拼根目录英文大礼包 ALL_DOCS.md：
  AGENTS → README → 技能库(core，按 manifest) → 历史任务 → PRD
无「怎么用／目录／配套资源」长前言；篇与篇用 ===== 标题（路径） ===== 切开。
用法：
  python scripts/build_skills_pack.py
  python scripts/build_skills_pack.py --check
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import OrderedDict
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "manifest.json"
PACK_NAME = "ALL_DOCS.md"
PACK_PATH = ROOT / PACK_NAME
HISTORY_DIR = ROOT / "历史任务"
COMMON_IDS = ("AGENTS", "分身")


def marker(title: str, path: str) -> str:
    return f"===== {title}（{path}） ====="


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
    files = sorted(HISTORY_DIR.glob("*.md"), key=lambda p: (0 if p.name.startswith("00_") else 1, p.name))
    return files


def read_md(path: Path) -> str:
    if not path.is_file():
        raise FileNotFoundError(f"missing: {path.relative_to(ROOT).as_posix()}")
    return path.read_text(encoding="utf-8").strip()


def append_section(parts: list[str], title: str, rel: str, body: str) -> None:
    parts.append(marker(title, rel))
    parts.append("")
    parts.append(body)
    parts.append("")


def expected_paths(manifest: dict) -> list[str]:
    paths = ["AGENTS.md", "README.md"]
    for f in pack_ordered_skills(manifest):
        paths.append(f["path"])
    for p in history_files():
        paths.append(p.relative_to(ROOT).as_posix())
    paths.append("PRD.md")
    return paths


def build_pack_text(manifest: dict) -> str:
    stamp = date.today().isoformat()
    name = str(manifest.get("name") or "小弟").strip()
    parts: list[str] = [
        f"# {name}文档大礼包",
        "",
        f"生成日期：{stamp}",
        "",
        f"文件：`{PACK_NAME}`",
        "",
        "顺序：AGENTS → README → 技能库 → 历史任务 → PRD",
        "",
    ]

    # 1. AGENTS
    append_section(parts, "AGENTS", "AGENTS.md", read_md(ROOT / "AGENTS.md"))

    # 2. README
    append_section(parts, "README", "README.md", read_md(ROOT / "README.md"))

    # 3. 技能库
    parts.append("## 技能库")
    parts.append("")
    for f in pack_ordered_skills(manifest):
        rel = f["path"]
        append_section(parts, f["title"], rel, read_md(ROOT / rel))

    # 4. 历史任务
    parts.append("## 历史任务")
    parts.append("")
    hist = history_files()
    if not hist:
        parts.append("（无历史任务篇）")
        parts.append("")
    else:
        for p in hist:
            rel = p.relative_to(ROOT).as_posix()
            title = p.stem
            append_section(parts, title, rel, read_md(p))

    # 5. PRD
    parts.append("## PRD")
    parts.append("")
    append_section(parts, "PRD", "PRD.md", read_md(ROOT / "PRD.md"))

    return "\n".join(parts).rstrip() + "\n"


def extract_markers(text: str) -> set[str]:
    return set(re.findall(r"^===== .+?（(.+?)） =====\s*$", text, flags=re.M))


def verify_pack(manifest: dict, pack_text: str) -> list[str]:
    expected = set(expected_paths(manifest))
    found = extract_markers(pack_text)
    missing = sorted(expected - found)
    extra = sorted(found - expected)
    errors: list[str] = []
    if missing:
        errors.append("pack missing: " + ", ".join(missing))
    if extra:
        errors.append("pack extra: " + ", ".join(extra))
    return errors


def write_pack(text: str) -> None:
    PACK_PATH.write_text(text, encoding="utf-8", newline="\n")
    # 旧英文名保留短跳转，避免外链仍指 ALL_SKILLS.md 时摸空
    (ROOT / "ALL_SKILLS.md").write_text(
        f"# Moved\n\nUse `{PACK_NAME}` (full docs pack: AGENTS + README + skills + history + PRD).\n",
        encoding="utf-8",
        newline="\n",
    )


def _strip_stamp(s: str) -> str:
    return re.sub(r"^生成日期：.*$", "生成日期：_", s, flags=re.M)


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
        print(f"[bro] wrote {PACK_NAME} ({len(expected_paths(manifest))} sections)")
    return 0


def main_check(*, quiet: bool = False) -> int:
    manifest = load_manifest()
    fresh = build_pack_text(manifest)
    if not PACK_PATH.is_file():
        print(f"[bro] missing {PACK_NAME}; run build first.", file=sys.stderr)
        return 1
    existing = PACK_PATH.read_text(encoding="utf-8")
    errors = verify_pack(manifest, existing)
    if _strip_stamp(existing) != _strip_stamp(fresh):
        errors.append(f"{PACK_NAME} stale vs current sources")
    if errors:
        for e in errors:
            print(f"[bro] {e}", file=sys.stderr)
        return 1
    if not quiet:
        print(f"[bro] {PACK_NAME} OK: {len(expected_paths(manifest))} sections")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Build or verify ALL_DOCS.md")
    parser.add_argument("--check", action="store_true")
    args = parser.parse_args()
    return main_check() if args.check else main_build()


if __name__ == "__main__":
    raise SystemExit(main())
