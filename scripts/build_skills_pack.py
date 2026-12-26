#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按 manifest 顺序把 AGENTS＋全技能拼成根目录英文合集 ALL_SKILLS.md。
避免 GitHub／外链只认 ASCII 路径时中文 core 文件名不好拉。
用法：
  python scripts/build_skills_pack.py          # 生成并自检
  python scripts/build_skills_pack.py --check  # 只自检，不写（缺或过期则失败）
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
PACK_NAME = "ALL_SKILLS.md"
PACK_PATH = ROOT / PACK_NAME
COMMON_IDS = ("AGENTS", "分身")


def marker(title: str, path: str) -> str:
    return f"===== {title}（{path}） ====="


def load_manifest() -> dict:
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def pack_ordered_files(manifest: dict) -> list[dict]:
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


def business_catalog(manifest: dict, ordered: list[dict]) -> str:
    skip = set(COMMON_IDS)
    lines: list[str] = []
    n = 0
    current_group = None
    for f in ordered:
        if f["id"] in skip or f.get("listed") is False:
            continue
        g = f.get("group") or "未分组"
        if g != current_group:
            current_group = g
            lines.append(f"〔{g}〕")
        n += 1
        lines.append(f"{n}. {f['title']}")
    return "\n".join(lines)


def resource_paths(files: list[dict]) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    for f in files:
        for p in f.get("resources") or []:
            if p not in seen:
                seen.add(p)
                out.append(p)
    return out


def build_pack_text(manifest: dict) -> str:
    ordered = pack_ordered_files(manifest)
    name = str(manifest.get("name") or "小弟").strip()
    stamp = date.today().isoformat()
    parts: list[str] = [
        f"# {name}合集",
        "",
        f"生成日期：{stamp}",
        "",
        f"静态合集文件：`{PACK_NAME}`（英文路径，便于 GitHub raw／克隆后直接打开）",
        "",
        "## 怎么用",
        "",
        "1. 克隆本仓库后加载小弟（或分身启动、加载分身，说法不挑；旧口令宝宝／宝贝等一律按小弟处理）。",
        "2. 总启时本轮实读 AGENTS、分身与 manifest，再按分身启动报法报名；点名某技能只读该篇正文。",
        "3. 已有具体任务直接办，不必先做完整总启。",
        "4. 配套模板、脚本见文末仓库相对路径；原始业务表由主人另附。",
        "",
        "## 技能目录",
        "",
        business_catalog(manifest, ordered),
        "",
        "## 本文件收录",
        "",
    ]
    for i, f in enumerate(ordered, start=1):
        parts.append(f"{i}. 〔{f.get('group') or ''}〕{f['title']} —— {marker(f['title'], f['path'])}")
    parts.append("")
    parts.append("## 配套资源")
    parts.append("")
    paths = resource_paths(ordered)
    if paths:
        for p in paths:
            parts.append(f"- {p}")
    else:
        parts.append("本文件收录篇未另列配套资源。")
    parts.append("")
    for f in ordered:
        path = ROOT / f["path"]
        if not path.is_file():
            raise FileNotFoundError(f"缺少技能正文：{f['path']}")
        body = path.read_text(encoding="utf-8").strip()
        parts.append(marker(f["title"], f["path"]))
        parts.append("")
        parts.append(body)
        parts.append("")
    return "\n".join(parts).rstrip() + "\n"


def extract_markers(text: str) -> set[str]:
    return set(re.findall(r"^===== .+?（(.+?)） =====\s*$", text, flags=re.M))


def verify_pack(manifest: dict, pack_text: str) -> list[str]:
    ordered = pack_ordered_files(manifest)
    expected = {f["path"] for f in ordered}
    found = extract_markers(pack_text)
    missing = sorted(expected - found)
    extra = sorted(found - expected)
    errors: list[str] = []
    if missing:
        errors.append("合集缺少篇：" + ", ".join(missing))
    if extra:
        errors.append("合集多出篇：" + ", ".join(extra))
    return errors


def write_pack(text: str) -> None:
    PACK_PATH.write_text(text, encoding="utf-8", newline="\n")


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
        print(f"[bro] wrote {PACK_NAME} ({len(pack_ordered_files(manifest))} files)")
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
        errors.append(f"{PACK_NAME} stale vs current manifest/skills")
    if errors:
        for e in errors:
            print(f"[bro] {e}", file=sys.stderr)
        return 1
    if not quiet:
        print(f"[bro] {PACK_NAME} OK: {len(pack_ordered_files(manifest))} files")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Build or verify ALL_SKILLS.md")
    parser.add_argument("--check", action="store_true", help="Only verify existing pack is complete and current enough.")
    args = parser.parse_args()
    return main_check() if args.check else main_build()


if __name__ == "__main__":
    raise SystemExit(main())
