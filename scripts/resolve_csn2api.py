#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""定位本机 csn2api 仓根：不写死路径。"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path

BRO_ROOT = Path(__file__).resolve().parents[1]
TOOL_DIRS = {
    "flight-detail": "public/tool/app/http-flight-detail-helper",
    "flight-stats": "public/tool/app/http-flight-stats-helper",
    "lock-entry": "public/tool/app/http-lock-entry-helper",
}


def _looks_like_csn2api(root: Path) -> bool:
    return (root / "public" / "tool" / "app").is_dir() and (
        (root / "public" / "tool" / "app" / "http-flight-detail-helper").is_dir()
        or (root / "public" / "tool" / "app" / "http-flight-stats-helper").is_dir()
    )


def candidate_roots() -> list[Path]:
    found: list[Path] = []
    env = os.environ.get("BRO_CSN2API_ROOT", "").strip()
    if env:
        found.append(Path(env).expanduser())
    # 同级：.../CSG/bro → .../CSG/csn2api
    sibling = BRO_ROOT.parent / "csn2api"
    found.append(sibling)
    # 再上一层偶发：repository/csn2api
    found.append(BRO_ROOT.parent.parent / "csn2api")
    # 本机可选锚点（不入库）：bro/_local/csn2api_root.txt 一行路径
    anchor = BRO_ROOT / "_local" / "csn2api_root.txt"
    if anchor.is_file():
        line = anchor.read_text(encoding="utf-8").strip().splitlines()
        if line and line[0].strip():
            found.append(Path(line[0].strip()).expanduser())
    # 去重保序
    uniq: list[Path] = []
    seen: set[str] = set()
    for p in found:
        key = str(p.resolve()) if p.exists() else str(p)
        if key in seen:
            continue
        seen.add(key)
        uniq.append(p)
    return uniq


def resolve_csn2api_root() -> Path:
    for cand in candidate_roots():
        try:
            resolved = cand.resolve()
        except OSError:
            continue
        if _looks_like_csn2api(resolved):
            return resolved
    tried = " | ".join(str(p) for p in candidate_roots())
    raise FileNotFoundError(
        "未找到 csn2api 仓。已试："
        + tried
        + "。可设环境变量 BRO_CSN2API_ROOT，或在 bro/_local/csn2api_root.txt 写一行路径，或把仓放在与 bro 同级的 csn2api。"
    )


def resolve_tool_app(tool: str, root: Path | None = None) -> Path:
    if tool not in TOOL_DIRS:
        raise KeyError(f"未知工具键：{tool}；可选：{', '.join(TOOL_DIRS)}")
    base = root or resolve_csn2api_root()
    path = base / TOOL_DIRS[tool]
    if not path.is_dir():
        raise FileNotFoundError(f"csn2api 内未找到工具目录：{path}")
    return path


def main() -> None:
    parser = argparse.ArgumentParser(description="解析 csn2api 仓根与工具目录")
    parser.add_argument("--tool", default="", help="flight-detail / flight-stats / lock-entry")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    root = resolve_csn2api_root()
    payload = {"ok": True, "root": str(root), "tool": args.tool or None, "app": None}
    if args.tool:
        payload["app"] = str(resolve_tool_app(args.tool, root))
    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(payload["root"])
        if payload["app"]:
            print(payload["app"])


if __name__ == "__main__":
    main()
