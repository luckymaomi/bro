#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""核对 core/liyu.md「细则听哪篇」是否挂得上 manifest.json 技能名（或白名单）。"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LIYU = ROOT / "core" / "liyu.md"
MANIFEST = ROOT / "manifest.json"

# 非技能出处：允许单独出现，或与技能名并列
ALLOW_NON_SKILL = {
    "本篇",
    "无具体指向",
    "无具体指向（本篇）",
    "同上",
    "PRD",
    "PRD.md",
    "学手册",
    "业务偏离表",
}

# 口语短称 → manifest.title
ALIASES = {
    "天梯榜": "飞行部人员天梯榜",
    "天梯榜名单": "飞行部人员天梯榜",
    "俚语": "俚语",
    "liyu": "俚语",
}


def strip_paren(s: str) -> str:
    """去掉用途括号：数据分析大师（统计动手）→ 数据分析大师"""
    return re.sub(r"[（(][^）)]*[）)]", "", s).strip()


def split_pointers(cell: str) -> list[str]:
    cell = cell.strip()
    if not cell or cell == "—":
        return []
    parts = re.split(r"[；;／/、]|(?<=\S)\s*／\s*", cell)
    out: list[str] = []
    for p in parts:
        p = p.strip()
        if not p or p == "—":
            continue
        out.append(p)
    return out


def normalize_token(raw: str, titles: set[str], title_by_lower: dict[str, str]) -> tuple[str, str]:
    """返回 (规范名或原文, 状态: ok|allow|bad)"""
    t = raw.strip()
    if not t:
        return t, "ok"
    # 无具体指向（本篇）整段
    if t in ALLOW_NON_SKILL or strip_paren(t) in ALLOW_NON_SKILL:
        return t, "allow"
    if t.startswith("PRD"):
        return t, "allow"
    core = strip_paren(t)
    if core in ALLOW_NON_SKILL:
        return core, "allow"
    if core in ALIASES:
        core = ALIASES[core]
    if core in titles:
        return core, "ok"
    # 模糊匹配 title
    low = core.lower()
    if low in title_by_lower:
        return title_by_lower[low], "ok"
    return t, "bad"


def find_pointer_tables(text: str) -> list[tuple[int, list[str], list[list[str]]]]:
    """找出含「细则听哪篇」的表：(起始行号, 表头, 数据行单元格列表)"""
    lines = text.splitlines()
    tables: list[tuple[int, list[str], list[list[str]]]] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        if not line.strip().startswith("|"):
            i += 1
            continue
        # header
        header_cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if i + 1 >= len(lines) or not re.match(r"^\|[\s\-:|]+\|$", lines[i + 1].strip()):
            i += 1
            continue
        if "细则听哪篇" not in header_cells:
            i += 1
            continue
        rows: list[list[str]] = []
        j = i + 2
        while j < len(lines) and lines[j].strip().startswith("|"):
            if re.match(r"^\|[\s\-:|]+\|$", lines[j].strip()):
                j += 1
                continue
            cells = [c.strip() for c in lines[j].strip().strip("|").split("|")]
            rows.append(cells)
            j += 1
        tables.append((i + 1, header_cells, rows))
        i = j
    return tables


def main() -> int:
    if not LIYU.is_file() or not MANIFEST.is_file():
        print(f"[bro] missing {LIYU} or {MANIFEST}", file=sys.stderr)
        return 2

    files = json.loads(MANIFEST.read_text(encoding="utf-8")).get("files", [])
    titles = {f.get("title", "").strip() for f in files if f.get("title")}
    title_by_lower = {t.lower(): t for t in titles}

    text = LIYU.read_text(encoding="utf-8")
    tables = find_pointer_tables(text)
    if not tables:
        print("[bro] no tables with 细则听哪篇 found", file=sys.stderr)
        return 2

    bad: list[str] = []
    checked = 0
    for line_no, header, rows in tables:
        try:
            idx = header.index("细则听哪篇")
        except ValueError:
            continue
        for row in rows:
            if idx >= len(row):
                continue
            term = row[0] if row else "?"
            for raw in split_pointers(row[idx]):
                checked += 1
                name, status = normalize_token(raw, titles, title_by_lower)
                if status == "bad":
                    bad.append(f"L{line_no} 词条「{term}」→ 「{raw}」(规范试探「{name}」) 对不上 manifest.title／白名单")

    print(f"[bro] liyu pointer check: tables={len(tables)} tokens={checked}")
    if bad:
        print("[bro] FAIL:")
        for b in bad:
            print(f"  - {b}")
        return 1
    print("[bro] OK: all 细则听哪篇 tokens map to manifest titles or allowlist")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
