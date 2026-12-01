#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""技术等级变更月度统计：块一当月关注码新生效；块二去年同月转机型取消待遇。"""

from __future__ import annotations

import argparse
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PLAIN_CODES = {"FOA1", "FOB", "FOC", "FOD", "CAPB", "CAPE"}
CAPT_LEVELS = {"B", "C"}


def as_date(v: Any) -> Optional[date]:
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        # Excel serial via openpyxl usually already datetime; skip raw serials
        return None
    s = str(v).strip().replace("/", "-")
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m2 = re.match(r"^(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m2:
        return date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3)))
    return None


def norm_emp(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).strip()
    if s.endswith(".0") and s.replace(".", "", 1).isdigit():
        return s[:-2]
    return s


def header_map(row: Iterable[Any]) -> dict[str, int]:
    out: dict[str, int] = {}
    for i, c in enumerate(row):
        if c is None:
            continue
        key = str(c).strip().replace("\n", "")
        if key and key not in out:
            out[key] = i
    return out


def col(hm: dict[str, int], *names: str) -> int:
    for n in names:
        if n in hm:
            return hm[n]
    for n in names:
        for k, i in hm.items():
            if n == k or n in k:
                return i
    raise KeyError(f"缺少列: {names}")


def is_watch(code: str, level: str) -> bool:
    c = (code or "").strip().upper()
    lv = (level or "").strip().upper()
    if c in PLAIN_CODES:
        return True
    return c == "CAPT" and lv in CAPT_LEVELS


def parse_month(s: str) -> tuple[int, int]:
    s = s.strip().replace("/", "-")
    m = re.match(r"^(\d{4})-(\d{1,2})$", s)
    if not m:
        raise SystemExit("统计月格式用 YYYY-MM，如 2026-01")
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12:
        raise SystemExit("月份无效")
    return y, mo


def load_export(path: Path):
    wb = load_workbook(path, read_only=True, data_only=False)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise SystemExit("技术等级导出为空")
    hm = header_map(rows[0])
    i_emp = col(hm, "员工号")
    i_nm = col(hm, "姓名")
    i_code = col(hm, "技术等级代码")
    # 技术等级名：避免误命中「技术等级代码」
    i_gname = hm.get("技术等级")
    if i_gname is None:
        for k, i in hm.items():
            if k == "技术等级" or (k.startswith("技术等级") and "代码" not in k):
                i_gname = i
                break
    if i_gname is None:
        raise SystemExit("缺少列: 技术等级")
    i_lvl = col(hm, "水平等级")
    i_ac = col(hm, "机型")
    i_eff = col(hm, "生效日期")
    records = []
    for r in rows[1:]:
        if r is None or r[i_emp] is None:
            continue
        records.append(
            {
                "emp": norm_emp(r[i_emp]),
                "name": str(r[i_nm] or "").strip(),
                "code": str(r[i_code] or "").strip().upper(),
                "gname": str(r[i_gname] or "").strip(),
                "level": str(r[i_lvl] or "").strip().upper(),
                "ac": str(r[i_ac] or "").strip(),
                "eff": as_date(r[i_eff]),
            }
        )
    return records


def block1(records, year: int, month: int):
    # 教员续期：777 上同码同水平、生效日早于本段 → 剔；A→B/C 首次升档保留
    hist: dict[tuple[str, str, str], list[date]] = {}
    for r in records:
        if r["ac"] != "777" or not r["eff"]:
            continue
        if r["code"] == "CAPT" and r["level"] in CAPT_LEVELS:
            key = (r["emp"], "CAPT", r["level"])
            hist.setdefault(key, []).append(r["eff"])

    raw = []
    for r in records:
        if r["ac"] != "777" or not r["eff"]:
            continue
        if r["eff"].year != year or r["eff"].month != month:
            continue
        if not is_watch(r["code"], r["level"]):
            continue
        raw.append(r)

    kept = []
    dropped = []
    for r in raw:
        if r["code"] == "CAPT" and r["level"] in CAPT_LEVELS:
            prior = [d for d in hist.get((r["emp"], "CAPT", r["level"]), []) if d < r["eff"]]
            if prior:
                dropped.append(r)
                continue
        kept.append(r)

    kept.sort(key=lambda x: (x["eff"], x["emp"]))
    dropped.sort(key=lambda x: (x["eff"], x["emp"]))
    return kept, dropped, raw


def block2(shili: Path, year: int, month: int):
    wb = load_workbook(shili, read_only=True, data_only=True)
    if "一二检进度" not in wb.sheetnames:
        wb.close()
        raise SystemExit("实力表缺少工作表「一二检进度」")
    ws = wb["一二检进度"]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return []
    hm = header_map(rows[0])
    i_emp = col(hm, "员工号")
    i_nm = col(hm, "姓名")
    i_zh = col(hm, "转机型开始时间")
    target_y = year - 1
    out = []
    for r in rows[1:]:
        if r is None or r[i_emp] is None:
            continue
        zh = as_date(r[i_zh])
        if not zh:
            continue
        if zh.year == target_y and zh.month == month:
            out.append(
                {
                    "emp": norm_emp(r[i_emp]),
                    "name": str(r[i_nm] or "").strip(),
                    "zh": zh,
                    "status": "取消待遇",
                }
            )
    out.sort(key=lambda x: (x["zh"], x["emp"]))
    return out


_THIN = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
_CENTER = Alignment(horizontal="center", vertical="center")
_FONT_HDR = Font(name="方正黑体_GBK", size=12)
_FONT_BODY = Font(name="方正仿宋_GBK", size=12)
_FONT_EMPTY = Font(name="方正仿宋_GBK", size=11)
_FONT_STAMP = Font(name="方正仿宋_GBK", size=12)
_YELLOW = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
_DATE_FMT = "yyyy/m/d"


def _style_cell(cell, font, with_border=True):
    cell.font = font
    cell.alignment = _CENTER
    if with_border:
        cell.border = _THIN


def write_xlsx(
    path: Path,
    kept,
    cancel_rows,
    *,
    month: int,
    stamp: Optional[date] = None,
):
    """按历史「南货航N月技术等级变更信息」版式出表（框线、字体、右上日期戳、块二黄底状态、空则N月暂无）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "技术等级变更"

    headers1 = ["员工号", "姓名", "技术等级代码", "技术等级", "水平等级", "机型", "生效日期"]
    for c, h in enumerate(headers1, 1):
        cell = ws.cell(1, c, h)
        _style_cell(cell, _FONT_HDR)
    stamp_d = stamp or date.today()
    stamp_cell = ws.cell(1, 8, int(stamp_d.strftime("%Y%m%d")))
    stamp_cell.font = _FONT_STAMP
    stamp_cell.alignment = _CENTER

    for i, r in enumerate(kept, 2):
        lvl = r["level"] if r["code"] == "CAPT" and r["level"] else None
        vals = [r["emp"], r["name"], r["code"], r["gname"], lvl, "777", r["eff"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(i, c, v)
            _style_cell(cell, _FONT_BODY)
            if c == 7 and isinstance(v, date):
                cell.number_format = _DATE_FMT

    # 空一行后块二
    hdr2_row = len(kept) + 3
    headers2 = ["员工号", "姓名", "转机型开始时间", "状态"]
    for c, h in enumerate(headers2, 1):
        cell = ws.cell(hdr2_row, c, h)
        _style_cell(cell, _FONT_BODY)
        if h == "状态":
            cell.fill = _YELLOW

    if cancel_rows:
        for j, r in enumerate(cancel_rows):
            row = hdr2_row + 1 + j
            vals = [r["emp"], r["name"], r["zh"], r["status"]]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(row, c, v)
                _style_cell(cell, _FONT_BODY)
                if c == 3 and isinstance(v, date):
                    cell.number_format = _DATE_FMT
    else:
        row = hdr2_row + 1
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        cell = ws.cell(row, 1, f"{month}月暂无")
        cell.font = _FONT_EMPTY
        cell.alignment = _CENTER
        for c in range(1, 5):
            ws.cell(row, c).border = _THIN
            ws.cell(row, c).alignment = _CENTER

    widths = {1: 15.625, 2: 29.0, 3: 15.625, 4: 13.0, 5: 13.0, 6: 13.0, 7: 15.625, 8: 12.0}
    for i, w in widths.items():
        ws.column_dimensions[get_column_letter(i)].width = w

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def default_out_name(year: int, month: int) -> str:
    return f"南货航{month}月技术等级变更信息.xlsx"


def main():
    ap = argparse.ArgumentParser(description="技术等级变更月度统计")
    ap.add_argument("--month", required=True, help="统计月 YYYY-MM")
    ap.add_argument("--export", required=True, help="技术等级导出 xlsx")
    ap.add_argument("--shili", required=True, help="飞行实力表 xlsx（含一二检进度）")
    ap.add_argument("--out", default="", help="输出路径；默认 南货航{{M}}月技术等级变更信息.xlsx")
    ap.add_argument(
        "--stamp",
        default="",
        help="右上角日期戳 YYYYMMDD；默认今天",
    )
    ap.add_argument("--dry-run", action="store_true", help="只预检，不写文件")
    args = ap.parse_args()

    year, month = parse_month(args.month)
    export = Path(args.export)
    shili = Path(args.shili)
    if not export.is_file():
        raise SystemExit(f"找不到技术等级导出: {export}")
    if not shili.is_file():
        raise SystemExit(f"找不到实力表: {shili}")

    stamp = None
    if args.stamp:
        stamp = datetime.strptime(args.stamp.strip(), "%Y%m%d").date()

    records = load_export(export)
    kept, dropped, raw = block1(records, year, month)
    cancel_rows = block2(shili, year, month)

    print(f"统计月 {year}-{month:02d}")
    print(f"块一 原始命中 {len(raw)}；教员续期剔除 {len(dropped)}；实报 {len(kept)}")
    for r in dropped:
        print(f"  剔教员续期 {r['emp']} {r['name']} CAPT/{r['level']} {r['eff']}")
    for r in kept:
        print(f"  报 {r['emp']} {r['name']} {r['code']}/{r['level'] or '-'} {r['eff']}")
    print(f"块二 取消待遇 {len(cancel_rows)}")
    for r in cancel_rows:
        print(f"  {r['emp']} {r['name']} {r['zh']} {r['status']}")

    if args.dry_run:
        print("dry-run：未写文件")
        return

    out = Path(args.out) if args.out else Path.cwd() / default_out_name(year, month)
    write_xlsx(out, kept, cancel_rows, month=month, stamp=stamp)
    print(f"已写 {out}")


if __name__ == "__main__":
    main()
