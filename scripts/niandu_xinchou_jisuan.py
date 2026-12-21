# -*- coding: utf-8 -*-
"""年度薪酬计算：按统计窗生成空勤技术聘职月数（延后一个月＋对日保护）。

用法示例：
  python scripts/niandu_xinchou_jisuan.py ^
    --window-start 2025-12 ^
    --form "C:/Users/.../空勤人员飞行时间及技术聘职统计（202512-202611）.xlsx" ^
    --grade "C:/Users/.../技术等级.xlsx" ^
    --shili "C:/Users/.../南货航飞行实力表20261211.xlsx" ^
    --out "空勤技术聘职拟填_202512至202611.xlsx" ^
    --floor-override "C:/Users/.../待确认原机型技术等级_空月名单_....xlsx"
"""
from __future__ import annotations

import argparse
import calendar
import re
from collections import Counter, defaultdict
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


def eid(v) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def pd(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if not v:
        return None
    try:
        return datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
    except Exception:
        return None


def num(v) -> int:
    if v is None or v == "":
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    try:
        return int(float(str(v).strip()))
    except Exception:
        return 0


def add_months(d: date, n: int) -> date:
    y = d.year + (d.month - 1 + n) // 12
    m = (d.month - 1 + n) % 12 + 1
    return date(y, m, 1)


def last_day(y: int, m: int) -> date:
    return date(y, m, calendar.monthrange(y, m)[1])


def protect_end_ann(start: date, years: int) -> date:
    try:
        return date(start.year + years, start.month, start.day) - timedelta(days=1)
    except ValueError:
        return last_day(start.year + years, start.month)


def parse_ym(s: str) -> date:
    y, m = s.strip().split("-")
    return date(int(y), int(m), 1)


def parse_floor_text(text):
    if text is None or str(text).strip() == "":
        return None
    s = str(text).strip()
    if s in ("不可追溯", "不具备", "无"):
        return None
    if "教员" in s:
        return "教员"
    # E／F 类机长按教员（与 CAPE／CAPF 一致）
    if re.search(r"[EF]类机长", s, re.I) or re.search(r"CAP[EF]\b", s, re.I):
        return "教员"
    if "机长" in s:
        return "机长"
    if "A1" in s or "A2" in s or re.search(r"A类副", s):
        return "A"
    if re.search(r"B类副", s):
        return "B"
    if re.search(r"C类副", s):
        return "C"
    if re.search(r"D类副", s):
        return "D"
    return None


FO_ORDER = {"A": 1, "B": 2, "C": 3, "D": 4}
COARSE = {
    "A": "副驾驶、领通机",
    "B": "副驾驶、领通机",
    "C": "副驾驶、领通机",
    "D": "副驾驶、领通机",
    "机长": "责任机长",
    "教员": "飞行教员",
}


def is_foreign_name(name) -> bool:
    """外籍：姓名含拉丁字母（非纯中文名）。"""
    if not name:
        return False
    s = str(name).strip()
    return any(("A" <= c <= "Z") or ("a" <= c <= "z") for c in s)


def exclude_reason(unit, name, row_blob: str = ""):
    """返聘／借调／外籍／表上无需统计 → 不用统计。返回原因字符串或 None。"""
    u = str(unit or "")
    if "返聘" in u:
        return "返聘"
    if "借" in u:
        return "借调"
    if is_foreign_name(name):
        return "外籍"
    if "无需" in (row_blob or ""):
        return "表标无需统计"
    return None


def detect_form_map(ws) -> dict:
    """Locate columns by header names; fall back to 2025.12–2026.11 layout."""
    header_row = 1
    headers = {}
    for r in range(1, 6):
        for c in range(1, 40):
            v = ws.cell(r, c).value
            if v is None:
                continue
            headers[str(v).strip()] = (r, c)
        if any("工号" in k or k == "员工号" for k in headers):
            header_row = r
            break

    def find(*names, default=None):
        for n in names:
            if n in headers and headers[n][0] == header_row:
                return headers[n][1]
        for k, (hr, c) in headers.items():
            if hr != header_row:
                continue
            for n in names:
                if n in k:
                    return c
        return default

    cmap = {
        "header_row": header_row,
        "eid": find("员工号", "工号", default=2),
        "name": find("姓名", default=3),
        "note": find("特殊情况备注", default=8),
        "unit": find("原单位", default=None),
        "s1m": find("分段1-月数", default=10),
        "s1g": find("分段1-技术聘职/岗级/薪级", "分段1-技术聘职", default=11),
        "s2m": find("分段2（如有）-月数", "分段2-月数", default=12),
        "s2g": find("分段2（如有）-技术聘职/岗级/薪级", "分段2-技术聘职", default=13),
        "s3m": find("分段3（如有）-月数", "分段3-月数", default=14),
        "s3g": find("分段3（如有）-技术聘职/岗级/薪级", "分段3-技术聘职", default=15),
        "A": find("A类副驾驶", default=16),
        "B": find("B类副驾驶", default=17),
        "C": find("C类副驾驶", default=18),
        "D": find("D类副驾驶", default=19),
        "Z": find("Z类机长", default=20),
        "机长": find("机长", default=21),
        "教员": find("飞行教员", default=22),
        "total": find("总计在职", default=23),
    }
    return cmap


def load_zhuan(path: Path):
    wb = load_workbook(path, data_only=True)
    ws = wb["执照划转"]
    rows = list(ws.iter_rows(values_only=True))
    h = list(rows[0])
    idx = {x: i for i, x in enumerate(h)}
    out = {}
    for r in rows[1:]:
        e = eid(r[idx["员工号"]])
        if not e:
            continue
        out[e] = dict(
            name=r[idx["姓名"]],
            t0=pd(r[idx["转机型理论开始日期"]]),
            narrow_raw=r[idx["窄体机技术等级"]],
            narrow=parse_floor_text(r[idx["窄体机技术等级"]]),
            unit=r[idx["原单位"]],
            tech=r[idx["技术等级"]],
        )
    wb.close()
    return out


def load_grades(path: Path):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    h = list(next(it))
    idx = {x: i for i, x in enumerate(h)}
    g777 = defaultdict(list)
    gnon = defaultdict(list)
    for r in it:
        e = eid(r[idx["员工号"]])
        ac = str(r[idx["机型"]] or "")
        st = pd(r[idx["生效日期"]])
        if not e or not st:
            continue
        rec = dict(
            code=str(r[idx["技术等级代码"]] or "").upper(),
            start=st,
            end=pd(r[idx["失效日期"]]),
            name=str(r[idx["技术等级"]] or ""),
        )
        if "777" in ac:
            g777[e].append(rec)
        else:
            gnon[e].append(rec)
    wb.close()
    return g777, gnon


def best_non777_before(gnon, e, t0):
    before = [s for s in gnon.get(e, []) if s["start"] and s["start"] <= t0]
    if not before:
        return None, None

    def rank(code):
        c = (code or "").upper()
        if c in ("CAPT", "CAPE", "CAPF"):
            return (100, "教员")
        if c.startswith("CAP") and c != "CAPZ":
            return (90, "机长")
        if c == "CAPZ":
            return (80, "机长")
        if c in ("FOD", "FOD1", "FOD2"):
            return (4, "D")
        if c == "FOC":
            return (3, "C")
        if c == "FOB":
            return (2, "B")
        if c in ("FOA1", "FOA2"):
            return (1, "A")
        return (-1, None)

    best = max(before, key=lambda s: rank(s["code"])[0])
    bucket, _ = rank(best["code"])[1], None
    b = rank(best["code"])[1]
    return b, f"{best['name']}/{best['code']}/{best['start']}"


def active(segs, day):
    act = [s for s in segs if s["start"] <= day and (s["end"] is None or s["end"] >= day)]
    return sorted(act, key=lambda s: s["start"])[-1] if act else None


def code_to_bucket(code):
    """系统技术等级代码 → 聘职细桶（无保护叠加）。"""
    if not code:
        return None
    c = str(code).upper()
    if c in ("FOA1", "FOA2", "S/T", "ST"):
        return "A"
    if c == "FOB":
        return "B"
    if c == "FOC":
        return "C"
    if c in ("FOD", "FOD1", "FOD2", "FOE"):
        return "D"
    if c in ("CAPT", "CAPE", "CAPF"):
        return "教员"
    if c == "CAPZ":
        return "D"
    if c.startswith("CAP") or c == "RCAP":
        return "机长"
    return None


def month_bucket(code, protect, floor):
    """777 码＋保护叠加。保护期内空档／学员／CAPZ／低于地板 → 抬到地板。"""
    if protect and floor in ("教员", "机长"):
        if code is None or code in ("S/T", "ST", "CAPZ") or (code or "").startswith("FO"):
            return floor
        if code in ("CAPT", "CAPE", "CAPF"):
            return "教员"
        if code and code.startswith("CAP") and code != "CAPZ":
            return "机长"
    # 副驾改装：保护期内无777档／学员 → 直接地板（修刘丹类全空）
    if protect and floor in ("A", "B", "C", "D"):
        if code is None or code in ("S/T", "ST"):
            return floor
    b = code_to_bucket(code)
    if protect and floor in ("A", "B", "C", "D") and b in ("A", "B", "C", "D"):
        if FO_ORDER.get(b, 0) < FO_ORDER.get(floor, 0):
            b = floor
    return b


def fill_month_bucket(e, day, t0, pe, floor, missing, g777, gnon):
    """单月聘职桶：777（含保护）→ 非777当月档 → 改装前／保护内地板兜底。

    目标：非「缺原机型且两边都无档」时尽量每人窗内满12（对齐去年习惯）。
    """
    seg777 = active(g777.get(e, []), day)
    code = seg777["code"] if seg777 else None
    protect = bool(t0 and pe and floor and not missing and t0 <= day <= pe)
    b = month_bucket(code, protect, None if missing else floor)
    if b:
        return b
    # 无777有效档：用当月末仍有效的非777段（年中进改装前补满）
    seg_n = active(gnon.get(e, []), day)
    if seg_n:
        b = code_to_bucket(seg_n["code"])
        if b:
            return b
    # 改装已定地板：理论开始前空档、或保护期内仍空 → 按地板（须有原机型）
    if floor and not missing and t0 and (day < t0 or protect):
        return floor
    return None


def compress_left(months_buckets):
    """months_buckets: list of fine buckets length 12 -> up to 3 coarse segments."""
    coarse = []
    for b in months_buckets:
        g = COARSE.get(b)
        if not g:
            continue
        if coarse and coarse[-1][1] == g:
            coarse[-1] = (coarse[-1][0] + 1, g)
        else:
            coarse.append((1, g))
    # if more than 3 segments, merge overflow into last (rare)
    while len(coarse) > 3:
        a, b = coarse[-2], coarse[-1]
        if a[1] == b[1]:
            coarse[-2] = (a[0] + b[0], a[1])
            coarse.pop()
        else:
            # keep first two, merge rest into third with majority label of rest
            rest = coarse[2:]
            total = sum(x[0] for x in rest)
            label = Counter({x[1]: x[0] for x in rest}).most_common(1)[0][0]
            coarse = coarse[:2] + [(total, label)]
    while len(coarse) < 3:
        coarse.append((0, None))
    return coarse


def load_floor_overrides(path: Path | None) -> dict[str, str]:
    """主人确认的原机型最高档：工号 → 原文（如 A320+A2类副驾驶）。"""
    if not path:
        return {}
    wb = load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    headers = [str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
    col_eid = col_raw = None
    for i, h in enumerate(headers):
        if h in ("员工号", "工号"):
            col_eid = i
        if "原窄体" in h or "窄体机" in h or "原机型" in h or h in ("原窄体机最高技术等级",):
            col_raw = i
    if col_eid is None or col_raw is None:
        # 兜底：待确认名单固定列 B=工号、E=等级
        col_eid, col_raw = 1, 4
    out: dict[str, str] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        e = eid(row[col_eid] if col_eid < len(row) else None)
        raw = row[col_raw] if col_raw < len(row) else None
        if not e or raw is None or str(raw).strip() == "":
            continue
        out[e] = str(raw).strip()
    wb.close()
    return out


def resolve_floor(zhuan_row, gnon, e, overrides: dict | None = None):
    if overrides and e in overrides:
        raw = overrides[e]
        f = parse_floor_text(raw)
        if f:
            return f, "主人确认", raw, False
    if not zhuan_row:
        return None, "无划转", None, False
    t0 = zhuan_row.get("t0")
    if zhuan_row.get("narrow"):
        return zhuan_row["narrow"], "实力表", zhuan_row.get("narrow_raw"), False
    if t0:
        f, brief = best_non777_before(gnon, e, t0)
        if f:
            return f, "导出还原", brief, False
        return None, "缺原机型", None, True
    return None, "非改装无理论开始", None, False


def compute_person(e, zhuan, g777, gnon, window_start: date, overrides: dict | None = None):
    z = zhuan.get(e)
    floor, floor_src, floor_detail, missing = resolve_floor(z, gnon, e, overrides)
    t0 = z.get("t0") if z else None
    years = 2 if floor in ("A", "B", "C", "D") else (1 if floor in ("教员", "机长") else None)
    pe = protect_end_ann(t0, years) if t0 and years else None
    buckets = []
    for i in range(12):
        ym = add_months(window_start, i)
        prev = add_months(ym, -1)
        day = last_day(prev.year, prev.month)
        b = fill_month_bucket(e, day, t0, pe, floor, missing, g777, gnon)
        buckets.append(b)
    filled = sum(1 for b in buckets if b)
    cnt = Counter(b for b in buckets if b)
    left = compress_left(buckets)
    return dict(
        t0=t0,
        pe=pe,
        years=years,
        floor=floor,
        floor_src=floor_src,
        floor_detail=floor_detail,
        missing=missing,
        buckets=buckets,
        filled=filled,
        short=filled < 12,
        cnt=cnt,
        left=left,
        A=cnt["A"],
        B=cnt["B"],
        C=cnt["C"],
        D=cnt["D"],
        Z=0,
        机长=cnt["机长"],
        教员=cnt["教员"],
    )


def copy_cell_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.border = copy(src.border)
        dst.fill = copy(src.fill)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)
        dst.alignment = copy(src.alignment)


def main():
    ap = argparse.ArgumentParser(description="年度薪酬计算（技术聘职月数）")
    ap.add_argument("--window-start", required=True, help="统计窗起始月 YYYY-MM，如 2025-12")
    ap.add_argument("--form", required=True, help="聘职统计表骨架 xlsx")
    ap.add_argument("--grade", required=True, help="技术等级导出 xlsx")
    ap.add_argument("--shili", required=True, help="飞行实力表 xlsx（执照划转）")
    ap.add_argument("--out", required=True, help="拟填输出 xlsx")
    ap.add_argument(
        "--floor-override",
        default=None,
        help="主人确认原机型最高档 xlsx（待确认名单填齐后传入）",
    )
    ap.add_argument("--dry-run", action="store_true", help="只打印预检，不写文件")
    args = ap.parse_args()

    window_start = parse_ym(args.window_start)
    window_end = add_months(window_start, 11)
    form_path = Path(args.form)
    grade_path = Path(args.grade)
    shili_path = Path(args.shili)
    out_path = Path(args.out)
    overrides = load_floor_overrides(Path(args.floor_override) if args.floor_override else None)
    if overrides:
        print(f"[bro] 主人确认原机型覆盖 {len(overrides)} 人")

    zhuan = load_zhuan(shili_path)
    g777, gnon = load_grades(grade_path)

    wb = load_workbook(form_path)
    ws = wb[wb.sheetnames[0]]
    cmap = detect_form_map(ws)
    header_row = cmap["header_row"]

    results = {}
    missing_rows = []
    excluded_rows = []  # (row, eid, name, unit, reason)
    for r in range(header_row + 1, ws.max_row + 1):
        e = eid(ws.cell(r, cmap["eid"]).value)
        if not e:
            continue
        note = ws.cell(r, cmap["note"]).value if cmap.get("note") else None
        s1m_raw = ws.cell(r, cmap["s1m"]).value
        s1g = ws.cell(r, cmap["s1g"]).value
        name = ws.cell(r, cmap["name"]).value
        unit_cell = ws.cell(r, cmap["unit"]).value if cmap.get("unit") else None
        z_unit = (zhuan.get(e) or {}).get("unit")
        unit = unit_cell or z_unit
        row_blob = " ".join(
            str(x)
            for x in (
                note,
                s1m_raw,
                s1g,
                ws.cell(r, cmap["s2m"]).value,
                ws.cell(r, cmap["s2g"]).value,
                ws.cell(r, cmap["s3m"]).value,
                ws.cell(r, cmap["s3g"]).value,
            )
            if x is not None
        )
        reason = exclude_reason(unit, name, row_blob)
        if reason:
            excluded_rows.append((r, e, name, unit, reason))
            continue
        # prefill snapshot
        pref = dict(
            A=num(ws.cell(r, cmap["A"]).value),
            B=num(ws.cell(r, cmap["B"]).value),
            C=num(ws.cell(r, cmap["C"]).value),
            D=num(ws.cell(r, cmap["D"]).value),
            Z=num(ws.cell(r, cmap["Z"]).value),
            机长=num(ws.cell(r, cmap["机长"]).value),
            教员=num(ws.cell(r, cmap["教员"]).value),
        )
        comp = compute_person(e, zhuan, g777, gnon, window_start, overrides)
        comp["name"] = name
        comp["row"] = r
        comp["pref"] = pref
        results[e] = comp
        if comp["missing"]:
            z = zhuan.get(e, {})
            missing_rows.append(
                dict(
                    工号=e,
                    姓名=name,
                    转机型理论开始日期=comp["t0"],
                    原单位=z.get("unit"),
                    当前技术等级=z.get("tech"),
                    窄体机技术等级=z.get("narrow_raw"),
                    已填月数=comp.get("filled", 0),
                    说明="实力表窄体空且理论开始前导出无非777最高档；保护保底暂不做；有非777当月档仍可补月",
                )
            )
        if comp.get("short"):
            comp["_short_name"] = name
    skip_wuxu = len(excluded_rows)
    excl_c = Counter(x[4] for x in excluded_rows)
    print(f"[bro] 不用统计分类: {dict(excl_c)}")

    # precheck samples
    samples = ["181503", "211410", "214908", "215073", "901756", "273299", "209178"]
    print(f"[bro] 年度薪酬计算 窗={window_start}..{window_end}")
    print(
        f"[bro] 计算人数={len(results)} 不用统计(返聘/借调/外籍/表标)={skip_wuxu} "
        f"缺原机型={len(missing_rows)}"
    )
    print("[bro] 关键样例 预填右 vs 重放右 (A/B/C/D/Z/机长/教员):")
    for e in samples:
        if e not in results:
            print(f"  {e} 表中无")
            continue
        c = results[e]
        pref = c["pref"]
        pred = (c["A"], c["B"], c["C"], c["D"], c["Z"], c["机长"], c["教员"])
        pref_t = (pref["A"], pref["B"], pref["C"], pref["D"], pref["Z"], pref["机长"], pref["教员"])
        ok = pref_t == pred
        print(f"  {e} {c['name']} pe={c['pe']} floor={c['floor']}({c['floor_src']}) match={ok}")
        print(f"    预填{pref_t} 重放{pred}")

    filled_right = [c for c in results.values() if sum(c["pref"].values()) > 0]
    match_right = sum(
        1
        for c in filled_right
        if (
            c["pref"]["A"],
            c["pref"]["B"],
            c["pref"]["C"],
            c["pref"]["D"],
            c["pref"]["Z"],
            c["pref"]["机长"],
            c["pref"]["教员"],
        )
        == (c["A"], c["B"], c["C"], c["D"], c["Z"], c["机长"], c["教员"])
    )
    short_n = sum(1 for c in results.values() if c.get("short"))
    full12 = sum(1 for c in results.values() if not c.get("short"))
    print(f"[bro] 预填右侧非空且完全一致 {match_right}/{len(filled_right)}")
    print(f"[bro] 窗内满12月 {full12}/{len(results)} 不满12 {short_n}")

    if args.dry_run:
        print("[bro] dry-run，不写文件")
        return

    # 不用统计：落「无需统计」
    for r, e, name, unit, reason in excluded_rows:
        ws.cell(r, cmap["s1m"]).value = "无需统计"
        ws.cell(r, cmap["s1g"]).value = None
        for colk in ("s2m", "s2g", "s3m", "s3g", "A", "B", "C", "D", "Z", "机长", "教员", "total"):
            if cmap.get(colk):
                ws.cell(r, cmap[colk]).value = None

    def write_row(r, c):
        left = c["left"]
        ws.cell(r, cmap["s1m"]).value = left[0][0] or None
        ws.cell(r, cmap["s1g"]).value = left[0][1]
        ws.cell(r, cmap["s2m"]).value = left[1][0] or None
        ws.cell(r, cmap["s2g"]).value = left[1][1]
        ws.cell(r, cmap["s3m"]).value = left[2][0] or None
        ws.cell(r, cmap["s3g"]).value = left[2][1]
        ws.cell(r, cmap["A"]).value = c["A"] or None
        ws.cell(r, cmap["B"]).value = c["B"] or None
        ws.cell(r, cmap["C"]).value = c["C"] or None
        ws.cell(r, cmap["D"]).value = c["D"] or None
        ws.cell(r, cmap["Z"]).value = None
        ws.cell(r, cmap["机长"]).value = c["机长"] or None
        ws.cell(r, cmap["教员"]).value = c["教员"] or None
        total = c["A"] + c["B"] + c["C"] + c["D"] + c["机长"] + c["教员"]
        if cmap.get("total"):
            ws.cell(r, cmap["total"]).value = total or None

    # 从零出表：凡进入计算的一律按规则覆写（含缺原机型的空／不满）；预填只对账不留底
    for e, c in results.items():
        write_row(c["row"], c)

    # add sheets
    if "缺原机型暂不做" in wb.sheetnames:
        del wb["缺原机型暂不做"]
    ws_m = wb.create_sheet("缺原机型暂不做")
    mcols = [
        "工号",
        "姓名",
        "转机型理论开始日期",
        "原单位",
        "当前技术等级",
        "窄体机技术等级",
        "已填月数",
        "说明",
    ]
    ws_m.append(mcols)
    for row in sorted(missing_rows, key=lambda x: (x["转机型理论开始日期"] or date(2099, 1, 1), x["工号"])):
        ws_m.append([row.get(k) for k in mcols])

    if "不用统计" in wb.sheetnames:
        del wb["不用统计"]
    ws_e = wb.create_sheet("不用统计")
    ws_e.append(["工号", "姓名", "原单位", "原因"])
    for r, e, name, unit, reason in excluded_rows:
        ws_e.append([e, name, unit, reason])

    if "不满12个月" in wb.sheetnames:
        del wb["不满12个月"]
    ws_short = wb.create_sheet("不满12个月")
    ws_short.append(["工号", "姓名", "已填月数", "地板", "地板来源", "理论开始", "保护截止", "缺原机型", "月桶"])
    for e, c in sorted(results.items(), key=lambda kv: (kv[1].get("filled", 0), kv[0])):
        if not c.get("short"):
            continue
        ws_short.append(
            [
                e,
                c.get("_short_name") or c.get("name"),
                c.get("filled"),
                c.get("floor"),
                c.get("floor_src"),
                c.get("t0"),
                c.get("pe"),
                "是" if c.get("missing") else "否",
                str(c.get("buckets")),
            ]
        )

    if "对账摘要" in wb.sheetnames:
        del wb["对账摘要"]
    ws_s = wb.create_sheet("对账摘要")
    ws_s.append(["项", "值"])
    ws_s.append(["统计窗起", str(window_start)])
    ws_s.append(["统计窗止", str(window_end)])
    ws_s.append(["计算人数", len(results)])
    ws_s.append(["不用统计(返聘/借调/外籍/表标)", skip_wuxu])
    ws_s.append(["缺原机型(保护保底暂缺)", len(missing_rows)])
    ws_s.append(["窗内满12月", full12])
    ws_s.append(["不满12月", short_n])
    ws_s.append(["预填右侧非空", len(filled_right)])
    ws_s.append(["预填右侧完全一致", match_right])
    ws_s.append(["保护期末日", "对日满一年/两年（开始日+N年的前一天）"])
    ws_s.append(["延后", "人力月第X月=上月末系统档"])
    ws_s.append(["满12口径", "从零出表；有地板则777+保护+非777补满；缺原机型不凑预填"])
    ws_s.append(["主人确认原机型覆盖人数", len(overrides)])
    ws_s.append(["Skill", "年度薪酬计算"])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"[bro] 已写 {out_path}")


if __name__ == "__main__":
    main()
