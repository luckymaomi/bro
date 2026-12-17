#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""临期资质反推辅助：门户资质表 → 查飞输入 + 反推输入；再吃航班明细离线出核对表。"""

from __future__ import annotations

import argparse
import json
import re
from calendar import monthrange
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

TARGET_REGIONS = ("北美", "欧洲", "西亚", "东南亚")
REGION_KEYWORDS = (
    ("北美", "北美"),
    ("西亚", "西亚"),
    ("欧洲", "欧洲"),
    ("东南亚", "东南亚"),
)

DEFAULT_AIRPORTS = {
    "北美": ["LAX", "JFK", "ORD", "ANC", "NLU"],
    "欧洲": ["AMS", "STN", "BUD", "PIK"],
    "西亚": ["RUH", "DWC"],
    "东南亚": ["HAN"],
}

# 人员资格资历：单飞 R*／报务(英语通信) E* —— 对齐 core/zizhi-yu-jichang-daima.md 四区
REGION_QUAL_CODES = {
    "单飞": {"北美": "RAMA", "欧洲": "REUO", "西亚": "RWAS", "东南亚": "RSEA"},
    "报务": {"北美": "EAMA", "欧洲": "EEUO", "西亚": "EWAS", "东南亚": "ESEA"},
}
PORTAL_ENTRY_HEADERS = [
    "姓名*",
    "员工号*",
    "资格代码*",
    "技术级别",
    "机型组",
    "岗位资格代码",
    "生效时间*",
    "失效时间",
    "参考信息",
    "有效性标识*",
]

EMPLOYEE_HEADERS = ("员工号", "工号", "员工编号")
NAME_HEADERS = ("姓名", "员工姓名")
QUAL_HEADERS = ("临期资质", "资质", "地区", "区域")
ALARM_HEADERS = ("告警日期",)
EXPIRE_HEADERS = ("过期日期",)
REVERSE_DATE_HEADERS = ("反推日期", "截止日期", "查询日期", "告警日期")
FLIGHT_DATE_HEADERS = ("日期", "航班日期", "飞行日期")
DEPARTURE_HEADERS = ("离场", "离场机场", "起飞机场")
ARRIVAL_HEADERS = ("到达", "到达机场", "降落机场")
FLIGHT_NUMBER_HEADERS = ("航班号", "航班编号", "航班")
STAGE_HEADERS = ("飞行阶段", "阶段")

AIRPORT_CODE_RE = re.compile(r"^[A-Z]{3}$")

REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_FLIGHT_TEMPLATE = REPO_ROOT / "templates" / "航班明细查询（皇帝版）-模板.xlsx"
DEFAULT_REVERSE_TEMPLATE = REPO_ROOT / "templates" / "临期资质反推-临期资质表-模板.xlsx"
DEFAULT_PORTAL_TEMPLATE = REPO_ROOT / "templates" / "门户-人员资格资历录入模板.xlsx"


def text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_employee_id(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        raw = str(int(value))
    elif isinstance(value, int):
        raw = str(value)
    else:
        raw = text(value)
        if re.fullmatch(r"\d+\.0+", raw):
            raw = raw.split(".", 1)[0]
    if not re.fullmatch(r"\d+", raw):
        return ""
    return raw.zfill(6) if len(raw) < 6 else raw


def excel_serial_to_date(serial: float) -> date | None:
    # Excel 1900 date system (openpyxl / Windows)
    try:
        base = date(1899, 12, 30)
        return base + timedelta(days=int(serial))
    except Exception:
        return None


def parse_date(value: Any) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        return excel_serial_to_date(float(value))
    raw = text(value)
    if not raw:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return datetime.strptime(raw[:10] if len(raw) >= 8 else raw, fmt).date()
        except ValueError:
            continue
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", raw)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def format_date(d: date) -> str:
    return d.isoformat()


def format_year_month(d: date) -> str:
    return f"{d.year}/{d.month:02d}"


def add_months(d: date, months: int) -> date:
    month_index = d.month - 1 + months
    year = d.year + month_index // 12
    month = month_index % 12 + 1
    day = min(d.day, monthrange(year, month)[1])
    return date(year, month, day)


def month_end(year: int, month: int) -> date:
    return date(year, month, monthrange(year, month)[1])


def normalize_region(qual: str) -> str:
    for keyword, region in REGION_KEYWORDS:
        if keyword in qual:
            return region
    return ""


def classify_type(qual: str) -> str:
    if "单飞" in qual:
        return "单飞"
    if any(k in qual for k in ("英语", "通信", "通讯", "报务")):
        return "报务"
    return "其他"


def find_header_row(rows: list[tuple[Any, ...]], required_groups: list[tuple[str, ...]]) -> tuple[int, list[str]] | None:
    for idx, row in enumerate(rows[:30]):
        headers = [text(c) for c in row]
        if all(any(h in headers for h in group) for group in required_groups):
            return idx, headers
    return None


def col_index(headers: list[str], aliases: tuple[str, ...]) -> int:
    for alias in aliases:
        if alias in headers:
            return headers.index(alias)
    return -1


def sheet_rows(path: Path, sheet_name: str | None = None) -> tuple[str, list[tuple[Any, ...]]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet_name] if sheet_name else wb.active
        name = ws.title
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        return name, rows
    finally:
        wb.close()


def _clear_data_rows(ws, header_row: int = 1) -> None:
    if ws.max_row > header_row:
        ws.delete_rows(header_row + 1, ws.max_row - header_row)


def write_flight_query_workbook(path: Path, people: dict[str, dict[str, Any]], template: Path | None) -> None:
    tpl = template if template and template.is_file() else (DEFAULT_FLIGHT_TEMPLATE if DEFAULT_FLIGHT_TEMPLATE.is_file() else None)
    if tpl:
        wb = load_workbook(tpl)
        ws = wb.active
        _clear_data_rows(ws)
        if ws.max_row < 1 or text(ws.cell(1, 1).value) != "员工号":
            ws.delete_rows(1, ws.max_row or 1)
            ws.append(["员工号", "姓名", "开始年月", "结束年月"])
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "查询输入"
        ws.append(["员工号", "姓名", "开始年月", "结束年月"])
    for emp in sorted(people.keys()):
        p = people[emp]
        ws.append([p["员工号"], p["姓名"], p["开始年月"], p["结束年月"]])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def write_reverse_input_workbook(path: Path, tasks: list[dict[str, Any]], template: Path | None) -> None:
    tpl = template if template and template.is_file() else (DEFAULT_REVERSE_TEMPLATE if DEFAULT_REVERSE_TEMPLATE.is_file() else None)
    if tpl:
        wb = load_workbook(tpl)
        ws = wb["临期资质表"] if "临期资质表" in wb.sheetnames else wb.active
        _clear_data_rows(ws)
        # 模板必填四列；本轮额外写类型/区域/过期日期便于核对（网页反推可忽略多余列）
        headers = [text(c.value) for c in ws[1]]
        need = ["员工号", "姓名", "资质", "反推日期", "类型", "区域", "过期日期"]
        if headers[:4] != ["员工号", "姓名", "资质", "反推日期"]:
            ws.delete_rows(1, ws.max_row or 1)
            ws.append(need)
            headers = need
        elif len(headers) < 7:
            for name in need[len(headers) :]:
                ws.cell(1, len(headers) + 1, name)
                headers.append(name)
        if "机场三字代码" not in wb.sheetnames:
            ws_air = wb.create_sheet("机场三字代码")
            ws_air.append(["地区", "三字码"])
            for region, codes in DEFAULT_AIRPORTS.items():
                ws_air.append([region, ",".join(codes)])
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "临期资质表"
        ws.append(["员工号", "姓名", "资质", "反推日期", "类型", "区域", "过期日期"])
        ws_air = wb.create_sheet("机场三字代码")
        ws_air.append(["地区", "三字码"])
        for region, codes in DEFAULT_AIRPORTS.items():
            ws_air.append([region, ",".join(codes)])
    for t in tasks:
        ws.append([t["员工号"], t["姓名"], t["资质"], t["反推日期"], t["类型"], t["区域"], t["过期日期"]])
    # 清掉模板「填写说明」里的示例无关内容可保留；删除示例行已由 clear 处理
    if "填写说明" in wb.sheetnames:
        # 保留说明 sheet，不改
        pass
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def prepare(
    source: Path,
    out_dir: Path,
    lookback_years: int = 1,
    session_name: str = "临期资质反推_本轮记录.json",
    work_dir: Path | None = None,
    flight_template: Path | None = None,
    reverse_template: Path | None = None,
) -> dict[str, Any]:
    sheet_name, rows = sheet_rows(source)
    found = find_header_row(rows, [EMPLOYEE_HEADERS, NAME_HEADERS, QUAL_HEADERS, ALARM_HEADERS])
    if not found:
        # 也允许已是标准反推输入
        found = find_header_row(rows, [EMPLOYEE_HEADERS, NAME_HEADERS, QUAL_HEADERS, REVERSE_DATE_HEADERS])
    if not found:
        raise SystemExit("未找到资质表表头：需要员工号、姓名、临期资质(或资质)、告警日期(或反推日期)。")

    header_idx, headers = found
    emp_i = col_index(headers, EMPLOYEE_HEADERS)
    name_i = col_index(headers, NAME_HEADERS)
    qual_i = col_index(headers, QUAL_HEADERS)
    alarm_i = col_index(headers, ALARM_HEADERS)
    if alarm_i < 0:
        alarm_i = col_index(headers, REVERSE_DATE_HEADERS)
    expire_i = col_index(headers, EXPIRE_HEADERS)

    tasks: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    issues: list[str] = []
    seen: set[tuple[str, str, str]] = set()

    for ridx, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
        if not any(text(c) for c in row):
            continue
        emp = normalize_employee_id(row[emp_i] if emp_i >= 0 else None)
        name = text(row[name_i] if name_i >= 0 else None)
        qual = text(row[qual_i] if qual_i >= 0 else None)
        reverse_d = parse_date(row[alarm_i] if alarm_i >= 0 else None)
        expire_d = parse_date(row[expire_i] if expire_i >= 0 else None)
        region = normalize_region(qual)
        qtype = classify_type(qual)

        if not emp:
            issues.append(f"第{ridx}行员工号无效")
            continue
        if not qual:
            issues.append(f"第{ridx}行资质为空 员工号={emp}")
            continue
        if not reverse_d:
            issues.append(f"第{ridx}行告警/反推日期无效 员工号={emp}")
            continue
        if region not in TARGET_REGIONS:
            skipped.append(
                {
                    "员工号": emp,
                    "姓名": name,
                    "资质": qual,
                    "类型": qtype,
                    "原因": "非北美/欧洲/西亚/东南亚，本轮不反推",
                    "原表行": ridx,
                }
            )
            continue

        key = (emp, qual, format_date(reverse_d))
        if key in seen:
            issues.append(f"第{ridx}行重复任务 员工号={emp} 资质={qual}")
            continue
        seen.add(key)

        start_month_date = add_months(reverse_d.replace(day=1), -12 * lookback_years)
        tasks.append(
            {
                "员工号": emp,
                "姓名": name,
                "类型": qtype,
                "区域": region,
                "资质": qual,
                "反推日期": format_date(reverse_d),
                "过期日期": format_date(expire_d) if expire_d else "",
                "开始年月": format_year_month(start_month_date),
                "结束年月": format_year_month(reverse_d),
                "原表行": ridx,
                "原表工作表": sheet_name,
            }
        )

    # 查飞按人去重：取该人所有任务里最早开始、最晚结束
    people: dict[str, dict[str, Any]] = {}
    for t in tasks:
        emp = t["员工号"]
        cur = people.get(emp)
        if not cur:
            people[emp] = {
                "员工号": emp,
                "姓名": t["姓名"],
                "开始年月": t["开始年月"],
                "结束年月": t["结束年月"],
            }
            continue
        # 年月字符串 YYYY/MM 可直接比较
        if t["开始年月"] < cur["开始年月"]:
            cur["开始年月"] = t["开始年月"]
        if t["结束年月"] > cur["结束年月"]:
            cur["结束年月"] = t["结束年月"]
        if t["姓名"] and not cur["姓名"]:
            cur["姓名"] = t["姓名"]

    out_dir.mkdir(parents=True, exist_ok=True)
    process_dir = Path(work_dir) if work_dir is not None else Path("_tmp")
    process_dir.mkdir(parents=True, exist_ok=True)
    stamp = date.today().isoformat().replace("-", "")
    # 唯一交给主人上传的文件：文件名自带动作提示
    flight_path = out_dir / f"临期资质（上传CSN2API航班明细查询）_{stamp}.xlsx"
    reverse_path = process_dir / f"临期资质_反推输入_{stamp}.xlsx"
    skip_path = process_dir / f"临期资质_跳过非四区_{stamp}.xlsx"
    session_path = process_dir / session_name

    write_flight_query_workbook(flight_path, people, flight_template)
    write_reverse_input_workbook(reverse_path, tasks, reverse_template)

    if skipped:
        wb_s = Workbook()
        ws_s = wb_s.active
        ws_s.title = "跳过"
        ws_s.append(["员工号", "姓名", "资质", "类型", "原因", "原表行"])
        for s in skipped:
            ws_s.append([s["员工号"], s["姓名"], s["资质"], s["类型"], s["原因"], s["原表行"]])
        wb_s.save(skip_path)
    else:
        skip_path = None

    session = {
        "source": str(source),
        "source_sheet": sheet_name,
        "lookback_years": lookback_years,
        "reverse_date_field": "告警日期",
        "target_regions": list(TARGET_REGIONS),
        "task_count": len(tasks),
        "people_count": len(people),
        "skipped_count": len(skipped),
        "issue_count": len(issues),
        "issues": issues,
        "tasks": tasks,
        "people": list(people.values()),
        "skipped": skipped,
        "flight_query_path": str(flight_path),
        "reverse_input_path": str(reverse_path),
        "skipped_path": str(skip_path) if skip_path else "",
        "created": datetime.now().isoformat(timespec="seconds"),
    }
    session_path.write_text(json.dumps(session, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        json.dumps(
            {
                "ok": True,
                "task_count": len(tasks),
                "people_count": len(people),
                "skipped_count": len(skipped),
                "issue_count": len(issues),
                "flight_query_path": str(flight_path),
                "reverse_input_path": str(reverse_path),
                "skipped_path": str(skip_path) if skip_path else "",
                "session_path": str(session_path),
                "issues_preview": issues[:10],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return session


def load_tasks_from_reverse_xlsx(path: Path) -> tuple[list[dict[str, Any]], list[str]]:
    sheet_name, rows = sheet_rows(path)
    found = find_header_row(rows, [EMPLOYEE_HEADERS, NAME_HEADERS, QUAL_HEADERS, REVERSE_DATE_HEADERS])
    if not found:
        raise SystemExit("反推输入缺少表头：员工号、姓名、资质、反推日期。")
    header_idx, headers = found
    emp_i = col_index(headers, EMPLOYEE_HEADERS)
    name_i = col_index(headers, NAME_HEADERS)
    qual_i = col_index(headers, QUAL_HEADERS)
    date_i = col_index(headers, REVERSE_DATE_HEADERS)
    type_i = col_index(headers, ("类型",))
    region_i = col_index(headers, ("区域", "地区"))
    expire_i = col_index(headers, EXPIRE_HEADERS)
    tasks: list[dict[str, Any]] = []
    issues: list[str] = []
    for ridx, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
        if not any(text(c) for c in row):
            continue
        emp = normalize_employee_id(row[emp_i])
        name = text(row[name_i])
        qual = text(row[qual_i])
        reverse_d = parse_date(row[date_i])
        region = text(row[region_i]) if region_i >= 0 else normalize_region(qual)
        if not region:
            region = normalize_region(qual)
        qtype = text(row[type_i]) if type_i >= 0 else classify_type(qual)
        expire = parse_date(row[expire_i]) if expire_i >= 0 else None
        if not emp or not reverse_d or not qual:
            issues.append(f"反推输入第{ridx}行无效")
            continue
        if region not in TARGET_REGIONS:
            continue
        tasks.append(
            {
                "员工号": emp,
                "姓名": name,
                "资质": qual,
                "类型": qtype or classify_type(qual),
                "区域": region,
                "反推日期": format_date(reverse_d),
                "过期日期": format_date(expire) if expire else "",
                "原表行": ridx,
                "原表工作表": sheet_name,
            }
        )
    return tasks, issues


def load_flights(path: Path) -> tuple[list[dict[str, Any]], list[str]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    issues: list[str] = []
    flights: list[dict[str, Any]] = []
    try:
        for ws in wb.worksheets:
            rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
            found = find_header_row(rows, [EMPLOYEE_HEADERS, FLIGHT_DATE_HEADERS, DEPARTURE_HEADERS, ARRIVAL_HEADERS])
            if not found:
                continue
            header_idx, headers = found
            emp_i = col_index(headers, EMPLOYEE_HEADERS)
            name_i = col_index(headers, NAME_HEADERS)
            date_i = col_index(headers, FLIGHT_DATE_HEADERS)
            dep_i = col_index(headers, DEPARTURE_HEADERS)
            arr_i = col_index(headers, ARRIVAL_HEADERS)
            fn_i = col_index(headers, FLIGHT_NUMBER_HEADERS)
            stage_i = col_index(headers, STAGE_HEADERS)
            for ridx, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
                if not any(text(c) for c in row):
                    continue
                emp = normalize_employee_id(row[emp_i])
                d = parse_date(row[date_i])
                dep = text(row[dep_i]).upper()
                arr = text(row[arr_i]).upper()
                if not emp:
                    issues.append(f"{ws.title}!{ridx} 员工号无效")
                    continue
                if not d:
                    issues.append(f"{ws.title}!{ridx} 日期无效 员工号={emp}")
                    continue
                if not AIRPORT_CODE_RE.match(dep) or not AIRPORT_CODE_RE.match(arr):
                    issues.append(f"{ws.title}!{ridx} 机场码无效 员工号={emp}")
                    continue
                flights.append(
                    {
                        "员工号": emp,
                        "姓名": text(row[name_i]) if name_i >= 0 else "",
                        "日期": format_date(d),
                        "航班号": text(row[fn_i]) if fn_i >= 0 else "",
                        "离场": dep,
                        "到达": arr,
                        "飞行阶段": text(row[stage_i]) if stage_i >= 0 else "",
                        "工作表": ws.title,
                        "行号": ridx,
                    }
                )
    finally:
        wb.close()
    if not flights and not issues:
        raise SystemExit("航班明细中未找到含员工号/日期/离场/到达的表。")
    return flights, issues


def suggested_expiry(latest: str, validity_years: int = 1, overlap_months: int = 0) -> str:
    d = parse_date(latest)
    if not d:
        return ""
    target = add_months(date(d.year, d.month, 1), validity_years * 12 - overlap_months)
    return format_date(month_end(target.year, target.month))


def map_portal_qual_code(qtype: str, region: str) -> str:
    bucket = REGION_QUAL_CODES.get(qtype) or {}
    return bucket.get(region, "")


def format_portal_effect_from_current_expiry(current_expire: str) -> str:
    """门户生效时间*：以当前失效日为准，次日 00:00 起延（避免与旧失效重叠报录入错误）。"""
    d = parse_date(current_expire)
    if not d:
        return ""
    nxt = d + timedelta(days=1)
    return f"{format_date(nxt)} 00:00"


def format_portal_expire(day: str) -> str:
    """门户失效时间：建议延期日至当日 23:59（与 wd：最近航班月＋年限取月底一致）。"""
    d = parse_date(day)
    return f"{format_date(d)} 23:59" if d else ""


def write_portal_and_review(
    results: list[dict[str, Any]],
    portal_path: Path,
    review_path: Path,
    portal_template: Path | None = None,
) -> dict[str, Any]:
    """出两份：门户人员资格资历录入表 + 人看延期复核原版。"""
    portal_rows: list[list[Any]] = []
    review_rows: list[dict[str, Any]] = []
    for r in results:
        code = map_portal_qual_code(text(r.get("类型")), text(r.get("区域")))
        effect = format_portal_effect_from_current_expiry(str(r.get("过期日期") or ""))
        expire = format_portal_expire(str(r.get("建议资质有效期") or ""))
        ready = (
            r.get("状态") == "已找到"
            and bool(code)
            and bool(effect)
            and bool(expire)
        )
        review_rows.append(
            {
                "员工号": r.get("员工号", ""),
                "姓名": r.get("姓名", ""),
                "类型": r.get("类型", ""),
                "区域": r.get("区域", ""),
                "资质原文": r.get("资质", ""),
                "资格代码": code or "（待确认）",
                "反推日期": r.get("反推日期", ""),
                "原过期日期": r.get("过期日期", ""),
                "门户生效时间": effect or "（缺原过期日）",
                "最近航班日期": r.get("最近航班日期", ""),
                "建议延期至": r.get("建议资质有效期", ""),
                "门户失效时间": expire or "",
                "状态": r.get("状态", ""),
                "可否进门户录入表": "是" if ready else "否",
                "命中机场": r.get("命中机场", ""),
                "说明": r.get("说明", ""),
            }
        )
        if not ready:
            continue
        # 单飞(R*)必须机型组 777，否则门户录入失败；报务(E*)机型组留空（与现网导出一致）
        aircraft_group = "777" if text(r.get("类型")) == "单飞" or code.startswith("R") else ""
        portal_rows.append(
            [
                r.get("姓名", ""),
                r.get("员工号", ""),
                code,
                "",  # 技术级别
                aircraft_group,
                "",  # 岗位资格代码
                effect,
                expire,
                "",  # 参考信息：按录入指南默认空
                "Y",
            ]
        )

    portal_path.parent.mkdir(parents=True, exist_ok=True)
    tpl = portal_template if portal_template and portal_template.is_file() else (
        DEFAULT_PORTAL_TEMPLATE if DEFAULT_PORTAL_TEMPLATE.is_file() else None
    )
    if tpl:
        wb_p = load_workbook(tpl)
        # 清样例，写入「待录入空白」
        target_name = "待录入空白" if "待录入空白" in wb_p.sheetnames else wb_p.active.title
        ws_p = wb_p[target_name]
        _clear_data_rows(ws_p)
        if text(ws_p.cell(1, 1).value) != "姓名*":
            ws_p.delete_rows(1, ws_p.max_row or 1)
            ws_p.append(PORTAL_ENTRY_HEADERS)
        for row in portal_rows:
            ws_p.append(row)
        if "样例数据" in wb_p.sheetnames:
            ws_s = wb_p["样例数据"]
            _clear_data_rows(ws_s)
    else:
        wb_p = Workbook()
        ws_p = wb_p.active
        ws_p.title = "待录入空白"
        ws_p.append(PORTAL_ENTRY_HEADERS)
        for row in portal_rows:
            ws_p.append(row)
    wb_p.save(portal_path)

    wb_r = Workbook()
    ws_r = wb_r.active
    ws_r.title = "延期复核原版"
    rev_headers = [
        "员工号",
        "姓名",
        "类型",
        "区域",
        "资质原文",
        "资格代码",
        "反推日期",
        "原过期日期",
        "门户生效时间",
        "最近航班日期",
        "建议延期至",
        "门户失效时间",
        "状态",
        "可否进门户录入表",
        "命中机场",
        "说明",
    ]
    ws_r.append(rev_headers)
    for row in review_rows:
        ws_r.append([row.get(h, "") for h in rev_headers])
    ws_map = wb_r.create_sheet("代码映射")
    ws_map.append(["类型", "区域", "资格代码", "说明"])
    for qtype, mapping in REGION_QUAL_CODES.items():
        for region, code in mapping.items():
            label = "单飞 R*" if qtype == "单飞" else "报务／英语通信 E*"
            ws_map.append([qtype, region, code, label])
    ws_map.append([])
    ws_map.append(
        [
            "口径",
            "生效时间*=当前失效日(原过期日期)的次日 00:00；失效时间=最近航班月份＋1年取该月月底 23:59（与 wd 一致）；单飞机型组=777（必填）；报务机型组空；有效性标识*=Y；参考信息默认空",
        ]
    )
    ws_map.append(["注意", "缺原过期日／未找到／无代码 → 不进门户录入表；单飞缺 777 门户会录入失败"])
    wb_r.save(review_path)

    return {
        "portal_path": str(portal_path),
        "review_path": str(review_path),
        "portal_rows": len(portal_rows),
        "review_rows": len(review_rows),
    }


def analyze(
    reverse_input: Path,
    flight_export: Path,
    out_path: Path,
    recent_limit: int = 3,
    validity_years: int = 1,
    overlap_months: int = 0,
    portal_path: Path | None = None,
    review_path: Path | None = None,
) -> dict[str, Any]:
    tasks, task_issues = load_tasks_from_reverse_xlsx(reverse_input)
    flights, flight_issues = load_flights(flight_export)
    codes_by_region = {k: set(v) for k, v in DEFAULT_AIRPORTS.items()}
    # 北美/美国互通
    codes_by_region["美国"] = set(codes_by_region["北美"])

    by_emp: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for f in flights:
        by_emp[f["员工号"]].append(f)

    results: list[dict[str, Any]] = []
    detail_rows: list[dict[str, Any]] = []
    airport_rows: list[dict[str, Any]] = []

    for task in tasks:
        codes = codes_by_region.get(task["区域"], set())
        if not codes:
            results.append({**task, "状态": "地区无配置", "最近航班日期": "", "建议资质有效期": "", "近期航班数": 0, "命中机场": "", "说明": "该地区没有可用机场配置。"})
            continue
        reverse_date = task["反推日期"]
        candidates = []
        for f in by_emp.get(task["员工号"], []):
            if f["日期"] > reverse_date:
                continue
            matched = []
            if f["离场"] in codes:
                matched.append(f["离场"])
            if f["到达"] in codes and f["到达"] not in matched:
                matched.append(f["到达"])
            if matched:
                candidates.append((f, matched))

        # 去重：同日同航班同离场到达（合并阶段）
        seen: set[str] = set()
        unique: list[tuple[dict[str, Any], list[str]]] = []
        for f, matched in candidates:
            identity = f["航班号"] or f"row-{f['行号']}"
            key = f"{f['日期']}\0{identity}\0{f['离场']}\0{f['到达']}"
            if key in seen:
                continue
            seen.add(key)
            unique.append((f, matched))
        unique.sort(key=lambda x: (x[0]["日期"], x[0]["行号"]), reverse=True)

        recent = unique[:recent_limit]
        latest = recent[0][0]["日期"] if recent else ""
        status = "已找到" if latest else "未找到"
        hit_airports = sorted({a for _, ms in recent for a in ms})
        message = f"已找到最近航班：{latest}" if latest else "反推日期前未找到命中机场的航班。"
        results.append(
            {
                **task,
                "状态": status,
                "最近航班日期": latest,
                "建议资质有效期": suggested_expiry(latest, validity_years, overlap_months) if latest else "",
                "近期航班数": len(recent),
                "命中机场": ",".join(hit_airports),
                "说明": message,
            }
        )
        for rank, (f, matched) in enumerate(recent, start=1):
            detail_rows.append(
                {
                    "员工号": task["员工号"],
                    "姓名": task["姓名"],
                    "资质": task["资质"],
                    "区域": task["区域"],
                    "反推日期": task["反推日期"],
                    "序号": rank,
                    "航班日期": f["日期"],
                    "航班号": f["航班号"],
                    "离场": f["离场"],
                    "到达": f["到达"],
                    "命中机场": ",".join(matched),
                    "飞行阶段": f["飞行阶段"],
                    "航班表位置": f"{f['工作表']}!{f['行号']}",
                }
            )

        airport_groups: dict[str, list[tuple[dict[str, Any], list[str]]]] = defaultdict(list)
        for f, matched in unique:
            for a in matched:
                airport_groups[a].append((f, matched))
        for airport in sorted(airport_groups):
            for rank, (f, matched) in enumerate(airport_groups[airport][:recent_limit], start=1):
                airport_rows.append(
                    {
                        "员工号": task["员工号"],
                        "姓名": task["姓名"],
                        "资质": task["资质"],
                        "区域": task["区域"],
                        "机场": airport,
                        "序号": rank,
                        "航班日期": f["日期"],
                        "航班号": f["航班号"],
                        "离场": f["离场"],
                        "到达": f["到达"],
                        "命中机场": ",".join(matched),
                        "飞行阶段": f["飞行阶段"],
                        "航班表位置": f"{f['工作表']}!{f['行号']}",
                    }
                )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "汇总"
    sum_headers = [
        "员工号",
        "姓名",
        "类型",
        "资质",
        "区域",
        "反推日期",
        "过期日期",
        "状态",
        "最近航班日期",
        "建议资质有效期",
        "近期航班数",
        "命中机场",
        "说明",
    ]
    ws_sum.append(sum_headers)
    for r in results:
        ws_sum.append([r.get(h, "") for h in sum_headers])

    ws_d = wb.create_sheet("近期明细")
    d_headers = ["员工号", "姓名", "资质", "区域", "反推日期", "序号", "航班日期", "航班号", "离场", "到达", "命中机场", "飞行阶段", "航班表位置"]
    ws_d.append(d_headers)
    for r in detail_rows:
        ws_d.append([r.get(h, "") for h in d_headers])

    ws_a = wb.create_sheet("机场近期航班")
    a_headers = ["员工号", "姓名", "资质", "区域", "机场", "序号", "航班日期", "航班号", "离场", "到达", "命中机场", "飞行阶段", "航班表位置"]
    ws_a.append(a_headers)
    for r in airport_rows:
        ws_a.append([r.get(h, "") for h in a_headers])

    ws_cfg = wb.create_sheet("机场配置")
    ws_cfg.append(["地区", "三字码"])
    for region, codes in DEFAULT_AIRPORTS.items():
        ws_cfg.append([region, ",".join(codes)])

    ws_opt = wb.create_sheet("口径")
    ws_opt.append(["项", "值"])
    ws_opt.append(["资质年限（年）", validity_years])
    ws_opt.append(["重叠月数", overlap_months])
    ws_opt.append(["近期航班数", recent_limit])
    ws_opt.append(["反推日期字段", "告警日期"])
    ws_opt.append(["查飞回看年数", 1])
    ws_opt.append(["目标区域", "、".join(TARGET_REGIONS)])

    all_issues = task_issues + flight_issues
    ws_i = wb.create_sheet("数据问题")
    ws_i.append(["说明"])
    if all_issues:
        for msg in all_issues:
            ws_i.append([msg])
    else:
        ws_i.append(["无"])

    wb.save(out_path)

    stamp = date.today().isoformat().replace("-", "")
    portal_out = portal_path or out_path.with_name(f"临期资质（上传门户-人员资格资历）_{stamp}.xlsx")
    review_out = review_path or out_path.with_name(f"临期资质_延期复核原版_{stamp}.xlsx")
    entry_meta = write_portal_and_review(results, portal_out, review_out)

    summary = {
        "ok": True,
        "task_count": len(results),
        "matched": sum(1 for r in results if r["状态"] == "已找到"),
        "no_match": sum(1 for r in results if r["状态"] != "已找到"),
        "issue_count": len(all_issues),
        "flight_rows": len(flights),
        "out_path": str(out_path),
        "portal_path": entry_meta["portal_path"],
        "review_path": entry_meta["review_path"],
        "portal_rows": entry_meta["portal_rows"],
        "review_rows": entry_meta["review_rows"],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return summary


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="临期资质反推：prepare / analyze")
    sub = p.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("prepare", help="从门户资质表生成查飞输入与反推输入")
    p1.add_argument("--source", required=True, help="门户导出资质表.xlsx")
    p1.add_argument("--out-dir", default=".", help="主人上传件输出目录（仅放「上传CSN2API航班明细查询」）")
    p1.add_argument("--work-dir", default="_tmp", help="过程件目录：反推输入／跳过清单／本轮记录，默认_tmp")
    p1.add_argument("--lookback-years", type=int, default=1, help="查飞往前几年，默认1")
    p1.add_argument("--session", default="临期资质反推_本轮记录.json", help="本轮记录文件名")
    p1.add_argument("--flight-template", default="", help="航班明细查询空模板；默认 templates/航班明细查询（皇帝版）-模板.xlsx")
    p1.add_argument("--reverse-template", default="", help="临期资质表空模板；默认 templates/临期资质反推-临期资质表-模板.xlsx")

    p2 = sub.add_parser("analyze", help="用反推输入+航班明细离线出核对表，并出门户录入表＋复核原版")
    p2.add_argument("--reverse", required=True, help="临期资质_反推输入.xlsx")
    p2.add_argument("--flights", required=True, help="csn2api 航班明细导出")
    p2.add_argument("--output", required=True, help="核对结果 xlsx")
    p2.add_argument("--portal-out", default="", help="门户人员资格资历录入表；默认与核对表同目录")
    p2.add_argument("--review-out", default="", help="延期复核原版；默认与核对表同目录")
    p2.add_argument("--recent-limit", type=int, default=3)
    p2.add_argument("--validity-years", type=int, default=1)
    p2.add_argument("--overlap-months", type=int, default=0)
    return p


def main() -> None:
    args = build_parser().parse_args()
    if args.cmd == "prepare":
        prepare(
            Path(args.source),
            Path(args.out_dir),
            lookback_years=args.lookback_years,
            session_name=args.session,
            work_dir=Path(args.work_dir),
            flight_template=Path(args.flight_template) if args.flight_template else None,
            reverse_template=Path(args.reverse_template) if args.reverse_template else None,
        )
    elif args.cmd == "analyze":
        analyze(
            Path(args.reverse),
            Path(args.flights),
            Path(args.output),
            recent_limit=args.recent_limit,
            validity_years=args.validity_years,
            overlap_months=args.overlap_months,
            portal_path=Path(args.portal_out) if args.portal_out else None,
            review_path=Path(args.review_out) if args.review_out else None,
        )


if __name__ == "__main__":
    main()
