# -*- coding: utf-8 -*-
"""
长期脚本：生成「{分部}随机置位申请」Excel 申请簿（空表 + 可选样例簿）。

分部名可换（一分部／二分部／三分部／四分部…）；校验公式、下拉、三道卡、总览逻辑保持一致。
名册从实力表「人员信息」按「分部」列筛选。

示例：
  python scripts/build_random_apply_book.py --division 一分部 --roster "桌面/南货航飞行实力表….xlsx"
  python scripts/build_random_apply_book.py --division 一分部 --roster ... --sample --sync-desktop

输出（默认写到 历史任务/随机相关/）：
  {分部}随机置位申请_空表.xlsx
  {分部}随机置位申请簿_样例100.xlsx   （加 --sample 才生成）

不再生成「-空-1230」一类桌面临时名。
"""
from __future__ import annotations

import argparse
import random
import re
import shutil
import sys
import zipfile
from datetime import date, datetime, time, timedelta
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import Color
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUTDIR = ROOT / "历史任务" / "随机相关"
DESKTOP = Path.home() / "Desktop"
if not DESKTOP.exists():
    DESKTOP = Path(r"C:\Users\Administrator\Desktop")

FORMULA_ROWS = 1000  # 申请表公式预填至行
DATA_START = 14

REASONS = [
    "模拟机去程",
    "模拟机返程",
    "体检去程",
    "体检返程",
    "执行航班去程",
    "执行航班返程",
    "培训去程",
    "培训返程",
    "会议去程",
    "会议返程",
]

CITIES = [
    ("广州", 0),
    ("上海", 3),
    ("武汉", 2),
    ("郑州", 3),
    ("海口", 1),
    ("重庆", 3),
    ("乌鲁木齐", 5),
    ("南宁", 1),
    ("长沙", 1),
    ("西安", 3),
    ("珠海", 0),
    ("深圳", 0),
    ("三亚", 1),
    ("青岛", 3),
    ("成都", 3),
    ("沈阳", 4),
    ("揭阳", 1),
    ("北京", 4),
    ("贵阳", 2),
    ("哈尔滨", 4),
    ("浦东", 3),
    ("虹桥", 3),
]

CANCELS = ["是"]  # 只填「是」；空白＝不取消
APPLIED = ["是"]  # 是否已申请：只填「是」；空白＝未勾；排班室填
AUDITS = ["同意", "不同意"]  # 默认空白，不设「待审」
EXEC_DESTS = ["广州", "虹桥", "浦东", "深圳"]

NOTICE = (
    "南货航随机申请管理规定：\n"
    "1.异地飞行员前往执行地执行航班任务，原则上应不晚于本次航班任务计划起飞前16小时到达执行地；"
    "无特殊情况应选择预计到达执行地时间比任务计划报到时间至少早24小时的航班，预留足够时间休息或应对突发状况。\n"
    "2.随机申请应于拟搭乘随机航班计划起飞前至少20小时提交，并写明航班号、日期、起降地、申请事由及联系方式。"
    "特殊情况无法按时提交的，应说明原因并报所属分部负责人审核后，由飞行部运行管理室审批。\n"
    "3.各申请人请如实填写申请事由与相关信息，理由不实则不通过；不得隐瞒影响运行安全的资质或健康状况信息。\n"
    "4.本次航班任务与前一次航班任务间隔少于60小时的，不得申请随机且原则上不得离开执行地。"
    "非航与航班、非航与非航的60小时间隔由审批侧核验。\n"
    "5.不得申请在本次航班任务计划结束时间后3小时以内起飞的随机。\n"
    "6.已获批后需变更航班、日期或目的地的，应不迟于原获批随机航班计划起飞前20小时重新提交，变更不超过1次。\n"
    "7.因行程有变或其他原因需取消的，应不迟于拟搭乘随机航班计划起飞前4小时联系飞行部值班员（值班电话：13128215380）办理，并同步告知所属分部。\n"
    "8.如遇突发情况请及时联系当日飞行部值班领导。随机申请目前只对异地飞行员开放；"
    "任职值班员或P岗、M岗的异地飞行员在不影响航班任务的前提下，不受本规定相关间隔时间约束。"
    "如有疑问可咨询李宁或王一鸣经理。"
)

DATE_FMT = "yyyy/mm/dd"
TIME_FMT = "HH:MM"
GRAY = PatternFill(
    fill_type="solid",
    fgColor=Color(rgb="FFD9D9D9"),
    bgColor=Color(rgb="FFD9D9D9"),
)
# 三道卡列不要直接铺灰底，否则会盖住条件格式单元格颜色
NO_GRAY_COLS = {14, 15, 16}  # N O P
THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
BOLD = Font(bold=True, name="微软雅黑", size=11)
TITLE = Font(bold=True, name="微软雅黑", size=14)
BODY = Font(name="微软雅黑", size=11)
NOTICE_FONT = Font(name="微软雅黑", size=11)


def _set_name(wb, name: str, attr: str) -> None:
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names.add(DefinedName(name=name, attr_text=attr))


def load_roster(roster_path: Path, division: str, sheet: str = "人员信息") -> list[tuple[str, str]]:
    wb = load_workbook(roster_path, data_only=True, read_only=True)
    if sheet not in wb.sheetnames:
        wb.close()
        raise SystemExit(f"实力表缺少工作表：{sheet}；现有：{wb.sheetnames}")
    ws = wb[sheet]
    rows = ws.iter_rows(values_only=True)
    header = next(rows)
    try:
        i_emp = header.index("员工号")
        i_name = header.index("姓名")
        i_div = header.index("分部")
    except ValueError as e:
        wb.close()
        raise SystemExit(f"人员信息表头缺列（需 员工号／姓名／分部）：{e}") from e

    out: list[tuple[str, str]] = []
    seen = set()
    for row in rows:
        if not row or row[i_emp] is None:
            continue
        div = str(row[i_div] or "").strip()
        if div != division:
            continue
        emp = str(row[i_emp]).strip()
        if emp.endswith(".0"):
            emp = emp[:-2]
        name = str(row[i_name] or "").strip()
        if emp in seen:
            continue
        seen.add(emp)
        out.append((emp, name))
    wb.close()
    if not out:
        raise SystemExit(f"实力表中未筛到分部「{division}」人员")
    return out


def _times_5min() -> list[time]:
    out = []
    for h in range(24):
        for m in range(0, 60, 5):
            out.append(time(h, m))
    return out  # 288


def _formula_a(r: int) -> str:
    return f'=IF(B{r}="","",COUNTA($B$14:B{r}))'


def _formula_n(r: int) -> str:
    return (
        f'=IF(B{r}="","",IF(OR(J{r}="",K{r}=""),"缺上一班结束",'
        f'IF(OR(L{r}="",M{r}=""),"缺下一班",ROUND(((L{r}+M{r})-(J{r}+K{r}))*24,2))))'
    )


def _formula_o(r: int) -> str:
    return (
        f'=IF(B{r}="","",IF(OR(J{r}="",K{r}=""),"缺上一班结束",'
        f'IF(OR(D{r}="",E{r}=""),"缺随机起飞",ROUND(((D{r}+E{r})-(J{r}+K{r}))*24,2))))'
    )


def _formula_p(r: int) -> str:
    return (
        f'=IF(B{r}="","",IF(AND(G{r}<>"广州",G{r}<>"虹桥",G{r}<>"浦东",G{r}<>"深圳"),"不适用",'
        f'IF(OR(D{r}="",E{r}=""),"缺随机起飞",IF(OR(L{r}="",M{r}=""),"缺下一班",'
        f'IF(F{r}="","缺出发城市",IF(IFERROR(VLOOKUP(F{r},下拉选项!$B$2:$C$51,2,FALSE),"")="",'
        f'"缺出发城市时差",ROUND(((L{r}+M{r})-((D{r}+E{r})+VLOOKUP(F{r},下拉选项!$B$2:$C$51,2,FALSE)/24))*24,2)))))))'
    )


def _detail_formula(row: int, last: int) -> str:
    """TEXTJOIN 分项事由次数；last = 总览末行号。"""
    parts = []
    for reason in REASONS:
        cnt = (
            f'COUNTIFS(申请表!C:C,B{row},申请表!I:I,"{reason}",申请表!T:T,"<>是",'
            f'申请表!D:D,">="&F{row},申请表!D:D,"<="&G{row})'
        )
        parts.append(f'IF({cnt}>0,"{reason}"&{cnt}&"次","")')
    joined = ",".join(parts)
    return f'=IF(OR(B{row}="",N(C{row})=0),"",TEXTJOIN("；",TRUE,{joined}))'


def _count_formula(row: int) -> str:
    return (
        f'=IF(B{row}="","",COUNTIFS(申请表!C:C,B{row},申请表!T:T,"<>是",'
        f'申请表!D:D,">="&F{row},申请表!D:D,"<="&G{row}))'
    )


def _rank_formula(row: int, last: int) -> str:
    return (
        f'=IF(B{row}="","",IF(N(C{row})=0,"无排名",'
        f'IF(RANK(C{row},$C$2:$C${last})<=20,RANK(C{row},$C$2:$C${last}),"无排名")))'
    )


def _norm_xl_path(target: str) -> str:
    """Relationship Target 常带前导 /；归一成 zip 内路径 xl/..."""
    tgt = target.lstrip("/")
    if not tgt.startswith("xl/"):
        tgt = "xl/" + tgt
    return tgt


def _sheet_paths_from_zip(zin: zipfile.ZipFile) -> dict[str, str]:
    wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
    rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    out: dict[str, str] = {}
    for m in re.finditer(r'<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb_xml):
        sname, rid = m.group(1), m.group(2)
        tm = re.search(rf'<Relationship[^>]*\bId="{re.escape(rid)}"[^>]*/?>', rels)
        if not tm:
            continue
        tg = re.search(r'\bTarget="([^"]+)"', tm.group(0))
        if not tg:
            continue
        out[sname] = _norm_xl_path(tg.group(1))
    return out


# 条件格式 dxf：不透明底色 + 字色（对齐样例1000；openpyxl 常写出 00 透明色导致 WPS 无底色）
_DXF_RED = (
    '<dxf><font><name val="微软雅黑"/><b val="1"/><color rgb="FFFFFFFF"/><sz val="10"/></font>'
    '<fill><patternFill patternType="solid">'
    '<fgColor rgb="FFEF4444"/><bgColor rgb="FFEF4444"/>'
    "</patternFill></fill></dxf>"
)
_DXF_GREEN = (
    '<dxf><font><name val="微软雅黑"/><b val="1"/><color rgb="FF0F172A"/><sz val="10"/></font>'
    '<fill><patternFill patternType="solid">'
    '<fgColor rgb="FF22C55E"/><bgColor rgb="FF22C55E"/>'
    "</patternFill></fill></dxf>"
)
_DXF_GOLD = (
    '<dxf><fill><patternFill patternType="solid">'
    '<fgColor rgb="FFFFD966"/><bgColor rgb="FFFFD966"/>'
    "</patternFill></fill></dxf>"
)


def _patch_cf_xml(path: Path, overview_last: int) -> None:
    """写入不透明红／绿／金条件格式到申请表 N/O/P 与总览。"""
    cf_app = (
        f'<conditionalFormatting sqref="N{DATA_START}:N{FORMULA_ROWS}">'
        f'<cfRule type="expression" priority="1" dxfId="0">'
        f"<formula>AND(ISNUMBER(N{DATA_START}),N{DATA_START}&lt;60)</formula></cfRule>"
        f'<cfRule type="expression" priority="2" dxfId="1">'
        f"<formula>AND(ISNUMBER(N{DATA_START}),N{DATA_START}&gt;=60)</formula></cfRule>"
        "</conditionalFormatting>"
        f'<conditionalFormatting sqref="O{DATA_START}:O{FORMULA_ROWS}">'
        f'<cfRule type="expression" priority="3" dxfId="0">'
        f"<formula>AND(ISNUMBER(O{DATA_START}),O{DATA_START}&lt;3)</formula></cfRule>"
        f'<cfRule type="expression" priority="4" dxfId="1">'
        f"<formula>AND(ISNUMBER(O{DATA_START}),O{DATA_START}&gt;=3)</formula></cfRule>"
        "</conditionalFormatting>"
        f'<conditionalFormatting sqref="P{DATA_START}:P{FORMULA_ROWS}">'
        f'<cfRule type="expression" priority="5" dxfId="0">'
        f"<formula>AND(ISNUMBER(P{DATA_START}),P{DATA_START}&lt;16)</formula></cfRule>"
        f'<cfRule type="expression" priority="6" dxfId="1">'
        f"<formula>AND(ISNUMBER(P{DATA_START}),P{DATA_START}&gt;=16)</formula></cfRule>"
        "</conditionalFormatting>"
    )
    cf_ov = (
        f'<conditionalFormatting sqref="A2:G{overview_last}">'
        f'<cfRule type="expression" priority="7" dxfId="2">'
        f'<formula>AND($D2&lt;&gt;"",$D2&lt;&gt;"无排名")</formula></cfRule>'
        "</conditionalFormatting>"
    )
    new_dxfs = f'<dxfs count="3">{_DXF_RED}{_DXF_GREEN}{_DXF_GOLD}</dxfs>'

    buf = BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        sheets = _sheet_paths_from_zip(zin)
        app_path = sheets.get("申请表")
        ov_path = sheets.get("总览")
        if not app_path or app_path not in zin.namelist():
            raise RuntimeError(f"申请表 sheet 路径异常: {sheets}")
        if not ov_path or ov_path not in zin.namelist():
            raise RuntimeError(f"总览 sheet 路径异常: {sheets}")

        for item in zin.infolist():
            data = zin.read(item.filename)
            name = item.filename
            if name == "xl/styles.xml":
                text = data.decode("utf-8")
                if re.search(r"<dxfs[^>]*>.*?</dxfs>", text, re.S):
                    text = re.sub(r"<dxfs[^>]*>.*?</dxfs>", new_dxfs, text, count=1, flags=re.S)
                else:
                    text = text.replace("</styleSheet>", new_dxfs + "</styleSheet>")
                data = text.encode("utf-8")
            elif name in (app_path, ov_path):
                text = data.decode("utf-8")
                text = re.sub(
                    r"<conditionalFormatting[^>]*>.*?</conditionalFormatting>",
                    "",
                    text,
                    flags=re.S,
                )
                inject = cf_app if name == app_path else cf_ov
                if "<dataValidations" in text:
                    text = text.replace("<dataValidations", inject + "<dataValidations", 1)
                elif "</worksheet>" in text:
                    text = text.replace("</worksheet>", inject + "</worksheet>", 1)
                else:
                    raise RuntimeError(f"无法插入条件格式: {name}")
                data = text.encode("utf-8")
            zout.writestr(item, data)
    path.write_bytes(buf.getvalue())


def _patch_date_dv_xml(path: Path) -> None:
    """对齐休假表：date + between + 无上下限公式。"""
    buf = BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")

                def repl(m: re.Match) -> str:
                    block = m.group(0)
                    if 'type="date"' not in block:
                        return block
                    sm = re.search(r'sqref="([^"]+)"', block)
                    sqref = sm.group(1) if sm else "D14:D1000 J14:J1000 L14:L1000 R14:R1000"
                    if "D14:D1000" not in sqref:
                        return block
                    return f'<dataValidation type="date" operator="between" allowBlank="1" sqref="{sqref}"/>'

                text = re.sub(
                    r"<dataValidation\b(?=[^>]*type=\"date\")[^>]*(?:/>|>.*?</dataValidation>)",
                    repl,
                    text,
                    flags=re.S,
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
    path.write_bytes(buf.getvalue())


def _fill_dropdown_sheet(ws) -> None:
    headers = ["事由", "城市", "时差_相对广州小时", "是否取消", "分部审核", "时间", "是否已申请"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = BOLD
        cell.alignment = CENTER
    for i, reason in enumerate(REASONS, 2):
        ws.cell(i, 1, reason).alignment = CENTER
    for i, (city, hrs) in enumerate(CITIES, 2):
        ws.cell(i, 2, city).alignment = CENTER
        ws.cell(i, 3, hrs).alignment = CENTER
    for i, v in enumerate(CANCELS, 2):
        ws.cell(i, 4, v).alignment = CENTER
    for i, v in enumerate(AUDITS, 2):
        ws.cell(i, 5, v).alignment = CENTER
    for i, t in enumerate(_times_5min(), 2):
        cell = ws.cell(i, 6, t)
        cell.number_format = TIME_FMT
        cell.alignment = CENTER
    for i, v in enumerate(APPLIED, 2):
        ws.cell(i, 7, v).alignment = CENTER
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 10
    ws.column_dimensions["G"].width = 12


def _add_defined_names(wb) -> None:
    _set_name(wb, "表_事由", "下拉选项!$A$2:$A$31")
    _set_name(wb, "码_事由", "下拉选项!$A$2:$A$31")
    _set_name(wb, "表_城市", "下拉选项!$B$2:$B$51")
    _set_name(wb, "码_城市", "下拉选项!$B$2:$B$51")
    _set_name(wb, "表_取消", "下拉选项!$D$2:$D$2")
    _set_name(wb, "码_取消", "下拉选项!$D$2:$D$2")
    _set_name(wb, "表_审核", "下拉选项!$E$2:$E$3")
    _set_name(wb, "码_审核", "下拉选项!$E$2:$E$3")
    _set_name(wb, "表_时间", "下拉选项!$F$2:$F$289")
    _set_name(wb, "码_时间", "下拉选项!$F$2:$F$289")
    _set_name(wb, "表_已申请", "下拉选项!$G$2:$G$2")
    _set_name(wb, "码_已申请", "下拉选项!$G$2:$G$2")


def _solid(rgb8: str) -> PatternFill:
    """Must use opaque ARGB (FFxxxxxx) on BOTH fg and bg — 否则 WPS 常不显示条件格式底色。"""
    c = Color(rgb=rgb8)
    return PatternFill(fill_type="solid", fgColor=c, bgColor=c)


def _red_green_cf(ws, col_letter: str, threshold: int) -> None:
    # 对齐昨日样例1000：红底白粗字／绿底深粗字
    red = _solid("FFEF4444")
    green = _solid("FF22C55E")
    red_font = Font(name="微软雅黑", bold=True, size=10, color=Color(rgb="FFFFFFFF"))
    green_font = Font(name="微软雅黑", bold=True, size=10, color=Color(rgb="FF0F172A"))
    rng = f"{col_letter}{DATA_START}:{col_letter}{FORMULA_ROWS}"
    cell = f"{col_letter}{DATA_START}"
    ws.conditional_formatting.add(
        rng,
        FormulaRule(
            formula=[f"AND(ISNUMBER({cell}),{cell}<{threshold})"],
            fill=red,
            font=red_font,
        ),
    )
    ws.conditional_formatting.add(
        rng,
        FormulaRule(
            formula=[f"AND(ISNUMBER({cell}),{cell}>={threshold})"],
            fill=green,
            font=green_font,
        ),
    )


def _build_apply_sheet(ws, division: str) -> None:
    ws.merge_cells("A1:U1")
    ws.merge_cells("A2:U12")
    title = ws["A1"]
    title.value = f"{division}随机置位申请表"
    title.font = TITLE
    title.alignment = Alignment(horizontal="center", vertical="center")
    notice = ws["A2"]
    notice.value = NOTICE
    notice.font = NOTICE_FONT
    notice.alignment = LEFT_TOP
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 130

    headers = [
        "序号",
        "员工号",
        "姓名",
        "随机航班日期",
        "随机起飞时间",
        "出发城市",
        "目的城市",
        "随机航班号",
        "申请事由",
        "上一班任务\n结束日期",
        "上一班任务\n结束时间",
        "下一班任务\n开始日期",
        "下一班任务\n开始时间",
        "两班任务间隔小时\n(须≥60)",
        "离上一班结束间隔小时\n(须≥3)",
        "距下一班间隔小时\n(须≥16)",
        "备注",
        "填写日期",
        "分部审核",
        "是否取消",
        "是否已申请\n(排班室填)",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(13, c, h)
        cell.font = BOLD
        cell.alignment = CENTER
        cell.border = THIN

    widths = {
        "A": 6,
        "B": 10,
        "C": 12,
        "D": 12,
        "E": 10,
        "F": 10,
        "G": 10,
        "H": 12,
        "I": 14,
        "J": 12,
        "K": 10,
        "L": 12,
        "M": 10,
        "N": 14,
        "O": 14,
        "P": 14,
        "Q": 18,
        "R": 12,
        "S": 10,
        "T": 10,
        "U": 14,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    for r in range(DATA_START, FORMULA_ROWS + 1):
        ws.cell(r, 1, _formula_a(r)).alignment = CENTER
        for c in range(2, 22):
            ws.cell(r, c).alignment = CENTER
            ws.cell(r, c).border = THIN
        for c in (4, 10, 12, 18):
            ws.cell(r, c).number_format = DATE_FMT
        for c in (5, 11, 13):
            ws.cell(r, c).number_format = TIME_FMT
        ws.cell(r, 14, _formula_n(r))
        ws.cell(r, 15, _formula_o(r))
        ws.cell(r, 16, _formula_p(r))

    # validations
    dv_time = DataValidation(type="list", formula1="表_时间", allow_blank=True)
    dv_time.sqref = "E14:E1000 K14:K1000 M14:M1000"
    dv_city = DataValidation(type="list", formula1="表_城市", allow_blank=True)
    dv_city.sqref = "F14:G1000"
    dv_reason = DataValidation(type="list", formula1="表_事由", allow_blank=True)
    dv_reason.sqref = "I14:I1000"
    dv_cancel = DataValidation(type="list", formula1="表_取消", allow_blank=True)
    dv_cancel.sqref = "T14:T1000"
    dv_applied = DataValidation(type="list", formula1="表_已申请", allow_blank=True)
    dv_applied.sqref = "U14:U1000"
    dv_audit = DataValidation(type="list", formula1="表_审核", allow_blank=True)
    dv_audit.sqref = "S14:S1000"
    dv_date = DataValidation(type="date", operator="between", allow_blank=True)
    dv_date.formula1 = None
    dv_date.formula2 = None
    dv_date.showInputMessage = False
    dv_date.showErrorMessage = False
    dv_date.sqref = "D14:D1000 J14:J1000 L14:L1000 R14:R1000"
    for dv in (dv_time, dv_city, dv_reason, dv_cancel, dv_applied, dv_audit, dv_date):
        ws.add_data_validation(dv)

    _red_green_cf(ws, "N", 60)
    _red_green_cf(ws, "O", 3)
    _red_green_cf(ws, "P", 16)

    ws.auto_filter.ref = "A13:U14"
    ws.freeze_panes = "A14"


def _write_empty_sample_row(ws) -> None:
    r = DATA_START
    values = {
        2: "900001",
        3: "样例姓名",
        4: date(2026, 3, 18),
        5: time(14, 30),
        6: "上海",
        7: "广州",
        8: "CZXXXX",
        9: "执行航班去程",
        10: date(2026, 3, 17),
        11: time(20, 0),
        12: date(2026, 3, 20),
        13: time(10, 0),
        17: "请勿删除",
        18: date(2026, 3, 16),
        # 19 分部审核／20 是否取消／21 是否已申请：默认空白
    }
    for c, v in values.items():
        cell = ws.cell(r, c, v)
        if c in (4, 10, 12, 18):
            cell.number_format = DATE_FMT
        if c in (5, 11, 13):
            cell.number_format = TIME_FMT
    for c in range(1, 22):
        if c not in NO_GRAY_COLS:
            ws.cell(r, c).fill = GRAY


def _build_overview(ws, people: list[tuple[str, str]]) -> None:
    headers = ["员工号", "姓名", "申请随机次数", "排名", "详情", "统计开始日期", "统计结束日期"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = BOLD
        cell.alignment = CENTER
        cell.border = THIN
    last = 1 + len(people)
    for i, (emp, name) in enumerate(people):
        r = i + 2
        ws.cell(r, 1, emp).alignment = CENTER
        ws.cell(r, 2, name).alignment = CENTER
        ws.cell(r, 3, _count_formula(r)).alignment = CENTER
        ws.cell(r, 4, _rank_formula(r, last)).alignment = CENTER
        ws.cell(r, 5, _detail_formula(r, last)).alignment = CENTER
        ws.cell(r, 6, "=DATE(YEAR(TODAY()),1,1)").number_format = DATE_FMT
        ws.cell(r, 7, "=DATE(YEAR(TODAY()),12,31)").number_format = DATE_FMT
        for c in range(1, 8):
            ws.cell(r, c).border = THIN
            ws.cell(r, c).alignment = CENTER

    gold = _solid("FFFFD966")  # 不透明金黄，与昨日样例一致
    ws.conditional_formatting.add(
        f"A2:G{last}",
        FormulaRule(formula=['AND($D2<>"",$D2<>"无排名")'], fill=gold),
    )
    widths = {"A": 12, "B": 18, "C": 12, "D": 10, "E": 40, "F": 14, "G": 14}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{last}"


def build_workbook(division: str, people: list[tuple[str, str]], *, with_demo_row: bool) -> Workbook:
    wb = Workbook()
    # sheet order: 申请表 → 总览 → 下拉选项
    ws_app = wb.active
    ws_app.title = "申请表"
    ws_ov = wb.create_sheet("总览")
    ws_opt = wb.create_sheet("下拉选项")

    _fill_dropdown_sheet(ws_opt)
    _add_defined_names(wb)
    _build_apply_sheet(ws_app, division)
    if with_demo_row:
        _write_empty_sample_row(ws_app)
    _build_overview(ws_ov, people)
    return wb


def _gen_sample_rows(people: list[tuple[str, str]], n: int = 987, seed: int = 20261230) -> list[dict]:
    rng = random.Random(seed)
    city_names = [c for c, _ in CITIES]
    rows = []
    base = datetime(2026, 1, 1, 0, 0)
    for i in range(n):
        emp, name = people[i % len(people)]
        # diversify counts: earlier people appear more
        if i < 200:
            emp, name = people[i % max(1, min(20, len(people)))]
        dep = rng.choice(city_names)
        dest = rng.choice(EXEC_DESTS + city_names)
        reason = rng.choice(REASONS)
        fly = base + timedelta(
            days=rng.randint(0, 300),
            hours=rng.randint(0, 23),
            minutes=rng.choice([0, 5, 10, 15, 20, 25, 30, 35, 40, 45, 50, 55]),
        )
        fly_d, fly_t = fly.date(), time(fly.hour, fly.minute - fly.minute % 5)
        prev = datetime.combine(fly_d, fly_t) - timedelta(hours=rng.choice([2, 4, 8, 20, 40, 70]))
        nxt = datetime.combine(fly_d, fly_t) + timedelta(hours=rng.choice([10, 14, 18, 30, 65, 80]))
        cancel = "是" if rng.random() < 0.05 else None  # 空白＝不取消
        applied = "是" if rng.random() < 0.35 else None  # 空白＝排班室未勾
        # 多数空白；少数同意／不同意
        audit = rng.choice([None, None, None, "同意", "不同意"])
        rows.append(
            {
                "emp": emp,
                "name": name,
                "fly_d": fly_d,
                "fly_t": fly_t,
                "dep": dep,
                "dest": dest,
                "flight": f"CZ{rng.randint(3000, 3999)}",
                "reason": reason,
                "prev_d": prev.date(),
                "prev_t": time(prev.hour, (prev.minute // 5) * 5),
                "next_d": nxt.date(),
                "next_t": time(nxt.hour, (nxt.minute // 5) * 5),
                "note": rng.choice(["", "三道卡均够", "试用样本", ""]),
                "fill_d": fly_d - timedelta(days=1),
                "audit": audit,
                "cancel": cancel,
                "applied": applied,
            }
        )
    return rows


def fill_sample_data(wb: Workbook, people: list[tuple[str, str]]) -> None:
    ws = wb["申请表"]
    # clear demo gray if any
    for c in range(1, 22):
        ws.cell(DATA_START, c).fill = PatternFill()
    samples = _gen_sample_rows(people)
    for i, s in enumerate(samples):
        r = DATA_START + i
        if r > FORMULA_ROWS:
            break
        ws.cell(r, 2, s["emp"])
        ws.cell(r, 3, s["name"])
        ws.cell(r, 4, s["fly_d"]).number_format = DATE_FMT
        ws.cell(r, 5, s["fly_t"]).number_format = TIME_FMT
        ws.cell(r, 6, s["dep"])
        ws.cell(r, 7, s["dest"])
        ws.cell(r, 8, s["flight"])
        ws.cell(r, 9, s["reason"])
        ws.cell(r, 10, s["prev_d"]).number_format = DATE_FMT
        ws.cell(r, 11, s["prev_t"]).number_format = TIME_FMT
        ws.cell(r, 12, s["next_d"]).number_format = DATE_FMT
        ws.cell(r, 13, s["next_t"]).number_format = TIME_FMT
        ws.cell(r, 17, s["note"])
        ws.cell(r, 18, s["fill_d"]).number_format = DATE_FMT
        ws.cell(r, 19, s["audit"])
        ws.cell(r, 20, s["cancel"])
        ws.cell(r, 21, s["applied"])
        for c in range(1, 22):
            if c not in NO_GRAY_COLS:
                ws.cell(r, c).fill = GRAY
    # filter to used range
    last = DATA_START + len(samples) - 1
    ws.auto_filter.ref = f"A13:U{min(last, FORMULA_ROWS)}"


def save_book(wb: Workbook, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ov = wb["总览"]
    overview_last = 1
    for r in range(2, ov.max_row + 1):
        if ov.cell(r, 1).value or ov.cell(r, 2).value:
            overview_last = r
    wb.save(path)
    wb.close()
    _patch_date_dv_xml(path)
    _patch_cf_xml(path, overview_last)


def structural_fingerprint(path: Path) -> dict:
    wb = load_workbook(path, data_only=False)
    app = wb["申请表"]
    opt = wb["下拉选项"]
    ov = wb["总览"]
    people = []
    for r in range(2, ov.max_row + 1):
        e, n = ov.cell(r, 1).value, ov.cell(r, 2).value
        if e or n:
            people.append((str(e), str(n) if n else ""))
    fp = {
        "sheets": wb.sheetnames,
        "names": {n: wb.defined_names[n].attr_text for n in wb.defined_names},
        "title": app["A1"].value,
        "headers": [app.cell(13, c).value for c in range(1, 22)],
        "opt_headers": [opt.cell(1, c).value for c in range(1, 8)],
        "A14": app["A14"].value,
        "N14": app["N14"].value,
        "O14": app["O14"].value,
        "P14": app["P14"].value,
        "people_n": len(people),
        "people_set": sorted(people),
        "dv": sorted(
            (dv.type, str(dv.formula1), str(dv.sqref))
            for dv in app.data_validations.dataValidation
        ),
        "notice_len": len(str(app["A2"].value or "")),
    }
    wb.close()
    return fp


def compare_empty(old: Path, new: Path) -> list[str]:
    a, b = structural_fingerprint(old), structural_fingerprint(new)
    diffs = []
    for key in ("sheets", "names", "headers", "opt_headers", "A14", "N14", "O14", "P14", "dv", "people_n"):
        if a.get(key) != b.get(key):
            diffs.append(f"{key} 不一致")
    if a["people_set"] != b["people_set"]:
        only_a = set(a["people_set"]) - set(b["people_set"])
        only_b = set(b["people_set"]) - set(a["people_set"])
        diffs.append(f"名册差异 only_old={len(only_a)} only_new={len(only_b)}")
    if a["title"] != b["title"]:
        diffs.append(f"标题: {a['title']!r} vs {b['title']!r}")
    if abs(a["notice_len"] - b["notice_len"]) > 5:
        diffs.append(f"规定条文长度差异 {a['notice_len']} vs {b['notice_len']}")
    return diffs


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="生成分部随机置位申请簿（空表／样例）")
    ap.add_argument("--division", required=True, help="分部名，如 一分部／二分部／三分部／四分部")
    ap.add_argument("--roster", required=True, type=Path, help="实力表 xlsx 路径（含「人员信息」）")
    ap.add_argument("--outdir", type=Path, default=DEFAULT_OUTDIR, help="输出目录")
    ap.add_argument("--sample", action="store_true", help="同时生成样例簿")
    ap.add_argument("--sync-desktop", action="store_true", help="同步到桌面（仅两本正式名，不含1230）")
    ap.add_argument("--compare", type=Path, default=None, help="与既有空表对照结构／名册")
    args = ap.parse_args(argv)

    division = args.division.strip()
    roster_path = args.roster.expanduser().resolve()
    if not roster_path.exists():
        raise SystemExit(f"找不到实力表：{roster_path}")

    people = load_roster(roster_path, division)
    print(f"[bro] 分部={division} 人数={len(people)} 来源={roster_path.name}")

    outdir: Path = args.outdir
    empty_name = f"{division}随机置位申请_空表.xlsx"
    sample_name = f"{division}随机置位申请簿_样例100.xlsx"
    empty_path = outdir / empty_name
    sample_path = outdir / sample_name

    wb = build_workbook(division, people, with_demo_row=True)
    save_book(wb, empty_path)
    print(f"[bro] wrote {empty_path}")

    if args.sample:
        wb2 = build_workbook(division, people, with_demo_row=False)
        fill_sample_data(wb2, people)
        save_book(wb2, sample_path)
        print(f"[bro] wrote {sample_path}")

    if args.compare:
        cmp_path = args.compare.expanduser().resolve()
        if not cmp_path.exists():
            print(f"[bro] compare skip, missing {cmp_path}")
        else:
            diffs = compare_empty(cmp_path, empty_path)
            if not diffs:
                print("[bro] compare OK：与对照空表结构／名册一致")
            else:
                print("[bro] compare 差异：")
                for d in diffs:
                    print(" -", d)

    if args.sync_desktop:
        # only the two formal names; never write *-空-1230*
        shutil.copy2(empty_path, DESKTOP / empty_name)
        print(f"[bro] desktop <- {empty_name}")
        # remove legacy 1230 if present
        legacy = DESKTOP / f"{division}随机置位申请表-空-1230.xlsx"
        if legacy.exists():
            legacy.unlink()
            print(f"[bro] removed legacy {legacy.name}")
        if args.sample and sample_path.exists():
            shutil.copy2(sample_path, DESKTOP / sample_name)
            print(f"[bro] desktop <- {sample_name}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
