# -*- coding: utf-8 -*-
"""
分摊表 -> 研发支出辅助账  核心逻辑（纯 openpyxl，平台插件内共用）

本文件由桌面版的 core.py 迁移而来，差异只有一处：
  入参一律接受「路径 或 文件对象（BytesIO）」，
  这样 Web 侧上传的字节流可以直接喂进来，不用落磁盘。

输入：研发费月分摊表（每个月一个 sheet，人员明细 + 各项目工时/占比/金额）
输出：2021 版研发支出辅助账（每个项目一个工作表，版式克隆自 2021 版样表）

兼容性说明：
- 表头起始行自动探测（第 1 行有标题、表头从第 2 行开始的模板也能读）
- 项目列数不固定：识别表头里的 RD06/RD07… 等代号，1 个月 2 个、7 个月 7 个都行
- 列位置按表头文字定位，模板调列序无需改代码

命令行用法：
    python core.py 分摊表.xlsx 辅助账模板.xlsx 输出.xlsx
"""
from __future__ import annotations

import calendar
import datetime
import math
import re
from copy import copy
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# 辅助账费用明细列（G~N）
LEDGER_COLS = {
    "人员人工费用": 7,      # G
    "直接投入费用": 8,      # H
    "折旧费用": 9,          # I
    "无形资产摊销": 10,     # J
    "新产品设计费等": 11,   # K
    "其他相关费用": 12,     # L
    "委托境内研发": 13,     # M
    "委托境外研发": 14,     # N
}
LEDGER_COL_ORDER = list(LEDGER_COLS.keys())


@dataclass(frozen=True)
class CostItem:
    key: str
    name: str
    summary_tpl: str
    default_ledger: str
    base_path: Tuple[str, ...]     # 分摊表原始金额列表头路径
    amount_path: Tuple[str, ...]   # 分摊表研发金额列表头路径（不含 RDxx）

    def summary(self, month: int) -> str:
        return self.summary_tpl.format(m=month)


# 顺序即辅助账中的行顺序（工资/养老/医疗/失业/工伤/公积金/年金/补充医疗）
COST_ITEMS: List[CostItem] = [
    CostItem("wage", "工资", "{m}月计提工资", "人员人工费用",
             ("应发工资",), ("工资研发金额",)),
    CostItem("pension", "养老保险", "{m}月养老保险", "人员人工费用",
             ("公司部分保险费", "基本养老"), ("保险研发金额", "养老")),
    CostItem("medical", "医疗保险", "{m}月医疗保险", "人员人工费用",
             ("公司部分保险费", "基本医疗"), ("保险研发金额", "基本医疗")),
    CostItem("unemployment", "失业保险", "{m}月失业保险", "人员人工费用",
             ("公司部分保险费", "失业"), ("保险研发金额", "失业")),
    CostItem("injury", "工伤保险", "{m}月工伤保险", "人员人工费用",
             ("公司部分保险费", "工伤"), ("保险研发金额", "工伤")),
    CostItem("housing", "住房公积金", "{m}月住房公积金", "人员人工费用",
             ("公积金",), ("公积金研发金额",)),
    CostItem("annuity", "企业年金", "{m}月企业年金", "其他相关费用",
             ("企业年金",), ("其他费用", "企业年金")),
    CostItem("supp_medical", "补充医疗保险", "{m}月补充医疗保险", "其他相关费用",
             ("补充医疗保险",), ("其他费用", "补充医疗保险")),
]
COST_ITEM_MAP = {c.key: c for c in COST_ITEMS}


@dataclass
class ProjectMap:
    """分摊表中的项目列（如 RD06）→ 辅助账项目"""
    rd_code: str = ""          # 分摊表里的项目代号
    code: str = ""             # 辅助账里的项目编号（留空则用 rd_code）
    name: str = ""
    status: str = ""
    expense_type: str = "费用化"
    enabled: bool = True

    @property
    def ledger_code(self) -> str:
        return self.code or self.rd_code


@dataclass
class Settings:
    projects: List[ProjectMap] = field(default_factory=list)
    ledger_map: Dict[str, str] = field(
        default_factory=lambda: {c.key: c.default_ledger for c in COST_ITEMS}
    )
    # auto=优先用分摊表已算金额；rd_hours=工时/参与研发工时合计；std_hours=工时/标准工时总额
    ratio_mode: str = "auto"
    voucher_kind: str = "记字"
    include_check_sheet: bool = False
    split_sheets: bool = True    # True = 每个项目一个工作表；False = 全部块排在一张表
    keep_empty: bool = True      # 项目金额全为 0 时也生成空白辅助账
    fit_print: bool = False      # 打印时按页宽缩放到一页宽（默认关，与原版一致）


# ---------------------------------------------------------------- 表头识别
_RD_RE = re.compile(r"^RD\s*0*(\d{1,3})$", re.IGNORECASE)


def _txt(v) -> str:
    if v is None:
        return ""
    return str(v).replace("\n", "").replace(" ", "").strip()


def _rd_of_text(t: str) -> Optional[str]:
    m = _RD_RE.match(t)
    if not m:
        return None
    return f"RD{int(m.group(1)):02d}"


@dataclass
class Layout:
    title: str
    month: int
    year: int
    header_row: int
    data_row: int
    name_col: int
    empno_col: int
    base_cols: Dict[str, int]
    amount_cols: Dict[str, Dict[str, int]]     # fee_key -> {项目代号: 列}
    hours_cols: Dict[str, int]                 # 项目代号 -> 列
    ratio_cols: Dict[str, int]
    std_hours_col: int
    std_days_col: int
    hpd_col: int
    rd_total_col: int
    codes: List[str] = field(default_factory=list)


_MONTH_SHEET_RE = re.compile(r"(\d{1,2})\s*月")


def _month_of(ws, title: str) -> Optional[int]:
    m = _MONTH_SHEET_RE.search(title)
    if m:
        v = int(m.group(1))
        if 1 <= v <= 12:
            return v
    for r in range(1, min(ws.max_row, 12) + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, (datetime.date, datetime.datetime)):
            return v.month
        if isinstance(v, str):
            mm = re.search(r"\d{4}\D{0,2}(\d{1,2})", v)
            if mm and 1 <= int(mm.group(1)) <= 12:
                return int(mm.group(1))
    return None


def _year_of(ws) -> Optional[int]:
    for r in range(1, min(ws.max_row, 12) + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, (datetime.date, datetime.datetime)):
            return v.year
        if isinstance(v, str):
            m = re.search(r"(20\d{2})", v)
            if m:
                return int(m.group(1))
    return None


def _find_header_row(ws) -> Optional[int]:
    """表头行（含「研发月份 / 应发工资 / 工号」的那一行），允许上面有标题行"""
    max_c = min(ws.max_column, 80)
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = {_txt(ws.cell(r, c).value) for c in range(1, max_c + 1)}
        if vals & {"研发月份", "应发工资", "工号"}:
            return r
    return None


def detect_layout(ws) -> Optional[Layout]:
    """按表头文字定位列与项目代号；识别不出返回 None"""
    h = _find_header_row(ws)
    if h is None:
        return None
    max_c = min(ws.max_column, 200)
    rows = [[_txt(ws.cell(h + i, c).value) for c in range(1, max_c + 1)] for i in range(3)]
    r1, r2, r3 = rows

    group1: List[str] = []
    cur = ""
    for t in r1:
        if t:
            cur = t
        group1.append(cur)

    group2: List[str] = []
    cur = ""
    for t in r2:
        if t and not _rd_of_text(t):
            cur = t
        group2.append(cur)

    def rd_of(i: int) -> Optional[str]:
        for t in (r3[i], r2[i]):
            code = _rd_of_text(t)
            if code:
                return code
        return None

    def find_label(label: str, row: int) -> Optional[int]:
        src = (r1, r2, r3)[row - 1]
        for i, t in enumerate(src):
            if t == label:
                return i + 1
        for i, t in enumerate(src):
            if len(t) > 1 and (label in t or t in label):
                return i + 1
        return None

    codes: List[str] = []
    for i in range(max_c):
        c = rd_of(i)
        if c and c not in codes:
            codes.append(c)
    codes.sort(key=lambda x: int(re.sub(r"\D", "", x)))
    if not codes:
        return None

    def pick(path: Tuple[str, ...]) -> Dict[str, int]:
        out: Dict[str, int] = {}
        for i in range(max_c):
            if group1[i] != path[0]:
                continue
            if len(path) > 1 and group2[i] != path[1]:
                continue
            code = rd_of(i)
            if code and code not in out:
                out[code] = i + 1
        return out

    base_cols: Dict[str, int] = {}
    for item in COST_ITEMS:
        if len(item.base_path) == 1:
            col = find_label(item.base_path[0], 1)
        else:
            col = None
            for i in range(max_c):
                if group1[i] == item.base_path[0] and group2[i] == item.base_path[1]:
                    col = i + 1
                    break
        if col:
            base_cols[item.key] = col
    if "wage" not in base_cols:
        return None

    amount_cols: Dict[str, Dict[str, int]] = {}
    for item in COST_ITEMS:
        cols = pick(item.amount_path)
        if cols:
            amount_cols[item.key] = cols

    hours = pick(("研发工时",))
    ratio = pick(("研发占比",))
    if not hours and not ratio and not amount_cols:
        return None

    month = _month_of(ws, ws.title)
    if month is None:
        return None

    return Layout(
        title=ws.title,
        month=month,
        year=_year_of(ws) or datetime.date.today().year,
        header_row=h,
        data_row=h + 3,
        name_col=find_label("姓名", 1) or 3,
        empno_col=find_label("工号", 1) or 2,
        base_cols=base_cols,
        amount_cols=amount_cols,
        hours_cols=hours,
        ratio_cols=ratio,
        std_hours_col=find_label("标准工时总额", 2) or 0,
        std_days_col=find_label("标准工作天数", 2) or 0,
        hpd_col=find_label("每天工作小时", 2) or 0,
        rd_total_col=find_label("研发工时合计", 1) or 0,
        codes=codes,
    )


def _num(v) -> Optional[float]:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if not s or s.startswith("#"):
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _money(v: float) -> float:
    return round(v + 1e-9, 2)


def _iter_employee_rows(ws, lay: Layout):
    for r in range(lay.data_row, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and "合计" in a:
            break
        name = ws.cell(r, lay.name_col).value
        no = ws.cell(r, lay.empno_col).value
        if name is None and no is None:
            break
        yield r


# ---------------------------------------------------------------- 解析分摊表
@dataclass
class ParseResult:
    periods: List[Tuple[int, int]] = field(default_factory=list)
    codes: List[str] = field(default_factory=list)          # 全部项目代号
    month_codes: Dict[Tuple[int, int], List[str]] = field(default_factory=dict)
    # 项目代号 -> 月份 -> 费用 -> 金额
    project_amounts: Dict[str, Dict[Tuple[int, int], Dict[str, float]]] = field(default_factory=dict)
    project_ratio: Dict[str, Dict[Tuple[int, int], float]] = field(default_factory=dict)
    # 设备表来的折旧：项目代号 -> 月份 -> 金额
    dep: Dict[str, Dict[Tuple[int, int], float]] = field(default_factory=dict)
    dep_devices: int = 0
    employee_count: Dict[Tuple[int, int], int] = field(default_factory=dict)
    warnings: List[str] = field(default_factory=list)
    sheet_count: int = 0


def parse_allocation(src, settings: Settings, progress=None) -> ParseResult:
    """src：分摊表的路径或文件对象。"""
    res = ParseResult()
    wb = openpyxl.load_workbook(src, data_only=True)

    sheets: List[Tuple[int, object, Layout]] = []
    for ws in wb.worksheets:
        lay = detect_layout(ws)
        if lay is None:
            if _MONTH_SHEET_RE.search(ws.title):
                res.warnings.append(f"《{ws.title}》表头不符合分摊表结构，已跳过")
            continue
        sheets.append((lay.month, ws, lay))
    sheets.sort(key=lambda t: t[0])
    res.sheet_count = len(sheets)
    if not sheets:
        raise ValueError(
            "没有识别到分摊表页面。请确认：\n"
            "· 工作表名含「X月」；\n"
            "· 表头里有「研发月份/应发工资/工号」，且项目列写着 RD06、RD07 这样的代号。"
        )

    all_codes: List[str] = []
    for _, _, lay in sheets:
        for c in lay.codes:
            if c not in all_codes:
                all_codes.append(c)
    all_codes.sort(key=lambda x: int(re.sub(r"\D", "", x)))
    res.codes = all_codes

    skipped: Dict[str, List[int]] = {}

    for month, ws, lay in sheets:
        period = (lay.year, month)
        rows = list(_iter_employee_rows(ws, lay))
        if not rows:
            res.warnings.append(f"{month}月：没有人员明细，已跳过")
            continue
        res.periods.append(period)
        res.month_codes[period] = list(lay.codes)
        res.employee_count[period] = len(rows)

        base_total = {c.key: 0.0 for c in COST_ITEMS}
        proj_amount = {code: {c.key: 0.0 for c in COST_ITEMS} for code in lay.codes}
        proj_ratio = {code: 0.0 for code in lay.codes}
        proj_hours = {code: 0.0 for code in lay.codes}
        used_amount_col = {code: 0 for code in lay.codes}
        std_hours_sum = 0.0

        for r in rows:
            base = {}
            for c in COST_ITEMS:
                col = lay.base_cols.get(c.key)
                base[c.key] = (_num(ws.cell(r, col).value) or 0.0) if col else 0.0
            for k, v in base.items():
                base_total[k] += v

            hours = {
                code: (_num(ws.cell(r, col).value) or 0.0) if col else 0.0
                for code, col in lay.hours_cols.items()
            }
            for code, v in hours.items():
                proj_hours[code] += v

            std_hours = _num(ws.cell(r, lay.std_hours_col).value) if lay.std_hours_col else None
            if not std_hours and lay.std_days_col and lay.hpd_col:
                days = _num(ws.cell(r, lay.std_days_col).value) or 0.0
                hpd = _num(ws.cell(r, lay.hpd_col).value) or 0.0
                std_hours = days * hpd if days and hpd else None
            if std_hours:
                std_hours_sum += std_hours

            rd_total = _num(ws.cell(r, lay.rd_total_col).value) if lay.rd_total_col else None
            if not rd_total:
                rd_total = sum(hours.values())

            ratios = {}
            for code in lay.codes:
                ratio = None
                col = lay.ratio_cols.get(code)
                if col:
                    ratio = _num(ws.cell(r, col).value)
                if (ratio is None or ratio == 0) and hours.get(code, 0) > 0:
                    denom = rd_total if settings.ratio_mode == "rd_hours" else (std_hours or rd_total)
                    if denom:
                        ratio = hours[code] / denom
                ratios[code] = ratio or 0.0
                proj_ratio[code] += ratios[code]

            for code in lay.codes:
                for c in COST_ITEMS:
                    amt = None
                    col = (lay.amount_cols.get(c.key) or {}).get(code)
                    if col:
                        amt = _num(ws.cell(r, col).value)
                        if amt is not None and (amt != 0 or ratios[code] == 0):
                            used_amount_col[code] += 1
                        elif amt == 0 and ratios[code] > 0:
                            amt = None    # 缓存为 0 但占比有值 → 重算
                    if amt is None:
                        amt = base[c.key] * ratios[code]
                    proj_amount[code][c.key] += amt

        month_sum = 0.0
        for code in all_codes:
            if code in proj_amount:
                items = {k: _money(v) for k, v in proj_amount[code].items()}
            else:
                items = {c.key: 0.0 for c in COST_ITEMS}
            res.project_amounts.setdefault(code, {})[period] = items
            res.project_ratio.setdefault(code, {})[period] = proj_ratio.get(code, 0.0)
            month_sum += sum(items.values())

        for code in lay.codes:
            if proj_hours.get(code) and not used_amount_col.get(code) and month_sum:
                res.warnings.append(
                    f"{month}月 {code}：分摊表研发金额为空，已按工时占比计算")

        if month_sum < 0.005:
            if not any(base_total.values()):
                why = "没有工资/社保数据"
            elif not any(proj_hours.values()):
                why = "研发工时为空"
            elif std_hours_sum < 0.005:
                why = "标准工时总额为 0（考勤天数没取到），占比算不出来"
            else:
                why = "占比为 0"
            skipped.setdefault(why, []).append(month)

    wb.close()
    for why, months in skipped.items():
        res.warnings.append(f"{_month_span(months)}：{why}，这些月份不计入辅助账")
    return res


def _month_span(months: List[int]) -> str:
    ms = sorted(set(months))
    if not ms:
        return ""
    if len(ms) == 1:
        return f"{ms[0]}月"
    if ms == list(range(ms[0], ms[-1] + 1)):
        return f"{ms[0]}~{ms[-1]}月"
    return "、".join(f"{m}月" for m in ms)


# ---------------------------------------------------------------- 设备表（折旧）
@dataclass
class EquipResult:
    """设备表解析结果：项目代号 -> 月份 -> 折旧分摊金额"""
    periods: List[Tuple[int, int]] = field(default_factory=list)
    codes: List[str] = field(default_factory=list)
    by_project: Dict[str, Dict[Tuple[int, int], float]] = field(default_factory=dict)
    by_month: Dict[Tuple[int, int], float] = field(default_factory=dict)
    devices: int = 0
    warnings: List[str] = field(default_factory=list)


def parse_equipment(src) -> EquipResult:
    """解析「研发费月分摊表-设备」。

    结构：表头两行（设备编号 / 设备名称 / 月折旧 / 标准工时 / 研发工时 Q~S /
    研发占比 T~V / 折旧分摊研发金额 W~Y），数据行从表头下一行开始，遇到「合计」停。

    金额优先取「折旧分摊研发金额」的缓存值；取不到时按 月折旧 × 占比 现场补算。
    """
    res = EquipResult()
    wb = openpyxl.load_workbook(src, data_only=True)

    sheets: List[Tuple[int, object]] = []
    for ws in wb.worksheets:
        m = _month_of(ws, ws.title)
        if m is not None:
            sheets.append((m, ws))
    if not sheets:
        raise ValueError("设备表里没识别到「X月」分摊页，请确认工作表名带月份")
    sheets.sort(key=lambda t: t[0])

    all_codes: List[str] = []
    for month, ws in sheets:
        year = _year_of(ws) or datetime.date.today().year
        period = (year, month)
        max_c = min(ws.max_column, 120)

        h = None
        for r in range(1, min(ws.max_row, 8) + 1):
            vals = {_txt(ws.cell(r, c).value) for c in range(1, max_c + 1)}
            if vals & {"设备名称", "月折旧", "设备编号"}:
                h = r
                break
        if h is None:
            res.warnings.append("《%s》没找到设备表表头，已跳过" % ws.title)
            continue

        r1 = [_txt(ws.cell(h, c).value) for c in range(1, max_c + 1)]
        r2 = [_txt(ws.cell(h + 1, c).value) for c in range(1, max_c + 1)]

        group1: List[str] = []
        cur = ""
        for t in r1:
            if t:
                cur = t
            group1.append(cur)

        def rd_at(i: int):
            for t in (r2[i], r1[i]):
                code = _rd_of_text(t)
                if code:
                    return code
            return None

        def find(col_label: str, row_no: int):
            src_row = r1 if row_no == 1 else r2
            for i, t in enumerate(src_row):
                if t == col_label:
                    return i + 1
            for i, t in enumerate(src_row):
                if len(t) > 1 and (col_label in t or t in col_label):
                    return i + 1
            return 0

        amount_cols: Dict[str, int] = {}
        ratio_cols: Dict[str, int] = {}
        hour_cols: Dict[str, int] = {}
        for i in range(max_c):
            code = rd_at(i)
            if not code:
                continue
            g = group1[i]
            if "折旧" in g and "金额" in g:
                amount_cols.setdefault(code, i + 1)
            elif "占比" in g:
                ratio_cols.setdefault(code, i + 1)
            elif "研发工时" in g:
                hour_cols.setdefault(code, i + 1)
        if not amount_cols:
            res.warnings.append("《%s》没找到「折旧分摊研发金额」列，已跳过" % ws.title)
            continue

        for code in amount_cols:
            if code not in all_codes:
                all_codes.append(code)

        dep_col = find("月折旧", 1)
        name_col = find("设备名称", 1) or 3
        std_total_col = find("标准工时总额", 2) or find("月标准工时总额", 2)

        month_amount = 0.0
        r = h + 1
        while r <= ws.max_row:
            a = ws.cell(r, 1).value
            if isinstance(a, str) and "合计" in a:
                break
            name = ws.cell(r, name_col).value
            if not name:
                r += 1
                continue
            dep_total = _num(ws.cell(r, dep_col).value) if dep_col else None
            std_total = _num(ws.cell(r, std_total_col).value) if std_total_col else None
            for code, col in amount_cols.items():
                amt = _num(ws.cell(r, col).value)
                if amt is None or (amt == 0 and dep_total):
                    ratio = _num(ws.cell(r, ratio_cols[code]).value) if ratio_cols.get(code) else None
                    if ratio is None and std_total:
                        hrs = _num(ws.cell(r, hour_cols[code]).value) if hour_cols.get(code) else None
                        if hrs is not None:
                            ratio = hrs / std_total
                    if ratio is None:
                        ratio = 0.0
                    amt = (dep_total or 0.0) * ratio
                amt = round(amt + 1e-9, 2)
                if abs(amt) < 0.005:
                    continue
                bucket = res.by_project.setdefault(code, {})
                bucket[period] = _money(bucket.get(period, 0.0) + amt)
                month_amount += amt
            res.devices += 1
            r += 1

        if month_amount:
            res.by_month[period] = _money(month_amount)
        if period not in res.periods:
            res.periods.append(period)

    wb.close()
    all_codes.sort(key=lambda x: int(re.sub(r"\D", "", x)))
    res.codes = all_codes
    res.periods.sort()
    return res


def merge_equipment(res: ParseResult, eq: Optional[EquipResult]) -> ParseResult:
    """把设备表的折旧并进分摊表结果（项目/月份取并集）。"""
    if eq is None:
        return res
    res.dep = {k: dict(v) for k, v in eq.by_project.items()}
    res.dep_devices = eq.devices
    merged = list(res.codes)
    for code in eq.codes:
        if code not in merged:
            merged.append(code)
            res.project_amounts.setdefault(code, {})
    merged.sort(key=lambda x: int(re.sub(r"\D", "", x)))
    res.codes = merged
    for period in eq.periods:
        if period not in res.periods:
            res.periods.append(period)
    res.periods.sort()
    res.warnings.extend(eq.warnings)
    return res


# ---------------------------------------------------------------- 生成辅助账
@dataclass
class LedgerRow:
    date: datetime.date
    summary: str
    amounts: Dict[int, float]


@dataclass
class LedgerBlock:
    project: ProjectMap
    rows: List[LedgerRow] = field(default_factory=list)

    def total(self, col: int) -> float:
        return _money(sum(r.amounts.get(col, 0.0) for r in self.rows))


def build_blocks(res: ParseResult, settings: Settings) -> List[LedgerBlock]:
    blocks: List[LedgerBlock] = []
    for pm in settings.projects:
        if not pm.enabled:
            continue
        key = pm.rd_code or pm.code
        data = res.project_amounts.get(key)
        if data is None and pm.code:
            data = res.project_amounts.get(pm.code, {})
        data = data or {}
        dep = res.dep.get(key) or res.dep.get(pm.code) or {}
        block = LedgerBlock(project=pm)
        for period in sorted(set(data.keys()) | set(dep.keys())):
            year, month = period
            d = datetime.date(year, month, calendar.monthrange(year, month)[1])
            # 设备折旧：当月 15 日，排在工资之前（与 2021 版样表顺序一致）
            dep_amt = _money(dep.get(period, 0.0))
            if abs(dep_amt) >= 0.005:
                block.rows.append(LedgerRow(
                    date=datetime.date(year, month, 15),
                    summary="%d月设备折旧费" % month,
                    amounts={LEDGER_COLS["折旧费用"]: dep_amt}))
            items = data.get(period) or {}
            for c in COST_ITEMS:
                amt = _money(items.get(c.key, 0.0))
                if abs(amt) < 0.005:
                    continue
                col_name = settings.ledger_map.get(c.key, c.default_ledger)
                col = LEDGER_COLS.get(col_name, 7)
                block.rows.append(LedgerRow(date=d, summary=c.summary(month), amounts={col: amt}))
        if block.rows or settings.keep_empty:
            blocks.append(block)
    return blocks


def _copy_style(src, dst):
    dst.font = copy(src.font)
    dst.border = copy(src.border)
    dst.fill = copy(src.fill)
    dst.alignment = copy(src.alignment)
    dst.protection = copy(src.protection)
    dst.number_format = src.number_format


class _Template:
    """从辅助账样表里抽出「区块骨架」，用于精确复刻版式。

    行位置不写死：按内容找「日期」（表头最后一行）、「合计金额」、「会计主管」，
    换一版行数不同的样表也不会抄错行。
    """

    HEADER_ROWS = 5
    SUM_ROW = 44
    SIGN_ROW = 45
    DATA_ROW = 6
    NCOL = 14

    def __init__(self, tpl_src):
        self.wb = openpyxl.load_workbook(tpl_src)
        ws = self.wb.worksheets[0]
        self.ws = ws
        self._locate_rows(ws)
        self.widths = {k: v.width for k, v in ws.column_dimensions.items() if v.width}
        self.header_heights = {
            r: ws.row_dimensions[r].height for r in range(1, self.HEADER_ROWS + 1)
        }
        self.header_merges = [m for m in ws.merged_cells.ranges if m.max_row <= self.HEADER_ROWS]
        self.sum_merges = [m for m in ws.merged_cells.ranges if m.min_row == self.SUM_ROW]
        self.sign_merges = [m for m in ws.merged_cells.ranges if m.min_row == self.SIGN_ROW]
        self.page = (ws.page_setup.orientation, ws.page_setup.paperSize)
        self.print_area = ws.print_options.horizontalCentered
        self.margins = ws.page_margins
        self.scale = ws.page_setup.scale
        self.fit_to_width = ws.page_setup.fitToWidth
        self.fit_to_height = ws.page_setup.fitToHeight
        self.fit_to_page_props = ws.sheet_properties.pageSetUpPr
        self.data_height = ws.row_dimensions[self.DATA_ROW].height or 19.9
        self.sum_height = ws.row_dimensions[self.SUM_ROW].height or 19.9
        self.sign_height = ws.row_dimensions[self.SIGN_ROW].height or 19.9

    def _locate_rows(self, ws) -> None:
        """按内容定位：表头最后一行 / 合计行 / 签字行。"""
        header_row = sum_row = sign_row = None
        for r in range(1, min(ws.max_row, 120) + 1):
            a = str(ws.cell(r, 1).value or "").strip()
            if header_row is None and a == "日期":
                header_row = r
            if sum_row is None and "合计金额" in a:
                sum_row = r
            if sign_row is None and "主管" in a:
                sign_row = r
        if header_row:
            self.HEADER_ROWS = header_row
            self.DATA_ROW = header_row + 1
        if sum_row:
            self.SUM_ROW = sum_row
            self.SIGN_ROW = sum_row + 1
        if sign_row:
            self.SIGN_ROW = sign_row

    def cell(self, r, c):
        return self.ws.cell(r, c)


def _apply_merges(ws, merges, row_offset: int):
    for m in merges:
        ws.merge_cells(
            start_row=m.min_row + row_offset,
            start_column=m.min_col,
            end_row=m.max_row + row_offset,
            end_column=m.max_col,
        )


def _col_pt(width: float) -> float:
    return (width * 7 + 5) * 0.75


def _pages_needed(tpl: _Template, n_rows: int) -> int:
    a4_land_w, a4_land_h = 842.0, 595.0
    usable_w = a4_land_w - (tpl.margins.left + tpl.margins.right) * 72
    usable_h = a4_land_h - (tpl.margins.top + tpl.margins.bottom) * 72
    total_w = 0.0
    for ci in range(1, tpl.NCOL + 1):
        letter = get_column_letter(ci)
        w = tpl.widths.get(letter) or 8.43
        if ci >= 5:
            w = max(w, 12.2)
        total_w += _col_pt(w)
    scale = min(1.0, usable_w / total_w) if total_w else 1.0
    h = (sum(tpl.header_heights.values()) + n_rows * tpl.data_height
         + tpl.sum_height + tpl.sign_height)
    return max(1, math.ceil(h * scale / usable_h - 0.02))


def _init_sheet(ws, tpl: _Template, fit_print: bool = False):
    """列宽、行高、纸张、边距、缩放全部照原版样表；只有勾了「打印缩放」才按页宽压缩。"""
    for col, w in tpl.widths.items():
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = tpl.page[0]
    ws.page_setup.paperSize = tpl.page[1]
    ws.print_options.horizontalCentered = tpl.print_area
    ws.page_margins = copy(tpl.margins)
    # 冻结表头：往下翻时表头始终可见
    ws.freeze_panes = "A%d" % (tpl.HEADER_ROWS + 1)

    if fit_print:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_setup.scale = None
    else:
        ws.sheet_properties.pageSetUpPr = copy(tpl.fit_to_page_props)
        ws.page_setup.fitToWidth = tpl.fit_to_width
        ws.page_setup.fitToHeight = tpl.fit_to_height
        ws.page_setup.scale = tpl.scale


def _write_block(ws, tpl: _Template, block: LedgerBlock, settings: Settings, start_row: int) -> int:
    for r in range(1, tpl.HEADER_ROWS + 1):
        for c in range(1, tpl.NCOL + 1):
            src = tpl.cell(r, c)
            dst = ws.cell(start_row + r - 1, c)
            _copy_style(src, dst)
            dst.value = src.value
        h = tpl.header_heights.get(r)
        if h:
            ws.row_dimensions[start_row + r - 1].height = h
    _apply_merges(ws, tpl.header_merges, start_row - 1)

    ws.cell(start_row + 1, 2).value = block.project.ledger_code or None
    ws.cell(start_row + 1, 5).value = block.project.name or None
    ws.cell(start_row + 1, 9).value = block.project.status or None
    ws.cell(start_row + 1, 11).value = block.project.expense_type or None

    data_start = start_row + tpl.HEADER_ROWS
    for i, row in enumerate(block.rows):
        r = data_start + i
        for c in range(1, tpl.NCOL + 1):
            _copy_style(tpl.cell(tpl.DATA_ROW, c), ws.cell(r, c))
        if tpl.data_height:
            ws.row_dimensions[r].height = tpl.data_height
        cell = ws.cell(r, 1)
        cell.value = row.date
        cell.number_format = tpl.cell(tpl.DATA_ROW, 1).number_format or "yyyy/m/d"
        ws.cell(r, 2).value = settings.voucher_kind or None
        ws.cell(r, 3).value = None
        ws.cell(r, 4).value = row.summary
        total = 0.0
        for c in range(7, tpl.NCOL + 1):
            v = _money(row.amounts.get(c, 0.0))
            ws.cell(r, c).value = v
            total += v
        ws.cell(r, 5).value = _money(total)
        ws.cell(r, 6).value = _money(total)

    sum_row = data_start + len(block.rows)
    for c in range(1, tpl.NCOL + 1):
        dst = ws.cell(sum_row, c)
        _copy_style(tpl.cell(tpl.SUM_ROW, c), dst)
        dst.value = None
    ws.cell(sum_row, 1).value = "合计金额"
    grand = 0.0
    for c in range(7, tpl.NCOL + 1):
        v = block.total(c)
        ws.cell(sum_row, c).value = v
        grand += v
    ws.cell(sum_row, 5).value = _money(grand)
    ws.cell(sum_row, 6).value = _money(grand)
    # 合计数字可能比列宽长：用「缩小字体填充」，不改列宽（保持原版版式）
    for c in range(5, tpl.NCOL + 1):
        cell = ws.cell(sum_row, c)
        al = copy(cell.alignment)
        al.shrink_to_fit = True
        al.wrap_text = False
        cell.alignment = al
    _apply_merges(ws, tpl.sum_merges, sum_row - tpl.SUM_ROW)

    sign_row = sum_row + 1
    for c in range(1, tpl.NCOL + 1):
        src = tpl.cell(tpl.SIGN_ROW, c)
        dst = ws.cell(sign_row, c)
        _copy_style(src, dst)
        v = src.value
        # 只抄「会计主管：」这类标签，数字/日期/摘要一律不抄，防止样表里的示例行漏进来
        dst.value = v if isinstance(v, str) and ("：" in v or ":" in v) else None
    _apply_merges(ws, tpl.sign_merges, sign_row - tpl.SIGN_ROW)
    return sign_row


_BAD_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")


def _sheet_title(block: LedgerBlock, wb: Workbook) -> str:
    base = _BAD_SHEET_CHARS.sub("", block.project.ledger_code or "辅助账") or "辅助账"
    base = base[:28]
    name, n = base, 2
    existing = {ws.title for ws in wb.worksheets}
    while name in existing:
        name = f"{base}({n})"
        n += 1
    return name


def write_ledger(res: ParseResult, settings: Settings, tpl_src, out) -> Dict[str, object]:
    """tpl_src：辅助账样表（路径或文件对象）；out：输出路径或可写文件对象。"""
    blocks = build_blocks(res, settings)
    if not blocks:
        raise ValueError("没有可输出的项目：请先在「项目对应」里填写项目编号")
    if not any(b.rows for b in blocks):
        raise ValueError("没有可输出的金额：请检查分摊表的工时/占比/金额是否已填")

    tpl = _Template(tpl_src)
    wb = Workbook()

    if settings.split_sheets:
        first = wb.active
        for bi, block in enumerate(blocks):
            ws = first if bi == 0 else wb.create_sheet()
            ws.title = _sheet_title(block, wb)
            _init_sheet(ws, tpl, settings.fit_print)
            _write_block(ws, tpl, block, settings, 1)
            ws.print_title_rows = f"1:{tpl.HEADER_ROWS}"
    else:
        ws = wb.active
        ws.title = tpl.ws.title or "辅助账"
        _init_sheet(ws, tpl, settings.fit_print)
        cur = 1
        for bi, block in enumerate(blocks):
            if bi:
                cur += 1          # 项目之间空一行，与原版样表一致
            cur = _write_block(ws, tpl, block, settings, cur) + 1

    if settings.include_check_sheet:
        _write_check_sheet(wb, res, settings, blocks)

    wb.save(out)
    return {"blocks": len(blocks), "rows": sum(len(b.rows) for b in blocks),
            "sheets": [b.project.ledger_code for b in blocks]}


def _write_check_sheet(wb: Workbook, res: ParseResult, settings: Settings, blocks: List[LedgerBlock]):
    ws = wb.create_sheet("核对")
    ws.append(["分摊表 → 辅助账 核对表"])
    ws.append([])
    ws.append(["月份", "项目编号", "项目名称", "工资", "养老", "失业", "工伤",
               "医疗", "公积金", "企业年金", "补充医疗", "设备折旧", "小计"])
    for pm in settings.projects:
        key = pm.rd_code or pm.code
        data = res.project_amounts.get(key, {})
        dep_data = res.dep.get(key) or {}
        for period in sorted(set(data.keys()) | set(dep_data.keys())):
            items = data.get(period) or {}
            vals = [items.get(c.key, 0.0) for c in COST_ITEMS]
            dep = _money((res.dep.get(key) or {}).get(period, 0.0))
            ws.append([f"{period[0]}-{period[1]:02d}", pm.ledger_code, pm.name]
                      + [_money(v) for v in vals] + [dep, _money(sum(vals) + dep)])
    ws.append([])
    ws.append(["说明：本页仅供核对，金额全部来自分摊表；"])
    ws.append(["默认：医疗、养老、失业、工伤、公积金归「人员人工费用」；企业年金、补充医疗归「其他相关费用」。"])
    for col, w in zip("ABCDEFGHIJKLM", (10, 12, 34, 12, 12, 12, 12, 12, 12, 12, 12, 12, 14)):
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- 项目名单
def load_project_list(src) -> Dict[str, Tuple[str, str]]:
    """从「研发项目管理列表」读 {项目编号: (项目名称, 支出类型)}；src 可为路径或文件对象"""
    out: Dict[str, Tuple[str, str]] = {}
    try:
        wb = openpyxl.load_workbook(src, data_only=True)
    except Exception:
        return out
    for ws in wb.worksheets:
        head_row = code_col = name_col = type_col = None
        for r in range(1, min(ws.max_row, 15) + 1):
            for c in range(1, min(ws.max_column, 20) + 1):
                v = _txt(ws.cell(r, c).value)
                if v == "项目编号":
                    head_row, code_col = r, c
                elif v == "项目名称":
                    name_col = c
                elif v in ("费用化/资本化", "支出类型"):
                    type_col = c
            if head_row and name_col:
                break
        if not (head_row and code_col and name_col):
            continue
        for r in range(head_row + 1, ws.max_row + 1):
            code = _txt(ws.cell(r, code_col).value)
            name = _txt(ws.cell(r, name_col).value)
            if not code or not name or len(code) > 12:
                continue
            etype = _txt(ws.cell(r, type_col).value) if type_col else ""
            out[code] = (name, "费用化" if "费用" in etype else ("资本化" if "资本" in etype else "费用化"))
    wb.close()
    return out


def build_summary(res: ParseResult) -> Dict[str, object]:
    """给前端用的预览数据：月份 × 项目 的金额矩阵（人工 + 折旧）。"""
    months = ["%04d-%02d" % p for p in res.periods]
    matrix = []
    labor_totals = {c: 0.0 for c in res.codes}
    dep_totals = {c: 0.0 for c in res.codes}
    for p in res.periods:
        amounts, deps = {}, {}
        for code in res.codes:
            items = (res.project_amounts.get(code) or {}).get(p) or {}
            labor = round(sum(items.values()), 2)
            dep = round((res.dep.get(code) or {}).get(p, 0.0), 2)
            amounts[code] = round(labor + dep, 2)
            deps[code] = dep
            labor_totals[code] += labor
            dep_totals[code] += dep
        matrix.append({"month": "%04d-%02d" % p, "amounts": amounts, "dep": deps})
    totals = {c: round(labor_totals[c] + dep_totals[c], 2) for c in res.codes}
    return {
        "months": months,
        "codes": res.codes,
        "matrix": matrix,
        "totals": totals,
        "labor_totals": {c: round(v, 2) for c, v in labor_totals.items()},
        "dep_totals": {c: round(v, 2) for c, v in dep_totals.items()},
        "grand_total": round(sum(totals.values()), 2),
        "labor_grand": round(sum(labor_totals.values()), 2),
        "dep_grand": round(sum(dep_totals.values()), 2),
        "devices": res.dep_devices,
        "employee_count": {"%04d-%02d" % k: v for k, v in res.employee_count.items()},
        "warnings": list(res.warnings),
    }


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 4:
        print("用法: python core.py 分摊表.xlsx 辅助账模板.xlsx 输出.xlsx")
        sys.exit(1)
    r, i = run(sys.argv[1], sys.argv[2], sys.argv[3])
    print("已生成:", sys.argv[3], i)
    print("项目:", r.codes)
    for w in r.warnings[:40]:
        print("  !", w)
