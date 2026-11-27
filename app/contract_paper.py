# -*- coding: utf-8 -*-
"""底稿层：把合同/凭证取数结果写入「收入合同检查模板」。

结构：
- 合同检查：单张表，多份合同按列并排（B/C/D…），行维度与模板一致
- 支持性文件数据：每凭证一行（凭证「说明」取任务模板「凭证说明」列，无则留空）
- 取数溯源 / 核对结果 / 未记载事项 / 五步法分析 / 客户核验：附表

版式（20261022 反馈）：
- 全底稿 10 号字：中文宋体、英文/数字 Arial Narrow
- 「合同检查」「支持性文件数据」标签色醒目（红/橙）；两表非表头文字垂直居中、左对齐、不加粗

铁律不变：没有 FieldHit / 没有取数依据的单元格留空；
需要职业判断的单元格写「留待人工判断」或「待人工复核」。
"""
from __future__ import annotations

import copy
import math
import re
import shutil
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from app.contract_extract import FieldHit, fmt_money

HEADER_FILL = PatternFill("solid", start_color="4472C4")
HEADER_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

BODY_FONT_CN = "宋体"
BODY_FONT_EN = "Arial Narrow"
BODY_SIZE = 10
_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff01-\uff5e\u2018\u2019\u201c\u201d\u2014\u2026]")

TAB_MAIN = "FFC00000"      # 合同检查：红
TAB_SUPPORT = "FFFFC000"   # 支持性文件数据：橙

LABELS = [
    "合同名称", "合同编号", "购货单位名称", "品种", "数量", "单价（元）", "定价方式",
    "签约日期", "规定交货时间", "规定交货方式", "规定回款时间", "合同期限",
    "订立对方是否签字", "订立对方是否盖章", "收入确认时点", "结论", "备注",
]

# 各 sheet 的表头行号（表头保留原有加粗/字色；表头以下为正文）
HEADER_ROWS = {"合同检查": 4, "支持性文件数据": 2}
ALIGN_CENTER_COLS = {1, 3, 12}   # 支持性文件数据中居中的列：序号/凭证日期/发票日期


@dataclass
class ContractPaper:
    path: Path
    name: str
    ctype: str
    fields: dict[str, FieldHit]
    five_steps: list[dict]
    source_label: str = ""
    conclusion: str = ""
    remark: str = ""
    voucher_nos: list[str] = field(default_factory=list)
    pages: int = 0


@dataclass
class VoucherPaper:
    voucher: str
    directory: Path
    invoice: dict = field(default_factory=dict)
    settlement: dict = field(default_factory=dict)
    head: dict = field(default_factory=dict)
    contract_name: str = ""
    attachment_text: str = ""
    net_amount: float | None = None
    contract_party: str = ""
    user_note: str = ""          # 任务模板「凭证说明」列（选填），E 列唯一来源
    net_note: str = ""           # H 列不含税还原的税率口径说明
    settlement_file: str = ""    # 实际选中的结算单/电费账单文件名（H 列溯源）
    invoices: list[dict] = field(default_factory=list)   # 全部发票（多张时逐张收集）


def invoice_summary(v: "VoucherPaper") -> dict:
    """多发票聚合：K/L 文本拼接；M/N 单张=数值、多张=“=a+b”求和公式（用户口径）。"""
    invs = [i for i in (v.invoices or []) if i]
    if not invs and v.invoice:
        invs = [v.invoice]
    nos = [str(i.get("发票号码")).strip() for i in invs if i.get("发票号码")]
    dates = [i.get("开票日期") for i in invs if i.get("开票日期")]
    nets = [i.get("金额不含税") for i in invs if i.get("金额不含税") is not None]
    gross = [i.get("价税合计") for i in invs if i.get("价税合计") is not None]

    def _cell(vals):
        """单张→数值；多张→=a+b+c 公式（体现加总明细）。

        负数（红字发票）写成 `a-b`，不生成 `a+-b`——Excel 可读、验收脚本可解析。
        """
        if not vals:
            return None
        if len(vals) == 1:
            return vals[0]
        parts = [f"{float(x):.2f}" for x in vals]
        expr = parts[0]
        for p in parts[1:]:
            expr += p if p.startswith("-") else "+" + p
        return "=" + expr

    return {
        "count": len(invs),
        "nos_text": "、".join(nos),
        "dates": dates,
        "dates_text": "、".join(d.strftime("%Y-%m-%d") for d in dates),
        "net_total": round(sum(nets), 2) if nets else None,
        "gross_total": round(sum(gross), 2) if gross else None,
        "net_cell": _cell(nets),        # M 列写入值
        "gross_cell": _cell(gross),     # N 列写入值
        "net_formula": len(nets) > 1,
    }


def set_width(ws, letter: str, width: float):
    idx = column_index_from_string(letter)
    d = ws.column_dimensions[letter]
    d.min, d.max = idx, idx
    d.width = width


def fit_height(ws, row: int, text: str, width: float, min_h: int = 22, max_h: int = 240):
    chars = max(8.0, width * 0.78)
    lines = sum(max(1, math.ceil(len(seg) / chars)) for seg in str(text or "").splitlines()) or 1
    ws.row_dimensions[row].height = min(max_h, max(min_h, lines * 15 + 6))


def print_setup(ws):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True


def _style_table(ws, headers: list[str], widths: list[int]):
    for c, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(1, c, h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        set_width(ws, get_column_letter(c), w)
    ws.freeze_panes = "A2"
    print_setup(ws)


def _auto_height(ws, row: int, vals: list, widths: list, min_h=22, max_h=240):
    lines = 1
    for v, w in zip(vals, widths):
        text = str(v if v is not None else "")
        chars = max(8.0, w * 0.78)
        lines = max(lines, sum(max(1, math.ceil(len(seg) / chars)) for seg in text.splitlines()) or 1)
    ws.row_dimensions[row].height = min(max_h, max(min_h, lines * 15 + 4))


def _clear_range(ws, r1: int, r2: int, c1: int = 1, c2: int = 3):
    # 上界取调用值与 max_row 的较大者：模板行数多于预设时不残留旧行
    r2 = max(r2, ws.max_row or r2)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).value = None


def write_contract_sheet(ws, contracts: list[ContractPaper], manual: dict):
    """合同检查：单表多合同并排。A=维度，B/C/D…=第 1/2/3 份合同。"""
    label_style = copy.copy(ws["A5"]._style)
    value_style = copy.copy(ws["B5"]._style)
    n = len(contracts)
    _clear_range(ws, 4, 40, 1, max(3, 1 + n))
    set_width(ws, "A", 22)
    for i in range(n):
        set_width(ws, get_column_letter(2 + i), 105)
    # 清理多余列宽痕迹（第 n+1 列若模板残留）
    print_setup(ws)

    ws["A4"].value = "合同："
    ws["A4"].font = Font(bold=True)
    for i, cp in enumerate(contracts):
        col = 2 + i
        cell = ws.cell(4, col, cp.name)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center", wrap_text=False)

    manual = manual or {}
    for i, label in enumerate(LABELS):
        r = 5 + i
        a = ws.cell(r, 1, label)
        a._style = copy.copy(label_style)
        a.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)
        for j, cp in enumerate(contracts):
            col = 2 + j
            b = ws.cell(r, col)
            b._style = copy.copy(value_style)
            b.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)
            m = manual.get(cp.name, {}) or {}
            value: Any = None
            if label == "结论":
                value = cp.conclusion
            elif label == "备注":
                value = cp.remark
            elif label in m:
                value = m[label]
            elif label == "收入确认时点":
                value = cp.fields.get("收入确认时点").value if cp.fields.get("收入确认时点") else None
            elif label in ("订立对方是否签字", "订立对方是否盖章"):
                value = "待人工目视确认（签署页）"
            elif label in cp.fields:
                value = cp.fields[label].value
            b.value = value
            if isinstance(value, date):
                b.number_format = "yyyy-mm-dd"
        longest = max([str(ws.cell(r, 2 + j).value or "") for j in range(n)] or [""],
                      key=len)
        fit_height(ws, r, longest, 105)


def write_support_sheet(ws, vouchers: list[VoucherPaper], g_texts: dict | None = None):
    """支持性文件数据：A-N 沿用模板；E=任务模板「凭证说明」列，无则留空。"""
    _clear_range(ws, 3, 60, 1, 15)
    g_texts = g_texts or {}
    for i, v in enumerate(vouchers, start=1):
        r = 2 + i
        head = v.head or {}
        inv = v.invoice or {}
        st = v.settlement or {}
        amount = head.get("revenue_amount") if head.get("revenue_amount") is not None \
            else head.get("amount")
        customer = inv.get("购买方名称") or v.contract_party or ""
        invs = invoice_summary(v)
        # L 列：单张=日期（日期格式）；多张=文本拼接（不设日期格式）
        date_cell = invs["dates"][0] if invs["count"] == 1 and invs["dates"] else (
            invs["dates_text"] or None)
        row = [
            i, v.voucher, _to_date(head.get("bookeddate")), amount, v.user_note or None,
            customer,
            g_texts.get(customer, "（留待人工判断）"),
            v.net_amount, st.get("统计期间", ""),
            v.attachment_text, invs["nos_text"] or None, date_cell,
            invs["net_cell"], invs["gross_cell"],
        ]
        for c, val in enumerate(row, start=1):
            cell = ws.cell(r, c, val)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=True,
                                       horizontal="center" if c in ALIGN_CENTER_COLS else "left")
        ws.cell(r, 3).number_format = "yyyy-mm-dd"
        if invs["count"] == 1 and invs["dates"]:
            ws.cell(r, 12).number_format = "yyyy-mm-dd"
        # 金额列：数值→千分位；公式→常规（Excel 求和后显示）
        for c in (4, 8):
            ws.cell(r, c).number_format = "#,##0.00"
        for c in (13, 14):
            if not isinstance(ws.cell(r, c).value, str):
                ws.cell(r, c).number_format = "#,##0.00"
        fit_height(ws, r, max(v.attachment_text, str(row[6])), 60, min_h=58)

    for col, w in {"A": 6, "B": 15, "C": 12, "D": 14, "E": 46, "F": 30, "G": 36,
                   "H": 18, "I": 14, "J": 60, "K": 22, "L": 12, "M": 18, "N": 18}.items():
        set_width(ws, col, w)
    ws.freeze_panes = "A3"
    print_setup(ws)


def write_customer_sheet(ws, rows: list[dict]):
    """客户核验附表（天眼查证据包）。"""
    headers = ["序号", "客户名称", "核验项", "结果与证据", "来源端点", "查询时点", "备注"]
    widths = [6, 30, 30, 70, 30, 20, 44]
    _style_table(ws, headers, widths)
    for i, r in enumerate(rows, start=1):
        vals = [i, r.get("customer"), r.get("item"), r.get("result"),
                r.get("source"), r.get("ts"), r.get("note")]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(i + 1, c, v)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER
        _auto_height(ws, i + 1, vals, widths)


def _to_date(value) -> date | None:
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", value)
        if m:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


def write_trace_sheet(ws, records: list[dict]):
    headers = ["序号", "工作表", "单元格", "字段", "取值", "取数方式",
               "来源文件", "页码", "原文引用/依据", "校验结果", "备注"]
    widths = [6, 16, 9, 22, 46, 20, 40, 8, 60, 22, 46]
    _style_table(ws, headers, widths)
    for i, r in enumerate(records, start=1):
        vals = [i, r.get("sheet"), r.get("cell"), r.get("field"),
                r.get("value").isoformat() if isinstance(r.get("value"), date) else r.get("value"),
                r.get("method"), r.get("source"), r.get("page"), r.get("quote"),
                r.get("check"), r.get("note")]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(i + 1, c, v)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER
        _auto_height(ws, i + 1, vals, widths)


def write_check_sheet(ws, checks: list[dict]):
    headers = ["序号", "核对项", "左值", "右值", "差异", "结论", "说明"]
    widths = [6, 52, 30, 30, 10, 26, 42]
    _style_table(ws, headers, widths)
    for i, r in enumerate(checks, start=1):
        vals = [i, r.get("item"), r.get("left"), r.get("right"), r.get("diff"),
                r.get("conclusion"), r.get("note")]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(i + 1, c, v)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER
        for c in (3, 4):
            if isinstance(ws.cell(i + 1, c).value, (int, float)):
                ws.cell(i + 1, c).number_format = "#,##0.00"
        _auto_height(ws, i + 1, vals, widths)
    bad = [r for r in checks if "不一致" in str(r.get("conclusion"))]
    lag = [r for r in checks if "早于" in str(r.get("conclusion"))]
    row = len(checks) + 3
    ws.cell(row, 1, "汇总").font = Font(bold=True)
    ws.cell(row, 2, f"共 {len(checks)} 项；不一致 {len(bad)} 项；期间滞后提示 {len(lag)} 项")
    ws.cell(row + 1, 2, "说明：期间滞后不等于错报；凭证数据来自原 skill 下载/补采，"
                        "收入行金额优先，取不到时退凭证级合计并标注。")


def write_gap_sheet(ws, gaps: list[dict]):
    headers = ["序号", "工作表", "字段/单元格", "未记载原因", "建议补齐来源"]
    widths = [6, 16, 34, 62, 58]
    _style_table(ws, headers, widths)
    for i, r in enumerate(gaps, start=1):
        vals = [i, r.get("sheet"), r.get("field"), r.get("reason"), r.get("suggest")]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(i + 1, c, v)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER
        _auto_height(ws, i + 1, vals, widths)


def write_five_step_sheet(ws, contracts: list[ContractPaper], reference: str = ""):
    headers = ["合同", "步骤", "结论", "依据", "不确定性", "准则依据", "复核状态"]
    widths = [28, 30, 60, 46, 46, 26, 12]
    _style_table(ws, headers, widths)
    row = 2
    for cp in contracts:
        for step in cp.five_steps:
            vals = [cp.name, step.get("step"), step.get("conclusion"), step.get("basis"),
                    step.get("uncertainty"), step.get("source"), step.get("review", "待人工复核")]
            for c, v in enumerate(vals, start=1):
                cell = ws.cell(row, c, v)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = BORDER
            _auto_height(ws, row, vals, widths)
            row += 1
    if reference:
        cell = ws.cell(row + 1, 1, f"依据文件：{reference}")
        cell.font = Font(italic=True, color="666666")


def _normalize_fonts(wb):
    """全底稿 10 号字：中文宋体、英文/数字 Arial Narrow。

    - 表头行（HEADER_ROWS，其余表取第 1 行）保留原加粗与字色；
    - 「合同检查」「支持性文件数据」正文：垂直居中、左对齐、不加粗。
    """
    for ws in wb.worksheets:
        hrow = HEADER_ROWS.get(ws.title, 1)
        main = ws.title in HEADER_ROWS
        for row in ws.iter_rows():
            for cell in row:
                old = cell.font
                v = cell.value
                has_cjk = isinstance(v, str) and bool(_CJK_RE.search(v))
                name = BODY_FONT_CN if has_cjk else BODY_FONT_EN
                bold = bool(old.bold) if cell.row <= hrow else False
                color = old.color
                cell.font = Font(name=name, size=BODY_SIZE, bold=bold,
                                 italic=old.italic, color=color)
                if main and cell.row > hrow:
                    horiz = "center" if (ws.title == "支持性文件数据"
                                         and cell.column in ALIGN_CENTER_COLS) else "left"
                    cell.alignment = Alignment(vertical="center", horizontal=horiz,
                                               wrap_text=True)


def fill_paper(template: Path, out_path: Path, contracts: list[ContractPaper],
               vouchers: list[VoucherPaper], records: list[dict], checks: list[dict],
               gaps: list[dict], manual: dict | None = None,
               five_step_reference: str = "", g_texts: dict | None = None,
               customer_rows: list[dict] | None = None,
               five_step_enabled: bool = True) -> Path:
    manual = manual or {}
    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(template, out_path)
    wb = openpyxl.load_workbook(out_path)

    for required in ("合同检查", "支持性文件数据"):
        if required not in wb.sheetnames:
            raise SystemExit(f"底稿模板缺少工作表「{required}」：请检查「底稿模板路径」或留空用默认模板。"
                             f"当前模板：{template}")

    write_contract_sheet(wb["合同检查"], contracts, manual)
    write_support_sheet(wb["支持性文件数据"], vouchers, g_texts)

    for name in ("取数溯源", "核对结果", "未记载事项", "五步法分析", "客户核验", "合同汇总"):
        if name in wb.sheetnames:
            del wb[name]
    write_trace_sheet(wb.create_sheet("取数溯源"), records)
    write_check_sheet(wb.create_sheet("核对结果"), checks)
    write_gap_sheet(wb.create_sheet("未记载事项"), gaps)
    if contracts and five_step_enabled:
        write_five_step_sheet(wb.create_sheet("五步法分析"), contracts, five_step_reference)
    if customer_rows:
        write_customer_sheet(wb.create_sheet("客户核验"), customer_rows)

    wb["合同检查"].sheet_properties.tabColor = TAB_MAIN
    wb["支持性文件数据"].sheet_properties.tabColor = TAB_SUPPORT

    _normalize_fonts(wb)

    wb.save(out_path)
    return out_path
