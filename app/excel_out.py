# -*- coding: utf-8 -*-
"""输出产物清单：凭证状态 + 附件明细（不再输出 48 列序时账底稿）。

输出目录只保留三样：
  任务模板.xlsx（输入副本） / <公司>/<所属科目和审计程序>/<凭证号>/<附件> /
  输出产物清单.xlsx（本模块）
"""
import os
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .template import AUDIT_TEST_COL
from .voucher_head import load_heads

STATUS_COLS = ["公司", AUDIT_TEST_COL, "凭证号", "凭证日期", "金额", "摘要",
               "凭证说明", "下载状态", "附件数", "本地路径", "备注"]
ATT_COLS = ["公司", AUDIT_TEST_COL, "凭证号", "附件内容"]
CATEGORY_ORDER = {"发票": 0, "银行回单": 1, "源单附件": 2, "审批流": 3}


def _clean(v):
    """消毒 XLSX 非法控制字符（\x00-\x08 \x0b \x0c \x0e-\x1f）。

    单个脏字符会让整份清单写入抛 IllegalCharacterError（批次15：源单备注
    嵌入文件头原始字节带 \x1a，74 行清单两次全军覆没），故在落格前统一过滤。
    """
    return ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v


def _company_of(it, out_root: Path) -> str:
    if it.local_dir:
        try:
            parts = Path(it.local_dir).relative_to(out_root).parts
            if parts:
                return parts[0]
        except ValueError:
            pass
    return it.company or "未识别公司"


def _classify(it, p: Path):
    """返回 (类别, 附件内容)。附件内容不含文件后缀。

    批次17 用户反馈：`<凭证号> 发票查看器N-…` 被 `^{vn} 发票` 误判成「发票」，
    清单里显示有发票、实际是申请单/报销单。命名已改中性「查看器附件N-」，
    这里显式归类为「内部单据」，不再冒充发票。
    """
    name = p.name
    vn = re.escape(it.voucher_no)
    if re.match(rf"^{vn} 审批流", name):
        return "审批流", "审批流"
    if re.match(rf"^{vn} 查看器附件", name) or re.match(rf"^{vn} 发票查看器", name):
        stem = Path(name).stem
        return "内部单据", re.sub(rf"^{re.escape(it.voucher_no)}\s*", "", stem)
    if re.match(rf"^{vn} 发票预览截图", name):
        return "发票预览截图", Path(name).stem
    if name.startswith("发票NO."):
        return "发票", Path(name).stem
    if name.startswith("NO.") or re.match(rf"^{vn} 发票", name):
        m = re.match(r"NO\.(\d{8,})", name)
        return "发票", (f"发票NO.{m.group(1)}" if m else "发票")
    if name.startswith("回单NO."):
        return "银行回单", Path(name).stem
    if re.match(rf"^{vn} 回单", name):
        return "银行回单", "回单"
    # 源单：<凭证号>-<序号> <源单类型>-<原文件名>
    rest = name[len(it.voucher_no) + 1:] if name.startswith(it.voucher_no + "-") else name
    _sn, _sep, tail = rest.partition(" ")
    src_type, _sep2, orig = tail.partition("-")
    orig_stem = Path(orig).stem if orig else ""
    # 附件内容用原文件名（去后缀）；源单类型不再作为前缀（类别维度已删除）
    if orig_stem:
        content = orig_stem
    elif src_type:
        content = src_type
    else:
        content = Path(tail).stem if tail else Path(name).stem
    return "源单附件", content


def _attachment_rows(items, out_root: Path):
    """每个（公司+所属科目和审计程序+凭证号）一行；附件内容用「、」合并。"""
    rows = []
    seen = set()
    for it in sorted(items, key=lambda x: x.row_no):
        company = _company_of(it, out_root)
        key = (company, it.audit_test, it.voucher_no)
        if key in seen:
            continue
        seen.add(key)
        d = Path(it.local_dir) if it.local_dir else None
        files = [p for p in d.iterdir()
                 if p.is_file() and not p.name.startswith("_tmp_")] \
            if d and d.is_dir() else []
        files.sort(key=lambda p: (CATEGORY_ORDER.get(_classify(it, p)[0], 9), p.name))
        contents = []
        seen_content = set()
        for p in files:
            _cat, content = _classify(it, p)
            if content and content not in seen_content:
                seen_content.add(content)
                contents.append(content)
        rows.append({
            "company": company, "audit": it.audit_test,
            "voucher": it.voucher_no,
            "content": "、".join(contents) or "无附件",
        })
    return rows


def _status_rows(items, out_root: Path, heads: dict | None = None):
    heads = heads if heads is not None else load_heads(out_root)
    rows = []
    seen = set()
    for it in sorted(items, key=lambda x: x.row_no):
        company = _company_of(it, out_root)
        key = (company, it.audit_test, it.voucher_no)
        if key in seen:
            continue
        seen.add(key)
        d = Path(it.local_dir) if it.local_dir else None
        files = [p for p in d.iterdir()
                 if p.is_file() and not p.name.startswith("_tmp_")] \
            if d and d.is_dir() else []
        approval_re = re.compile(rf"^{re.escape(it.voucher_no)} 审批流")
        standard = [p for p in files if not approval_re.match(p.name)]
        rel = str(d.relative_to(out_root)) if d and d.is_dir() else ""
        head = heads.get(it.voucher_no) or {}
        rows.append({
            "company": company, "audit": it.audit_test, "voucher": it.voucher_no,
            "bookeddate": head.get("bookeddate", ""),
            "amount": head.get("amount"),
            "summary": head.get("summary", ""),
            "user_note": head.get("user_note") or it.user_note,
            "status": it.status, "count": len(standard), "dir": rel,
            "note": it.note,
        })
    return rows


def _style_header(ws):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="4472C4")


def _write_status(wb, items, out_root):
    ws = wb.active
    ws.title = "凭证状态"
    ws.append(STATUS_COLS)
    for r in _status_rows(items, out_root):
        ws.append([_clean(x) for x in (
            r["company"], r["audit"], r["voucher"],
            r.get("bookeddate", ""), r.get("amount"),
            r.get("summary", ""), r.get("user_note", ""),
            r["status"], r["count"], r["dir"], r["note"])])
    _style_header(ws)
    for i, w in enumerate([26, 26, 18, 13, 14, 42, 30, 14, 8, 46, 40], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(STATUS_COLS))}{max(1, ws.max_row)}"
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top",
                                    wrap_text=c.column in (6, 7, 10, 11))


def _write_attachments(wb, items, out_root):
    ws = wb.create_sheet("附件清单")
    ws.append(ATT_COLS)
    for r in _attachment_rows(items, out_root):
        ws.append([_clean(x) for x in
                   (r["company"], r["audit"], r["voucher"], r["content"])])
    _style_header(ws)
    for i, w in enumerate([26, 26, 18, 90], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(ATT_COLS))}{max(1, ws.max_row)}"
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=(c.column == 4))


def write_workbook(items, params, out_path: Path):
    """写 输出产物清单.xlsx（凭证状态 + 附件清单）。"""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_root = out_path.parent

    wb = Workbook()
    _write_status(wb, items, out_root)
    _write_attachments(wb, items, out_root)

    tmp = out_path.with_name(f".{out_path.stem}.{os.getpid()}.tmp{out_path.suffix}")
    try:
        wb.save(tmp)
        os.replace(tmp, out_path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
    return out_path
