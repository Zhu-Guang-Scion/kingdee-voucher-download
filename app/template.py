# -*- coding: utf-8 -*-
"""输入模板生成与解析。

模板结构（用户预填）:
  Sheet1「任务参数」:
    核算组织范围   板块名或公司名，可多个（逗号/换行分隔）
    是否包含下级   是/否
    记账日期起     2026-01-01（默认）
    记账日期止     2026-12-31（默认）
  Sheet2「抽凭清单」: A 列「所属科目和审计程序」（决定输出分类目录）
  + 公司、凭证编号；D 列「凭证说明」（选填）；E～G 列「总帐日期/发生额/说明」
  （选填，序时账口径）。每行一张凭证。`凭证编号` 必填。
  旧 42 列序时账模板仍兼容：按列名读取，序时账列随下载写入 凭证头数据.json。
"""
import re
from pathlib import Path

from .config import DEFAULT_ORG

import pandas as pd

PARAMS_SHEET = "任务参数"
ITEMS_SHEET = "抽凭清单"

# 凭证号：13~14 位数字。用于发现 Excel 数值化/精度丢失，不做硬拦截。
VOUCHER_NO_RE = re.compile(r"^\d{13,14}$")
# Excel 把凭证号读成浮点：如 10120260100001 → "10120260100001.0"
_FLOAT_INT_RE = re.compile(r"^(\d+)\.0+$")
_MIDNIGHT_RE = re.compile(r"^(.*?)[ T]00:00:00(?:\.0+)?$")

# parse_task 最近一次的格式告警（供 CLI/任务日志展示；不影响解析结果）
LAST_WARNINGS: list[str] = []

PARAM_KEYS = ["核算组织范围", "是否包含下级", "记账日期起", "记账日期止",
              "是否下载审批流"]
# 可选参数（缺省不影响下载）：联动收入合同检查（2026-10-25）
OPTIONAL_PARAM_KEYS = ["下载后联动收入合同检查", "联动合同文件路径", "联动合同文件夹路径"]
KNOWN_PARAM_KEYS = set(PARAM_KEYS) | set(OPTIONAL_PARAM_KEYS)

DEFAULT_DATE_START = "2026-01-01"
DEFAULT_DATE_END = "2026-12-31"

# 下载只需要「公司 + 凭证编号」；旧模板的序时账扩展列仍兼容读取。
JOURNAL_COLUMNS = ["公司", "凭证编号"]
# D 列可选「凭证说明」：下载时写入产物 sidecar，收入合同检查底稿「说明」列的来源
NOTE_COL = "凭证说明"
# E～G 列可选序时账列（旧 42 列模板同名）：随下载写入 sidecar，
# 供收入合同检查在无 凭证头数据.json 时回退读取，避免为取日期/金额重连 VPN。
# Sheet2 六列定稿（2026-10-25）：A 科目和审计程序 | B 公司 | C 凭证编号(必填)
# | D 总账日期 | E 发生额 | F 说明（兼作凭证说明）。旧写法「总帐日期」兼容。
OPTIONAL_COLUMNS = ["总账日期", "发生额", "说明"]
AUDIT_TEST_COL = "所属科目和审计程序"
LEGACY_AUDIT_TEST_COL = "所属测试"

# 旧 42 列序时账表头（用于「整块粘贴错位」诊断：这些词出现在「凭证编号」列
# 或凭证号样式数字出现在「公司」列，几乎必然是旧表未带表头粘贴错位）
LEGACY_JOURNAL_HEADERS = {
    "公司", "凭证编号", "总帐日期", "发票收款编号", "客户供应商号", "客户供应商名称",
    "会计科目", "部门", "部门说明", "科目段", "科目说明", "子目", "子目说明",
    "往来", "往来说明", "项目", "项目说明", "产品", "产品说明", "实体", "实体说明",
    "备用段1", "备用段1说明", "备用段2", "备用段2说明", "转换借项", "转换贷项",
    "发生额", "币种", "输入借项", "输入贷项", "说明", "创建日期", "数量", "单价",
    "品种", "航次", "RLC检验费", "外部检验费", "创建人", "创建人名字", "年审调整",
    "所属测试",
}

# 序时账列别名（兼容用户从不同系统导出的表头）
DATE_COL_KEYS = ("总帐日期", "总账日期", "凭证日期", "记账日期")
AMOUNT_COL_KEYS = ("发生额", "金额", "借方金额", "借方发生额",
                    "贷方金额", "贷方发生额")
SUMMARY_COL_KEYS = ("说明", "摘要", "凭证摘要")




def _build_items_sheet(ws):
    """构建/重建「抽凭清单」sheet（六列新口径）。

    视觉从简（2026-10-25 用户反馈）：正文区不再有任何填充色，
    仅「凭证编号」列表头红色突出标必填；各列表头均带批注说明。
    """
    from openpyxl.comments import Comment
    from openpyxl.styles import Font, PatternFill

    header = [AUDIT_TEST_COL] + list(JOURNAL_COLUMNS) + list(OPTIONAL_COLUMNS)
    ws.append(header)
    blue = PatternFill("solid", start_color="4472C4")
    red = PatternFill("solid", start_color="FFC7CE")
    for c, name in enumerate(header, 1):
        cell = ws.cell(1, c)
        cell.font = Font(bold=True, color="FFFFFF")
        # 必填列红底突出；其余蓝底
        cell.fill = red if name == "凭证编号" else blue
    comments = {
        AUDIT_TEST_COL: "决定输出分类目录（所属科目和审计程序）；不填默认「凭证抽查」",
        "公司": "建议填写：用于输出目录分层与「同凭证多公司」核对；"
                "下载本身按凭证号定位，不填也能跑",
        "凭证编号": "必填：13~14 位数字（如 10120260100001）。本列请保持文本格式，"
                    "防 Excel 吃前导零/变科学计数法",
        "总账日期": "【选填】YYYY-MM-DD；随下载写入产物，供收入合同检查取凭证日期"
                    "（旧写法「总帐日期」仍兼容读取）",
        "发生额": "【选填】数字；随下载写入产物，供收入合同检查取凭证金额；不填留空",
        "说明": "【选填】兼作凭证说明——随下载写入产物，收入合同检查底稿「说明」列"
                 "自动取用；不填留空",
    }
    for c, name in enumerate(header, 1):
        if name in comments:
            ws.cell(1, c).comment = Comment(comments[name], "kingdee-voucher-download")
    for letter, w in zip("ABCDEF", (26, 30, 22, 14, 16, 46)):
        ws.column_dimensions[letter].width = w
    # 全列预置文本格式：避免前导零/长数字被 Excel 吃掉
    for r in range(2, 5001):
        for c in range(1, len(header) + 1):
            ws.cell(row=r, column=c).number_format = "@"
    return ws


def rebuild_items_sheet(path: Path) -> bool:
    """把既有模板的「抽凭清单」sheet 重建为六列新口径（Sheet1 原样保留）。

    用于升级已分发的模板文件；明细数据不迁移（模板本应为空，若有数据请先备份）。
    """
    from openpyxl import load_workbook

    path = Path(path)
    if not path.exists():
        return False
    wb = load_workbook(path)
    if ITEMS_SHEET in wb.sheetnames:
        idx = wb.sheetnames.index(ITEMS_SHEET)
        del wb[ITEMS_SHEET]
    else:
        idx = len(wb.sheetnames)
    _build_items_sheet(wb.create_sheet(ITEMS_SHEET, idx))
    wb.save(path)
    return True


def generate_template(path: Path, overwrite: bool = False):
    """生成空白输入模板。

    目标文件已存在时**默认不覆盖**（另存为 <名>_新_<时间戳>.xlsx 并打印提示）——
    防止“重新生成”静默清空用户已粘贴的序时账/凭证说明（2026-10-24 评审 P0）。
    需要强制重生成时传 overwrite=True。
    """
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Font, PatternFill

    from datetime import datetime as _dt
    path = Path(path)
    if path.exists() and not overwrite:
        alt = path.with_name(f"{path.stem}_新_{_dt.now().strftime('%Y%m%d_%H%M%S')}"
                             f"{path.suffix or '.xlsx'}")
        print(f"目标已存在，不覆盖已填内容，另存为新文件：{alt}")
        print(f"（确需重置 {path.name}，请先手动删除/改名后再生成）")
        path = alt
    yellow_fill = PatternFill("solid", start_color="FFF2CC")
    wb = Workbook()
    ws = wb.active
    ws.title = PARAMS_SHEET
    ws.append(["参数", "值", "说明"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="4472C4")
    rows = [
        ("核算组织范围", DEFAULT_ORG,
         "板块名或公司名，可多个，用逗号分隔；本地配置.ini [template] default_org 可预填"),
        ("是否包含下级", "是", "是/否"),
        ("记账日期起", DEFAULT_DATE_START,
         "格式 YYYY-MM-DD（默认 2026-01-01；供核对，搜索按凭证号年份定位）"),
        ("记账日期止", DEFAULT_DATE_END, "格式 YYYY-MM-DD（默认 2026-12-31）"),
        ("是否下载审批流", "否",
         "是/否；是=额外生成 <凭证号> 审批流N.png/json（不计入附件数）"),
        ("下载后联动收入合同检查", "否",
         "是/否（默认否）；是=下载完成后自动对本批次做「收入合同检查及真实性测试」，"
         "结果放在 本批次/合同检查/ 下。需再填下两行任一格的合同路径"),
        ("联动合同文件路径", "",
         "联动检查的合同文件，可多个（换行分隔）；支持 PDF（含扫描件）和图片，暂不支持 OFD"),
        ("联动合同文件夹路径", "",
         "合同多时填文件夹，含子文件夹全部检查；与上一格二选一，也可都填"),
    ]
    for r in rows:
        ws.append(r)
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 46

    ws2 = wb.create_sheet(ITEMS_SHEET)
    _build_items_sheet(ws2)

    wb.save(path)
    return path


def reset_task_template(path: Path) -> bool:
    """任务完成后复位输入模板：清空明细，恢复默认日期/审批流开关。

    保留 Sheet1 的核算组织范围/是否包含下级（下一批通常沿用）；样式和表头不动。
    文件被 Excel 占用时由调用方捕获异常并提示，不影响本次产物。
    """
    import os

    from openpyxl import load_workbook

    path = Path(path)
    if not path.exists():
        return False
    wb = load_workbook(path)
    if ITEMS_SHEET not in wb.sheetnames or PARAMS_SHEET not in wb.sheetnames:
        return False
    ws = wb[ITEMS_SHEET]
    max_col = max(1, ws.max_column)
    for r in range(2, ws.max_row + 1):
        for c in range(1, max_col + 1):
            ws.cell(row=r, column=c).value = None
    defaults = {
        "记账日期起": DEFAULT_DATE_START,
        "记账日期止": DEFAULT_DATE_END,
        "是否下载审批流": "否",
        "下载后联动收入合同检查": "否",   # 联动属批次级选择：复位关掉，
        "联动合同文件路径": None,          # 路径随批次清空，防止下批误联动
        "联动合同文件夹路径": None,
    }
    p = wb[PARAMS_SHEET]
    for r in range(1, p.max_row + 1):
        k = _cell_text(p.cell(row=r, column=1).value)
        if k in defaults:
            p.cell(row=r, column=2).value = defaults[k]
    tmp = path.with_name(path.name + ".reset.tmp")
    try:
        wb.save(tmp)
        # Windows 下刚保存/被 Excel 短暂占用时 os.replace 可能抛 WinError 5：
        # 短暂重试（真实的长时间占用仍会失败，由调用方告警）
        import time
        last = None
        for i in range(4):
            try:
                os.replace(tmp, path)
                last = None
                break
            except PermissionError as e:
                last = e
                time.sleep(0.2 * (i + 1))
        if last is not None:
            raise last
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
    return True


class TaskParams:
    def __init__(self, org_scope: list, include_children: bool,
                 date_start: str, date_end: str, approval: bool = False,
                 contract_link: bool = False, contract_files: str = "",
                 contract_folder: str = ""):
        self.org_scope = org_scope              # [板块名/公司名, ...]
        self.include_children = include_children
        self.date_start = date_start            # "2026-03-01"
        self.date_end = date_end
        self.approval = approval                # Sheet1 是否下载审批流
        self.contract_link = contract_link      # Sheet1 下载后联动收入合同检查
        self.contract_files = contract_files    # 联动合同文件路径（可多个，换行分隔）
        self.contract_folder = contract_folder  # 联动合同文件夹路径

    def __repr__(self):
        return (f"TaskParams(org={self.org_scope}, children={self.include_children}, "
                f"{self.date_start}~{self.date_end}, approval={self.approval})")


class TaskItem:
    """Sheet2 的一行（抽凭明细）。"""

    def __init__(self, row_no: int, company: str, voucher_no: str, audit_test: str,
                 raw: dict, user_note: str = ""):
        self.row_no = row_no
        self.company = (company or "").strip()
        self.voucher_no = str(voucher_no).strip()
        self.audit_test = (audit_test or "凭证抽查").strip() or "凭证抽查"
        self.raw = raw
        self.user_note = (user_note or "").strip()   # 「凭证说明」列（选填）
        # 序时账可选列（选填）：无 sidecar 时供合同检查回退读取
        self.bookeddate = _first_cell(raw, DATE_COL_KEYS)
        self.amount = _amount(raw)
        self.summary = _first_cell(raw, SUMMARY_COL_KEYS)
        # 结果字段
        self.status = ""            # 已下载 / 有凭证，无附件 / 无凭证 / 失败
        self.attachments = []       # 附件文件名列表
        self.local_dir = ""
        self.note = ""

    @property
    def key(self):
        return (self.company, self.voucher_no, self.audit_test)


def _cell_text(v) -> str:
    """单元格 → 干净字符串：空值归空、去首尾空白、午夜时间戳去尾。

    核心目的：所有字段按文本读取，避免 pandas 把凭证号/科目等变成浮点而丢精度
    或丢前导零。日期单元格读成 `2026-03-11 00:00:00` 时统一还原为 `2026-03-11`。
    """
    if v is None:
        return ""
    if isinstance(v, float) and v != v:          # NaN
        return ""
    s = str(v).strip()
    if s.lower() in ("nan", "nat", "none"):
        return ""
    m = _MIDNIGHT_RE.match(s)
    if m:
        s = m.group(1).strip()
    return s


def _voucher_text(v) -> str:
    """凭证号规范化：去空白；Excel 数值化产生的 `.0` / 科学计数法还原。"""
    s = re.sub(r"\s+", "", _cell_text(v))
    m = _FLOAT_INT_RE.match(s)
    if m:
        return m.group(1)
    if re.fullmatch(r"\d+(?:\.\d+)?[eE]\+?\d+", s):
        try:
            return str(int(float(s)))   # 13~14 位整数在 float 精度范围内
        except (ValueError, OverflowError):
            pass
    return s


def _truthy(s: str) -> bool:
    return _cell_text(s).lower() in ("是", "y", "yes", "true", "1", "包含", "包括")


def parse_task(path: Path) -> tuple[TaskParams, list[TaskItem]]:
    """解析输入模板 → (参数, 明细行列表)。

    - 整个文件只打开一次（两个 sheet 共用 ExcelFile）
    - Sheet2 以 `dtype=str, keep_default_na=False` 读取：不做数值/日期推断
    - 凭证号做规范化与格式告警；空行跳过
    """
    global LAST_WARNINGS
    LAST_WARNINGS = []

    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"任务文件不存在: {path}")
    with pd.ExcelFile(path) as xl:
        if PARAMS_SHEET not in xl.sheet_names or ITEMS_SHEET not in xl.sheet_names:
            raise ValueError(f"模板缺少工作表 {PARAMS_SHEET}/{ITEMS_SHEET}: {path}")
        p = xl.parse(PARAMS_SHEET, header=0, dtype=str, keep_default_na=False)
        it = xl.parse(ITEMS_SHEET, header=0, dtype=str, keep_default_na=False)

    kv = {}
    for _, row in p.iterrows():
        k = _cell_text(row.iloc[0])
        v = _cell_text(row.iloc[1]) if len(row) > 1 else ""
        if k:
            kv[k] = v
            if k not in KNOWN_PARAM_KEYS:
                # 此前白名单外参数静默忽略（批次7 E4：联动三行填了却不生效且无提示）
                LAST_WARNINGS.append(
                    f"任务参数里有程序不认识的参数「{k}」（可能是旧版或拼写有误），已忽略")
    # 「是否下载审批流」为后加参数：旧模板缺失时按“否”，不阻断解析
    missing = [k for k in PARAM_KEYS
               if k != "是否下载审批流" and k not in kv]
    if missing:
        raise ValueError(f"任务参数缺少: {missing}")
    orgs = [x.strip() for x in _re_split_orgs(kv["核算组织范围"]) if x.strip()]
    if not orgs:
        raise ValueError("核算组织范围不能为空")
    params = TaskParams(
        org_scope=orgs,
        include_children=_truthy(kv.get("是否包含下级", "是")),
        date_start=kv.get("记账日期起") or DEFAULT_DATE_START,
        date_end=kv.get("记账日期止") or DEFAULT_DATE_END,
        approval=_truthy(kv.get("是否下载审批流", "否")),
        contract_link=_truthy(kv.get("下载后联动收入合同检查", "否")),
        contract_files=kv.get("联动合同文件路径", ""),
        contract_folder=kv.get("联动合同文件夹路径", ""),
    )

    it.columns = [_cell_text(c) for c in it.columns]
    if "凭证编号" not in it.columns:
        raise ValueError("抽凭清单缺少「凭证编号」列")
    if AUDIT_TEST_COL not in it.columns and LEGACY_AUDIT_TEST_COL in it.columns:
        it = it.rename(columns={LEGACY_AUDIT_TEST_COL: AUDIT_TEST_COL})
        LAST_WARNINGS.append(
            "检测到旧列名『所属测试』，已按『所属科目和审计程序』处理")
    elif AUDIT_TEST_COL in it.columns and LEGACY_AUDIT_TEST_COL in it.columns:
        LAST_WARNINGS.append(
            "检测到新旧列名并存，已使用『所属科目和审计程序』，忽略『所属测试』")
    if AUDIT_TEST_COL not in it.columns:
        it[AUDIT_TEST_COL] = "凭证抽查"
    items = []
    for i, row in it.iterrows():
        vn = _voucher_text(row.get("凭证编号", ""))
        if not vn:
            if _cell_text(row.get("公司", "")):
                # 有公司没凭证号的行此前被静默丢弃，漏凭证零提示（2026-10-24 小白测试）
                LAST_WARNINGS.append(
                    f"第{i + 2}行有「公司」但没有「凭证编号」，该行已跳过——请补凭证编号后重跑")
            continue
        raw = {c: _cell_text(row.get(c, "")) for c in it.columns}
        raw_vn = _cell_text(row.get("凭证编号", ""))
        if raw_vn in LEGACY_JOURNAL_HEADERS or re.match(r"^\d{4}[-/年.]", raw_vn):
            LAST_WARNINGS.append(
                f"第{i + 2}行「凭证编号」列出现「{raw_vn}」——疑似旧序时账整块粘贴错位，"
                f"请连表头一起粘贴到独立 Sheet，或直接用旧模板文件")
        if re.fullmatch(r"\d{13,14}", _cell_text(row.get("公司", ""))):
            LAST_WARNINGS.append(
                f"第{i + 2}行「公司」列是凭证号样式的数字——疑似粘贴错位，请核对列对齐")
        raw["凭证编号"] = vn
        if not VOUCHER_NO_RE.fullmatch(vn):
            LAST_WARNINGS.append(
                f"第{i + 2}行凭证编号格式异常: {vn!r}"
                "（应为 13~14 位数字；若原值含前导零，请将该列设为文本格式后重填）")
        items.append(TaskItem(
            row_no=i + 2,
            company=raw.get("公司", ""),
            voucher_no=vn,
            audit_test=raw.get(AUDIT_TEST_COL, ""),
            raw=raw,
            user_note=raw.get(NOTE_COL, ""),
        ))
    if not items:
        raise ValueError("抽凭清单为空（无有效凭证编号）：请先在 Sheet2 填「公司 + 凭证编号」，"
                         "凭证编号为 13~14 位数字（文本格式）")
    return params, items


def validate_task(path: Path) -> dict:
    """离线预检输入模板（不启动浏览器）。返回统计信息，供 CLI 打印。"""
    import datetime
    from collections import Counter

    params, items = parse_task(path)
    by_vn = Counter(it.voucher_no for it in items)
    by_task = Counter(it.key for it in items)
    dates = sorted({it.bookeddate for it in items if it.bookeddate})

    # 同一凭证号出现在多个公司：下载以卡片实际公司为准，提示数据可能有问题
    vn_companies = {}
    for it in items:
        if it.company:
            vn_companies.setdefault(it.voucher_no, set()).add(it.company)
    cross_company = {vn: sorted(cs) for vn, cs in vn_companies.items() if len(cs) > 1}

    # Sheet1 日期区间核对（仅当起止都是 ISO 日期且行内有 ISO 总帐日期）
    def _iso(s):
        try:
            return datetime.date.fromisoformat(s) if len(s) == 10 else None
        except ValueError:
            return None

    start, end = _iso(params.date_start), _iso(params.date_end)
    dated = out_of_range = 0
    if start and end:
        for it in items:
            d = _iso(it.bookeddate)
            if d:
                dated += 1
                if d < start or d > end:
                    out_of_range += 1

    present = set(items[0].raw.keys()) if items else set()
    missing_cols = [c for c in JOURNAL_COLUMNS if c not in present]

    # 序时账可选列的垃圾值提示（留空合法；填了但解析不了要点破）
    bad_date_rows = [it.row_no for it in items
                     if it.bookeddate and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", it.bookeddate)]
    bad_amount_rows = [it.row_no for it in items
                       if _first_cell(it.raw, AMOUNT_COL_KEYS) and it.amount is None]
    lead_zero = [it.voucher_no for it in items if it.voucher_no.startswith("0")]

    # 凭证号年份 vs Sheet1 日期范围（年审调整可能合法跨年，只提示）
    def _voucher_year(vn):
        m = re.search(r"(\d{3})(20\d{2})(0[1-9]|1[0-2])(\d{4,5})$", vn)
        return int(m.group(2)) if m else None

    voucher_years = Counter(_voucher_year(it.voucher_no) for it in items)
    voucher_years.pop(None, None)
    year_mismatch = []
    if start and end:
        for it in items:
            y = _voucher_year(it.voucher_no)
            if y and not (start.year <= y <= end.year):
                year_mismatch.append({"voucher_no": it.voucher_no, "year": y})

    return {
        "params": params,
        "approval": bool(params.approval),
        "rows": len(items),
        "companies": len({it.company for it in items if it.company}),
        "vouchers": len(by_vn),
        "tasks": len(by_task),
        "missing_columns": missing_cols,
        "voucher_years": dict(sorted(voucher_years.items())),
        "year_mismatch": year_mismatch,
        "merged_rows": sum(n - 1 for n in by_task.values() if n > 1),
        "same_voucher_tests": {vn: n for vn, n in by_vn.items() if n > 1},
        "cross_company": cross_company,
        "date_first": dates[0] if dates else "",
        "date_last": dates[-1] if dates else "",
        "date_values": len(dates),
        "dated": dated,
        "out_of_range": out_of_range,
        "date_filter_checked": bool(start and end),
        "bad_date_rows": bad_date_rows,
        "bad_amount_rows": bad_amount_rows,
        "lead_zero": lead_zero,
        "warnings": list(LAST_WARNINGS),
    }


def _first_cell(raw: dict, keys) -> str:
    """按别名取第一个非空单元格文本。"""
    for k in keys:
        v = _cell_text(raw.get(k, ""))
        if v:
            return v
    return ""


def _amount(raw: dict) -> float | None:
    """发生额/金额 → float；空/非数字返回 None（绝不拿 0 冒充）。

    逐个别名列解析：首选“首个非零值”——「借方金额=0.00 / 贷方金额=1234.56」
    这类红冲/贷方凭证不能取到 0.00（2026-10-24 评审 P2）；全为零时返回 None。
    """
    parsed: list[float] = []
    for key in AMOUNT_COL_KEYS:
        s = _cell_text(raw.get(key, ""))
        if not s:
            continue
        s = s.replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").strip()
        try:
            parsed.append(round(float(s), 2))
        except ValueError:
            continue
    nonzero = next((v for v in parsed if v != 0), None)
    return nonzero


def _re_split_orgs(s: str):
    return re.split(r"[,，;；\n]+", s or "")
