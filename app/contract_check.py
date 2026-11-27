# -*- coding: utf-8 -*-
"""收入合同检查及真实性测试 —— 编排入口。

输入：收入合同检查任务模板.xlsx（合同路径/文件夹 + 凭证附件根目录 + 可选核验/人工判断）
输出：output/<批次>/01_合同原文_md、02_凭证附件原文_md、03_检查底稿、04_取数溯源

运行：
  python -m app.cli contract-template
  python -m app.cli contract-check <任务.xlsx> [--out 输出根目录] [--ocr auto|gpu|cpu]
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill

from app import customer_verify as cv
from app.contract_extract import (FieldHit, build_five_step, detect_contract_type,
                                  extract_contract, fmt_money, parse_invoice,
                                  parse_settlement, parse_xlsx, resolve_party,
                                  support_files)
from app.contract_ocr import (apply_watermarks, detect_watermarks, ocr_pages,
                              write_items_json, write_markdown)
from app.contract_paper import (ContractPaper, VoucherPaper, fill_paper,
                                invoice_summary)

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = ROOT / "合同检查功能项目区/收入合同检查模板.xlsx"
INPUT_TEMPLATE = ROOT / "收入合同检查任务模板.xlsx"   # 2026-10-23 上移至项目根
FIVE_STEP_REF_CANDIDATES = [
    ROOT / "resources/收入准则五步法_参考.md",
    ROOT / "docs/收入准则五步法_参考.md",
]
FIVE_STEP_REF = next((p for p in FIVE_STEP_REF_CANDIDATES if p.exists()),
                     FIVE_STEP_REF_CANDIDATES[0])
CONTRACT_EXTS = {".pdf", ".jpg", ".jpeg", ".png"}   # OFD 暂不支持（pymupdf 无法打开，见 SKILL）
SUBJECT_KEYWORDS = {"主营业务收入", "其他业务收入", "凭证抽查"}

FUND_TIMING = (
    "本合同为《资金收付协议》，乙方系代收代付方（协议2.2.2），非售电收入合同本体；"
    "收入合同基础为公司与零售用户签订的电力交易（服务）合同（协议1.1.1、1.1.2.1，未在本次样本内）。"
    "电力销售符合《企业会计准则第14号——收入》第十一条第（一）项“客户在企业履约的同时即取得并消耗"
    "经济利益”，倾向按某一时段内履行，以电力交易机构月度结算依据及计量电量为产出法履约进度"
    "（第十二条），按月确认收入（协议3.1.1—3.1.3、月度结算单）。若按某一时点确认，控制权转移迹象为"
    "第十三条（现时收款权、电能实物转移并消耗、客户接受）。结论：倾向时段法、按月确认——待人工复核。"
)
NO_TIMING = "（未生成五步法分析——收入确认时点留待人工分析）"

KNOWN_PARAMS = {
    "输出根目录", "合同文件路径", "合同文件夹路径", "是否递归子目录", "凭证附件根目录",
    "凭证说明来源",   # 说明行（无值），加入白名单避免每个新模板都告警
    "凭证来源", "底稿模板路径", "是否保留页面图", "合同类型", "是否生成五步法分析",
    "人工判断文件", "是否调用天眼查核验客户", "客户核验文件", "下载任务文件",
    # 以下为旧版任务文件的参数键：保留识别避免误告警（新模板不再生成）
    "核算组织范围", "是否包含下级", "记账日期起", "记账日期止", "是否下载审批流",
}


def _warn(warnings: list[str], msg: str):
    warnings.append(msg)
    print(f"  ! {msg}", flush=True)


def squash(s: str) -> str:
    return re.sub(r"\s+", "", s or "")


# ---------------------------------------------------------------- 输入模板
def generate_template(path: Path | None = None, overwrite: bool = False) -> Path:
    from openpyxl import Workbook

    path = Path(path or INPUT_TEMPLATE)
    if path.exists() and not overwrite:
        alt = path.with_name(f"{path.stem}_新_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        print(f"目标已存在，另存为新文件（不覆盖已填内容）：{alt.name}")
        path = alt
    wb = Workbook()
    red_fill = PatternFill("solid", start_color="FFC7CE")
    red_font = Font(bold=True, color="9C0006")
    yellow_fill = PatternFill("solid", start_color="FFF2CC")
    grey_font = Font(italic=True, color="808080")
    group_fill = PatternFill("solid", start_color="D9E2F3")
    blue = PatternFill("solid", start_color="4472C4")
    white = Font(bold=True, color="FFFFFF")

    def print_setup(ws):
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    def header_row(ws, cols):
        ws.append(cols)
        for c in ws[1]:
            c.fill, c.font = blue, white
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # ---------- Sheet1 从这里开始
    ws0 = wb.active
    ws0.title = "从这里开始"
    intro = [
        ("这是什么？", True, 14),
        ("本工具帮你把「已下载的凭证附件 + 合同」自动取数，填成一份收入合同检查底稿（Excel）。", False, 11),
        ("", False, 11),
        ("你会得到什么？", True, 14),
        ("output 下自动生成一个批次文件夹：① 合同逐页原文（可回查） ② 每张凭证的附件原文", False, 11),
        ("③ 检查底稿（含取数溯源、核对结果、未记载事项、五步法分析）", False, 11),
        ("", False, 11),
        ("三步操作", True, 14),
        ("第 1 步：把本文件复制一份再填（原模板留底）。", False, 11),
        ("第 2 步：只填「任务参数」里标红的格子（一共 2 格：合同文件路径、凭证附件根目录），其余都可以不动。", False, 11),
        ("第 3 步：把填好的文件交给运行命令：", False, 11),
        ("    python -m app.cli contract-check 你填的文件.xlsx", False, 11),
        ("", False, 11),
        ("四条底线（程序强制执行）", True, 14),
        ("1. 合同里没写的事项，底稿就留空，绝不猜、绝不用别的数凑。", False, 11),
        ("2. 每个填进去的数都能回到「哪份文件、第几页、哪句话」。", False, 11),
        ("3. 推算出来的数（例如含税价除以 1.13）会标明算法，并和第二来源对过。", False, 11),
        ("4. 要靠人来判断的（客户规模匹配、结论等），只出草稿并标注待人工复核。", False, 11),
        ("", False, 11),
        ("常见问题", True, 14),
        ("路径怎么复制？在文件夹上方地址栏点一下→复制，或对文件按住 Shift+右键→复制文件地址。", False, 11),
        ("要先跑原下载工具吗？是。本工具检查的是已下载的凭证附件；也可以在「凭证来源」选", False, 11),
        ("  系统下载让它现下载（需要 VPN 和账号）。", False, 11),
        ("天眼查核验是什么？一个可选加餐：让 ZCode 智能体查天眼查核实客户真实性。", False, 11),
        ("  它只能在 ZCode 里使用；其他环境会自动跳过，不影响检查本身。", False, 11),
        ("卡住了？看「使用说明」sheet：每个参数都有通俗解释、不填的后果和示例。", False, 11),
    ]
    for i, (text, bold, size) in enumerate(intro, start=1):
        cell = ws0.cell(i, 1, text)
        cell.font = Font(bold=bold, size=size)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws0.column_dimensions["A"].width = 110

    # ---------- Sheet2 任务参数
    ws = wb.create_sheet("任务参数")
    header_row(ws, ["参数", "值", "说明（通俗版：是什么 / 不填会怎样）", "示例"])

    def section(title):
        ws.append([title, None, None, None])
        r = ws.max_row
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        cell = ws.cell(r, 1)
        cell.fill = group_fill
        cell.font = Font(bold=True, size=12)

    def param(key, value, desc, example="", required=False, alt=False):
        ws.append([key, value, desc, example])
        r = ws.max_row
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="top")
        if required:
            ws.cell(r, 2).fill = red_fill
            ws.cell(r, 2).font = red_font
        elif alt:
            ws.cell(r, 2).fill = yellow_fill

    section("【第 1 步】要检查哪些合同？（下面两格填一个就行）")
    param("合同文件路径", "", "要检查的合同文件，可以有多个（换行隔开）。支持 PDF（含扫描件）和图片；暂不支持 OFD。",
          "E:\\合同\\2026资金收付协议.PDF", required=True)
    param("合同文件夹路径", "", "合同多时直接填文件夹，里面的合同（含子文件夹）会全部检查。与上一格二选一，也可都填。",
          "E:\\审计项目\\2026年合同", alt=True)
    param("是否递归子目录", "是", "要不要连子文件夹也一起找：是/否。一般填是；整格清空会当成“否”。", "是")

    section("【第 2 步】凭证附件在哪里？")
    param("凭证附件根目录", "", "存放已下载凭证的文件夹：把下载输出的整个批次文件夹（或其中任何一层）粘贴进来即可。"
          "程序自动从产物里读出每张凭证的公司、科目、凭证号和「凭证说明」——"
          "本模板不需要再填任何凭证明细。【不填会怎样】找不到凭证，程序停止。",
          "E:\\项目\\output\\20261022_批次6", required=True)
    param("凭证来源", "已下载目录", "凭证从哪来：已下载目录=用上面文件夹里已有的（推荐）；"
          "系统下载=现在联网去财务系统现下载（需要 VPN 和账号），下载完自动接着检查。", "已下载目录")
    param("下载任务文件", "", "仅“凭证来源=系统下载”时必填：指向原来的「抽凭任务模板.xlsx」。"
          "组织范围、日期、审批流等下载参数全部从那个文件读取，本模板不重复提供。",
          "E:\\项目\\抽凭任务模板.xlsx")

    section("【第 3 步】要不要顺带核验客户？（默认关，不影响检查本身）")
    param("是否调用天眼查核验客户", "否",
          "开（是）=运行后生成《客户核验工作单》，由 ZCode 智能体查天眼查回填，"
          "底稿“客户是否真实存在/规模匹配”一栏显示核验证据：其中“真实存在”自动核验，"
          "“规模是否匹配”仍留人工复核。关（否）=完全跳过，该栏保持（留待人工判断）。"
          "注意：天眼查只能在 ZCode 里调用，其他环境自动降级，不会报错。", "否")
    param("客户核验文件", "", "智能体回填的核验结果文件。留空=自动找本任务文件旁边的“客户核验.json”。",
          "E:\\项目\\批次1_客户核验.json")

    section("【一般不用动】")
    param("输出根目录", "output", "结果存放位置：会在其下自动建带时间戳的批次文件夹。"
          "相对路径一律按项目根目录（仓库根）解析，与任务文件放在哪无关；一般不改。", "output")
    param("底稿模板路径", "合同检查功能项目区/收入合同检查模板.xlsx",
          "底稿空白样表。项目组没换样表就不用动；填错路径会提示。", "合同检查功能项目区/收入合同检查模板.xlsx")
    param("是否保留页面图", "是", "把合同每一页另存成图片放进结果，方便翻看对照原件：是/否。", "是")
    param("合同类型", "自动", "合同种类。先填“自动”让程序认；认错时才手动改："
          "资金收付协议 / 购售电合同 / 供用电合同 / 销售合同 / 通用合同。", "自动")
    param("是否生成五步法分析", "是", "按新收入准则五步法分析收入确认时点，生成分析表（结论是草稿，最终由项目组定）：是/否。", "是")
    param("人工判断文件", "", "（选填）人工看过合同后，记录“对方是否签字、盖章、结论”的小文件（JSON 写法见「使用说明」）。"
          "路径填错会在日志里提示。", "E:\\项目\\批次1_人工判断.json")

    section("【说明】底稿「说明」列（凭证说明）从哪来？")
    ws.append(["凭证说明来源", None,
               "在「抽凭任务模板.xlsx」（下载模板）抽凭清单的 D 列「凭证说明」里填写——下载时随产物保存"
               "（凭证头数据.json / 输出产物清单.xlsx），本工具检查时自动带入底稿「说明」列；"
               "下载模板 E～G 列的「总帐日期/发生额/说明」也会随产物保存。"
               "已有批次可直接在该批次的「任务模板.xlsx」补这些列后重跑本检查，无需重新下载。", "（无需填写）"])
    r = ws.max_row
    ws.cell(r, 1).font = grey_font
    ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 42

    for col, w in {"A": 22, "B": 30, "C": 72, "D": 44}.items():
        ws.column_dimensions[col].width = w
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 30
    ws.freeze_panes = "A2"

    # ---------- Sheet3 使用说明
    ws4 = wb.create_sheet("使用说明")
    rows = [
        ("各要素的功能解释（通俗版）", True, 13),
        ("任务参数 —— 每个参数是什么、不填会怎样", True, 12),
        ("参数 | 通俗解释 | 不填会怎样 | 示例", False, 10),
        ("合同文件路径 | 要检查的合同文件，可多个（换行隔开），支持 PDF（含扫描件）和图片 | 与“合同文件夹路径”二选一，都不填程序停止 | E:\\合同\\xx.PDF", False, 10),
        ("合同文件夹路径 | 整个文件夹的合同全部检查（含子文件夹） | 同上，二选一 | E:\\审计\\2026合同", False, 10),
        ("是否递归子目录 | 要不要连子文件夹一起找 | 清空=当成“否”，只查第一层 | 是", False, 10),
        ("凭证附件根目录 | 已下载凭证所在的文件夹，粘批次文件夹（或其中任何一层）都行 | 找不到凭证，程序停止 | E:\\output\\20261022_批次6", False, 10),
        ("凭证来源 | 已下载目录=直接用现成的（推荐）；系统下载=联网现下载（要 VPN） | 默认已下载目录 | 已下载目录", False, 10),
        ("是否调用天眼查核验客户 | 让 ZCode 智能体查天眼查核实客户真实性并回填底稿证据 | 默认否，G 栏保持（留待人工判断） | 否", False, 10),
        ("客户核验文件 | 智能体回填的核验结果 | 留空=自动找任务文件旁的 客户核验.json | E:\\项目\\批次1_客户核验.json", False, 10),
        ("输出根目录 | 结果存放的大文件夹 | 默认 output | output", False, 10),
        ("底稿模板路径 | 底稿空白样表 | 留空=用默认模板；填错会提示 | 合同检查功能项目区/收入合同检查模板.xlsx", False, 10),
        ("是否保留页面图 | 每页合同另存图片，方便对照原件 | 默认是 | 是", False, 10),
        ("合同类型 | 程序自动认合同种类；认错才手动改 | 默认自动 | 自动", False, 10),
        ("是否生成五步法分析 | 生成新收入准则五步法分析表 | 默认是；填否则收入确认时点留人工分析 | 是", False, 10),
        ("人工判断文件 | 记录签字/盖章/结论等人工判断（JSON） | 不填则这些栏显示“待人工确认” | E:\\项目\\批次1_人工判断.json", False, 10),
        ("下载任务文件 | 仅“系统下载”时填：原「抽凭任务模板.xlsx」，下载参数从它读取 | 已下载目录模式完全不用 | E:\\项目\\抽凭任务模板.xlsx", False, 10),
        ("", False, 10),
        ("凭证明细 —— 不用填，自动从下载产物读取", True, 12),
        ("公司、科目（所属科目和审计程序）、凭证号：来自产物的目录结构与 输出产物清单.xlsx。", False, 10),
        ("凭证说明（底稿「说明」列）：来自下载模板「抽凭清单」D 列「凭证说明」，下载时随产物保存。", False, 10),
        ("凭证日期/金额/摘要：优先读 凭证头数据.json；没有时自动回退读批次内「任务模板.xlsx」的"
         "「总帐日期/发生额/说明」列（兼容旧 42 列序时账，3 列模板则留空）。", False, 10),
        ("想补填：在批次内「任务模板.xlsx」对应列补好后重跑本检查即可，无需重新下载。", False, 10),
        ("合同-凭证对应关系：自动匹配（发票购买方 ↔ 合同相对方；凭证摘要 ↔ 合同编号），无需手工指定。", False, 10),
        ("", False, 10),
        ("人工判断文件的写法（把下面内容存成 .json 文本文件）", True, 12),
        ("{", False, 10),
        ('  "contracts": {', False, 10),
        ('    "资金收付协议": {', False, 10),
        ('      "订立对方是否签字": "是（名章）",', False, 10),
        ('      "订立对方是否盖章": "是（合同专用章）",', False, 10),
        ('      "结论": "……（项目组结论）"', False, 10),
        ("    }", False, 10),
        ("  }", False, 10),
        ("}", False, 10),
        ("", False, 10),
        ("天眼查核验的边界", True, 12),
        ("只能在 ZCode 会话内由智能体调用天眼查 MCP 完成；其他环境自动降级为人工判断。", False, 10),
        ("只把客户名称发给天眼查（公开工商数据），金额不出本地；联系方式不进底稿。", False, 10),
        ("“真实存在”自动核验；“规模与交易是否匹配”只给证据与倾向，结论由人签。", False, 10),
    ]
    for i, (text, bold, size) in enumerate(rows, start=1):
        cell = ws4.cell(i, 1, text)
        cell.font = Font(bold=bold, size=size)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws4.column_dimensions["A"].width = 118

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def parse_input(path: Path):
    """解析输入模板 → (参数, 合同清单, 抽凭清单, 告警)。

    分区标题行（【开头）跳过；白名单外的参数名告警但中断不了任务。
    告警在解析时**即时打印**——此前告警只在结尾汇总，任务中途退出时被丢弃，
    小白看到的退出提示反而与事实相反（“请填写合同文件路径”，其实填了但参数名打错）。
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    params: dict[str, Any] = {}
    warnings: list[str] = []

    def warn(msg):
        warnings.append(msg)
        print(f"  ! {msg}", flush=True)

    if "任务参数" in wb.sheetnames:
        for row in wb["任务参数"].iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            key = str(row[0]).strip()
            if key.startswith("【"):
                continue
            params[key] = row[1]
            if key not in KNOWN_PARAMS:
                warn(f"任务参数里有程序不认识的参数「{key}」（可能是旧版或拼写有误），已忽略")
    contracts: list[dict] = []
    if "合同清单" in wb.sheetnames:
        for row in wb["合同清单"].iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                vno = ""
                if len(row) > 2 and row[2] not in (None, ""):
                    vno = str(row[2]).strip()
                elif len(row) > 4 and row[4] not in (None, ""):   # 旧版第 5 列
                    vno = str(row[4]).strip()
                contracts.append({
                    "path": str(row[0]).strip(),
                    "name": str(row[1]).strip() if len(row) > 1 and row[1] else "",
                    "vouchers": vno,
                })
    vouchers: list[dict] = []
    if "抽凭清单" in wb.sheetnames:
        for row in wb["抽凭清单"].iter_rows(min_row=2, values_only=True):
            if row and len(row) >= 3 and row[2] not in (None, ""):
                vouchers.append({
                    "audit": str(row[0]).strip() if row[0] else "主营业务收入",
                    "company": str(row[1]).strip() if len(row) > 1 and row[1] else "",
                    "voucher": _voucher_no(row[2]),
                    "note": str(row[3]).strip() if len(row) > 3 and row[3] else "",
                })
    return params, contracts, vouchers, warnings


def _voucher_no(v) -> str:
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = re.sub(r"[\s.]+", "", str(v).strip())
    return s or str(v).strip()


def _truthy(v) -> bool:
    return str(v).strip().lower() in {"是", "y", "yes", "true", "1"}


def _flag(params: dict, key: str, default: str) -> bool:
    """是/否开关：整格清空按 default 处理（避免“清空=否”的坑）。"""
    v = params.get(key)
    if v is None or str(v).strip() == "":
        return _truthy(default)
    return _truthy(v)


def _paths(v) -> list[str]:
    return [x.strip() for x in re.split(r"[\n;；，,]+", str(v or "")) if x.strip()]


def _resolve(p: str | Path, base: Path | None = None) -> Path:
    """相对路径先按任务文件目录解析，再回退项目根。"""
    path = Path(p)
    if path.is_absolute():
        return path
    for cand in ([base] if base else []) + [ROOT]:
        if cand and (cand / path).exists():
            return cand / path
    # 两级都不存在：按项目根返回（与模板说明一致），绝不拼“任务目录+相对路径”
    return ROOT / path


def _company_of(vdir: Path) -> str:
    """从凭证目录向上找公司名（跳过科目名与纯数字目录）。"""
    cur = vdir.parent
    for _ in range(3):
        if cur.name and not cur.name.isdigit() and cur.name not in SUBJECT_KEYWORDS:
            return cur.name
        cur = cur.parent
    return ""


# ---------------------------------------------------------------- 资产发现
def _relocate(p: Path, base: Path, warnings: list[str]) -> Path:
    """路径失效时的同名回退：任务目录 → 其一级子目录（覆盖“任务文件被整体归档”场景）。"""
    if p.exists():
        return p
    subdirs = sorted(d for d in base.iterdir() if d.is_dir()) if base.exists() else []
    for cand_dir in (base, *subdirs):
        hit = cand_dir / p.name
        if hit.exists():
            _warn(warnings, f"合同路径已失效（{p}），自动改用同目录下的同名文件：{hit}")
            return hit
    return p


def discover_contracts(params: dict, rows: list[dict], warnings: list[str],
                       base: Path) -> list[Path]:
    out: list[Path] = []
    for raw in _paths(params.get("合同文件路径")):
        out.append(_relocate(_resolve(raw, base), base, warnings))
    folder = params.get("合同文件夹路径")
    if folder:
        b = _resolve(str(folder), base)
        if not b.exists():
            _warn(warnings, f"合同文件夹不存在：{b}")
        else:
            it = b.rglob("*") if _flag(params, "是否递归子目录", "是") else b.glob("*")
            out += [p for p in it if p.is_file() and p.suffix.lower() in CONTRACT_EXTS]
    for row in rows:
        out.append(_relocate(_resolve(row["path"], base), base, warnings))
    seen, uniq = set(), []
    for p in out:
        key = str(p.resolve()).lower()
        if key in seen:
            continue
        seen.add(key)
        if p.exists() and p.suffix.lower() in CONTRACT_EXTS:
            uniq.append(p)
        elif p.is_dir():
            _warn(warnings, f"「合同文件路径」里填的是文件夹：{p}——"
                            f"整个文件夹请改填到「合同文件夹路径」格；这里只放单个文件")
        elif p.exists():
            _warn(warnings, f"跳过暂不支持的文件（OFD 请先转 PDF）：{p}")
        else:
            # 漏写扩展名：同名 .pdf/.PDF/.png/.jpg 自动匹配，命中即用
            alt = next((p.with_suffix(ext) for ext in (".pdf", ".PDF", ".png", ".jpg")
                        if p.with_suffix(ext).exists()), None)
            if alt is not None:
                _warn(warnings, f"合同路径缺扩展名（{p.name}），自动改用：{alt.name}")
                uniq.append(alt)
            elif p.suffix == "" and p.with_suffix(".ofd").exists():
                _warn(warnings, f"合同是 OFD 格式，暂不支持（请先转 PDF）：{p}")
            else:
                _warn(warnings, f"合同不存在：{p}")
    return uniq


def discover_vouchers(params: dict, rows: list[dict], warnings: list[str],
                      base: Path, out_root: Path,
                      wide_root: bool = False) -> tuple[list[Path], str]:
    source = str(params.get("凭证来源") or "已下载目录").strip()
    root_raw = str(params.get("凭证附件根目录") or "").strip()
    if source == "系统下载":
        task_raw = str(params.get("下载任务文件") or "").strip()
        if not task_raw:
            raise SystemExit("凭证来源=系统下载 时必须在「任务参数」填写「下载任务文件」"
                             "（指向原「抽凭任务模板.xlsx」；组织范围/日期等下载参数从该文件读取）。")
        task = _resolve(task_raw, base)
        if not task.exists():
            raise SystemExit(f"下载任务文件不存在：{task}\n"
                             "请检查路径，或把「凭证来源」改为已下载目录。")
        dl = out_root / f"下载批次_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        from app.task import TaskRunner
        print(f"凭证来源=系统下载，先调用原 skill 下载：{task.name} → {dl}")
        try:
            result = TaskRunner(task, out_dir=dl, headless=True, reset_template=False).run()
        except Exception as e:
            raise SystemExit(f"系统下载失败：{type(e).__name__}: {e}\n"
                             "请检查 VPN/账号，或在「凭证来源」改用已下载目录。")
        root_raw = str(result)
    root = _resolve(root_raw, base) if root_raw else None
    if not root or not root.exists():
        if root is not None and root.is_file():
            _warn(warnings, f"凭证附件根目录填的是**文件**（{root.name}）——"
                            f"请改填它所在的文件夹（可填下载批次的任意一层目录）")
        else:
            _warn(warnings, f"凭证附件根目录不存在：{root_raw}")
        return [], root_raw
    dirs = [p for p in root.rglob("*") if p.is_dir() and re.fullmatch(r"\d{13,14}", p.name)]
    if re.fullmatch(r"\d{13,14}", root.name):
        dirs.insert(0, root)
    # 防跑错范围：凭证目录横跨多个批次/顶层目录时拦截——小白粘 output 根甚至
    # 上级盘目录会静默全量 OCR 并把混杂底稿写进默认输出（2026-10-24 小白测试#3）
    def _batch_of(d: Path) -> str:
        cur = d.parent
        for _ in range(5):
            if cur is None or cur == cur.parent:
                break
            if (cur / "任务模板.xlsx").exists() or (cur / "输出产物清单.xlsx").exists():
                return cur.name
            if cur == root:
                break
            cur = cur.parent
        # 无批次标记（任务模板/产物清单）：按 root 下第一层子目录分组
        try:
            rel = d.relative_to(root)
            return rel.parts[0] if len(rel.parts) > 1 else "(根目录)"
        except ValueError:
            return "(根目录外)"

    batch_roots = {_batch_of(d) for d in dirs}
    if len(batch_roots) >= 2 and not wide_root:
        raise SystemExit(
            f"凭证附件根目录范围过大：发现的 {len(dirs)} 个凭证目录横跨 "
            f"{len(batch_roots)} 个批次（{'、'.join(sorted(batch_roots)[:6])}）。\n"
            f"请把「凭证附件根目录」收窄到本批次的目录（含 任务模板.xlsx 的那层即可）；\n"
            f"确认要跨批次检查时，加 --wide-root 重跑。")
    wanted = {r["voucher"] for r in rows}
    if wanted:
        dirs = [d for d in dirs if d.name in wanted]
        for v in sorted(wanted - {d.name for d in dirs}):
            _warn(warnings, f"抽凭清单中的凭证目录未找到：{v}")
    # 按目录名去重：跨公司同名凭证只取第一个（避免底稿重复行与 md 互相覆盖）
    by_name: dict[str, Path] = {}
    for d in sorted(dirs):
        if d.name in by_name:
            _warn(warnings, f"同名凭证目录存在于多处，只取第一个：{d.name}（{d}；忽略 {by_name[d.name]}）")
            continue
        by_name[d.name] = d
    return sorted(by_name.values()), str(root)


REVENUE_AUDIT_PREFIXES = ("主营业务收入", "其他业务收入")


def is_revenue_subject(audit: str) -> bool:
    """科目是否属于收入测试范围：空/凭证抽查/主营或其他业务收入（允许 -收入 等后缀）。"""
    a = str(audit or "").strip()
    return (not a) or a == "凭证抽查" or a.startswith(REVENUE_AUDIT_PREFIXES)


def load_manifest_meta(root: str | Path) -> dict[str, dict]:
    """读批次根 输出产物清单.xlsx → {凭证号: {公司, 科目}}（产物侧权威明细）。"""
    base = Path(root)
    for cand in [base, base.parent, base.parent.parent, base.parent.parent.parent]:
        f = cand / "输出产物清单.xlsx"
        if f.exists():
            try:
                wb = openpyxl.load_workbook(f, data_only=True)
                ws = wb["凭证状态"]
                meta = {}
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row and row[2]:
                        meta[str(row[2]).strip()] = {
                            "company": str(row[0] or "").strip(),
                            "audit": str(row[1] or "").strip(),
                        }
                return meta
            except Exception:
                return {}
    return {}


def load_heads(root: str | Path) -> tuple[dict, str]:
    base = Path(root)
    for cand in [base, base.parent, base.parent.parent, base.parent.parent.parent]:
        f = cand / "凭证头数据.json"
        if f.exists():
            data = json.loads(f.read_text(encoding="utf-8"))
            return data.get("vouchers", {}), str(f)
    return {}, ""


def _template_candidates(root: Path) -> list[Path]:
    """批次内（含向上 3 层）的下载任务模板副本；精确名优先。"""
    out: list[Path] = []
    for cand in [root, root.parent, root.parent.parent, root.parent.parent.parent]:
        if not cand.exists():
            continue
        exact = cand / "任务模板.xlsx"
        if exact.exists() and exact not in out:
            out.append(exact)
        for f in sorted(cand.glob("任务模板*.xlsx")):
            if f not in out:
                out.append(f)
    return out


def load_template_heads(root: str | Path, wanted: set[str] | None = None) -> tuple[dict, str]:
    """没有 凭证头数据.json 时，从批次内任务模板回退读取凭证日期/金额/说明。

    兼容 3 列（公司+凭证号）、4 列（+凭证说明）、旧 42 列序时账：`parse_task`
    按表头名识别，模板没填的列自然为空（不编造）。返回 ({凭证号: head}, 文件路径)。
    """
    from app.template import parse_task
    from app import voucher_head as VH

    base = Path(root)
    for f in _template_candidates(base):
        try:
            _params, items = parse_task(f)
        except Exception:
            continue
        heads: dict[str, dict] = {}
        for it in items:
            head = VH.head_from_template(
                it.voucher_no, company=it.company, bookeddate=it.bookeddate,
                amount=it.amount, summary=it.summary, user_note=it.user_note,
                note=f"来源：任务模板 {f.name}（序时账列；未联网复核，模板未填项留空）")
            if head and (not wanted or it.voucher_no in wanted):
                heads[it.voucher_no] = head
        if heads:
            return heads, str(f)
    return {}, ""


def resolve_user_note(head: dict, task_note: str, tpl_note: str) -> str:
    """底稿 E 列优先级：sidecar/任务文件「凭证说明」> 任务模板「说明」列（兼作）。"""
    return str((head or {}).get("user_note") or task_note or tpl_note or "").strip()


def merge_heads(side: dict, tpl: dict) -> tuple[dict, dict]:
    """sidecar 优先、模板补缺 → (合并后的 heads, {凭证号: {字段: sidecar|template}})。

    sidecar 里的字段若其凭证头本身 `source=template`（下载时模板序时账列先落盘），
    溯源同样标 template——否则用户手填值会被标成「原skill下载/补采」（2026-10-24 评审）。
    """
    out: dict[str, dict] = {}
    src: dict[str, dict] = {}
    for vn, h in (side or {}).items():
        h = h or {}
        origin = "template" if str(h.get("source") or "") == "template" else "sidecar"
        tf = set(h.get("_template_fields") or [])
        clean = {k: v for k, v in h.items() if not str(k).startswith("_")}
        out[vn] = clean
        src[vn] = {k: ("template" if k in tf else origin)
                   for k, v in clean.items() if v not in (None, "")}
    for vn, h in (tpl or {}).items():
        cur = out.setdefault(vn, {})
        for k, val in (h or {}).items():
            if str(k).startswith("_"):
                continue
            if cur.get(k) in (None, ""):
                cur[k] = val
                src.setdefault(vn, {})[k] = "template"
    return out, src


# ---------------------------------------------------------------- 合同/凭证处理
def _revenue_timing(ctype: str, five: list[dict], enabled: bool) -> tuple[str, str]:
    if not enabled:
        return NO_TIMING, "人工判断项"
    if ctype == "资金收付协议":
        return FUND_TIMING, "五步法判断（待人工复核）"
    step5 = five[4]["conclusion"] if len(five) > 4 else ""
    return (f"{step5}（依据CAS14第十一至十三条；详见「五步法分析」；待人工复核）",
            "五步法判断（待人工复核）")


def _missing_fields(fields: dict) -> list[str]:
    return [k for k in ("合同编号", "数量", "单价（元）", "定价方式", "规定交货时间", "规定交货方式")
            if k not in fields or fields[k].value in (None, "")]


def _default_conclusion(cp: ContractPaper, manual: dict) -> str:
    m = manual or {}
    if m.get("结论"):
        return str(m["结论"])
    gaps = _missing_fields(cp.fields)
    terms = [k for k in gaps if k != "合同编号"]
    lines = []
    if cp.ctype == "资金收付协议":
        lead = "1. 本协议为资金收付协议（代收代付），非购售电合同；"
        if terms:
            lead += "未约定" + "、".join(terms) + "；"
        if "合同编号" in gaps:
            lead += "合同未载明编号；"
        lines.append(lead + "协议第3.1.1—3.1.3条约定以电力交易机构出具的结算依据/结算单作为结算基础。")
    else:
        lines.append(f"1. 合同类型：{cp.ctype}；"
                     + ("未记载：" + "、".join(gaps) + "。" if gaps else "主要条款已抽取。"))
    if m.get("订立对方是否签字") or m.get("订立对方是否盖章"):
        lines.append("2. 签署页："
                     + ("签字=" + str(m.get("订立对方是否签字", "待确认")) + "；"
                        if m.get("订立对方是否签字") else "")
                     + ("盖章=" + str(m.get("订立对方是否盖章", "待确认")) + "。"
                        if m.get("订立对方是否盖章") else ""))
    lines.append("3. 收入确认：基于CAS14五步法，倾向时段法、按月确认（详见「五步法分析」），待人工复核。")
    lines.append("4. 除上述事项外，本次OCR范围内未发现其他异常。上述事项待项目组复核。")
    return "\n".join(lines)


def process_contract(idx: int, path: Path, out: Path, params: dict, manual: dict,
                     warnings: list[str]) -> ContractPaper:
    keep_pages = _flag(params, "是否保留页面图", "是")
    image_dir = out / "01_合同原文_md/pages" if keep_pages else None
    pages = ocr_pages(path, image_dir=image_dir)
    # 水印清洗：只作用于抽取文本；md 与 OCR 行级坐标保留原文，溯源仍指原文
    primary = detect_watermarks(pages)
    marks = apply_watermarks(pages, primary)      # 主 token + OCR 变体
    mark_hits = sum(p.text.count(m) for m in (primary or marks) for p in pages)
    mark_label = "、".join(primary) + (
        f"（含 {len(marks) - len(primary)} 个 OCR 变体）" if len(marks) > len(primary) else "")
    if marks:
        print(f"  · 水印清洗：{mark_label}（约 {mark_hits} 处，"
              f"仅从抽取输入剔除，原文保留）", flush=True)
    stem_used = path.stem
    md_path = out / "01_合同原文_md" / f"{stem_used}.md"
    if md_path.exists():
        stem_used = f"{idx:02d}_{path.stem}"
        md_path = out / "01_合同原文_md" / f"{stem_used}.md"
    write_markdown(md_path, path.stem, pages, path, image_dir,
                   meta={"合同类型": "见识别结果", "OCR说明": "200DPI逐页渲染；页边界已保留",
                         "水印清洗": (f"{mark_label} 约 {mark_hits} 处；"
                                      f"仅用于字段抽取，原文保留" if marks else "未检出重复水印")})
    write_items_json(out / "04_取数溯源" / f"{stem_used}_OCR行级坐标.json", pages)

    ctype = str(params.get("合同类型") or "自动").strip()
    if ctype in ("", "自动"):
        ctype = detect_contract_type(pages)
    if ctype not in ("资金收付协议", "电费结算协议", "购售电合同", "供用电合同",
                     "销售合同", "通用合同"):
        _warn(warnings, f"未知合同类型 {ctype}，按通用合同处理")
        ctype = "通用合同"

    fields = extract_contract(pages, ctype, source=path.name)
    five_enabled = _flag(params, "是否生成五步法分析", "是")
    five = build_five_step(ctype, {k: v.value for k, v in fields.items()})
    timing, timing_method = _revenue_timing(ctype, five, five_enabled)
    fields["收入确认时点"] = FieldHit("收入确认时点", timing, timing_method, "", "", False,
                                   "非合同原文；判断类字段，待人工复核。", path.name)

    name = str(params.get("__contract_name__") or "").strip()
    if not name:
        name = str(fields.get("合同名称").value) if fields.get("合同名称") else path.stem
    cp = ContractPaper(path=path, name=name, ctype=ctype, fields=fields,
                       five_steps=five, source_label=path.name, pages=len(pages))
    cp.conclusion = _default_conclusion(cp, manual.get(cp.name, {}) or {})
    missing = _missing_fields(fields)
    cp.remark = (f"合同索引：待编（x-D4-x）。\n"
                 f"源文件：{path.name}（{len(pages)}页；OCR {sum(1 for p in pages if p.source == 'ocr')}页）。\n"
                 f"合同类型：{ctype}。未记载：{'、'.join(missing) or '无'}。\n"
                 + (f"水印：{mark_label} 约 {mark_hits} 处，已从抽取输入剔除；"
                    f"原文 md 保留，引文按去水印比对。\n" if marks else "")
                 + "OCR提示：签署页印章/手写签字为图像，签字盖章结论需人工目视复核，以原件为准。")
    return cp


def _clean_att_name(f: Path, voucher: str, company: str = "") -> str:
    """附件名清洗：去扩展名、去「凭证号-N 」前缀、去单据类型/公司名前缀。"""
    stem = f.stem
    stem = re.sub(rf"^{re.escape(str(voucher))}-\d+\s+", "", stem).strip()
    for pre in ("收入确认单-", "暂估应收单-", "发票-", "回单-"):
        if stem.startswith(pre):
            stem = stem[len(pre):].strip()
    if company and stem.startswith(company):
        stem = stem[len(company):].lstrip(" -_")
    return stem or f.stem


def summarize_attachment_text(files: list[Path], invoices: list[dict],
                              st_file: Path | None, settlement: dict,
                              voucher: str, company: str = "") -> str:
    """J 列「凭证附件内容」：列出全部附件，不带扩展名/「其他：」前缀。

    - 发票按 `发票NO.a、NO.b` 归并；
    - 选中的结算/电费账单带统计期间与金额；
    - 其余 PDF/xlsx/xls 一律列清洗后的文件名（含同目录未选中的结算单）。
    """
    inv_files = [f for f in files if "发票" in f.name]
    inv_nos = [str(i.get("发票号码")).strip() for i in invoices if i.get("发票号码")]
    items: list[str] = []
    if st_file is not None:
        detail = ""
        if settlement:
            bits = []
            if settlement.get("统计期间"):
                bits.append(f"统计期间{settlement['统计期间']}")
            amt = settlement.get("售电公司收益")
            if amt is not None:
                bits.append(f"金额{fmt_money(amt)}元")
            if bits:
                detail = "（" + "，".join(bits) + "）"
        items.append(_clean_att_name(st_file, voucher, company) + detail)
    for f in files:
        if f == st_file or f in inv_files:
            continue
        items.append(_clean_att_name(f, voucher, company))
    if inv_nos:
        items.append("发票NO." + "、NO.".join(inv_nos))
    elif inv_files:
        items += [_clean_att_name(f, voucher, company) for f in inv_files]
    out = []
    for x in items:
        if x and x not in out:
            out.append(x)
    return "、".join(out)


def _classify_pdf(name: str, pages: list) -> str:
    text = "".join(p.text for p in pages)
    # 数电票文本层特征优先于文件名：实测批次发票文件名带「收入确认单-」前缀，
    # 文件名优先会把 dzfp 发票错路由 settlement 导致发票四要素丢失（批次17 实证）
    if "电子发票" in text and ("发票号码" in text or "价税合计" in text):
        return "invoice"
    if "发票" in name:
        return "invoice"
    if "结算单" in name or "收入确认单" in name or "电费账单" in name:
        return "settlement"
    if "发票号码" in text:
        return "invoice"
    if "结算单编号" in text or "电费账单" in text or "账单周期" in text:
        return "settlement"
    return "other"


def process_voucher(vdir: Path, head: dict, out: Path,
                    warnings: list[str]) -> VoucherPaper:
    files = support_files(vdir)
    invoices: list[dict] = []
    settlement: dict = {}
    settlement_file: Path | None = None
    settlement_score = 0

    def _settle_score(cand: dict) -> int:
        """0=无金额（不得覆盖）；金额与凭证 amount 吻合最高；同分时电费账单优先。"""
        g = cand.get("售电公司收益")
        if g is None:
            return 0
        try:
            g = float(g)
        except (TypeError, ValueError):
            return 0
        amt = (head or {}).get("amount")
        if amt:
            try:
                if abs(g - float(amt)) < max(1.0, abs(float(amt)) * 0.005):
                    return 5          # 与凭证金额吻合（最可信）
            except (TypeError, ValueError):
                pass
        return 3 if cand.get("版式") == "电费账单" else 2

    md_lines = ["---", f"voucher: {vdir.name}", f"path: {vdir.as_posix()}",
                f"files: {len(files)}", "---", "", f"# 凭证 {vdir.name} 附件原文", ""]
    for f in files:
        # 分摊算力服务费收入表：内部计提底稿，按要求不参与取数（批次17 用户指示）
        if f.suffix.lower() in (".xlsx", ".xls") and "分摊算力服务费收入" in f.name:
            md_lines += [f"## {f.name}", "",
                         "> （按要求忽略：内部算力服务费分摊表，不参与取数）", ""]
            continue
        md_lines += [f"## {f.name}", "", f"> 文件：{f.as_posix()}"]
        if f.suffix.lower() == ".pdf":
            pages = ocr_pages(f)
            kind = _classify_pdf(f.name, pages)
            if kind == "invoice":
                invoices.append(parse_invoice(pages))
            elif kind == "settlement":
                cand = parse_settlement(pages)
                sc = _settle_score(cand)
                if sc > settlement_score:
                    settlement, settlement_score = cand, sc
                    settlement_file = f
            for p in pages:
                md_lines += ["", f"### 第 {p.page} 页（{p.source}）", "", p.text or "（无文字）"]
        elif f.suffix.lower() in (".xlsx", ".xls"):
            rows = parse_xlsx(f)
            if not rows:
                _warn(warnings, f"{vdir.name}: {f.name} 未读出内容（可能无公式缓存值），已按原文留档")
            md_lines += ["", "```text"] + [" | ".join(r) for r in rows] + ["```"]
        else:
            md_lines += ["", "（该格式未解析，保留原文件索引）"]
        md_lines.append("")
    (out / "02_凭证附件原文_md" / f"{vdir.name}_附件原文.md").write_text(
        "\n".join(md_lines), encoding="utf-8")

    # 同号发票去重：系统原始附件（收入确认单-dzfp_...）与引擎另存（发票NO....）
    # 是同一张票的两份文件（批次17 70059/0082 实证），不去重会把核对合计翻倍
    _seen_nos: set = set()
    _deduped: list[dict] = []
    for _inv in invoices:
        _no = str(_inv.get("发票号码") or "")
        if _no and _no in _seen_nos:
            continue
        if _no:
            _seen_nos.add(_no)
        _deduped.append(_inv)
    if len(_deduped) != len(invoices):
        print(f"  · {vdir.name}: 同号发票重复附件 {len(invoices) - len(_deduped)} 份，按 1 张计",
              flush=True)
    invoices = _deduped

    if not any(f.suffix.lower() == ".pdf" for f in files):
        _warn(warnings, f"{vdir.name}: 无 PDF 结算/发票附件（算力服务费分摊类凭证），相关栏留空")
    else:
        if not invoices:
            _warn(warnings, f"{vdir.name}: 未识别到发票，发票四要素留空")
        elif len(invoices) > 1:
            nos = "、".join(str(i.get("发票号码") or "?") for i in invoices)
            print(f"  · {vdir.name}: 识别到 {len(invoices)} 张发票（{nos}），金额列按明细加总公式填列", flush=True)
        if not settlement:
            _warn(warnings, f"{vdir.name}: 未识别到结算单，结算金额/期间留空")
        elif settlement.get("售电公司收益") is None:
            _warn(warnings, f"{vdir.name}: 结算单已识别但未取到“售电公司收益”，H 列留空")

    gross = settlement.get("售电公司收益")
    # 不含税还原：÷(1+税率)。税率优先取发票三元组（税额/不含税），其次发票/结算单
    # 文本里的「税率 N%」；都取不到才按 13% 假设并在 note 标明——此前硬编码 ÷1.13，
    # 6% 税率的绿证批次 H 列必然算错并误报「不一致」（2026-10-24 评审 P2）
    rate = None
    rate_src = ""
    for inv in invoices:
        try:
            if inv.get("金额不含税") and inv.get("税额"):
                r = inv["税额"] / inv["金额不含税"]
                if 0 < r < 0.5:
                    rate, rate_src = r, "发票税额/不含税"
                    break
        except (TypeError, ZeroDivisionError):
            pass
    if rate is None and settlement.get("结算税率"):
        try:
            r = float(settlement["结算税率"])
            if 0 < r < 0.5:
                rate, rate_src = r, "结算单税额/不含税"
        except (TypeError, ValueError):
            pass
    if rate is None:
        m = re.search(r"税率[【\[]?(\d{1,2}(?:\.\d+)?)[】\]]?%",
                      "".join(str(i.get("raw") or "") for i in invoices))
        if m:
            rate, rate_src = float(m.group(1)) / 100, "发票税率条款"
    net = None
    if gross:
        denom = 1 + (rate if rate is not None else 0.13)
        net = round(gross / denom, 2)
    net_note = (f"税率{rate:.0%}（{rate_src}）" if rate is not None
                else "按13%假设税率还原，需人工复核")
    if settlement.get("金额口径"):
        net_note += f"；{settlement['金额口径']}"
    st_file = settlement_file or next(
        (f for f in files if ("结算单" in f.name or "收入确认单" in f.name)), None)
    # J 列「凭证附件内容」：全量附件、去扩展名、去「其他：」前缀
    attachment_text = summarize_attachment_text(
        files, invoices, st_file, settlement, vdir.name,
        company=str((head or {}).get("company") or ""))
    return VoucherPaper(voucher=vdir.name, directory=vdir,
                        invoice=invoices[0] if invoices else {}, invoices=invoices,
                        settlement=settlement, head=head or {},
                        attachment_text=attachment_text, net_amount=net,
                        net_note=net_note,
                        settlement_file=(Path(settlement_file).name if settlement_file else ""))


# ---------------------------------------------------------------- 溯源/核对
def build_records_and_gaps(contracts, vouchers, manual, heads_file, warnings,
                           g_texts: dict, verifications: dict,
                           head_meta: dict | None = None, template_file: str = ""):
    records, checks, gaps, customer_rows = [], [], [], []

    def hsrc(vno, field):
        return ((head_meta or {}).get(vno) or {}).get(field, "")

    def hmethod(vno, field, default="原skill下载/补采"):
        return "任务模板（序时账列）" if hsrc(vno, field) == "template" else default

    def hfile(vno, field):
        if hsrc(vno, field) == "template" and template_file:
            return Path(template_file).name
        return Path(heads_file).name if heads_file else ""

    def rec(sheet, cell, field, value, method, source="", page="", quote="", check="", note=""):
        records.append({"sheet": sheet, "cell": cell, "field": field, "value": value,
                        "method": method, "source": source, "page": page, "quote": quote,
                        "check": check, "note": note})

    def gap(sheet, field, reason, suggest):
        gaps.append({"sheet": sheet, "field": field, "reason": reason, "suggest": suggest})

    from app.contract_paper import LABELS
    for ci, cp in enumerate(contracts):
        m = manual.get(cp.name, {}) or {}
        row_of = {label: 5 + i for i, label in enumerate(LABELS)}
        sheet_name = "合同检查"
        col_letter = get_column_letter(2 + ci)      # 第1份=B、第2份=C……
        for label in LABELS:
            cell = f"{col_letter}{row_of[label]}"
            if label in ("结论", "备注"):
                value = cp.conclusion if label == "结论" else cp.remark
                rec(sheet_name, cell, label, value,
                    "编制说明" if label == "备注" else "人工判断（待复核）",
                    cp.path.name, "", "", "非文档事实字段", "结论须项目组复核")
            elif label in m:
                rec(sheet_name, cell, label, m[label], "人工判断", cp.path.name, "签署页/人工",
                    "", "人工复核", "签字盖章/判断类字段不自动定案")
            elif label in cp.fields:
                h = cp.fields[label]
                rec(sheet_name, cell, label, h.value, h.method, cp.path.name, h.page,
                    h.quote, "原文回验通过" if h.verified else "判断项/未回验", h.note)
            else:
                reason = ("合同正文及同目录合同审批表均未见编号值" if label == "合同编号"
                          else "合同原文未记载该事项"
                          if label not in ("订立对方是否签字", "订立对方是否盖章")
                          else "需人工目视签署页")
                gap(sheet_name, f"{label}（{cell}）", reason,
                    "查阅合同台账/合同管理系统" if label == "合同编号"
                    else "人工目视签署页，或填写人工判断文件"
                    if label in ("订立对方是否签字", "订立对方是否盖章")
                    else "查阅对应的购售电合同或结算单")

    customer_monthly: dict[str, list[float]] = {}
    for i, v in enumerate(vouchers, start=1):
        r = 2 + i
        inv, st, head = v.invoice, v.settlement, v.head
        revenue_amount = head.get("revenue_amount")
        voucher_amount = revenue_amount if revenue_amount is not None else head.get("amount")
        method = "凭证分录-收入行" if revenue_amount is not None else (
            "凭证级合计（含税）" if head.get("amount") is not None else "未取得")
        customer = inv.get("购买方名称") or v.contract_party or ""

        rec("支持性文件数据", f"B{r}", "凭证号", v.voucher, "目录识别", v.directory.as_posix(),
            "", "", "目录名 13~14 位数字", "")
        if head.get("bookeddate"):
            rec("支持性文件数据", f"C{r}", "凭证日期", head.get("bookeddate"),
                hmethod(v.voucher, "bookeddate"), hfile(v.voucher, "bookeddate"), "",
                f"bookeddate={head.get('bookeddate')}；期间={head.get('period','')}",
                "与期间一致" if _period_ok(head) else "与期间不一致，需复核", head.get("note", ""))
        else:
            gap("支持性文件数据", f"凭证日期（C{r}）", "凭证头数据未取得",
                "在批次内「任务模板.xlsx」补「总帐日期」列后重跑本检查（无需重新下载）")
        if voucher_amount is not None:
            rec("支持性文件数据", f"D{r}", "金额", voucher_amount,
                hmethod(v.voucher, "amount", method), hfile(v.voucher, "amount"), "",
                f"凭证级合计 {fmt_money(head.get('amount'))}" if head.get("amount") is not None else "",
                "收入行不含税" if revenue_amount is not None else "含税合计，与发票不含税不可直接比",
                head.get("revenue_account", "") or head.get("note", ""))
        else:
            gap("支持性文件数据", f"金额（D{r}）", "凭证头数据未取得",
                "在批次内「任务模板.xlsx」补「发生额/金额」列后重跑本检查（无需重新下载）")
        if v.user_note:
            note_src = hsrc(v.voucher, "user_note")
            if note_src == "template_summary":
                note_src = "template"
                note_method = "任务模板序时账「说明」列（摘要口径）"
            elif note_src == "template":
                note_method = "任务模板「凭证说明」列"
            else:
                from_prod = bool((v.head or {}).get("user_note"))
                note_method = ("下载产物凭证说明（下载模板「凭证说明」列）" if from_prod
                               else "用户填写（旧任务文件「凭证说明」列）")
            rec("支持性文件数据", f"E{r}", "说明", v.user_note, note_method,
                Path(template_file).name if note_src == "template" and template_file else "", "",
                v.user_note, "用户提供", "")
        else:
            gap("支持性文件数据", f"说明（E{r}）",
                "下载批次与本批任务模板均未包含凭证说明",
                "在批次内「任务模板.xlsx」的「凭证说明」列补填后重跑本检查（无需重新下载）")
        if customer:
            rec("支持性文件数据", f"F{r}", "客户名称", customer, "发票购买方（合同/核验判定）",
                _file_name(v, "发票") or _file_name(v, "结算单"), 1,
                inv.get("quotes", {}).get("发票号码", ""),
                "USCC匹配" if inv.get("购买方税号") else "名称匹配（发票未含税号，需人工核对）",
                inv.get("购买方税号", ""))
        g_text = g_texts.get(customer) if customer else None
        rec("支持性文件数据", f"G{r}", "客户是否真实存在/规模匹配",
            g_text or "（留待人工判断）",
            "天眼查证据包（事实项自动+匹配项人工）" if g_text else "人工判断项",
            "客户核验.json" if g_text else "", "", "",
            "存在性=自动核验；匹配性=待人工复核" if g_text else "未自动判断",
            "" if g_text else "按人工判断要求，程序不下结论")
        if v.net_amount is not None:
            has_inv_amt = any(i.get("金额不含税") is not None
                              for i in (v.invoices or []))
            h_check = ("无发票可比（未核对）" if not has_inv_amt else
                       ("与发票不含税一致" if _net_ok(v) else "与发票不一致，需复核"))
            rec("支持性文件数据", f"H{r}", "结算单金额（不含税）", v.net_amount,
                f"推导（含税÷(1+税率)；{v.net_note}）",
                (v.settlement_file or _file_name(v, "结算单")), 1,
                f"售电公司收益 {fmt_money(st.get('售电公司收益'))}；大写：{st.get('大写原文','')}",
                h_check, f"结算单未列不含税；{v.net_note}")
        else:
            gap("支持性文件数据", f"结算单金额（H{r}）",
                "结算单已识别但未取到“售电公司收益”" if st else "未识别到结算单",
                "人工查看结算单原件")
        if st.get("统计期间"):
            rec("支持性文件数据", f"I{r}", "统计期间", st["统计期间"], "原文直取",
                _file_name(v, "结算单"), 1, st.get("标题", ""), "与结算单标题一致",
                st.get("结算单编号", ""))
        if v.attachment_text:
            rec("支持性文件数据", f"J{r}", "凭证附件内容", v.attachment_text, "附件清单+关键要素",
                v.directory.name, "", "", "附件文件存在", "")
        invs = invoice_summary(v)
        if invs["count"]:
            multi = invs["count"] > 1
            quotes = inv.get("quotes", {})
            k_quote = ("；".join(str(i.get("quotes", {}).get("发票号码", "")) for i in v.invoices
                                 if i.get("quotes", {}).get("发票号码")) or
                       quotes.get("发票号码", ""))
            for col, field, value, quote, note in [
                ("K", "发票号码", invs["nos_text"], k_quote,
                 (f"{invs['count']} 张发票号码拼接" if multi else
                  ("20位数字校验通过" if re.fullmatch(r"2\d{19}", str(inv.get("发票号码")))
                   else "位数异常"))),
                ("L", "发票日期", invs["dates"][0] if not multi and invs["dates"] else invs["dates_text"],
                 quotes.get("开票日期", ""), f"{invs['count']} 张日期拼接" if multi else "日期可解析"),
                ("M", "发票金额（不含税）", invs["net_total"],
                 "；".join(f"{i.get('发票号码')}:{i.get('金额不含税')}" for i in v.invoices
                           if i.get("金额不含税") is not None),
                 (f"{invs['count']} 张合计；单元格写 =a+b 公式" if multi else inv.get("金额校验", ""))),
                ("N", "发票金额（含税）", invs["gross_total"],
                 "；".join(f"{i.get('发票号码')}:{i.get('价税合计')}" for i in v.invoices
                           if i.get("价税合计") is not None),
                 (f"{invs['count']} 张合计；单元格写 =a+b 公式" if multi else inv.get("金额校验", ""))),
            ]:
                rec("支持性文件数据", f"{col}{r}", field, value,
                    "原文直取+求和" if multi else "原文直取（附件文本）",
                    _file_name(v, "发票"), 1, quote,
                    (note + "；引文未能逐字定位原行（数值经税率校验）"
                     if note and not quote else
                     ("引文未能逐字定位原行（数值经税率校验）" if not quote else note)),
                    "")
        elif invs["count"] and invs["net_total"] is None and invs["gross_total"] is None:
            gap("支持性文件数据", f"发票四要素（K{r}）",
                "识别到发票但金额三元组未解析（税率校验未通过或字段缺失）",
                "人工查看发票原件金额")
        else:
            gap("支持性文件数据", f"发票四要素（K{r}）", "未识别到发票", "人工查看附件原件")

        # ---- 核对（发票侧一律用合计；多张发票时逐张内部勾稽）
        gross = st.get("售电公司收益")
        inv_total_gross = invs["gross_total"] if invs["count"] else None
        inv_total_net = invs["net_total"] if invs["count"] else None
        inv_note = f"{invs['count']} 张发票合计" if invs["count"] > 1 else ""
        if gross is not None and inv_total_gross is not None:
            diff = round(gross - inv_total_gross, 2)
            checks.append({"item": f"{v.voucher} 结算单收益（含税）vs 发票价税合计" + (f"（{inv_note}）" if inv_note else ""),
                           "left": gross, "right": inv_total_gross, "diff": diff,
                           "conclusion": "一致" if abs(diff) < 0.02 else "不一致",
                           "note": "结算单“售电公司收益”与发票价税合计勾稽" + (f"；{inv_note}" if inv_note else "")})
        if v.net_amount is not None and inv_total_net is not None:
            diff = round(v.net_amount - inv_total_net, 2)
            checks.append({"item": f"{v.voucher} 结算单还原不含税 vs 发票不含税" + (f"（{inv_note}）" if inv_note else ""),
                           "left": v.net_amount, "right": inv_total_net, "diff": diff,
                           "conclusion": "一致" if abs(diff) < 0.02 else "不一致",
                           "note": "含税金额÷1.13；与发票“金额”栏比对" + (f"；{inv_note}" if inv_note else "")})
        for k_i, inv_x in enumerate((v.invoices or ([inv] if inv else [])), start=1):
            if None not in (inv_x.get("金额不含税"), inv_x.get("税额"), inv_x.get("价税合计")):
                left = round(inv_x["金额不含税"] + inv_x["税额"], 2)
                diff = round(left - inv_x["价税合计"], 2)
                tag = f"第{k_i}张" if invs["count"] > 1 else ""
                item_name = f"{v.voucher} 发票金额+税额 vs 价税合计"
                if tag:
                    item_name += f"（{tag}）"
                checks.append({"item": item_name,
                               "left": left, "right": inv_x["价税合计"], "diff": diff,
                               "conclusion": "一致" if abs(diff) < 0.02 else "不一致",
                               "note": "发票内部勾稽" + (f"；{tag}（{inv_x.get('发票号码')}）" if tag else "")})
        if revenue_amount is not None and inv_total_net is not None:
            diff = round(revenue_amount - inv_total_net, 2)
            checks.append({"item": f"{v.voucher} 凭证收入行金额 vs 发票不含税" + (f"（{inv_note}）" if inv_note else ""),
                           "left": revenue_amount, "right": inv_total_net, "diff": diff,
                           "conclusion": "一致" if abs(diff) < 0.02 else "不一致",
                           "note": "凭证分录收入行与发票金额勾稽" + (f"；{inv_note}" if inv_note else "")})
        # 合同乙方信用代码（合同OCR） vs 发票文本 —— 跨文档真核对
        cp = _contract_of(contracts, v.contract_name)
        contract_uscc = (cp.fields.get("购货单位信用代码").value
                         if cp and cp.fields.get("购货单位信用代码") else "")
        if contract_uscc:
            in_invoice = bool(inv.get("raw")) and squash(contract_uscc) in squash(inv["raw"])
            checks.append({"item": f"{v.voucher} 合同乙方信用代码 vs 发票文本",
                           "left": contract_uscc, "right": "发票含该信用代码" if in_invoice else "发票未含",
                           "diff": 0 if in_invoice else "—",
                           "conclusion": "一致" if in_invoice else "不一致",
                           "note": "合同乙方条款与发票购买方信息跨文档比对"})
        # 凭证摘要 vs 合同编号（有编号的合同才核对；摘要未载≠不一致）
        contract_no = (cp.fields.get("合同编号").value
                       if cp and cp.fields.get("合同编号") else "")
        summary = str(head.get("summary") or "")
        if contract_no and summary:
            hit = squash(contract_no) in squash(summary)
            checks.append({"item": f"{v.voucher} 凭证摘要 vs 合同编号",
                           "left": contract_no,
                           "right": "摘要载该编号" if hit else "摘要未载该编号",
                           "diff": 0 if hit else "—",
                           "conclusion": "一致" if hit else "摘要未载，归属待人工复核",
                           "note": "凭证摘要与合同编号的文档间勾稽"})
        if customer and v.net_amount is not None:
            customer_monthly.setdefault(customer, []).append(v.net_amount)
        # 凭证期间 vs 结算期间（解析失败不造假结论）
        period, st_period = head.get("period"), st.get("统计期间")
        if period and st_period:
            mm = re.search(r"(\d{4})年(\d{2})月", st_period)
            if mm and len(str(period)) >= 6 and str(period)[:6].isdigit():
                p_y, p_m = int(str(period)[:4]), int(str(period)[4:6])
                lag = (p_y - int(mm.group(1))) * 12 + p_m - int(mm.group(2))
                if lag == 0:
                    conclusion = "同月"
                elif lag > 0:
                    conclusion = f"结算期间早于凭证月份{lag}个月"
                else:
                    conclusion = f"结算期间晚于凭证月份{-lag}个月"
                checks.append({"item": f"{v.voucher} 凭证期间 vs 结算期间",
                               "left": period, "right": st_period, "diff": lag,
                               "conclusion": conclusion,
                               "note": "收入确认期间与结算期间的时序关系，关注跨期"})
            else:
                checks.append({"item": f"{v.voucher} 凭证期间 vs 结算期间",
                               "left": period, "right": st_period, "diff": "—",
                               "conclusion": "期间无法解析，需人工核对",
                               "note": "凭证期间或结算期间格式异常"})

    # ---- 客户核验附表
    for name in g_texts:
        entry = verifications.get(name) or {}
        monthly = (sum(customer_monthly.get(name, [])) / len(customer_monthly[name])
                   if customer_monthly.get(name) else None)
        expect_uscc = _expected_uscc(contracts, name, entry)
        customer_rows.extend(cv.evidence_rows(name, entry, expect_uscc, monthly))
    return records, checks, gaps, customer_rows


def _contract_of(contracts, name):
    for cp in contracts:
        if cp.name == name:
            return cp
    return contracts[0] if len(contracts) == 1 else None


def _expected_uscc(contracts, customer, verifications):
    for cp in contracts:
        f = cp.fields.get("购货单位名称")
        if f and f.value == customer and cp.fields.get("购货单位信用代码"):
            return cp.fields["购货单位信用代码"].value
    entry = verifications.get(customer) or {}
    return (entry.get("matched") or {}).get("creditCode") or None


def _file_name(v: VoucherPaper, kind: str) -> str:
    for f in support_files(v.directory):
        if kind == "发票" and "发票" in f.name:
            return f.name
        if kind == "结算单" and ("结算单" in f.name or "收入确认单" in f.name):
            return f.name
    return ""


def _net_ok(v: VoucherPaper) -> bool:
    from app.contract_paper import invoice_summary
    inv = invoice_summary(v)["net_total"]
    return v.net_amount is not None and inv is not None and abs(v.net_amount - inv) < 0.02


def _period_ok(head: dict) -> bool:
    bd, period = str(head.get("bookeddate") or ""), str(head.get("period") or "")
    return bool(bd and period and bd[:7] == f"{period[:4]}-{period[4:6]}")


# ---------------------------------------------------------------- 主流程
def _batch_dir(out_root: Path, prefix: str = "收入合同检查及真实性测试") -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H点%M分")
    n = 1
    while True:
        cand = out_root / f"{stamp}_{prefix}_批次{n}"
        if not cand.exists():
            return cand
        n += 1


def _query_date(entry: dict) -> str:
    queries = entry.get("queries") or []
    return max([str(q.get("retrieved_at") or "") for q in queries], default="")


def run(task_xlsx: Path, out_root: Path | None = None, ocr: str = "auto",
        keep_pages: bool | None = None, manual_path: Path | None = None,
        wide_root: bool = False) -> Path:
    if ocr and ocr != "auto":
        os.environ["GEG_OCR_DEVICE"] = ocr
    task_xlsx = Path(task_xlsx)
    params, contract_rows, voucher_rows, parse_warnings = parse_input(task_xlsx)
    params["__task_file__"] = str(task_xlsx)
    warnings: list[str] = list(parse_warnings)
    task_dir = task_xlsx.parent
    if keep_pages is not None:
        params["是否保留页面图"] = "是" if keep_pages else "否"

    # ---- 是/否参数值校验：填「对/嗯/ok」等词表外值会被静默当「否」，
    # 递归关掉=子目录合同静默漏检（2026-10-24 小白测试#2）——必须点破
    _YES = {"是", "y", "yes", "true", "1"}
    _NO = {"否", "n", "no", "false", "0"}
    for key in ("是否递归子目录", "是否调用天眼查核验客户", "是否保留页面图",
                "是否生成五步法分析"):
        v = params.get(key)
        if v is None:
            continue
        t = str(v).strip().lower()
        if t and t not in _YES and t not in _NO:
            _warn(warnings, f"参数「{key}」的值「{v}」不是 是/否，已按「否」处理"
                            f"——若是/否开关填错请改正后重跑")

    # ---- 防跑错文件：显眼打印本次任务文件与关键参数，并做新鲜度检查
    mt = datetime.fromtimestamp(task_xlsx.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    print("=" * 72, flush=True)
    print(f"本次任务文件：{task_xlsx.resolve()}", flush=True)
    print(f"任务文件最后修改：{mt}", flush=True)
    for key in ("合同文件路径", "合同文件夹路径", "凭证附件根目录", "凭证来源",
                "是否调用天眼查核验客户"):
        v = params.get(key)
        if v not in (None, ""):
            print(f"  {key} = {str(v)[:70]}", flush=True)
    recent = sorted((ROOT / "output").glob("*收入合同检查及真实性测试*"),
                    key=lambda d: d.stat().st_mtime)
    recent = [d for d in recent if d.is_dir()]
    if recent:
        newest = recent[-1]
        if task_xlsx.stat().st_mtime < newest.stat().st_mtime:
            _warn(warnings, f"任务文件（{mt}）比最近一次批次输出（{newest.name}，"
                            f"{datetime.fromtimestamp(newest.stat().st_mtime).strftime('%m-%d %H:%M')}）还旧——"
                            f"确认没有跑错文件！若你想跑的是刚填好的模板，请检查是否已保存，"
                            f"并核对上面打印的「本次任务文件」路径")
    print("=" * 72, flush=True)

    contracts_paths = discover_contracts(params, contract_rows, warnings, task_dir)
    if not contracts_paths:
        raise SystemExit("未发现合同文件：请填写「合同文件路径」或「合同文件夹路径」"
                         "（支持 PDF/图片，暂不支持 OFD）。\n"
                         "若你想跑的是以前的任务文件，历史文件在 合同检查功能项目区/批次数据/ 下；"
                         "若在填模板，请确认已保存（Excel 里按 Ctrl+S）。")

    out_root_raw = str(params.get("输出根目录") or "output").strip()
    if out_root:
        out_root_p = Path(out_root)
    else:
        p_out = Path(out_root_raw)
        out_root_p = p_out if p_out.is_absolute() else (ROOT / p_out)
    if not out_root_p.is_absolute() and (task_dir / out_root_raw).exists()             and (task_dir / out_root_raw).resolve() != out_root_p.resolve():
        _warn(warnings, f"任务文件旁存在同名目录 {task_dir / out_root_raw}，已忽略——"
                        f"输出一律按项目根解析：{out_root_p}")
    voucher_dirs, voucher_root = discover_vouchers(params, voucher_rows, warnings,
                                                   task_dir, out_root_p,
                                                   wide_root=wide_root)
    if not voucher_dirs:
        raise SystemExit("未发现凭证目录：请检查「凭证附件根目录」或「凭证来源」")

    heads, heads_file = load_heads(voucher_root) if voucher_root else ({}, "")
    # 无 sidecar（或 sidecar 缺字段）时，从批次内任务模板回退：不要求重连 VPN 重下
    tpl_heads, tpl_file = (load_template_heads(
        voucher_root, wanted={d.name for d in voucher_dirs}) if voucher_root else ({}, ""))
    # 模板「说明」列兼作凭证说明：即使 sidecar 已有卡片摘要，E 列也应优先用模板说明
    tpl_notes = {vn: str(h.get("summary") or "").strip()
                 for vn, h in (tpl_heads or {}).items()}
    tpl_notes = {k: v for k, v in tpl_notes.items() if v}
    head_meta: dict = {}
    if tpl_heads:
        heads, head_meta = merge_heads(heads, tpl_heads)
        print(f"  · 凭证头来源：sidecar={Path(heads_file).name if heads_file else '无'}；"
              f"任务模板回退={Path(tpl_file).name}（{len(tpl_heads)} 个凭证）", flush=True)
    manifest_meta = load_manifest_meta(voucher_root) if voucher_root else {}
    if manifest_meta:
        off = [f"{vno}({m['audit']})" for vno, m in manifest_meta.items()
               if m.get("audit") and not is_revenue_subject(m["audit"])]
        if off:
            _warn(warnings, f"产物清单中存在非收入科目的凭证（本功能针对主营业务/其他业务收入）："
                            f"{'、'.join(off[:8])}{'…' if len(off) > 8 else ''}——这些凭证仍会检查，请人工复核科目归属")
    if not heads:
        _warn(warnings, "未取得凭证日期/金额/说明：未找到 凭证头数据.json，"
                        "批次内任务模板也未提供序时账列。在「任务模板.xlsx」补"
                        "「总帐日期/发生额/说明」列后重跑本检查即可，无需重新下载。")
    elif not heads_file:
        _warn(warnings, f"未找到 凭证头数据.json；已从任务模板回退读取"
                        f"（{Path(tpl_file).name}，{len(tpl_heads)} 个凭证）；模板未填项留空。")

    manual: dict = {}
    manual_raw = str(params.get("人工判断文件") or "").strip() or (
        str(manual_path) if manual_path else "")
    if manual_raw:
        mp = _resolve(manual_raw, task_dir)
        if not mp.exists():
            _warn(warnings, f"人工判断文件不存在，相关栏将留“待人工确认”：{mp}")
        else:
            try:
                raw = json.loads(mp.read_text(encoding="utf-8"))
                manual = raw.get("contracts", raw) if isinstance(raw, dict) else {}
            except Exception as e:
                _warn(warnings, f"人工判断文件解析失败（{type(e).__name__}: {e}），按未提供处理：{mp}")

    verify_enabled = _flag(params, "是否调用天眼查核验客户", "否")
    verify_path = cv.find_verification_file(task_xlsx, params, ROOT) if verify_enabled else None
    verifications = cv.load(verify_path)
    if verify_enabled and not verifications:
        _warn(warnings, "天眼查核验已开启但未找到可用的 客户核验.json（自动降级为人工判断；"
                        "运行后会生成核验工作单）")

    out = _batch_dir(out_root_p)
    for sub in ("01_合同原文_md", "02_凭证附件原文_md", "03_检查底稿", "04_取数溯源"):
        (out / sub).mkdir(parents=True, exist_ok=True)
    print(f"批次输出：{out}")
    print(f"合同 {len(contracts_paths)} 份；凭证 {len(voucher_dirs)} 张")

    name_by_path = {str(_resolve(r["path"], task_dir).resolve()).lower(): r.get("name", "")
                    for r in contract_rows if r.get("name")}
    contract_objs: list[ContractPaper] = []
    used_names: set[str] = set()
    for i, p in enumerate(contracts_paths, start=1):
        params["__contract_name__"] = name_by_path.get(str(p.resolve()).lower(), "")
        try:
            cp = process_contract(i, p, out, params, manual, warnings)
        except Exception as e:
            _warn(warnings, f"合同处理失败，已跳过：{p.name}（{type(e).__name__}: {e}）")
            continue
        if cp.name in used_names:
            cp.name = f"{cp.name}（{p.stem}）"
        used_names.add(cp.name)
        contract_objs.append(cp)
        print(f"  ✓ 合同 {cp.name}（{cp.ctype}）")
    if not contract_objs:
        raise SystemExit("所有合同处理失败，无法生成底稿。请查看上方告警。")

    voucher_objs: list[VoucherPaper] = []
    for d in voucher_dirs:
        try:
            v = process_voucher(d, heads.get(d.name, {}), out, warnings)
        except Exception as e:
            _warn(warnings, f"凭证处理失败，已跳过：{d.name}（{type(e).__name__}: {e}）")
            continue
        voucher_objs.append(v)
        print(f"  ✓ 凭证 {d.name}")
    if not voucher_objs:
        raise SystemExit("所有凭证处理失败，无法生成底稿。请查看上方告警。")

    # ---- 合同-凭证匹配：手工对应凭证号 → 单合同 → 发票购买方 vs 合同相对方
    explicit: dict[str, list[str]] = {}
    for row in contract_rows:
        if row.get("vouchers"):
            key_path = _relocate(_resolve(row["path"], task_dir), task_dir, warnings)
            explicit[str(key_path.resolve()).lower()] = re.split(
                r"[、,，;；\s]+", row["vouchers"])
    mapping: dict[str, ContractPaper] = {}
    if len(contract_objs) == 1:
        for v in voucher_objs:
            mapping[v.voucher] = contract_objs[0]
    else:
        for cp in contract_objs:
            for vno in explicit.get(str(cp.path.resolve()).lower(), []):
                mapping[vno] = cp
        for v in voucher_objs:
            if v.voucher in mapping:
                continue
            raw_inv = squash(v.invoice.get("raw") or "")
            # ① 凭证摘要 载 合同编号 → 唯一命中
            by_no = [cp for cp in contract_objs
                     if cp.fields.get("合同编号") and squash(str(cp.fields["合同编号"].value)) in raw_inv]
            if len(by_no) == 1:
                mapping[v.voucher] = by_no[0]
                continue
            # ② 合同相对方名称出现在发票文本 → 候选
            cands = [cp for cp in contract_objs
                     if cp.fields.get("购货单位名称")
                     and squash(str(cp.fields["购货单位名称"].value)) in raw_inv]
            if not cands:
                _warn(warnings, f"凭证 {v.voucher} 未匹配到合同（发票文本未含任何合同相对方）")
                continue
            if len(cands) == 1:
                mapping[v.voucher] = cands[0]
                continue
            # ③ 名称歧义（同一相对方多份合同）：按合同生效期间归集——
            #    取“签约日期 ≤ 凭证记账日期”的最新一份；都晚于记账日期则归签约最早的一份
            bd = (v.head or {}).get("bookeddate") or ""
            bd_v = re.sub(r"\D", "", str(bd))[:8]
            signed = []
            for cp in cands:
                sd = cp.fields.get("签约日期")
                sd_v = sd.value.isoformat().replace("-", "") if sd and getattr(sd.value, "isoformat", None) else ""
                signed.append((cp, sd_v))
            effective = [(cp, sv) for cp, sv in signed if not sv or not bd_v or sv <= bd_v]
            pool = effective if effective else sorted(signed, key=lambda x: x[1] or "9999")
            pool.sort(key=lambda x: x[1] or "0000")
            mapping[v.voucher] = pool[-1][0] if effective else pool[0][0]
            if len(cands) > 1:
                _warn(warnings, f"凭证 {v.voucher} 相对方有 {len(cands)} 份合同，"
                                f"按生效期间归集至「{mapping[v.voucher].name}」，请人工复核")
    for v in voucher_objs:
        cp = mapping.get(v.voucher)
        v.contract_name = cp.name if cp else "未匹配（需人工关联）"
        v.contract_party = (cp.fields["购货单位名称"].value
                            if cp and cp.fields.get("购货单位名称") else "")
        # 发票买卖方判定：期望主体来自合同字段或客户核验，绝不硬编码
        buyer_uscc = ""
        buyer_name = v.contract_party
        if cp and cp.fields.get("购货单位信用代码"):
            buyer_uscc = cp.fields["购货单位信用代码"].value
        if not buyer_uscc and buyer_name:
            entry = verifications.get(buyer_name) or {}
            buyer_uscc = (entry.get("matched") or {}).get("creditCode") or ""
        meta = manifest_meta.get(v.voucher) or {}
        seller = (meta.get("company") or (v.head or {}).get("company")
                  or _company_of(v.directory))
        resolve_party(v.invoice, buyer_name=buyer_name, buyer_uscc=buyer_uscc,
                      seller_name=seller)

    note_by_vno = {r["voucher"]: r.get("note", "") for r in voucher_rows}
    for v in voucher_objs:
        # 凭证说明优先级：sidecar/任务文件 D 列「凭证说明」> 任务模板「说明」列（兼作）
        side_note = str((v.head or {}).get("user_note") or "").strip()
        task_note = note_by_vno.get(v.voucher, "")
        tpl_note = tpl_notes.get(v.voucher, "")
        v.user_note = resolve_user_note(v.head, task_note, tpl_note)
        if v.user_note and not side_note and not task_note and tpl_note:
            head_meta.setdefault(v.voucher, {})["user_note"] = "template_summary"
    for cp in contract_objs:
        cp.voucher_nos = [v.voucher for v in voucher_objs if v.contract_name == cp.name]

    # ---- 客户核验（可选，自动降级）
    g_texts: dict[str, str] = {}
    if verify_enabled:
        all_names = cv.customer_names(voucher_objs)
        missing = [n for n in all_names if n not in verifications]
        if missing:
            wl = cv.worklist_md(out / "04_取数溯源" / "客户核验工作单.md",
                                [{"name": n,
                                  "uscc": _expected_uscc(contract_objs, n, verifications)}
                                 for n in missing],
                                provider_note="tianyancha-mcp（仅 ZCode 可用）")
            _warn(warnings, f"{len(missing)} 个客户未核验，G 列保持人工判断；工作单已生成：{wl.name}")
        monthly: dict[str, list[float]] = {}
        for v in voucher_objs:
            cust = v.invoice.get("购买方名称") or v.contract_party
            if cust and v.net_amount is not None:
                monthly.setdefault(cust, []).append(v.net_amount)
        for n in all_names:
            entry = verifications.get(n)
            if not entry:
                continue
            text = cv.g_summary(entry, _expected_uscc(contract_objs, n, entry),
                                (sum(monthly[n]) / len(monthly[n]) if monthly.get(n) else None),
                                query_date=_query_date(entry))
            if text:
                g_texts[n] = text
        if g_texts:
            print(f"  ✓ 客户核验：{len(g_texts)}/{len(all_names)} 已合并进底稿")

    records, checks, gaps, customer_rows = build_records_and_gaps(
        contract_objs, voucher_objs, manual, heads_file, warnings, g_texts, verifications,
        head_meta=head_meta, template_file=tpl_file)

    paper_name = f"收入合同检查底稿_{out.name.split('_')[-1]}.xlsx"
    tpl_raw = str(params.get("底稿模板路径") or "").strip()
    tpl_path = _resolve(tpl_raw, task_dir) if tpl_raw else DEFAULT_TEMPLATE
    if tpl_raw and not tpl_path.exists():
        # 模板被移动/任务文件被归档：按文件名在任务目录及其父目录回退
        for cand_dir in (task_dir, task_dir.parent, ROOT / "合同检查功能项目区"):
            hit = cand_dir / tpl_path.name
            if hit.exists():
                _warn(warnings, f"底稿模板路径已失效（{tpl_path}），自动改用：{hit}")
                tpl_path = hit
                break
    if not tpl_path.exists():
        _warn(warnings, f"底稿模板不存在，改用默认模板：{DEFAULT_TEMPLATE}")
        tpl_path = DEFAULT_TEMPLATE
    paper_path = fill_paper(tpl_path, out / "03_检查底稿" / paper_name,
                            contract_objs, voucher_objs, records, checks, gaps, manual,
                            FIVE_STEP_REF.as_posix() if FIVE_STEP_REF.exists() else "",
                            g_texts=g_texts, customer_rows=customer_rows,
                            five_step_enabled=_flag(params, "是否生成五步法分析", "是"))

    idx = ["# 批次支持性文件索引", "", f"- 凭证根目录：{voucher_root}", f"- 凭证数：{len(voucher_objs)}", ""]
    for v in voucher_objs:
        files = support_files(v.directory)
        idx.append(f"- [{v.voucher}]({v.voucher}_附件原文.md)（{v.contract_name}）— "
                   + "、".join(f.name for f in files))
    (out / "02_凭证附件原文_md" / "00_索引.md").write_text("\n".join(idx), encoding="utf-8")

    (out / "04_取数溯源" / "五步法分析.md").write_text(
        "# 五步法分析\n\n" + "\n\n".join(
            f"## {cp.name}（{cp.ctype}）\n\n" + "\n\n".join(
                f"### {s['step']}\n**结论**：{s['conclusion']}\n\n**依据**：{s['basis']}\n\n"
                f"**不确定性**：{s['uncertainty']}\n\n**准则依据**：{s['source']}\n\n"
                f"**复核**：{s['review']}" for s in cp.five_steps)
            for cp in contract_objs), encoding="utf-8")

    (out / "04_取数溯源" / "未记载事项.md").write_text(
        "\n".join(["# 未记载事项清单", "",
                   "> 铁律：未记载的事项诚实跳过不填；下表列出全部留空项与补齐路径。", "",
                   "| 序号 | 工作表 | 字段/单元格 | 原因 | 建议补齐来源 |", "|---|---|---|---|---|"]
                  + [f"| {i} | {g['sheet']} | {g['field']} | {g['reason']} | {g['suggest']} |"
                     for i, g in enumerate(gaps, 1)]), encoding="utf-8")

    (out / "04_取数溯源" / "取数溯源.json").write_text(
        json.dumps({"records": records, "checks": checks, "gaps": gaps,
                    "warnings": warnings}, ensure_ascii=False, indent=1, default=str),
        encoding="utf-8")

    manifest = {
        "batch": out.name,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "task": task_xlsx.as_posix(),
        "customer_verify": {"enabled": verify_enabled, "file": str(verify_path or ""),
                            "merged": sorted(g_texts)},
        "contracts": [{"file": cp.path.name, "name": cp.name, "type": cp.ctype,
                       "pages": cp.pages, "vouchers": cp.voucher_nos} for cp in contract_objs],
        "vouchers": [{"voucher": v.voucher, "contract": v.contract_name,
                      "head": v.head} for v in voucher_objs],
        "paper": paper_path.name,
        "five_step_enabled": _flag(params, "是否生成五步法分析", "是"),
        "records": len(records), "checks": len(checks), "gaps": len(gaps),
        "warnings": warnings,
    }
    (out / "_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=1),
                                        encoding="utf-8")
    print(f"完成：{paper_path}")
    print(f"溯源 {len(records)} 条 / 核对 {len(checks)} 项 / 未记载 {len(gaps)} 项")
    return out


def cmd_contract_template(args=None):
    from pathlib import Path as _P
    target = _P(args[1]) if args and len(args) > 1 else None
    if target is not None and Path(target).is_dir():
        # 传目录时拼默认文件名，避免模板生成到目录外面、文件名带 _新_时间戳
        target = Path(target) / "收入合同检查任务模板.xlsx"
    path = generate_template(target)
    print(f"模板已生成: {path}")


DEFAULT_TASKS = [
    ROOT / "收入合同检查任务模板.xlsx",
    ROOT / "合同检查功能项目区" / "收入合同检查任务模板.xlsx",   # 旧位置兼容
]


def _default_task() -> Path | None:
    for cand in DEFAULT_TASKS:
        if cand.exists():
            return cand
    return None


def _list_task_candidates() -> list[Path]:
    """找不到任务文件时给候选，避免 agent 乱翻旧文件。"""
    seen: list[Path] = []
    for base in (ROOT / "合同检查功能项目区", ROOT / "合同检查功能项目区" / "批次数据", ROOT):
        if base.exists():
            for f in sorted(base.glob("*.xlsx")):
                if "任务" in f.stem and f.name not in [x.name for x in seen]:
                    seen.append(f)
    return seen


def cmd_contract_check(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(prog="contract-check",
                                 description="收入合同检查及真实性测试")
    ap.add_argument("task", nargs="?", default=None,
                    help="任务文件（必填：填好的 收入合同检查任务模板.xlsx 副本）")
    ap.add_argument("--out", default=None, help="输出根目录（默认取模板「输出根目录」）")
    ap.add_argument("--ocr", default="auto", choices=["auto", "gpu", "cpu"])
    ap.add_argument("--manual", default=None, help="人工判断 JSON")
    ap.add_argument("--no-pages", action="store_true", help="不保留页面图")
    ap.add_argument("--wide-root", action="store_true",
                    help="允许凭证附件根目录横跨多个批次目录（默认拦截并提示收窄范围）")
    args = ap.parse_args(argv)
    if not args.task:
        # 防呆：不指定任务文件绝不直接开跑——默认模板可能残留上一次的参数，
        # 一旦是「系统下载」模式会直接登录财务系统（2026-10-24 评审 P0）
        print("!! 未指定任务文件。contract-check 需要显式给出你填好的任务文件，例如：")
        print("   python -m app.cli contract-check 收入合同检查任务模板.xlsx")
        print("当前可用的任务文件（按目录优先）：")
        for c in _list_task_candidates():
            print(f"  - {c}")
        return 1
    task = Path(args.task)
    if not task.exists():
        cands = _list_task_candidates()
        print(f"!! 任务文件不存在：{task}")
        if cands:
            print("当前可用的任务文件（按目录优先）：")
            for c in cands:
                print(f"  - {c}")
        return 1
    run(task, Path(args.out) if args.out else None, args.ocr,
        False if args.no_pages else None, Path(args.manual) if args.manual else None,
        wide_root=args.wide_root)
    return 0
