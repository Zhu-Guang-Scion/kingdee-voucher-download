# -*- coding: utf-8 -*-
"""客户核验（天眼查证据包，可选增强）。

分工与边界：
- 天眼查 MCP 工具只能在 ZCode 会话内由智能体调用，本模块（Python）不直连天眼查；
  它只做三件事：
    1) 生成「客户核验工作单」，告诉智能体查谁、查什么、按什么 schema 回填；
    2) 读取智能体回填的 `客户核验.json`；
    3) 把核验证据合并进底稿：G 列证据摘要 + 「客户核验」附表。
- 自动结论只限「真实存在」这类事实核对（登记状态 + 信用代码一致）；
  「客户规模与交易是否匹配」只输出证据与倾向，必须标注待人工复核。
- 合规：向天眼查只发送客户名称；联系电话/邮箱禁止写入任何产物；
  每条证据记录来源端点与查询时点。
- 降级：未开启开关、MCP 不可用、核验文件缺失或某客户未核验 →
  对应 G 列保持「（留待人工判断）」并生成工作单，不报错。

`客户核验.json` schema（智能体按此回填）：

{
  "version": "1.0",
  "provider": "tianyancha-mcp",
  "generated_at": "2026-10-22 03:41:40",
  "customers": {
    "客户全称": {
      "matched": {"name": "", "creditCode": "", "regStatus": "", "estiblishTime": "",
                   "legalPersonName": "", "companyOrgType": "", "regLocation": "",
                   "approvedTime": ""},
      "scale_evidence": {"staffNumRange": "", "socialStaffNum": null,
                          "socialStaffNum_source": "", "industry": "",
                          "businessScope_excerpt": "", "regCapital": "",
                          "regCapital_note": "", "tags": "", "tags_note": ""},
      "group_evidence": {"group_identified": false, "parent_hint": "",
                          "parent_hint_source": ""},
      "risk_evidence": {"self_risk": 0, "surrounding_risk": 0, "surrounding_note": "",
                         "history_risk": 0, "alerts": 0, "alerts_note": ""},
      "discrepancies": ["…"],
      "human_draft": {"scale_match": "倾向：…（待人工复核）"},
      "queries": [{"endpoint": "search_companies", "retrieved_at": "2026-10-22 03:41:25"}]
    }
  }
}
"""
from __future__ import annotations

import json
from datetime import date, datetime
from pathlib import Path

PLACEHOLDER = "（留待人工判断）"
VALID_STATUS = {"存续", "在业", "正常", "开业", "存续（在营、开业、在册）"}


def find_verification_file(task_file: Path, params: dict, root: Path) -> Path | None:
    explicit = str(params.get("客户核验文件") or "").strip()
    if explicit:
        p = Path(explicit)
        if not p.is_absolute():
            p = task_file.parent / p
        return p if p.exists() else None
    for cand in (task_file.parent / "客户核验.json", root / "合同检查功能项目区" / "客户核验.json"):
        if cand.exists():
            return cand
    return None


def load(path: Path | None) -> dict:
    if not path or not Path(path).exists():
        return {}
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return {}
    return data.get("customers", {}) if isinstance(data, dict) else {}


def customer_names(vouchers) -> list[str]:
    """按 发票购买方 > 合同相对方 的顺序取唯一客户名。"""
    names: list[str] = []
    for v in vouchers:
        for cand in (v.invoice.get("购买方名称"), v.contract_name and _contract_party(v)):
            if cand and cand not in names and cand != "未匹配（需人工关联）":
                names.append(cand)
    return names


def _contract_party(v) -> str:
    return getattr(v, "contract_party", "") or ""


def existence_check(entry: dict, expect_uscc: str | None) -> tuple[str, str]:
    """返回 (结论, 说明)。结论 ∈ {核验一致, 核验不一致, 未核验}。"""
    matched = entry.get("matched") or {}
    status = str(matched.get("regStatus") or "")
    uscc = str(matched.get("creditCode") or "")
    if not status and not uscc:
        return "未核验", ""
    if expect_uscc and uscc and uscc != expect_uscc:
        return "核验不一致", f"登记信用代码 {uscc} 与发票/合同 {expect_uscc} 不一致"
    if status and status not in VALID_STATUS:
        return "核验不一致", f"登记状态为「{status}」"
    return "核验一致", f"登记{status or '存续'}；信用代码{'与发票/合同一致' if uscc else '未返回'}"


def g_summary(entry: dict | None, expect_uscc: str | None,
              monthly_amount: float | None, query_date: str) -> str | None:
    """G 列证据摘要。无核验数据返回 None（调用方用占位符）。"""
    if not entry:
        return None
    level, exist_note = existence_check(entry, expect_uscc)
    if level == "未核验":
        return None
    matched = entry.get("matched") or {}
    scale = entry.get("scale_evidence") or {}
    group = entry.get("group_evidence") or {}
    risk = entry.get("risk_evidence") or {}
    lines = [f"真实存在：{level}（{exist_note}）"]
    org = matched.get("companyOrgType")
    if org:
        lines.append(f"主体性质：{org}" + (f"；负责人{matched.get('legalPersonName')}" if matched.get("legalPersonName") else ""))
    ev = []
    if scale.get("socialStaffNum") is not None:
        ev.append(f"参保{scale['socialStaffNum']}人"
                  + (f"（{scale['socialStaffNum_source']}）" if scale.get("socialStaffNum_source") else ""))
    if scale.get("staffNumRange"):
        ev.append(scale["staffNumRange"])
    if scale.get("industry"):
        ev.append(scale["industry"])
    if group.get("parent_hint"):
        ev.append(f"母公司：{group['parent_hint']}")
    if ev:
        lines.append("规模证据：" + "；".join(ev))
    if risk:
        rn = [f"自身{risk.get('self_risk', 0)}条"]
        surr = risk.get("surrounding_risk", 0)
        rn.append(f"周边{surr}条" + (f"（{risk['surrounding_note']}）" if risk.get("surrounding_note") else ""))
        lines.append("风险线索：" + "；".join(rn))
    if monthly_amount is not None:
        lines.append(f"规模对照：样本月均交易约{monthly_amount / 10000:,.1f}万元——匹配与否由人工判断")
    draft = (entry.get("human_draft") or {}).get("scale_match")
    if draft:
        lines.append(f"倾向：{draft}" if not str(draft).endswith("复核") and "人工复核" not in str(draft) else f"倾向：{draft}")
    else:
        lines.append("倾向：（留待人工复核）")
    for d in entry.get("discrepancies") or []:
        lines.append(f"差异提示：{d}")
    lines.append(f"依据：天眼查（第三方公开数据），查询时点{query_date}")
    return "\n".join(lines)


def evidence_rows(name: str, entry: dict, expect_uscc: str | None,
                  monthly_amount: float | None) -> list[dict]:
    """「客户核验」附表行。"""
    rows: list[dict] = []
    queries = entry.get("queries") or []
    ts_of = {}
    for q in queries:
        ts_of[str(q.get("endpoint"))] = str(q.get("retrieved_at") or "")
    query_date = max([q.get("retrieved_at", "") for q in queries], default="")

    def add(item, result, source, ts="", note=""):
        rows.append({"customer": name, "item": item, "result": result,
                     "source": source, "ts": ts, "note": note})

    level, exist_note = existence_check(entry, expect_uscc)
    matched = entry.get("matched") or {}
    add("真实存在（事实项，自动核验）", f"{level}；{exist_note}"
        + (f"；成立日期{matched['estiblishTime']}" if matched.get("estiblishTime") else ""),
        "search_companies / 基本信息档案", ts_of.get("search_companies", query_date))
    if matched.get("companyOrgType"):
        add("主体性质", matched["companyOrgType"], "基本信息档案",
            ts_of.get("get_company_basic_profile", query_date),
            "分公司口径下注册资本不适用" if "分公司" in str(matched["companyOrgType"]) else "")
    scale = entry.get("scale_evidence") or {}
    if scale:
        parts = []
        if scale.get("socialStaffNum") is not None:
            parts.append(f"参保{scale['socialStaffNum']}人"
                         + (f"（{scale['socialStaffNum_source']}）" if scale.get("socialStaffNum_source") else ""))
        if scale.get("staffNumRange"):
            parts.append(scale["staffNumRange"])
        if scale.get("industry"):
            parts.append(f"行业：{scale['industry']}")
        if scale.get("businessScope_excerpt"):
            parts.append(f"经营范围含：{scale['businessScope_excerpt']}")
        add("规模证据（判断项，留人工）", "；".join(parts), "基本信息档案/企业简介",
            ts_of.get("get_company_basic_profile", query_date),
            scale.get("tags_note", ""))
    group = entry.get("group_evidence") or {}
    if group:
        add("集团背景", (f"母公司线索：{group['parent_hint']}" if group.get("parent_hint")
                     else "天眼查集团库未归集该主体"),
            group.get("parent_hint_source") or "集团查询/风险总览",
            query_date, "分公司不进天眼查集团库，属正常")
    risk = entry.get("risk_evidence") or {}
    if risk:
        add("风险线索", f"自身{risk.get('self_risk', 0)}条；周边{risk.get('surrounding_risk', 0)}条；"
                        f"历史{risk.get('history_risk', 0)}条；预警{risk.get('alerts', 0)}条"
                        + (f"；{risk['surrounding_note']}" if risk.get("surrounding_note") else ""),
            "天眼风险总览", ts_of.get("get_risk_overview", query_date),
            "风险条数仅为线索，正式引用需回原始文书")
    if monthly_amount is not None:
        add("规模对照（本地计算）", f"样本月均交易约{monthly_amount / 10000:,.1f}万元",
            "本批次结算/发票数据", "", "仅对照用，匹配结论留人工")
    for d in entry.get("discrepancies") or []:
        add("差异提示", d, "天眼查 vs 合同原文", query_date, "建议核对原件")
    draft = (entry.get("human_draft") or {}).get("scale_match")
    if draft:
        add("倾向结论（待人工复核）", draft, "智能体草拟", query_date, "最终结论由项目组确定")
    return rows


def worklist_md(path: Path, customers: list[dict], provider_note: str) -> Path:
    """生成客户核验工作单（给 ZCode 智能体的任务说明）。"""
    lines = [
        "# 客户核验工作单（天眼查 · 可选增强）",
        "",
        "> 说明：天眼查 MCP 工具只能在 ZCode 会话内由智能体调用；",
        "> 本工作单由 contract-check 生成，智能体核验后按下方 schema 回填 `客户核验.json`，",
        "> 再重跑 contract-check 即可合并进底稿。非 ZCode 环境或 MCP 不可用时请跳过，",
        "> 底稿 G 列保持「（留待人工判断）」，不影响其他功能。",
        "",
        "## 铁律",
        "",
        "1. 只向天眼查发送客户名称；交易金额、凭证信息一律不出本地。",
        "2. 联系电话、邮箱等联系方式禁止写入核验结果与底稿。",
        "3. 事实项（登记状态、信用代码一致）可自动核验；",
        "   「规模与交易是否匹配」只写证据与倾向，必须以（待人工复核）结尾。",
        "4. 每个端点记录查询时间（retrieved_at）。",
        "",
        "## 待核验客户",
        "",
    ]
    for c in customers:
        lines.append(f"- {c['name']}"
                     + (f"（发票/合同信用代码：{c['uscc']}）" if c.get("uscc") else "（未取得信用代码）"))
    lines += [
        "",
        "## 建议端点",
        "",
        "1. `search_companies`：名称锚定，取 `creditCode / regStatus / estiblishTime`；",
        "   用信用代码与发票/合同比对（存在性自动核验）。",
        "2. `get_company_basic_profile`：主体性质、参保人数、行业、经营范围、规模标签；",
        "   注意分公司无注册资本、标签可能失真（如“小微企业”标签），只作证据不下结论。",
        "3. `get_group_info` / 风险总览的母公司条目：集团背景（分公司常不在集团库，如实记录）。",
        "4. `get_risk_overview`：自身/周边/历史/预警四档条数与要点；正式引用需回原始文书。",
        "",
        "## 回填 schema",
        "",
        "```json",
        json.dumps({"version": "1.0", "provider": "tianyancha-mcp",
                    "generated_at": "YYYY-MM-DD HH:MM:SS",
                    "customers": {"客户全称": {
                        "matched": {"name": "", "creditCode": "", "regStatus": "",
                                     "estiblishTime": "", "legalPersonName": "",
                                     "companyOrgType": "", "regLocation": "", "approvedTime": ""},
                        "scale_evidence": {"staffNumRange": "", "socialStaffNum": None,
                                            "socialStaffNum_source": "", "industry": "",
                                            "businessScope_excerpt": "", "regCapital": "",
                                            "regCapital_note": "", "tags": "", "tags_note": ""},
                        "group_evidence": {"group_identified": False, "parent_hint": "",
                                            "parent_hint_source": ""},
                        "risk_evidence": {"self_risk": 0, "surrounding_risk": 0,
                                           "surrounding_note": "", "history_risk": 0,
                                           "alerts": 0, "alerts_note": ""},
                        "discrepancies": ["发现与合同/发票不一致的地方，没有就留空数组"],
                        "human_draft": {"scale_match": "倾向：…（待人工复核）"},
                        "queries": [{"endpoint": "search_companies",
                                      "retrieved_at": "YYYY-MM-DD HH:MM:SS"}]
                    }}}, ensure_ascii=False, indent=2),
        "```",
        "",
        f"-provider：{provider_note}",
        "",
    ]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")
    return path
