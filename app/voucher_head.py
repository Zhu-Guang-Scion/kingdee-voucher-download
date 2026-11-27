# -*- coding: utf-8 -*-
"""凭证头 sidecar（output/<批次>/凭证头数据.json）。

「收入合同检查及真实性测试」需要每张凭证的 凭证日期/金额/摘要。
数据来源两条链（docs/收入合同检查及真实性测试_调研与实施方案.md §6）：
  1. 卡片 gl_voucher loadData → _parse_card_info（bookeddate/period/org_name，已解析）
  2. commonSearch(entries) 网格 → dataindex + 全行（摘要/借贷金额，由本模块解析）

sidecar schema:
{
  "batch": "20261022_批次6",
  "generated_at": "2026-10-22T...",
  "source": "download|backfill",
  "vouchers": {
    "1012026020004": {
      "company": "某公司名称",
      "period": "202602",
      "bookeddate": "2026-02-28",
      "summary": "……",
      "amount": 60000.00,
      "revenue_amount": 53000.00,
      "revenue_account": "主营业务收入_主营业务收入-电力销售_…",
      "currency": "CNY",
      "entry_count": 3,
      "source": "card+entries",
      "note": ""
    }
  }
}

铁律：摘要/金额取不到就留空并在 note 说明，绝不编造。sidecar 写失败不得影响
下载主流程（调用方 task.py 已 try/except）。
"""
import json
import re
import time
from datetime import datetime
from pathlib import Path

SIDE_NAME = "凭证头数据.json"
SHARD_PREFIX = "凭证头_part_"

# ---- entries 网格列名（2026-10-22 探针 research/probe_voucher_head.py 实测确认）----
# 实测 dataindex（54 列网格）关键列：
#   vdescription=13   凭证级摘要（每分录行重复同一值）
#   edescription=17   分录级摘要
#   debitlocamount=14 / creditlocamount=16   凭证级借贷合计（！每个分录行重复
#                     同一值 = 凭证金额，勿跨行累加；值形态 ["￥60,000.00", 60000.0]）
#   debitlocal=21 / creditlocal=22           分录级借/贷（合计=凭证金额，兜底用）
#   localcur=15 币别文本（"人民币元"）；currency=35
#   bookeddate=7      凭证日期（值形态 ["2026-02-13", "2026-02-13 00:00:00"]，取[0]；
#                     卡片 loadData 的 bookeddate 偶发为空，网格必有）
#   period_name=4     期间文本（"2026年2期"，卡片 period 缺失时兜底）
# 候选序列按实测优先级排列，未命中再走通用名。
SUMMARY_KEYS = ("vdescription", "edescription", "description", "summary",
                "abstract", "摘要")
# 凭证级借贷合计（每个分录行重复同一值 = 凭证金额；2026-10-22 实测确认）
VOUCHER_DEBIT_KEYS = ("debitlocamount", "vdebitamount", "totaldebit")
VOUCHER_CREDIT_KEYS = ("creditlocamount", "vcreditamount", "totalcredit")
# 分录级借贷（凭证级列缺失时按分录合计兜底）
DEBIT_KEYS = ("debitlocal", "debitamount", "amountdebit", "borrowamount",
              "debit", "借方金额")
CREDIT_KEYS = ("creditlocal", "creditamount", "amountcredit", "loanamount",
               "credit", "贷方金额")
AMOUNT_KEYS = ("amountlocal", "amount", "totalamount", "voucheramount", "金额")
CURRENCY_KEYS = ("localcur", "currency", "curr", "currency.name", "币别")
BOOKEDDATE_KEYS = ("bookeddate", "凭证日期")
PERIODNAME_KEYS = ("period_name", "period")
# 科目列（实测 account_fullname=20："主营业务收入_主营业务收入-电力销售_…"，含名+编号）
ACCOUNT_KEYS = ("account_fullname", "account_name", "accountnumber",
                "account_number", "account", "subject", "科目")
# 分录行摘要：优先分录级 edescription（实测=17），退凭证级 vdescription
LINE_SUMMARY_KEYS = ("edescription", "description", "summary", "摘要",
                     "vdescription")
# 收入科目识别（revenue_amount 口径：命中科目的贷方行）
REVENUE_ACCOUNT_KEYWORDS = ("主营业务收入", "其他业务收入")
CURRENCY_MAP = {"人民币": "CNY", "人民币元": "CNY", "美元": "USD", "港元": "HKD",
                "欧元": "EUR", "日元": "JPY"}


def _now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def sidecar_path(batch_dir) -> Path:
    """批次主 sidecar 路径：output/<批次>/凭证头数据.json。"""
    return Path(batch_dir) / SIDE_NAME


def shard_of(part_json) -> Path:
    """并发 worker 的 sidecar 分片：由 _part_w{i}.json 派生 凭证头_part_w{i}.json。

    worker 各写各的分片，父进程（parallel.py）合并为主文件，互不覆盖。
    """
    pj = Path(part_json)
    name = pj.name
    if name.startswith("_part_"):
        name = name[len("_part_"):]
    return pj.parent / (SHARD_PREFIX + name)


def new_doc(batch: str, source: str = "download") -> dict:
    return {"batch": str(batch), "generated_at": _now_iso(),
            "source": source, "vouchers": {}}


def read_doc(path) -> dict | None:
    """读 sidecar；不存在/损坏返回 None（调用方按新建处理并留日志）。"""
    p = Path(path)
    if not p.exists():
        return None
    try:
        doc = json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(doc, dict) or not isinstance(doc.get("vouchers"), dict):
        return None
    return doc


def write_doc(path, doc: dict) -> Path:
    """原子写（tmp + replace），读方永远拿不到半截 JSON。"""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(f".{p.name}.{os_pid()}.tmp")
    try:
        tmp.write_text(json.dumps(doc, ensure_ascii=False, indent=1),
                       encoding="utf-8")
        tmp.replace(p)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
    return p


def os_pid() -> int:
    import os
    return os.getpid()


_HEAD_FIELDS = ("company", "period", "bookeddate", "summary", "amount",
                "currency", "revenue_amount", "revenue_account", "entry_count",
                "source", "note", "user_note")


# 来源质量：卡片+分录 > 仅分录 > 仅卡片 > 任务模板序时账列
_SOURCE_RANK = {"card+entries": 4, "entries": 3, "card": 2, "template": 1, "": 0}


def merge_voucher(doc: dict, voucher_no: str, head: dict) -> dict:
    """单凭证字段级合并：新值非空才覆盖，且不让残缺后采降级已有质量。

    - summary/amount 等空值不覆盖；
    - entry_count<=0 不覆盖已有正数；
    - source/note 按来源质量排序（card+entries > entries > card > template），
      低质量后采不覆盖高质量来源及其备注；
    - **数据字段同样按来源质量门控**：低质量来源（如 template 手填）仅在
      现值为空时填补，绝不覆盖系统采集值——否则会出现“source 仍标
      card+entries、数值却是模板手填”的标签与数据脱节（2026-10-24 评审）。
      user_note 例外（用户口径内容，后写为准）。
    """
    v = doc["vouchers"].setdefault(str(voucher_no), {})
    old_rank = _SOURCE_RANK.get(str(v.get("source") or ""), 0)
    new_rank = _SOURCE_RANK.get(str(head.get("source") or ""), 0)
    downgrade = new_rank < old_rank
    from_template = str(head.get("source") or "") == "template"
    # 只对用户/模板确实提供的字段留痕（entry_count=0 之类的占位不算）
    track_tf = {"company", "bookeddate", "summary", "amount", "user_note"}
    tf = set(v.get("_template_fields") or [])
    for f in _HEAD_FIELDS:
        nv = head.get(f)
        if nv is None or nv == "":
            continue
        if f == "amount":
            try:
                nv = round(float(nv), 2)
            except (TypeError, ValueError):
                continue
        if f == "entry_count":
            try:
                nv = int(nv)
            except (TypeError, ValueError):
                continue
            try:
                old_n = int(v.get(f) or 0)
            except (TypeError, ValueError):
                old_n = 0
            if nv <= 0 and old_n > 0:
                continue
        if f in ("source", "note"):
            if downgrade:
                continue
            if from_template and f == "note" and tf and not nv:
                continue          # 模板字段仍在用时保留模板说明
        elif downgrade and f != "user_note" and v.get(f) not in (None, ""):
            # 低质量来源不覆盖已采集的数据字段
            continue
        v[f] = nv
        if f in track_tf:
            if from_template:
                tf.add(f)
            else:
                tf.discard(f)
    if tf:
        v["_template_fields"] = sorted(tf)
    else:
        v.pop("_template_fields", None)
    return v


def head_from_template(voucher_no: str, *, company: str = "", bookeddate: str = "",
                       amount: float | None = None, summary: str = "",
                       user_note: str = "", note: str = "") -> dict | None:
    """任务模板「序时账列」→ 凭证头（source=template）。

    只在模板确实提供了日期/金额/摘要/凭证说明时返回；3 列模板（仅公司+凭证号）
    返回 None——不产生空壳记录。取不到/非数字一律留空，绝不编造。
    """
    bd = _norm_date(bookeddate)
    period = ""
    m = re.match(r"^(\d{4})-(\d{2})-\d{2}$", bd)
    if m:
        period = f"{m.group(1)}{m.group(2)}"
    if not (bd or amount is not None or summary or user_note):
        return None
    head = {
        "company": company or "",
        "period": period,
        "bookeddate": bd,
        "summary": summary or "",
        "amount": round(float(amount), 2) if amount is not None else None,
        "currency": "",
        "entry_count": 0,
        "source": "template",
        "note": note or "来源：抽凭任务模板序时账列（未联网复核；模板未填的字段留空）",
        "user_note": user_note or "",
    }
    return head


def record_many(target, heads: dict[str, dict], source: str = "template") -> Path:
    """批量合并写入（一次读 + 一次原子写），模板头一次性落盘。"""
    target = Path(target)
    doc = read_doc(target)
    if doc is None:
        doc = new_doc(batch=target.parent.name, source=source)
    doc["generated_at"] = _now_iso()
    for vn, head in (heads or {}).items():
        merge_voucher(doc, vn, head)
    return write_doc(target, doc)


def record_voucher(target, voucher_no: str, head: dict, source: str = "download",
                   log=None) -> dict:
    """同 record，但返回**合并后**的该凭证 dict（日志/溯源取最终值用）。"""
    target = Path(target)
    doc = read_doc(target)
    if doc is None:
        if log and target.exists():
            log(f"凭证头 sidecar 损坏，已重建: {target.name}")
        doc = new_doc(batch=target.parent.name, source=source)
    doc["generated_at"] = _now_iso()
    merged = merge_voucher(doc, voucher_no, head)
    write_doc(target, doc)
    return dict(merged)


def record(target, voucher_no: str, head: dict, source: str = "download",
           log=None) -> Path:
    """把一个凭证头合并进目标 sidecar（单进程=批次主文件；worker=分片）。

    已有文件做增量合并；source 仅在新建文档时落值（后续更新保留首建来源，
    每个凭证的 head["source"] 才是逐凭证口径）。
    """
    target = Path(target)
    record_voucher(target, voucher_no, head, source=source, log=log)
    return target


def load_heads(batch_dir) -> dict:
    """读批次 sidecar → {凭证号: head_dict}；无文件/损坏返回 {}（旧产物兼容）。"""
    doc = read_doc(sidecar_path(batch_dir))
    return dict(doc["vouchers"]) if doc else {}


def merge_shards(batch_dir, unlink: bool = True) -> int:
    """合并 worker 分片 凭证头_part_w*.json → 主 sidecar，返回凭证数。

    与 parallel.py 合并 _part_w*.json 同一模式：先全部读入内存合并，主文件
    原子替换成功后才删分片（中途失败不丢数据）。
    """
    batch_dir = Path(batch_dir)
    main = sidecar_path(batch_dir)
    doc = read_doc(main)
    if doc is None:
        doc = new_doc(batch=batch_dir.name, source="download")
    shards = sorted(batch_dir.glob(SHARD_PREFIX + "*.json"))
    touched = False
    for sh in shards:
        sd = read_doc(sh)
        if not sd:
            continue
        for vn, head in sd.get("vouchers", {}).items():
            merge_voucher(doc, vn, head)
            touched = True
    if not touched:
        return len(doc["vouchers"])
    doc["generated_at"] = _now_iso()
    write_doc(main, doc)
    if unlink:
        for sh in shards:
            try:
                sh.unlink(missing_ok=True)
            except OSError:
                pass
    return len(doc["vouchers"])


# ================= entries 网格解析 =================
def _pick(dataindex: dict, keys) -> int | None:
    for k in keys:
        v = dataindex.get(k)
        if isinstance(v, int) and v >= 0:
            return v
    return None


def _num(v) -> float | None:
    """网格单元格值 → float；空/文本返回 None（不猜）。

    实测金额列值形态 ["￥60,000.00", 60000.0]（显示文本 + 原始数值）：
    列表时优先取里面的纯数值元素；兼容 "608716.97" / "￥608,716.97" 文本。
    """
    if isinstance(v, list):
        for x in v:                      # 先找纯数值元素（最可靠）
            if isinstance(x, (int, float)) and not isinstance(x, bool):
                return float(x)
        for x in reversed(v):            # 再从后往前试文本解析
            n = _num(x)
            if n is not None:
                return n
        return None
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").replace("￥", "").strip()
    if not re.fullmatch(r"-?\d+(?:\.\d+)?", s):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _cell(v) -> str:
    """单元格值 → 文本（兼容 [值, 名] 形态）。"""
    if v is None:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        s = f"{v:g}"
        return s
    if isinstance(v, list):
        for x in v:
            s = _cell(x)
            if s:
                return s
        return ""
    if isinstance(v, dict):
        for k in ("v", "value", "text", "name"):
            if k in v:
                s = _cell(v[k])
                if s:
                    return s
        return ""
    return str(v).strip()


def _norm_date(s: str) -> str:
    """实测 bookeddate 形态 ["2026-02-13", "2026-02-13 00:00:00"] → 取 [0]，
    统一为 YYYY-MM-DD（截掉时间部分）。"""
    s = (s or "").strip()
    if not s:
        return ""
    return s[:10] if re.match(r"^\d{4}-\d{2}-\d{2}", s) else s


def _norm_period(s: str) -> str:
    """期间文本兜底："2026年2期"/"202602" → "202602"。"""
    m = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*期", s or "")
    if m:
        return f"{m.group(1)}{int(m.group(2)):02d}"
    return re.sub(r"\D", "", s or "")[:6]


def _detect_revenue_line(lines: list) -> tuple:
    """从分录行识别不含税收入口径 → (revenue_amount, revenue_account, note)。

    1. 科目名含「主营业务收入/其他业务收入」且贷方>0 的行 → 贷方合计
       （多行命中时合计，科目去重「、」连接）；此为可靠口径，note 为空。
    2. 无科目名/未命中 → 取「贷方最大且摘要含 收入/电费」的行，note 标注
       「revenue_amount 为推测口径」。
    3. 再不行 → (None, "", "")，绝不编造。
    """
    matched = [l for l in lines
               if l.get("account")
               and any(k in l["account"] for k in REVENUE_ACCOUNT_KEYWORDS)
               and (l.get("credit") or 0) > 0]
    if matched:
        amount = round(sum(l["credit"] for l in matched), 2)
        accounts = []
        for l in matched:
            if l["account"] not in accounts:
                accounts.append(l["account"])
        return amount, "、".join(accounts), ""

    fallback = [l for l in lines
                if (l.get("credit") or 0) > 0
                and any(k in (l.get("summary") or "")
                        for k in ("收入", "电费"))]
    if fallback:
        best = max(fallback, key=lambda l: l["credit"])
        return (round(best["credit"], 2), best.get("account", ""),
                "revenue_amount 为推测口径（未匹配到收入科目，取贷方最大且"
                "摘要含收入/电费的行）")
    return None, "", ""


def parse_entries_grid(grid: dict | None, voucher_no: str = "") -> dict:
    """解析 commonSearch(entries) 网格 → 凭证头字段 + 分录行。

    grid = {"dataindex": {key: 列号}, "rows": [全行, ...]}（apiclient._last_grid）。
    返回：
      - summary：vdescription（凭证级，各分录行同值）；缺失退 edescription 拼接
      - amount：凭证级借贷合计列 debitlocamount/creditlocamount（每个分录行重复
        同一值，取首个 >0 行值，勿跨行累加）＝凭证含税合计；缺失退分录借方合计
      - lines：[{account, summary, debit, credit}]，科目取 account_fullname，
        行摘要优先分录级 edescription；debit/credit 为分录级原币借贷（可空）
      - revenue_amount/revenue_account：不含税收入口径——科目名含
        「主营业务收入/其他业务收入」的贷方行合计；无科目名时退「贷方最大且
        摘要含收入/电费」的行（revenue_note 标注推测口径）；再不行留空
      - bookeddate/period/currency/entry_count：见字段注释
    找不到列就返回空值——绝不编造。
    """
    out = {"summary": "", "amount": None, "currency": "", "entry_count": 0,
           "bookeddate": "", "period": "", "grid_keys": [], "lines": [],
           "revenue_amount": None, "revenue_account": "", "revenue_note": ""}
    if not isinstance(grid, dict):
        return out
    di = grid.get("dataindex") or {}
    rows = grid.get("rows") or []
    if not isinstance(di, dict) or not isinstance(rows, list) or not rows:
        return out
    out["grid_keys"] = sorted(str(k) for k in di.keys())

    c_sum = _pick(di, SUMMARY_KEYS)
    c_dr = _pick(di, DEBIT_KEYS)
    c_cr = _pick(di, CREDIT_KEYS)
    c_amt = _pick(di, AMOUNT_KEYS)
    c_cur = _pick(di, CURRENCY_KEYS)
    c_bd = _pick(di, BOOKEDDATE_KEYS)
    c_pd = _pick(di, PERIODNAME_KEYS)
    c_acct = _pick(di, ACCOUNT_KEYS)
    c_lsum = _pick(di, LINE_SUMMARY_KEYS)

    summaries = []
    for row in rows:
        if not isinstance(row, list):
            continue
        out["entry_count"] += 1
        if c_sum is not None and c_sum < len(row):
            s = _cell(row[c_sum])
            if s and s not in summaries:
                summaries.append(s)
        if c_cur is not None and c_cur < len(row) and not out["currency"]:
            cur = _cell(row[c_cur])
            if cur:
                out["currency"] = CURRENCY_MAP.get(cur, cur)
        if c_bd is not None and c_bd < len(row) and not out["bookeddate"]:
            out["bookeddate"] = _norm_date(_cell(row[c_bd]))
        if c_pd is not None and c_pd < len(row) and not out["period"]:
            out["period"] = _norm_period(_cell(row[c_pd]))

        def _col(col):
            if col is None or col >= len(row):
                return None
            return row[col]

        out["lines"].append({
            "account": _cell(_col(c_acct)),
            "summary": _cell(_col(c_lsum)),
            "debit": (lambda n: round(n, 2) if n is not None else None)(
                _num(_col(c_dr))),
            "credit": (lambda n: round(n, 2) if n is not None else None)(
                _num(_col(c_cr))),
        })
    out["summary"] = "；".join(summaries)
    out["revenue_amount"], out["revenue_account"], out["revenue_note"] = \
        _detect_revenue_line(out["lines"])

    # ---- 凭证金额 ----
    # 首选凭证级合计列（每分录行重复同值，取首个 >0 的行值即可，勿跨行累加）；
    # 缺失时退分录级借贷列合计（借方优先）。两侧都没有 → None（不编造）。
    c_vdr = _pick(di, VOUCHER_DEBIT_KEYS)
    c_vcr = _pick(di, VOUCHER_CREDIT_KEYS)

    def _first_pos(col):
        # 红字冲销凭证借贷合计均为负数——取首个**非零**值而非 >0
        #（批次19 4472026010179：-1,908,130.00 曾被判空）
        if col is None:
            return None
        for row in rows:
            if isinstance(row, list) and col < len(row):
                n = _num(row[col])
                if n is not None and n != 0:
                    return round(n, 2)
        return None

    vdr = _first_pos(c_vdr)
    vcr = _first_pos(c_vcr)
    if vdr is not None or vcr is not None:
        out["amount"] = vdr if vdr is not None else vcr
        if vdr is not None and vcr is not None and abs(vdr - vcr) > 0.01:
            out.setdefault("warn", f"凭证借贷合计不平: 借{vdr} 贷{vcr}")
    else:
        def _col_sum(col):
            if col is None:
                return 0.0, False
            total, hit = 0.0, False
            for row in rows:
                if isinstance(row, list) and col < len(row):
                    n = _num(row[col])
                    if n is not None:
                        total += n
                        hit = True
            return round(total, 2), hit

        dr_sum, dr_hit = _col_sum(c_dr)
        cr_sum, cr_hit = _col_sum(c_cr)
        if dr_hit and dr_sum != 0:
            out["amount"] = dr_sum
            if cr_hit and cr_sum != 0 and abs(dr_sum - cr_sum) > 0.01:
                out.setdefault("warn", f"分录借贷合计不平: 借{dr_sum} 贷{cr_sum}")
        elif cr_hit and cr_sum != 0:
            out["amount"] = cr_sum
    if out["amount"] is None and c_amt is not None:
        # 兜底：网格自带凭证金额列（单值，不合计；红字冲销为负——取非零）
        for row in rows:
            if isinstance(row, list) and c_amt < len(row):
                n = _num(row[c_amt])
                if n is not None and n != 0:
                    out["amount"] = round(n, 2)
                    break
    return out


def head_from_card(voucher_no: str, card_info: dict, grid: dict | None = None,
                   company: str = "") -> dict:
    """组装单凭证头：卡片元数据（bookeddate/period/org）+ entries 网格（摘要/金额）。

    凭证日期/期间：优先卡片 loadData，卡片缺失时用网格 bookeddate/period_name
    （实测 2026-10-22：卡片 bookeddate 偶发为空，网格必有）。
    - grid 可解析出摘要或金额 → source="card+entries"
    - 只有卡片数据 → source="card"，note 说明缺口
    - card_info 为空（UI 链路捕获失败）→ source="entries"（若网格有值）或整体留空
    """
    card_info = card_info or {}
    ent = parse_entries_grid(grid, voucher_no)
    head = {
        "company": _cell(card_info.get("org_name")) or (company or ""),
        "period": _norm_period(_cell(card_info.get("period"))) or ent["period"],
        "bookeddate": _norm_date(_cell(card_info.get("bookeddate")))
                       or ent["bookeddate"],
        "summary": ent["summary"],
        "amount": ent["amount"],
        "currency": ent["currency"],
        "revenue_amount": ent["revenue_amount"],
        "revenue_account": ent["revenue_account"],
        "entry_count": ent["entry_count"],
        "source": "",
        "note": "",
    }
    got_entries = bool(head["summary"] or head["amount"] is not None)
    if card_info and got_entries:
        head["source"] = "card+entries"
    elif card_info:
        head["source"] = "card"
        gap = []
        if not head["summary"]:
            gap.append("摘要")
        if head["amount"] is None:
            gap.append("金额")
        head["note"] = ("entries 网格未解析出" + "、".join(gap)
                        + "（可在任务模板补「总帐日期/发生额/说明」列后重跑检查）") if gap else ""
    elif got_entries:
        head["source"] = "entries"
        head["note"] = "卡片元数据缺失（bookeddate 以 sidecar 空值呈现）"
    else:
        head["note"] = "卡片与 entries 均未取得凭证头数据"
    if ent.get("warn"):
        head["note"] = "；".join(x for x in (head["note"], ent["warn"]) if x)
    if ent.get("revenue_note"):
        head["note"] = "；".join(x for x in (head["note"], ent["revenue_note"]) if x)
    return head


# ================= 已下载批次补采 =================
def backfill(batch_dir, creds_path=None, workers: int = 1, headless: bool = True,
             log_cb=print, keep_alive: int = 60) -> dict:
    """为已下载批次补采凭证头 → output/<批次>/凭证头数据.json。

    流程：解析批次内 任务模板.xlsx → 登录（GegSession，清 Cookie 全新会话）
    → 设置组织范围（嗅探 org_ids/list_pid/glhome_pid）→ 逐凭证 commonSearch
    → 开卡取 card_info.bookeddate → 解析 entries 网格摘要/金额 → 增量合并 sidecar。

    只新增/更新 JSON，不触碰附件、任务模板、输出产物清单。
    登录失败最多重试 1 次（合计 2 次）；凭据由 GegSession 读取，绝不写日志。

    workers>1 暂按单会话顺序执行（补采是读操作，速度不是瓶颈）。
    返回 {"ok": bool, "path": Path, "vouchers": n, "skipped": [...], "error": str}。
    """
    from .template import parse_task

    batch_dir = Path(batch_dir)
    if workers and int(workers) > 1:
        log_cb(f"backfill: workers={workers} 暂按单会话顺序执行")
    tpl = batch_dir / f"任务模板.xlsx"
    if not tpl.exists():
        tpls = sorted(batch_dir.glob("任务模板*.xlsx"))
        if not tpls:
            return {"ok": False, "path": sidecar_path(batch_dir), "vouchers": 0,
                    "skipped": [], "error": f"批次目录缺少任务模板: {batch_dir}"}
        tpl = tpls[0]
    params, items = parse_task(tpl)
    vouchers = sorted({it.voucher_no for it in items})
    company_of = {}
    for it in items:
        company_of.setdefault(it.voucher_no, it.company or "")
    log_cb(f"backfill: 批次 {batch_dir.name}，{len(vouchers)} 个凭证，"
           f"组织范围 {params.org_scope}")

    result = {"ok": False, "path": sidecar_path(batch_dir), "vouchers": 0,
              "skipped": [], "error": ""}
    heads = {}
    errors = []

    from . import voucher as V
    from .apiclient import CosmicSession, SessionExpired
    from .engine import GegSession

    def _log(msg):
        log_cb(msg)

    def _session(page):
        """登录后的会话准备：开列表 + 组织范围 + 嗅探，返回 CosmicSession。"""
        cs = CosmicSession(page)
        state = cs.prepare_sniff(page)
        V.open_voucher_list(page)
        union = set()
        for org in params.org_scope:
            prev = list(cs.org_ids)
            V.set_org_scope(page, org, include_children=params.include_children,
                            clear=True)
            t0 = time.time()
            while time.time() - t0 < 15:
                if cs.org_ids and cs.org_ids != prev:
                    break
                page.wait_for_timeout(500)
            union.update(cs.org_ids)
            _log(f"  · 组织范围 {org}: 捕获 {len(cs.org_ids)} 个 org.id")
        cs.org_ids = list(union) or cs.org_ids
        t0 = time.time()
        while time.time() - t0 < 45 and not (cs.list_pid and cs.glhome_pid
                                             and cs.org_ids):
            page.wait_for_timeout(500)
        missing = cs.finish_sniff()
        if missing:
            raise RuntimeError(f"会话嗅探缺失: {missing}")
        _log(f"  · 会话就绪 org_ids={len(cs.org_ids)} 个")
        return cs

    def _collect(cs, page):
        last_alive = time.time()
        for i, vn in enumerate(vouchers, 1):
            if keep_alive and time.time() - last_alive > keep_alive:
                try:
                    cs.ping()
                    last_alive = time.time()
                    _log("  · 保活请求成功")
                except Exception as e:
                    _log(f"  · 保活失败（继续）: {type(e).__name__}")
            try:
                cs.reset_card()
                vid, rows = cs.search_voucher(vn)
                if not vid:
                    result["skipped"].append(f"{vn}: 未查到凭证")
                    _log(f"  [{i}/{len(vouchers)}] {vn} 未查到凭证，跳过")
                    continue
                cs.open_card(vid, rows=rows)
                cinfo = cs.card_info
                grid = getattr(cs, "_last_grid", None) or None
                head = head_from_card(vn, cinfo, grid=grid,
                                      company=company_of.get(vn, ""))
                heads[vn] = head
                _log(f"  [{i}/{len(vouchers)}] {vn} bookeddate="
                     f"{head['bookeddate'] or '?'} period={head['period'] or '?'} "
                     f"amount={head['amount'] if head['amount'] is not None else '?'} "
                     f"revenue={head['revenue_amount'] if head['revenue_amount'] is not None else '?'} "
                     f"summary={bool(head['summary'])} source={head['source']}")
            except SessionExpired:
                raise
            except Exception as e:
                errors.append(f"{vn}: {type(e).__name__}: {e}")
                _log(f"  [{i}/{len(vouchers)}] {vn} 失败: {type(e).__name__}: {e}")

    attempts = 0
    max_attempts = 2          # 登录失败不反复重试（VPN/凭据/单点互踢）
    while attempts < max_attempts:
        attempts += 1
        try:
            with GegSession(headless=headless, creds_path=creds_path) as s:
                try:
                    s.ctx.clear_cookies()   # 全新会话：避免服务端残留已开卡片
                    _log("  · 已清除旧 Cookie（backfill 全新会话）")
                except Exception:
                    pass
                page = s.ensure_logged_in()
                _log("  · 已登录主控台")
                cs = _session(page)
                _collect(cs, page)
                break
        except SessionExpired as e:
            _log(f"  ⚠ 会话被挤出/超时（第 {attempts} 次）: {str(e)[:120]}")
            errors.append(f"会话超时(第{attempts}次): {str(e)[:80]}")
            if attempts >= max_attempts:
                result["error"] = "会话被挤出/超时，重试次数用尽（勿超 2 次）"
        except Exception as e:
            # 登录/准备阶段失败：最多再试 1 次
            _log(f"  ⚠ 登录/会话准备失败（第 {attempts} 次）: "
                 f"{type(e).__name__}: {e}")
            errors.append(f"登录/会话准备失败(第{attempts}次): "
                          f"{type(e).__name__}: {str(e)[:80]}")
            if attempts >= max_attempts:
                result["error"] = f"登录失败: {type(e).__name__}: {str(e)[:160]}"

    if heads:
        doc = read_doc(result["path"])
        if doc is None:
            doc = new_doc(batch=batch_dir.name, source="backfill")
        for vn, head in heads.items():
            merge_voucher(doc, vn, head)
        doc["generated_at"] = _now_iso()
        write_doc(result["path"], doc)
        result["vouchers"] = len(doc["vouchers"])
        result["ok"] = True
    if errors and not result["error"]:
        result["error"] = "；".join(errors[:10])
    _log(f"backfill 完成: ok={result['ok']} 凭证={result['vouchers']} "
         f"跳过={len(result['skipped'])} 错误={len(errors)} → {result['path']}")
    return result
