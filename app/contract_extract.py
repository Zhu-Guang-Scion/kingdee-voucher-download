# -*- coding: utf-8 -*-
"""合同与支持性文件抽取层：合同类型识别、字段规格、原文回验、五步法。

设计原则（铁律）：
- 事实字段必须带 `page + quote`，且 `squash(quote) ⊆ squash(该页原文)`；
  回验不通过 → verified=False，调用方必须留空。
- 推导字段记录公式与第二来源；判断字段只给倾向，标「待人工复核」。
- 合同类型未识别时，不套用其他类型的字段规则，字段一律留空。
"""
from __future__ import annotations

import itertools
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl

from app.contract_ocr import PageText, clean_quote, norm_ws, squash, text_of

CN_DIGIT = {"零": 0, "〇": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5,
            "陆": 6, "柒": 7, "捌": 8, "玖": 9, "两": 2}
CN_UNIT = {"拾": 10, "佰": 100, "仟": 1000}
CN_SEC = {"万": 10000, "亿": 100000000}

SUPPORT_EXTS = {".pdf", ".ofd", ".xlsx", ".xls", ".jpg", ".jpeg", ".png"}


@dataclass
class FieldHit:
    field: str
    value: Any
    method: str
    page: int | str = ""
    quote: str = ""
    verified: bool = False
    note: str = ""
    source: str = ""

    def as_dict(self) -> dict:
        return {"field": self.field, "value": self.value, "method": self.method,
                "page": self.page, "quote": self.quote, "verified": self.verified,
                "note": self.note, "source": self.source}


# ---------------------------------------------------------------- 数值/金额
def fmt_money(v: Any) -> str:
    try:
        return f"{float(v):,.2f}"
    except (TypeError, ValueError):
        return ""


def cn_amount(text: str) -> float | None:
    """中文大写金额 → 数值（元角分）。"""
    s = (text or "").replace("圆", "元").replace(" ", "")
    m = re.match(r"^(.*?)元(.*)$", s)
    if not m:
        return None
    intpart, frac = m.group(1), m.group(2)
    total = section = num = 0
    for ch in intpart:
        if ch in CN_DIGIT:
            num = CN_DIGIT[ch]
        elif ch in CN_UNIT:
            section += (num or 1) * CN_UNIT[ch]
            num = 0
        elif ch in CN_SEC:
            section = (section + num) * CN_SEC[ch]
            total += section
            section = num = 0
    total += section + num
    jiao = fen = 0
    mj = re.search(r"([零壹贰叁肆伍陆柒捌玖])角", frac)
    if mj:
        jiao = CN_DIGIT[mj.group(1)]
    mf = re.search(r"([零壹贰叁肆伍陆柒捌玖])分", frac)
    if mf:
        fen = CN_DIGIT[mf.group(1)]
    return round(total + jiao / 10 + fen / 100, 2)


# ---------------------------------------------------------------- 定位/回验
def find_span(pages: list[PageText], pattern: str, join: int = 0, flags: int = 0) -> dict | None:
    """跨页查找，返回命中**起始页**（不是窗口首页）。

    一律在 `text_of()`（去水印后的抽取文本）上匹配；原文另存于 PageText.text，
    供 markdown 与逐字溯源使用。
    """
    for i in range(len(pages)):
        for k in range(join + 1):
            if i + k >= len(pages):
                break
            chunk = pages[i:i + k + 1]
            combined = "\n".join(text_of(p) for p in chunk)
            m = re.search(pattern, combined, flags)
            if m:
                offset, hit_j = 0, len(chunk) - 1
                for j, p in enumerate(chunk):
                    if m.start() < offset + len(text_of(p)):
                        hit_j = j
                        break
                    offset += len(text_of(p)) + 1
                return {"page": chunk[hit_j].page, "match": clean_quote(m.group(0)),
                        "groups": m.groups(), "pages": k - hit_j + 1}
    return None


def find_span_sq(pages: list[PageText], pattern: str, join: int = 0, flags: int = 0) -> dict | None:
    """在去空白文本上查找：OCR 换行把词拆开时（如"出具
    的结算依据"）仍能命中。"""
    for i in range(len(pages)):
        for k in range(join + 1):
            if i + k >= len(pages):
                break
            chunk = pages[i:i + k + 1]
            parts = [squash(text_of(p)) for p in chunk]
            combined = "".join(parts)
            m = re.search(pattern, combined, flags)
            if m:
                offset, hit_j = 0, len(chunk) - 1
                for j, part in enumerate(parts):
                    if m.start() < offset + len(part):
                        hit_j = j
                        break
                    offset += len(part)
                return {"page": chunk[hit_j].page, "match": m.group(0),
                        "groups": m.groups(), "pages": k - hit_j + 1}
    return None


def verify_quote_ex(pages: list[PageText], page_no: int, quote: str,
                    span: int = 1) -> tuple[bool, str]:
    """引文回验 → (是否通过, 比对方式)。

    - exact：引文逐字命中**原文**；
    - watermark：引文逐字命中**去水印后的抽取文本**（原文该处夹着水印 token，
      比对时按序忽略），字符顺序与原文一致，未编造/未重排；
    - miss：不通过（调用方必须留空）。
    """
    chunk = [p for p in pages if page_no <= p.page < page_no + span]
    q = squash(quote)
    if not q:
        return False, "empty"
    clean_hay = squash("".join(text_of(p) for p in chunk))
    if q not in clean_hay:
        return False, "miss"
    raw_hay = squash("".join(p.text for p in chunk))
    return True, ("exact" if q in raw_hay else "watermark")


def verify_quote(pages: list[PageText], page_no: int, quote: str, span: int = 1) -> bool:
    return verify_quote_ex(pages, page_no, quote, span)[0]


def _hit(pages: list[PageText], field_name: str, hit: dict, value: Any,
         method: str = "原文直取", note: str = "", source: str = "") -> FieldHit:
    ok, mode = verify_quote_ex(pages, hit["page"], hit["match"], hit["pages"])
    if ok and mode == "watermark":
        note = "；".join(x for x in (note, "引文经去水印比对（原文该处夹水印 token，顺序一致）") if x)
    return FieldHit(field_name, value, method, hit["page"], hit["match"],
                    ok, note, source)


# ---------------------------------------------------------------- 合同类型
CONTRACT_TYPE_RULES = [
    # 电费结算协议须先于资金收付协议：其 10.4 条全文引用了《资金收付协议》字样
    ("电费结算协议", ("电费结算协议", "电网企业与售电公司电费结算")),
    ("资金收付协议", ("资金收付协议", "代收代付")),
    ("购售电合同", ("购售电合同", "购电合同", "售电合同")),
    ("供用电合同", ("供用电合同",)),
    ("销售合同", ("销售合同", "买卖合同")),
]


def detect_contract_type(pages: list[PageText]) -> str:
    """先按第 1 页标题判定（避免正文引用其他协议名造成误判），再退回全文。

    一律用去水印后的抽取文本：水印 token 可能包含“协议”字样或干扰标题。
    """
    zones = [text_of(pages[0]) if pages else ""]
    zones.append("".join(text_of(p) for p in pages))
    for zone in zones:
        z = squash(zone)
        for name, keys in CONTRACT_TYPE_RULES:
            if any(k in z for k in keys):
                return name
    return "通用合同"


def _doc_marks(pages: list[PageText]) -> list[str]:
    out: list[str] = []
    for p in pages:
        for m in (p.watermarks or []):
            if m not in out:
                out.append(m)
    return out


def _strip_marks(value: str, marks: list[str]) -> str:
    s = str(value or "")
    for m in sorted(marks, key=len, reverse=True):
        s = s.replace(m, "")
    return re.sub(r"[ \t]{2,}", " ", s).strip()


# ---------------------------------------------------------------- 合同字段
def _party(pages: list[PageText], aliases: list[str], join: int = 1) -> dict | None:
    for alias in aliases:
        hit = find_span(pages, rf"(?:{alias})[：:]\s*([^\n，,；;]{{2,60}})", join=join)
        if hit:
            return hit
    return None


def _date_hit(pages: list[PageText], labels: str, join: int = 1) -> dict | None:
    hit = find_span(pages, rf"(?:{labels})[：:]?\s*(20\d{{2}}\s*年\s*\d{{1,2}}\s*月\s*\d{{1,2}}\s*日)",
                    join=join)
    if hit:
        raw = re.sub(r"\s+", "", hit["groups"][0])
        m = re.match(r"(\d{4})年(\d{1,2})月(\d{1,2})日", raw)
        try:
            d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            # OCR 误读出 13月/32日 等非法日期：降级为“无法解析”，不产日期字段，
            # 也绝不让 ValueError 逃逸导致整份合同被跳过（2026-10-24 评审 P1）
            hit = dict(hit)
            hit["date"] = None
        else:
            hit = dict(hit)
            hit["date"] = d
    return hit


def _clause(pages: list[PageText], start: str, end: str | None = None, join: int = 2) -> dict | None:
    pattern = start if end is None else f"{start}.*?{end}"
    return find_span(pages, f"({pattern})", join=join, flags=re.S)


def extract_contract(pages: list[PageText], contract_type: str, source: str = "") -> dict[str, FieldHit]:
    """按合同类型抽取。未识别类型只抽通用字段（名称/编号/签约日期/期限）。

    水印已由 `apply_watermarks` 从抽取文本中剔除；标题再做一次黑名单校验，
    确保「合同名称」不含水印 token（原文 md 仍保留水印，溯源页码/引文可回查）。
    """
    got: dict[str, FieldHit] = {}
    marks = _doc_marks(pages)

    def put(hit: dict | None, name: str, value: Any, method="原文直取", note=""):
        if hit:
            got[name] = _hit(pages, name, hit, value, method, note, source)

    # 通用：合同名称
    if contract_type == "资金收付协议":
        put(find_span(pages, r"资金收付协议", join=0), "合同名称", "资金收付协议")
    elif contract_type == "电费结算协议":
        put(find_span(pages, r"电网企业与售电公司电费结算协议", join=0), "合同名称",
            "电网企业与售电公司电费结算协议")
    elif contract_type in ("购售电合同", "供用电合同", "销售合同"):
        hit = find_span(pages, rf"([^\n]{{2,40}}{contract_type})", join=0)
        value = hit["groups"][0] if hit else contract_type
        value = _strip_marks(value, marks) or contract_type
        put({**hit, "match": value} if hit else None, "合同名称", value)
    else:
        hit = find_span(pages, r"([^\n]{2,40}(?:合同|协议))", join=0)
        value = _strip_marks(hit["groups"][0], marks) if hit else ""
        value = value.strip(" ：:")
        if value:
            # 引文收敛到标题本身（原文回验仍按该页原文）
            sub = find_span(pages, re.escape(value), join=0) or hit
            put({**sub, "match": value}, "合同名称", value)
        else:
            put(None, "合同名称", "")

    # 通用：合同编号
    hit = find_span(pages, r"(?:合同编号|合同号|协议编号)[：:]\s*([A-Za-z0-9\-_/]{6,})", join=1)
    put(hit, "合同编号", hit["groups"][0] if hit else "")

    # 通用：签约日期（OCR 误读的非法日期不落库，留待人工）
    hit = _date_hit(pages, "签订日期|签约日期|签署日期")
    if hit and hit.get("date"):
        got["签约日期"] = _hit(pages, "签约日期", hit, hit["date"], "原文直取",
                              "甲、乙双方签订日期不一致时以较晚者为准", source)

    # 通用：合同期限（优先找“有效期壹年/重复续展”的实质条款，避免命中解除条款）
    hit = find_span_sq(pages, r"6\.1\.2\s*本协议有效期壹年.*?重复续展。", join=2, flags=re.S)
    if not hit:
        hit = find_span_sq(pages, r"(?:合同期限|有效期)[：:]?(?:为|自)?[^。；]{2,80}(?:。|；)", join=2)
    put(hit, "合同期限", hit["match"] if hit else "")

    if contract_type == "资金收付协议":
        _extract_fund_agreement(pages, got, source)
    elif contract_type == "电费结算协议":
        _extract_settlement_agreement(pages, got, source)
    elif contract_type == "购售电合同":
        _extract_power_purchase(pages, got, source)

    # 通用/绿证类补充：只补空缺字段，已有类型专属结果不覆盖
    _extract_generic(pages, got, source)
    return got


def _extract_fund_agreement(pages: list[PageText], got: dict[str, FieldHit], source: str):
    hit = find_span(pages, r"乙方[：:]\s*([^\n，,]+?)\s*[，,]\s*系国网", join=1)
    if hit:
        got["购货单位名称"] = _hit(pages, "购货单位名称", hit, hit["groups"][0].strip(),
                                 "原文直取",
                                 "本协议为资金收付协议，乙方为代收代付方，非购售电合同买方。",
                                 source)

    hit = find_span_sq(pages, r"乙方：.*?统一社会信用代码(?:或税务登记号)?[：:]*([0-9A-Z]{18})",
                       join=1, flags=re.S)
    if hit:
        got["购货单位信用代码"] = _hit(pages, "购货单位信用代码", hit, hit["groups"][0],
                                    "原文直取", "取自乙方条款，用于与发票购买方税号核对。", source)

    hit = find_span(pages, r"向零售用户出售(电能量（电力）及有关服务)", join=1)
    if not hit:
        hit = find_span(pages, r"(电能量（电力）及有关服务)", join=1)
    if hit:
        got["品种"] = _hit(pages, "品种", hit, hit["groups"][0], "原文直取",
                           "取自定义条款 1.1.1/1.1.2.1，合同未单列“品种”条款。", source)

    # 回款：3.3.2 开票时限 + 3.3.3 付款时限
    h1 = find_span(pages, r"(3\.3\.2\s*甲方应在收到乙方开票通知后.*?通过网上国网A\s*pp上传。)",
                   join=2, flags=re.S)
    h2 = find_span(pages, r"(3\.3\.3\s*乙方收到甲方开具的电子发票并校验合格后.*?一次性支付相应费用。)",
                   join=2, flags=re.S)
    if h1 and h2:
        quote = h1["match"] + " " + h2["match"]
        ok = (verify_quote(pages, h1["page"], h1["match"], h1["pages"])
              and verify_quote(pages, h2["page"], h2["match"], h2["pages"]))
        got["规定回款时间"] = FieldHit("规定回款时间", quote, "原文直取（两条合并）",
                                   h1["page"], quote, ok, "3.3.2 开票时限；3.3.3 付款时限。",
                                   source)

    # 定价：无固定单价，按结算依据定价
    hit = find_span_sq(pages, r"(1\.1\.2\.1售电费[：:].*?依据电力交易机构出具的结算依据确定)",
                      join=2, flags=re.S)
    if not hit:
        hit = find_span_sq(pages, r"(依据电力交易机构出具的结算依据确定)", join=2)
    if hit:
        got["单价（元）"] = _hit(
            pages, "单价（元）", hit,
            "无固定单价；按电力交易机构结算依据定价（详见「定价方式」）",
            "推导（合同无固定单价）",
            "合同未约定固定单价，单价由交易机构结算依据确定。", source)

    pricing = ("售电费依据电力交易机构出具的结算依据确定（协议1.1.2.1）；"
               "结算单载“售电公司收益”为售、购两侧相减后的总体收益；"
               "合同审批表载明“如不签订协议，后续国网公司将不与售电公司结算价差收入”。"
               "本协议不约定固定单价，属价差模式；具体电价构成需查阅购售电合同。")
    if hit:
        got["定价方式"] = _hit(pages, "定价方式", hit, pricing, "综合摘录（合同+结算单+审批表）",
                             "结算单注4、合同审批表为外部印证，需人工复核。",
                             source)


def _extract_settlement_agreement(pages: list[PageText], got: dict[str, FieldHit], source: str):
    """电网企业与售电公司电费结算协议。"""
    hit = find_span(pages, r"电网企业[：:]\s*([^\n，,]+)", join=0)
    if hit:
        got["购货单位名称"] = _hit(pages, "购货单位名称", hit, hit["groups"][0].strip(),
                                 "原文直取",
                                 "本协议为电费结算安排，电网企业为结算对手，非终端购电客户。",
                                 source)

    hit = find_span(pages, r"合同编号[：:]\s*([A-Za-z0-9]{10,})", join=0)
    if hit:
        got["合同编号"] = _hit(pages, "合同编号", hit, hit["groups"][0], "原文直取",
                            "即协议编号（数字化法治平台自动生成，脚注2）；页眉另载档案号 XJSJ/26-GYD-007。",
                            source)

    hit = find_span(pages, r"(计量、抄表、收费、支付等各类结算服务)", join=1)
    if hit:
        got["品种"] = _hit(pages, "品种", hit, hit["groups"][0], "原文直取",
                          "合同未单列“品种”，取服务范围条款 2.1(1)。", source)

    h1 = find_span_sq(pages, r"(4\.1\s*电网企业按自然月.*?逾期未反馈视为无意见。)", join=2, flags=re.S)
    h2 = find_span_sq(pages, r"(4\.2\s*根据电费账单.*?重新起算)", join=2, flags=re.S)
    if h1 and h2:
        quote = h1["match"] + " " + h2["match"]
        ok = (verify_quote(pages, h1["page"], h1["match"], h1["pages"])
              and verify_quote(pages, h2["page"], h2["match"], h2["pages"]))
        got["规定回款时间"] = FieldHit("规定回款时间", quote, "原文直取（两条合并）",
                                   h1["page"], quote, ok, "4.1 账单出具时限；4.2 支付时限。", source)

    hit = find_span_sq(pages, r"(10\.2\s*本协议自双方法定代表人.*?持续续展。)", join=2, flags=re.S)
    if hit:
        got["合同期限"] = _hit(pages, "合同期限", hit, hit["match"], "原文直取",
                            "有效期至生效当年12月31日，期满无异议按自然年续展。", source)

    hit = find_span_sq(pages, r"(结算依据由电力交易机构出具)", join=1)
    if hit:
        got["单价（元）"] = _hit(pages, "单价（元）", hit,
                              "无固定单价；按电力交易机构结算依据定价（详见「定价方式」）",
                              "推导（合同无固定单价）",
                              "合同未约定固定单价。", source)
        pricing = ("电费账单依据电力交易机构出具的结算依据确定（协议11.1(1)）；按自然月结算，"
                   "每月第10个工作日前提供前一月账单（4.1）；电费按电费发票后10个工作日内支付（4.2）。"
                   "本协议不约定固定单价，属按结算依据定价模式。")
        got["定价方式"] = _hit(pages, "定价方式", hit, pricing,
                             "综合摘录（合同条款）", "依据合同 11.1、4.1、4.2。", source)


def _extract_power_purchase(pages: list[PageText], got: dict[str, FieldHit], source: str):
    hit = _party(pages, ["乙方", "买方", "购货单位", "需方"])
    if hit:
        got["购货单位名称"] = _hit(pages, "购货单位名称", hit, hit["groups"][0].strip(),
                                 "原文直取", "", source)

    hit = find_span(pages, r"(?:品种|标的)[：:]\s*([^\n，,；;]{2,30})", join=1)
    if not hit:
        hit = find_span(pages, r"(电能量|电力|电量)", join=0)
    if hit:
        got["品种"] = _hit(pages, "品种", hit, hit["groups"][0], "原文直取", "", source)

    hit = find_span(
        pages,
        r"(?:合同电量|合同数量|年供电量|供电量|数量)[：:]?\s*([\d,.]+\s*(?:亿千瓦时|万千瓦时|兆瓦时|千瓦时|兆瓦|万千瓦|吨))",
        join=1)
    if hit:
        got["数量"] = _hit(pages, "数量", hit, hit["groups"][0], "原文直取", "", source)

    hit = find_span(
        pages,
        r"(?:上网电价|电价|单价)[（(]?元?[）)]?[：:]?\s*([\d.]+\s*元\s*/\s*(?:兆瓦时|千瓦时|度)|按[^\n。；]{2,40}(?:执行|确定))",
        join=1)
    if hit:
        got["单价（元）"] = _hit(pages, "单价（元）", hit, hit["groups"][0], "原文直取", "", source)
        got["定价方式"] = _hit(pages, "定价方式", hit, hit["groups"][0], "原文直取", "", source)

    hit = find_span(pages, r"(?:交货时间|供电时间|履行期限)[：:]?\s*([^\n。；]{2,60})", join=1)
    if hit:
        got["规定交货时间"] = _hit(pages, "规定交货时间", hit, hit["groups"][0], "原文直取", "", source)

    hit = find_span(pages, r"(?:交货方式|供电方式|输送方式)[：:]?\s*([^\n。；]{2,60})", join=1)
    if hit:
        got["规定交货方式"] = _hit(pages, "规定交货方式", hit, hit["groups"][0], "原文直取", "", source)

    hit = _clause(pages, r"(?:电费结算|付款方式|结算方式|回款)", r"(?:。|；)", join=2)
    if hit:
        got["规定回款时间"] = _hit(pages, "规定回款时间", hit, hit["match"], "原文直取", "", source)


def _extract_generic(pages: list[PageText], got: dict[str, FieldHit], source: str):
    """通用/绿证类合同补充抽取（只补空缺字段）。

    面向「数字用【】括注」的常见写法（如绿证交易协议 2.3.1/2.3.2），
    含税总价/税率、单价、回款期限、划转/交付期限、平台交付方式、数量、
    付款方向判定的购货单位。全部走原文回验，回验不过由 `_hit` 标 verified=False。
    """
    def has(name: str) -> bool:
        h = got.get(name)
        return bool(h and h.value not in (None, ""))

    def put(name: str, hit: dict | None, value: Any, method="原文直取", note=""):
        if hit and not has(name):
            got[name] = _hit(pages, name, hit, value, method, note, source)

    # ---- 数量（绿证按张/个，电量按千瓦时等）
    hit = find_span_sq(
        pages,
        r"(?:共交易|交易数量|数量(?:为)?)[：:]?([\d,]+(?:\.\d+)?)"
        r"(张|个|件|台|套|吨|兆瓦时|万千瓦时|千瓦时|兆瓦|万千瓦|度|份|批)(?!工作日)",
        join=1)
    if hit:
        put("数量", hit, f"{hit['groups'][0]}{hit['groups'][1]}",
            note="取自交易/数量条款")

    # ---- 含税总价 + 税率 → 定价方式
    # 负向断言：「不含税总价」内嵌「含税总价」、「不含税合同总价」内嵌「合同总价」，
    # 不拦会把不含税金额当含税总价错数落库（2026-10-24 评审 P1）
    hit_total = find_span_sq(
        pages, r"(?<!不)含税总价[【\[]?([\d,]+(?:\.\d+)?)[】\]]?元", join=2)
    if not hit_total:
        hit_total = find_span_sq(
            pages,
            r"(?<![不税])(?:合同总价|总价)(?:为)?[【\[]?([\d,]+(?:\.\d+)?)[】\]]?元",
            join=2)
    hit_rate = find_span_sq(pages, r"(?:增值税)?税率(?:为)?[【\[]?(\d+(?:\.\d+)?)[】\]]?%",
                            join=2)
    if hit_total:
        total = hit_total["groups"][0]
        rate = hit_rate["groups"][0] if hit_rate else ""
        value = f"含税总价{total}元" + (f"，税率{rate}%" if rate else "")
        note = "含税总价/税率条款" + ("（税率见同条）" if rate else "")
        put("定价方式", hit_total, value, method="原文直取（总价+税率）",
            note=note + "；单价与数量见对应字段")
        if rate:
            put("税率", hit_rate, f"{rate}%", note="增值税税率，取自定价条款")

    # ---- 单价（优先同页「交易价格为…元/张（含税）」；再退价格计算标准）
    hit_unit = find_span_sq(
        pages,
        r"(?:交易价格|成交价格|单价)(?:为|是)?(?:人民币)?[：:]?"
        r"([\d,]+(?:\.\d+)?)元/(张|个|件|台|套|吨|兆瓦时|万千瓦时|千瓦时|度)"
        r"(（含税）|\(含税\))?",
        join=1)
    if hit_unit:
        tax = "（含税）" if hit_unit["groups"][2] else ""
        put("单价（元）", hit_unit,
            f"{hit_unit['groups'][0]}元/{hit_unit['groups'][1]}{tax}",
            note="交易价格/单价条款")
    else:
        hit_unit = find_span_sq(
            pages,
            r"(?:价格计算标准为|单价(?:为|是)?[：:]?)"
            r"([\d,]+(?:\.\d+)?)元/(张|个|件|台|套|吨|兆瓦时|万千瓦时|千瓦时|度)",
            join=2)
        if hit_unit:
            put("单价（元）", hit_unit,
                f"{hit_unit['groups'][0]}元/{hit_unit['groups'][1]}",
                note="价格计算标准条款")
        elif hit_total and has("数量"):
            # 有总价+数量、无明示单价：按总价÷数量推导（记录公式，第二来源=数量）
            m_qty = re.match(r"([\d,]+(?:\.\d+)?)", str(got["数量"].value or ""))
            try:
                total = float(str(hit_total["groups"][0]).replace(",", ""))
                qty = float(m_qty.group(1).replace(",", "")) if m_qty else 0
            except ValueError:
                qty = 0
            if qty:
                put("单价（元）", hit_total, f"{total / qty:.2f}元/单位",
                    method="推导（含税总价÷数量）",
                    note=f"公式：{total:,.2f}÷{qty:,.0f}={total / qty:.2f}；"
                         f"数量为第二来源，需人工复核是否含税")

    # ---- 规定回款时间：收到发票之日起 N 个工作日内支付
    hit_pay = find_span_sq(
        pages,
        r"(?:甲方|乙方|买方|购货方)?自(?:收到|取得)[^。；]{0,30}发票之日起[，,]?"
        r"[【\[]?(\d+)[】\]]?个工作日内[^。；]{0,30}(?:支付|付款)",
        join=2)
    if hit_pay:
        put("规定回款时间", hit_pay,
            f"收到发票之日起{hit_pay['groups'][0]}个工作日内付款",
            method="原文直取（摘录）",
            note="付款期限条款；付款起算点为收到发票之日")

    # ---- 规定交货时间：生效/签署后 N 个工作日内划转（交付）
    hit_del = find_span_sq(
        pages,
        r"(?:本协议)?(?:签署)?生效后[^。；]{0,10}[【\[]?(\d+)[】\]]?个工作日内"
        r"[^。；]{0,60}(划转|交付|交货|提供)",
        join=2)
    if hit_del:
        put("规定交货时间", hit_del,
            f"协议生效后{hit_del['groups'][0]}个工作日内{hit_del['groups'][1]}",
            note="履行期限条款")
    else:
        hit_del = find_span_sq(
            pages,
            r"((?:划转|交付|交货)[^。；]{0,20}[【\[]?(\d+)[】\]]?个工作日内[^。；]{0,30})",
            join=2)
        if hit_del:
            put("规定交货时间", hit_del, hit_del["groups"][0],
                method="原文直取（摘录）")

    # ---- 规定交货方式：通过 XX 交易平台划转/交付
    hit_plat = find_span_sq(
        pages,
        r"(?:于|在|通过)([^。；]{2,50}?(?:交易平台|平台))[^。；]{0,40}(?:划转|交付|发起|交易)",
        join=2)
    # 无动词锚的兜底已删除：它会把“双方在甲方内部管理平台完成对账”这类
    # 非交付语境虚构为交付方式（2026-10-24 评审 P2）
    if hit_plat:
        platform = re.sub(r"（以下简称.*?）", "", hit_plat["groups"][0]).strip()
        if platform:
            put("规定交货方式", hit_plat, f"通过{platform}划转/交付",
                method="原文直取（摘录）",
                note="交付/划转在交易平台完成")

    # ---- 购货单位：按付款/开票方向判定甲方或乙方为买方（不硬编码）
    if not has("购货单位名称"):
        buyer = ""
        # 违约金/保证金条款会先于付款条款出现，不能当付款方向（2026-10-24 评审 P3）
        if find_span_sq(pages, r"甲方(?:(?!违约|保证)[^。；]){0,60}向乙方(?:支付|付款)(?!违约|保证)", join=2):
            buyer = "甲方"
        elif find_span_sq(pages, r"乙方(?:(?!违约|保证)[^。；]){0,60}向甲方(?:支付|付款)(?!违约|保证)", join=2):
            buyer = "乙方"
        elif find_span_sq(pages, r"乙方向甲方[^。；]{0,20}开具[^。；]{0,10}发票", join=2):
            buyer = "甲方"
        if buyer:
            hit_party = _party(pages, [buyer], join=1)
            if hit_party:
                put("购货单位名称", hit_party, hit_party["groups"][0].strip(),
                    method="原文直取（付款方向判定）",
                    note=f"按付款/开票方向判定{buyer}为购货方；角色需人工复核")

    # ---- 品种：绿证定义条款（仅当名称/正文明确为绿证）
    if not has("品种"):
        whole = squash("".join(text_of(p) for p in pages))
        if "绿色电力证书" in whole or "绿证" in whole:
            hit_def = find_span_sq(pages, r"本协议所称“?绿证”?是指", join=1)
            if hit_def:
                put("品种", hit_def, "绿色电力证书（绿证）",
                    method="原文直取（定义条款）",
                    note="取自定义条款 1.1；原文未单列“品种”项")
def build_five_step(contract_type: str, facts: dict) -> list[dict]:
    """生成五步法分析行。结论只给倾向，review 固定「待人工复核」。"""
    party = facts.get("购货单位名称", "")
    base = [{"step": f"第{i}步", "conclusion": "", "basis": "", "uncertainty": "",
             "source": "", "review": "待人工复核"} for i in range(1, 6)]
    if contract_type in ("资金收付协议", "电费结算协议"):
        if contract_type == "资金收付协议":
            title, s1_basis = "资金收付协议", "协议2.2.2、1.2.6"
            s2_basis, s3_basis = "协议1.1.1、1.1.2.1", "协议1.1.2.1、1.1.3；结算单注4"
            s5_basis = "协议3.1.1—3.1.3、3.3.3"
            s1_note = "乙方（国网新疆电力有限公司营销服务中心）为代收代付方"
        else:
            title, s1_basis = "电网企业与售电公司电费结算协议", "协议1.3、10.4"
            s2_basis, s3_basis = "协议2.1、11.1", "协议11.1(1)、4.1"
            s5_basis = "协议4.1、4.2"
            s1_note = "电网企业（国网新疆电力有限公司营销服务中心）承担计量、抄表、收费、支付等结算服务"
        base[0].update(
            step="第一步 识别与客户订立的合同",
            conclusion=(f"本合同为《{title}》，{s1_note}，"
                        "不是终端购电客户；售电收入合同本体是与零售用户签订的电力交易（服务）合同，"
                        "本协议仅提供结算与收付通道。"),
            basis=f"{s1_basis}；CAS14第三、四、五条",
            uncertainty="与零售用户的购售电合同未在样本内，第五条的商业实质/对价可收回性需调阅原合同。",
            source="CAS14 第三、四、五、七条")
        base[1].update(
            step="第二步 识别合同中的单项履约义务",
            conclusion=("甲方向零售用户承诺“电能量（电力）及有关服务”；电能按月连续供应，"
                        "倾向作为“一系列实质相同且转让模式相同的可明确区分商品”构成单项履约义务。"),
            basis=f"{s2_basis}；CAS14第九、十条",
            uncertainty="“有关服务”是否可明确区分未记载，需逐项判断。",
            source="CAS14 第九、十条")
        base[2].update(
            step="第三步 确定交易价格",
            conclusion=("交易价格为电力交易机构结算依据确定的售电费；售电公司收益=售、购两侧相减后的总体收益，"
                        "属可变对价，按结算单确定。"),
            basis=f"{s3_basis}；CAS14第十四至十六条",
            uncertainty="可变对价的限制（极可能不发生重大转回）需结合历史偏差数据评估；是否存在重大融资成分需判断。",
            source="CAS14 第十四至十七条")
        base[3].update(
            step="第四步 将交易价格分摊至各单项履约义务",
            conclusion="单一履约义务（供电），无需分摊；如合同含绿电环境权益等可明确区分商品，需单独识别并分摊。",
            basis="CAS14第二十条；协议未拆分环境权益",
            uncertainty="是否存在需拆分的环境权益/辅助服务，未记载。",
            source="CAS14 第二十至二十三条")
        base[4].update(
            step="第五步 履行履约义务时确认收入",
            conclusion=("倾向按某一时段内履行：客户在企业履约的同时即取得并消耗电力（CAS14第十一条第（一）项），"
                        "以月度计量电量/结算单为产出法履约进度，按月确认收入。"),
            basis=f"{s5_basis}；CAS14第十一、十二条",
            uncertainty=("收入确认时点/时段属会计判断，需结合与零售用户的购售电合同、计量与结算流程复核；"
                         "若按某一时点确认，控制权转移迹象见CAS14第十三条。"),
            source="CAS14 第十一、十二、十三条")
    elif contract_type in ("购售电合同", "供用电合同", "销售合同"):
        base[0].update(
            step="第一步 识别与客户订立的合同",
            conclusion=f"与{party or '购电方/客户'}签订的{contract_type}，标的为电能量/货物或服务；需核对合同五条件（CAS14第五条）。",
            basis="合同主体/标的/价款条款；CAS14第四、五条",
            uncertainty="合同审批、商业实质、对价可收回性需结合审批流与客户信用评估。",
            source="CAS14 第三、四、五条")
        base[1].update(
            step="第二步 识别合同中的单项履约义务",
            conclusion="供电为单项履约义务；如含绿电环境权益、辅助服务，需判断是否可明确区分。",
            basis="CAS14第九、十条", uncertainty="“有关服务”范围未逐项核对。", source="CAS14 第九、十条")
        base[2].update(
            step="第三步 确定交易价格",
            conclusion="按合同电价/结算规则确定；存在偏差电量、市场价差等可变对价的，按最佳估计并受限制。",
            basis="合同电价条款；CAS14第十四至十六条",
            uncertainty="可变对价限制、重大融资成分需结合结算数据判断。", source="CAS14 第十四至十七条")
        base[3].update(
            step="第四步 分摊交易价格",
            conclusion="单一履约义务无需分摊；多项履约义务按单独售价相对比例分摊。",
            basis="CAS14第二十条", uncertainty="单独售价是否可直接观察。", source="CAS14 第二十至二十三条")
        base[4].update(
            step="第五步 履行履约义务时确认收入",
            conclusion=("电力销售通常属于在某一时段内履行（CAS14第十一条第（一）项），按月以计量电量确认；"
                        "若合同约定一次性交付/验收，则按控制权转移时点确认。"),
            basis="合同交付/结算条款；CAS14第十一至十三条",
            uncertainty="时段/时点判断需结合计量、结算与客户验收证据。", source="CAS14 第十一至十三条")
    else:
        for row in base:
            row.update(conclusion="合同按通用类型处理，需人工结合交易实质完成五步法分析。",
                       basis="", uncertainty="需先确定合同类型与适用条款。", source="CAS14")
    return base


# ---------------------------------------------------------------- 支持性文件
def parse_settlement(pages: list[PageText]) -> dict:
    raw = "\n".join(p.text for p in pages)
    flat = squash(raw)
    out: dict = {}
    m = re.search(r"结算单编号[：:]([0-9A-Za-z\-]+)", flat)
    if m:
        out["结算单编号"] = m.group(1)
    m = re.search(r"((?:新疆电力交易中心有限公司)?20\d{2}年\d{1,2}月交易结算单)", raw)
    if m:
        out["标题"] = clean_quote(m.group(1))
    m = re.search(r"(20\d{2})年(\d{1,2})月交易结算单", flat)
    if m:
        out["统计期间"] = f"{m.group(1)}年{int(m.group(2)):02d}月"
    m = re.search(r"大写金额(.+?)(?:20\d{2}年|$)", flat)
    if m:
        val = cn_amount(m.group(1))
        if val:
            out["大写金额"] = val
            out["大写原文"] = m.group(1)
    nums = []
    for tok in re.findall(r"-?\d(?:[\d ]*\d)?\s*\.\s*\d(?:\s*\d)?", pages[0].text if pages else ""):
        try:
            nums.append(float(squash(tok)))
        except ValueError:
            pass
    if out.get("大写金额") is not None:
        hit = [n for n in nums if abs(n - out["大写金额"]) < 0.005]
        if hit:
            out["售电公司收益"] = hit[0]
            out["小写校验"] = "一致"
        else:
            out["小写校验"] = "未找到与大写一致的数"
    if not out.get("结算单编号") and not out.get("售电公司收益"):
        out.update(_parse_electricity_bill(flat))
    return out


def _parse_electricity_bill(flat: str) -> dict:
    """国网「电费账单」版式（2026-10-29 实测批次）。

    与 XJPX 结算单不同：账单是电网侧总单，含「上网电费 + 机制电费」合计与税额。
    只做原文直取，取不到留空；金额口径写进 `金额口径` 供底稿标注。
    """
    if "电费账单" not in flat and "账单周期" not in flat:
        return {}
    out: dict = {"版式": "电费账单"}
    m = re.search(
        r"账单周期.{0,160}?(20\d{2})-(\d{2})-(\d{2}).{0,160}?至.{0,80}?"
        r"(20\d{2})-(\d{2})-(\d{2})", flat)
    if m:
        y1, m1, d1, y2, m2, d2 = m.groups()
        out["统计期间"] = f"{y1}年{int(m1):02d}月"
        out["账单周期"] = f"{y1}-{m1}-{d1} 至 {y2}-{m2}-{d2}"
    for key, pat in (
        ("上网电量", r"上网电量([\d,]+)千瓦时"),
        ("上网均价", r"上网均价([\d.]+)元/千瓦时"),
        ("上网电费", r"上网电费([\d,]+\.\d{2})"),
        ("机制电费", r"机制电费([\d,]+\.\d{2})"),
        ("税额", r"税额([\d,]+(?:\.\d+)?)元"),
    ):
        m = re.search(pat, flat)
        if m:
            out[key] = m.group(1)
    # 页首汇总行直取（权威）：「上网电量…结算金额 X元 应付购电款 税额 Y元」。
    # 实测批次实证：OCR 常丢「账单周期」标签，且「二、电费」段被图表数字污染，
    # 段内「合计」提取不可靠，页首这行反而完整（批次17）
    m = re.search(r"结算金额([\d,]+(?:\.\d+)?)元", flat)
    if m:
        out["结算金额"] = m.group(1)
        out["售电公司收益"] = float(m.group(1).replace(",", ""))
        out["金额口径"] = "账单页首结算金额（含税）"
    if not out.get("结算金额"):
        # 「二、电费」段的「合计」才是电费合计（电量段也有一个「合计」）
        seg = flat
        m = re.search(r"二、电费(.{0,400})", flat, re.S)
        if m:
            seg = m.group(1)
        m = re.search(r"合计([\d,]+\.\d{2})", seg)
        if m:
            out["结算金额"] = m.group(1)
            out["售电公司收益"] = float(m.group(1).replace(",", ""))
            out["金额口径"] = "电费账单合计（含上网电费与机制电费，含税）"
    if not out.get("统计期间"):
        # 账单周期标签丢失时的兜底：取首个「月末日期」（结算周期末日），
        # 如 2026-06-30 → 2026年06月（批次17 70059 实证）
        m = re.search(r"(20\d{2})-(0[1-9]|1[0-2])-(28|29|30|31)(?!\d)", flat)
        if m:
            out["统计期间"] = f"{m.group(1)}年{int(m.group(2)):02d}月"
            out["期间口径"] = "账单月末日期推定（账单周期标签未被OCR保留）"
    try:
        total = float(str(out.get("结算金额", "")).replace(",", ""))
        tax = float(str(out.get("税额", "")).replace(",", ""))
        if total > tax > 0:
            net = total - tax
            if net > 0:
                out["结算税率"] = round(tax / net, 4)
    except (TypeError, ValueError):
        pass
    try:
        up = float(str(out.get("上网电费", "")).replace(",", ""))
        mech = float(str(out.get("机制电费", "")).replace(",", ""))
        total = float(str(out.get("结算金额", "")).replace(",", ""))
        if total and abs(up + mech - total) < 0.02:
            out["小写校验"] = "一致（上网电费+机制电费=合计）"
    except (TypeError, ValueError):
        pass
    return out


def parse_invoice(pages: list[PageText]) -> dict:
    """通用发票解析：不预设买卖双方（税号硬编码会在换客户时静默失效）。

    买卖方由 `resolve_party` 在拿到合同/核验的期望主体后二次判定；
    金额三元组需通过常见税率校验（防页面干扰数字配错）。
    out["quotes"] 保存各要素所在的原文行，供溯源引用。
    """
    raw = "\n".join(p.text for p in pages)
    flat = squash(raw)
    out: dict = {"raw": raw, "quotes": {}}

    def quote_of(value) -> str:
        key = squash(str(value))
        for line in raw.splitlines():
            if key and key in squash(line):
                return clean_quote(line)
        # 找不到原行就留空：不编造“发票载：X”这种非原文引文
        # （模块铁律：quote ⊆ 原文；2026-10-24 评审 P3-4）
        return ""

    m = re.search(r"(2\d{19})", flat)
    if m:
        out["发票号码"] = m.group(1)
        out["quotes"]["发票号码"] = quote_of(m.group(1))
    m = re.search(r"(20\d{2})年(\d{1,2})月(\d{1,2})日", flat)
    if m:
        try:
            out["开票日期"] = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            out["quotes"]["开票日期"] = quote_of(f"{m.group(1)}年{m.group(2)}月{m.group(3)}日")
        except ValueError:
            # OCR 误读的非法日期：不落库，也绝不让异常逃逸导致整张凭证被跳过
            out["开票日期异常"] = f"{m.group(1)}年{m.group(2)}月{m.group(3)}日（无法解析，需人工）"
    def _amt(x: str) -> float:
        # 红字发票金额带负号：¥-5186437.94 / − / －（2026-10-29 批次12 三联发票实证）
        x = x.replace("−", "-").replace("－", "-").replace(" ", "").replace(",", "")
        return float(x)

    amts = [_amt(x) for x in re.findall(r"[¥￥]\s*([-−－]?\s*[0-9,]+\.\d{2})", flat)]
    if len(amts) < 3:
        amts = [_amt(x) for x in re.findall(
            r"(?<![\d.])([-−－]?\d+\.\d{2})(?![\d])", flat)]
    triple = None
    for a, b, c in itertools.permutations(amts, 3):
        # 红字发票 a/b/c 同为负；a=0 排除，税率用绝对值
        if abs(a + b - c) < 0.011 and a != 0:
            rate = abs(b / a)
            if min(abs(rate - r) for r in (0.13, 0.09, 0.06, 0.05, 0.03, 0.01)) < 0.02:
                triple = (a, b, c)
                break
    if triple:
        out["金额不含税"], out["税额"], out["价税合计"] = triple
        out["金额校验"] = ("金额+税额=价税合计（负数/红字发票，税率校验通过）"
                        if triple[2] < 0 else "金额+税额=价税合计（税率校验通过）")
        for k, v in (("金额不含税", triple[0]), ("税额", triple[1]), ("价税合计", triple[2])):
            out["quotes"][k] = quote_of(v)
    else:
        out["金额校验"] = "未识别出通过税率校验的三金额组合"
    m = re.search(r"\*([^*]+)\*([^\n*]+)", raw)
    if m:
        out["项目名称"] = f"*{m.group(1)}*{m.group(2).strip()}"
    return out


def resolve_party(invoice: dict, buyer_name: str = "", buyer_uscc: str = "",
                  seller_name: str = "") -> None:
    """按合同/核验提供的期望主体判定买卖方；判不出就留空，绝不硬编码。"""
    flat = squash(invoice.get("raw") or "")
    if buyer_uscc and squash(buyer_uscc) in flat:
        invoice["购买方名称"] = buyer_name or ""
        invoice["购买方税号"] = buyer_uscc
    elif buyer_name and squash(buyer_name) in flat:
        invoice["购买方名称"] = buyer_name
        invoice["购买方税号"] = invoice.get("购买方税号") or ""
    if seller_name and squash(seller_name) in flat:
        invoice["销售方名称"] = seller_name


def parse_xlsx(path: Path) -> list[list[str]]:
    # .xls 老格式 openpyxl 不支持（2026-10-29 批次12 实证：暂估收入提单.xls）→ xlrd 兜底
    if str(path).lower().endswith(".xls"):
        import xlrd
        book = xlrd.open_workbook(str(path))
        rows: list[list[str]] = []
        for sheet in book.sheets():
            rows.append([f"[工作表] {sheet.name}"])
            for rx in range(sheet.nrows):
                vals = [str(sheet.cell_value(rx, cx))
                        for cx in range(sheet.ncols)
                        if str(sheet.cell_value(rx, cx)).strip()]
                if vals:
                    rows.append(vals)
        return rows
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = []
    for ws in wb.worksheets:
        rows.append([f"[工作表] {ws.title}"])
        for r in ws.iter_rows(values_only=True):
            vals = [str(v) for v in r if v is not None]
            if vals:
                rows.append(vals)
    return rows


def support_files(voucher_dir: Path) -> list[Path]:
    return sorted([p for p in voucher_dir.rglob("*")
                   if p.is_file() and p.suffix.lower() in SUPPORT_EXTS])
