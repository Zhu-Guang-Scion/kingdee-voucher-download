# -*- coding: utf-8 -*-
"""合同/凭证原文层：逐页 OCR、Markdown、行级坐标。

与 `app/ocr.py` 的分工：
- `app/ocr.py` 面向「票据编号」的轻量抽取，`ocr_document_bytes` 会把多页 items
  合并后统一聚类，**页码会丢**；合同类多页文档不能用它。
- 本模块逐页 OCR、逐页组装，页码/坐标完整保留，供底稿溯源与按 bbox 裁图。

输出：
  <name>.md          front matter（source/sha256/pages/ocr 页数）+ 每页正文
  <name>_items.json  每页行级 {text, score, poly}
  pages/p01.jpg …    页面图（可选，证据链）
"""
from __future__ import annotations

import difflib
import hashlib
import json
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pymupdf


@dataclass
class PageText:
    page: int
    text: str
    items: list[dict] = field(default_factory=list)
    source: str = "ocr"          # "text" | "ocr"
    # 去水印后的抽取文本：仅用于字段识别，markdown/原文始终保留 text
    clean: str = ""
    cleaned: bool = False
    watermarks: list[str] = field(default_factory=list)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_ws(s: str) -> str:
    s = (s or "").replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"[ \t]+", " ", s)
    return "\n".join(line.strip() for line in s.splitlines()).strip()


def squash(s: str) -> str:
    return re.sub(r"\s+", "", s or "")


def clean_quote(s: str) -> str:
    """OCR 换行还原为连续中文，去掉行尾断字空格。"""
    s = re.sub(r"\s*\n\s*", "", s or "")
    return re.sub(r"[ \t]+", " ", s).strip()


# ---------------------------------------------------------------- 水印清洗
# 水印特征：短 token、几乎每页重复、以独立 OCR 文本行出现（不嵌在正文里）。
# 阈值按用户口径：出现次数 ≥ 页数×3、长度 ≤ 12、不含标点。
MARK_MIN_LEN = 3
MARK_MAX_LEN = 12
MARK_MIN_PAGES = 3
_PUNCT_RE = re.compile(
    r"[，。、；：！？,.;:!?()（）【】\[\]《》〈〉<>“”\"'‘’%％/\\|—–_=+*&^#$@!~`…·]")
_CJK_RE = re.compile(r"[\u4e00-\u9fff]")
# 短但属于正文的高频词：即使满足频次也不当水印剔除（防误删条款用语）
MARK_RESERVED = {
    "甲方", "乙方", "丙方", "双方", "合同", "协议", "本协议", "本合同", "日期",
    "金额", "人民币", "工作日", "签字", "盖章", "附件", "发票", "公司", "有限",
    # 领域高频正文词：满足频次门槛也不得当水印剔除（2026-10-24 评审 P2）
    "增值税", "专用发票", "结算单", "确认单", "电费", "电量", "税率", "税额",
    "合同编号", "协议编号", "订单号", "单号", "编号", "大写", "小写", "开户行",
    "银行账号", "统一社会信用代码", "法定代表人", "授权代表", "绿证", "交付",
    "支付", "付款", "回款", "收款", "违约", "不可抗力", "保密", "争议", "仲裁",
}


def _token_texts(p: PageText) -> list[str]:
    """页内候选 token：优先 OCR 文本行（水印是独立文本框）；无 items 时按行。"""
    texts: list[str] = []
    for it in (p.items or []):
        t = re.sub(r"\s+", "", str(it.get("text") or ""))
        if t:
            texts.append(t)
    if not texts:
        for line in (p.text or "").splitlines():
            t = re.sub(r"\s+", "", line)
            if t:
                texts.append(t)
    return texts


def _is_variant(tok: str, mark: str) -> bool:
    """同一水印的 OCR 误读（汉宇4936/圣宇4936/李泽宇493）也一并剔除。

    判据：带数字，且与主 token 尾部数字一致、相似度高，或为主 token 的前缀。
    """
    if tok == mark or len(tok) < 3 or not re.search(r"\d", tok):
        return False
    tail = mark[-4:]
    if tail.isdigit() and tok.endswith(tail):
        return difflib.SequenceMatcher(None, tok, mark).ratio() >= 0.7
    if mark.startswith(tok) and len(tok) >= 4:
        return True
    return False


def detect_watermarks(pages: list[PageText]) -> list[str]:
    """检出重复水印 token（最多 3 个）。只做识别，不改动 pages 原文。"""
    n = len(pages)
    if n < MARK_MIN_PAGES:
        return []
    count: Counter = Counter()
    page_hits: dict[str, set[int]] = defaultdict(set)
    for p in pages:
        for tok in _token_texts(p):
            count[tok] += 1
            page_hits[tok].add(p.page)
    marks: list[str] = []
    for tok, cnt in count.most_common(20):
        if not (MARK_MIN_LEN <= len(tok) <= MARK_MAX_LEN):
            continue
        if _PUNCT_RE.search(tok) or tok in MARK_RESERVED or not _CJK_RE.search(tok):
            continue
        if cnt < max(6, n * 3):
            continue
        if len(page_hits[tok]) < max(2, int(n * 0.6 + 0.999)):
            continue
        # 隔离度：水印几乎每次都独占一个 OCR 文本框；正文高频词多半嵌在长行里
        longer = sum(1 for p in pages for t in _token_texts(p) if t != tok and tok in t)
        if longer and cnt / (cnt + longer) < 0.8:
            continue
        marks.append(tok)
    return marks[:3]


def apply_watermarks(pages: list[PageText], marks: list[str] | None = None) -> list[str]:
    """把水印 token（含 OCR 变体）从抽取文本中剔除，原文 `text` 不动。

    返回实际剔除了的 token 家族（主 token + 变体）。清洗只做删除，不插入、
    不重排字符，因此清洗后文本的每个字符仍按原顺序出现在原文中。
    """
    found = list(marks) if marks is not None else detect_watermarks(pages)
    if not found:
        for p in pages:
            p.clean, p.cleaned, p.watermarks = p.text, False, []
        return []
    family: set[str] = set(found)
    for p in pages:
        for tok in set(_token_texts(p)):
            if any(_is_variant(tok, m) for m in found):
                family.add(tok)
    # 长 token 优先，避免短片段先删后把长 token 拆散
    patterns = [re.compile(r"[ \t]*".join(re.escape(ch) for ch in tok))
                for tok in sorted(family, key=len, reverse=True)]
    out = sorted(family)
    for p in pages:
        text = p.text or ""
        for pat in patterns:
            text = pat.sub(" ", text)
        lines = []
        for ln in text.splitlines():
            ln = re.sub(r"[ \t]{2,}", " ", ln).strip()
            if ln:
                lines.append(ln)
        p.clean, p.cleaned, p.watermarks = "\n".join(lines), True, out
    return out


def text_of(p: PageText) -> str:
    """抽取用文本：已清洗则用 clean（清洗后可能为空页），否则用原文。"""
    return p.clean if p.cleaned else p.text


def is_text_pdf(path: Path, min_chars: int = 20) -> bool:
    try:
        with pymupdf.open(path) as doc:
            return any(len(squash(p.get_text())) >= min_chars for p in doc)
    except Exception:
        return False


def _image_coverage(page) -> float:
    """页面被图片覆盖的比例：水印扫描件（整页图+少量水印文字）需要走 OCR。"""
    area = abs(page.rect.width * page.rect.height) or 1.0
    cov = 0.0
    try:
        for img in page.get_images(full=True):
            for rect in page.get_image_rects(img[0]):
                cov += abs(rect.width * rect.height)
    except Exception:
        pass
    return min(1.0, cov / area)


def _clamped_dpi(page, dpi: int, max_pixels: int = 30_000_000) -> int:
    """超大页面（图纸级扫描，页面物理尺寸巨大）按像素上限等比降 DPI。

    批次17 某借款类附件含巨型页面：200DPI 直渲得 170MB PNG、OCR 检测框退化，
    单页卡死 25 分钟以上。像素总量超过 max_pixels 时等比例降 DPI（下限 72）。
    """
    try:
        w, h = page.rect.width, page.rect.height
    except Exception:
        return dpi
    if w <= 0 or h <= 0:
        return dpi
    pixels = (w / 72.0 * dpi) * (h / 72.0 * dpi)
    if pixels <= max_pixels:
        return dpi
    return max(72, int(dpi * (max_pixels / pixels) ** 0.5))


def ocr_pages(path: Path, dpi: int = 200, image_dir: Path | None = None,
              max_pages: int | None = None) -> list[PageText]:
    """逐页取文本：有文本层直取，否则 200DPI 渲染后 OCR。页边界不丢。"""
    # 延迟导入：让调用方先设置 GEG_OCR_DEVICE，再初始化 OCR 后端
    from app.ocr import PageOcrTimeout, assemble_text, ocr_image_bytes

    doc = pymupdf.open(path)
    pages: list[PageText] = []
    try:
        for i, page in enumerate(doc):
            if max_pages and i >= max_pages:
                break
            text = norm_ws(page.get_text())
            items: list[dict] = []
            # 文本层可用需同时满足：文字够多 且 页面不是整页扫描图
            #（水印扫描件的"文本层"只有水印词，会被下例误判，故加图片覆盖率闸门）
            if len(squash(text)) >= 20 and _image_coverage(page) < 0.5:
                source = "text"
            else:
                png = page.get_pixmap(dpi=_clamped_dpi(page, dpi)).tobytes("png")
                try:
                    items = ocr_image_bytes(png)
                except PageOcrTimeout as e:
                    # 批次17：退化推理页（GPU/CPU 均超时）——留空并显式标记，
                    # 不冒充"无文字"，也不再烧 20 分钟级 CPU
                    pages.append(PageText(page=i + 1, text=str(e), items=[],
                                          source="ocr-timeout"))
                    continue
                text = norm_ws(assemble_text(items))
                source = "ocr"
            if image_dir:
                image_dir.mkdir(parents=True, exist_ok=True)
                page.get_pixmap(dpi=_clamped_dpi(page, 120)).save(
                    image_dir / f"p{i + 1:02d}.jpg", jpg_quality=82)
            pages.append(PageText(page=i + 1, text=text, items=items, source=source))
    finally:
        doc.close()
    return pages


def write_markdown(path: Path, title: str, pages: list[PageText], source: Path,
                   image_dir: Path | None = None, meta: dict | None = None) -> Path:
    text_pages = sum(1 for p in pages if p.source == "text")
    lines = [
        "---",
        f"source: {source.as_posix()}",
        f"sha256: {sha256(source)}",
        f"pages: {len(pages)}",
        f"text_layer_pages: {text_pages}",
        f"ocr_pages: {len(pages) - text_pages}",
        f"generated_at: {datetime.now().isoformat(timespec='seconds')}",
        "---",
        "",
        f"# {title}",
        "",
        "> 本文件为本地 OCR / 文本层抽取结果，用于底稿取数与原文回验；以原件为准。",
        "",
    ]
    for k, v in (meta or {}).items():
        lines.append(f"> {k}：{v}")
    if meta:
        lines.append("")
    for p in pages:
        lines += [f"## 第 {p.page} 页", "", f"<!-- page {p.page} source={p.source} -->"]
        if image_dir:
            lines.append(f"> 页面图：{image_dir.name}/p{p.page:02d}.jpg")
        lines += ["", p.text or "（本页无可识别文字）", ""]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


def write_items_json(path: Path, pages: list[PageText]) -> Path:
    data = []
    for p in pages:
        rows = [{"text": it.get("text"), "score": it.get("score"),
                 "poly": it.get("poly") or []} for it in p.items]
        data.append({"page": p.page, "source": p.source, "lines": rows})
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    return path


def page_text(pages: list[PageText], page_no: int, span: int = 1) -> str:
    return "".join(text_of(p) for p in pages if page_no <= p.page < page_no + span)
