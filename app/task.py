# -*- coding: utf-8 -*-
"""任务流水线：解析模板 → 逐凭证下载附件 → 命名归档 → 底稿 → 按公司打包。

命名规范（教程口径）:
  发票:           发票NO.<发票号><ext>         （下载环节即确定，不跟随 --naming）
  回单:           <凭证号> 回单<i><ext>       （voucher，默认）
                  回单NO.<回单号><ext>        （docno，本地 OCR 提号；多回单用「、」连接）
  源单附件:       <凭证号>-<序号> <源单类型>-<原文件名>
目录结构:
  <out>/<公司>/<所属科目和审计程序>/<凭证号>/...
"""
import re
import shutil
import time
import zipfile
from pathlib import Path
from urllib.parse import quote

from . import voucher as V
from .apiclient import HOST, SessionExpired
from .config import BASE_HOST, OUTPUT_DIR
from .creds import read_creds
from .engine import GegSession
from .naming import normalize_naming
from .template import AUDIT_TEST_COL, parse_task

STATUS_DONE = "已下载"
STATUS_PARTIAL = "部分下载，待人工复核"   # 对账不平（非下载动作失败）
STATUS_NO_ATTACH = "有凭证，无附件"
STATUS_NO_VOUCHER = "无凭证"
STATUS_FAILED = "失败"


def _safe_name(s: str) -> str:
    """清理文件名非法字符。"""
    return re.sub(r'[\\/:*?"<>|\r\n\t]', "_", str(s)).strip() or "_"


def _source_priority(t: str) -> int:
    """审批流/源单处理顺序：业务主单据优先。"""
    for i, k in enumerate(("对公报销单", "总账付款申请单", "付款申请单",
                           "财务应付单", "合同台账单")):
        if k in (t or ""):
            return i
    return 99


def _detect_ext(data: bytes, default: str = "") -> str:
    """按文件头判断扩展名（回单可能是 PDF/JPG/PNG；发票可能是 OFD/PDF）。"""
    if data[:4] == b"%PDF":
        return ".pdf"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return ".png"
    if data[:3] == b"\xff\xd8\xff":
        return ".jpg"
    if data[:2] == b"PK" and default in (".ofd", ".zip"):
        return default
    return default


def _avt_download_url(path: str) -> str:
    """收票单 originalgraphurl → 附件下载直链。

    必须走 /ierp/attachment/download.do?path=...；直接拼 host+path 会 404，
    preview.do 返回 JSON 不可用。
    """
    p = (path or "").strip()
    if not p:
        return ""
    if p.startswith("http://") or p.startswith("https://"):
        return p
    if "download.do" in p:
        return p if p.startswith("/") else "/" + p
    return f"{HOST}/ierp/attachment/download.do?path={quote(p, safe='')}"


def _looks_like_html(data: bytes) -> bool:
    """识别服务端错误页/登录页（P0：绝不能把 HTML 当附件保存）。"""
    head = data[:512].lstrip().lower()
    return (head.startswith(b"<!doctype html") or head.startswith(b"<html")
            or b"<head" in head[:200] or b"<body" in head[:200])


def _looks_like_json(data: bytes) -> bool:
    """文件服务瞬时异常时常返回 JSON（首字节 `{`）而非附件。"""
    return data[:1] == b"{"


def _text_preview(data: bytes, limit: int = 120) -> str:
    """返回体前 N 字节的可读文本，用于失败备注（看清服务端说了什么）。

    二进制内容不写进备注（批次15 B：PNG 头里的 \\x1a 曾混进备注列，触发
    openpyxl IllegalCharacterError 报废整份清单）——控制字节占比超 5% 即
    视为二进制返回空串；文本也要过 ILLEGAL_CHARACTERS_RE 消毒。
    """
    if not data:
        return ""
    head = data[:limit]
    ctrl = sum(1 for b in head if b < 0x20 and b not in (0x09, 0x0a, 0x0d) or b == 0x7f)
    if ctrl > len(head) * 0.05:
        return ""
    txt = re.sub(r"\s+", " ", head.decode("utf-8", errors="replace")).strip()
    if "\ufffd" in txt:
        # 解码出替换符 = 存在非 UTF-8 字节（二进制文件头），不当预览写进备注
        return ""
    try:
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    except Exception:
        ILLEGAL_CHARACTERS_RE = None
    if ILLEGAL_CHARACTERS_RE is not None:
        txt = ILLEGAL_CHARACTERS_RE.sub("", txt)
    return txt


def _source_reject_message(name: str, exc: Exception, data: bytes) -> str:
    msg = f"源单附件 {name}: {exc}"
    snippet = _text_preview(data)
    if snippet:
        msg += f"；返回内容: {snippet}"
    return msg


# 普通“无发票”结论（正常业务，不产生备注）
NO_INVOICE_HINTS = ("未获取到有效发票", "无发票", "没有发票", "暂无发票")
# 查看器明确指出“该单据未关联发票”：业务事实，需在备注留痕但不是失败（批次12 B）
NO_INVOICE_BIZ_HINTS = ("未关联发票", "无法查看发票", "无关联发票", "未关联单据")


RECONCILE_OVER_NOTE = ("源单附件{n} > 卡片基准{m}"
                       "（卡片聚合计数未含该源单侧附件，业务已确认归属）")


def reconcile_full(source_n, expected_att, receipt_n=0):
    """全量口径对账（2026-10-25 批次7 E3）。

    口径依据（批次7 实测）：
    - 卡片基准**含回单**：0121 源单1+回单1=基准2（人工确认无缺失）；
    - 卡片基准**不含发票**：0097 基准0 但有 1 张发票；0146 基准0 但有源单+发票。
    因此比对 = 源单 + 回单；发票走独立对账线，不并入（并入会掩盖源单漏收）。

    返回 (level, note)：level ∈ ok / over / short / no_base
    - short（全量 < 基准）→ 状态「部分下载，待人工复核」（动作没失败，不再标「失败」）
    - 源单 < 基准但源单+回单 ≥ 基准 → ok + 说明“基准含回单”（0121 场景）
    """
    if expected_att is None:
        return "no_base", "卡片附件基准未取到（P0 对账无法完成，需人工复核）"
    total = int(source_n or 0) + int(receipt_n or 0)
    if total < expected_att:
        return "short", (
            f"凭证级对账不平: 源单{source_n}+回单{receipt_n}={total} < 卡片基准"
            f"{expected_att}（可能漏收，需人工复核）")
    if source_n > expected_att:
        return "over", RECONCILE_OVER_NOTE.format(n=source_n, m=expected_att)
    if source_n < expected_att:
        return "ok", (
            f"基准含回单：源单{source_n}+回单{receipt_n}={total} ≥ 卡片基准"
            f"{expected_att}（源单单项少于基准，计数口径差异，已按业务确认放行）")
    if total > expected_att:
        return "over", (
            f"源单{source_n}+回单{receipt_n}={total} > 卡片基准{expected_att}"
            "（计数口径差异，已按业务确认放行）")
    return "ok", ""


def zero_path_hint(cinfo, source_n, receipt_n, expected_att, invoice_n=0) -> str:
    """基准非 0、但源单与回单都为 0 时，给出可执行的下一步（批次14 E / 15 D 终局）。

    60163 实测：卡片 k=attachment=1，但源单全无附件；attachmentpanel 为空，
    setAttPermission 报「您没有"凭证"的"下载文件"权限」。
    **2026-11-10 人工复核终局**：批次14 60163 + 批次15 十张同类凭证全部确认
    「附件页签无内容、业务本身无发票」——卡片基准计数属**口径差异（幻影计数）**，
    权限提示是账号常态、不代表漏收，「疑有凭证直接附件」的原推测被推翻。
    提示语按此定稿：优先按口径差异引导人工核对，确有附件再查权限。
    """
    if not expected_att or source_n or receipt_n:
        return ""
    info = cinfo or {}
    extra = f"（发票{invoice_n}张不计入基准）" if invoice_n else ""
    head = (f"；源单与回单均未覆盖基准{extra}，批次14/15 同类 11 张人工复核"
            "均为无附件（卡片基准计数口径差异）")
    if info.get("att_download") is False:
        why = info.get("att_download_msg") or "当前账号无凭证附件下载权限"
        head += f"；账号附件面板不可下载（{why}）为常态提示，不代表漏收"
    return head + " → 请人工在凭证卡片「附件」页签核对，确有附件再申请权限"


def reconcile_source_count(source_n, expected_att):
    """凭证级对账（非对称口径），返回 (失败原因, 放行备注)。

    卡片 `attachment` 聚合计数并非总覆盖全部源单附件 —— 实测「一般总账申请单」
    的附件登记在源单侧、未计入卡片聚合数（该形态已由业务人工复核确认归属）。
    因此只把“少收”判失败（P0 防漏收红线），多收部分已过内容校验，放行并备注。
    """
    if expected_att is None:
        return "卡片附件基准未取到（P0 对账无法完成，需人工复核）", ""
    if source_n < expected_att:
        return (f"凭证级对账不平: 源单附件{source_n} < 卡片基准{expected_att}"
                "（可能漏收，需人工复核）"), ""
    if source_n > expected_att:
        return "", RECONCILE_OVER_NOTE.format(n=source_n, m=expected_att)
    return "", ""


def _validate_attachment(name: str, data: bytes):
    """保存前校验内容；不可识别的内容直接抛错（宁可失败，不可静默交付错文件）。

    扩展名与内容不符交给 _correct_attachment_ext 按文件头修正（批次15 F）；
    这里只拦：空文件、HTML 错误页、JSON 形态错误响应、以及内容头完全无法
    识别的文件（抛错口径统一在 corrector，文案用 hex 文件头不嵌原始字节）。
    """
    if not data:
        raise RuntimeError(f"空文件: {name}")
    if _looks_like_html(data):
        raise RuntimeError(f"下载内容疑似 HTML 错误页（{len(data)}B）: {name}")
    if _looks_like_json(data) and Path(name).suffix.lower() != ".json":
        # JSON 形态一律不当附件交付（.json 除外）：此前 .txt/无后缀附件会绕过
        # 扩展名校验，把瞬时坏包当附件落盘（2026-10-24 评审 P2-4）
        raise RuntimeError(
            f"内容疑似 JSON 错误响应而非附件（文件头 {data[:8].hex()}）: {name}")
    _correct_attachment_ext(name, data)


# zip 容器族（内容头必须是 PK）；老版 .xls/.doc 是 OLE2 复合文档，不在此列
_ZIP_EXTS = (".ofd", ".zip", ".docx", ".xlsx", ".pptx")


def _correct_attachment_ext(name: str, data: bytes) -> tuple[str, str]:
    """服务器扩展名与内容不符时按文件头修正（批次15 F：扣款说明.jpg 实为 PNG）。

    返回 (修正后文件名, 说明)；一致时说明为空。内容不可识别时抛错
    （报错文案用 hex 文件头，不嵌原始字节——批次15 B 的 \x1a 脏字符教训）。
    """
    ext = Path(name).suffix.lower()
    head = data[:8].hex()
    magic = ""
    if data[:4] == b"%PDF":
        magic = ".pdf"
    elif data[:8] == b"\x89PNG\r\n\x1a\n":
        magic = ".png"
    elif data[:3] == b"\xff\xd8\xff":
        magic = ".jpg"
    if magic:
        if magic == ".jpg" and ext == ".jpeg":
            return name, ""
        if ext == magic:
            return name, ""
        fixed = Path(name).with_suffix(magic).name
        note = (f"{Path(name).name} 服务器扩展名 {ext or '（无）'} 与内容不符，"
                f"已按实际内容存为 {fixed}")
        return fixed, note
    if data[:2] == b"PK" and ext in _ZIP_EXTS:
        return name, ""          # zip 容器族无法从内容区分具体格式，保留原名
    if data[:8].hex().startswith("d0cf11e0"):
        # OLE2 复合文档（老版 .xls/.doc）——合法 Office 格式，保留原名
        return name, ""
    if ext == ".pdf":
        raise RuntimeError(f"内容不是 PDF（文件头 {head}）: {name}")
    if ext in _ZIP_EXTS:
        raise RuntimeError(f"内容不是 zip 容器（文件头 {head}）: {name}")
    if ext in (".jpg", ".jpeg"):
        raise RuntimeError(f"内容不是 JPEG（文件头 {head}）: {name}")
    if ext == ".png":
        raise RuntimeError(f"内容不是 PNG（文件头 {head}）: {name}")
    return name, ""


class TaskRunner:
    def __init__(self, input_xlsx: Path, out_dir: Path = None, headless: bool = True,
                 creds_path: Path = None, log_cb=print,
                 ui_fallback: bool = False, fresh_session: bool = True,
                 naming_style: str = "docno", shard=None, part_json=None,
                 profile_dir=None, log_name: str = None, log_dir=None,
                 approval: bool = False, keep_alive: int = 0,
                 reset_template: bool = False):   # P2-6：默认保留明细（勿改，见 cli.py 注释）
        self.org_ids = []          # 嗅探：核算组织 id 列表
        self.booktype_id = "237528347981256704"  # 账簿类型表单 id（部署环境各异，自动嗅探覆写；非组织敏感标识）  # 账簿类型（可由 commonSearch 嗅探覆写）
        self.list_pid = None       # 嗅探：凭证列表 pageId
        # 日期码由 CosmicSession 默认 66/68/63；生产主路径不依赖 UI 日期码嗅探
        self.date_codes = {}
        self.api_mode = "api"         # api=纯API主路径（2026-10-19 破案后） / ui=UI链路降级
        self.fresh_session = fresh_session  # 清 Cookie 重新登录：服务端会保留已打开卡片，
                                            # 卡片已开时 entryRowClick 只回 activate（无 showForm）
        self.ui_fallback = ui_fallback      # API 失败时是否降级 UI（默认否；失败标红待复核）
        # docno=回单按回单号（默认，OCR；失败回退凭证号）；voucher=按凭证号。
        # 发票固定 发票NO.发票号，不受此开关影响。
        self.naming_style = normalize_naming(naming_style, warn=False)
        self.approval = approval            # 是否抓取源单审批详情并生成 审批流N.png/json
        self.approval_files = []
        self.keep_alive = max(0, int(keep_alive or 0))  # 秒；0=关闭
        self.reset_template = bool(reset_template)      # 默认不复位（保留序时账/凭证说明列）；
                                                        # --reset-template 显式开启（仅 *模板*.xlsx）
        self._src_cache = None              # 源单附件共享下载缓存（dlcache；run() 内创建）
        self._last_keepalive = time.time()
        self._geg_session = None             # GegSession（会话超时重登用）
        self._gl_invoice_container = False   # 凭证级查看器为 gl 容器（发票由 AVT 路径补齐）
        self.shard = set(shard) if shard else None   # 并发 worker：本进程负责的凭证号集合
        self.part_json = Path(part_json) if part_json else None  # worker 结果分片（父进程合并）
        self.profile_dir = Path(profile_dir) if profile_dir else None  # worker 独立 Chromium profile
        self._uniq = {}
        self._done_keys = set()
        self.cosmic = None            # CosmicSession（api_mode=api 时创建）
        self._voucher_cache = {}      # vn → 已下载结果（同凭证多个所属科目和审计程序时复用，避免重复开卡）
        self.glhome_pid = None        # 嗅探：gl_newhome pageId（挂载宿主）
        self.mount_layout = None      # 嗅探：卡片挂载 layout 原文
        self._sniff_card_pid = None   # 嗅探：最近一次 UI 开卡的卡片 pid
        self.input_xlsx = Path(input_xlsx)
        self.out_dir = Path(out_dir) if out_dir else OUTPUT_DIR / time.strftime("%Y%m%d_%H%M%S")
        # 批次目录只放：任务模板 + 附件目录 + 输出产物清单；日志移到批次外
        self.log_name = log_name or "_progress.log"
        self.log_dir = (Path(log_dir) if log_dir else
                        self.out_dir.parent / "_logs" / self.out_dir.name)
        self.log_path = self.log_dir / self.log_name
        self.headless = headless
        self.creds_path = creds_path
        self.log = log_cb
        self.params = None
        self.items = []
        self._last_wb_write = 0.0     # 底稿节流：避免每张凭证都重建整个工作簿
        self._wb_dirty = False        # 上次写入失败（文件被 Excel 占用）
        self._ocr_backend_logged = False

    # ---------- 日志 ----------
    def _plog(self, msg: str):
        self.log(msg)
        self.log_path.parent.mkdir(parents=True, exist_ok=True)
        with open(self.log_path, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%H:%M:%S')}] {msg}\n")

    def _record_template_heads(self):
        """把任务模板「序时账/凭证说明」列写入 sidecar（source=template）。

        在联网下载前落盘：即使本次 VPN 不可用、或事后没有 凭证头数据.json，
        合同检查也能从批次内的任务模板副本读到日期/金额/摘要/说明。
        模板没填的字段不写（head_from_template 返回 None 或空值）。
        """
        from . import voucher_head as VH
        heads: dict[str, dict] = {}
        notes: dict[str, list[str]] = {}
        for (vn, _test), group in (self._uniq or {}).items():
            agg: dict = {}
            amounts: set[float] = set()
            for it in group:
                for key, val in (("company", it.company), ("bookeddate", it.bookeddate),
                                 ("amount", it.amount), ("summary", it.summary),
                                 ("user_note", it.user_note)):
                    if val not in (None, "") and key not in agg:
                        agg[key] = val
                if it.amount is not None:
                    amounts.add(round(float(it.amount), 2))
            if len(amounts) > 1:
                notes[vn] = [f"模板内该凭证有 {len(amounts)} 个不同发生额，取首行；请核对"]
            head = VH.head_from_template(vn, note="；".join(notes.get(vn, [])), **agg)
            if head:
                heads[vn] = head
        if not heads:
            return
        target = (VH.shard_of(self.part_json) if self.part_json
                  else VH.sidecar_path(self.out_dir))
        try:
            VH.record_many(target, heads)
            self._plog(f"任务模板序时账列已写入凭证头数据: {len(heads)} 个凭证"
                       f"（日期/金额/说明；未联网复核）")
        except Exception as e:
            self._plog(f"任务模板序时账写入失败（不影响下载）: {type(e).__name__}: {e}")

    def _record_voucher_head(self, vn: str, card_info: dict, grid=None,
                             company: str = "", user_note: str = ""):
        """把凭证头（bookeddate/摘要/金额）写进 sidecar（凭证头数据.json）。

        worker 模式写分片 凭证头_part_w{i}.json（父进程 parallel 合并）；
        单进程直接写批次主文件。写失败只记日志，绝不影响下载主流程。
        """
        from . import voucher_head as VH
        head = VH.head_from_card(vn, card_info or {}, grid=grid, company=company)
        if user_note:
            head["user_note"] = user_note   # 「凭证说明」列 → 随产物落盘
        target = (VH.shard_of(self.part_json) if self.part_json
                  else VH.sidecar_path(self.out_dir))
        final = VH.record_voucher(target, vn, head, source="download")
        # 日志打**合并后**终值：下载前模板头可能已填金额/日期，直接打本次 head
        # 会出现 amount=? 而 sidecar 终值有数的假象（2026-10-25 批次7 E8）
        amt = final.get("amount")
        tf = final.get("_template_fields") or []
        self._plog(f"  · 凭证头已记录: {vn} bookeddate={final.get('bookeddate') or '?'} "
                   f"amount={amt if amt is not None else '?'} "
                   f"摘要={'有' if final.get('summary') else '无'}"
                   f"（source={final.get('source')}"
                   + (f"；模板来源字段={'、'.join(tf)}" if tf else "") + "）")

    def _sync_cosmic(self):
        """把嗅探产物同步进 CosmicSession（每次开卡前调用，捕获增量）。"""
        cs = self.cosmic
        if cs is None:
            return
        cs.list_pid = cs.list_pid or self.list_pid
        cs.glhome_pid = cs.glhome_pid or self.glhome_pid
        if self.org_ids and not cs.org_ids:
            cs.org_ids = self.org_ids
        if self.date_codes:
            cs.date_codes.update(self.date_codes)
        if self.booktype_id:
            cs.booktype_id = self.booktype_id
        cs.mount_layout = cs.mount_layout or self.mount_layout

    def _sniff_request(self, req):
        """会话级网络嗅探：采集 列表/主控 pageId / 组织ids / 日期码 / 挂载layout / 当前卡片pid。"""
        try:
            from urllib.parse import unquote as _uq
            is_gl = "gl_voucher" in req.url
            is_home = "gl_newhome" in req.url
            if not (is_gl or is_home) or not req.post_data:
                return
            pd = _uq(req.post_data)
            m_pid = re.search(r"pageId=([^&]+)", pd)
            pid = m_pid.group(1) if m_pid else ""
            if is_gl:
                if "_gl_voucher_" in pid:
                    self._sniff_card_pid = pid
                    self._latest_card_pid = pid
                elif "KDEHKIRNBLG" in pid:
                    self.list_pid = pid
            if is_home:
                if pid.startswith("glroot"):
                    self.glhome_pid = pid
                # 卡片挂载形态的 layout（API v2 纯 API 开卡复用，[2806] 证据）
                if "_submaintab_" in pd and "_gl_voucher_" in pd and not self.mount_layout:
                    m_layout = re.search(r'"layout":\s*"(\[.*\])"', pd)
                    if m_layout:
                        self.mount_layout = m_layout.group(1)
            if "commonSearch" in req.url:
                m_org = re.search(r'"FieldName":\s*\[\s*"org\.id"\s*\]\s*,\s*"Value":\s*\[([^\]]+)\]', pd)
                if m_org:
                    ids = re.findall(r'"([^"]+)"', m_org.group(1))
                    if ids:
                        self.org_ids = ids
                m_bt = re.search(
                    r'"FieldName":\s*\[\s*"booktype\.id"\s*\]\s*,\s*"Value":\s*\[\s*"([^"]+)"', pd)
                if m_bt:
                    self.booktype_id = m_bt.group(1)
        except Exception:
            pass

    def _prepare_org_scope(self, page):
        """依次设置每个核算组织范围，累计 org.id 并集。

        UI 列表最终只显示最后一个范围；纯 API 搜索使用并集，不受影响。
        每个范围单独清空选择器，避免多选状态不确定（实测第二次不清空会卡在确定）。
        """
        union = set()
        for org in self.params.org_scope:
            prev = list(self.org_ids)
            V.set_org_scope(page, org, include_children=self.params.include_children,
                            clear=True)
            t0 = time.time()
            while time.time() - t0 < 15:
                if self.org_ids and self.org_ids != prev:
                    break
                page.wait_for_timeout(500)
            union.update(self.org_ids)
            self._plog(f"  · 组织范围 {org}: 捕获 {len(self.org_ids)} 个 org.id")
        self.org_ids = list(union)
        self._plog(f"  · 组织范围并集: {len(self.org_ids)} 个 org.id")

    def _keep_alive_tick(self):
        """长批次保活：距上次活动超过 --keep-alive 秒时发一次轻量 GET。"""
        if not self.keep_alive:
            return
        now = time.time()
        if now - self._last_keepalive < self.keep_alive:
            return
        self._last_keepalive = now
        try:
            ok = bool(self.cosmic and self.cosmic.ping())
        except SessionExpired:
            raise
        except Exception as e:
            self._plog(f"  · 保活请求失败（继续）: {type(e).__name__}: {e}")
            return
        self._plog(f"  · 保活请求{'成功' if ok else '未确认'}"
                   f"（每 {self.keep_alive}s）")

    def _relogin_session(self, page):
        """会话被挤出/空闲超时：清 Cookie 重登一次并重建 API 会话。"""
        s = self._geg_session
        if s is None:
            raise RuntimeError("会话被挤出/超时：无登录会话可重建")
        self._plog("  ↻ 会话被挤出/超时，清 Cookie 重新登录…")
        try:
            s.ctx.clear_cookies()
        except Exception:
            pass
        page = s.ensure_logged_in()
        self.list_pid = None
        self.glhome_pid = None
        self.org_ids = []
        self._sniff_card_pid = None
        self._latest_card_pid = None
        if not V._wait_text(page, "搜索凭证号", exact=False, timeout=2):
            V.open_voucher_list(page)
        self._prepare_org_scope(page)
        t0 = time.time()
        while time.time() - t0 < 45 and not (self.list_pid and self.glhome_pid
                                             and self.org_ids):
            time.sleep(0.5)
        if self.cosmic is not None:
            try:
                self.cosmic.close_download_pool()
            except Exception:
                pass
        from .apiclient import CosmicSession
        self.cosmic = CosmicSession(page)
        self._sync_cosmic()
        self._last_keepalive = time.time()
        self._plog(f"  ✓ 重新登录并重建 API 会话"
                   f"（org_ids={len(self.org_ids)}个）")
        return page

    # ---------- 主流程 ----------
    def run(self) -> Path:
        t_run = time.time()
        self.params, self.items = parse_task(self.input_xlsx)
        self.out_dir.mkdir(parents=True, exist_ok=True)
        # 清理旧版的压缩包/日志/分片/旧底稿，批次目录只保留三样产物
        # （worker 不可清理共享 out_dir，否则会删掉其它 worker 的产物）
        if self.part_json is None:
            for pat in ("*.zip", "_progress.log", "_progress_w*.log",
                        "_part_w*.json",
                        "_parallel_stats.json", "抽凭底稿.xlsx",
                        "抽凭底稿_最新.xlsx", "输出产物清单.xlsx",
                        "输出产物清单_最新.xlsx", "凭证头数据.json",
                        "凭证头_part_w*.json"):
                for old in self.out_dir.glob(pat):
                    try:
                        old.unlink()
                    except OSError:
                        pass
        try:
            self.log_path.unlink(missing_ok=True)
        except OSError:
            pass
        # 输出目录保留任务输入模板（worker 由父进程统一复制）
        if self.part_json is None:
            tpl = self.out_dir / f"任务模板{self.input_xlsx.suffix or '.xlsx'}"
            try:
                if self.input_xlsx.resolve() != tpl.resolve():
                    shutil.copy2(self.input_xlsx, tpl)
            except Exception as e:
                self._plog(f"任务模板复制失败（不影响下载）: {e}")
        self._voucher_cache = {}
        self._src_cache = None
        # 源单附件共享缓存：并发 worker 共用同一 out_dir/_cache_src，单进程任务同样能
        # 在“多张凭证共享同一上游单据”时省掉重复下载（批次14 A）
        from .dlcache import CACHE_DIRNAME, SharedDownloadCache
        cache_root = self.out_dir / CACHE_DIRNAME
        if self.part_json is None:
            shutil.rmtree(cache_root, ignore_errors=True)   # 清上一次崩溃残留
        self._src_cache = SharedDownloadCache(cache_root, log=self._plog)
        self._plog(f"源单下载缓存: {cache_root}（跨 worker 复用同一附件）")
        if self.params.approval and not self.approval:
            self.approval = True
            self._plog("Sheet1「是否下载审批流」= 是，已开启审批流下载")
        try:
            from .ocr import backend_info
            self._plog(f"OCR 后端（配置）: {backend_info()}")
        except Exception as e:
            self._plog(f"OCR 后端检测失败（不影响下载）: {e}")
        from .template import LAST_WARNINGS
        if LAST_WARNINGS:
            self._plog(f"输入检查: {len(LAST_WARNINGS)} 条告警（仍会尝试下载）")
            for w in LAST_WARNINGS[:5]:
                self._plog(f"  * {w}")
        uniq = {}
        for it in self.items:
            uniq.setdefault((it.voucher_no, it.audit_test), []).append(it)
        if self.shard is not None:
            uniq = {k: v for k, v in uniq.items() if k[0] in self.shard}
            self._plog(f"并发分片：本 worker 负责 {len(uniq)} 个(凭证号+所属科目和审计程序)")
        self._uniq = uniq
        self._done_keys = set()
        self._plog(f"明细 {len(self.items)} 行，去重后 {len(uniq)} 个(凭证号+所属科目和审计程序)待下载")
        self._record_template_heads()

        # 网络可达性预检
        self._plog("预处理完成，启动浏览器…")
        with GegSession(headless=self.headless, creds_path=self.creds_path,
                        profile_dir=self.profile_dir) as s:
            self._geg_session = s
            if self.fresh_session:
                # 服务端按会话保留已打开卡片；卡片已开时 entryRowClick 只返回 activate，
                # 没有 showForm，loadData 也无法重来。每批任务强制新登录会话。
                try:
                    s.ctx.clear_cookies()
                    self._plog("已清除旧 Cookie（本次使用全新登录会话）")
                except Exception as e:
                    self._plog(f"清除 Cookie 失败（继续）: {e}")
            page = s.ensure_logged_in()
            self._plog("已登录主控台")
            page.on("request", self._sniff_request)
            V.open_voucher_list(page)
            self._prepare_org_scope(page)
            self._plog(f"核算组织范围已设置: {self.params.org_scope}")
            # 等嗅探到 list_pid / glhome_pid / org_ids（列表确定后会自动刷新网格）
            t0 = time.time()
            while time.time() - t0 < 45 and not (self.list_pid and self.glhome_pid
                                                 and self.org_ids):
                time.sleep(0.5)
            self._plog(f"嗅探完成: list_pid={bool(self.list_pid)}, "
                       f"glhome={bool(self.glhome_pid)}, org_ids={len(self.org_ids)}个, "
                       f"日期码={self.date_codes or '默认 66/68/63'}")

            if self.api_mode == "api":
                from .apiclient import CosmicSession
                self.cosmic = CosmicSession(page)
                self._sync_cosmic()
                page.wait_for_timeout(1000)
                if not (self.cosmic.list_pid and self.cosmic.glhome_pid
                        and self.cosmic.org_ids):
                    raise RuntimeError(
                        "API 会话参数缺失: "
                        f"list_pid={bool(self.cosmic.list_pid)} "
                        f"glhome={bool(self.cosmic.glhome_pid)} "
                        f"org_ids={len(self.cosmic.org_ids)}")
                self._plog("API 会话就绪（纯 API 主路径，列表页不再随凭证切换）")

            for idx, (key, group) in enumerate(uniq.items(), 1):
                vn, test = key
                try:
                    self._keep_alive_tick()
                    self._process_one(page, vn, test, group)
                except Exception as e:
                    self._plog(f"[{idx}/{len(uniq)}] {vn} 处理异常: {type(e).__name__}: {e}")
                    ne = f"{type(e).__name__}: {e}"
                    for it in group:
                        it.status = STATUS_FAILED
                        it.note = ne
                    # 同凭证的其余「所属科目和审计程序」不要再开卡（会撞 activate 级联）；直接复用失败结论
                    self._voucher_cache.setdefault(vn, {
                        "company": "", "dir": "", "files": [],
                        "status": STATUS_FAILED, "note": ne})
                self._done_keys.add(key)
                # 阶段性写底稿（worker 模式写分片 JSON）
                self._write_workbook()
            # 任务结束清 Cookie，避免持久化 profile 遗留可复用 token
            # （--reuse-session 时保留，供下一次显式复用）
            if self.fresh_session:
                try:
                    s.ctx.clear_cookies()
                    self._plog("已清除会话 Cookie（任务结束）")
                except Exception as e:
                    self._plog(f"清除会话 Cookie 失败（不影响产物）: {e}")
            else:
                self._plog("保留会话 Cookie（--reuse-session）")

        # 任务完成后复位输入模板（仅 *模板*.xlsx；输出目录里的任务副本保留）
        if self.reset_template and self.part_json is None \
                and "模板" in self.input_xlsx.stem:
            try:
                from .template import reset_task_template
                if reset_task_template(self.input_xlsx):
                    self._plog(f"输入模板已复位: {self.input_xlsx.name}"
                               f"（明细清空、日期恢复默认；序时账/凭证说明列一并清除）")
            except Exception as e:
                msg = f"输入模板复位失败（不影响产物；请关闭 Excel 后重跑或手动清空）: {e}"
                self._plog(msg)
                print(f"\n!! {msg}", flush=True)   # 同步打到控制台，避免只在日志里被错过

        if self.cosmic is not None:
            try:
                self.cosmic.close_download_pool()
            except Exception:
                pass
        self._write_workbook(force=True)
        if self._wb_dirty:
            # 产物清单仍被 Excel 占用：另存一份，保证本次结果不丢
            alt = self.out_dir / "输出产物清单_最新.xlsx"
            try:
                from .excel_out import write_workbook
                write_workbook(self.items, self.params, alt)
                self._wb_dirty = False
                self._plog(f"产物清单被占用，已另存: {alt.name}")
            except Exception as e:
                self._plog(f"产物清单另存失败: {type(e).__name__}: {e}")
        # 单进程任务结束：共享缓存无保留价值（worker 模式由并发父进程统一清理）
        if self.part_json is None and self._src_cache is not None:
            self._src_cache.cleanup()
        self._plog(f"任务完成（总耗时 {time.time()-t_run:.1f}s）")
        return self.out_dir


    def _ensure_on_list(self, page, vn: str):
        """确保当前在凭证列表页（搜索框可见）——分层策略（升级后实测）。

        1. 已在列表 → 直接返回
        2. 在凭证卡片（工具栏有可见『退出』）→ 点退出回列表
        3. 停在源单/其他页签 → 点页签栏『凭证列表』（点矩形上半部，中心点会落在页签外）
        4. 兜底 → 退回主控台重开列表
        任一路径成功后轮询搜索框（大网格重载可达 30s+），再恢复过滤条件。
        """
        import datetime
        import time as _tm

        def _has_box():
            return page.evaluate("""() => [...document.querySelectorAll('input')].some(i =>
                (i.placeholder || '').includes('搜索凭证号') && i.offsetWidth)""")

        def _wait_box(timeout=45):
            t0 = _tm.time()
            while _tm.time() - t0 < timeout:
                page.wait_for_timeout(1500)
                if _has_box():
                    return True
            return False

        if _has_box():
            return True
        self._plog("  · 不在凭证列表，重新定位…")

        # 层1.5：尝试关闭卡片页签（× 紧贴"凭证"页签）——列表若保活则秒回（免大网格重载）
        close_pos = page.evaluate("""() => {
            const tabs = [...document.querySelectorAll('*')].filter(e => {
                if (e.children.length !== 0) return false;
                if (e.textContent.trim() !== '凭证') return false;
                const r = e.getBoundingClientRect();
                return r.width > 0 && r.y > 30 && r.y < 60;
            });
            if (!tabs.length) return null;
            const r = tabs[tabs.length - 1].getBoundingClientRect();
            return {x: r.x + r.width + 10, y: r.y + r.height / 2};
        }""")
        if close_pos:
            page.mouse.click(close_pos["x"], close_pos["y"])
            if _wait_box(6):          # 保活成功应 <6s 出现搜索框
                self._plog("  · 关卡片页签后列表保活，免重载 ✓")
                self._restore_filters(page, vn)
                return True

        # 层2：卡片工具栏退出
        try:
            el = V.GegSession.visible_text_handle(page, "退出")
            if el is not None:
                V.GegSession.js_click(page, el, "退出卡片")
                if _wait_box(30):
                    self._restore_filters(page, vn)
                    return True
        except Exception:
            pass

        # 层3：页签栏"凭证列表"（点上半部）
        tab = page.evaluate("""() => {
            const cands = [...document.querySelectorAll('*')].filter(e => {
                if (e.children.length !== 0) return false;
                if (e.textContent.trim() !== '凭证列表') return false;
                const r = e.getBoundingClientRect();
                return r.width > 0 && r.y > 20 && r.y < 70;
            });
            if (!cands.length) return null;
            const r = cands[cands.length - 1].getBoundingClientRect();
            return {x: r.x + r.width/2, y: r.y + Math.min(r.height/2, 12)};
        }""")
        if tab:
            page.mouse.click(tab["x"], tab["y"])
            if _wait_box(45):
                self._restore_filters(page, vn)
                return True

        # 层4：回主控台重开
        try:
            page.goto(f"{BASE_HOST}/ierp/?formId=pc_main_console")
            page.wait_for_timeout(4000)
        except Exception:
            pass
        V.open_voucher_list(page)
        self._restore_filters(page, vn, full=True)
        return True

    def _restore_filters(self, page, vn: str, full: bool = False):
        """列表恢复后重设过滤条件（组织范围+日期预设）。

        列表页签保活时组织过滤仍在（输入框保留多选值）→ 跳过重设，省 ~14s/张；
        判断不准的兜底：后续搜索无结果时会再次调用本方法并强制 full=True。
        """
        import datetime
        org_input = page.evaluate("""() => {
            const inputs = [...document.querySelectorAll('input')];
            const el = inputs.find(i => (i.value || '').includes('；') && i.value.length > 20);
            return el ? el.value : '';
        }""")
        already = bool(org_input)
        if full or not already:
            if full:
                for org in self.params.org_scope:
                    V.set_org_scope(page, org, include_children=self.params.include_children)
            else:
                V.set_org_scope(page, self.params.org_scope[0],
                                include_children=self.params.include_children)
        else:
            self._plog("  · 组织过滤仍在，跳过重设")
        year = V.voucher_year(vn)
        cy = datetime.date.today().year
        preset = "今年" if year == cy else ("去年" if year == cy - 1 else None)
        if preset:
            V.set_date_preset(page, preset)
        set_marker(page, year)

    def _process_one(self, page, vn: str, test: str, items: list):
        """凭证处理主路径：纯 API（2026-10-19 破案后）。

        API 失败默认标红待复核（P0：不静默判无附件）；如需旧 UI 链路兜底，
        设置 runner.ui_fallback=True。
        """
        if V.dismiss_session_modal(page):
            self._plog("  · 已关闭遗留的会话超时提示（继续）")
        if self.api_mode == "api":
            try:
                return self._process_one_api(page, vn, test, items)
            except SessionExpired as e:
                self._plog(f"  ⚠ 会话被挤出/超时: {e}")
                try:
                    page = self._relogin_session(page)
                except SessionExpired as e2:
                    raise RuntimeError(f"会话被挤出/超时（重登后仍失败）: {e2}")
                except Exception as e2:
                    raise RuntimeError(
                        f"会话被挤出/超时（重登失败: {type(e2).__name__}: {e2}）")
                try:
                    return self._process_one_api(page, vn, test, items)
                except SessionExpired as e2:
                    raise RuntimeError(f"会话被挤出/超时（重登后仍失败）: {e2}")
            except Exception as e:
                if not self.ui_fallback:
                    raise
                self._plog(f"  ↓ API 失败，降级 UI 链路: {type(e).__name__}: {e}")
                if self.naming_style != "voucher" or self.approval:
                    self._plog("  · UI 降级链路回单按 voucher 命名且不生成审批流；"
                               "如需回单 docno/审批请重跑该凭证")
                try:
                    self._process_one_ui(page, vn, test, items)
                finally:
                    self._reprepare_api(page)
                return
        return self._process_one_ui(page, vn, test, items)

    def _process_one_api(self, page, vn: str, test: str, items: list):
        """纯 API 单凭证：搜索 → 开卡 → 发票 → 回单 → 源单 → 直链下载 → 对账。"""
        import hashlib
        import time as _tm

        cs = self.cosmic
        if cs is None:
            raise RuntimeError("API 会话未初始化")
        if self._src_cache is None:
            # 兜底：不经过 run() 直接调用（离线测试/脚本复用）也能有共享缓存
            from .dlcache import CACHE_DIRNAME, SharedDownloadCache
            self._src_cache = SharedDownloadCache(
                self.out_dir / CACHE_DIRNAME, log=self._plog)
        self._gl_invoice_container = False
        self._sync_cosmic()

        # 同凭证出现在多个「所属科目和审计程序」：复用首次下载结果，避免重复开卡（服务端会 activate）
        cached = self._voucher_cache.get(vn)
        if cached:
            if cached.get("status") == STATUS_NO_VOUCHER:
                for it in items:
                    it.status = STATUS_NO_VOUCHER
                self._plog(f"▶ 凭证 {vn}（{test}）· 复用：无凭证")
                return
            if cached.get("status") == STATUS_FAILED and not cached.get("dir"):
                for it in items:
                    it.status = STATUS_FAILED
                    it.note = cached.get("note", "")
                self._plog(f"▶ 凭证 {vn}（{test}）· 复用：前次失败，跳过重复开卡")
                return
            company = cached["company"]
            target_dir = self.out_dir / company / _safe_name(test) / _safe_name(vn)
            target_dir.mkdir(parents=True, exist_ok=True)
            for old in target_dir.iterdir():
                if old.is_file():
                    old.unlink()
            src_dir = Path(cached["dir"])
            copied, missing = [], []
            for name in cached["files"]:
                src = src_dir / name
                if src.exists():
                    shutil.copy2(src, target_dir / name)
                    copied.append(name)
                else:
                    missing.append(name)
            for name in cached.get("approval_files", []):
                src = src_dir / name
                if src.exists():
                    shutil.copy2(src, target_dir / name)
            common_note = "；".join(x for x in (cached.get("note", ""),
                                               cached.get("naming_note", ""),
                                               cached.get("approval_note", "")) if x)
            if missing:
                status = STATUS_FAILED
                note = ("复用同凭证结果时源文件缺失: " + "、".join(missing[:8])
                        + (("；" + common_note) if common_note else ""))
            else:
                status = cached["status"]
                note = common_note
            for it in items:
                it.local_dir = str(target_dir)
                it.attachments = copied
                it.status = status
                it.note = note
            self._plog(f"▶ 凭证 {vn}（{test}）· 复用同凭证结果 "
                       f"{len(copied)}/{len(cached['files'])} 个文件"
                       + ("（源文件缺失）" if missing else ""))
            return

        import datetime
        year = V.voucher_year(vn)
        cy = datetime.date.today().year
        if year and (year < 2000 or year > cy + 1):
            raise RuntimeError(f"凭证年份异常: {vn} → {year}")

        self.approval_files = []
        approval_note = ""
        naming_notes = []          # 号码识别失败的可见降级说明（发票/回单）
        t_all = _tm.time()
        self._plog(f"▶ 凭证 {vn}（{test}）[API]")
        cs.reset_card()
        cs.refresh_download_pool()
        downloaded_urls = set()
        download_jobs = []
        errors = []           # 下载动作失败（网络/接口异常）→ 状态「失败」
        recon_errors = []     # 对账不平（数据判断）→ 状态「部分下载，待人工复核」
        business_notes = []   # 业务事实（如该单据未关联发票）→ 已下载+备注
        files = []

        # ---- 搜索 ----
        t0 = _tm.time()
        vid, rows = cs.search_voucher(vn)
        attempts = getattr(cs, "last_search_attempts", []) or []
        no_data_kw = ("没有符合条件", "无数据", "未查询到", "没有数据")

        def _abnormal(a):
            if a.get("exception"):
                return a["exception"]
            dbg = a.get("debug") or ""
            if "errorTitle" in dbg:
                return dbg
            if "ShowNotificationMsg" in dbg and not any(k in dbg for k in no_data_kw):
                return dbg
            return ""

        if attempts:
            self._plog("  · 搜索尝试: " + ", ".join(
                f"{a['label']}=" + ("命中" if a["hit"] else
                                    ("异常" if _abnormal(a) else f"{a['rows']}行"))
                for a in attempts))
        if not vid:
            # P0：服务端报错/toast 不能静默判“无凭证”；只有明确的无数据提示才按无凭证。
            # 年份主查询异常 → 失败；跨年/无日期兜底异常只记录，不掩盖“确实无此凭证”。
            primary_err = [(a["label"], _abnormal(a)) for a in attempts
                           if a.get("kind") == "primary" and _abnormal(a)]
            for a in attempts:
                if a.get("kind") != "primary" and _abnormal(a):
                    self._plog(f"  · 兜底查询异常（{a['label']}）: "
                               f"{str(_abnormal(a))[:120]}")
            if primary_err:
                label, msg = primary_err[0]
                raise RuntimeError(f"搜索失败/服务端提示（{label}）: {str(msg)[:220]}")
            self._plog(f"  ✗ 未查到凭证 → {STATUS_NO_VOUCHER}")
            for it in items:
                it.status = STATUS_NO_VOUCHER
            self._voucher_cache[vn] = {"status": STATUS_NO_VOUCHER, "files": [],
                                       "company": "", "dir": "", "note": ""}
            return
        self._plog(f"  · 搜索命中 {len(rows)} 行，{_tm.time()-t0:.1f}s")

        # ---- 开卡 + 卡片元数据 ----
        t0 = _tm.time()
        card_pid = cs.open_card(vid, rows=rows)
        cinfo = cs.card_info
        company = _safe_name(cinfo.get("org_name") or items[0].company or "未识别公司")
        target_dir = self.out_dir / company / _safe_name(test) / _safe_name(vn)
        target_dir.mkdir(parents=True, exist_ok=True)
        # 重跑同一凭证：清掉上次残留文件，避免旧附件混入 zip、干扰本次对账
        for old in target_dir.iterdir():
            if old.is_file():
                old.unlink()
        for it in items:
            it.local_dir = str(target_dir)
        expected_att = cinfo.get("attachment_count")
        self._plog(f"  · 开卡 {_tm.time()-t0:.1f}s 公司={company} "
                   f"期间={cinfo.get('period','?')} 附件基准={expected_att}")
        self._plog(f"  · card_pid={card_pid}")

        # 凭证头 sidecar：卡片元数据 + entries 网格（摘要/金额）；失败不影响下载
        try:
            self._record_voucher_head(
                vn, cinfo, grid=getattr(cs, "_last_grid", None),
                company=items[0].company if items else "",
                user_note=items[0].user_note if items else "")
        except Exception as e:
            self._plog(f"  · 凭证头写入失败（不影响下载）: {type(e).__name__}: {e}")

        # 分类去重：跨类别同内容各存一份（发票/回单/源单互不抑制），
        # 否则 source_n 会因"同内容已被发票保存"而少计，制造对账误判。
        saved_hashes = {"invoice": set(), "receipt": set(), "source": set()}

        def save(name: str, data: bytes, category: str = "source"):
            _validate_attachment(name, data)
            # 服务器扩展名错标（批次15 F：扣款说明.jpg 实为 PNG）→ 按内容修正
            fixed, fix_note = _correct_attachment_ext(name, data)
            if fix_note:
                naming_notes.append(fix_note)
                self._plog(f"  · {fix_note}")
            name = fixed
            h = hashlib.md5(data).hexdigest()
            hs = saved_hashes.setdefault(category, set())
            if h in hs:
                return None
            hs.add(h)
            name = _safe_name(name)
            p = target_dir / name
            if p.exists():
                if p.read_bytes() == data:
                    return p.name          # 同一内容已落盘（重跑），计入本次结果
                stem, ext = p.stem, p.suffix
                n = 2
                while p.exists():
                    p = target_dir / f"{stem}-{n}{ext}"
                    n += 1
                name = p.name
            p.write_bytes(data)
            return name

        # ---- F 发票（弹窗类；必须在 selectTab(relationtab) 之前/之后均可，先做）----
        invoice_n = 0
        expected_inv = 0
        t0 = _tm.time()
        try:
            entries, toast, expected_inv = cs.invoice_entries()
            fb_internal = bool(entries) and toast == "DOWNLOAD_ALL_FALLBACK"
            # 批次17 P2-2：『下载所有文件』返回数 < 查看器计数 → 逐票 UI 兜底
            # （20039：zip 仅 1 张、人工逐票可下；协议实测=点缩略图→侧边栏下载发票文件）
            # 批次18 某批次两凭证：download_all 无链接时走 DOWNLOAD_ALL_FALLBACK
            # 直取查看器（只得到内部单据 1 个），逐票兜底**不能**因 fb_internal 跳过
            # ——按「已有发票号文件数 < 查看器计数」判定缺票，两种分支同用。
            inv_have = {Path(e["name"]).stem for e in entries
                        if re.fullmatch(r"\d{8,}", Path(e["name"]).stem)}
            if expected_inv and len(inv_have) < expected_inv:
                # 外层重试（批次18 用户反馈：169 首跑 want=11 只补到 6、对账 8 vs 13
                # ——UI 懒加载+单次回卷在单轮内容易漏票，但重开查看器再扫就能取到，
                # 用户手工第二轮 want=5 即补全）。口径：补到够，或连续两轮无新增，
                # 或达 4 轮上限（每轮重开查看器，DOM 重建天然清掉去重标记）。
                rounds = 0
                no_progress = 0
                total_extra = 0
                while (len(inv_have) < expected_inv and rounds < 4
                       and no_progress < 2):
                    want_now = expected_inv - len(inv_have)
                    try:
                        extra = cs.invoice_per_invoice_dl(
                            set(inv_have), want=want_now)
                    except SessionExpired:
                        raise
                    except Exception as e:
                        extra = []
                        self._plog(f"  · 逐票下载兜底失败（{type(e).__name__}: {e}）")
                    rounds += 1
                    if extra:
                        entries.extend(extra)
                        total_extra += len(extra)
                        inv_have.update(Path(e["name"]).stem for e in extra)
                        no_progress = 0
                        self._plog(f"  · 逐票兜底第{rounds}轮补下 {len(extra)} 张发票: "
                                   + ", ".join(e["name"] for e in extra))
                    else:
                        no_progress += 1
                if total_extra:
                    self._plog(f"  ✓ 逐票兜底共 {rounds} 轮补下 {total_extra} 张发票"
                               f"（现有 {len(inv_have)}/{expected_inv}）")
                if len(inv_have) < expected_inv:
                    _tr = getattr(cs, "last_debug", {}).get("per_inv_trace", [])
                    self._plog(f"  ⚠ 逐票兜底仍未补齐（发票文件{len(inv_have)} "
                               f"< 查看器计数{expected_inv}，共 {rounds} 轮），"
                               f"转人工逐票核对 trace={str(_tr)[:400]}")
            if entries:
                for i, e in enumerate(entries, 1):
                    ext = Path(e["name"]).suffix or _detect_ext(e["data"], ".ofd")
                    stem = Path(e["name"]).stem
                    inv_no = stem if re.fullmatch(r"\d{8,}", stem) else None
                    # 发票号在下载环节已确定（zip 内文件名=<发票号>），固定按
                    # 发票NO.<发票号> 命名，不跟随 --naming；仅号源异常时回退凭证号。
                    if e.get("preview_shot"):
                        # 批次17 80151：无下载入口只能预览的数电发票——截图佐证，
                        # 命名显式区分，不冒充原件；备注说明并计入已取证据。
                        name = f"{vn} 发票预览截图-{_safe_name(stem.replace('-preview', ''))}{ext}"
                        business_notes.append(
                            f"发票 {stem.replace('-preview', '')} 无下载入口"
                            f"（预览未返回 PDF/OFD），已存预览截图佐证（非原件）")
                    elif e.get("fallback"):
                        # 批次15 E：『下载所有文件』无链接时直取的查看器文件。
                        # 批次17 用户反馈（5862026010117/010050）：此处拿到的多是
                        # **申请单/报销单等内部单据**，原名「发票查看器N-」会让下游
                        # 误当发票 —— 改中性名「查看器附件N-」，并在备注写明非发票。
                        name = f"{vn} 查看器附件{i}-{_safe_name(e['name'])}"
                        business_notes.append(
                            f"查看器附件{i}（{_safe_name(e['name'])}）非发票"
                            "（多为申请单/报销单），已按中性名保存")
                    elif inv_no:
                        name = f"发票NO.{_safe_name(inv_no)}{ext}"
                    else:
                        name = f"{vn} 发票{i}{ext}"
                        naming_notes.append(
                            f"发票{i}未识别发票号，已按凭证号命名")
                    kept = save(name, e["data"], "invoice")
                    if kept:
                        files.append(kept)
                        invoice_n += 1
                if fb_internal:
                    business_notes.append(
                        "发票：『下载所有文件』未返回链接，已直取查看器文件 "
                        + "、".join(_safe_name(e["name"]) for e in entries[:3])
                        + "（非发票文件，人工确认为内部单据；如需原票请人工打开查看器核对）")
                    self._plog(f"  · 发票『下载所有文件』无链接，直取查看器文件 "
                               f"{len(entries)} 个（内部单据口径，不计失败）")
                else:
                    self._plog(f"  ✓ 发票 {len(entries)} 个（保存 {invoice_n} 个）: "
                               + ", ".join(e["name"] for e in entries[:6]))
                if expected_inv and len(entries) != expected_inv:
                    recon_errors.append(
                        f"发票对账不平: 文件{len(entries)} vs 查看器计数{expected_inv}")
                    self._plog(f"  ⚠ 发票对账不平: 文件{len(entries)} vs {expected_inv}")
                if invoice_n < len(entries):
                    self._plog(f"  · 发票中 {len(entries)-invoice_n} 个文件与已下载内容重复，已去重")
            else:
                # 业务级提示（该单据确未关联发票）不是下载失败——批次12 曾把
                # 5/7 张误标「失败」，误导重跑与下游（2026-10-29 报告 B）。
                if toast and any(k in toast for k in NO_INVOICE_BIZ_HINTS):
                    business_notes.append(
                        f"业务：{str(toast).strip()[:120]}（该单据未关联发票，非漏收）")
                    self._plog(f"  · 无发票（{toast}）")
                elif toast and any(k in toast for k in NO_INVOICE_HINTS):
                    self._plog(f"  · 无发票（{toast}）")
                elif toast and "GL容器" in toast:
                    self._gl_invoice_container = True
                    self._plog(f"  · 凭证级查看器为 gl 容器，发票改由收票单（AVT）路径提取")
                else:
                    # 查看器无结果=不确定（对账类），不是动作失败 → 部分下载
                    recon_errors.append(f"发票查看器未返回有效结果（{toast or '无提示'}）")
                    self._plog(f"  ⚠ 发票结果不确定: {toast}")
        except SessionExpired:
            raise
        except Exception as e:
            errors.append(f"发票: {e}")
            self._plog(f"  · 发票失败: {e}")
        self._plog(f"  · 发票段 {_tm.time()-t0:.1f}s")
        if self._gl_invoice_container and V.dismiss_session_modal(page, wait_ms=800):
            self._plog("  · 已关闭 gl 容器触发的会话超时提示（发票走 AVT 路径）")
        self._keep_alive_tick()

        # ---- R 回单（必须在 selectTab(relationtab) 之前：切标签后 showelecreceipt 会失效）----
        receipt_n = 0
        t0 = _tm.time()
        try:
            urls, toast = cs.receipt_urls()
            if urls:
                # 页内批量下载失败时逐 URL 回退（单张失败不再一票否决整批回单；
                # 与源单附件的重试策略对齐，2026-10-24 评审 P2）
                try:
                    datas = cs.download_batch(urls)
                except SessionExpired:
                    raise
                except Exception as e:
                    self._plog(f"  · 批量下载回单失败（{type(e).__name__}），改为逐个下载")
                    datas = []
                    for u in urls:
                        try:
                            datas.append(cs.download(u))
                        except Exception as e2:
                            datas.append(None)
                            self._plog(f"  · ⚠ 回单直链下载失败，跳过该张: {e2}")
                    urls = [u for u, d in zip(urls, datas) if d is not None]
                    datas = [d for d in datas if d is not None]
                    if not datas:
                        errors.append("回单: 全部直链逐个下载失败")
                        self._plog("  · ⚠ 回单逐个下载全部失败")
                for i, (u, data) in enumerate(zip(urls, datas), 1):
                    ext = _detect_ext(data, ".pdf")
                    receipt_nos = []
                    if self.naming_style == "docno":
                        try:
                            from .ocr import extract_receipt_nos
                            receipt_nos, ocr_src = extract_receipt_nos(data)
                        except Exception as e:
                            receipt_nos, ocr_src = [], f"error: {e}"
                        if not self._ocr_backend_logged:
                            try:
                                from .ocr import backend_info
                                self._plog(f"  · OCR 实际后端: {backend_info()}")
                            except Exception:
                                pass
                            self._ocr_backend_logged = True
                        if receipt_nos:
                            self._plog(f"  · 回单{i} OCR 号码 "
                                       f"{'、'.join(receipt_nos)}（{ocr_src}）")
                        else:
                            self._plog(f"  · ⚠ 回单{i} 未识别号码（{ocr_src}），回退凭证号命名")
                    if receipt_nos:
                        safe_nos = [_safe_name(n) for n in receipt_nos]
                        name = f"回单NO.{'、NO.'.join(safe_nos)}{ext}"
                    else:
                        name = f"{vn} 回单{i}{ext}"
                    if self.naming_style == "docno" and not receipt_nos:
                        naming_notes.append(
                            f"回单{i}未识别回单号，已按凭证号命名")
                    kept = save(name, data, "receipt")
                    if kept:
                        files.append(kept)
                        receipt_n += 1
                self._plog(f"  ✓ 回单 {len(urls)} 个")
            elif toast and any(k in toast for k in (
                    "没有关联", "无关联", "无回单", "无电子回单",
                    "没有上游", "无上游")):
                self._plog(f"  · 无回单（{toast}）")
            else:
                errors.append(f"回单查看器未返回有效结果（{toast or '无提示'}）")
                self._plog(f"  ⚠ 回单结果不确定: {toast}")
        except SessionExpired:
            raise
        except Exception as e:
            errors.append(f"回单: {e}")
            self._plog(f"  · 回单失败: {e}")
        self._plog(f"  · 回单段 {_tm.time()-t0:.1f}s")
        self._keep_alive_tick()

        # ---- S 源单（最后；selectTab 一次性，vchr_pid 缓存复用）----
        source_n = 0
        avt_inv_expected = 0
        avt_inv_saved = 0
        avt_seen = set()
        t0 = _tm.time()
        try:
            groups = cs.relation_groups()
            if not groups:
                rel_err = getattr(cs, "last_relation_error", None)
                if rel_err:
                    errors.append(f"关联信息打开失败: {str(rel_err)[:160]}")
                    self._plog(f"  ⚠ 关联信息打开失败: {str(rel_err)[:160]}")
                elif expected_att:
                    recon_errors.append(f"关联信息为空但卡片有附件基准{expected_att}")
                self._plog("  · 无关联源单")
            else:
                self._plog("  源单 " + str([(g["type"], [r["billno"] for r in g["rows"]])
                                            for g in groups]))
                seen_bills = set()
                sn = 0
                for g in sorted(groups, key=lambda x: _source_priority(x.get("type", ""))):
                    for r in g["rows"]:
                        num = r["billno"]
                        # 不同单据类型组独立编号；只跳过同一组内的重复行，避免跨组漏开
                        key = (g.get("suffix", ""), num)
                        if key in seen_bills:
                            continue
                        seen_bills.add(key)
                        try:
                            flist, info = cs.source_files(g, r["row"])
                            if self.approval and not self.approval_files \
                                    and getattr(info, "get", None) and info.get("pid"):
                                try:
                                    agroups = cs.approval_details(info["pid"])
                                    if agroups:
                                        from .approval import render_png, write_json
                                        png = target_dir / f"{vn} 审批流1.png"
                                        js = target_dir / f"{vn} 审批流1.json"
                                        render_png(agroups, company, vn,
                                                   cinfo.get("period", ""), png)
                                        write_json(agroups, js)
                                        self.approval_files = [png.name, js.name]
                                        self._plog(f"  ✓ 审批流: {g['type']} → {png.name}"
                                                   f"（{len(agroups)} 节点）")
                                except SessionExpired:
                                    raise
                                except Exception as e:
                                    approval_note = f"审批流未取得: {type(e).__name__}: {e}"
                                    self._plog(f"  ⚠ 审批流失败: {e}")
                            # 收票单（AVT）：凭证级查看器不含票、attachmentpanel 也常为空，
                            # 发票号/版式文件路径在源单 loadData 的 k/v 字段里。
                            is_avt = ("收票单" in (g.get("type") or "")
                                      or str(num).upper().startswith("AVT"))
                            if is_avt and getattr(info, "get", None):
                                invs = cs.source_invoice_entries(info)
                                if invs:
                                    self._plog(f"  · 收票单 {num}: {len(invs)} 个发票字段")
                                for ent in invs:
                                    no = str(ent.get("invoiceno") or "").strip()
                                    path = str(ent.get("path") or "").strip()
                                    if not no or no in avt_seen:
                                        continue
                                    avt_seen.add(no)
                                    avt_inv_expected += 1
                                    if not path:
                                        errors.append(
                                            f"收票单 {num} 有发票号 {no} 但无版式文件，需人工")
                                        self._plog(f"  ⚠ 收票单 {num} 发票 {no} 无版式文件")
                                        continue
                                    try:
                                        data = cs.download(_avt_download_url(path))
                                        default_ext = Path(path).suffix.lower()
                                        if default_ext not in (".pdf", ".ofd"):
                                            default_ext = ".pdf"
                                        ext = _detect_ext(data, default_ext)
                                        name = f"发票NO.{_safe_name(no)}{ext}"
                                        kept = save(name, data, "invoice")
                                        if kept:
                                            files.append(kept)
                                            avt_inv_saved += 1
                                            self._plog(f"  ✓ 收票单发票 {no} → {kept}")
                                        elif (target_dir / name).exists():
                                            avt_inv_saved += 1
                                    except SessionExpired:
                                        raise
                                    except Exception as e:
                                        errors.append(f"收票单 {num} 发票 {no}: {e}")
                                        self._plog(f"  ⚠ 收票单发票 {no} 下载失败: {e}")
                            if flist is None:
                                errors.append(f"源单 {num}: 打开失败 {str(info)[:80]}")
                                self._plog(f"  · 源单 {num} 打开失败 {info}")
                                continue
                            node_n = info.get("node_count", 0)
                            if node_n and not flist:
                                errors.append(
                                    f"源单 {num}: 有{node_n}个文件节点但无下载直链（P0）")
                                self._plog(f"  ⚠ 源单 {num} 有{node_n}节点无直链")
                                continue
                            if not flist:
                                self._plog(f"  · 源单 {num}（{g['type']}）无附件")
                                continue
                            new_files = []
                            for f in flist:
                                if f["url"] in downloaded_urls:
                                    continue
                                downloaded_urls.add(f["url"])
                                new_files.append(f)
                            dup_n = len(flist) - len(new_files)
                            if dup_n:
                                self._plog(f"  · 源单 {num}: 跳过 {dup_n} 个重复直链")
                            if not new_files:
                                self._plog(f"  · 源单 {num}（{g['type']}）附件均为重复，已跳过")
                                continue
                            for f in new_files:
                                sn += 1
                                key = self._src_cache.key_for(
                                    g["type"], num, f["name"], f["url"])
                                state, cached = self._src_cache.begin(key)
                                job = {"f": f, "typ": g["type"], "sn": sn,
                                       "key": key, "state": state}
                                if state == "hit":
                                    job["data"] = cached
                                    self._plog(f"  · 源单 {num}: 命中缓存，跳过重复下载 "
                                               f"{f['name']}")
                                elif state == "wait":
                                    # 别的 worker 正在下同一附件：先不提交，处理阶段等缓存
                                    self._plog(f"  · 源单 {num}: 该附件正由其他 worker 下载，"
                                               f"稍后复用 {f['name']}")
                                else:
                                    job["fut"] = cs.download_submit(f["url"])
                                download_jobs.append(job)
                            self._plog(f"  · 源单 {num}（{g['type']}）提交后台下载 "
                                       f"{len(new_files)} 个")
                            if node_n and node_n > len(flist):
                                errors.append(f"源单 {num}: 节点{node_n} > 直链{len(flist)}")
                        except SessionExpired:
                            raise
                        except Exception as e:
                            errors.append(f"源单 {num}: {e}")
                            self._plog(f"  · 源单 {num} 失败: {e}")
        except SessionExpired:
            raise
        except Exception as e:
            errors.append(f"源单: {e}")
            self._plog(f"  · 源单失败: {e}")
        # AVT 发票独立对账：有 invoiceno 就必须落 1 个文件（不并入凭证级计数）
        if avt_inv_expected:
            if avt_inv_saved < avt_inv_expected:
                recon_errors.append(
                    f"AVT 发票对账不平: 应有{avt_inv_expected} 实收{avt_inv_saved}")
                self._plog(f"  ⚠ AVT 发票对账不平: 应有{avt_inv_expected} "
                           f"实收{avt_inv_saved}")
            else:
                self._plog(f"  ✓ AVT 发票对账平: {avt_inv_saved}/{avt_inv_expected}")
        if self._gl_invoice_container and invoice_n == 0 and avt_inv_saved == 0:
            # 批次14 F：绿证/其他业务收入等凭证本就不挂发票；gl 容器 + 收票单无票
            # 是“取不到发票的确定结论”，不是下载动作失败。此前整票判「失败」会
            # 掩盖已落盘的源单证据、误导重跑（与批次12 B 同族）。
            business_notes.append(
                "发票：查看器为 gl 容器且收票单未关联发票，按业务无发票处理"
                "（如该业务应开票，请人工确认）")
            self._plog("  · gl 容器与收票单均无发票 → 按业务无发票处理（已下载+备注）")
        # 收集后台下载（与上面的源单 loadData 已重叠）
        def _save_source(f, typ, sn, data):
            return save(f"{vn}-{sn} {_safe_name(typ)}-{f['name']}", data, "source")

        def _reject_source(f, data, exc, extra=""):
            msg = _source_reject_message(f["name"], exc, data)
            if extra:
                msg += f"；{extra}"
            errors.append(msg)
            self._plog(f"  · {msg}")

        cache_hits = 0
        for job in download_jobs:
            f, typ, sn, key = job["f"], job["typ"], job["sn"], job["key"]
            cached_ok = False
            try:
                try:
                    data, how = self._fetch_source_bytes(cs, job)
                except SessionExpired:
                    raise
                except Exception as e:
                    errors.append(f"源单附件 {f['name']}: {e}")
                    continue
                if how == "cache":
                    cache_hits += 1
                try:
                    kept = _save_source(f, typ, sn, data)
                except Exception as e:
                    if not _looks_like_json(data):
                        _reject_source(f, data, e)
                        continue
                    # 2026-10 批次3：文件服务偶发返回 JSON（{"status"...}）而非附件，
                    # 同一凭证立即重跑即恢复。等 2s 重拉同一直链一次；仍失败照旧拒收。
                    self._plog(f"  · 源单附件直链返回 JSON（瞬时坏包），2s 后重试一次: "
                               f"{_text_preview(data, 80)}")
                    time.sleep(2)
                    try:
                        data = cs.download(f["url"])
                    except SessionExpired:
                        raise
                    except Exception as e2:
                        _reject_source(f, data, e, f"重试下载失败: {e2}")
                        continue
                    try:
                        kept = _save_source(f, typ, sn, data)
                    except Exception as e3:
                        _reject_source(f, data, e3, "重试后仍拒收")
                        continue
                cached_ok = True      # 内容已通过校验（含“同内容已存在”去重）
                if kept:
                    files.append(kept)
                    source_n += 1
            finally:
                # owner 无论成功失败都要释放锁：失败时让等待方立即接管，
                # 成功时先把内容回写缓存再放锁
                if job.get("state") == "owner":
                    if cached_ok:
                        self._src_cache.put(key, data)
                    self._src_cache.release(key)
        if download_jobs:
            self._plog(f"  ✓ 源单附件下载完成 {source_n} 个（URL/内容去重后）")
            if cache_hits:
                self._plog(f"  · 其中 {cache_hits} 个复用共享缓存（未重复请求）")

        # ---- 关联凭证回单兜底（批次19 反馈 3852026040052）----
        # A 本身无回单，但关联信息里挂了其他凭证（如冲回/被冲回、协同凭证），
        # 银行回单登记在那张关联凭证上。A 无回单且存在「凭证」类关联分组时，
        # 逐张开关联凭证取回单，落到 A 的目录（备注注明来源凭证号）。
        if receipt_n == 0 and groups:
            linked = []
            for g in groups:
                if "凭证" not in (g.get("type") or ""):
                    continue
                for r in g["rows"]:
                    no = str(r["billno"]).strip()
                    if re.fullmatch(r"\d{13,14}", no) and no != vn and no not in linked:
                        linked.append(no)
            linked = linked[:3]
            if linked:
                self._plog(f"  · 本凭证无回单，检测到关联凭证: {'、'.join(linked)}，"
                           "尝试从关联凭证取回单")
                for bvn in linked:
                    try:
                        bvid, brows = cs.search_voucher(bvn)
                        if not bvid:
                            self._plog(f"  · 关联凭证 {bvn} 未搜到（跳过）")
                            continue
                        cs.open_card(bvid, rows=brows)
                        burls, btoast = cs.receipt_urls()
                        if not burls:
                            self._plog(f"  · 关联凭证 {bvn} 也无回单"
                                       + (f"（{btoast}）" if btoast else ""))
                            continue
                        got = 0
                        for ri, u in enumerate(burls, 1):
                            try:
                                bdata = cs.download(u)
                            except SessionExpired:
                                raise
                            except Exception as e:
                                self._plog(f"  · ⚠ 关联凭证 {bvn} 回单{ri} 下载失败: {e}")
                                continue
                            bext = _detect_ext(bdata, ".pdf")
                            b_nos = []
                            if self.naming_style == "docno":
                                try:
                                    from .ocr import extract_receipt_nos
                                    b_nos, _src = extract_receipt_nos(bdata)
                                except Exception:
                                    b_nos = []
                            if b_nos:
                                bname = ("回单NO." + "、NO.".join(
                                    _safe_name(n) for n in b_nos) + bext)
                            else:
                                bname = f"{bvn} 回单{ri}{bext}"
                            kept = save(bname, bdata, "receipt")
                            if kept:
                                files.append(kept)
                                receipt_n += 1
                                got += 1
                        if got:
                            business_notes.append(
                                f"回单取自关联凭证 {bvn}（本凭证无回单，"
                                f"共 {got} 张；来源凭证已在关联信息登记）")
                            self._plog(f"  ✓ 关联凭证 {bvn} 取得回单 {got} 张")
                    except SessionExpired:
                        raise
                    except Exception as e:
                        errors.append(f"关联凭证 {bvn}: {type(e).__name__}: {e}")
                        self._plog(f"  · 关联凭证 {bvn} 取回单失败: {e}")

        if self.approval and not self.approval_files:
            if not approval_note:
                approval_note = "审批流未取得（源单无审批详情页签或未返回数据）"
            self._plog(f"  · {approval_note}")
        self._plog(f"  · 源单段 {_tm.time()-t0:.1f}s")
        self._keep_alive_tick()

        # ---- 凭证级对账（P0 最后一道闸；口径见 reconcile_full）----
        reconcile_note = ""
        _rec_level, reconcile_note = reconcile_full(source_n, expected_att, receipt_n)
        if _rec_level == "short":
            reconcile_note += zero_path_hint(
                cinfo, source_n, receipt_n, expected_att, invoice_n)
        _rec_err = reconcile_note if _rec_level in ("short", "no_base") else ""
        if _rec_err:
            recon_errors.append(_rec_err)
            self._plog(f"  ⚠ {_rec_err}（发票{invoice_n} 回单{receipt_n}）")
        elif reconcile_note:
            self._plog(f"  ⚠ {reconcile_note}（发票{invoice_n} 回单{receipt_n}）")
        else:
            self._plog(f"  ✓ 凭证级对账平: 源单{source_n} = 基准{expected_att}"
                       f"（发票{invoice_n} 回单{receipt_n}）")

        dedup = sorted(set(files))
        business_note = "；".join(business_notes)
        if errors:
            status = STATUS_FAILED
            note = "；".join(errors + recon_errors + ([business_note] if business_note else []))
        elif recon_errors:
            status = STATUS_PARTIAL
            note = "；".join(recon_errors + ([business_note] if business_note else []))
        elif dedup:
            status = STATUS_DONE
            note = "；".join(x for x in (reconcile_note, business_note) if x)
        else:
            status = STATUS_NO_ATTACH
            note = business_note
        if self.approval_files:
            approval_note = "审批流: " + "；".join(self.approval_files)
        else:
            approval_note = approval_note if self.approval else ""
        naming_note = "；".join(naming_notes)
        for it in items:
            it.attachments = dedup
            it.status = status
            it.note = "；".join(x for x in (note, naming_note, approval_note) if x)
        self._voucher_cache[vn] = {"company": company, "dir": str(target_dir),
                                   "files": dedup, "status": status, "note": note,
                                   "naming_note": naming_note,
                                   "approval_files": list(self.approval_files),
                                   "approval_note": approval_note}
        self._plog(f"  ■ 完成 {len(dedup)} 个附件，{_tm.time()-t_all:.1f}s → {target_dir}")
        if errors:
            self._plog(f"  ⚠ {note}")

    def _fetch_source_bytes(self, cs, job):
        """取源单附件字节：共享缓存 → requests 池 → 页内（停滞熔断 + 重试一次）。

        返回 (data, 来源)。来源 ∈ cache / requests / page1 / page2。
        批次14 A：页内下载此前无超时，VPN 卡死后单文件挂 45 分钟拖死 worker；
        现在 apiclient.download 自带停滞熔断，这里失败后再重试一次即可脱身。
        """
        f = job["f"]
        data = job.get("data")
        if data is not None:
            return data, "cache"
        if job.get("state") == "wait":
            # 其他 worker 正在下同一附件：等它回写缓存，避免并发拉同一个大文件
            data = self._src_cache.wait(job["key"])
            if data is not None:
                return data, "cache"
            state, cached = self._src_cache.begin(job["key"])
            job["state"] = state
            if state == "hit":
                return cached, "cache"
        fut = job.get("fut")
        if fut is None:
            fut = cs.download_submit(f["url"])
            job["fut"] = fut
        try:
            return fut.result(timeout=300), "requests"
        except SessionExpired:
            raise
        except Exception as e:
            self._plog(f"  · requests 下载失败，回退页内: {f['name']} ({e})")
        last = None
        for attempt in (1, 2):
            try:
                return cs.download(f["url"]), f"page{attempt}"
            except SessionExpired:
                raise
            except Exception as e:
                last = e
                if attempt == 1:
                    self._plog(f"  · 页内下载失败（{e}），3s 后重试一次: {f['name']}")
                    time.sleep(3)
        raise last

    def _reprepare_api(self, page):
        """UI 降级后重建 API 会话（优先复用降级期间嗅探到的最新 pageId）。"""
        try:
            # UI 降级期间 _sniff_request 仍在工作；单 scope 可直接复用最新值
            if len(self.params.org_scope) == 1 and self.list_pid                     and self.glhome_pid and self.org_ids:
                from .apiclient import CosmicSession
                self.cosmic = CosmicSession(page)
                self._sync_cosmic()
                self._plog("API 会话已用 UI 降级后的最新 pageId 重建")
                return
            # 没有最新值：重新打开列表并等待嗅探（列表大网格可能仍在加载，给足 30s）
            self.list_pid = None
            self.glhome_pid = None
            self.org_ids = []
            self._sniff_card_pid = None
            if not V._wait_text(page, "搜索凭证号", exact=False, timeout=30):
                try:
                    page.goto(f"{BASE_HOST}/ierp/?formId=pc_main_console")
                    page.wait_for_timeout(4000)
                except Exception:
                    pass
                V.open_voucher_list(page)
            self._prepare_org_scope(page)
            t0 = time.time()
            while time.time() - t0 < 45 and not (self.list_pid and self.glhome_pid
                                                 and self.org_ids):
                time.sleep(0.5)
            from .apiclient import CosmicSession
            self.cosmic = CosmicSession(page)
            self._sync_cosmic()
            self._plog("API 会话已重建")
        except Exception as e:
            self._plog(f"API 会话重建失败: {e}")

    def _process_one_ui(self, page, vn: str, test: str, items: list):
        """UI 链路下载（教程口径），发票用 API 直连优先。

        2026-10-16 实测：API selectTab 在流水线会话中稳定失败（调试脚本中成功，
        请求字节一致，原因未明——历史悬案，详见维护方开发档案踩坑 10），故源单/回单走 UI 链路。
        """
        import datetime
        import hashlib

        self._plog(f"▶ 凭证 {vn}（{test}）")
        self._ensure_on_list(page, vn)

        # 年份→日期预设（会话内只切一次）
        year = V.voucher_year(vn)
        cy = datetime.date.today().year
        if year != cur_year_marker(page):
            preset = "今年" if year == cy else ("去年" if year == cy - 1 else None)
            if preset is None:
                raise ValueError(f"凭证年份 {year} 超出 今年/去年 预设范围（二期支持任意区间）")
            V.set_date_preset(page, preset)
            set_marker(page, year)
            self._plog(f"  日期预设切换: {preset}")

        # 搜索并开卡（带验证重试），同时捕获卡片 pageId（回单 API 需要）
        pids = {"list": None, "card": None}

        def on_req(req):
            try:
                if "gl_voucher" in req.url and req.post_data:
                    m = re.search(r"pageId=([^&]+)", req.post_data)
                    if m:
                        pid = m.group(1)
                        if "_gl_voucher_" in pid:
                            pids["card"] = pid
                        elif "KDEHKIRNBLG" in pid:
                            pids["list"] = pid
            except Exception:
                pass
        page.on("request", on_req)
        # 捕获卡片 loadData → 元数据（org名/附件聚合计数，P0 对账基准），零额外请求
        _card_info = {}

        def _open_with_capture():
            from .apiclient import CosmicSession as _CSC
            nonlocal _card_info
            _card_info = _CSC(page).capture_card_info(
                lambda: V.open_voucher_card(page, vn))
            return bool(_card_info)

        opened = False
        for attempt in range(3):
            rows = V.result_voucher_rows(page, vn)
            if not rows and attempt == 1:
                # 上一次可能跳过了组织重设（列表保活判断失误）→ 强制重设再搜
                self._plog("  · 搜索无结果，强制重设组织过滤后重试")
                self._restore_filters(page, vn, full=True)
            if rows and _open_with_capture():
                opened = True
                break
            if not V.search_voucher(page, vn):
                page.wait_for_timeout(2500)
                continue
            page.wait_for_timeout(3500)
            rows = V.result_voucher_rows(page, vn)
            if not rows:
                continue
            if _open_with_capture():
                opened = True
                break
            self._plog(f"  · 第{attempt+1}轮搜索/开卡未成功")
        if not opened:
            # 失败路径也要摘除监听器（否则 --ui-fallback 长批次每张凭证累积一个
            # handler；2026-10-24 评审 P2-1）
            page.remove_listener('request', on_req)
            verified = bool(V.search_voucher(page, vn))
            if verified and not V.result_voucher_rows(page, vn):
                self._plog(f"  ✗ 未查到凭证 → 标记 {STATUS_NO_VOUCHER}")
                for it in items:
                    it.status = STATUS_NO_VOUCHER
            else:
                self._plog(f"  ✗ 开卡失败 → 标记 {STATUS_FAILED}")
                for it in items:
                    it.status = STATUS_FAILED
                    it.note = "打开凭证卡片失败"
                # 与 API 路径一致：失败结论写入缓存，同凭证其它测试行不再重走全流程
                self._voucher_cache.setdefault(vn, {
                    "company": "", "dir": "", "files": [],
                    "status": STATUS_FAILED, "note": "打开凭证卡片失败"})
            return
        page.remove_listener('request', on_req)

        # 开卡后立即截图（诊断 10043 工具栏初始状态）
        try:
            from pathlib import Path as _P
            import time as _t
            _d = _P("output/_logs/api_dump")
            _d.mkdir(parents=True, exist_ok=True)
            page.screenshot(path=str(_d / f"card_open_{vn}_{int(_t.time())}.png"))
        except Exception:
            pass

        # 下载捕获器（全局，兜底 UI 各种下载按钮形态）
        downloads = []

        def on_download(d):
            try:
                downloads.append(d)
            except Exception:
                pass
        page.on("download", on_download)

        try:
            # ==== 三层目录（用户定案）：公司名称/所属科目和审计程序/凭证号/文件 ====
            # 公司名权威来源 = 捕获的卡片 loadData org 字段（开卡时零成本捕获）；Sheet2 兜底
            company = _safe_name(_card_info.get("org_name") or items[0].company or "未识别公司")
            target_dir = self.out_dir / company / _safe_name(test) / _safe_name(vn)
            target_dir.mkdir(parents=True, exist_ok=True)
            for old in target_dir.iterdir():
                if old.is_file():
                    old.unlink()
            for it in items:
                it.local_dir = str(target_dir)
            expected_att = _card_info.get("attachment_count")
            self._plog(f"  · 公司={company} 期间={_card_info.get('period','?')} "
                       f"附件基准={expected_att if expected_att is not None else '?'}")

            # 凭证头 sidecar（UI 链路）：只有卡片元数据，无 entries 网格；
            # 摘要/金额缺口由 head_from_card 标注；检查侧可回退读任务模板序时账列。
            try:
                self._record_voucher_head(vn, _card_info,
                                          company=items[0].company if items else "",
                                          user_note=items[0].user_note if items else "")
            except Exception as e:
                self._plog(f"  · 凭证头写入失败（不影响下载）: {type(e).__name__}: {e}")

            # 分类去重：跨类别同内容各存一份（与 API 主路径一致）
            saved_hashes = {"invoice": set(), "receipt": set(), "source": set()}

            def save_download(dl, rename_fn, category="source"):
                tmp = target_dir / f"_tmp_{int(time.time()*1000)}.zip"
                try:
                    dl.save_as(str(tmp))
                    out = []
                    hs = saved_hashes.setdefault(category, set())
                    with zipfile.ZipFile(tmp) as z:
                        for i, n in enumerate([x for x in z.namelist() if not x.endswith("/")], 1):
                            data = z.read(n)
                            h = hashlib.md5(data).hexdigest()
                            if h in hs:
                                continue
                            hs.add(h)
                            base = Path(n).name
                            new_name = _safe_name(rename_fn(base, i, Path(n).suffix or ""))
                            _validate_attachment(new_name, data)
                            (target_dir / new_name).write_bytes(data)
                            out.append(new_name)
                    return out
                finally:
                    # 半途失败也不留 _tmp_*.zip 垃圾（2026-10-24 评审 P2-2）
                    try:
                        tmp.unlink(missing_ok=True)
                    except OSError:
                        pass

            def save_bytes(name: str, data: bytes, category="source"):
                _validate_attachment(name, data)
                h = hashlib.md5(data).hexdigest()
                hs = saved_hashes.setdefault(category, set())
                if h in hs:
                    return None
                hs.add(h)
                name = _safe_name(name)
                (target_dir / name).write_bytes(data)
                return name

            files = []
            errors_receipt = ""
            recon_errors = []
            business_notes = []
            reconcile_note = ""
            naming_notes = []
            inv_n = rec_n = src_n = 0      # 分类计数；不再靠文件名子串猜类别

            # ① 发票：官方“下载所有文件”zip（真实电子发票 OFD）。
            # 旧捕获版 rim 的 downloadUrl 只是封面 PDF，会误当发票交付（P0 内容错误）。
            invoice_n = 0
            invoice_errors = []
            try:
                dl = V.card_invoice_download(page)
                if V.dismiss_session_modal(page, wait_ms=300):
                    self._plog("  · 已关闭发票查看器会话超时提示（继续）")
                if dl:
                    def _invoice_name(base, i, ext):
                        suffix = ext or Path(base).suffix
                        stem = Path(base).stem
                        if re.fullmatch(r"\d{8,}", stem):
                            return f"发票NO.{_safe_name(stem)}{suffix}"
                        naming_notes.append(
                            f"发票{i}未识别发票号，已按凭证号命名")
                        return f"{vn} 发票{i}{suffix}"
                    new_files = save_download(
                        dl, _invoice_name, category="invoice")
                    files += new_files
                    invoice_n += len(new_files)
                    inv_n += len(new_files)
                    self._plog(f"  ✓ 发票(zip) {len(new_files)} 个文件")
                else:
                    # None 可能是“确实无发票”，也可能是查看器/按钮渲染失败；
                    # 只有页面明确提示无发票才按无发票，否则标失败待复核。
                    body = ""
                    try:
                        body = page.evaluate(
                            "() => (document.body.innerText || '').slice(0, 800)")
                    except Exception:
                        pass
                    if any(k in body for k in NO_INVOICE_BIZ_HINTS):
                        business_notes.append(
                            "业务：查看器提示该单据未关联发票（非漏收）")
                        self._plog("  · 无发票（页面明确提示未关联）")
                    elif any(k in body for k in NO_INVOICE_HINTS):
                        self._plog("  · 无发票（页面明确提示无发票）")
                    else:
                        # 不确定（对账类）→ 部分下载，不标动作失败
                        recon_errors.append("发票: 查看器未返回文件（未能确认无发票）")
                        self._plog("  ⚠ 发票结果不确定：查看器未返回文件")
            except Exception as e:
                invoice_errors.append(f"发票: {e}")
                self._plog(f"  · 发票下载失败: {e}")

            # ② 源单：捕获版优先（UI 点链接→捕获 loadData→退出→直链下载），
            # zip 循环兜底
            source_errors = []
            sn = 0
            seen_bills = set()
            try:
                from .apiclient import CosmicSession as _CS
                _cs2 = _CS(page)
                groups = _cs2.relation_groups_ui()
                self._plog(f"  源单 {len(groups)} 组: "
                           + str([(g["type"], r["billno"]) for g in groups for r in g["rows"]]))
                for g in groups:
                    for r in g["rows"]:
                        num = r["billno"]
                        key = (g.get("suffix", ""), num)
                        if key in seen_bills:
                            continue
                        seen_bills.add(key)
                        try:
                            flist, info = _cs2.source_files_ui(num)
                            if flist is None and "不可见" in str(info.get("error", "")):
                                _cs2.relation_groups_ui()
                                flist, info = _cs2.source_files_ui(num)
                            if flist is None:
                                source_errors.append(f"源单 {num}: 打开失败 {str(info)[:60]}")
                                self._plog(f"  · 源单 {num} 打开失败")
                                continue
                            node_n = info.get("node_count", 0)
                            if node_n and not flist:
                                source_errors.append(
                                    f"源单 {num}: 有{node_n}个文件节点但无下载直链（P0）")
                                self._plog(f"  ⚠ 源单 {num} 有{node_n}节点无直链，需人工核查")
                                continue
                            if not flist:
                                self._plog(f"  · 源单 {num}（{g['type']}）无附件")
                                continue
                            datas = []
                            urls = [f["url"] for f in flist]
                            for i0 in range(0, len(urls), 3):
                                datas += _cs2.download_batch(urls[i0:i0+3])
                            for f, data in zip(flist, datas):
                                sn += 1
                                kept = save_bytes(
                                    f"{vn}-{sn} {_safe_name(g['type'])}-{f['name']}", data)
                                if kept:
                                    files.append(kept)
                                    src_n += 1
                            self._plog(f"  ✓ 源单 {num}（{g['type']}）附件 {len(flist)} 个(捕获)")
                            if node_n and node_n > len(flist):
                                source_errors.append(f"源单 {num}: 节点{node_n}>直链{len(flist)}")
                        except Exception as e:
                            source_errors.append(f"{g['type']}({num}): {e}")
                            self._plog(f"  · 源单 {num} 失败(捕获): {e}")
            except Exception as e:
                self._plog(f"  · 源单(捕获)整体失败转zip循环: {e}")
                # zip 循环兜底
                try:
                    self._ensure_on_card(page, vn)
                    sources = V.card_source_list(page)
                    seen_bills = set()          # 兜底路径使用独立去重集
                    for src in sources:
                        num = src["number"]
                        if num in seen_bills:
                            continue
                        seen_bills.add(num)
                        self._ensure_on_card(page, vn)
                        if not V.open_source_doc(page, num):
                            source_errors.append(f"源单 {num}: 打开失败（zip兜底）")
                            self._plog(f"  · 源单 {num} 打开失败(zip兜底)")
                            continue
                        try:
                            dl = V.source_doc_download_all(page)
                            if dl:
                                sn += 1
                                prefix = f"{vn}-{sn} {_safe_name(src['type'])}"
                                new_files = save_download(
                                    dl, lambda base, i, ext, pp=prefix: f"{pp}-{base}")
                                files += new_files
                                src_n += len(new_files)
                                self._plog(f"  ✓ 源单 {num}（{src['type']}）附件 {len(new_files)} 个(zip)")
                        finally:
                            V.close_current_form(page)
                            page.wait_for_timeout(2500)
                except Exception as e2:
                    source_errors.append(f"源单: {e2}")
                    self._plog(f"  · 源单处理失败: {e2}")

            # ③ 回单：API showelecreceipt → bos_printpreview → tempfile/print.do
            # （放在最后执行：该调用会影响卡片后续 API 会话状态，实测踩坑）
            def _no_receipt_toast(t):
                return bool(t) and any(k in t for k in (
                    "没有关联", "无关联", "无回单", "无电子回单",
                    "没有上游", "无上游"))

            def _append_rec_err(msg):
                nonlocal errors_receipt
                errors_receipt = ((errors_receipt + "；") if errors_receipt else "") + msg

            try:
                from .apiclient import CosmicApiClient
                _api = CosmicApiClient(page)
                _api._card_pid = getattr(self, "_latest_card_pid", None) or pids["card"]
                _urls, _toast = _api.receipt_urls()
                if not _urls and not _no_receipt_toast(_toast):
                    # fetch 版失效（S 段页签切换后常见）→ UI 触发捕获兜底
                    try:
                        _urls2, _toast2 = _api.receipt_urls_ui()
                        if _urls2:
                            _urls, _toast = _urls2, None
                            self._plog(f"  · 回单改用 UI 捕获 {len(_urls)} 个链接")
                        elif _no_receipt_toast(_toast2):
                            _toast = _toast2
                    except Exception as e3:
                        _append_rec_err(f"回单UI捕获: {e3}")
                        self._plog(f"  · 回单(UI捕获)失败: {e3}")
                if _urls:
                    got = 0
                    for i, u in enumerate(_urls, 1):
                        try:
                            data = api_download_file(page, u)
                            ext = _detect_ext(data, ".pdf")
                            kept = save_bytes(f"{vn} 回单{i}{ext}", data,
                                              category="receipt")
                            if kept:
                                files.append(kept)
                                rec_n += 1
                                got += 1
                        except Exception as e:
                            _append_rec_err(f"回单{i}: {e}")
                            self._plog(f"  · 回单{i} 失败: {e}")
                    self._plog(f"  ✓ 回单 {got}/{len(_urls)} 个文件")
                    if got < len(_urls):
                        _append_rec_err(f"回单缺收 {got}/{len(_urls)}")
                elif _no_receipt_toast(_toast):
                    self._plog(f"  · {_toast}")   # 明确的业务结论：无回单
                else:
                    _append_rec_err(f"回单结果不确定（{_toast or '无提示'}）")
                    self._plog(f"  ⚠ 回单结果不确定: {_toast}")
            except Exception as e:
                _append_rec_err(f"回单: {e}")
                self._plog(f"  · 回单处理失败: {e}")

            # 汇总状态 + 凭证级对账（P0 防遗漏最后一道闸，口径见 reconcile_source_count）
            # 分类计数在保存时维护（不靠文件名子串：源单文件名也可能含“发票/回单”）
            _rec_level, reconcile_note = reconcile_full(src_n, expected_att, rec_n)
            _rec_err = reconcile_note if _rec_level in ("short", "no_base") else ""
            if _rec_err:
                recon_errors.append(_rec_err)
                self._plog(f"  ⚠ {_rec_err}（发票{inv_n} 回单{rec_n}）")
            elif reconcile_note:
                self._plog(f"  ⚠ {reconcile_note}（发票{inv_n} 回单{rec_n}）")
            else:
                self._plog(f"  ✓ 凭证级对账平: 源单{src_n}+回单{rec_n} vs 基准{expected_att}"
                           f"（发票{inv_n}）")

            dedup_files = sorted(set(files))
            naming_note = "；".join(naming_notes)
            for it in items:
                it.attachments = dedup_files
                if invoice_errors:
                    it.status = STATUS_FAILED
                    it.note = "；".join(x for x in ("；".join(invoice_errors),
                                                    naming_note) if x)
                elif source_errors:
                    it.status = STATUS_FAILED
                    it.note = "；".join(x for x in ("；".join(source_errors),
                                                    naming_note) if x)
                elif errors_receipt:
                    it.status = STATUS_FAILED
                    it.note = "；".join(x for x in (errors_receipt, naming_note) if x)
                elif recon_errors:
                    it.status = STATUS_PARTIAL
                    it.note = "；".join(x for x in ("；".join(recon_errors),
                                                    naming_note) if x)
                elif dedup_files:
                    it.status = STATUS_DONE
                    it.note = "；".join(x for x in (reconcile_note, naming_note) if x)
                else:
                    it.status = STATUS_NO_ATTACH
                    it.note = "；".join(x for x in (reconcile_note, naming_note) if x)
                bn = "；".join(business_notes)
                if bn:
                    it.note = "；".join(x for x in (it.note, bn) if x)
            self._plog(f"  ■ 完成，附件 {len(dedup_files)} 个 → {target_dir}")
        finally:
            try:
                page.remove_listener("download", on_download)
            except Exception:
                pass
            try:
                if V._wait_text(page, "退出", exact=True, timeout=5):
                    V.close_current_form(page)
                    page.wait_for_timeout(2000)
            except Exception:
                pass

    def _ensure_on_card(self, page, vn: str):
        """确保当前停在该凭证的记账凭证卡片上；不在则从列表重搜重开。"""
        on_card = page.evaluate("""() => [...document.querySelectorAll('*')].some(e =>
            e.children.length === 0 && e.textContent.trim() === '记账凭证' && e.offsetWidth)""")
        if on_card:
            return True
        pids = {"card": None}

        def _cap(req):
            try:
                if "gl_voucher" in req.url and req.post_data:
                    import re as _re
                    m = _re.search(r"pageId=([^&]+)", req.post_data)
                    if m and "_gl_voucher_" in m.group(1):
                        pids["card"] = m.group(1)
            except Exception:
                pass
        page.on("request", _cap)
        self._plog("  · 已不在凭证卡片，重新定位…")
        try:
            if V._wait_text(page, "退出", exact=True, timeout=3):
                V.close_current_form(page)
                page.wait_for_timeout(2000)
        except Exception:
            pass
        if not V._wait_text(page, "搜索凭证号", exact=False, timeout=1):
            V.open_voucher_list(page)
            for org in self.params.org_scope:
                V.set_org_scope(page, org, include_children=self.params.include_children)
        V.set_date_preset(page, "今年" if V.voucher_year(vn) == __import__("datetime").date.today().year else "去年")
        V.search_voucher(page, vn)
        ok = V.open_voucher_card(page, vn)
        page.wait_for_timeout(800)
        page.remove_listener("request", _cap)
        if ok and pids["card"]:
            # 重新开卡后 pageId 会话已更新，必须刷新（否则回单 API 打到旧会话报错）
            self._latest_card_pid = pids["card"]
        return ok

    # ---------- 输出 ----------
    WB_WRITE_INTERVAL = 20.0   # 秒；产物清单最多每 20s 重建一次（单张凭证约 20~30s）

    def _write_workbook(self, force: bool = False):
        """写 输出产物清单.xlsx。

        100 张凭证逐张重建工作簿约 40s，且用户打开清单时会被 Windows 锁住。
        因此进度写入按时间节流（force=True 时必写），原子替换；被占用只告警，
        任务继续，收尾时另存 `输出产物清单_最新.xlsx`。
        """
        if self.part_json:
            self._write_part_json()
            return
        now = time.time()
        if not force and now - self._last_wb_write < self.WB_WRITE_INTERVAL:
            return
        from .excel_out import write_workbook
        path = self.out_dir / "输出产物清单.xlsx"
        try:
            write_workbook(self.items, self.params, path)
        except Exception as e:      # 批次15 B：任何写失败都要置脏等收尾另存
            self._wb_dirty = True
            self._plog(f"产物清单写入失败（可能被 Excel 打开或内容异常），稍后重试: "
                       f"{type(e).__name__}: {e}")
            return
        self._last_wb_write = now
        self._wb_dirty = False

    def _write_part_json(self):
        """worker 模式：只写本 worker 已完成键的 JSON 分片，供父进程合并。"""
        import json
        rows = []
        for (vn, test), group in self._uniq.items():
            if (vn, test) not in self._done_keys:
                continue
            it = group[0]
            rows.append({
                "voucher_no": vn, "audit_test": test,
                "status": it.status or STATUS_FAILED,
                "attachments": list(it.attachments or []),
                "local_dir": it.local_dir or "",
                "note": it.note or "",
            })
        self.part_json.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.part_json.with_name(self.part_json.name + ".tmp")
        tmp.write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
        tmp.replace(self.part_json)   # 原子替换，父进程不会读到半截 JSON


# ---------- 会话内“当前年份预设”标记（挂在 page 对象上） ----------
def cur_year_marker(page):
    return getattr(page, "_kd_year_preset", None)


def set_marker(page, year):
    setattr(page, "_kd_year_preset", year)

def api_download_file(page, url) -> bytes:
    """页内 fetch 下载单个附件（同源 Cookie）。"""
    import base64 as _b64
    b64 = page.evaluate(
        "([u]) => fetch(u,{credentials:'include'})"
        ".then(r=>{if(!r.ok)throw new Error('HTTP '+r.status);return r.arrayBuffer()})"
        ".then(buf=>{const b=new Uint8Array(buf);"
        "let s='';const c=0x8000;for(let i=0;i<b.length;i+=c)"
        "s+=String.fromCharCode.apply(null,b.subarray(i,i+c));return btoa(s)})",
        [url])
    return _b64.b64decode(b64)
