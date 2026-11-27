# -*- coding: utf-8 -*-
"""苍穹 API 直连客户端 v2（会话状态机实现）。

理论基础与完整证据链见 docs/API_SPEC_V2.md。三条铁律：
1. 页签类新表单必须 gl_newhome selectTab(_submaintab_, pid) 挂载（卡片/源单/回单查看器）；
   弹窗类（发票 rim_view_invoice、组织选择器）不需要。
2. loadData 只能一次、且在挂载之前；重复 loadData 会毒化该 pageId 全部后续调用。
3. selectTab(relationtab) 一次性：首次返回 showForm，之后只返回样板 → vchr_pid 必须缓存复用。

v1 的教训（勿回退）：API 开卡缺挂载 → selectTab/showelecreceipt 全部 IndexOutOfBounds；
对已加载卡片再 loadData（card_meta）→ 毒化会话；walk 函数漏 list 分支/网格 data 层级 → 永远解析失败。
"""
import base64
import io
import json
import os
import re
import time
import zipfile
from pathlib import Path
from urllib.parse import quote, unquote

# API 求值（POST 求文本）。批次15 A：VPN 抖动后该 fetch 可能永不返回，w0 在
# page.evaluate 里整体挂死 20 分钟（evaluate 无超时保护）。加 AbortController
# 总时长兜底（默认 60s，可用 KINGDEE_API_TIMEOUT_S 调整），中止抛
# API_ABORT:TIMEOUT，Python 侧转中文提示；_fetch_with_retry 会自愈重试。
JS_FETCH_TEXT = """([url, body, timeoutMs]) => {
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(new Error('TIMEOUT')), timeoutMs);
    return fetch(url, {
        method: 'POST',
        headers: {'Content-Type': 'application/x-www-form-urlencoded;charset=utf-8;', 'ajax': 'true'},
        credentials: 'include',
        body: body,
        signal: ctl.signal
    }).then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); })
      .catch(e => {
          if (ctl.signal.aborted) {
              const why = (ctl.signal.reason && ctl.signal.reason.message) || 'ABORTED';
              throw new Error('API_ABORT:' + why);
          }
          throw e;
      })
      .finally(() => clearTimeout(t));
}"""

# 页内下载（流式读取 + 停滞熔断）。批次14 A：源单大文件在 VPN 抖动后 fetch 可能
# 永不返回，w1 单文件挂了 45 分钟直到父进程超时熔断。改为 ReadableStream 逐块读：
#   idleMs  连续无新字节 → abort，判“下载停滞”
#   totalMs 总时长兜底 → abort，判“下载超时”
# abort 后抛 DOWNLOAD_ABORT:<STALL|TIMEOUT>，Python 侧转成中文提示并按需重试一次。
_JS_DL_CORE = """
const __dlOne = async ([url, idleMs, totalMs]) => {
    const ctl = new AbortController();
    let idle = null;
    const armIdle = () => {
        if (idle) clearTimeout(idle);
        idle = setTimeout(() => ctl.abort(new Error('STALL')), idleMs);
    };
    const total = setTimeout(() => ctl.abort(new Error('TIMEOUT')), totalMs);
    armIdle();
    try {
        const r = await fetch(url, {credentials: 'include', signal: ctl.signal});
        if (!r.ok) throw new Error('HTTP ' + r.status);
        const reader = r.body.getReader();
        const parts = [];
        let n = 0;
        for (;;) {
            const rd = await reader.read();
            if (rd.done) break;
            if (rd.value && rd.value.length) {
                parts.push(rd.value); n += rd.value.length; armIdle();
            }
        }
        const buf = new Uint8Array(n);
        let off = 0;
        for (const p of parts) { buf.set(p, off); off += p.length; }
        let bin = '';
        const chunk = 0x8000;
        for (let i = 0; i < buf.length; i += chunk)
            bin += String.fromCharCode.apply(null, buf.subarray(i, i + chunk));
        return btoa(bin);
    } catch (e) {
        if (ctl.signal.aborted) {
            const why = (ctl.signal.reason && ctl.signal.reason.message) || 'ABORTED';
            throw new Error('DOWNLOAD_ABORT:' + why);
        }
        throw e;
    } finally {
        if (idle) clearTimeout(idle);
        clearTimeout(total);
        try { ctl.abort(); } catch (e) {}
    }
};
"""

JS_FETCH_B64 = "([url, idleMs, totalMs]) => {" + _JS_DL_CORE + """
    return __dlOne([url, idleMs, totalMs]);
}"""

# 页内并行下载（最多3路，避免拖垮 VPN 隧道）
JS_FETCH_B64_BATCH = "([urls, idleMs, totalMs]) => {" + _JS_DL_CORE + """
    return Promise.all(urls.map(u => __dlOne([u, idleMs, totalMs])));
}"""

from .config import BASE_HOST          # 支持环境变量 KINGDEE_BASE_HOST 覆盖
from .config import API_TIMEOUT_S, DL_IDLE_S, DL_TOTAL_S
BASE = BASE_HOST + "/ierp/form/"
HOST = BASE_HOST


class SessionExpired(RuntimeError):
    """服务端会话被挤出/空闲超时（需清 Cookie 重新登录）。"""


SESSION_EXPIRED_MARKERS = ("长时间未操作", "refleshrootpage")
SESSION_EXPIRED_BYTES = tuple(m.encode("utf-8") for m in SESSION_EXPIRED_MARKERS)


def _session_expired_text(txt: str) -> bool:
    return any(m in (txt or "") for m in SESSION_EXPIRED_MARKERS)

# 2026-10-19 破案：loadData 的 params 不能是空数组。UI 每次 loadData 都带动作信封，
# 缺信封时服务端 handleReCheckRight 取 params[0] 直接 IndexOutOfBounds（"Index: 0, Size: 0"）。
# 这不是权限/会话耦合——此前"纯 API 取数不可行"的结论由此而来，已推翻。
LOAD_PARAMS = [{"key": "", "methodName": "loadData", "args": [], "postData": []}]

# 凭证列表行的隐藏列（当前表单版本）：49=org.id, 50=凭证明细id, 51=分录id。
# 升级后若 entryRowClick 失败，先核对这三列。
COL_ORG = 49
COL_VID = 50
COL_ENTRY = 51
# 2026-10-29：服务端表单 54→56 列（col49/50 前插入两列，id 三列右移至 51/52/53）。
# 紧凑行 id 列改为按 dataindex 键名动态解析（gl_voucher_id/entries_id/org_id），
# 硬编码列号仅作旧结构兜底——表单再升级时不再取到空值误判“无凭证”。
KEY_VID = "gl_voucher_id"
KEY_ENTRY = "entries_id"
KEY_ORG = "org_id"


def _p(params):
    return json.dumps(params, ensure_ascii=False)


class CosmicSession:
    """绑定一个已登录 page 的苍穹 API 会话（v2）。

    会话准备（prepare_sniff 嗅探）产出：
      list_pid    凭证列表 pageId（KDEHKIRNBLGroot…）
      glhome_pid  gl_newhome pageId（glroot…，挂载调用的宿主）
      org_ids     核算组织 id 列表
      date_codes  {预设名: bookeddate 码}（今年=66 本月=63）
      mount_layout 卡片挂载的 layout 原文（首次 UI 开卡时嗅探，供纯 API 开卡复用）
    """

    def __init__(self, page):
        self.page = page
        self.list_pid = None
        self.glhome_pid = None
        self.org_ids = []
        # 实测码：66=今年、68=去年、63=本月（UI 切换时会嗅探覆盖）
        self.date_codes = {"今年": "66", "去年": "68", "本月": "63"}
        self.mount_layout = None
        self.booktype_id = "237528347981256704"  # 账簿类型表单 id（部署环境各异，自动嗅探覆写；非组织敏感标识）   # 账簿类型（升级后可由 UI 嗅探覆写）
        self.last_debug = {}
        self.last_relation_error = None
        self._dl_pool = None
        self._dl_cookies = {}
        self._dl_ua = ""

        # 每凭证运行态
        self._card_pid = None
        self._vchr_pid = None          # 铁律3：selectTab(relationtab) 仅一次，缓存复用
        self._card_loaded = set()      # 铁律2：已 loadData 的 pageId（防重复毒化）
        self._card_info = {}           # 卡片元数据（org名/附件聚合计数/期间等，防遗漏对账基准）

    # ================= 基础 =================
    def _call(self, f, ac, page_id, app_id="gl", params=None, batch=True):
        url = f"{BASE}{'batch' if batch else ''}InvokeAction.do?appId={app_id}&f={f}&ac={ac}"
        body = f"pageId={page_id}&appId={app_id}&params=" + _p(params or [])
        try:
            txt = self.page.evaluate(JS_FETCH_TEXT, [url, body, API_TIMEOUT_S * 1000])
        except Exception as e:
            if "API_ABORT:TIMEOUT" in str(e):
                raise RuntimeError(
                    f"API 请求超时：{f}/{ac} 超过 {API_TIMEOUT_S}s 无响应，已中止"
                    "（疑 VPN/服务端卡死）") from e
            raise
        if _session_expired_text(txt):
            raise SessionExpired("服务端提示长时间未操作/会话被挤出: " + txt[:160])
        try:
            return json.loads(txt)
        except Exception:
            return {"_raw": txt}

    @staticmethod
    def _txt(resp):
        return json.dumps(resp, ensure_ascii=False)

    @classmethod
    def _actions(cls, resp):
        """响应 action 列表（顶层是数组时）；非标准结构返回 []。"""
        return resp if isinstance(resp, list) else []

    @classmethod
    def _find_showform(cls, resp):
        """递归找 showForm 动作（升级后它嵌在 sendDynamicFormAction.actions[] 内）。"""
        def walk(o):
            if isinstance(o, dict):
                if o.get("a") == "showForm":
                    return o
                for v in o.values():
                    r = walk(v)
                    if r is not None:
                        return r
            elif isinstance(o, list):
                for v in o:
                    r = walk(v)
                    if r is not None:
                        return r
            return None
        return walk(resp)

    def _showform_pid(self, resp):
        """showForm 的新表单 pageId。

        卡片 pageId 形如 KDEHKIRNBLGroot<32hex>_gl_voucher_<vid>（带前缀），
        不是纯 32hex；优先取含 _gl_voucher_ 的那个，避免误取宿主 glroot。
        """
        sf = self._find_showform(resp)
        if not sf:
            return None
        txt = self._txt(sf)
        pids = re.findall(r'"pageId":\s*"([^"]+)"', txt)
        for p in pids:
            if "_gl_voucher_" in p:
                return p
        for p in pids:
            if re.fullmatch(r"[0-9a-f]{32}", p):
                return p
        return pids[-1] if pids else None

    def _showform_form(self, resp):
        """showForm 动作的 (formId, appId, pageId)；找不到返回 (None, None, None)。"""
        sf = self._find_showform(resp)
        if not sf:
            return None, None, None
        txt = self._txt(sf)
        m_f = re.search(r'"formId":\s*"([^"]+)"', txt)
        m_a = re.search(r'"appId":\s*"([^"]+)"', txt)
        return (m_f.group(1) if m_f else None,
                m_a.group(1) if m_a else None,
                self._showform_pid(resp))

    def _toast(self, resp):
        """响应中 ShowNotificationMsg 的提示文本（无发票/无回单判定）。

        升级后可能像 showForm 一样嵌在 actions 里，递归查找。
        """
        def walk(o):
            if isinstance(o, dict):
                if o.get("a") in ("ShowNotificationMsg", "showNotificationMsg"):
                    try:
                        return o["p"][0].get("content", "")
                    except Exception:
                        return ""
                for v in o.values():
                    r = walk(v)
                    if r is not None:
                        return r
            elif isinstance(o, list):
                for v in o:
                    r = walk(v)
                    if r is not None:
                        return r
            return None
        return walk(resp)

    # ================= 会话准备（L1 嗅探）=================
    def prepare_sniff(self, page):
        """注册请求嗅探（UI 设置组织范围/日期预设期间采集会话参数）。

        返回内部 state（含 pending_preset 标记槽，供 set_preset_sniff 使用）。
        """
        state = {"list": None, "glhome": None, "org": [], "date": {}, "layout": None,
                 "pending_preset": [None], "card": None, "mounted": {}}

        def on_req(req):
            try:
                if "gl_voucher" not in req.url and "gl_newhome" not in req.url:
                    return
                pd = req.post_data
                if not pd:
                    return
                dec = unquote(pd)
                m_pid = re.search(r"pageId=([^&]+)", dec)
                pid = m_pid.group(1) if m_pid else ""
                if "gl_voucher" in req.url:
                    if "_gl_voucher_" in pid:
                        state["card"] = pid
                    elif "KDEHKIRNBLG" in pid:
                        state["list"] = pid
                if "gl_newhome" in req.url:
                    if pid.startswith("glroot"):
                        state["glhome"] = pid
                    if "_submaintab_" in dec:
                        m_arg = re.search(r'"args":\s*\[\s*"([^"]+)"', dec)
                        if m_arg:
                            state["mounted"][m_arg.group(1)] = True
                    if "_submaintab_" in dec and "_gl_voucher_" in dec:
                        m_layout = re.search(r'"layout":\s*"(\[.*?\])"', dec)
                        if m_layout:
                            state["layout"] = m_layout.group(1)
                if "commonSearch" in req.url:
                    m_org = re.search(
                        r'"FieldName":\s*\[\s*"org\.id"\s*\]\s*,\s*"Value":\s*\[([^\]]+)\]', dec)
                    if m_org:
                        ids = re.findall(r'"([^"]+)"', m_org.group(1))
                        if ids:
                            state["org"] = ids
                    if state["pending_preset"][0]:
                        m_date = re.search(
                            r'"FieldName":\s*\[\s*"bookeddate"\s*\]\s*,\s*"Value":\s*\[\s*"([^"]+)"', dec)
                        if m_date:
                            state["date"][state["pending_preset"][0]] = m_date.group(1)
            except Exception:
                pass

        page.on("request", on_req)
        self._sniff_handler = on_req
        self._sniff_state = state
        return state

    def set_preset_sniff(self, name):
        """标记接下来 UI 切换的日期预设名（今年/去年…），用于采集日期码。"""
        self._sniff_state["pending_preset"][0] = name

    def wait_card_mounted(self, card_pid=None, timeout=40):
        """等待 UI 开卡的挂载请求发生（升级后前端变慢，fetch 抢跑会拿到样板响应）。

        卡片 API 调用（showelecreceipt/selectTab 等）前必须调用。
        """
        import time
        st = getattr(self, "_sniff_state", None)
        if st is None:
            return False
        pid = card_pid or self._card_pid or st.get("card")
        if not pid:
            return False
        t0 = time.time()
        while time.time() - t0 < timeout:
            if st.get("mounted", {}).get(pid):
                return True
            self.page.wait_for_timeout(500)
        return st.get("mounted", {}).get(pid, False)

    def _fetch_with_retry(self, f, ac, page_id, params, app_id="gl",
                          probe=lambda resp: True, retries=2, wait_ms=2000):
        """偶发竞态重试：升级后页内 fetch 与前端请求队列竞争，偶发返回纯样板。

        probe(resp) 判定响应是否含目标产物（showForm/toast/数据），False 则重试。
        """
        resp = self._call(f, ac, page_id, app_id=app_id, params=params)
        for _ in range(retries):
            if probe(resp):
                return resp
            self.page.wait_for_timeout(wait_ms)
            resp = self._call(f, ac, page_id, app_id=app_id, params=params)
        return resp

    def wait_frontend_idle(self, quiet_ms=2500, timeout=40, prefixes=("gl", "form/")):
        """等前端请求队列安静（升级后 UI 开卡的前端控件初始化链未完成时，
        页内 fetch 对新表单的 loadData 会 IndexOutOfBounds——实测踩坑）。

        滑动窗口 quiet_ms 内无新增目标请求即认为安静。
        """
        import time
        counter = {"n": 0}

        def on_req(req):
            try:
                if any(pfx in req.url for pfx in ("gl_voucher", "gl_newhome", "gl_vchralt")):
                    counter["n"] += 1
            except Exception:
                pass

        self.page.on("request", on_req)
        try:
            t0 = time.time()
            last_n = counter["n"]
            last_change = time.time()
            while time.time() - t0 < timeout:
                self.page.wait_for_timeout(500)
                if counter["n"] != last_n:
                    last_n = counter["n"]
                    last_change = time.time()
                elif (time.time() - last_change) * 1000 >= quiet_ms:
                    return True
            return (time.time() - last_change) * 1000 >= quiet_ms
        finally:
            try:
                self.page.remove_listener("request", on_req)
            except Exception:
                pass

    def finish_sniff(self):
        """结束嗅探，落值到会话。返回缺失项列表。"""
        try:
            self.page.remove_listener("request", self._sniff_handler)
        except Exception:
            pass
        st = getattr(self, "_sniff_state", {})
        self.list_pid = self.list_pid or st.get("list")
        self.glhome_pid = self.glhome_pid or st.get("glhome")
        if st.get("org") and not self.org_ids:
            self.org_ids = st["org"]
        if st.get("date"):
            self.date_codes.update(st["date"])
        self.mount_layout = self.mount_layout or st.get("layout")
        missing = []
        if not self.list_pid:
            missing.append("list_pid")
        if not self.glhome_pid:
            missing.append("glhome_pid")
        if not self.org_ids:
            missing.append("org_ids")
        return missing

    # ================= L2：搜索 =================
    def search_voucher(self, voucher_no, date_code="__auto__", retry_no_date=True):
        """commonSearch → (凭证id, 5 元素紧凑行列表)。

        紧凑行 = [凭证明细id, 分录id, org.id, billstatus, billno]（列 50/51/49/11/10），
        这是升级后 entryRowClick 服务端校验要求的形态（54 列全行/单元素均失败）。

        date_code=None 时不带 bookeddate 过滤（支持任意年份，免 UI 切"去年"）；
        默认按凭证号年份选日期码/整年区间；未命中时依次兜底：
          1) 年份→当前年 的跨年区间（年审调整：凭证号年份≠记账年份）
          2) 不带日期过滤（服务端默认本期）
        每次尝试记录在 `last_search_attempts`，供任务层区分“真无凭证”与“搜索异常”。
        """
        import datetime
        year = None
        cy = datetime.date.today().year
        attempts = []          # (label, date_code, date_range, kind)
        if date_code == "__auto__":
            m = re.search(r"(\d{3})(20\d{2})(0[1-9]|1[0-2])(\d{4,5})$", voucher_no)
            year = int(m.group(2)) if m else None
            if year == cy:
                attempts.append(("今年码", self.date_codes.get("今年") or "66", None, "primary"))
            elif year == cy - 1:
                attempts.append(("去年码", self.date_codes.get("去年") or "68", None, "primary"))
            elif year:
                # 2024 及更早：无预设码，用 bookeddate 双日期值（实测服务端接受）
                attempts.append((f"{year}整年", None,
                                 (f"{year}-01-01", f"{year}-12-31"), "primary"))
            else:
                attempts.append(("无日期", None, None, "primary"))
        else:
            attempts.append((f"date_code={date_code}", date_code, None, "primary"))

        if retry_no_date:
            if year and year < cy:
                # 跨年兜底：billno 是精确过滤，宽区间不会捞回别的凭证
                attempts.append((f"{year}~{cy}跨年区间", None,
                                 (f"{year}-01-01", f"{cy}-12-31"), "fallback"))
            if date_code is not None:
                attempts.append(("无日期过滤", None, None, "fallback"))

        self.last_search_attempts = []
        for label, code, rng, kind in attempts:
            try:
                vid, rows = self._search_once(voucher_no, code, date_range=rng)
            except SessionExpired:
                raise
            except Exception as e:
                if kind == "primary":
                    raise
                # 兜底尝试失败不改变主结论；记录后继续
                self.last_search_attempts.append({
                    "label": label, "kind": kind, "hit": False, "rows": 0,
                    "debug": "", "exception": f"{type(e).__name__}: {e}"})
                continue
            dbg = str((self.last_debug or {}).get("commonSearch", ""))
            self.last_search_attempts.append({
                "label": label, "kind": kind, "hit": bool(vid), "rows": len(rows),
                "debug": dbg[:300], "exception": ""})
            if vid:
                return vid, rows
        return None, []

    def _search_once(self, voucher_no, date_code, date_range=None):
        orgset = {str(o) for o in self.org_ids}
        filters2 = [
            {"FieldName": ["booktype.id"], "Value": [self.booktype_id], "Compare": [""]},
            {"FieldName": ["billstatus"], "Value": [""], "Compare": [""]},
            {"FieldName": ["dlkf_isadjust"], "Value": [""], "Compare": [""]},
        ]
        if date_range:
            # 实测：双日期值 + 空 Compare 可返回该年全部凭证（2024 验证）
            filters2.insert(1, {"FieldName": ["bookeddate"],
                                "Value": [date_range[0], date_range[1]],
                                "Compare": ["", ""]})
        elif date_code is not None:
            filters2.insert(1, {"FieldName": ["bookeddate"], "Value": [date_code],
                                "Compare": [date_code]})
        if self.org_ids:
            filters2.append({"FieldName": ["org.id"], "Value": [str(o) for o in self.org_ids],
                             "Compare": [""] * len(self.org_ids)})
        params = [{
            "key": "filtercontainerap", "methodName": "commonSearch",
            "args": [[{"FieldName": ["billno"], "Value": [voucher_no]}], filters2, "entries"],
            "postData": [{"filtercontainerap": {"triggerSearch": True}}, []]}]
        resp = self._call("gl_voucher", "commonSearch", self.list_pid, params=params)
        # 非 JSON 的 200 响应（被踢后的登录页 HTML/WAF 网关页）此前会静默降级为
        # “无凭证”错误结论——基础设施故障不得伪装成业务结论（2026-10-24 评审 P1）
        if isinstance(resp, dict) and "_raw" in resp:
            raise RuntimeError(
                "搜索响应不是 JSON（可能是登录页/网关页，会话或网络异常）："
                + resp["_raw"][:120])
        id_pat = re.compile(r"^\d{15,25}$")
        self._last_row = None
        self._last_rows = []
        self._last_grid = None     # 命中行的完整网格 {dataindex, rows}（凭证头解析用）
        st_col = bno_col = None
        hit_rows = []
        win_di = {}

        def walk(o):
            nonlocal st_col, bno_col
            if isinstance(o, list):
                for v in o:
                    if walk(v):
                        return True     # 已命中网格：停止遍历兄弟分支
                return False
            if not isinstance(o, dict):
                return False
            data = o.get("data") if isinstance(o.get("data"), dict) else o
            if "dataindex" in data and "rows" in data:
                di = data["dataindex"]
                bc = di.get("billno")
                sc = di.get("billstatus", 11)
                for row in (data.get("rows") or []):
                    if isinstance(row, list) and bc is not None and bc < len(row) \
                            and str(row[bc]) == voucher_no:
                        hit_rows.append((row, bc, sc))
                if hit_rows:
                    bno_col, st_col = bc, sc
                    win_di.clear()
                    win_di.update(di)
                    return True
            for v in o.values():
                if walk(v):
                    return True
            return False

        walk(resp)

        def compact_of(row, bc, sc):
            c_vid = win_di.get(KEY_VID, COL_VID)
            c_ent = win_di.get(KEY_ENTRY, COL_ENTRY)
            c_org = win_di.get(KEY_ORG, COL_ORG)
            try:
                return [str(row[c_vid]), str(row[c_ent]), str(row[c_org]),
                        str(row[sc]), str(row[bc])]
            except (IndexError, TypeError):
                pass
            ids = [str(x) for x in row[bc:] if isinstance(x, str) and id_pat.match(x)]
            org_id = next((x for x in ids if x in orgset),
                          str(self.org_ids[0]) if self.org_ids else "")
            rest = [x for x in ids if x not in orgset]
            if len(rest) >= 2:
                return [rest[0], rest[1], org_id, str(row[sc]), str(row[bc])]
            return None

        rows = []
        for row, bc, sc in hit_rows:
            c = compact_of(row, bc, sc)
            if c:
                rows.append(c)
        if hit_rows and not rows:
            # 命中了 billno，但 49/50/51 列结构解析失败：属表单升级，不能判“无凭证”
            self.last_debug = {"commonSearch": self._txt(resp)[:400],
                               "date_code": date_code,
                               "parse_error": "hit_rows>0 but compact rows empty"}
            raise RuntimeError(
                "commonSearch 命中凭证但紧凑行解析失败（列号/表格结构可能变更）")
        if not rows:
            self.last_debug = {"commonSearch": self._txt(resp)[:400],
                               "date_code": date_code}
            return None, []
        self._last_row = hit_rows[0][0]
        self._last_rows = rows
        # 凭证头 sidecar（voucher_head.parse_entries_grid）消费：dataindex + 命中全行
        self._last_grid = {"dataindex": dict(win_di),
                           "rows": [r for r, _bc, _sc in hit_rows]}
        return rows[0][0], rows

    # ================= 挂载原语（铁律1）=================
    def mount(self, pid, with_layout=False):
        """gl_newhome selectTab(_submaintab_, pid)。

        with_layout=True 时用嗅探的 layout（卡片挂载形态，[2806]）；
        否则用简化 postData=[{},[]]（普通表单挂载形态，[2810]/[1812]）。
        """
        if not self.glhome_pid:
            raise RuntimeError("glhome_pid 未嗅探（先 finish_sniff）")
        post = [{}, []]
        if with_layout and self.mount_layout:
            post = [{"gridcontainerap": {"layout": self.mount_layout}}, []]
        params = [{"key": "_submaintab_", "methodName": "selectTab",
                   "args": [pid], "postData": post}]
        return self._call("gl_newhome", "selectTab", self.glhome_pid, params=params)

    # ================= K1-K3：开卡 =================
    def open_card(self, vid=None, rows=None, card_pid=None):
        """纯 API 开卡：entryRowClick → loadData(仅一次) → 挂载。

        rows = search_voucher 返回的 5 元素紧凑行列表（同一凭证可能有多条分录行）。
        升级后服务端只认这种紧凑行；传 54 列全行或单元素会 IndexOutOfBounds。
        """
        rows = rows or getattr(self, "_last_rows", None) or []
        if not rows:
            raise RuntimeError("open_card 缺少紧凑行（先 search_voucher）")
        vid = vid or rows[0][0]
        card_pid = card_pid or f"{self.list_pid}_gl_voucher_{vid}"
        params = [
            {"key": "billlistap", "methodName": "entryRowClick",
             "args": [0, "billno"],
             "postData": [{"billlistap": {"fieldKey": "billno", "row": 0,
                                          "selRows": list(range(len(rows))),
                                          "selDatas": rows,
                                          "isClientNewRow": False, "clientNewRows": ""}}, []]},
            {"key": "billlistap", "methodName": "hyperLinkClick",
             "args": ["billno", 0], "postData": [{}, []]},
        ]
        resp = self._call("gl_voucher", "entryRowClick", self.list_pid, params=params)
        sf = self._find_showform(resp)
        if not sf:
            # 卡片已在服务端会话里打开：响应 a=activate, p=[card_pid]
            act = None
            for a in self._actions(resp):
                if a.get("a") == "activate" and isinstance(a.get("p"), list) and a["p"]:
                    act = a["p"][0]
                    break
            self.last_debug = {"entryRowClick": self._txt(resp)[:300]}
            if act:
                raise RuntimeError(
                    f"卡片已在本会话打开（activate: {act}）；请使用全新登录会话"
                    "（TaskRunner 默认 fresh_session，或 CLI --reuse-session=false）")
            raise RuntimeError("entryRowClick 未返回卡片 showForm")
        card_pid = self._showform_pid(resp) or card_pid
        # K2 loadData（铁律2：仅一次）——必须带动作信封，空 params 会被服务端拒绝
        resp_load = self.card_load(card_pid)
        self.last_card_load = resp_load   # 诊断用：保留原始 loadData（审批流/工具栏 key 探测）
        self._card_info = self._parse_card_info(resp_load)
        # K3 挂载（铁律1；卡片形态带 layout，失败降级简化形态）
        r = self.mount(card_pid, with_layout=True)
        if "errorTitle" in self._txt(r):
            self.mount(card_pid, with_layout=False)
        self._card_pid = card_pid
        return card_pid

    def card_load(self, card_pid):
        """卡片 loadData（唯一一次；重复调用会毒化会话——铁律2）。"""
        if card_pid in self._card_loaded:
            return None
        self._card_loaded.add(card_pid)
        return self._call("gl_voucher", "loadData", card_pid, params=LOAD_PARAMS)

    def reset_card(self):
        """换下一个凭证前清运行态（vchr_pid 每卡片独立）。"""
        self._card_pid = None
        self._vchr_pid = None
        self._card_info = {}

    def _parse_card_info(self, resp):
        """从卡片 loadData 响应提取元数据（样本：api_probe/card_loadData.json）。

        字段形态：{"v": "<id>", "某公司名称", "ORG", "", ""], "k": "org"}
                  {"v": "4", "k": "attachment"}   ← 凭证级附件聚合计数（对账基准，
                  实测 30034：v=4 恰等于源单附件数，不含发票/回单——升级后需多样本复核口径）
        """
        info = {"org_name": "", "attachment_count": None, "period": "", "bookeddate": "",
                "att_download": None, "att_download_msg": ""}
        for a in self._actions(resp):
            p0 = a.get("p")
            if not isinstance(p0, list):
                continue
            for item in p0:
                if not isinstance(item, dict):
                    continue
                k = item.get("k")
                # 凭证级附件面板权限（批次14 E）：卡片 k=attachment 计数与非源单附件
                # 对不上时，用它判断「工具取不到」是否有权限层面的确定原因。
                if str(item.get("methodname") or item.get("methodName") or "") \
                        == "setAttPermission":
                    args = item.get("args") or []
                    perm = args[0] if args and isinstance(args[0], dict) else {}
                    dl = perm.get("download") if isinstance(perm.get("download"), dict) else {}
                    if dl:
                        info["att_download"] = dl.get("download")
                        info["att_download_msg"] = str(dl.get("msg") or "")
                    continue
                if k == "org" and isinstance(item.get("v"), list) and len(item["v"]) >= 2:
                    info["org_name"] = str(item["v"][1] or "")
                elif k == "attachment" and item.get("v") is not None:
                    try:
                        info["attachment_count"] = int(str(item["v"]))
                    except (TypeError, ValueError):
                        pass
                elif k == "period" and isinstance(item.get("v"), list) and item["v"]:
                    info["period"] = str(item["v"][0] or "")
                elif k == "bookeddate" and isinstance(item.get("v"), list) and item["v"]:
                    info["bookeddate"] = str(item["v"][0] or "")
        # 兜底：字段若被升级移动到更深层，递归再找一次
        if info["attachment_count"] is None or not info["org_name"]:
            def walk(o):
                if isinstance(o, dict):
                    if o.get("k") == "attachment" and o.get("v") is not None                             and info["attachment_count"] is None:
                        try:
                            info["attachment_count"] = int(str(o["v"]))
                        except (TypeError, ValueError):
                            pass
                    if o.get("k") == "org" and isinstance(o.get("v"), list)                             and len(o["v"]) >= 2 and not info["org_name"]:
                        info["org_name"] = str(o["v"][1] or "")
                    if o.get("k") == "period" and isinstance(o.get("v"), list)                             and o["v"] and not info["period"]:
                        info["period"] = str(o["v"][0] or "")
                    for v in o.values():
                        walk(v)
                elif isinstance(o, list):
                    for v in o:
                        walk(v)
            walk(resp)
        return info

    @property
    def card_info(self):
        return dict(self._card_info)

    # ================= F1-F2：发票（弹窗类）=================
    def invoice_files(self):
        """viewinvoice（用 list_pid！B:1025）→ rim loadData → 文件清单。

        返回 (files, toast, expected)：expected=invoice_count+attach_count
        （发票查看器自带计数，对账基准，rim 样本 k:invoice_count/attach_count）。
        """
        resp = self._fetch_with_retry(
            "gl_voucher", "viewinvoice", self.list_pid,
            [{"key": "toolbarap", "methodName": "itemClick",
              "args": ["viewinvoice", ""], "postData": [{}, []]}],
            probe=lambda r: self._showform_pid(r) or self._toast(r))
        pid = self._showform_pid(resp)
        toast = self._toast(resp)
        if not pid:
            return [], (toast or "发票查看器未打开"), 0
        resp2 = self._call("rim_view_invoice", "loadData", pid, params=LOAD_PARAMS,
                           app_id="rim")
        files = self._file_list(resp2)
        expected = 0
        for a in self._actions(resp2):
            p0 = a.get("p")
            if not isinstance(p0, list):
                continue
            kv = {}
            for item in p0:
                if isinstance(item, dict) and item.get("k") and "text" in item:
                    kv[item["k"]] = str(item["text"])
            if "invoice_count" in kv:
                try:
                    expected = int(kv.get("invoice_count", 0)) + int(kv.get("attach_count", 0))
                except ValueError:
                    pass
                break
        return files, None, expected

    def invoice_entries(self):
        """发票取数：按 viewinvoice 返回的查看器类型分流。

        - 旧版 rim_view_invoice：downloadUrl 只是封面；真发票在『下载所有文件』
          的 zip 内（内部文件名=发票号.ofd）。
        - 2026-10 新版 sim_vatinvoice：发票查询表格 → 双击发票号 →
          eip 预览 iframe → application/pdf（URL 含发票号）。
        - 无发票：toast「未获取到有效发票信息」或空查看器。

        返回 (entries, toast, expected)，entries=[{name, data}]。
        """
        resp = self._fetch_with_retry(
            "gl_voucher", "viewinvoice", self.list_pid,
            [{"key": "toolbarap", "methodName": "itemClick",
              "args": ["viewinvoice", ""], "postData": [{}, []]}],
            probe=lambda r: self._showform_pid(r) or self._toast(r))
        pid = self._showform_pid(resp)
        toast = self._toast(resp)
        if not pid:
            return [], (toast or "发票查看器未打开"), 0
        form_id, app_id, _ = self._showform_form(resp)
        if app_id == "sim":
            # 2026-10 新版数电发票：优先纯 API 取 downloadUrl（1~2s/张）；
            # 只有 API 链异常时才回退到 UI 双击预览（兼容前端渲染差异）。
            try:
                return self._invoice_entries_sim_api(pid)
            except SessionExpired:
                raise
            except Exception as e:
                self.last_debug = {"invoice_sim_api": f"{type(e).__name__}: {e}"}
                return self._invoice_entries_sim(pid)
        if app_id == "gl":
            # gl_invoicecloudpage 是容器（内嵌 bos_list + 多个 rim_view_invoice），
            # loadData 首次可能只回骨架；内嵌表单必须前端渲染后才能取数，
            # fetch 直调会返回「长时间未操作」。不能按 rim 处理，否则空查看器
            # 会被短路成“无发票”；收票单（AVT）发票由源单路径补齐。
            self.last_debug = {"invoice_gl_container": True}
            return [], "GL容器（发票改由收票单路径提取）", 0
        resp2 = self._call("rim_view_invoice", "loadData", pid,
                           params=LOAD_PARAMS, app_id="rim")
        expected = 0
        count_seen = False
        for a in self._actions(resp2):
            p0 = a.get("p")
            if not isinstance(p0, list):
                continue
            kv = {i.get("k"): str(i.get("text", "")) for i in p0 if isinstance(i, dict)}
            if "invoice_count" in kv:
                count_seen = True
                try:
                    expected = int(kv.get("invoice_count", 0)) + int(kv.get("attach_count", 0))
                except ValueError:
                    pass
                break

        txt2 = self._txt(resp2)
        if "errorTitle" in txt2 or "IndexOutOfBounds" in txt2:
            # P0：loadData 失败不能被下面的“空查看器”短路误判成无发票
            self.last_debug = {"invoice_load": txt2[:300]}
            raise RuntimeError("发票查看器 loadData 报错: " + txt2[:180])

        file_list = self._file_list(resp2)
        if expected == 0 and not file_list:
            # 2026-10 升级后：空查看器点击『下载所有文件』返回 updateControlMetadata
            # 而非报错。计数与文件清单都为 0 即「无发票」，短路避免误标失败。
            self.last_debug = {"invoice_empty": True, "count_seen": count_seen}
            return [], "无发票", 0
        if expected > 0 and not file_list:
            # 留证：有计数但文件清单为空，可能是懒加载或结构变化，继续尝试点击
            self.last_debug = {"invoice_count_positive_no_files": True,
                               "expected": expected}
        def _click_download_all():
            click = self._call(
                "rim_view_invoice", "click", pid,
                params=[{"key": "download_all_file", "methodName": "click",
                         "args": [], "postData": [{}, []]}],
                app_id="rim")
            got = None
            for a in self._actions(click):
                if a.get("a") == "download" and isinstance(a.get("p"), list) and a["p"]:
                    got = a["p"][0]
                    break
            return got, click

        # 偶发：viewer 刚 loadData 完 click 返回空动作（实测一次），短等待重试
        url, click = _click_download_all()
        for _ in range(2):
            if url:
                break
            self.page.wait_for_timeout(1200)
            url, click = _click_download_all()
        if not url:
            # 批次15 E（某凭证三趟复现）：『下载所有文件』无 download 链接，
            # 但查看器 file_list 可见文件。人工复核确认该文件是「内部合同报销单」
            # ——不是真发票（真发票的 downloadUrl 只是封面，但那类场景 zip 链路
            # 正常，不会走到这里）。回退：直取查看器 downloadUrl，文件名不含
            # 发票特征的按内部单据交付 + 业务备注，不算下载失败。
            if file_list:
                entries_fb = []
                for f in file_list:
                    try:
                        data = self.download(f["url"])
                    except SessionExpired:
                        raise
                    except Exception as e:
                        self.last_debug = {"invoice_fb_dl": f"{type(e).__name__}: {e}"}
                        entries_fb = None
                        break
                    entries_fb.append({"name": f["name"], "data": data,
                                       "fallback": True})
                if entries_fb:
                    self.last_debug = {"invoice_fallback_direct": True,
                                       "expected": expected,
                                       "file_count": len(file_list),
                                       "count_seen": count_seen}
                    return entries_fb, "DOWNLOAD_ALL_FALLBACK", 0
            self.last_debug = {"invoice_click": self._txt(click)[:300],
                               "expected": expected,
                               "file_count": len(file_list),
                               "count_seen": count_seen}
            raise RuntimeError(
                f"发票『下载所有文件』未返回 download 链接"
                f"（expected={expected}, file_list={len(file_list)}, "
                f"count_seen={count_seen}）")
        data = self.download(url)
        entries = []
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                for n in z.namelist():
                    if n.endswith("/"):
                        continue
                    entries.append({"name": Path(n).name, "data": z.read(n)})
        except zipfile.BadZipFile:
            raise RuntimeError(f"发票 zip 下载异常（非 zip 内容 {len(data)}B）")
        return entries, None, expected

    # ---------- rim 查看器逐票兜底（批次17 20039：download_all 缺票） ----------
    def _ensure_rim_viewer_ui(self, page) -> bool:
        """确保 rim 发票查看器（图片模式）在 UI 打开。"""
        from .engine import GegSession
        if "下载所有文件" not in (page.evaluate("() => document.body.innerText||''") or ""):
            el = GegSession.visible_text_handle(page, "查看发票")
            if el is None:
                return False
            GegSession.js_click(page, el, "查看发票")
            for _ in range(10):
                page.wait_for_timeout(2000)
                if "下载所有文件" in (page.evaluate("() => document.body.innerText||''") or ""):
                    break
            else:
                return False
        return True

    @staticmethod
    def _viewer_thumbs(page) -> list[dict]:
        """查看器可点选点：左树缩略图 + 数字标签（树项选择同样生效）。

        批次18 实测：个别发票的缩略图不渲染/不在视口，但树项的数字标签
        始终在；点标签也能切换侧边栏选中项，是缩略图路径的必要补充。
        y 越出窗口的跳过（点击会落空）。"""
        return page.evaluate("""() => {
            const vh = window.innerHeight;
            const out = [];
            const ok = (el, r) => el && !el.getAttribute('data-geg-done')
                && r.width > 2 && r.y > 120 && r.y < vh - 30 && el.offsetParent;
            const cand = [];
            document.querySelectorAll('img').forEach(im => {
                const r = im.getBoundingClientRect();
                if (r.width > 60 && r.height > 50) cand.push([im, r]);
            });
            const hasLeftImg = cand.some(([, r]) => r.x < 400);
            cand.forEach(([im, r]) => {
                if (hasLeftImg && r.x >= 400) return;
                if (ok(im, r)) out.push({x: Math.round(r.x + r.width/2),
                                         y: Math.round(r.y + r.height/2), kind: 'img'});
            });
            // 数字标签：只取树容器（kd-cq-container）内的项，排除分录表格
            // （kd-table 的 1..N 是账簿行/页号，点了无效——批次18 实测 16 个白点）
            document.querySelectorAll('*').forEach(e => {
                if (e.children.length) return;
                const t = (e.textContent || '').trim();
                if (!/^\d{1,2}$/.test(t)) return;
                const r = e.getBoundingClientRect();
                if (r.x >= 400 || !ok(e, r)) return;
                let up = e.parentElement, inTree = false, inTable = false;
                for (let i = 0; i < 4 && up; i++) {
                    const c = (up.className || '').toString();
                    if (c.includes('kd-cq-container') || c.includes('kd-cq-flexpanel')) inTree = true;
                    if (c.includes('kd-table')) inTable = true;
                    up = up.parentElement;
                }
                if (inTree && !inTable)
                    out.push({x: Math.round(r.x + r.width/2),
                              y: Math.round(r.y + r.height/2), kind: 'label'});
            });
            return out;
        }""")

    @staticmethod
    def _mark_thumb_done(page, key=None, x=None, y=None, final=True):
        """给坐标处元素打已处理标记（img 或标签叶子；重渲染会丢标，可接受）。

        final=False（侧栏未及时刷新的"none"类）**只标记图片、不标记标签**：
        标签是"慢渲染"的主要受害者，需保留重试机会（批次18 基准实证：
        标记标签会导致每轮随机漏 3 张）。
        """
        if x is None:
            return
        try:
            page.evaluate("""([pt, fin]) => {
                const el = document.elementFromPoint(pt.x, pt.y);
                if (!el) return;
                const img = el.closest ? el.closest('img') : null;
                const tgt = img || (fin && el.children.length === 0 ? el : null);
                if (tgt) tgt.setAttribute('data-geg-done', '1');
            }""", [{"x": x, "y": y}, bool(final)])
        except Exception:
            pass

    @staticmethod
    def _viewer_thumb_sig(page) -> str:
        """左树缩略图 y 坐标签名（判定滚动是否推进）。"""
        return page.evaluate("""() => {
            const ys = [];
            document.querySelectorAll('img').forEach(im => {
                const r = im.getBoundingClientRect();
                if (r.width > 60 && r.height > 50 && r.x < 400 && im.offsetParent)
                    ys.push(Math.round(r.y));
            });
            return ys.join(',');
        }""")

    @staticmethod
    def _tree_scroll_step(page) -> bool:
        """左树滚轮步进。wheel 由光标下最近的可滚动祖先处理，比 scrollTop
        赋值可靠（批次18 实测：scrollTop 赋值常命中错误祖先而不动）。

        以 y 坐标签名变化判定推进；无变化返回 False（到底/不可滚）。
        """
        info = page.evaluate("""() => {
            let pt = null;
            document.querySelectorAll('img').forEach(im => {
                const r = im.getBoundingClientRect();
                if (r.width > 60 && r.height > 50 && r.x < 400 && r.y > 120
                        && r.y < window.innerHeight - 30 && im.offsetParent && !pt)
                    pt = {x: Math.round(r.x + r.width/2), y: Math.round(r.y + r.height/2)};
            });
            if (!pt) return null;
            // 缓存树滚动容器引用（window 属性跨 evaluate 存活），
            // 供 _viewer_thumbs 计算世界坐标去重键。查看器重开时容器会重建，
            // 用 isConnected 判定失效并重取。
            if (!window.__gegTree || !window.__gegTree.isConnected) {
                window.__gegTree = null;
                const el0 = document.elementFromPoint(pt.x, pt.y);
                let up = el0;
                while (up && up !== document.body) {
                    if (up.scrollHeight > up.clientHeight + 40) { window.__gegTree = up; break; }
                    up = up.parentElement;
                }
            }
            return pt;
        }""")
        if not info:
            return False
        before = CosmicSession._viewer_thumb_sig(page)
        page.mouse.move(info["x"], info["y"])
        page.mouse.wheel(0, 300)
        page.wait_for_timeout(1000)
        after = CosmicSession._viewer_thumb_sig(page)
        return after != before

    def invoice_per_invoice_dl(self, have_nos: set, want: int | None = None) -> list[dict]:
        """『下载所有文件』缺票时的逐票兜底（批次17 P2-2，真机协议实测）。

        UI 链路（与人工一致）：双击发票缩略图 → 预览弹层显示发票号码与
        「下载发票文件」→ 点击触发 rim `download_invoice_file` 动作 →
        从动作响应解析 `a=download` 的 tempfile 直链 → API 下载字节。
        已有票号（have_nos）与封面（弹层无发票号码）跳过。
        返回 [{name: <发票号>.<ext>, data}]；查看器不是图片模式时返回 []。
        """
        import re as _re
        from .engine import GegSession
        page = self.page
        out = []
        trace = []          # 逐缩略图处置轨迹（诊断用：last_debug["per_inv_trace"]）
        if not self._ensure_rim_viewer_ui(page):
            self.last_debug = {"per_inv": "查看器未打开"}
            return out
        # 每次调用重置页面级去重状态（window 属性跨凭证存活，必须清）
        try:
            page.evaluate("() => { window.__gegTree = null; }")
        except Exception:
            pass
        dl_urls = []

        def on_resp(r):
            try:
                if "InvokeAction" not in r.url:
                    return
                data = json.loads(r.text())

                def walk(o):
                    if isinstance(o, dict):
                        if (o.get("a") == "download" and isinstance(o.get("p"), list)
                                and o["p"] and isinstance(o["p"][0], str)
                                and "download.do" in o["p"][0]):
                            dl_urls.append(o["p"][0])
                        for v in o.values():
                            walk(v)
                    elif isinstance(o, list):
                        for v in o:
                            walk(v)

                walk(data)
            except Exception:
                pass

        ti = 0
        stuck = 0
        rewinds = 0
        last_no = None
        while ti < 200:          # 安全上限：滚动遍历 13张+封面 ≈ 20屏，兜底 200 次
            ti += 1
            ths = self._viewer_thumbs(page)
            if ti > len(ths):
                # 左树懒加载：视口外缩略图无坐标（批次18 实测：
                # 13张发票+封面，初始仅渲染 5 个，滚动逐步加载）
                if not self._tree_scroll_step(page):
                    stuck += 1
                    page.wait_for_timeout(1200)   # 懒加载渲染延迟：多等一轮再判到底
                    if stuck >= 3:
                        # 到底：若目标未达，回卷到顶再扫一遍（懒加载窗口可能
                        # 跳过条目——批次18 基准多轮漏 2~3 张实证）
                        if (want and len(out) < want and rewinds < 2):
                            rewinds += 1
                            stuck = 0
                            ti = 0
                            trace.append({"dlg": "rewind"})
                            page.mouse.wheel(0, -20000)
                            page.wait_for_timeout(1200)
                            continue
                        trace.append({"dlg": "scroll_end"})
                        break
                    continue
                stuck = 0
                ti = 0
                continue
            th = ths[ti - 1]
            item = {"thumb": th.get("key") or f"{th['x']},{th['y']}",
                    "at": [th["x"], th["y"]], "key": th.get("key")}
            trace.append(item)
            try:
                # 单击缩略图 → 右侧侧边栏切换到该发票（批次18 人工实测）。
                # 不用 Escape 关闭：Escape 会连查看器一起关掉（多轮实证），
                # 点下一张缩略图即切换侧边栏。
                page.mouse.click(th["x"], th["y"])
                dlg = None
                # 侧栏切换通常 0.3~0.8s 内完成；标签类条目响应更快，轮询更短
                #（旧版 4×1.2s 白等；封面/无效点占大头）
                polls = 4 if th.get("kind") == "label" else 7
                for _ in range(polls):
                    page.wait_for_timeout(400)
                    body = page.evaluate("() => document.body.innerText||''")
                    m0 = _re.search(r"发票号码[\s:：]*\n?\s*(\d{8,})", body)
                    if m0 and m0.group(1) != last_no:
                        dlg = body
                        break
                    if "封面信息" in body and "发票信息" not in body:
                        item["dlg"] = "cover"
                        break        # 封面：无发票信息面板
                if not dlg and th.get("kind") != "label":
                    # 兜底：双击（仅图片版式可能需要；标签单击即选中，不必重试）
                    page.mouse.dblclick(th["x"], th["y"])
                    for _ in range(5):
                        page.wait_for_timeout(400)
                        body = page.evaluate("() => document.body.innerText||''")
                        if "下载发票文件" in body:
                            dlg = body
                            break
                        if "封面信息" in body and "发票信息" not in body:
                            item["dlg"] = "cover"
                            break
                if not dlg:
                    # 侧栏未刷新/无效点：标签保留重试（只标记图片），
                    # 封面属终态；避免把"渲染慢"误判为永久无效
                    is_cover = item.get("dlg") == "cover"
                    item["dlg"] = item.get("dlg") or "none"
                    self._mark_thumb_done(page, None, th["x"], th["y"], final=is_cover)
                    continue
                item["dlg"] = "invoice"
                m = _re.search(r"发票号码\s*\n?\s*(\d{8,})", dlg)
                item["no"] = (m.group(1) if m else "")
                if not m or m.group(1) in have_nos:
                    item["skip"] = "no_no" if not m else "already_have"
                    last_no = m.group(1) if m else last_no
                    self._mark_thumb_done(page, None, th["x"], th["y"])
                    continue
                inv = m.group(1)
                btn = page.evaluate("""() => {
                    const out = [];
                    document.querySelectorAll('*').forEach(e => {
                        if (e.children.length === 0 && (e.offsetParent || e.offsetWidth)
                                && (e.textContent || '').trim() === '下载发票文件') {
                            const r = e.getBoundingClientRect();
                            out.push({x: Math.round(r.x + r.width/2),
                                      y: Math.round(r.y + r.height/2)});
                        }
                    });
                    return out;
                }""")
                if not btn:
                    continue
                # 点击后前端会自行消费 a=download 的一次性链接（实测二次请求
                # 返回「链接已超时！」）——直接抓浏览器这次下载的响应体 / 下载
                # 事件落盘，不再二次请求临时链接。
                grab = {"data": None, "file": None}
                dl_urls.clear()

                def on_dl_resp(r):
                    # 放宽捕获：不同发票类型的下载端点不同（download.do /
                    # file/download / export…），只要响应体是 PDF/OFD(zip) 即取。
                    u = (r.url or "").lower()
                    if not any(k in u for k in ("download", "export", "file", "attachment")):
                        return
                    try:
                        b = r.body()
                    except Exception:
                        return
                    if b[:4] == b"%PDF" or b[:2] == b"PK":
                        grab["data"] = b

                def on_dl_event(d):
                    try:
                        path = d.path()
                        if path:
                            grab["file"] = path
                    except Exception:
                        pass

                page.on("response", on_dl_resp)
                page.on("download", on_dl_event)
                page.on("response", on_resp)
                try:
                    page.mouse.click(btn[0]["x"], btn[0]["y"])
                    # 单张下载服务端偶发慢（OSS 直传/大文件）：快速轮询，最长 12s
                    for _ in range(40):
                        page.wait_for_timeout(300)
                        if grab["data"] or grab["file"]:
                            break
                finally:
                    for ev, fn in (("response", on_dl_resp), ("download", on_dl_event),
                                   ("response", on_resp)):
                        try:
                            page.remove_listener(ev, fn)
                        except Exception:
                            pass
                data = grab["data"]
                if not data and grab["file"]:
                    try:
                        data = Path(grab["file"]).read_bytes()
                    except Exception:
                        data = None
                    finally:
                        try:
                            os.unlink(grab["file"])      # Chromium 临时下载文件
                        except OSError:
                            pass
                if not data and dl_urls:
                    # 兜底：前端没自己取时才二次请求（可能已超时，失败即放弃）
                    try:
                        data = self.download(dl_urls[0])
                    except Exception as e:
                        item["skip"] = f"url_expired: {e}"
                        data = None
                if not data:
                    item["skip"] = item.get("skip") or "no_download_data"
                    self._mark_thumb_done(page, None, th["x"], th["y"])
                    continue
                self._raise_if_session_payload(data)
                if data[:4] == b"%PDF":
                    ext = ".pdf"
                elif data[:2] == b"PK":
                    ext = ".ofd"
                else:
                    preview = data[:160].decode("utf-8", errors="replace")
                    preview = "".join(ch for ch in preview if ch.isprintable())
                    raise RuntimeError(
                        f"发票 {inv} 逐票内容校验失败（文件头 {data[:8].hex()}"
                        f"，返回内容: {preview[:100]}）")
                out.append({"name": f"{inv}{ext}", "data": data})
                item["got"] = f"{inv}{ext}"
                have_nos.add(inv)
                last_no = inv
                self._mark_thumb_done(page, None, th["x"], th["y"])
                if want and len(out) >= want:
                    # 达到目标缺票数即停：虚拟化重渲染会丢打标导致重复点击，
                    # 达到 want 后继续扫纯属浪费（批次18 基准 93s→可再省 ~30s）
                    trace.append({"dlg": f"reached_want={want}"})
                    break
            except SessionExpired:
                raise
            except Exception as e:
                item["error"] = f"{type(e).__name__}: {e}"
                self._mark_thumb_done(page, None, th["x"], th["y"])
        self.last_debug = {"per_inv_trace": trace, "per_inv_got": len(out)}
        return out

    @staticmethod
    def _sim_grid_rows(resp):
        """从 sim_vatinvoice loadData 提取发票行（invoiceno/id/billno/状态）。"""
        out, seen = [], set()

        def walk(o):
            if isinstance(o, dict):
                data = o.get("data")
                if isinstance(data, dict) and isinstance(data.get("rows"), list):
                    di = data.get("dataindex")
                    if isinstance(di, dict) and "invoiceno" in di:
                        for row in data["rows"]:
                            try:
                                no = str(row[di["invoiceno"]] or "").strip()
                                sid = str(row[di["sim_vatinvoice_id"]] or "").strip()
                                billno = str(row[di["billno"]] or "").strip()
                            except (IndexError, KeyError, TypeError):
                                continue
                            state = ""
                            try:
                                state = str(row[di.get("issuebillstatus", di.get("s", 0))] or "")
                            except (IndexError, KeyError, TypeError):
                                pass
                            key = (no, sid, billno)
                            if no and sid and key not in seen:
                                seen.add(key)
                                out.append({"invoiceno": no, "sid": sid,
                                            "billno": billno, "state": state})
                for v in o.values():
                    walk(v)
            elif isinstance(o, list):
                for v in o:
                    walk(v)

        walk(resp)
        return out

    @staticmethod
    def _sim_download_urls(resp) -> list[str]:
        """从 sim_preissue_preview loadData 提取全部 attachment/download.do 直链。"""
        hit = []

        def walk(o):
            if isinstance(o, dict):
                u = o.get("downloadUrl")
                if isinstance(u, str) and u.strip():
                    u = u.strip().replace("\/", "/")
                    if u not in hit:
                        hit.append(u)
                for v in o.values():
                    walk(v)
            elif isinstance(o, list):
                for v in o:
                    walk(v)

        walk(resp)
        return hit

    @staticmethod
    def _sim_download_url(resp, invoiceno: str = "") -> str | None:
        """挑与发票号绑定的直链：竞态下响应可能夹带上一张发票的表单，
        不绑定会把 A 票内容存成 发票NO.B（2026-10-24 评审 P1）。

        有含发票号的 URL 用之；唯一一条时可用（单票场景）；多条且无绑定 → None
        （调用方按未取到处理，宁可走 UI 兜底也不张冠李戴）。
        """
        urls = CosmicSession._sim_download_urls(resp)
        if not urls:
            return None
        if invoiceno:
            bound = [u for u in urls if invoiceno in u]
            if bound:
                return bound[0]
            if len(urls) == 1:
                return urls[0]
            return None          # 多条且都不含本发票号：无法判定归属
        return urls[0]

    def _invoice_entries_sim_api(self, pid):
        """纯 API 取新版数电发票：loadData → entryRowClick → show → preview → PDF。"""
        resp = self._call("sim_vatinvoice", "loadData", pid,
                          params=LOAD_PARAMS, app_id="sim")
        txt = self._txt(resp)
        if "errorTitle" in txt or "IndexOutOfBounds" in txt:
            self.last_debug = {"invoice_sim_load": txt[:300]}
            raise RuntimeError("sim_vatinvoice loadData 报错: " + txt[:160])
        rows = self._sim_grid_rows(resp)
        if not rows:
            # 响应里没有发票网格（骨架/竞态）→ 抛错走 UI 兜底；
            # 有 invoiceno 网格但 rows=0 才是真无发票。
            if "invoiceno" not in txt:
                self.last_debug = {"invoice_sim_skeleton": txt[:300]}
                raise RuntimeError("sim_vatinvoice 未返回发票网格")
            self.last_debug = {"invoice_sim_empty": True}
            return [], "无发票", 0

        entries = []
        for idx, row in enumerate(rows):
            params = [
                {"key": "billlistap", "methodName": "entryRowClick",
                 "args": [idx, "invoiceno"],
                 "postData": [{"billlistap": {
                     "fieldKey": "invoiceno", "row": idx, "selRows": [idx],
                     "selDatas": [[row["sid"], row["state"], row["billno"]]],
                     "isClientNewRow": False, "clientNewRows": ""}}, []]},
                {"key": "billlistap", "methodName": "hyperLinkClick",
                 "args": ["invoiceno", idx], "postData": [{}, []]},
                {"key": "billlistap", "methodName": "entryRowClick",
                 "args": [idx, "invoiceno"], "postData": [{}, []]},
            ]
            er = self._call("sim_vatinvoice", "entryRowClick", pid,
                            params=params, app_id="sim")
            form2, app2, show_pid = self._showform_form(er)
            if not show_pid:
                self.last_debug = {"invoice_sim_show": self._txt(er)[:300],
                                   "invoice": row["invoiceno"]}
                raise RuntimeError(f"发票 {row['invoiceno']} 未返回 sim_invoice_show")

            show = self._call("sim_invoice_show", "loadData", show_pid,
                              params=LOAD_PARAMS, app_id=app2 or "sim")
            form3, app3, prev_pid = self._showform_form(show)
            if not prev_pid:
                self.last_debug = {"invoice_sim_preview": self._txt(show)[:300],
                                   "invoice": row["invoiceno"]}
                raise RuntimeError(f"发票 {row['invoiceno']} 未返回 sim_preissue_preview")

            prev = self._call("sim_preissue_preview", "loadData", prev_pid,
                              params=LOAD_PARAMS, app_id=app3 or "sim")
            url = self._sim_download_url(prev, invoiceno=str(row["invoiceno"]))
            if not url:
                self.last_debug = {"invoice_sim_url": self._txt(prev)[:300],
                                   "invoice": row["invoiceno"]}
                raise RuntimeError(f"发票 {row['invoiceno']} 未返回可绑定的 downloadUrl"
                                   f"（响应含 {len(self._sim_download_urls(prev))} 条直链，"
                                   f"均不含该发票号，走 UI 兜底）")
            if url.startswith("/"):
                url = HOST + url
            data = self.download(url)
            self._raise_if_session_payload(data)
            ext = Path(url.split("?")[0]).suffix.lower()
            if data[:4] == b"%PDF":
                ext = ".pdf"
            elif data[:2] == b"PK":
                ext = ".ofd" if ext not in (".ofd", ".zip") else ext
            else:
                raise RuntimeError(
                    f"发票 {row['invoiceno']} 内容校验失败（文件头 {data[:8].hex()}）")
            entries.append({"name": f"{row['invoiceno']}{ext}", "data": data})
        self.last_debug = {"invoice_sim_api": True, "count": len(entries)}
        return entries, None, len(rows)

    @staticmethod
    def _dblclick_row(page, row):
        """发票行双击：弹层 #dialogShow 会拦截 Playwright 可点性检查，
        优先用鼠标坐标双击；取不到坐标时才 force 双击。"""
        try:
            box = row.first.bounding_box()
        except Exception:
            box = None
        if box:
            page.mouse.dblclick(box["x"] + box["width"] / 2,
                                box["y"] + box["height"] / 2)
        else:
            row.first.dblclick(force=True)

    @staticmethod
    def _response_body_or_refetch(page, resp):
        """响应体被释放（No resource with given identifier）时按 URL 重取。"""
        try:
            return resp.body()
        except Exception:
            return page.context.request.get(resp.url).body()

    def _invoice_entries_sim(self, pid):
        """新版数电发票（2026-10 升级）：

        viewinvoice → sim_vatinvoice 发票查询表格 → 双击发票号 →
        eip 发票预览 iframe → 捕获 application/pdf（URL 含发票号）→ 保存。

        旧版 rim 查看器仍由 invoice_entries 的原分支处理，二者互不影响。
        """
        from .engine import GegSession
        page = self.page

        def _visible(text):
            return page.get_by_text(text, exact=True).filter(visible=True).count() > 0

        # viewinvoice 已在服务端打开 sim 表单；UI 点击让前端渲染发票查询弹层
        if not _visible("发票查询"):
            el = GegSession.visible_text_handle(page, "查看发票")
            if el is not None:
                GegSession.js_click(page, el, "查看发票")

        loc = page.locator('[data-code="invoiceno"] .link-cell-content')
        t0 = time.time()
        while time.time() - t0 < 25:
            if loc.count() > 0:
                break
            body = page.evaluate("() => (document.body.innerText || '')")
            if "未获取到有效发票" in body or "无发票" in body:
                return [], "无发票", 0
            if _visible("发票查询") and "暂无数据" in body:
                return [], "无发票", 0
            page.wait_for_timeout(500)

        invs = page.evaluate("""() => {
            const seen = new Set(); const out = [];
            for (const e of document.querySelectorAll('[data-code=invoiceno] .link-cell-content')) {
                const t = (e.innerText || '').trim();
                if (t && !seen.has(t)) { seen.add(t); out.push(t); }
            }
            return out;
        }""")
        if not invs:
            body = page.evaluate("() => (document.body.innerText || '')")
            if "未获取到有效发票" in body or "无发票" in body or "暂无数据" in body:
                return [], "无发票", 0
            raise RuntimeError("新版发票查询未返回发票行")

        entries = []
        for inv in invs:
            def _capture(wait_s: float):
                pdfs = []

                def on_resp(r):
                    try:
                        ct = (r.headers.get("content-type") or "").lower()
                        u = r.url.lower().split("?")[0]
                        # 只认真正的 PDF/OFD；preview.do 也含发票号但返回 JSON
                        if "application/pdf" in ct or u.endswith(".pdf") or u.endswith(".ofd"):
                            pdfs.append(r)
                    except Exception:
                        pass

                page.on("response", on_resp)
                try:
                    row = page.get_by_text(inv, exact=True).filter(visible=True)
                    if row.count() == 0:
                        return None
                    # 2026-10 实测：发票查询弹层 #dialogShow 会让 Playwright 的
                    # 可点性检查判定"被拦截"（实际坐标点击能命中），改用鼠标坐标双击。
                    self._dblclick_row(page, row)
                    t1 = time.time()
                    while time.time() - t1 < wait_s and not pdfs:
                        page.wait_for_timeout(500)
                    if pdfs:
                        cand = [r for r in pdfs if inv in r.url] or pdfs
                        resp = cand[-1]
                        try:
                            return self._response_body_or_refetch(page, resp), resp.url
                        except Exception:
                            # 重取也失败：继续走 PDFViewerApplication 兜底
                            pass
                    # 兜底：预览已缓存时不一定有网络响应，从 PDF.js 取文件 URL
                    for fr in page.frames:
                        try:
                            u = fr.evaluate(
                                "() => (window.PDFViewerApplication "
                                "&& PDFViewerApplication.url) || ''")
                        except Exception:
                            continue
                        if isinstance(u, str) and u.lower().split("?")[0].endswith(
                                (".pdf", ".ofd")):
                            try:
                                data = page.context.request.get(u).body()
                                return data, u
                            except Exception:
                                pass
                    return None
                finally:
                    page.remove_listener("response", on_resp)

            got = None
            for attempt in range(2):
                got = _capture(30 if attempt == 0 else 45)
                if got:
                    break
                page.keyboard.press("Escape")
                page.wait_for_timeout(1000)
                if not _visible("发票查询"):
                    el = GegSession.visible_text_handle(page, "查看发票")
                    if el is not None:
                        GegSession.js_click(page, el, "查看发票")
                        page.wait_for_timeout(1800)
            if not got:
                # 无下载入口只能预览的数电发票（批次17 80151）：预览界面截图佐证。
                # 关键：截图必须在**预览弹层打开时**拍（此前拍到的只是发票查询网格）；
                # 这里重新双击发票行，等 eip 预览 iframe 渲染后再整页截图。
                shot = None
                try:
                    row = page.get_by_text(inv, exact=True).filter(visible=True)
                    if row.count() == 0:
                        el = GegSession.visible_text_handle(page, "查看发票")
                        if el is not None:
                            GegSession.js_click(page, el, "查看发票")
                            page.wait_for_timeout(2000)
                        row = page.get_by_text(inv, exact=True).filter(visible=True)
                    if row.count():
                        self._dblclick_row(page, row)
                        # 等预览 iframe 出现并渲染（发票图/PDF 首屏 3~6s）
                        for _ in range(8):
                            page.wait_for_timeout(1000)
                            if page.frames and any(
                                    "fcs/view/preview" in (fr.url or "")
                                    for fr in page.frames):
                                page.wait_for_timeout(2500)   # 再等首屏绘制
                                break
                        shot = page.screenshot()
                except Exception as e:
                    self.last_debug = {"invoice_sim_shot_err": f"{type(e).__name__}: {e}"}
                if shot is None:
                    try:
                        shot = page.screenshot()      # 退而求其次：至少含票号/金额
                    except Exception:
                        shot = None
                if shot:
                    entries.append({"name": f"{inv}-preview.png", "data": shot,
                                    "preview_shot": True})
                # 关预览，保留发票查询网格；若一并关闭则重新打开
                page.keyboard.press("Escape")
                page.wait_for_timeout(800)
                if not _visible("发票查询"):
                    el = GegSession.visible_text_handle(page, "查看发票")
                    if el is not None:
                        GegSession.js_click(page, el, "查看发票")
                        page.wait_for_timeout(1800)
                continue
            data, url = got
            self._raise_if_session_payload(data)

            ext = Path(url.split("?")[0]).suffix.lower()
            if ext not in (".pdf", ".ofd"):
                ext = ".pdf" if data[:4] == b"%PDF" else ".ofd"
            if data[:4] != b"%PDF" and data[:2] != b"PK":
                raise RuntimeError(
                    f"发票 {inv} 内容校验失败（文件头 {data[:8].hex()}）")
            entries.append({"name": f"{inv}{ext}", "data": data})

            # 关预览，保留发票查询网格；若一并关闭则重新打开
            page.keyboard.press("Escape")
            page.wait_for_timeout(800)
            if not _visible("发票查询"):
                el = GegSession.visible_text_handle(page, "查看发票")
                if el is not None:
                    GegSession.js_click(page, el, "查看发票")
                    page.wait_for_timeout(1800)

        page.keyboard.press("Escape")
        page.wait_for_timeout(500)
        self.last_debug = {"invoice_sim": True, "count": len(invs)}
        return entries, None, len(invs)

    # ================= R1-R3：回单（页签类，需挂载）=================
    def receipt_urls(self):
        """showelecreceipt → 挂载 printpreview → loadData → print.do URL 列表。

        返回 (urls, toast)：无回单时 urls=[]、toast=提示文本。
        """
        if not self._card_pid:
            raise RuntimeError("先 open_card")
        # 2026-10 升级后 args 形态变更：["showelecreceipt",""] → ["showelecreceipt","showelecreceipt"]
        # （旧形态返回纯样板，实测踩坑）
        resp = self._fetch_with_retry(
            "gl_voucher", "showelecreceipt", self._card_pid,
            [{"key": "tbsave", "methodName": "itemClick",
              "args": ["showelecreceipt", "showelecreceipt"], "postData": [{}, []]}],
            probe=lambda r: self._showform_pid(r) or self._toast(r))
        toast = self._toast(resp)
        pid = self._showform_pid(resp)
        if not pid:
            return [], (toast or "回单查看器未打开")
        self.mount(pid, with_layout=False)          # [2810] 简化挂载
        resp2 = self._call("bos_printpreview", "loadData", pid, params=LOAD_PARAMS)
        urls = []

        def walk(o):
            if isinstance(o, dict):
                v = o.get("v")
                if isinstance(v, str) and "print.do" in v:
                    urls.append(v)
                for x in o.values():
                    walk(x)
            elif isinstance(o, list):
                for x in o:
                    walk(x)

        walk(resp2)
        if not urls:
            self.last_debug = {"printpreview": self._txt(resp2)[:300]}
        return urls, None

    # ================= S0-S1：关联信息（铁律3：仅一次）=================
    def relation_groups(self):
        """selectTab(relationtab)【每卡片仅一次】→ vchralt loadData → 源单分组。

        返回 [{gkey, suffix, type, rows:[{billno, row}]}]；vchr_pid 缓存复用。
        失败时返回 [] 并设置 last_relation_error——调用方必须区分"真无源单"与"打开失败"。
        """
        if not self._card_pid:
            raise RuntimeError("先 open_card")
        self.last_relation_error = None
        if not self._vchr_pid:
            # 铁律3：selectTab 一次性，禁止重试（重试只会拿到样板/毒化）
            resp = self._call(
                "gl_voucher", "selectTab", self._card_pid,
                params=[{"key": "itemtabap", "methodName": "selectTab",
                         "args": ["relationtab"], "postData": [{}, []]}])
            pid = self._showform_pid(resp)
            if not pid:
                self.last_debug = {"selectTab": self._txt(resp)[:300]}
                self.last_relation_error = (
                    "selectTab 未返回 showForm（卡片可能已在关联信息状态）: "
                    + self._txt(resp)[:200])
                return []
            self._vchr_pid = pid
        # 铁律2：loadData 只发一次，不重试
        resp2 = self._call("gl_vchralt_form", "loadData", self._vchr_pid,
                           params=LOAD_PARAMS)
        groups = []
        last_type = {"v": ""}

        def walk(o):
            if isinstance(o, dict):
                if re.match(r"billtype\d*$", str(o.get("k", ""))) and o.get("text"):
                    last_type["v"] = str(o["text"])
                if isinstance(o.get("data"), dict) and "rows" in o["data"] \
                        and str(o.get("k", "")).startswith("entryentity"):
                    groups.append({"gkey": o["k"], "data": o["data"],
                                   "type": last_type["v"].replace("直接来源", "").strip()})
                for v in o.values():
                    walk(v)
            elif isinstance(o, list):
                for v in o:
                    walk(v)

        walk(resp2)
        out = []
        for g in groups:
            n = g["gkey"].replace("entryentity", "")
            di = g["data"].get("dataindex", {})
            bno_col = di.get(f"billno{n}")
            rows = []
            for ri, row in enumerate(g["data"]["rows"]):
                billno = row[bno_col] if bno_col is not None and bno_col < len(row) else None
                if billno:
                    rows.append({"billno": billno, "row": ri})
            if rows:
                out.append({"gkey": g["gkey"], "suffix": n,
                            "type": g.get("type", ""), "rows": rows})
        if not out and "errorTitle" in self._txt(resp2):
            self.last_relation_error = (
                "vchralt loadData 报错: " + self._txt(resp2)[:200])
        # 无 errorTitle 的空 entryentity = 该凭证确实没有上游单据（不是失败）
        return out

    # ================= S2：源单打开与附件 =================
    def source_files(self, group, row_idx):
        """hyperLinkClick → 挂载 → 源单 loadData → (files|None, info)。"""
        if not self._vchr_pid:
            raise RuntimeError("先 relation_groups")
        params = [{
            "key": group["gkey"], "methodName": "hyperLinkClick",
            "args": [f"billno{group['suffix']}", row_idx],
            "postData": [{group["gkey"]: {
                "fieldKey": "0", "row": row_idx, "selRows": [row_idx],
                "isClientNewRow": False, "clientNewRows": "", "selDatas": []}}, []]}]
        resp = self._call("gl_vchralt_form", "hyperLinkClick", self._vchr_pid, params=params)
        form_id, app_id, pid = self._showform_form(resp)
        if not (form_id and app_id and pid):
            return None, {"error": "hyperLinkClick 无新表单",
                          "snippet": self._txt(resp)[:250]}
        self.mount(pid, with_layout=False)            # [1812]；probe 未挂载也成功过，保守复刻
        resp2 = self._call(form_id, "loadData", pid, params=LOAD_PARAMS,
                           app_id=app_id)
        txt2 = self._txt(resp2)
        if "errorTitle" in txt2 or "IndexOutOfBounds" in txt2:
            # P0：源单 loadData 失败不能伪装成“无附件”
            self.last_debug = {"source_load": txt2[:300]}
            return None, {"formId": form_id, "appId": app_id, "pid": pid,
                          "node_count": 0, "no_url": [],
                          "error": "源单 loadData 报错", "snippet": txt2[:250]}
        files, node_count, no_url = self._file_list_audit(resp2)
        info = {"formId": form_id, "appId": app_id, "pid": pid,
                "node_count": node_count, "no_url": no_url,
                # 收票单（AVT）发票字段（invoiceno/originalgraphurl）在本响应里，
                # 保留原文供 source_invoice_entries 解析。
                "load_resp": resp2}
        return files, info

    @staticmethod
    def _cell_text(v) -> str:
        """从苍穹单元格值提取文本（字符串/数字/list/dict 兼容）。"""
        if v is None:
            return ""
        if isinstance(v, str):
            return v.strip()
        if isinstance(v, (int, float)):
            return str(v)
        if isinstance(v, list):
            for x in v:
                s = CosmicSession._cell_text(x)
                if s:
                    return s
        if isinstance(v, dict):
            for k in ("v", "value", "text", "name"):
                if k in v:
                    s = CosmicSession._cell_text(v[k])
                    if s:
                        return s
        return ""

    @staticmethod
    def source_invoice_entries(info):
        """收票单（AVT）发票：从源单 loadData 的 k/v 字段解析。

        字段：invoiceno（发票号）、originalgraphurl（数电发票文件路径）。
        返回 [{"invoiceno": str, "path": str}]（去重、保序）。
        """
        resp = (info or {}).get("load_resp")
        if not resp:
            return []
        found = []

        def add(kv):
            no = CosmicSession._cell_text(kv.get("invoiceno"))
            path = CosmicSession._cell_text(kv.get("originalgraphurl"))
            if no or path:
                found.append({"invoiceno": no, "path": path})

        def walk(o):
            if isinstance(o, list):
                kv = {}
                has_kv = False
                for item in o:
                    if isinstance(item, dict) and "k" in item and "v" in item:
                        kv[str(item["k"])] = item["v"]
                        has_kv = True
                if has_kv and ("invoiceno" in kv or "originalgraphurl" in kv):
                    add(kv)
                for v in o:
                    walk(v)
            elif isinstance(o, dict):
                if "invoiceno" in o or "originalgraphurl" in o:
                    add(o)
                for v in o.values():
                    walk(v)

        walk(resp)
        out, seen = [], set()
        for e in found:
            key = (e["invoiceno"], e["path"])
            if key in seen:
                continue
            seen.add(key)
            out.append(e)
        return out

    def approval_details(self, pid):
        """源单审批详情（dlkf_er_eimbursebill / temporaryrecord）。

        2026-10-19 实测：对公报销单(em)、总账付款申请单(fr) 均可用同一页签；
        返回结构化审批节点列表（app/approval.normalize）；失败/无数据返回 []。
        """
        try:
            self._call("dlkf_er_eimbursebill", "selectTab", pid,
                       params=[{"key": "tabap_approvede", "methodName": "selectTab",
                                "args": ["temporaryrecord"], "postData": [{}, []]}],
                       app_id="em")
            resp = self._call("dlkf_er_eimbursebill", "loadData", pid,
                              params=LOAD_PARAMS, app_id="em")
            if "errorTitle" in self._txt(resp):
                self.last_debug = {"approval": self._txt(resp)[:300]}
                return []
            from .approval import find_record_items, normalize
            items = find_record_items(resp)
            if not items:
                self.last_debug = {"approval": "approvalRecordItems 未找到"}
                return []
            return normalize(items)
        except SessionExpired:
            raise
        except Exception as e:
            self.last_debug = {"approval": f"{type(e).__name__}: {e}"}
            return []


    # ================= v2.1 混合模式：UI 触发 + 网络捕获 =================
    # 2026-10-19 实测（升级后）：页内 fetch 直接驱动 vchralt/rim 的 loadData 会
    # IndexOutOfBoundsException（服务端权限重查不认 fetch 打开的表单），
    # 而 UI 触发（前端自己发的请求）100% 成功 → 数据获取交给前端，我们只捕获+解析+批量下载。

    def capture(self, url_keyword, trigger, timeout=20):
        """通用捕获：注册一次性 response 监听 → 执行 trigger() → 等待目标响应文本。"""
        import time as _t
        box = []

        def on_resp(resp):
            try:
                if url_keyword in resp.url and "loadData" in resp.url:
                    box.append(resp.text())
            except Exception:
                pass

        self.page.on("response", on_resp)
        try:
            trigger()
            t0 = _t.time()
            while _t.time() - t0 < timeout and not box:
                self.page.wait_for_timeout(500)
            return box[-1] if box else None
        finally:
            try:
                self.page.remove_listener("response", on_resp)
            except Exception:
                pass

    def capture_card_info(self, open_trigger):
        """UI 开卡期间捕获卡片 loadData 响应 → 元数据（org/attachment 计数）。

        用法：capture_card_info(lambda: V.open_voucher_card(page, vn))
        对账基准来源（P0 防遗漏），不额外发请求。
        """
        box = []

        def on_resp(resp):
            try:
                if "gl_voucher" in resp.url and "loadData" in resp.url:
                    pd = resp.request.post_data or ""
                    if "_gl_voucher_" in pd:
                        box.append(resp.text())
            except Exception:
                pass

        self.page.on("response", on_resp)
        try:
            open_trigger()
        finally:
            try:
                self.page.remove_listener("response", on_resp)
            except Exception:
                pass
        if not box:
            self._card_info = {}
            return {}
        import json as _j
        try:
            self._card_info = self._parse_card_info(_j.loads(box[-1]))
        except Exception:
            self._card_info = {}
        return self._card_info

    def relation_groups_ui(self):
        """UI 点『关联信息』→ 捕获 vchralt loadData → 源单分组（v2.1 主路径）。"""
        from .engine import GegSession
        el = GegSession.visible_text_handle(self.page, "关联信息")
        if el is None:
            raise RuntimeError("卡片上未见『关联信息』页签（不在卡片？）")
        body = self.capture("gl_vchralt_form",
                            lambda: GegSession.js_click(self.page, el, "关联信息(UI)"))
        if not body:
            self.last_debug = {"relation_ui": "未捕获 vchralt loadData"}
            return []
        try:
            resp = json.loads(body)
        except Exception:
            self.last_debug = {"relation_ui": body[:200]}
            return []
        return self._parse_relation_resp(resp)

    def _parse_relation_resp(self, resp):
        groups = []
        last_type = {"v": ""}

        def walk(o):
            if isinstance(o, dict):
                if re.match(r"billtype\d*$", str(o.get("k", ""))) and o.get("text"):
                    last_type["v"] = str(o["text"])
                if isinstance(o.get("data"), dict) and "rows" in o["data"] \
                        and str(o.get("k", "")).startswith("entryentity"):
                    di = o["data"]["dataindex"]
                    n = str(o["k"]).replace("entryentity", "")
                    bno_col = di.get(f"billno{n}")
                    rows = []
                    for ri, row in enumerate(o["data"]["rows"]):
                        billno = row[bno_col] if bno_col is not None and bno_col < len(row) else None
                        if billno:
                            rows.append({"billno": billno, "row": ri})
                    if rows:
                        groups.append({"gkey": o["k"], "suffix": n,
                                       "type": last_type["v"].replace("直接来源", "").strip(),
                                       "rows": rows})
                for v in o.values():
                    walk(v)
            elif isinstance(o, list):
                for v in o:
                    walk(v)

        walk(resp)
        return groups

    def invoice_files_ui(self):
        """UI 点『查看发票』→ 捕获 rim loadData → 关闭查看器 → (files, toast, expected)。"""
        from .engine import GegSession
        el = GegSession.visible_text_handle(self.page, "查看发票")
        if el is None:
            return [], "卡片上未见『查看发票』", 0
        body = self.capture("rim_view_invoice",
                            lambda: GegSession.js_click(self.page, el, "查看发票(UI)"),
                            timeout=25)
        if not body:
            toast = self._read_page_toast()
            self._close_invoice_viewer_ui()
            return [], toast, 0
        try:
            resp = json.loads(body)
        except Exception:
            self._close_invoice_viewer_ui()
            return [], None, 0
        files = self._file_list(resp)
        expected = 0
        for a in self._actions(resp):
            p0 = a.get("p")
            if isinstance(p0, list):
                kv = {i.get("k"): str(i.get("text", "")) for i in p0 if isinstance(i, dict)}
                if "invoice_count" in kv:
                    try:
                        expected = int(kv.get("invoice_count", 0)) + int(kv.get("attach_count", 0))
                    except ValueError:
                        pass
                    break
        self._close_invoice_viewer_ui()
        return files, None, expected

    def receipt_urls_ui(self):
        """R 链 UI 触发版：下拉点『查看回单』→ 捕获 printpreview loadData → print.do URL。

        S 段页签切换后 fetch 版 showelecreceipt 会失效（实测），此版兜底。
        返回 (urls, toast)。
        """
        from .engine import GegSession
        arrow = self.page.evaluate("""() => {
            const btns = [...document.querySelectorAll('*')].filter(e => {
                if (e.children.length !== 0) return false;
                if (e.textContent.trim() !== '查看发票') return false;
                const r0 = e.getBoundingClientRect();
                return r0.width > 0 && r0.height > 0;
            });
            if (!btns.length) return null;
            const b = btns[0].getBoundingClientRect();
            const cands = [...document.querySelectorAll('*')].filter(e => {
                if (e.children.length !== 0) return false;
                const rc = e.getBoundingClientRect();
                return rc.width > 0 && rc.width < 40 && Math.abs(rc.y - b.y) < 15 &&
                       rc.x >= b.x + b.width - 5 && rc.x <= b.x + b.width + 45;
            });
            if (!cands.length) return null;
            const rc = cands[0].getBoundingClientRect();
            return {x: rc.x + rc.width/2, y: rc.y + rc.height/2};
        }""")
        if not arrow:
            return [], "卡片上未见回单下拉（不在卡片？）"
        # 打开菜单
        opened = False
        for _ in range(3):
            self.page.mouse.click(arrow["x"], arrow["y"])
            self.page.wait_for_timeout(1200)
            loc = GegSession.visible_text_handle(self.page, "查看回单")
            if loc is not None:
                opened = True
                break
        if not opened:
            return [], "回单菜单未出现"
        # 点查看回单 + 捕获 printpreview loadData
        box = []

        def on_resp(resp):
            try:
                if "printpreview" in resp.url and "loadData" in resp.url:
                    box.append(resp.text())
            except Exception:
                pass

        import time as _t
        self.page.on("response", on_resp)
        try:
            b = loc.bounding_box()
            self.page.mouse.click(b["x"] + b["width"]/2, b["y"] + b["height"]/2)
            t0 = _t.time()
            while _t.time() - t0 < 15 and not box:
                # 无回单时 toast 很快出现——提前退出省时
                self.page.wait_for_timeout(1500)
                if _t.time() - t0 > 4 and self._read_page_toast():
                    break
        finally:
            try:
                self.page.remove_listener("response", on_resp)
            except Exception:
                pass
        if not box:
            toast = self._read_page_toast()
            return [], (toast or "未捕获回单 printpreview（可能无回单）")
        urls = []

        def walk(o):
            if isinstance(o, dict):
                v = o.get("v")
                if isinstance(v, str) and "print.do" in v:
                    urls.append(v)
                for x in o.values():
                    walk(x)
            elif isinstance(o, list):
                for x in o:
                    walk(x)

        try:
            walk(json.loads(box[-1]))
        except Exception:
            pass
        return urls, None

    def _read_page_toast(self):
        try:
            txt = self.page.evaluate("() => document.body.innerText")
            for kw in ("未获取到有效发票信息", "没有关联的电子回单"):
                if kw in txt:
                    return kw
        except Exception:
            pass
        return None

    def _close_invoice_viewer_ui(self):
        """关闭发票查看器弹窗（右上角×，兜底 Escape）。"""
        from .engine import GegSession
        try:
            self.page.evaluate("""() => {
                const closes = [...document.querySelectorAll('*')].filter(e => {
                    const t = (e.textContent || '').trim();
                    return t === '×' && e.offsetWidth && e.getBoundingClientRect().y < 200;
                });
                if (closes.length) {
                    const el = closes[closes.length - 1];
                    const r = el.getBoundingClientRect();
                    el.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true,
                        view: window, clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0}));
                }
            }""")
            self.page.wait_for_timeout(1200)
            if GegSession.visible_text_handle(self.page, "图片模式"):
                self.page.keyboard.press("Escape")
                self.page.wait_for_timeout(1000)
        except Exception:
            pass

    def source_files_ui(self, billno):
        """UI 点源单号链接 → 捕获源单 loadData → 退出 → (files|None, info)。"""
        import time as _t
        target = self.page.evaluate("""(num) => {
            const cands = [...document.querySelectorAll('*')].filter(e =>
                e.children.length === 0 && e.textContent.trim() === num && e.offsetWidth);
            const inPanel = cands.filter(e => e.getBoundingClientRect().x > 1500);
            const pool = inPanel.length ? inPanel : cands;
            if (!pool.length) return null;
            const el = pool.reduce((a, b) =>
                a.getBoundingClientRect().y > b.getBoundingClientRect().y ? a : b);
            const r = el.getBoundingClientRect();
            return {x: r.x + r.width/2, y: r.y + r.height/2};
        }""", billno)
        if not target:
            return None, {"error": f"源单号 {billno} 不可见（关联面板未开？）"}

        box = []

        def on_resp(resp):
            try:
                u = resp.url
                if "loadData" in u and "vokeAction" in u and "gl_vchralt" not in u \
                        and "gl_voucher" not in u and "rim_view" not in u \
                        and "bos_card" not in u and "pc_main" not in u:
                    box.append((u, resp.text()))
            except Exception:
                pass

        self.page.on("response", on_resp)
        try:
            self.page.mouse.click(target["x"], target["y"])
            t0 = _t.time()
            while _t.time() - t0 < 25 and not box:
                self.page.wait_for_timeout(600)
        finally:
            try:
                self.page.remove_listener("response", on_resp)
            except Exception:
                pass
        if not box:
            return None, {"error": "未捕获源单 loadData"}
        url, body = max(box, key=lambda x: len(x[1]))
        try:
            resp = json.loads(body)
        except Exception:
            return None, {"error": f"源单响应非JSON: {url[:80]}"}
        txt = self._txt(resp)
        if "errorTitle" in txt or "IndexOutOfBounds" in txt:
            self._exit_form_ui()
            return None, {"error": "源单 loadData 报错", "snippet": txt[:250]}
        files, node_count, no_url = self._file_list_audit(resp)
        m = re.search(r"[?&]f=([^&]+)", url)
        info = {"formId": (m.group(1) if m else "?"), "url": url[:120],
                "node_count": node_count, "no_url": no_url}
        self._exit_form_ui()
        return files, info

    def _exit_form_ui(self):
        """从源单表单回卡片（升级后源单以页签打开：优先点页签栏『凭证』页签，兜底『退出』）。"""
        from .engine import GegSession
        try:
            pos = self.page.evaluate("""() => {
                const cands = [...document.querySelectorAll('*')].filter(e => {
                    if (e.children.length !== 0) return false;
                    if (e.textContent.trim() !== '凭证') return false;
                    const r = e.getBoundingClientRect();
                    return r.width > 0 && r.y > 30 && r.y < 60;   // 页签栏区域
                });
                if (!cands.length) return null;
                const r = cands[cands.length - 1].getBoundingClientRect();
                return {x: r.x + r.width/2, y: r.y + r.height/2};
            }""")
            if pos:
                self.page.mouse.click(pos["x"], pos["y"])
                self.page.wait_for_timeout(2000)
                return
            el = GegSession.visible_text_handle(self.page, "退出")
            if el is not None:
                GegSession.js_click(self.page, el, "退出(UI)")
                self.page.wait_for_timeout(2000)
        except Exception:
            pass

    # ================= 文件清单解析（修三坑 + 对账统计）=================
    @staticmethod
    def _file_list(resp):
        """提取响应内全部附件条目 [{name, url}]（url 含 download.do）。"""
        files, _nodes, _no_url = CosmicSession._file_list_audit(resp)
        return files

    @staticmethod
    def _file_list_audit(resp):
        """对账版解析：返回 (files, node_count, no_url_nodes)。

        node_count = attachmentpanel 文件节点数（含 name 且带 attPkId/size/downloadUrl
        之一的 dict）；files = 其中含 download.do 直链的。node_count > len(files)
        说明存在"有文件节点但无下载直链"的形态（外链/权限限制/懒加载）→ P0 预警，
        严禁直接判"无附件"。
        """
        out = []
        seen = set()
        nodes = []

        def walk(o):
            if isinstance(o, dict):
                # 坑4：downloadUrl 优先于 url（url 常为 preview.do 预览链接）
                url = o.get("downloadUrl") or o.get("url")
                has_file_mark = ("attPkId" in o or "size" in o
                                 or "downloadUrl" in o) and                         ("name" in o or "fileName" in o)
                if has_file_mark:
                    nodes.append({"name": o.get("name") or o.get("fileName"),
                                  "url": url if isinstance(url, str) else None})
                if isinstance(url, str) and "download.do" in url and url not in seen:
                    seen.add(url)
                    name = (o.get("fileName") or o.get("name")
                            or unquote(url.split("?")[0].rsplit("/", 1)[-1]))
                    out.append({"name": name, "url": url})
                for v in o.values():
                    walk(v)
            elif isinstance(o, list):
                for v in o:
                    walk(v)

        walk(resp)
        no_url = [n for n in nodes if not n["url"]]
        return out, len(nodes), no_url

    # ================= 下载 =================
    @staticmethod
    def _raise_if_session_payload(data: bytes):
        head = (data or b"")[:4096]
        if any(m in head for m in SESSION_EXPIRED_BYTES):
            raise SessionExpired("下载响应为会话超时提示，需重新登录")

    @staticmethod
    def _dl_fail_text(err, idle_s, total_s):
        """把 JS 侧 DOWNLOAD_ABORT 转成可读结论（日志/备注直接可懂）。"""
        txt = str(err)
        if "DOWNLOAD_ABORT:STALL" in txt:
            return f"页内下载停滞：连续 {idle_s}s 无数据，已中止（疑 VPN/服务端卡死）"
        if "DOWNLOAD_ABORT:TIMEOUT" in txt:
            return f"页内下载超时：总时长超过 {total_s}s，已中止"
        return f"页内下载失败: {txt[:180]}"

    def download(self, url, idle_s=None, total_s=None) -> bytes:
        idle_s = int(idle_s or DL_IDLE_S)
        total_s = int(total_s or DL_TOTAL_S)
        try:
            b64 = self.page.evaluate(
                JS_FETCH_B64, [url, idle_s * 1000, total_s * 1000])
        except Exception as e:
            raise RuntimeError(self._dl_fail_text(e, idle_s, total_s)) from e
        data = base64.b64decode(b64)
        self._raise_if_session_payload(data)
        return data

    def download_batch(self, urls, chunk=3, idle_s=None, total_s=None) -> list:
        """页内并行下载（chunk 路），返回 bytes 列表（与 urls 严格对齐）。"""
        idle_s = int(idle_s or DL_IDLE_S)
        total_s = int(total_s or DL_TOTAL_S)
        out = []
        for i in range(0, len(urls), chunk):
            part = urls[i:i + chunk]
            try:
                b64s = self.page.evaluate(
                    JS_FETCH_B64_BATCH, [part, idle_s * 1000, total_s * 1000])
            except Exception as e:
                raise RuntimeError(self._dl_fail_text(e, idle_s, total_s)) from e
            out.extend(base64.b64decode(b) for b in b64s)
        if len(out) != len(urls):
            raise RuntimeError(f"批量下载结果数不匹配: {len(out)} != {len(urls)}")
        for data in out:
            self._raise_if_session_payload(data)
        return out

    def ping(self) -> bool:
        """轻量保活：GET 主控台（共享登录 Cookie，不触发业务动作）。

        200 但返回登录页（会话已死、网关回跳）也算失败——否则保活日志
        会误导排障（2026-10-24 评审 P2-6）。
        """
        try:
            r = self.page.request.get(BASE.replace("/form/", "/"), timeout=15000)
            if not r.ok:
                return False
            if "login" in (r.url or "").lower():
                return False       # 被重定向回登录页 = 会话已死
            try:
                body = r.text()[:4096]
            except Exception:
                return True          # 读不到体（如二进制跳转），按状态码口径放行
            return not _session_expired_text(body)
        except Exception:
            return False

    # ---- 后台下载池（requests + 浏览器 Cookie；用于源单下载与 loadData 重叠）----
    def refresh_download_pool(self):
        """刷新下载池 Cookie（每个凭证调用一次，主线程）。"""
        self._dl_cookies = {c["name"]: c["value"] for c in self.page.context.cookies()}
        try:
            self._dl_ua = self.page.evaluate("() => navigator.userAgent")
        except Exception:
            self._dl_ua = ""

    def start_download_pool(self, workers=3):
        if self._dl_pool is not None:
            return
        from concurrent.futures import ThreadPoolExecutor
        import requests
        requests.packages.urllib3.disable_warnings()
        self.refresh_download_pool()
        self._dl_pool = ThreadPoolExecutor(max_workers=workers)

    def download_submit(self, url):
        """提交后台下载，返回 Future[bytes]；失败由调用方回退页内下载。"""
        if self._dl_pool is None:
            self.start_download_pool()
        return self._dl_pool.submit(self._download_requests, url)

    def _download_requests(self, url):
        import requests
        r = requests.get(url, cookies=self._dl_cookies,
                         headers={"User-Agent": self._dl_ua},
                         verify=False, timeout=180)
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code}")
        self._raise_if_session_payload(r.content)
        return r.content

    def close_download_pool(self):
        if self._dl_pool is not None:
            try:
                self._dl_pool.shutdown(wait=True)
            finally:
                self._dl_pool = None


# ================= 兼容层（v1 引用点保留）=================
class CosmicApiClient(CosmicSession):
    """v1 别名（task.py 旧引用兼容）。v1 的 search_and_open/source_groups 语义已并入 v2。"""
    pass
