# -*- coding: utf-8 -*-
"""人工复核：把待核查凭证开成同一浏览器的多个标签页（批次15 需求 4）。

用法（CLI）:
  python -m app.cli review output/20261110_批次15
  python -m app.cli review output/20261110_批次15 --status 部分下载
  python -m app.cli review output/批次目录 --voucher <凭证号1>,<凭证号2>
  python -m app.cli review 清单.xlsx --company 某公司 --max 5

机制（方案 B，2026-11-10 实测定稿）：苍穹 SPA 开卡**不改地址栏**（URL 始终
pc_main_console），无法用「复制卡片 URL」多开；因此每张凭证开一个新标签页，
各自完成 打开凭证列表 → 组织范围 → 日期预设 → 搜索 → 开卡。各标签页共享
同一登录会话（同 Cookie），服务端按会话允许多表单并存（真实用户多标签页
同理），打开**不同**卡片不会触发 activate。

全部打开后有头浏览器保持不关，复核人员在终端按回车（或超时/直接关窗口）
后收尾。组织范围/包含下级优先读批次目录的 任务模板.xlsx（Sheet1）。
"""
import datetime
import re
import time
from pathlib import Path

from . import voucher as V
from .config import DEFAULT_ORG

STATUS_SHEET = "凭证状态"


def pick_vouchers(list_xlsx, status_kw="", vouchers=None, company_kw="",
                  max_n=10, log=print):
    """从 输出产物清单.xlsx 选出待复核凭证（去重、保序）。"""
    import pandas as pd
    df = pd.read_excel(list_xlsx, sheet_name=STATUS_SHEET, dtype=str).fillna("")
    if "凭证号" not in df.columns or "下载状态" not in df.columns:
        raise ValueError(f"{list_xlsx} 缺少 凭证号/下载状态 列（应指向输出产物清单）")
    want = set(vouchers or [])
    out, seen = [], set()
    for _, r in df.iterrows():
        vn = str(r.get("凭证号", "")).strip()
        if not vn or vn in seen:
            continue
        if want:
            if vn not in want:
                continue
        else:
            if status_kw and status_kw not in str(r.get("下载状态", "")):
                continue
            if company_kw and company_kw not in str(r.get("公司", "")):
                continue
        seen.add(vn)
        out.append({"voucher": vn, "company": str(r.get("公司", "")),
                    "test": str(r.get("所属科目和审计程序", "")),
                    "status": str(r.get("下载状态", "")),
                    "note": str(r.get("备注", ""))[:120],
                    "date": str(r.get("凭证日期", ""))})
        if len(out) >= max_n:
            break
    missing = want - seen if want else set()
    if missing:
        log(f"⚠ 清单中未找到: {', '.join(sorted(missing))}")
    return out


def _year_of(vn: str) -> int:
    m = re.match(r"^\d{2}(\d{4})", vn or "")
    y = int(m.group(1)) if m else 0
    return y if 2000 < y < 2100 else 0


def _read_batch_org(batch_dir: Path):
    """批次副本 任务模板.xlsx → (org_scope 列表, include_children)。"""
    try:
        from .template import parse_task
        cands = sorted(batch_dir.glob("任务模板*.xlsx"))
        if not cands:
            return None, None
        params, _items = parse_task(cands[0])
        return list(params.org_scope), bool(params.include_children)
    except Exception:
        return None, None


def _open_card_in_new_tab(s, console_url, rec, org, inc, log):
    """新标签页独立完成 列表 → 组织 → 搜索 → 开卡；返回 (标签页, 凭证号)。"""
    vn = rec["voucher"]
    year = _year_of(vn) or datetime.date.today().year
    preset = "今年" if year == datetime.date.today().year else "去年"
    tab = s.ctx.new_page()
    tab.goto(console_url, wait_until="domcontentloaded", timeout=90000)
    _fill_list_to_card(tab, rec, org, inc, preset, log)
    return tab, vn


def _fill_list_to_card(tab, rec, org, inc, preset, log):
    """在已导航到主控台的标签页上完成 列表 → 组织 → 日期 → 搜索 → 开卡。

    波次流水（_open_cards_pipelined）与单张（_open_card_in_new_tab/重试）共用。
    """
    vn = rec["voucher"]
    V.open_voucher_list(tab)
    org_ok = False
    for attempt in range(2):
        try:
            V.set_org_scope(tab, org, include_children=inc)
            org_ok = True
            break
        except Exception as e:
            log(f"  · {vn} 组织范围第 {attempt+1} 次失败（{e}），重试…")
            try:
                tab.keyboard.press("Escape")
            except Exception:
                pass
            tab.wait_for_timeout(2000)
    if not org_ok:
        log(f"  · {vn} 组织范围设置失败，按默认范围继续")
    try:
        V.set_date_preset(tab, preset)
    except Exception as e:
        log(f"  · {vn} 日期预设 {preset} 失败（继续搜索）: {e}")
    tab.wait_for_timeout(1500)
    if not V.search_voucher(tab, vn):
        raise RuntimeError("搜索未生效")
    tab.wait_for_timeout(3500)
    if not V.result_voucher_rows(tab, vn):
        raise RuntimeError("搜索无结果（核对组织范围/日期）")
    if not V.open_voucher_card(tab, vn):
        raise RuntimeError("开卡失败")
    tab.wait_for_timeout(1000)
    if not tab.get_by_text("记账凭证", exact=False).count():
        raise RuntimeError("卡片未渲染")


def _open_cards_pipelined(s, console_url, recs, org, inc, par, log):
    """波次流水开卡：单张约 40s 里九成是等待（工作台出现/列表加载/搜索回显），
    而等待天然可重叠——同一波先全部导航（wait_until=commit 即返回，页面后台
    继续加载），再逐张推进同一阶段：tab1 等工作台时，其余 tab 的页面已在并行
    加载，后续各阶段的等待互相吸收。par=1 时退化为顺序单张。

    返回 (opened_recs, failed=[(vn, err)])；失败的凭证在末尾逐张重试一次。
    """
    par = max(1, min(int(par or 1), 10))
    opened, failed = [], []
    t0 = time.time()
    for ws in range(0, len(recs), par):
        wave = recs[ws:ws + par]
        log(f"· 波次 {ws // par + 1}/{(len(recs) + par - 1) // par}（并发 {len(wave)}）: "
            + "、".join(r["voucher"] for r in wave))
        tabs = []
        for rec in wave:
            try:
                tab = s.ctx.new_page()
                tab.goto(console_url, wait_until="commit", timeout=90000)
                tabs.append([rec, tab])
            except Exception as e:
                failed.append((rec["voucher"], f"goto: {type(e).__name__}: {e}"))
                log(f"  ✗ {rec['voucher']} 导航失败: {e}")
        for rec, tab in list(tabs):
            try:
                V.open_voucher_list(tab)
            except Exception as e:
                failed.append((rec["voucher"], f"打开凭证列表: {e}"))
                log(f"  ✗ {rec['voucher']} 打开凭证列表失败: {e}")
                _safe_close(tab)
                tabs.remove([rec, tab])
        for rec, tab in list(tabs):
            year = _year_of(rec["voucher"]) or datetime.date.today().year
            preset = "今年" if year == datetime.date.today().year else "去年"
            try:
                _fill_list_to_card(tab, rec, org, inc, preset, log)
                opened.append(rec)
                log(f"  ✓ 标签页已开 {rec['voucher']}")
            except Exception as e:
                failed.append((rec["voucher"], f"{type(e).__name__}: {e}"))
                log(f"  ✗ {rec['voucher']}: {e}")
                _safe_close(tab)
                tabs.remove([rec, tab])
    # 末尾把失败凭证逐张重试一次（换新标签页，规避波次内互相干扰）
    retry = [(vn, err) for vn, err in failed]
    for vn, err in retry:
        rec = next((r for r in recs if r["voucher"] == vn), None)
        if rec is None:
            continue
        log(f"  · {vn} 重试（首次: {err[:80]}）…")
        try:
            tab, _ = _open_card_in_new_tab(s, console_url, rec, org, inc, log)
            opened.append(rec)
            failed.remove((vn, err))
            log(f"  ✓ {vn} 重试成功")
        except Exception as e2:
            failed[failed.index((vn, err))] = (vn, f"{type(e2).__name__}: {e2}")
            log(f"  ✗ {vn} 重试仍失败: {e2}")
    log(f"· 流水完成: {len(opened)}/{len(recs)}，耗时 {time.time()-t0:.0f}s"
        + (f"（并发 {par}）" if par > 1 else "（顺序）"))
    return opened, failed


def _safe_close(tab):
    try:
        tab.close()
    except Exception:
        pass


def _pick_free_port() -> int:
    import socket
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
    s.close()
    return port


def _open_cards_cdp(port, console_url, recs, org, inc, par, log,
                    stagger_s: float = 8.0, gap_s: float = 20.0):
    """真并发开标签页：主连接之外，每个 worker 线程经 CDP 独立连接同一浏览器，
    各自新建标签页完整跑 列表→组织→日期→搜索→开卡。

    Playwright 同步 API 单线程驱动是其自身的限制，不是浏览器的——多个
    connect_over_cdp 客户端可同时驱动同一 Chromium 的不同标签页（2026-11-10
    波次流水实测只重叠了导航段，组织选择器/开卡的固定等待仍串行 57.6s/张）。

    节流（v4 实测教训：第二波 5 张同时 goto 全超时）：
    - stagger_s：波内错峰启动，避免同一瞬间 5 份主控台页面打满 VPN/服务端；
    - gap_s：波间冷却，让服务端会话队列消化已开的卡片。
    金蝶服务端对同一会话的请求吞吐有限，并发收益约 2 倍（28s/张 vs 57.6s/张），
    不是线性加速。失败凭证由调用方逐张重试；CDP 通道异常上抛回退波次流水。
    """
    from concurrent.futures import ThreadPoolExecutor

    def worker(idx, rec, delay):
        time.sleep(delay)
        vn = rec["voucher"]
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as p:
                browser = p.chromium.connect_over_cdp(
                    f"http://127.0.0.1:{port}", timeout=30000)
                ctx = browser.contexts[0]
                tab = ctx.new_page()
                tab.goto(console_url, wait_until="domcontentloaded", timeout=90000)
                _fill_list_to_card(tab, rec, org, inc,
                                   "今年" if (_year_of(vn) or datetime.date.today().year)
                                   == datetime.date.today().year else "去年", log)
                return idx, rec, None
        except Exception as e:
            return idx, rec, f"{type(e).__name__}: {e}"

    results = [None] * len(recs)
    t0 = time.time()
    for b in range(0, len(recs), par):
        batch = list(enumerate(recs[b:b + par], b))
        if b and gap_s:
            log(f"· 波间冷却 {gap_s}s…")
            time.sleep(gap_s)
        log(f"· CDP 波次（并发 {len(batch)}，波内错峰 {stagger_s}s）: "
            + "、".join(r["voucher"] for _i, r in batch))
        with ThreadPoolExecutor(max_workers=len(batch)) as ex:
            futs = [ex.submit(worker, i, rec, j * stagger_s)
                    for j, (i, rec) in enumerate(batch)]
            for fut in futs:
                idx, rec, err = fut.result()
                results[idx] = (rec, err)
                tag = "✓ 标签页已开" if err is None else "✗"
                log(f"  {tag} {rec['voucher']}" + (f": {err}" if err else ""))
    opened = [rec for rec, err in results if err is None]
    failed = [(rec["voucher"], err) for rec, err in results if err is not None]
    log(f"· CDP 并发完成: {len(opened)}/{len(recs)}，耗时 {time.time()-t0:.0f}s"
        f"（并发 {par}，错峰 {stagger_s}s）")
    return opened, failed


def _page_error_text(p, age_s: float = 999.0) -> str:
    """页面是否为不可用状态（错误页/会话过期页）——返回命中的文案，否则空。

    age_s = 该页出现至今的秒数（由看门狗维护）：归档窗口正常加载也要几秒，
    「内容为空」只在超过 20s 仍空时才算死页，避免误关刚开的窗口。
    """
    try:
        url = p.url or ""
    except Exception:
        url = ""
    if url.startswith("chrome-error://"):
        return "浏览器错误页（网络中断/ERR_*；自动化 Chromium 本地化缺失时显示为方框字）"
    marks = ("当前入参已过期", "error_403", "长时间未操作", "refleshrootpage")
    try:
        body = p.evaluate("() => (document.body.innerText||'').slice(0,600)")
    except Exception:
        return ""
    for m in marks:
        if m in (body or ""):
            return m
    if "formId=eafc" in url and age_s > 20:
        if "批量调阅" not in (body or "") and len((body or "").strip()) < 20:
            return "归档窗口内容为空（加载失败）"
    return ""


def _start_watchdog(s, log, interval=5.0):
    """复核期间巡检所有标签页：
    - 错误页（入参过期/403/会话过期）自动关闭并提示——用户点「查看归档影像」
      在非当前激活凭证的标签页会开到这种页（2026-11-10 反馈「无法返回的乱码报错」，
      高 DPI 下该页还常渲染成方框字）；
    - 卡片标签页上的会话超时弹层自动关闭。
    """
    import threading
    stop = threading.Event()
    born: dict = {}          # page id → 首次见到的时间（判「加载失败」用）

    def sweep():
        import time as _t
        while not stop.wait(interval):
            try:
                pages = list(s.ctx.pages)
            except Exception:
                return
            now = _t.time()
            for p in pages[1:]:          # 0=主控台页，保留
                pid = id(p)
                if pid not in born:
                    born[pid] = now
                err = _page_error_text(p, now - born[pid])
                if err:
                    log(f"  ⚠ 巡检：关闭不可用页面（{err}）{p.url[:100]}")
                    born.pop(pid, None)
                    try:
                        p.close()
                    except Exception:
                        pass
                    continue
                try:
                    if V.dismiss_session_modal(p, wait_ms=0):
                        log("  · 巡检：已关闭一个会话超时提示")
                except Exception:
                    pass

    th = threading.Thread(target=sweep, daemon=True)
    th.start()
    return stop


def run_review_tabs(target, status_kw="部分下载", vouchers=None, company_kw="",
                    max_n=10, org=None, include_children=None, hold_s=3600,
                    headless=False, par=4, par_mode="wave", log=print):
    from .engine import GegSession

    target = Path(target)
    if target.is_dir():
        batch = target
        list_xlsx = target / "输出产物清单.xlsx"
    else:
        list_xlsx = target
        batch = target.parent
    if not list_xlsx.exists():
        raise FileNotFoundError(f"找不到输出产物清单: {list_xlsx}")
    recs = pick_vouchers(list_xlsx, status_kw=status_kw, vouchers=vouchers,
                         company_kw=company_kw, max_n=max_n, log=log)
    if not recs:
        log("没有匹配的凭证（调整 --status/--voucher/--company）")
        return []
    log(f"待复核 {len(recs)} 张: " + "、".join(r['voucher'] for r in recs))
    for r in recs:
        note = f" | {r['note']}" if r["note"] else ""
        log(f"  {r['voucher']} [{r['status']}] {r['company']}/{r['test']}{note}")

    orgs, inc = _read_batch_org(batch)
    orgs = orgs or ([org] if org else ([DEFAULT_ORG] if DEFAULT_ORG else []))
    if not orgs:
        raise SystemExit("未配置默认组织范围：请在 本地配置.ini [template] default_org "
                         "设置，或设置环境变量 KINGDEE_DEFAULT_ORG，或在任务模板 Sheet1 填组织范围")
    inc = bool(include_children) if include_children is not None else (
        inc if inc is not None else True)
    main_org = orgs[0]
    if par <= 1:
        est = "约 30~60s/张（顺序）"
    elif par_mode == "cdp":
        est = f"CDP 并发（--par {par}，实验：DevTools 多连接间歇超时，失败自动重试）"
    else:
        est = f"波次并发（--par {par}）：页面加载等待互相吸收，约 30~50s/张"
    log(f"组织范围: {'，'.join(orgs)}（包含下级: {'是' if inc else '否'}）；{est}")

    opened, failed = [], []
    cdp_port = (_pick_free_port() if (par > 1 and not headless
                                      and par_mode == "cdp") else None)
    # natural_viewport：不强制 1920×980，窗口最大化按系统 DPI 自然渲染
    # （强制视口在高 DPI 屏上布局/缩放异常，2026-11-10 用户反馈）
    with GegSession(headless=headless, natural_viewport=not headless,
                    extra_args=[f"--remote-debugging-port={cdp_port}"]
                    if cdp_port else None) as s:
        try:
            s.ctx.clear_cookies()
        except Exception:
            pass
        page = s.ensure_logged_in()
        console_url = page.url
        page.wait_for_timeout(1000)

        mode = "pipelined"
        if cdp_port:
            try:
                opened, failed = _open_cards_cdp(cdp_port, console_url, recs,
                                                 main_org, inc, par, log)
                mode = "cdp"
            except Exception as e:
                log(f"!! CDP 并发通道异常（{type(e).__name__}: {e}），回退波次流水")
                opened, failed = [], []
        if mode == "pipelined":
            try:
                opened, failed = _open_cards_pipelined(s, console_url, recs,
                                                       main_org, inc, par, log)
            except Exception as e:
                # 流水编排意外异常：退回逐张顺序模式，保证复核标签页总能开出
                log(f"!! 波次流水异常（{type(e).__name__}: {e}），退回逐张顺序模式")
                opened, failed = [], []
                for rec in recs:
                    try:
                        _open_card_in_new_tab(s, console_url, rec, main_org, inc, log)
                        opened.append(rec)
                        log(f"  ✓ 标签页已开 {rec['voucher']}")
                    except Exception as e2:
                        failed.append((rec["voucher"], f"{type(e2).__name__}: {e2}"))
                        log(f"  ✗ {rec['voucher']}: {e2}")
        elif failed:
            # CDP 并发的失败凭证：主连接逐张换新标签页重试一次
            for vn, err in list(failed):
                rec = next((r for r in recs if r["voucher"] == vn), None)
                if rec is None:
                    continue
                log(f"  · {vn} 重试（首次: {err[:80]}）…")
                try:
                    _open_card_in_new_tab(s, console_url, rec, main_org, inc, log)
                    opened.append(rec)
                    failed.remove((vn, err))
                    log(f"  ✓ {vn} 重试成功")
                except Exception as e2:
                    failed[failed.index((vn, err))] = (vn, f"{type(e2).__name__}: {e2}")
                    log(f"  ✗ {vn} 重试仍失败: {e2}")
        log(f"\n已开标签页 {len(opened)}/{len(recs)}"
            + (f"；失败 {len(failed)}: " + "、".join(v for v, _ in failed) if failed else ""))
        log("提示：归档影像请在**对应凭证自己的标签页**里点开；在别的凭证标签页打开"
            "会得到「入参已过期」错误页（巡检会自动关闭它）。")
        log("浏览器保持打开供人工复核；复核完成后回到终端按回车关闭（或直接关窗口）")
        stop = _start_watchdog(s, log)
        try:
            try:
                input("")
            except EOFError:
                log(f"（无终端输入，{hold_s}s 后自动关闭浏览器；可用 --hold 秒数调整）")
                time.sleep(min(hold_s, 3600))
        finally:
            stop.set()
    return [{"voucher": r["voucher"]} for r in opened]
