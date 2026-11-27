# -*- coding: utf-8 -*-
"""归档影像核对 / 补件（批次14 复核：70113 发票查看器打不开，归档里能看到发票）。

定位：**批次级、人工触发的兜底核对**，不改主下载链路。
- 逐凭证打开卡片 → 「查看发票 ▾ → 查看归档影像」→ 读取「批量调阅」附件树；
- 与已落盘产物比对：发票号、附件名（名称口径不同，做归一化包含匹配）；
- `--download-missing` 时点击缺失节点，抓 `preview.do?path=...`，改走
  `attachment/download.do?path=...` 下载（实测发票 PDF 可取）；
- 补件**不写进凭证目录**（避免被合同检查 rglob 捡到造成产物污染），统一落在
  `<批次>/_归档影像补件/`，文件名带凭证号前缀，人工确认后再决定是否归档。

用法:
  python -m app.cli archive-check output/20261103_批次14 \
      [--voucher <凭证号>] [--download-missing] [--dry-run]
"""
import json
import re
import time
from datetime import datetime
from pathlib import Path
from .config import DEFAULT_ORG
from urllib.parse import parse_qs, quote, urlparse

from .config import BASE_HOST
from .task import _safe_name
from . import voucher as V

INVOICE_NODE = re.compile(r"^数电发票[^_]*_(\d{8,})$")
FILE_EXTS = (".pdf", ".ofd", ".xlsx", ".xls", ".docx", ".doc",
             ".jpg", ".jpeg", ".png", ".zip", ".txt")
BACKFILL_DIR = "_归档影像补件"
VN_DIR = re.compile(r"^\d{13,14}$")


def _norm(name: str) -> str:
    """附件名归一化：去序号/单据前缀/标点，便于跨口径包含匹配。"""
    s = Path(str(name)).stem
    s = re.sub(r"^[\d\-\s]+", "", s)
    s = re.sub(r"^(对公报销单|收入确认单|暂估应收单|暂估应付单|合同台账单|"
               r"财务应付单|付款申请单|银行回单)[-－]?", "", s)
    s = re.sub(r"^[\d.\-\s、]+", "", s)      # 单据前缀后的序号（"3.水保资料"）
    s = re.sub(r"[\s_（）()【】\[\]：:，,。.\-－]", "", s)
    return s.lower()


def _disk_state(vdir: Path):
    inv, others = set(), []
    for f in sorted(vdir.iterdir()):
        if not f.is_file():
            continue
        m = re.match(r"^发票NO\.(\d{8,})", f.name)
        if m:
            inv.add(m.group(1))
        else:
            others.append(f.name)
    return inv, others


def _match_missing(archive_files, disk_others):
    """归档文件名 vs 落盘文件名：归一化后双向包含即视为同一件。"""
    disk_norm = [(n, _norm(n)) for n in disk_others]
    missing = []
    for name in archive_files:
        n = _norm(name)
        if not n:
            continue
        hit = any(n in dn or dn in n for _raw, dn in disk_norm if dn)
        if not hit:
            missing.append(name)
    return missing


def _open_archive(page, vn: str):
    """UI 打开凭证卡片 → 查看归档影像 → 返回「批量调阅」页（失败 None）。"""
    if not V.search_voucher(page, vn):
        return None
    page.wait_for_timeout(3500)
    if not V.result_voucher_rows(page, vn):
        return None
    if not V.open_voucher_card(page, vn):
        return None
    page.wait_for_timeout(2500)

    geo = page.evaluate("""() => {
        const btn=[...document.querySelectorAll('*')].find(e =>
            !e.children.length && (e.textContent||'').trim()==='查看发票' && e.offsetParent);
        const item=btn ? btn.closest('.kd-cq-toolbar-item-dropdown') : null;
        const arrow=item ? (item.querySelector('span.kd-cq-btn-arrow') ||
                            item.querySelector('[class*="arrow"]')) : null;
        const b=e=>{const r=e.getBoundingClientRect();
            return {x:r.x,y:r.y,w:r.width,h:r.height,cx:r.x+r.width/2,cy:r.y+r.height/2};};
        return {arrow:arrow?b(arrow):null, item:item?b(item):null};
    }""")
    for name in ("arrow-hover", "arrow-click", "arrow-js", "item-js"):
        try:
            if name == "arrow-hover" and geo.get("arrow"):
                page.mouse.move(geo["arrow"]["cx"], geo["arrow"]["cy"])
            elif name == "arrow-click" and geo.get("arrow"):
                page.mouse.click(geo["arrow"]["cx"], geo["arrow"]["cy"])
            elif name == "arrow-js" and geo.get("arrow"):
                a = geo["arrow"]
                page.evaluate("""(a) => {
                    const el=document.querySelector('span.kd-cq-btn-arrow');
                    if(!el) return;
                    const opts={bubbles:true,cancelable:true,view:window,
                                clientX:a.cx, clientY:a.cy, button:0};
                    ['pointerover','pointerenter','mouseover','mousedown','mouseup','click']
                        .forEach(n => { const E=n.startsWith('pointer')?PointerEvent:MouseEvent;
                            el.dispatchEvent(new E(n, opts)); });
                }""", a)
            elif name == "item-js" and geo.get("item"):
                it = geo["item"]
                page.evaluate("""(it) => {
                    const el=document.querySelector('.kd-cq-toolbar-item-dropdown');
                    if(!el) return;
                    const opts={bubbles:true,cancelable:true,view:window,
                                clientX:it.x+it.w-8, clientY:it.cy, button:0};
                    ['pointerover','pointerenter','mouseover','mousedown','mouseup','click']
                        .forEach(n => { const E=n.startsWith('pointer')?PointerEvent:MouseEvent;
                            el.dispatchEvent(new E(n, opts)); });
                }""", it)
        except Exception:
            continue
        page.wait_for_timeout(1200)
        if page.get_by_text("查看归档影像", exact=True).count():
            break
    if not page.get_by_text("查看归档影像", exact=True).count():
        V.close_voucher_card(page, wait=1500)
        return None
    box = page.get_by_text("查看归档影像", exact=True).first.bounding_box()
    page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
    for _ in range(10):
        page.wait_for_timeout(2000)
        for p in page.context.pages:
            try:
                body = p.evaluate("() => (document.body.innerText||'').slice(0,2000)")
            except Exception:
                continue
            if "批量调阅" in body or "引出文档" in body:
                return p
    V.close_voucher_card(page, wait=1500)
    return None


def _tree_lines(popup):
    return popup.evaluate("""() => (document.body.innerText||'')
        .split('\\n').map(s => s.trim()).filter(Boolean)""")


def _classify(lines):
    invoices, files = [], []
    for t in lines:
        if t in ("批量调阅", "展开过滤", "引出文档", "打印", "关闭", "刷新",
                 "展开详情", "启用多选"):
            continue
        m = INVOICE_NODE.match(t)
        if m:
            invoices.append({"no": m.group(1), "label": t})
            continue
        if t.lower().endswith(FILE_EXTS):
            files.append({"name": t})
    return invoices, files


def _node_pos(popup, text):
    return popup.evaluate("""(needle) => {
        const els=[...document.querySelectorAll('*')].filter(e =>
            !e.children.length && (e.textContent||'').trim()===needle && e.offsetParent);
        if(!els.length) return null;
        const r=els[els.length-1].getBoundingClientRect();
        return {x:r.x+r.width/2, y:r.y+r.height/2};
    }""", text)


def _click_and_get_path(popup, text, seen_paths):
    pos = _node_pos(popup, text)
    if not pos:
        return None
    before = len(seen_paths)
    popup.mouse.click(pos["x"], pos["y"])
    for _ in range(6):
        popup.wait_for_timeout(1200)
        if len(seen_paths) > before:
            return seen_paths[-1]
    return None


def _download_path(page, path):
    url = f"{BASE_HOST}/ierp/attachment/download.do?path={quote(path, safe='/')}"
    from .apiclient import CosmicSession
    cs = CosmicSession(page)
    return cs.download(url)


def _iter_vouchers(batch: Path, only=None):
    out = []
    for p in sorted(batch.rglob("*")):
        if p.is_dir() and VN_DIR.match(p.name):
            if only and p.name not in only:
                continue
            out.append(p)
    return out


def run_archive_check(batch_dir, vouchers=None, download_missing=False,
                      dry_run=False, log=print):
    batch = Path(batch_dir).resolve()
    if not batch.is_dir():
        raise FileNotFoundError(f"批次目录不存在: {batch}")
    targets = _iter_vouchers(batch, vouchers)
    if not targets:
        log("!! 未找到凭证目录（13~14 位数字）")
        return {"vouchers": []}
    backfill = batch / BACKFILL_DIR
    log(f"归档影像核对: {len(targets)} 张凭证；补件目录 {backfill}"
        + ("（dry-run 不写文件）" if dry_run else ""))

    from .engine import GegSession
    results = []
    with GegSession(headless=True) as s:
        s.ctx.clear_cookies()
        page = s.ensure_logged_in()
        V.open_voucher_list(page)
        org_ok = False
        for attempt in range(3):
            try:
                if not DEFAULT_ORG:
                    raise SystemExit(
                        "未配置默认组织范围：请在 本地配置.ini [template] default_org "
                        "设置，或设置环境变量 KINGDEE_DEFAULT_ORG")
                V.set_org_scope(page, DEFAULT_ORG, include_children=True)
                org_ok = True
                break
            except Exception as e:
                log(f"  · 组织范围设置第 {attempt+1} 次失败（{e}），重试…")
                try:
                    page.keyboard.press("Escape")
                except Exception:
                    pass
                page.wait_for_timeout(1500)
        if not org_ok:
            log("!! 组织范围设置失败（组织选择器未关闭）——请关闭金蝶页面后重跑")
            return {"vouchers": [], "error": "org_scope_failed"}
        time.sleep(8)
        try:
            V.set_date_preset(page, "今年")
        except Exception:
            pass

        for idx, vdir in enumerate(targets, 1):
            vn = vdir.name
            rec = {"voucher": vn, "dir": vdir.as_posix(), "status": "no_entry",
                   "archive_invoices": [], "archive_files": [],
                   "missing_invoices": [], "missing_files": [], "downloaded": []}
            log(f"\n[{idx}/{len(targets)}] {vn}")
            popup = None
            try:
                popup = _open_archive(page, vn)
                if popup is None:
                    log("  · 无归档影像入口（跳过）")
                    continue
                lines = _tree_lines(popup)
                inv_nodes, file_nodes = _classify(lines)
                rec["status"] = "ok"
                rec["archive_invoices"] = [x["no"] for x in inv_nodes]
                rec["archive_files"] = [x["name"] for x in file_nodes]
                log(f"  · 归档树: 发票 {len(inv_nodes)}，附件 {len(file_nodes)}")

                disk_inv, disk_others = _disk_state(vdir)
                miss_inv = [x for x in inv_nodes if x["no"] not in disk_inv]
                miss_files = _match_missing([x["name"] for x in file_nodes], disk_others)
                rec["missing_invoices"] = [x["no"] for x in miss_inv]
                rec["missing_files"] = miss_files
                if miss_inv or miss_files:
                    log(f"  ! 缺口: 发票 {len(miss_inv)}、附件 {len(miss_files)}")
                    for x in miss_inv:
                        log(f"      发票 {x['no']}")
                    for n in miss_files:
                        log(f"      附件 {n}")
                else:
                    log("  ✓ 与落盘产物一致")

                if (miss_inv or miss_files) and download_missing:
                    seen = []
                    popup.on("request", lambda r: seen.append(r.url)
                             if "preview.do" in r.url else None)
                    todo = [(x["label"], f"发票NO.{x['no']}.pdf") for x in miss_inv]
                    todo += [(n, f"归档影像-{n}") for n in miss_files]
                    for node_text, out_name in todo:
                        path = _click_and_get_path(popup, node_text, seen)
                        if not path:
                            log(f"      !! 取不到下载路径: {node_text}")
                            continue
                        q = parse_qs(urlparse(path).query)
                        fpath = (q.get("path") or [""])[0]
                        if not fpath:
                            continue
                        try:
                            data = _download_path(page, fpath)
                        except Exception as e:
                            log(f"      !! 下载失败 {out_name}: {e}")
                            continue
                        if not data:
                            continue
                        rec["downloaded"].append(out_name)
                        if dry_run:
                            log(f"      [dry-run] 可补 {out_name}（{len(data)}B）")
                            continue
                        backfill.mkdir(parents=True, exist_ok=True)
                        fp = backfill / _safe_name(f"{vn} {out_name}")
                        fp.write_bytes(data)
                        log(f"      + 已补 {fp.name}（{len(data)}B）")
                rec["status"] = ("missing" if (miss_inv or miss_files) else "ok")
            except Exception as e:
                rec["status"] = "error"
                rec["error"] = f"{type(e).__name__}: {e}"
                log(f"  !! 异常: {rec['error']}")
            finally:
                if popup is not None:
                    try:
                        if popup.get_by_text("关闭", exact=True).count():
                            b = popup.get_by_text("关闭", exact=True).first.bounding_box()
                            popup.mouse.click(b["x"] + b["width"] / 2,
                                              b["y"] + b["height"] / 2)
                            popup.wait_for_timeout(1000)
                        else:
                            popup.close()
                    except Exception:
                        try:
                            popup.close()
                        except Exception:
                            pass
                try:
                    V.close_voucher_card(page, wait=1500)
                except Exception:
                    pass
                results.append(rec)

    report = {"batch": batch.name,
              "generated_at": datetime.now().isoformat(timespec="seconds"),
              "download_missing": bool(download_missing),
              "vouchers": results}
    if not dry_run:
        rp = batch / "归档影像核对.json"
        rp.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
        log(f"\n核对报告: {rp}")
    miss = [r for r in results if r["status"] == "missing"]
    err = [r for r in results if r["status"] == "error"]
    no_entry = [r for r in results if r["status"] == "no_entry"]
    log(f"汇总: 一致 {len(results)-len(miss)-len(err)-len(no_entry)}，"
        f"有缺口 {len(miss)}，无入口 {len(no_entry)}，异常 {len(err)}")
    return report
