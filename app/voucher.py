# -*- coding: utf-8 -*-
"""凭证查询与附件下载的 UI 自动化流程（全部步骤已在真实系统验证）。

苍穹 UI 自动化约定：
- 优先 page.mouse 真实坐标点击；苍穹部分控件不响应 Playwright 原生 locator 点击。
- 文本元素用 JS 派发完整鼠标事件序列（GegSession.js_click）。
- 一切"打开弹层"的动作都要用弹层特征文本做出现等待 + 重试。
"""
import re
import time

from .engine import GegSession


def _wait_text(page, text: str, exact: bool = True, timeout: float = 20) -> bool:
    t0 = time.time()
    while time.time() - t0 < timeout:
        if page.get_by_text(text, exact=exact).count() > 0:
            return True
        page.wait_for_timeout(500)
    return False


def _org_dialog_open(page) -> bool:
    """组织选择器是否仍打开。只认可见文本：同页可能存在隐藏副本（2026-10 首页改版后常见）。"""
    return page.get_by_text("包含下级", exact=True).filter(visible=True).count() > 0


def _click_visible_confirm(page) -> bool:
    """点击可见的『确定』（取文档序最后一个），返回是否存在可点节点。"""
    return bool(page.evaluate("""() => {
        const cands = [...document.querySelectorAll('div, span, a')].filter(el =>
            el.children.length === 0 && el.textContent.trim() === '确定'
            && el.offsetWidth && el.offsetHeight);
        if (!cands.length) return false;
        const t = cands[cands.length - 1];
        const r = t.getBoundingClientRect();
        const opts = {bubbles: true, cancelable: true, view: window,
                      clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0};
        ['pointerdown','mousedown','pointerup','mouseup','click'].forEach(n => {
            const E = n.startsWith('pointer') ? PointerEvent : MouseEvent;
            t.dispatchEvent(new E(n, opts));
        });
        return true;
    }"""))


def _dump_debug(page, tag: str):
    """失败现场转储：截图 + 关键标记计数（临时调试用）。"""
    try:
        import time as _t
        from pathlib import Path as _P
        _P("output/_logs/shots").mkdir(parents=True, exist_ok=True)
        page.screenshot(path=f"output/_logs/shots/dump_{tag}_{int(_t.time())}.png")
        info = page.evaluate("""() => {
            const txt = document.body.innerText || '';
            return {
                url: location.href,
                markers: ['记账凭证','查看发票','图片模式','下载所有文件','凭证列表','快速发起']
                    .map(t => t + '=' + (txt.match(new RegExp(t, 'g')) || []).length),
                dlBtns: [...document.querySelectorAll('button, div, span, a')]
                    .filter(e => (e.innerText || '').trim() === '下载所有文件')
                    .map(e => { const r = e.getBoundingClientRect();
                        return Math.round(r.x) + ',' + Math.round(r.y) + 'w' + Math.round(r.width); }),
                head: txt.slice(0, 150),
            };
        }""")
        print(f"    [dump:{tag}]", info["markers"], "url:", info["url"][:80])
        print("    [head]", info["head"].replace(chr(10), "|")[:120])
    except Exception as e:
        print("    [dump失败]", e)


def dismiss_session_modal(page, wait_ms: int = 0) -> bool:
    """关闭「长时间未操作，请重新登录」确认框；返回是否出现过。

    gl_invoicecloudpage 容器内嵌 rim 表单被前端自动挂载时，服务端会返回
    showConfirm（id=refleshrootpage），UI 上就是这个确认框。API 主路径不依赖
    该内嵌表单（发票由 AVT 路径取），这里只做清理，避免遮挡后续 UI 操作；
    若会话确实失效，后续 _call 会抛 SessionExpired 并触发重登。
    """
    if wait_ms:
        page.wait_for_timeout(wait_ms)
    try:
        if page.get_by_text("长时间未操作", exact=False).filter(visible=True).count() == 0:
            return False
        el = GegSession.visible_text_handle(page, "我知道了")
        if el is not None:
            GegSession.js_click(page, el, "我知道了")
            page.wait_for_timeout(500)
        return True
    except Exception:
        return False


# ---------- 高层流程 ----------
def open_voucher_list(page, wait: int = 6000, appear_timeout: int = 30):
    """从主控台工作台打开凭证列表（工作台异步加载，实测 4~8 秒后出现）。"""
    t0 = time.time()
    # 2026-10 新版首页（formId=home_page）：隐藏的瓷贴菜单节点也含『凭证』文本，
    # 轮询必须过滤可见，否则隐藏节点抢先命中、click_text（要求可见）必然落空。
    while time.time() - t0 < appear_timeout:
        if page.get_by_text("凭证", exact=True).filter(visible=True).count() >= 1:
            break
        page.wait_for_timeout(1000)
    else:
        raise TimeoutError("工作台未出现『凭证』快捷项")
    for attempt in range(3):
        try:
            GegSession.click_text(page, "凭证", exact=True, wait_after=wait)
            break
        except LookupError:
            if attempt == 2:
                raise
            page.wait_for_timeout(2000)
    # 2026-10 升级后列表加载变慢：Python 侧轮询（勿用页面内 while——会阻塞主线程，
    # 页面慢时直接互相卡死），上限 60s
    t0 = time.time()
    while time.time() - t0 < 60:
        if page.evaluate("""() => [...document.querySelectorAll('input')].some(i =>
            (i.placeholder || '').includes('搜索凭证号'))"""):
            page.wait_for_timeout(1000)
            return page
        page.wait_for_timeout(1500)
    raise TimeoutError("凭证列表未打开")


def set_org_scope(page, org_name: str, include_children: bool = True, timeout: int = 40000,
                  clear: bool = True):
    """核算组织范围：放大镜 → 清空已选 → 点组织节点 → 包含下级 → 表头全选 → 确定。

    实测要点：
    - 弹层 bos_orgtreelistf7；点树节点仅展开右侧列表，不选中。
    - 无「选择全部」按钮；用列表表头第一个复选框全选。
    - 确定/取消是 DIV，须用文本 JS 点击。
    """
    clicked = page.evaluate("""() => {
        const lab = [...document.querySelectorAll('*')].find(el =>
            el.children.length === 0 && el.textContent.trim() === '核算组织');
        if (!lab) return false;
        let el = lab;
        for (let i = 0; i < 6 && el; i++) {
            const icons = [...el.querySelectorAll('i, [class*="icon"], [class*="search"], button, [role=button]')]
                .filter(b => b.offsetWidth || b.offsetHeight);
            if (icons.length) {
                const t = icons[icons.length - 1];
                const rc = t.getBoundingClientRect();
                const opts = {bubbles: true, cancelable: true, view: window,
                              clientX: rc.x + rc.width/2, clientY: rc.y + rc.height/2, button: 0};
                ['pointerdown','mousedown','pointerup','mouseup','click'].forEach(n => {
                    const E = n.startsWith('pointer') ? PointerEvent : MouseEvent;
                    t.dispatchEvent(new E(n, opts));
                });
                return true;
            }
            el = el.parentElement;
        }
        return false;
    }""")
    if not clicked:
        raise LookupError("未找到核算组织字段放大镜")
    if not _wait_text(page, "包含下级", timeout=timeout / 1000):
        raise TimeoutError("核算组织选择器未弹出")

    if clear and page.get_by_text("清空", exact=True).count() > 0:
        GegSession.js_click(page, page.get_by_text("清空", exact=True).first.element_handle(), "清空已选")
        page.wait_for_timeout(1000)

    node = page.get_by_text(org_name, exact=False)
    if node.count() == 0:
        search = page.get_by_placeholder("搜索编码/名称")
        if search.count() >= 1:
            search.first.fill(org_name)
            page.keyboard.press("Enter")
            page.wait_for_timeout(2500)
        node = page.get_by_text(org_name, exact=False)
        if node.count() == 0:
            raise LookupError(f"组织选择器中未找到: {org_name}")
    GegSession.js_click(page, node.first.element_handle(), f"点击组织『{org_name}』")
    page.wait_for_timeout(2500)

    if include_children:
        GegSession.js_click(page, page.get_by_text("包含下级", exact=True).first.element_handle(), "包含下级")
        page.wait_for_timeout(1000)

    page.evaluate("""() => {
        const boxes = [...document.querySelectorAll('.kd-checkbox, input[type=checkbox], [role=checkbox]')]
            .filter(b => (b.offsetWidth || b.offsetHeight));
        const cands = boxes.map(b => ({b, r: b.getBoundingClientRect()})).filter(x => x.r.width > 0);
        cands.sort((a, b) => a.r.y - b.r.y);
        if (!cands.length) return;
        const t = cands[0].b, r = cands[0].r;
        const opts = {bubbles: true, cancelable: true, view: window,
                      clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0};
        ['pointerdown','mousedown','pointerup','mouseup','click'].forEach(n => {
            const E = n.startsWith('pointer') ? PointerEvent : MouseEvent;
            t.dispatchEvent(new E(n, opts));
        });
    }""")
    page.wait_for_timeout(2000)

    if not _click_visible_confirm(page):
        raise LookupError("未找到『确定』按钮")
    # 轮询关闭（正常 1~2s），别用固定 5s 空等；2026-10 偶发点到弹窗外同名
    #『确定』导致弹窗不关，再点一次可见的确定即可（同页存在隐藏副本）。
    for attempt in range(3):
        deadline = time.time() + (5 if attempt == 0 else 3)
        while time.time() < deadline:
            if not _org_dialog_open(page):
                return
            page.wait_for_timeout(300)
        if not _click_visible_confirm(page):
            break
    raise RuntimeError("组织选择器确定后未关闭")


def voucher_year(voucher_no: str):
    """从凭证号推导年份：凭证号 = 可选字母前缀 + 3位组织码 + 6位期间(yyyyMM) + 5位序号。"""
    m = re.search(r"(\d{3})(20\d{2})(0[1-9]|1[0-2])(\d{4,5})$", voucher_no)
    if m:
        return int(m.group(2))
    m = re.search(r"(20\d{2})", voucher_no)
    return int(m.group(1)) if m else None


def set_date_preset(page, preset: str, retries: int = 3):
    """设置记账日期快捷预设（今年/去年等）。下拉偶发打不开，须重试。"""
    for _ in range(retries):
        box = page.evaluate("""() => {
            const items = [...document.querySelectorAll('.kd-cq-querypanel-compact-item')];
            const item = items.find(e => (e.innerText || '').trim().startsWith('记账日期'));
            if (!item) return null;
            const sel = [...item.querySelectorAll('div')].find(d =>
                (d.innerText || '').trim().length <= 6 && d.offsetWidth > 50 &&
                d.querySelector('i'));
            if (!sel) return null;
            const r = sel.getBoundingClientRect();
            return {x: r.x + r.width/2, y: r.y + r.height/2};
        }""")
        if not box:
            raise LookupError("未找到记账日期下拉")
        page.mouse.click(box["x"], box["y"])
        page.wait_for_timeout(1300)
        opt = page.get_by_text(preset, exact=True)
        if opt.count() >= 1:
            GegSession.js_click(page, opt.first.element_handle(), f"日期预设『{preset}』")
            page.wait_for_timeout(5000)
            return True
    raise TimeoutError(f"日期下拉无法打开或无选项: {preset}")


def search_voucher(page, voucher_no: str, retries: int = 3) -> bool:
    """在右上角搜索框输入凭证号回车。带输入值验证。"""
    for _ in range(retries):
        sb = page.evaluate("""() => {
            const inp = [...document.querySelectorAll('input')].find(i =>
                (i.placeholder || '').includes('搜索凭证号'));
            if (!inp) return null;
            const r = inp.getBoundingClientRect();
            return {x: r.x + 20, y: r.y + r.height/2};
        }""")
        if not sb:
            # 大网格加载完成瞬间前端会重建 DOM（搜索框暂时消失）——等待回归而非抛异常
            page.wait_for_timeout(1200)
            sb = page.evaluate("""() => {
                const inp = [...document.querySelectorAll('input')].find(i =>
                    (i.placeholder || '').includes('搜索凭证号'));
                if (!inp) return null;
                const r = inp.getBoundingClientRect();
                return {x: r.x + 20, y: r.y + r.height/2};
            }""")
            if not sb:
                continue
        # 聚焦验证：列表加载中点击坐标可能漂移（键入落进网格会触发行打开+页面漂移，
        # 升级后实测踩坑）——确认焦点在输入框上再键入
        focused = False
        for _ in range(5):
            page.mouse.click(sb["x"], sb["y"])
            page.wait_for_timeout(400)
            focused = page.evaluate("""() => {
                const inp = [...document.querySelectorAll('input')].find(i =>
                    (i.placeholder || '').includes('搜索凭证号'));
                return inp === document.activeElement;
            }""")
            if focused:
                break
        if not focused:
            page.evaluate("""() => {
                const inp = [...document.querySelectorAll('input')].find(i =>
                    (i.placeholder || '').includes('搜索凭证号'));
                if (inp) { inp.focus(); inp.click(); }
            }""")
            page.wait_for_timeout(400)
        page.keyboard.press("Control+A")   # 清空旧搜索值（含残留标签）
        page.keyboard.press("Delete")
        page.wait_for_timeout(300)
        page.keyboard.type(voucher_no, delay=40)
        page.wait_for_timeout(500)
        val = page.evaluate("""() => {
            const inp = [...document.querySelectorAll('input')].find(i =>
                (i.placeholder || '').includes('搜索凭证号'));
            return inp ? inp.value : null;
        }""")
        if val == voucher_no:
            page.keyboard.press("Enter")
            page.wait_for_timeout(5000)
            return True
        page.keyboard.press("Control+A")
        page.keyboard.press("Delete")
    return False


def result_voucher_rows(page, voucher_no: str) -> list:
    """读取搜索结果中匹配凭证号的链接（坐标+所在行文本）。"""
    return page.evaluate("""(vn) => {
        const links = [...document.querySelectorAll('*')].filter(e =>
            e.children.length === 0 && e.textContent.trim() === vn &&
            String(e.className).includes('link-cell') && e.offsetWidth);
        return links.map(e => {
            const r = e.getBoundingClientRect();
            let row = e.parentElement;
            for (let i = 0; i < 6 && row; i++) {
                if (row.getBoundingClientRect().height > 30) break;
                row = row.parentElement;
            }
            return {x: r.x + r.width/2, y: r.y + r.height/2,
                    rowText: row ? (row.innerText || '').trim().slice(0, 150) : ''};
        });
    }""", voucher_no)


def open_voucher_card(page, voucher_no: str, retries: int = 3) -> bool:
    """点击结果中的凭证号链接打开记账凭证卡片。"""
    for _ in range(retries):
        rows = result_voucher_rows(page, voucher_no)
        if rows:
            page.mouse.click(rows[0]["x"], rows[0]["y"])
            page.wait_for_timeout(6000)
            if _wait_text(page, "记账凭证", exact=False, timeout=15):
                page.wait_for_timeout(1500)
                return True
    return False


def close_voucher_card(page, wait: int = 3000):
    """关闭凭证卡片（工具栏「退出」）。"""
    GegSession.click_text(page, "退出", exact=True, wait_after=wait)


# ---------- 凭证卡片上的下载链路（全部已实测） ----------
_JS_DISPATCH_CLICK = """(text) => {
    let b = [...document.querySelectorAll('button, div, span, a')].filter(e =>
        (e.innerText || '').trim() === text && e.offsetWidth);
    if (!b.length) return false;
    // 优先叶子节点：处理器通常绑定在最内层元素，事件可冒泡到外层，反之不行
    const leaves = b.filter(e => e.children.length === 0);
    if (leaves.length) b = leaves;
    const el = b[0];
    const r = el.getBoundingClientRect();
    const opts = {bubbles: true, cancelable: true, view: window,
                  clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0};
    ['pointerover','mouseover','mousemove','pointerdown','mousedown',
     'pointerup','mouseup','click'].forEach(t => {
        const E = t.startsWith('pointer') ? PointerEvent : MouseEvent;
        el.dispatchEvent(new E(t, opts));
    });
    return true;
}"""


def _dispatch_click_by_text(page, text: str) -> bool:
    """对页面上第一个可见的、文本完全匹配的按钮类元素派发完整鼠标事件。"""
    return page.evaluate(_JS_DISPATCH_CLICK, text)


def card_open_invoice_viewer(page) -> bool:
    """点击查看发票打开查看器。返回查看器是否出现（有无发票）。"""
    # 卡片工具栏渲染晚于卡体（实测 ~3-6s），必须轮询等可见按钮
    el = None
    for _ in range(10):
        el = GegSession.visible_text_handle(page, "查看发票")
        if el is not None:
            break
        page.wait_for_timeout(2000)
    if el is None:
        _dump_debug(page, "invoice_btn_not_visible")
        return False
    GegSession.js_click(page, el, "查看发票")
    # 查看器标记：图片模式/列表模式/下载所有文件（文件多时加载慢，逐轮等待）
    for _ in range(6):
        if _wait_text(page, "下载所有文件", timeout=10):
            return True
        if _wait_text(page, "图片模式", timeout=2) and _wait_text(page, "下载所有文件", timeout=15):
            return True
    # 重试一次（首击偶发无效）
    el = GegSession.visible_text_handle(page, "查看发票")
    if el is not None:
        GegSession.js_click(page, el, "查看发票重试")
        ok = _wait_text(page, "下载所有文件", timeout=40)
        if ok:
            return True
    # 失败现场转储（调试）
    try:
        import time as _t
        from pathlib import Path as _P
        _P("output/_logs/shots").mkdir(parents=True, exist_ok=True)
        page.screenshot(path=f"output/_logs/shots/fail_inv_{int(_t.time())}.png")
        dump = page.evaluate("""() => ({
            url: location.href,
            markers: ['图片模式','列表模式','下载所有文件','记账凭证','退出']
                .map(t => ({t, n: (document.body.innerText.match(new RegExp(t, 'g')) || []).length})),
            bodyHead: (document.body.innerText || '').slice(0, 300),
        })""")
        print("    [发票失败现场]", dump["markers"], "| url:", dump["url"])
        print("    [正文头]", dump["bodyHead"].replace(chr(10), "|")[:200])
    except Exception as _e:
        print("    [现场转储失败]", _e)
    return False


def card_invoice_download(page, timeout: int = 90000):
    """查看发票 → 下载所有文件。返回 Playwright Download（zip）；无发票返回 None。

    前提：已在凭证卡片上。调用后查看器会被关闭。
    """
    if not card_open_invoice_viewer(page):
        # 空查看器（无发票）也是遮罩层，必须关干净再继续
        for _ in range(3):
            page.keyboard.press("Escape")
            page.wait_for_timeout(1200)
            if GegSession.visible_text_handle(page, "查看发票") is not None:
                break
        return None
    page.wait_for_timeout(4000)  # 查看器文件列表就绪（过早点击无响应）
    d = None
    for _attempt in range(3):
        try:
            with page.expect_download(timeout=60000) as dl:
                if not _dispatch_click_by_text(page, "下载所有文件"):
                    raise LookupError("下载按钮消失")
            d = dl.value
            break
        except Exception:
            _dump_debug(page, f"inv_dl_fail{_attempt}")
            page.wait_for_timeout(3000)
    if d is None:
        _close_invoice_viewer(page)
        return None
    page.wait_for_timeout(1500)
    _close_invoice_viewer(page)
    return d


def _close_invoice_viewer(page):
    """关闭发票查看器（右上角×；兜底 Escape）。"""
    page.evaluate("""() => {
        const closes = [...document.querySelectorAll('*')].filter(e => {
            const t = (e.textContent || '').trim();
            return t === '×' && e.offsetWidth &&
                   e.getBoundingClientRect().y < 150;
        });
        if (closes.length) {
            const el = closes[closes.length - 1];
            const r = el.getBoundingClientRect();
            el.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true,
                view: window, clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0}));
        }
    }""")
    page.wait_for_timeout(1500)
    if _wait_text(page, "图片模式", timeout=2) or _wait_text(page, "下载所有文件", timeout=2):
        page.keyboard.press("Escape")
        page.wait_for_timeout(1200)


def card_receipt_download(page, timeout: int = 90000):
    """查看发票旁下拉 → 查看回单 → 下载。

    返回 ("download", Download) / ("none", 提示文本) / (None, None)。
    实测：无回单时系统 toast「该凭证的上游单据没有关联的电子回单。」
    """
    arrow = None
    for _ in range(6):
        arrow = page.evaluate("""() => {
            // 工具栏区域（y<135）可见的下拉箭头（查看发票按钮右侧）
            const cands = [...document.querySelectorAll('span[class*="kd-cq-btn-arrow"], i[class*="xiala"]')]
                .filter(e => {
                    const r = e.getBoundingClientRect();
                    return r.width > 0 && r.height > 0 && r.y < 135 && r.x < 800;
                });
            if (!cands.length) return null;
            const rc = cands[0].getBoundingClientRect();
            return {x: rc.x + rc.width/2, y: rc.y + rc.height/2};
        }""")
        if arrow:
            page.mouse.click(arrow["x"], arrow["y"])
            page.wait_for_timeout(1500)
            if page.get_by_text("查看回单", exact=True).count() >= 1:
                break
        page.wait_for_timeout(1500)
    if not arrow or page.get_by_text("查看回单", exact=True).count() == 0:
        _dump_debug(page, "receipt_arrow_not_found")
        return None, None
    box = page.get_by_text("查看回单", exact=True).first.bounding_box()
    page.mouse.click(box["x"] + box["width"]/2, box["y"] + box["height"]/2)
    page.wait_for_timeout(4000)
    toast = page.evaluate("""() => {
        const t = document.body.innerText || '';
        if (t.includes('没有关联的电子回单')) return '该凭证的上游单据没有关联的电子回单';
        return null;
    }""")
    if toast:
        page.keyboard.press("Escape")
        page.wait_for_timeout(1200)
        return "none", toast
    page.wait_for_timeout(2500)
    dl_btn = page.evaluate("""() => {
        const icons = [...document.querySelectorAll('i, [class*="icon"]')].filter(e => {
            const cls = String(e.className);
            const rc = e.getBoundingClientRect();
            return rc.width > 0 && /xiazai|download/i.test(cls);
        });
        if (icons.length) {
            const el = icons[icons.length - 1];
            const r = el.getBoundingClientRect();
            return {x: r.x + r.width/2, y: r.y + r.height/2};
        }
        return null;
    }""")
    if not dl_btn:
        return None, None
    with page.expect_download(timeout=timeout) as dl:
        page.mouse.click(dl_btn["x"], dl_btn["y"])
    page.wait_for_timeout(2000)
    page.keyboard.press("Escape")
    page.wait_for_timeout(1500)
    return "download", dl.value


def card_source_list(page) -> list:
    """关联信息 → 收集源单清单 [{类型, 源单号}]。前提：已在凭证卡片。"""
    el = GegSession.visible_text_handle(page, "关联信息")
    if el is None:
        return []
    GegSession.js_click(page, el, "关联信息页签")
    page.wait_for_timeout(4000)
    return page.evaluate("""() => {
        const tab = [...document.querySelectorAll('*')].find(e =>
            e.children.length === 0 && e.textContent.trim() === '关联信息');
        if (!tab) return [];
        let panel = tab.parentElement;
        for (let i = 0; i < 6 && panel; i++) {
            const t = panel.innerText || '';
            if (t.includes('源单号') && t.length > 60) break;
            panel = panel.parentElement;
        }
        if (!panel) return [];
        const text = panel.innerText || '';
        const out = [];
        // 面板逐行解析。实测布局：类型行 / (N) / 制单人： / 名字 / 源单号： / 号码（各占一行），
        // “直接来源”可能独占一行，不能用于类型。
        const lines = text.split('\\n').map(l => l.trim()).filter(Boolean);
        const isCount = l => /^[（(]\\d+[）)]$/.test(l);
        const isNumber = l => /^XJ[A-Z][A-Za-z0-9/-]*$/.test(l) || /^[A-Z]{2,4}\\//.test(l);
        for (let i = 0; i < lines.length; i++) {
            if (!isCount(lines[i])) continue;
            const count = parseInt(lines[i].replace(/\\D/g, ''));
            let k = i - 1;
            const tl = [];
            // 类型行 = 紧邻 (N) 的上一行；若该行是“直接来源”再补一行
            if (k >= 0 && !isCount(lines[k]) && !/源单号/.test(lines[k])) {
                tl.unshift(lines[k]);
                if (lines[k] === '直接来源' && k - 1 >= 0 && !isCount(lines[k - 1])) {
                    tl.unshift(lines[k - 1]);
                }
            }
            let num = '';
            for (let q = i + 1; q < Math.min(i + 8, lines.length); q++) {
                if (isNumber(lines[q])) { num = lines[q]; break; }
            }
            if (num) {
                out.push({type: tl.join('').replace(/直接来源/g, '').trim(),
                          count, number: num});
            }
        }
        return out;
    }""")


def card_ensure_relation_tab(page):
    """确保凭证卡片右侧“关联信息”页签处于激活态（源单链接可见）。"""
    visible = page.evaluate("""() => [...document.querySelectorAll('*')].some(e =>
        e.children.length === 0 && /^XJ[A-Z]/.test(e.textContent.trim()) &&
        e.offsetWidth && e.getBoundingClientRect().x > 1500)""")
    el = GegSession.visible_text_handle(page, "关联信息")
    if not visible and el is not None:
        GegSession.js_click(page, el, "关联信息页签")
        page.wait_for_timeout(3500)


def open_source_doc(page, number: str, timeout_s: int = 40) -> bool:
    """点击源单号链接打开源单表单（控制台内新页签）。"""
    card_ensure_relation_tab(page)
    target = page.evaluate("""(num) => {
        const cands = [...document.querySelectorAll('*')].filter(e =>
            e.children.length === 0 && e.textContent.trim() === num && e.offsetWidth);
        if (!cands.length) return null;
        const el = cands.reduce((a, b) =>
            a.getBoundingClientRect().y > b.getBoundingClientRect().y ? a : b);
        const r = el.getBoundingClientRect();
        return {x: r.x + r.width/2, y: r.y + r.height/2};
    }""", number)
    if not target:
        return False
    page.mouse.click(target["x"], target["y"])
    t0 = time.time()
    while time.time() - t0 < timeout_s:
        if page.get_by_text("退出", exact=True).count() >= 1:
            page.wait_for_timeout(2500)
            return True
        page.wait_for_timeout(1000)
    return False


def source_doc_download_all(page, max_scroll: int = 12, timeout: int = 120000):
    """在源单表单内滚动找到 附件 面板，点 全部下载。返回 Download；无附件面板返回 None。"""
    found = False
    for _ in range(max_scroll):
        if page.evaluate("""() => [...document.querySelectorAll('button, div, span, a')].some(e =>
            (e.innerText || '').trim() === '全部下载' && e.offsetWidth)"""):
            found = True
            break
        page.mouse.move(900, 500)
        page.mouse.wheel(0, 600)
        page.wait_for_timeout(700)
    if not found:
        return None          # 滚动到底都没有“全部下载”按钮 = 真无附件
    page.wait_for_timeout(800)
    last_err = None
    # 首次：单次点击+长等待（服务端打包 zip 可能较慢，反复重派发会互相干扰）
    try:
        with page.expect_download(timeout=180000) as dl:
            _dispatch_click_mode(page, "全部下载", True)
        d = dl.value
        page.wait_for_timeout(1500)
        return d
    except Exception as e:
        last_err = e
        page.wait_for_timeout(3000)
    # 派发目标在叶子/包装两种形态间轮换重试（按钮结构因表单而异）
    for _attempt in range(2):
        leaf_first = _attempt % 2 == 0
        try:
            with page.expect_download(timeout=60000) as dl:
                _dispatch_click_mode(page, "全部下载", leaf_first)
            d = dl.value
            page.wait_for_timeout(1500)
            return d
        except Exception as e:
            last_err = e
            page.wait_for_timeout(3000)
    # 有按钮但下载失败：向上抛由调用方记录（区别于无附件）
    raise RuntimeError(f"全部下载按钮存在但下载失败: {last_err}")


def _dispatch_click_mode(page, text: str, leaf_first: bool = True) -> bool:
    """按文本派发点击；leaf_first 控制优先叶子还是包装节点（按钮结构因表单而异）。"""
    return page.evaluate(
        """([text, leafFirst]) => {
            let b = [...document.querySelectorAll('button, div, span, a')].filter(e =>
                (e.innerText || '').trim() === text && e.offsetWidth);
            if (!b.length) return false;
            const leaves = b.filter(e => e.children.length === 0);
            const pool = leafFirst ? (leaves.length ? leaves : b) : b;
            const el = pool[0];
            const r = el.getBoundingClientRect();
            const opts = {bubbles: true, cancelable: true, view: window,
                          clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0};
            ['pointerover','mouseover','mousemove','pointerdown','mousedown',
             'pointerup','mouseup','click'].forEach(t => {
                const E = t.startsWith('pointer') ? PointerEvent : MouseEvent;
                el.dispatchEvent(new E(t, opts));
            });
            return true;
        }""",
        [text, leaf_first],
    )


def close_current_form(page, wait: int = 3000):
    """关闭当前表单页签（工具栏「退出」）。"""
    GegSession.click_text(page, "退出", exact=True, wait_after=wait)
