# -*- coding: utf-8 -*-
"""Playwright 引擎：无头浏览器会话、登录、苍穹 UI 通用工具。

用法:
    from app.engine import GegSession
    with GegSession() as s:
        page = s.ensure_logged_in()
        ...
"""
import re
import time
from pathlib import Path

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

from .config import LOGIN_URL, PROFILE_DIR
from .creds import read_creds


class GegSession:
    """一个金蝶苍穹登录会话（无头 Chromium，持久化 profile）。"""

    def __init__(self, headless: bool = True, creds_path: Path | str = None,
                 slow_mo: int = 0, log_responses: bool = False, profile_dir=None,
                 natural_viewport: bool = False, extra_args: list | None = None):
        self.headless = headless
        self.creds_path = creds_path
        self.slow_mo = slow_mo
        self.log_responses = log_responses
        # natural_viewport=True：不强制 1920×980 虚拟视口，窗口最大化、按系统 DPI
        # 自然渲染（人工复核场景——强制视口在高 DPI 屏上会出现布局/缩放异常，2026-11-10）
        self.natural_viewport = natural_viewport
        self.extra_args = list(extra_args or [])
        # profile_dir 可注入（并发 worker 各持独立目录，避免 Chromium 目录锁冲突）
        self.profile_dir = Path(profile_dir) if profile_dir else PROFILE_DIR
        self._pw = None
        self.ctx = None
        self.page = None

    # ---------- 生命周期 ----------
    def __enter__(self):
        self._pw = sync_playwright().start()
        self.profile_dir.mkdir(parents=True, exist_ok=True)
        args = ["--disable-blink-features=AutomationControlled"] + self.extra_args
        ctx_kw = {}
        if self.natural_viewport:
            ctx_kw["no_viewport"] = True       # 跟随真实窗口大小（headed 复核用）
            args.append("--start-maximized")
        else:
            ctx_kw["viewport"] = {"width": 1920, "height": 980}
        self.ctx = self._pw.chromium.launch_persistent_context(
            user_data_dir=str(self.profile_dir),
            headless=self.headless,
            slow_mo=self.slow_mo,
            accept_downloads=True,
            args=args,
            **ctx_kw,
        )
        self.page = self.ctx.pages[0] if self.ctx.pages else self.ctx.new_page()
        if self.log_responses:
            self._attach_logger()
        return self

    def __exit__(self, *exc):
        try:
            self.ctx.close()
        finally:
            self._pw.stop()

    def _attach_logger(self):
        from .config import LOG_DIR
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        f = open(LOG_DIR / "net_log.jsonl", "a", encoding="utf-8")
        api = re.compile(r"\.do|attach|file|download|botp|voucher", re.I)
        static = re.compile(r"\.(js|css|png|jpg|jpeg|gif|svg|woff2?|ttf|eot|mp4|ico|map)(\?|$)", re.I)

        def on_resp(resp):
            try:
                req = resp.request
                url = resp.url
                if not api.search(url) or static.search(url):
                    return
                # 登录类请求的 post_data 含明文密码：绝不写盘（2026-10-24 评审 P2-5，
                # 本仓库铁律“凭据不进日志”，调试开关也不得例外）
                if "login" in url.lower():
                    pd = "[已脱敏：登录请求体不落盘]"
                else:
                    pd = (req.post_data or "")[:3000]
                entry = {"ts": round(time.time(), 3), "method": req.method,
                         "url": url, "status": resp.status,
                         "post_data": pd}
                ct = (resp.headers or {}).get("content-type", "")
                if "json" in ct or "text/plain" in ct:
                    try:
                        entry["resp_body"] = resp.text()[:30000]
                    except Exception:
                        pass
                f.write(__import__("json").dumps(entry, ensure_ascii=False) + "\n")
                f.flush()
            except Exception:
                pass

        self.ctx.on("response", on_resp)

    # ---------- 登录 ----------
    def ensure_logged_in(self, timeout: int = 90):
        """确保已登录并进入主控台，返回主页面。"""
        page = self.page
        page.goto(LOGIN_URL)
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(2500)
        if not self._console_ready(page, quick=True):
            user, pwd = read_creds(self.creds_path)
            self._fill_login(page, user, pwd)
        self.wait_console_ready(page, timeout)
        return page

    @staticmethod
    def _console_ready(page, quick=False) -> bool:
        try:
            if "login.html" not in page.url:
                return True
            if page.get_by_text("快速发起", exact=True).count() > 0:
                return True
            if page.get_by_text("消息中心", exact=True).count() > 0:
                return True
        except Exception:
            pass
        return False

    @staticmethod
    def wait_console_ready(page, timeout=90):
        t0 = time.time()
        while time.time() - t0 < timeout:
            if GegSession._console_ready(page):
                page.wait_for_timeout(1500)
                return
            time.sleep(1)
        raise TimeoutError(f"未进入主控台: {page.url}")

    @staticmethod
    def _fill_login(page, user, pwd):
        page.get_by_role("textbox", name="用户名/邮箱").fill(user)
        # 2026-10 升级后密码框 placeholder 由「登录密码」变为「密码」（type=text），兼容两种
        pwd_box = page.get_by_role("textbox", name="登录密码")
        if pwd_box.count() == 0:
            pwd_box = page.get_by_placeholder("密码", exact=True)
        pwd_box.first.fill(pwd)
        page.keyboard.press("Escape")  # 收起Chromium密码自动填充下拉，避免遮挡登录按钮
        page.wait_for_timeout(400)
        page.get_by_role("button", name="登录").click()
        try:
            GegSession.wait_console_ready(page, 60)
        except TimeoutError:
            el = page.get_by_role("button", name="登录").element_handle(timeout=5000)
            if el is None:
                raise
            GegSession.js_click(page, el, "登录按钮JS兜底")
            GegSession.wait_console_ready(page, 90)

    # ---------- 苍穹 UI 通用工具 ----------
    @staticmethod
    def js_click(page, el, description: str = ""):
        """苍穹部分控件对 Playwright 动作性检查不友好，用完整鼠标事件序列兜底。"""
        page.evaluate(
            """(el) => {
                const r = el.getBoundingClientRect();
                const opts = {bubbles: true, cancelable: true, view: window,
                              clientX: r.x + r.width/2, clientY: r.y + r.height/2, button: 0};
                ['pointerover','pointerenter','mouseover','mousemove',
                 'pointerdown','mousedown','pointerup','mouseup','click'].forEach(t => {
                    const E = t.startsWith('pointer') ? PointerEvent : MouseEvent;
                    el.dispatchEvent(new E(t, opts));
                });
            }""",
            el,
        )
        if description:
            print(f"    [js_click] {description}")

    @staticmethod
    def click_text(page, text: str, exact: bool = True, nth: int = 0, wait_after: int = 1500):
        """按文本查找**可见**元素并 JS 点击（苍穹常存在同名不可见节点，必须过滤）。"""
        el = GegSession.visible_text_handle(page, text, exact=exact, nth=nth)
        if el is None:
            raise LookupError(f"未找到可见文本元素: {text}")
        GegSession.js_click(page, el, f"文本点击『{text}』")
        page.wait_for_timeout(wait_after)
        return el

    @staticmethod
    def visible_text_handle(page, text: str, exact: bool = True, nth: int = 0):
        """返回第 nth 个可见的、文本匹配的元素句柄；无则 None。"""
        loc = page.get_by_text(text, exact=exact).filter(visible=True)
        if loc.count() == 0:
            return None
        return loc.nth(min(nth, loc.count() - 1)).element_handle(timeout=3000)
