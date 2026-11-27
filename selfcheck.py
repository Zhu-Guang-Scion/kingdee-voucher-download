# -*- coding: utf-8 -*-
"""运行环境自查（分发版/本机 agent 在正式运行前必须执行）。

强制用 CPU + 随包 PP-OCRv6 small 权重做一次 OCR 冒烟，确认即使没有 GPU 环境
也能识别回单号；同时检查依赖、浏览器、系统地址配置和凭据文件。

用法:
    python selfcheck.py
    python selfcheck.py --creds D:\\安全目录\\账号密码.csv
"""
import argparse
import importlib
import io
import os
import re
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
os.environ["GEG_OCR_DEVICE"] = "cpu"          # 分发版优先验证 CPU 路线
# 输出被管道重定向时 Windows 默认按 GBK 编码，✓/✗ 等字符会 UnicodeEncodeError；
# 统一切到 UTF-8（不可编码字符降级），保证退出码与结论可靠。
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def _line(ok, name, detail="", required=True):
    if ok:
        print(f"  [PASS] {name}" + (f" — {detail}" if detail else ""))
        return True
    tag = "FAIL" if required else "WARN"
    print(f"  [{tag}] {name}" + (f" — {detail}" if detail else ""))
    return not required


def check_python():
    v = sys.version_info
    return _line(v >= (3, 10), "Python 版本", f"{v.major}.{v.minor}.{v.micro}（需 3.10+）")


def check_deps():
    mods = ["pandas", "openpyxl", "playwright", "requests", "numpy",
            "pymupdf", "PIL", "onnxruntime", "rapidocr_onnxruntime"]
    missing = []
    for m in mods:
        try:
            importlib.import_module(m)
        except Exception as e:
            missing.append(f"{m}({type(e).__name__})")
    return _line(not missing, "Python 依赖", "全部可导入" if not missing else "缺失: " + ", ".join(missing))


def check_weights():
    det = ROOT / "models" / "onnx_v6" / "PP-OCRv6_det_small.onnx"
    rec = ROOT / "models" / "onnx_v6" / "PP-OCRv6_rec_small.onnx"
    ok = det.is_file() and det.stat().st_size >= 5 * 1024 * 1024 \
        and rec.is_file() and rec.stat().st_size >= 10 * 1024 * 1024
    detail = (f"det={det.stat().st_size / 1024 / 1024:.1f}MiB, "
              f"rec={rec.stat().st_size / 1024 / 1024:.1f}MiB"
              if det.exists() and rec.exists() else "models/onnx_v6 权重缺失")
    return _line(ok, "随包 CPU OCR 权重", detail)


def check_cpu_ocr():
    """合成一张票据图，强制 CPU OCR，确认能识别 16 位号码。"""
    try:
        from PIL import Image, ImageDraw, ImageFont

        img = Image.new("RGB", (1100, 220), "white")
        draw = ImageDraw.Draw(img)
        font = None
        for name in ("arial.ttf", "DejaVuSans.ttf", "simhei.ttf"):
            try:
                font = ImageFont.truetype(name, 44)
                break
            except Exception:
                pass
        if font is None:
            font = ImageFont.load_default()
        draw.text((30, 60), "Receipt No: 3166935502816772", fill="black", font=font)
        buf = io.BytesIO()
        img.save(buf, format="PNG")

        from app.ocr import backend_info, ocr_document_bytes
        t0 = time.time()
        _items, text, source = ocr_document_bytes(buf.getvalue())
        dt = time.time() - t0
        digits = re.sub(r"\D", "", text or "")
        ok = "3166935502816772" in digits
        return _line(ok, "CPU OCR 冒烟",
                     f"{source}，{dt:.1f}s，识别={'是' if ok else '否'}；"
                     f"后端={backend_info()}")
    except Exception as e:
        return _line(False, "CPU OCR 冒烟", f"{type(e).__name__}: {e}")


def check_config():
    try:
        import app.config as cfg
        base = getattr(cfg, "BASE_HOST", "") or getattr(cfg, "LOGIN_URL", "").split("/ierp/")[0]
    except Exception as e:
        return _line(False, "系统地址配置", f"读取失败: {type(e).__name__}: {e}")
    placeholder = "your-kingdee-host.example.com" in (base or "")
    return _line(not placeholder, "系统地址配置",
                 "未配置真实地址：设置环境变量 KINGDEE_BASE_HOST/KINGDEE_LOGIN_URL，"
                 "或在项目根创建 本地配置.ini（[kingdee] base_host=...）"
                 if placeholder else f"{base}")


def check_creds(creds_path=None):
    try:
        from app.config import DEFAULT_CREDS
        p = Path(creds_path) if creds_path else DEFAULT_CREDS
        ok = p.is_file()
        return _line(ok, "凭据文件", f"在位: {p}" if ok else f"未找到: {p}（可用 --creds 指定；分发版请按《使用前必读.txt》第 3 节把账号密码文件放到该路径）")
    except Exception as e:
        return _line(False, "凭据文件", f"{type(e).__name__}: {e}")


def check_browser():
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True)
            browser.close()
        return _line(True, "Playwright Chromium", "可启动")
    except Exception as e:
        return _line(False, "Playwright Chromium",
                     f"{type(e).__name__}: {str(e)[:160]}；请运行 python -m playwright install chromium")


def main():
    ap = argparse.ArgumentParser(description="运行环境自查（正式下载前必须执行）")
    ap.add_argument("--creds", help="凭据文件路径（默认 教程文件/账号密码.xls）")
    args = ap.parse_args()
    print("== 金蝶云凭证附件下载工具 · 运行环境自查 ==")
    print(f"目录: {ROOT}")
    ok = True
    for fn in (check_python, check_deps, check_weights, check_cpu_ocr,
               check_config, lambda: check_creds(args.creds), check_browser):
        try:
            ok = fn() and ok
        except Exception as e:
            ok = _line(False, getattr(fn, "__name__", "check"),
                       f"{type(e).__name__}: {e}") and ok
    print("\n结论:", "环境可用 ✓" if ok else "存在 FAIL，请先修复后再运行 ✗")
    print("提醒: 运行期间不要手工登录同一账号；长批次可加 --keep-alive 30。")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
