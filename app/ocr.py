# -*- coding: utf-8 -*-
"""本地离线 OCR（票据编号提取）。

后端优先级：
1. **GPU medium（推荐）**：检测外部 GPU 环境（GEG_OCR_GPU_PYTHON/GPU_MODELS
   或 本地配置.ini [ocr]；onnxruntime-gpu + PP-OCRv6 medium），以常驻子进程
   方式运行（模型只加载一次），适合批量/高并发；未配置时自动跳过。
2. **CPU small**：按以下顺序解析
   `GEG_OCR_MODELS`（环境变量）→ `models/onnx_v6/`（项目自带，bundled）
   → 外部 MinerU 目录（external）→ rapidocr 自带模型（builtin）。
3. 随分发版自带 bundled small 权重；新机器无需外部模型即可开箱运行。

环境变量：
  GEG_OCR_DEVICE=auto|gpu|cpu     默认 auto（有 GPU 环境就用 GPU）
  GEG_OCR_GPU_PYTHON=<python.exe> GPU 环境解释器
  GEG_OCR_GPU_MODELS=<dir>        medium det/rec 权重目录
  GEG_OCR_MODELS=<dir>            CPU small 权重目录（最高优先级）
  GEG_OCR_EXTERNAL_MODELS=<dir>   外部 MinerU 权重目录（bundled 之后）
  GEG_OCR_MODEL_URL=<zip>         在线下载 zip 地址（覆盖默认直链）
  GEG_OCR_DET_URL / GEG_OCR_REC_URL  分别覆盖 det/rec 直链

用法：
  python -m app.ocr --info                    # 打印当前后端/权重级别
  python -m app.ocr --download-models [--force]  # 下载 small 权重到 models/onnx_v6/
  python -m app.ocr <回单.pdf|图片>            # OCR 并提取回单号/发票号
"""
import atexit
import base64
import io
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
from concurrent.futures import TimeoutError as FuturesTimeout
from pathlib import Path


def _env_int(name: str, default: int) -> int:
    try:
        v = int(str(os.environ.get(name, "")).strip())
        return v if v > 0 else default
    except (TypeError, ValueError):
        return default

from .config import OCR_EXTERNAL_MODELS, OCR_GPU_MODELS, OCR_GPU_PYTHON

_ENGINE = None
_GPU_LOCK = threading.Lock()
_GPU = {
    "proc": None, "queue": None, "state": "uninit",   # uninit/starting/ready/failed
    "seq": 0, "error": "", "warned": False,
    "timeouts": 0,          # 连续页级超时计数（≥3 判真退化，永久回退 CPU）
}

WORKER = Path(__file__).with_name("ocr_gpu_worker.py")
# 页级超时（批次17）：GPU 90s（正常页秒级）；CPU 300s（小模型正常页秒级、
# 密集表格分钟级，退化页 20 分钟级——超时即跳过该页，绝不拖死整批）
GPU_PAGE_TIMEOUT_S = _env_int("GEG_OCR_GPU_PAGE_TIMEOUT", 90)
CPU_PAGE_TIMEOUT_S = _env_int("GEG_OCR_CPU_PAGE_TIMEOUT", 300)
_GPU_PY_CFG = os.environ.get("GEG_OCR_GPU_PYTHON", "").strip() or OCR_GPU_PYTHON
_GPU_MD_CFG = os.environ.get("GEG_OCR_GPU_MODELS", "").strip() or OCR_GPU_MODELS
GPU_PYTHON = Path(_GPU_PY_CFG) if _GPU_PY_CFG else Path(
    "<GPU 未配置：GEG_OCR_GPU_PYTHON 或 本地配置.ini [ocr] gpu_python>")
GPU_MODELS = Path(_GPU_MD_CFG) if _GPU_MD_CFG else Path(
    "<GPU 未配置：GEG_OCR_GPU_MODELS 或 本地配置.ini [ocr] gpu_models>")
OCR_DEVICE = os.environ.get("GEG_OCR_DEVICE", "auto").strip().lower()

# CPU small 权重解析顺序：环境变量 → 项目自带 → 外部 MinerU → rapidocr 内置
BASE_DIR = Path(__file__).resolve().parent.parent
BUNDLED_MODEL_DIR = BASE_DIR / "models" / "onnx_v6"
DET_NAME = "PP-OCRv6_det_small.onnx"
REC_NAME = "PP-OCRv6_rec_small.onnx"
_ENV_MODEL_RAW = os.environ.get("GEG_OCR_MODELS", "").strip()
ENV_MODEL_DIR = Path(_ENV_MODEL_RAW) if _ENV_MODEL_RAW else None
_EXT_CFG = os.environ.get("GEG_OCR_EXTERNAL_MODELS", "").strip() or OCR_EXTERNAL_MODELS
EXTERNAL_MODEL_DIR = Path(_EXT_CFG) if _EXT_CFG else None

# 在线下载（默认 ModelScope 直链；GEG_OCR_MODEL_URL 可改为 zip 地址）
DEFAULT_DET_URL = ("https://modelscope.cn/models/RapidAI/RapidOCR/resolve/"
                   "master/onnx/PP-OCRv6/det/PP-OCRv6_det_small.onnx")
DEFAULT_REC_URL = ("https://modelscope.cn/models/RapidAI/RapidOCR/resolve/"
                   "master/onnx/PP-OCRv6/rec/PP-OCRv6_rec_small.onnx")
MIN_DET_BYTES = 5 * 1024 * 1024
MIN_REC_BYTES = 10 * 1024 * 1024

RECEIPT_LABEL = r"(?:回单编号|电子回单号|回单号)"
RECEIPT_FLOW_LABEL = r"(?:交易流水号|缴款书交易流水号|业务流水号|流水号)"
# 银行编号常含字母（合成示例：650616147I77IHJXK3S、2200000127ZX7K4UUC5），
# 只允许数字会把流水号截断成前 9~10 位（2026-10-26 批次10/11 实证）。
_NO_TOKEN = r"([0-9A-Za-z]{6,40})"
RECEIPT_PATTERNS = [
    # 优先级①：回单编号（银行回单上最权威的编号）
    RECEIPT_LABEL + r"\s*[:：]?\s*" + _NO_TOKEN,
    # 优先级②：交易流水号/缴款书交易流水号等
    RECEIPT_FLOW_LABEL + r"\s*[:：]?\s*" + _NO_TOKEN,
    r"NO[.．:：]?\s*" + _NO_TOKEN,
]


def _clean_receipt_no(v: str) -> str:
    """编号清洗：去空白/首尾标点；必须含数字；全 X/星号（脱敏）丢弃。"""
    s = re.sub(r"\s+", "", v or "").strip(".,;:，。；：、-_")
    if not s or not re.search(r"\d", s):
        return ""
    if re.fullmatch(r"[Xx*]+", s):
        return ""
    return s
INVOICE_PATTERNS = [
    r"(?:发票号码|发票号)\s*[:：]?\s*([0-9]{8,})",
    r"NO[.．:：]?\s*([0-9]{8,})",
]


def _cpu_model_candidates():
    """(level, dir)：env 与 external 都归入输出级别 external。"""
    if ENV_MODEL_DIR is not None:
        yield "external", ENV_MODEL_DIR
    yield "bundled", BUNDLED_MODEL_DIR
    yield "external", EXTERNAL_MODEL_DIR


def resolve_cpu_models():
    """返回 (level, dir|None)；level ∈ bundled/external/builtin。"""
    for level, d in _cpu_model_candidates():
        if (d / DET_NAME).is_file() and (d / REC_NAME).is_file():
            return level, d
    return "builtin", None


def _cpu_models_exist() -> bool:
    return resolve_cpu_models()[0] != "builtin"


def _gpu_configured() -> bool:
    if OCR_DEVICE in ("cpu", "off", "0", "false"):
        return False
    return (WORKER.is_file() and GPU_PYTHON.is_file()
            and (GPU_MODELS / "PP-OCRv6_det_medium.onnx").is_file()
            and (GPU_MODELS / "PP-OCRv6_rec_medium.onnx").is_file())


def backend_info() -> str:
    """不启动 OCR，仅报告将使用的后端（gpu-medium/bundled/external/builtin）。"""
    if _GPU["state"] == "ready":
        return f"gpu-medium（CUDA，常驻子进程；{GPU_MODELS}）"
    if _GPU["state"] == "uninit" and _gpu_configured():
        return f"gpu-medium（已配置，首次 OCR 时启动；{GPU_MODELS}）"
    level, d = resolve_cpu_models()
    gpu_note = ""
    if _GPU["state"] == "failed":
        gpu_note = f"；GPU 不可用已回退: {_GPU['error'][:80]}"
    if level == "bundled":
        return f"bundled（CPU small，项目自带；{d}）{gpu_note}"
    if level == "external":
        src = f"GEG_OCR_MODELS={d}" if ENV_MODEL_DIR and d == ENV_MODEL_DIR \
            else f"外部 MinerU：{d}"
        return f"external（CPU small，{src}）{gpu_note}"
    return f"builtin（rapidocr 自带模型）{gpu_note}"


def _warn_gpu_once(msg: str):
    if not _GPU["warned"]:
        _GPU["warned"] = True
        print(f"[OCR] {msg}，回退 CPU", file=sys.stderr, flush=True)


def _start_gpu_worker() -> bool:
    """启动并握手常驻 GPU worker；失败后本进程不再重试。"""
    if _GPU["state"] == "ready":
        return True
    if _GPU["state"] == "failed":
        return False
    with _GPU_LOCK:
        if _GPU["state"] == "ready":
            return True
        if _GPU["state"] == "failed":
            return False
        _GPU["state"] = "starting"
        proc = None
        try:
            creationflags = 0
            if os.name == "nt":
                creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            proc = subprocess.Popen(
                [str(GPU_PYTHON), str(WORKER), "--models", str(GPU_MODELS)],
                stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL, text=True, encoding="utf-8",
                bufsize=1, creationflags=creationflags)
            q = queue.Queue()

            def _reader():
                try:
                    for line in proc.stdout:
                        line = line.strip()
                        if not line:
                            continue
                        try:
                            q.put(json.loads(line))
                        except ValueError:
                            continue          # 非协议噪声
                finally:
                    q.put(None)               # EOF 哨兵

            threading.Thread(target=_reader, daemon=True,
                             name="ocr-gpu-reader").start()
            _GPU.update(proc=proc, queue=q)
            msg = q.get(timeout=45)
            if not msg or msg.get("event") != "ready":
                raise RuntimeError((msg or {}).get("error") or "worker 未就绪")
            if not msg.get("cuda"):
                raise RuntimeError("GPU worker 未启用 CUDA（检查 NVIDIA 驱动/onnxruntime-gpu DLL）")
            _GPU["state"] = "ready"
            _GPU["error"] = ""
            return True
        except Exception as e:
            _GPU["state"] = "failed"
            _GPU["error"] = f"{type(e).__name__}: {e}"
            try:
                if proc is not None:
                    proc.kill()
            except Exception:
                pass
            _warn_gpu_once(f"GPU OCR 初始化失败（{_GPU['error']}）")
            return False


class PageOcrTimeout(RuntimeError):
    """单页 OCR 超时（GPU 90s / CPU 页级熔断）。

    批次17：退化推理页 GPU 90s 超时后按旧逻辑回退 CPU 同页推理要 20 分钟级；
    现在该类页面整页跳过（调用方按超时标记，不再烧 CPU）。
    """


def _gpu_note_page_failure(kind: str) -> bool:
    """页级失败后的处置：杀 worker；超时类允许重启（连续 ≥3 次才永久回退）。

    返回 True=允许下次重启（state 回 uninit），False=已永久 failed。
    """
    try:
        _GPU["proc"].kill()
    except Exception:
        pass
    if kind == "timeout":
        _GPU["timeouts"] += 1
        if _GPU["timeouts"] >= 3:
            _GPU["state"] = "failed"
            _GPU["error"] = f"连续 {_GPU['timeouts']} 次页级超时（模型退化）"
            _warn_gpu_once(f"GPU OCR {_GPU['error']}，本进程改用 CPU")
            return False
        _GPU["state"] = "uninit"      # 重启 worker 后再试
        print(f"[OCR] GPU 单页超时（第 {_GPU['timeouts']}/3 次），重启 worker 后继续；"
              "该页跳过不回退 CPU", file=sys.stderr, flush=True)
        return True
    _GPU["state"] = "failed"
    _GPU["error"] = kind
    _warn_gpu_once(f"GPU OCR 推理失败（{kind}），回退 CPU")
    return False


def _gpu_ocr_items(png: bytes):
    """交给常驻 GPU worker；失败返回 None（由调用方回退 CPU），
    页级超时抛 PageOcrTimeout（调用方跳过该页，禁止 CPU 兜底）。"""
    if not _start_gpu_worker():
        return None
    with _GPU_LOCK:
        if _GPU["state"] != "ready":
            return None
        _GPU["seq"] += 1
        rid = _GPU["seq"]
        req = {"id": rid, "op": "recognize",
               "image_b64": base64.b64encode(png).decode("ascii"), "dpi": 200}
        try:
            _GPU["proc"].stdin.write(json.dumps(req, ensure_ascii=True) + "\n")
            _GPU["proc"].stdin.flush()
            deadline = time.time() + GPU_PAGE_TIMEOUT_S
            while True:
                remain = deadline - time.time()
                if remain <= 0:
                    raise TimeoutError("GPU OCR 单页超时")
                msg = _GPU["queue"].get(timeout=remain)
                if msg is None:
                    raise RuntimeError("GPU worker 已退出")
                if msg.get("id") != rid:
                    continue
                if not msg.get("ok"):
                    raise RuntimeError(msg.get("error") or "GPU OCR 失败")
                _GPU["timeouts"] = 0        # 成功一页即清零连续超时计数
                return [{"text": str(x.get("text") or ""),
                         "score": float(x.get("score") or 0.0),
                         "poly": x.get("poly") or []}
                        for x in (msg.get("lines") or []) if x.get("text")]
        except TimeoutError:
            _gpu_note_page_failure("timeout")
            raise PageOcrTimeout(
                f"GPU OCR 单页超时（>{GPU_PAGE_TIMEOUT_S}s，退化推理页，跳过不回退 CPU）")
        except Exception as e:
            _gpu_note_page_failure(f"{type(e).__name__}: {e}")
            return None


def _shutdown_gpu():
    proc = _GPU.get("proc")
    if not proc:
        return
    try:
        if proc.stdin:
            proc.stdin.close()
    except Exception:
        pass
    try:
        proc.wait(timeout=3)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


atexit.register(_shutdown_gpu)


def _engine():
    """CPU 引擎（解析顺序：env → bundled → external → rapidocr 内置）。"""
    global _ENGINE
    if _ENGINE is not None:
        return _ENGINE
    from rapidocr_onnxruntime import RapidOCR
    level, model_dir = resolve_cpu_models()
    try:
        if level != "builtin" and model_dir is not None:
            _ENGINE = RapidOCR(
                det_model_path=str(model_dir / DET_NAME),
                rec_model_path=str(model_dir / REC_NAME),
                cls_model_path=None, use_cls=False)
        else:
            _ENGINE = RapidOCR()
    except Exception:
        _ENGINE = RapidOCR()
    return _ENGINE


def _norm_items(res):
    """RapidOCR 结果统一为 [{text, score, poly}]（兼容 list/dict 两种输出）。"""
    out = []
    for item in res or []:
        if isinstance(item, dict):
            text = item.get("text")
            score = item.get("score", 0)
            poly = item.get("poly") or item.get("box") or []
        elif isinstance(item, (list, tuple)) and len(item) >= 3:
            poly, text, score = item[0], item[1], item[2]
        else:
            continue
        text = str(text or "").strip()
        if text:
            out.append({"text": text, "score": float(score or 0), "poly": poly})
    return out


def assemble_text(items, min_score=0.35):
    """OCR 碎片 → 按视觉行聚类、列内按 x 排序的文本（复用 MinerU 实践）。"""
    lines = []
    for it in items or []:
        poly = it.get("poly") or []
        flat = [p for pt in poly for p in (pt if isinstance(pt, (list, tuple)) else (pt,))]
        if len(flat) < 4:
            continue
        xs, ys = flat[0::2], flat[1::2]
        text = str(it.get("text") or "").strip()
        score = float(it.get("score") or 0.0)
        if text and score >= min_score:
            lines.append((min(ys), min(xs), max(ys), max(xs), text))
    if not lines:
        return ""
    lines.sort(key=lambda l: (l[0], l[1]))
    rows = []
    for top, x0, bottom, _x1, text in lines:
        if rows:
            r = rows[-1]
            overlap = min(r["bottom"], bottom) - max(r["top"], top)
            height = max(1e-6, bottom - top)
            if overlap / height >= 0.45:
                r["top"] = min(r["top"], top)
                r["bottom"] = max(r["bottom"], bottom)
                r["cells"].append((x0, text))
                continue
        rows.append({"top": top, "bottom": bottom, "cells": [(x0, text)]})
    return "\n".join(" ".join(t for _, t in sorted(r["cells"])) for r in rows)


def ocr_pil(img):
    """PIL.Image → 规范化 OCR 项（CPU 路径）。"""
    import numpy as np
    res, _elapse = _engine()(np.array(img.convert("RGB")))
    return _norm_items(res)


_CPU_POOL = None


def _cpu_ocr_with_timeout(data: bytes):
    """CPU 路径页级熔断：线程池提交 + 超时放弃。

    onnxruntime 推理释放 GIL，卡死的推理线程不阻塞主线程——超时后放弃该页
    （线程遗留为 daemon，数量以卡死页数为限）。批次17：同页 CPU 推理 20 分钟级。
    """
    global _CPU_POOL
    from concurrent.futures import ThreadPoolExecutor
    from PIL import Image
    if _CPU_POOL is None:
        _CPU_POOL = ThreadPoolExecutor(max_workers=4, thread_name_prefix="ocr-cpu")

    def _run():
        return ocr_pil(Image.open(io.BytesIO(data)))

    try:
        return _CPU_POOL.submit(_run).result(timeout=CPU_PAGE_TIMEOUT_S)
    except FuturesTimeout:
        raise PageOcrTimeout(
            f"CPU OCR 单页超时（>{CPU_PAGE_TIMEOUT_S}s，跳过该页）")


def ocr_image_bytes(data: bytes):
    """图片字节 → OCR 项。GPU 失败回退 CPU；页级超时抛 PageOcrTimeout。

    批次17 定稿口径：GPU 已超时的**退化推理页不回退 CPU**（同页 CPU 要 20
    分钟级），整页跳过由调用方标记；CPU 自身也有页级熔断。
    """
    if _gpu_configured():
        items = _gpu_ocr_items(data)     # 页级超时抛 PageOcrTimeout（不吞）
        if items is not None:
            return items
    return _cpu_ocr_with_timeout(data)


def pdf_text(data: bytes) -> str:
    try:
        import pymupdf
        doc = pymupdf.open(stream=data, filetype="pdf")
        try:
            return "\n".join(page.get_text() for page in doc)
        finally:
            doc.close()
    except Exception:
        return ""


def render_pdf_pages(data: bytes, dpi: int = 200, max_pages: int = 20):
    """图片型 PDF → PNG 字节列表（pymupdf，150~200 DPI 足够票据识别）。"""
    import pymupdf
    doc = pymupdf.open(stream=data, filetype="pdf")
    scale = float(dpi) / 72.0
    out = []
    try:
        for i, page in enumerate(doc):
            if i >= max_pages:
                break
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
            out.append(pix.tobytes("png"))
    finally:
        doc.close()
    return out


def ocr_document_bytes(data: bytes):
    """图片字节直接 OCR；PDF 先抽文本层，无文本再渲染 OCR。返回 (items, text, source)。"""
    text = pdf_text(data) if data[:4] == b"%PDF" else ""
    if len(text.strip()) >= 20:
        return [], text, "text"
    pages = render_pdf_pages(data) if data[:4] == b"%PDF" else [data]
    items = []
    for png in pages:
        try:
            items.extend(ocr_image_bytes(png))
        except Exception:
            continue
    source = ("ocr-gpu" if _GPU["state"] == "ready"
              else f"ocr-{resolve_cpu_models()[0]}")
    return items, assemble_text(items), source


def _search(patterns, text):
    for pat in patterns:
        m = re.search(pat, text, re.I)
        if m:
            return m.group(1)
    return None


def _receipt_fallback(text):
    """无标签时：优先取带前导 0 的 10+ 位流水号，避免账号/金额误判。"""
    cands = re.findall(r"\b0\d{7,}\b", text)
    if cands:
        return max(cands, key=len)
    return None


def ocr_document_pages(data: bytes):
    """逐页 OCR；文本层 PDF 直接返回整页文本。返回 (list[text], source)。"""
    if data[:4] == b"%PDF":
        text = pdf_text(data)
        if len(text.strip()) >= 20:
            return [text], "text"
        pages = render_pdf_pages(data)
    else:
        pages = [data]
    texts = []
    for png in pages:
        try:
            texts.append(assemble_text(ocr_image_bytes(png)))
        except Exception:
            texts.append("")
    source = ("ocr-gpu" if _GPU["state"] == "ready"
              else f"ocr-{resolve_cpu_models()[0]}")
    return texts, source


def _receipt_numbers_from_text(text: str):
    """按优先级取回单号：回单编号 > 交易流水号 > NO.xxx（同类可取多个）。

    编号可含字母（银行流水号）；清洗后去重，保持出现顺序。
    """
    for pat in RECEIPT_PATTERNS:
        vals = [_clean_receipt_no(v) for v in re.findall(pat, text or "", re.I)]
        vals = [v for v in vals if v]
        if vals:
            out = []
            for v in vals:
                if v not in out:
                    out.append(v)
            return out
    return []


def extract_receipt_nos(data: bytes):
    """从回单 PDF/图片提取全部回单号（多页多回单）。返回 (list[str], source)。"""
    try:
        texts, source = ocr_document_pages(data)
        nums = []
        for t in texts:
            for v in _receipt_numbers_from_text(t):
                if v not in nums:
                    nums.append(v)
        if not nums:
            no = _receipt_fallback("\n".join(texts))
            if no:
                nums = [no]
        return nums, source
    except Exception:
        return [], "error"


def extract_receipt_no(data: bytes):
    """兼容旧调用：返回第一个回单号。"""
    nums, source = extract_receipt_nos(data)
    return (nums[0], source) if nums else (None, source)


def extract_invoice_no(data: bytes):
    """从发票 PDF/图片提取发票号（图片型发票兜底；OFD 优先用文件名）。"""
    try:
        items, text, source = ocr_document_bytes(data)
        no = _search(INVOICE_PATTERNS, text)
        if not no:
            cands = re.findall(r"\b\d{20}\b", text)
            no = cands[0] if cands else None
        return (no, source) if no else (None, source)
    except Exception:
        return None, "error"


def _download_file(url: str, dest: Path, force: bool = False):
    """HTTP 下载到 dest（临时 .part + 原子替换）。"""
    import requests
    try:
        from urllib3.exceptions import InsecureRequestWarning
        requests.packages.urllib3.disable_warnings(InsecureRequestWarning)
    except Exception:
        pass
    if dest.exists() and not force:
        print(f"已存在，跳过: {dest}")
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(dest.name + ".part")
    print(f"下载: {url}")
    with requests.get(url, stream=True, timeout=180, verify=False) as r:
        r.raise_for_status()
        total = int(r.headers.get("content-length") or 0)
        done = 0
        with open(tmp, "wb") as f:
            for chunk in r.iter_content(1 << 20):
                if chunk:
                    f.write(chunk)
                    done += len(chunk)
        if total and done != total:
            try:
                tmp.unlink()
            except OSError:
                pass
            raise RuntimeError(f"下载不完整: {done}/{total} 字节")
    tmp.replace(dest)
    print(f"  -> {dest}（{dest.stat().st_size / 1024 / 1024:.1f} MiB）")


def _download_zip(url: str, target: Path):
    """zip 内查找 det/rec 两个权重并解到 target 根目录。"""
    import tempfile
    import zipfile
    with tempfile.TemporaryDirectory(prefix="geg_ocr_models_") as td:
        zp = Path(td) / "models.zip"
        _download_file(url, zp, force=True)
        with zipfile.ZipFile(zp) as z:
            hits = {name: [n for n in z.namelist() if n.endswith(name)]
                    for name in (DET_NAME, REC_NAME)}
            missing = [name for name, found in hits.items() if not found]
            if missing:
                raise RuntimeError(f"zip 内缺少权重: {missing}")
            for name, found in hits.items():
                (target / name).write_bytes(z.read(found[0]))


def download_models(force: bool = False) -> int:
    """下载/修复 bundled small 权重到 models/onnx_v6/。"""
    target = BUNDLED_MODEL_DIR
    det, rec = target / DET_NAME, target / REC_NAME

    def _ok(p: Path, minimum: int) -> bool:
        return p.is_file() and p.stat().st_size >= minimum

    if not force and _ok(det, MIN_DET_BYTES) and _ok(rec, MIN_REC_BYTES):
        print(f"bundled 权重已存在: {target}")
        print(f"  {DET_NAME}: {det.stat().st_size / 1024 / 1024:.1f} MiB")
        print(f"  {REC_NAME}: {rec.stat().st_size / 1024 / 1024:.1f} MiB")
        print("如需重新下载: python -m app.ocr --download-models --force")
        print("当前后端:", backend_info())
        return 0

    target.mkdir(parents=True, exist_ok=True)
    zip_url = os.environ.get("GEG_OCR_MODEL_URL", "").strip()
    try:
        if zip_url:
            print(f"从 zip 下载权重: {zip_url}")
            _download_zip(zip_url, target)
        else:
            det_url = os.environ.get("GEG_OCR_DET_URL", DEFAULT_DET_URL).strip() or DEFAULT_DET_URL
            rec_url = os.environ.get("GEG_OCR_REC_URL", DEFAULT_REC_URL).strip() or DEFAULT_REC_URL
            print("从 ModelScope 下载 PP-OCRv6 small（约 30MB）…")
            _download_file(det_url, det, force=True)
            _download_file(rec_url, rec, force=True)
    except Exception as e:
        print(f"权重下载失败: {type(e).__name__}: {e}", file=sys.stderr)
        return 1

    bad = []
    if not _ok(det, MIN_DET_BYTES):
        bad.append(f"{DET_NAME} 缺失或过小")
    if not _ok(rec, MIN_REC_BYTES):
        bad.append(f"{REC_NAME} 缺失或过小")
    if bad:
        for p, minimum in ((det, MIN_DET_BYTES), (rec, MIN_REC_BYTES)):
            if p.exists() and p.stat().st_size < minimum:
                try:
                    p.unlink()
                except OSError:
                    pass
        print("权重校验失败: " + "；".join(bad), file=sys.stderr)
        return 1

    print(f"下载完成: {target}")
    print(f"  {DET_NAME}: {det.stat().st_size / 1024 / 1024:.1f} MiB")
    print(f"  {REC_NAME}: {rec.stat().st_size / 1024 / 1024:.1f} MiB")
    print("当前后端:", backend_info())
    return 0


def main():
    args = sys.argv[1:]
    if "--download-models" in args:
        return download_models(force="--force" in args)
    if "--info" in args:
        print(backend_info())
        return 0
    files = [a for a in args if not a.startswith("--")]
    if not files:
        print("用法: python -m app.ocr --info | --download-models [--force] | <回单.pdf|图片>")
        return 1
    data = Path(files[0]).read_bytes()
    items, text, source = ocr_document_bytes(data)
    print("backend:", backend_info())
    print("source:", source, "items:", len(items))
    print(text[:2000])
    print("receipt_no:", extract_receipt_no(data))
    print("invoice_no:", extract_invoice_no(data))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
