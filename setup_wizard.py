# -*- coding: utf-8 -*-
"""分发包环境向导：先补配置、再决策 OCR 管道，最后统一跑 selfcheck 门禁。

四步流程：
  A 系统地址（env KINGDEE_BASE_HOST/KINGDEE_LOGIN_URL 优先，其次 本地配置.ini）
  B 凭据（--creds 或默认 教程文件/账号密码.xls，同构 .xlsx/.csv）
  C OCR 管道决策（后端报告 + GPU 配置防呆 + 随包 CPU 权重校验）
  D selfcheck（python selfcheck.py，--creds 透传，退出码透传）

向导不重复实现 selfcheck 的检查项（依赖/OCR 冒烟/浏览器等），只负责把配置
写对、把缺失项一次列全。绝不打印密码明文。

用法:
    python setup_wizard.py            # 交互模式
    python setup_wizard.py --auto     # 无人值守（agent 调用；全步骤跑完再汇总）
    python setup_wizard.py --auto --host https://<内网系统域名> --skip-creds
    python setup_wizard.py --auto --gpu-python D:\\gpu_env\\Scripts\\python.exe \
        --gpu-models D:\\gpu_env\\models\\onnx_v6
"""
import argparse
import configparser
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
LOCAL_INI = ROOT / "本地配置.ini"                    # 与 app/config.py 的 LOCAL_INI 同一文件
DEFAULT_CREDS = ROOT / "教程文件" / "账号密码.xls"     # 与 app/config.py 的 DEFAULT_CREDS 同一路径
_CREDS_SUFFIXES = (".xls", ".xlsx", ".csv")          # 同构凭据文件任选其一
_MED_DET, _MED_REC = "PP-OCRv6_det_medium.onnx", "PP-OCRv6_rec_medium.onnx"
_MED_MIN_BYTES = 1024 * 1024                          # medium det/rec 防呆下限 1MiB
_HOST_PROBE = ("import sys;sys.path.insert(0,'.');"
               "import app.config as c;print(int(c.HOST_CONFIGURED))")

# 输出被管道重定向时 Windows 默认按 GBK 编码，中文/[PASS] 会 UnicodeEncodeError；
# 与 selfcheck.py 一致统一切到 UTF-8（不可编码字符降级）。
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


def _skip(name, detail=""):
    print(f"  [SKIP] {name}" + (f" — {detail}" if detail else ""))


def _ask(prompt, default=""):
    """交互输入；stdin 关闭（管道/agent）时安全返回默认值，绝不抛 EOFError。"""
    try:
        v = input(prompt).strip()
    except (EOFError, KeyboardInterrupt):
        return default
    return v or default


def _ini_get(section, key):
    """读 本地配置.ini；文件/段/键缺失或解析失败返回空串（口径同 app/config.py）。"""
    if not LOCAL_INI.is_file():
        return ""
    cp = configparser.ConfigParser()
    try:
        cp.read(LOCAL_INI, encoding="utf-8")
    except Exception:
        return ""
    return (cp.get(section, key, fallback="") or "").strip()


def _ini_update(section, updates):
    """增量编辑 本地配置.ini：读→改→写，保留其他段/键（注释会丢失，可接受）。"""
    cp = configparser.ConfigParser()
    if LOCAL_INI.is_file():
        try:
            cp.read(LOCAL_INI, encoding="utf-8")
        except Exception as e:
            return False, f"现有 本地配置.ini 解析失败（{type(e).__name__}: {e}），请手工修复后重跑"
    if not cp.has_section(section):
        cp.add_section(section)
    for k, v in updates.items():
        cp.set(section, k, v)
    try:
        with open(LOCAL_INI, "w", encoding="utf-8", newline="\n") as f:
            cp.write(f)
    except OSError as e:
        return False, f"{type(e).__name__}: {e}"
    return True, ""


def _env_host():
    return (os.environ.get("KINGDEE_BASE_HOST", "").strip()
            or os.environ.get("KINGDEE_LOGIN_URL", "").strip())


def _probe_host_configured():
    """子进程重新解析（同进程 import 缓存不会刷新）。返回 1/0，异常返回 -1。"""
    try:
        r = subprocess.run([sys.executable, "-I", "-c", _HOST_PROBE],
                           cwd=str(ROOT), capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=60)
    except Exception as e:
        return -1
    lines = [ln.strip() for ln in (r.stdout or "").splitlines() if ln.strip()]
    if lines and lines[-1] in ("0", "1"):
        return int(lines[-1])
    return -1


def step_address(host_arg, auto):
    """A 系统地址：env 优先；--host 增量写 ini 并子进程校验；未配置给两种方法。"""
    print("── A 系统地址 ──")
    env = _env_host()
    host = (host_arg or "").strip().rstrip("/")
    cur = _ini_get("kingdee", "base_host").rstrip("/")
    if not host and not auto and not env and not cur:
        host = _ask("内网系统域名（如 https://kd.example.cn，直接回车跳过）: ").rstrip("/")
    if env:
        note = "运行时以 env 为准（环境变量优先级高于 本地配置.ini）"
        if host and host != cur:
            okw, err = _ini_update("kingdee", {"base_host": host})
            if not okw:
                return _line(False, "系统地址", f"env 已设（{env}）；写 本地配置.ini 失败: {err}")
            v = _probe_host_configured()
            return _line(v == 1, "系统地址",
                         f"env 已设（{env}）；--host 已写入 本地配置.ini 且子进程校验 HOST_CONFIGURED={v}；{note}")
        return _line(True, "系统地址", f"env 已设: {env}；{note}")
    if host:
        okw, err = _ini_update("kingdee", {"base_host": host})
        if not okw:
            return _line(False, "系统地址", f"写 本地配置.ini 失败: {err}")
        v = _probe_host_configured()
        if v == 1:
            return _line(True, "系统地址", f"已写入 本地配置.ini [kingdee] base_host={host}（子进程校验通过）")
        return _line(False, "系统地址", f"已写入但子进程校验 HOST_CONFIGURED={v}，请检查 本地配置.ini 内容")
    if cur and "your-kingdee-host.example.com" not in cur:
        return _line(True, "系统地址", f"本地配置.ini [kingdee] base_host={cur}")
    _line(False, "系统地址", "未配置（当前为占位地址 your-kingdee-host.example.com）")
    print("    方式 A 环境变量（推荐）: set KINGDEE_BASE_HOST=https://<内网系统域名>")
    print('                            setx KINGDEE_BASE_HOST "https://<内网系统域名>"（Windows 持久，重开终端生效）')
    print("    方式 B 本地配置文件: 把 本地配置模板.ini 复制为 本地配置.ini 填 [kingdee] base_host；")
    print("                        或直接运行 python setup_wizard.py --host https://<内网系统域名>")
    return False


def _resolve_creds(path_arg):
    """返回 (path|None)。显式 --creds 优先；默认路径按 .xls/.xlsx/.csv 依次探测。"""
    if path_arg:
        return Path(path_arg)
    for suf in _CREDS_SUFFIXES:
        p = DEFAULT_CREDS.with_suffix(suf)
        if p.is_file():
            return p
    return None


def step_creds(creds_arg, skip):
    """B 凭据：read_creds 校验可读，只回显打码账号；--skip-creds 记 [SKIP]。"""
    print("── B 凭据 ──")
    if skip:
        _skip("凭据文件", "--skip-creds 已跳过本步；D 步 selfcheck 的「凭据文件」FAIL 属预期")
        return None
    p = _resolve_creds(creds_arg)
    if p is None:
        _line(False, "凭据文件", f"未找到: {DEFAULT_CREDS}（或同构 账号密码.xlsx/.csv）")
        print("    指引: 复制 凭据模板.csv 到安全目录填写，运行时用 --creds 指定；")
        print("          或在 教程文件/ 下创建 账号密码.xls/.xlsx/.csv（A1=账号 A2=密码，见 教程文件/放凭据到这里.txt）")
        return None
    try:
        from app.creds import read_creds
        user, _pwd = read_creds(p)   # 密码只接收不回显
    except Exception as e:
        _line(False, "凭据文件", f"{p} 读取失败: {type(e).__name__}: {e}")
        print("    指引: 按 凭据模板.csv 的「账号/密码」标签行格式重填（A1=账号 A2=密码，列序不敏感）")
        return None
    _line(True, "凭据文件", f"在位且可读: {p}；账号: {user[:4]}****")
    return p


def _gpu_paths():
    """GPU 环境路径：env GEG_OCR_GPU_PYTHON/GPU_MODELS 优先，其次 本地配置.ini [ocr]。"""
    py = (os.environ.get("GEG_OCR_GPU_PYTHON", "").strip() or _ini_get("ocr", "gpu_python"))
    md = (os.environ.get("GEG_OCR_GPU_MODELS", "").strip() or _ini_get("ocr", "gpu_models"))
    return py, md


def step_ocr(gpu_python, gpu_models, auto):
    """C OCR 管道决策：后端报告 + GPU 配置防呆 + 随包 CPU 权重校验（口径对齐 selfcheck）。"""
    print("── C OCR 管道决策 ──")
    updates = {}
    if (gpu_python or "").strip():
        updates["gpu_python"] = gpu_python.strip()
    if (gpu_models or "").strip():
        updates["gpu_models"] = gpu_models.strip()
    if updates:
        okw, err = _ini_update("ocr", updates)
        if okw:
            _line(True, "GPU 环境写入", f"已增量写入 本地配置.ini [ocr]: {', '.join(updates)}（保留其他段/键）")
        else:
            _line(False, "GPU 环境写入", f"写 本地配置.ini [ocr] 失败: {err}")
    # 所有 ini 写入完成后才 import，避免读到同进程的旧 import 缓存
    from app.ocr import (BUNDLED_MODEL_DIR, DET_NAME, MIN_DET_BYTES, MIN_REC_BYTES,
                         REC_NAME, backend_info)
    print(f"  当前后端: {backend_info()}")

    py_cfg, md_cfg = _gpu_paths()
    if py_cfg or md_cfg:
        problems = []
        if not py_cfg or not Path(py_cfg).is_file():
            problems.append(f"gpu_python 未配置或文件不存在: {py_cfg or '<未配置>'}")
        md_dir = Path(md_cfg) if md_cfg else None
        for name in (_MED_DET, _MED_REC):
            f = (md_dir / name) if md_dir else None
            if not f or not f.is_file() or f.stat().st_size < _MED_MIN_BYTES:
                problems.append(f"{name} 缺失或 <1MiB（目录: {md_cfg or '<未配置>'}）")
        if problems:
            _line(False, "GPU 环境文件", "；".join(problems), required=False)
            print("    修复指引: 核对环境变量 GEG_OCR_GPU_PYTHON/GEG_OCR_GPU_MODELS 或 本地配置.ini [ocr] 路径；")
            print("              gpu_python 须为装了 onnxruntime-gpu 的 python.exe，gpu_models 须含 medium det/rec 权重；")
            print("              不用 GPU 可清空该配置，自动走随包 CPU small 权重。")
        else:
            _line(True, "GPU 环境文件", "解释器与 medium det/rec 权重均在位（存在性+≥1MiB 防呆校验通过）")
            print("    建议: GPU 已配置（文件在位），首次 OCR 时验证，失败自动回退 CPU。")
            print("    性能参考值: GPU medium ≈0.52s/页 vs CPU small ≈1.23s/页（参考值）。")
    else:
        print("    未配置外部 GPU 环境（可选）：--gpu-python <python.exe> --gpu-models <medium 权重目录> 可提速；")
        print("    性能参考值: GPU medium ≈0.52s/页 vs CPU small ≈1.23s/页（参考值）。")

    det, rec = BUNDLED_MODEL_DIR / DET_NAME, BUNDLED_MODEL_DIR / REC_NAME

    def _ok(p, minimum):
        return p.is_file() and p.stat().st_size >= minimum

    detail = (f"det={det.stat().st_size / 1024 / 1024:.1f}MiB, "
              f"rec={rec.stat().st_size / 1024 / 1024:.1f}MiB"
              if det.exists() and rec.exists() else "models/onnx_v6 权重缺失")
    if _ok(det, MIN_DET_BYTES) and _ok(rec, MIN_REC_BYTES):
        return _line(True, "随包 CPU OCR 权重", detail)
    _line(False, "随包 CPU OCR 权重", detail + f"（需 det≥{MIN_DET_BYTES // 1024 // 1024}MiB、rec≥{MIN_REC_BYTES // 1024 // 1024}MiB）")
    cmd = f"{sys.executable} -m app.ocr --download-models"
    if auto:
        print(f"    修复命令（需联网，约 30MB）: {cmd}")
        return False
    if _ask("随包权重损坏，是否现在联网下载修复？（约 30MB）[y/N]: ", "n").lower() in ("y", "yes"):
        subprocess.run([sys.executable, "-m", "app.ocr", "--download-models"], cwd=str(ROOT))
        if _ok(det, MIN_DET_BYTES) and _ok(rec, MIN_REC_BYTES):
            return _line(True, "随包 CPU OCR 权重", "下载后复检通过")
        return _line(False, "随包 CPU OCR 权重", "下载后仍未通过，请检查网络/磁盘后重试")
    print(f"    已跳过下载。修复命令: {cmd}")
    return False


def _fail_names(text):
    """从 selfcheck 输出提取 [FAIL] 项名称（截到 “ — ” 分隔符前）。"""
    names = []
    for ln in text.splitlines():
        if "[FAIL]" not in ln:
            continue
        seg = ln.split("[FAIL]", 1)[1]
        names.append(seg.split("—", 1)[0].strip() or seg.strip())
    return names


def step_selfcheck(creds_path, skip_creds):
    """D selfcheck：--creds 透传，退出码透传；skip-creds 时凭据 FAIL 不计阻断。"""
    print("── D selfcheck 汇总门禁 ──")
    if skip_creds:
        print("  预期声明: 本轮 --skip-creds，selfcheck 的「凭据文件」项 FAIL 属预期，不计入阻断判定。")
    cmd = [sys.executable, "selfcheck.py"]
    if creds_path is not None:
        cmd += ["--creds", str(creds_path)]
    print("  运行: " + " ".join(cmd))
    try:
        r = subprocess.run(cmd, cwd=str(ROOT), capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=600)
    except subprocess.TimeoutExpired:
        return _line(False, "selfcheck 结论", "运行超时（>600s）")
    print((r.stdout or "").rstrip())
    if r.stderr and r.stderr.strip():
        print(r.stderr.rstrip())
    fails = _fail_names(r.stdout or "")
    blocked = [n for n in fails if not (skip_creds and "凭据文件" in n)]
    if r.returncode == 0:
        return _line(True, "selfcheck 结论", "环境可用 ✓（退出码 0）")
    if skip_creds and r.returncode == 1 and fails and not blocked:
        return _line(True, "selfcheck 结论",
                     f"退出码 1，FAIL 仅剩已声明预期的「凭据文件」项 → 按通过处理")
    return _line(False, "selfcheck 结论",
                 f"退出码 {r.returncode}；阻断项: {'、'.join(blocked) if blocked else '（无 [FAIL] 行，selfcheck 异常退出，见上方输出）'}")


def main():
    ap = argparse.ArgumentParser(
        description="分发包环境向导：配置系统地址/凭据/OCR 管道，最后统一跑 selfcheck 门禁",
        epilog="示例: python setup_wizard.py --auto --host https://<内网系统域名> --skip-creds")
    ap.add_argument("--auto", action="store_true",
                    help="无人值守模式（agent 调用）：不交互询问，全步骤跑完再汇总缺失清单")
    ap.add_argument("--host", help="写入 本地配置.ini [kingdee] base_host（增量编辑，保留其他段）")
    ap.add_argument("--creds", help="凭据文件路径（默认 教程文件/账号密码.xls，同构 .xlsx/.csv 均可）")
    ap.add_argument("--gpu-python", help="写入 本地配置.ini [ocr] gpu_python（外部 GPU 环境的 python.exe）")
    ap.add_argument("--gpu-models", help="写入 本地配置.ini [ocr] gpu_models（PP-OCRv6 medium 权重目录）")
    ap.add_argument("--skip-creds", action="store_true",
                    help="跳过凭据步；D 步 selfcheck 的凭据项 FAIL 将声明为预期、不计阻断")
    args = ap.parse_args()

    print("== 金蝶云凭证附件下载工具 · 分发包环境向导 ==")
    print(f"目录: {ROOT}")
    missing = []
    if not step_address(args.host, args.auto):
        missing.append("系统地址（env KINGDEE_BASE_HOST 或 本地配置.ini [kingdee] base_host）")
    creds_path = step_creds(args.creds, args.skip_creds)
    if creds_path is None and not args.skip_creds:
        missing.append("凭据文件（教程文件/账号密码.xls 或 --creds 指定）")
    step_ocr(args.gpu_python, args.gpu_models, args.auto)   # C 步问题会体现在 D 步 selfcheck
    ok = step_selfcheck(None if args.skip_creds else (Path(args.creds) if args.creds else creds_path),
                        args.skip_creds)

    print("\n== 向导汇总 ==")
    for m in missing:
        print(f"  缺失: {m}")
    if not missing:
        print("  配置项无缺失")
    print("结论:", "selfcheck 通过，环境就绪 ✓" if ok else "存在未完成项，请按上面指引补配置后重跑 ✗")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
