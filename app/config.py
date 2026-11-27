# -*- coding: utf-8 -*-
"""全局配置与路径常量（机器无关：内网地址/本机路径不入仓库、不进分发版）。

系统地址解析顺序：
  1. 环境变量 KINGDEE_BASE_HOST / KINGDEE_LOGIN_URL
  2. 项目根 本地配置.ini 的 [kingdee] base_host / login_url
  3. 都未配置 → 占位符地址；selfcheck.py 与 `app.cli check` 会拦截并给出配置指引

本地配置.ini 不进 git、不进分发版（.gitignore 已排除），可参考 本地配置模板.ini：
  [kingdee]
  base_host = https://<内网系统域名>

  [template]
  default_org = 板块名或公司名        ; 模板预填的核算组织范围（可空）

  [ocr]
  gpu_python = D:\\path\\gpu_env\\Scripts\\python.exe   ; 可选，外部 GPU 环境
  gpu_models = D:\\path\\gpu_env\\models\\onnx_v6        ; 可选
"""
import configparser
import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
PROFILE_DIR = BASE_DIR / "app" / "profile"          # 引擎专用 Chromium 持久化目录
OUTPUT_DIR = BASE_DIR / "output"                     # 任务输出根
LOG_DIR = BASE_DIR / "output" / "_logs"              # 运行日志
TEMPLATE_PATH = BASE_DIR / "抽凭任务模板.xlsx"        # 生成的输入模板
DEFAULT_CREDS = BASE_DIR / "教程文件" / "账号密码.xls"  # 默认凭据文件
LOCAL_INI = BASE_DIR / "本地配置.ini"                 # 本机私有配置（不入库/不分发）

_PLACEHOLDER_BASE = "https://your-kingdee-host.example.com"


def _ini_get(section: str, key: str) -> str:
    """读 本地配置.ini；文件/段/键缺失返回空串。"""
    if not LOCAL_INI.is_file():
        return ""
    cp = configparser.ConfigParser()
    try:
        cp.read(LOCAL_INI, encoding="utf-8")
    except Exception:
        return ""
    return (cp.get(section, key, fallback="") or "").strip()


_env_base = os.environ.get("KINGDEE_BASE_HOST", "").strip().rstrip("/")
_env_login = os.environ.get("KINGDEE_LOGIN_URL", "").strip()
_ini_base = _ini_get("kingdee", "base_host").rstrip("/")
_ini_login = _ini_get("kingdee", "login_url")

if _env_login or _ini_login:
    LOGIN_URL = _env_login or _ini_login
elif _env_base or _ini_base:
    LOGIN_URL = (_env_base or _ini_base) + "/ierp/login.html"
else:
    LOGIN_URL = _PLACEHOLDER_BASE + "/ierp/login.html"
BASE_HOST = LOGIN_URL.split("/ierp/")[0]
HOST_CONFIGURED = BASE_HOST != _PLACEHOLDER_BASE

# 模板默认核算组织范围：环境变量 KINGDEE_DEFAULT_ORG → ini [template] default_org → 空
DEFAULT_ORG = (os.environ.get("KINGDEE_DEFAULT_ORG", "").strip()
               or _ini_get("template", "default_org"))

# OCR 外部 GPU 环境：环境变量优先，其次 ini [ocr]；都未配置则仅 CPU 路线
OCR_GPU_PYTHON = (os.environ.get("GEG_OCR_GPU_PYTHON", "").strip()
                  or _ini_get("ocr", "gpu_python"))
OCR_GPU_MODELS = (os.environ.get("GEG_OCR_GPU_MODELS", "").strip()
                  or _ini_get("ocr", "gpu_models"))
# CPU 链 external 层：外部 MinerU 等模型目录（可选；env → ini [ocr] external_models）
OCR_EXTERNAL_MODELS = (os.environ.get("GEG_OCR_EXTERNAL_MODELS", "").strip()
                       or _ini_get("ocr", "external_models"))


def _env_int(name: str, default: int) -> int:
    try:
        v = int(str(os.environ.get(name, "")).strip())
        return v if v > 0 else default
    except (TypeError, ValueError):
        return default


# 页内下载熔断（批次14 A：VPN 卡死时单文件挂起 45 分钟，拖死整个 worker）
#  - DL_IDLE_S  连续 N 秒没有新字节 → 判停滞并中止（大文件只要还在出数据就不会触发）
#  - DL_TOTAL_S 单个文件总时长兜底
DL_IDLE_S = _env_int("KINGDEE_DL_IDLE_S", 180)
DL_TOTAL_S = _env_int("KINGDEE_DL_TOTAL_S", 1800)
# API 求值（POST loadData 等求文本）总时长兜底（批次15 A：evaluate 无超时保护，
# w0 在一次 API 求值里挂死 20 分钟）。正常 loadData 均 < 10s，60s 足够宽。
API_TIMEOUT_S = _env_int("KINGDEE_API_TIMEOUT_S", 60)

# 凭证列表工作台快捷项 id（打开凭证列表入口）
WORKBENCH_VOUCHER_ID = "KDEHKIRNBLG"

# 文件命名规范（对应教程）
NAMING = {
    "invoice": "{voucher} 发票{n}{ext}",
    "receipt": "{voucher} 回单{n}{ext}",
    "source":  "{voucher}-{sn} {source}-{filename}",
}
