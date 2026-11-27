# -*- coding: utf-8 -*-
"""登录凭据读取：支持 教程文件/账号密码.xls 同构的 xlsx/xls/csv。

文件结构约定（与用户提供的样例一致）：
  A1=账号值, B1="账号"；A2=密码值, B2="密码"（列顺序不敏感，按标签找行）
"""
from pathlib import Path
import csv


def read_creds(path: Path | str = None) -> tuple[str, str]:
    """返回 (user, password)。支持 .xls/.xlsx/.csv。"""
    path = Path(path) if path else None
    if path is None:
        from .config import DEFAULT_CREDS
        path = DEFAULT_CREDS
    if not path.exists():
        raise FileNotFoundError(f"凭据文件不存在: {path}")
    suffix = path.suffix.lower()
    if suffix in (".xls", ".xlsx"):
        import pandas as pd
        df = pd.read_excel(path, sheet_name=0, header=None)
        user = pwd = None
        for _, row in df.iterrows():
            vals = [str(v).strip() for v in row.tolist() if str(v) != "nan"]
            if not vals:
                continue
            joined = "".join(vals)
            if "账号" in joined or "帐号" in joined or "用户" in joined:
                cand = [v for v in vals if v not in ("账号", "帐号", "用户名")]
                if cand:
                    user = cand[0]
            elif "密码" in joined:
                cand = [v for v in vals if v != "密码"]
                if cand:
                    pwd = cand[0]
        if user and pwd:
            return user, pwd
        # 无标签行时按位置取：第1行=账号 第2行=密码
        flat = [str(v).strip() for v in df.values.flatten().tolist() if str(v) != "nan"]
        if len(flat) >= 2:
            return flat[0], flat[1]
        raise ValueError(f"凭据文件格式无法识别: {path}")
    if suffix == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = [r for r in csv.reader(f) if r]
        # 必须先初始化：半标签/无标签 CSV 走到 `if user and pwd` 时才不会
        # UnboundLocalError（2026-10-24 评审 P0，此前无标签两列 CSV 完全不可用）
        user = pwd = None
        for row in rows:
            joined = "".join(row)
            if "密码" in joined:
                cand = [c.strip() for c in row if c.strip() and c.strip() != "密码"]
                if cand:
                    pwd = cand[0]
            elif ("账号" in joined) or ("帐号" in joined):
                cand = [c.strip() for c in row if c.strip() and c.strip() not in ("账号", "帐号", "用户名")]
                if cand:
                    user = cand[0]
        if user and pwd:
            return user, pwd
        flat = [c.strip() for r in rows for c in r if c.strip()]
        if len(flat) >= 2:
            return flat[0], flat[1]
        raise ValueError(f"凭据文件格式无法识别: {path}")
    raise ValueError(f"不支持的凭据文件类型: {path.suffix}")
