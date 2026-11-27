# -*- coding: utf-8 -*-
"""回单命名方案：voucher（按凭证号）/ docno（按真实回单号）。

发票固定 NO.<发票号>，不受此开关影响（见 task.py 发票保存段）。
旧取值 phase1/phase2 保留为别名，读取后映射到新值；不再作为新任务的默认。
"""
import sys

DEFAULT_NAMING = "voucher"
VALID_NAMING = ("voucher", "docno")
ALIASES = {"phase1": "voucher", "phase2": "docno"}
LABELS = {
    "voucher": "回单按凭证号编号命名（凭证号 回单N）；发票固定 NO.发票号",
    "docno": "回单按真实单据号命名（回单NO.回单号）；发票固定 NO.发票号",
}


def normalize_naming(value, warn=True):
    """规范化命名方案；旧别名映射并（可选）打印一行弃用提示。"""
    v = str(value or "").strip().lower()
    if not v:
        return DEFAULT_NAMING
    if v in ALIASES:
        new = ALIASES[v]
        if warn:
            print(f"[提示] --naming {v} 为旧取值，已映射为 {new}；"
                  f"{new} = {LABELS[new]}", file=sys.stderr, flush=True)
        return new
    if v in VALID_NAMING:
        return v
    raise ValueError(f"未知命名方案: {value!r}（可选 voucher / docno；"
                     f"旧别名 phase1 / phase2）")
