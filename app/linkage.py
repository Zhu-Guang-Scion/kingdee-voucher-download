# -*- coding: utf-8 -*-
"""抽凭下载 → 收入合同检查 联动（抽凭任务模板 Sheet1 开关驱动）。

抽凭任务模板 Sheet1 新参数（全部可选，默认关闭）：
  下载后联动收入合同检查   是/否（默认否）
  联动合同文件路径         合同文件，可多个（换行/分号分隔），PDF/图片
  联动合同文件夹路径       合同文件夹（含子文件夹全部检查）

下载完成后由 CLI 调用 `maybe_run_contract_check`：在本批次目录内生成
`联动收入合同检查任务.xlsx`（合同检查模板格式：合同路径、凭证根目录自动指向
本次下载输出、输出根目录=本批次/合同检查），再走 `contract_check.run`
既有主流程——检查的取数、回验、防跑错范围等铁律全部复用。

联动为**顺序执行**（下载完成→检查启动），不支持边下边查：合同检查启动时
一次性扫描凭证目录，而 凭证头数据.json/输出产物清单.xlsx 在下载收尾才写出。
检查失败不影响下载产物（告警并继续），返回检查批次目录或 None。
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl


def _split_paths(v: str) -> list[str]:
    return [x.strip() for x in re.split(r"[\n;；]+", str(v or "")) if x.strip()]


def build_linkage_task(out_dir: Path, contract_files: list[str],
                       contract_folder: str) -> Path:
    """生成本批次内的联动检查任务文件（合同检查模板的任务参数 sheet）。"""
    out_dir = Path(out_dir)
    task = out_dir / "联动收入合同检查任务.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务参数"
    ws.append(["参数", "值", "说明"])
    rows = [
        ("合同文件路径", "\n".join(contract_files), "由抽凭任务模板「联动合同文件路径」带入"),
        ("合同文件夹路径", contract_folder, "由抽凭任务模板「联动合同文件夹路径」带入（含子文件夹）"),
        ("是否递归子目录", "是", "联动默认连子文件夹一起找合同"),
        ("凭证附件根目录", str(out_dir.resolve()), "联动自动指向本次下载输出"),
        ("凭证来源", "已下载目录", "联动固定使用本批已下载产物"),
        ("输出根目录", str((out_dir / "合同检查").resolve()), "联动检查结果放在本批次目录内"),
        ("是否调用天眼查核验客户", "否", "需要时另行单独运行 contract-check 开启"),
        ("是否保留页面图", "是", ""),
        ("是否生成五步法分析", "是", ""),
    ]
    for r in rows:
        ws.append(list(r))
    wb.save(task)
    return task


def maybe_run_contract_check(params, out_dir, log=print) -> Path | None:
    """按抽凭模板开关在下载完成后联动运行收入合同检查。

    - 开关关 / 未填合同路径 / 合同全部不存在 → 告警并跳过（不影响下载产物）；
    - 检查过程异常 → 打印告警后返回 None（下载命令仍算成功）；
    - 成功 → 返回检查批次目录。
    """
    if not getattr(params, "contract_link", False):
        return None
    out_dir = Path(out_dir)
    files = [p for p in _split_paths(getattr(params, "contract_files", ""))]
    folder = str(getattr(params, "contract_folder", "") or "").strip()
    if not files and not folder:
        log("⚠ 「下载后联动收入合同检查」=是，但未填「联动合同文件路径/联动合同文件夹路径」"
            "——本次只下载，不检查。填好路径后可对已有批次直接运行 "
            "python -m app.cli contract-check <本批次>/联动收入合同检查任务.xlsx")
        return None
    ok_files = []
    for p in files:
        if Path(p).exists():
            ok_files.append(p)
        else:
            log(f"⚠ 联动合同文件不存在，已跳过：{p}")
    if folder and not Path(folder).exists():
        log(f"⚠ 联动合同文件夹不存在，已跳过：{folder}")
        folder = ""
    if not ok_files and not folder:
        log("⚠ 联动检查取消：所填合同路径均不存在（下载产物不受影响）")
        return None

    task = build_linkage_task(out_dir, ok_files, folder)
    log(f"\n===== 联动收入合同检查（下载完成后自动开始）=====")
    log(f"任务文件：{task}")
    log(f"合同：文件 {len(ok_files)} 个" + (f" + 文件夹 {folder}" if folder else ""))
    try:
        from app import contract_check as CC
        batch = CC.run(task)
        log(f"联动检查完成：{batch}")
        return batch
    except SystemExit as e:
        log(f"⚠ 联动检查中止（下载产物不受影响）：{e}")
    except Exception as e:
        log(f"⚠ 联动检查失败（下载产物不受影响）：{type(e).__name__}: {e}")
    return None
