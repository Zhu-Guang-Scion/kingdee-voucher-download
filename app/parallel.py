# -*- coding: utf-8 -*-
"""多 worker 并发下载（同账号、独立 Chromium profile、按凭证号分片）。

设计依据：并发试点实测同账号双会话可同时登录/取数，不互踢。
- 分片按 voucher_no：同一凭证的多个「所属科目和审计程序」落在同一 worker，命中 _voucher_cache。
- 每个 worker 独立 profile + fresh_session，互不共享 pageId/卡片会话。
- worker 只写 _part_w{i}.json 与公司目录；父进程合并为 输出产物清单.xlsx，
  分片 JSON 合并后删除；不生成公司 zip。
"""
import json
import multiprocessing as mp
import shutil
import time
from pathlib import Path

from .task import STATUS_FAILED, TaskRunner


def _write_failed_shard(part_json, shard, message):
    """worker 中途逃逸时补失败记录：**只补缺失键**，绝不覆盖已增量写出的分片。

    run() 每处理完一个键就原子写 _part_w{i}.json；若 worker 在第 N 张后崩溃，
    前 N-1 张已成功落盘——这里读现有分片保留其记录，仅对剩余键补
    STATUS_FAILED，避免“整片错标失败”（2026-10-24 评审 P0）。
    返回 (总键数, 保留的已有记录数)。
    """
    from .template import parse_task  # noqa: F401 （保持与调用处同解析口径）
    part = Path(part_json)
    existing: dict[tuple, dict] = {}
    if part.exists():
        try:
            for row in json.loads(part.read_text(encoding="utf-8")):
                key = (row.get("voucher_no"), row.get("audit_test"))
                if row.get("status") and key not in existing:
                    existing[key] = row
        except Exception:
            existing = {}
    rows = [dict(v, note=f"{v.get('note','')}；{message}" if message not in str(v.get("note", ""))
                 else v.get("note", ""))
            for _k, v in sorted(existing.items())]
    kept = len(rows)
    for vn, test in sorted(set(shard) - set(existing)):
        rows.append({"voucher_no": vn, "audit_test": test,
                     "status": STATUS_FAILED, "attachments": [], "local_dir": "",
                     "note": f"worker异常: {message}"})
    tmp = part.with_name(part.name + ".tmp")
    tmp.write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(part)
    return len(rows), kept


def _worker_entry(input_xlsx, out_dir, shard, part_json, profile_dir,
                  naming_style, ui_fallback, log_name, approval=False,
                  creds_path=None, log_dir=None, keep_alive=0):
    try:
        shard_vns = {vn for vn, _test in shard}
        runner = TaskRunner(
            input_xlsx, out_dir=out_dir, headless=True,
            creds_path=creds_path,
            ui_fallback=ui_fallback, fresh_session=True,
            naming_style=naming_style, shard=shard_vns,
            part_json=part_json, profile_dir=profile_dir,
            log_name=log_name, log_dir=log_dir, approval=approval,
            keep_alive=keep_alive)
        runner.run()
    except Exception as e:
        # 整体失败：给父进程留下本分片的失败记录（只补缺失键，保留已写出的成功行）
        try:
            _write_failed_shard(part_json, set(shard),
                                f"{type(e).__name__}: {e}")
        except Exception:
            pass


def _combine_logs(log_dir: Path, workers: int):
    combined = log_dir / "_progress.log"
    with combined.open("w", encoding="utf-8") as f:
        f.write(f"并发任务: {workers} workers @ {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
        for i in range(workers):
            lf = log_dir / f"_progress_w{i}.log"
            if lf.exists():
                f.write(f"\n===== worker {i} =====\n")
                f.write(lf.read_text(encoding="utf-8"))


def run_parallel(input_xlsx, out_dir=None, workers=2, naming_style="docno",
                 ui_fallback=False, approval=False, creds_path=None, log_cb=print,
                 keep_alive=0, reset_template=False):   # P2-6：默认保留明细（勿改，见 cli.py）
    from .config import OUTPUT_DIR
    from .excel_out import write_workbook
    from .naming import normalize_naming
    from .template import parse_task

    naming_style = normalize_naming(naming_style, warn=False)

    input_xlsx = Path(input_xlsx).resolve()
    out_dir = Path(out_dir).resolve() if out_dir else \
        OUTPUT_DIR / time.strftime("%Y%m%d_%H%M%S")
    out_dir.mkdir(parents=True, exist_ok=True)
    params, items = parse_task(input_xlsx)
    approval = bool(approval or params.approval)
    log_cb(f"审批流: {'是' if approval else '否'}"
           f"（{'命令行 --approval' if approval else 'Sheet1/默认'}）")

    # 批次目录只保留：任务模板 + 附件目录 + 输出产物清单
    tpl = out_dir / f"任务模板{input_xlsx.suffix or '.xlsx'}"
    try:
        if input_xlsx.resolve() != tpl.resolve():
            shutil.copy2(input_xlsx, tpl)
    except Exception as e:
        log_cb(f"任务模板复制失败（不影响下载）: {e}")
    log_dir = out_dir.parent / "_logs" / out_dir.name
    log_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob("*.zip"):
        old.unlink(missing_ok=True)
    for old in out_dir.glob("抽凭底稿*.xlsx"):
        old.unlink(missing_ok=True)
    for old in out_dir.glob("输出产物清单*.xlsx"):
        old.unlink(missing_ok=True)
    for old in out_dir.glob("凭证头数据.json"):
        old.unlink(missing_ok=True)
    for old in out_dir.glob("凭证头_part_w*.json"):
        old.unlink(missing_ok=True)
    for old in out_dir.glob("_parallel_stats.json"):
        old.unlink(missing_ok=True)
    for old in out_dir.glob("_progress*.log"):
        old.unlink(missing_ok=True)
    # 源单附件共享缓存（批次14 A）：上次崩溃残留会污染本次命中判断
    shutil.rmtree(out_dir / "_cache_src", ignore_errors=True)
    for old in log_dir.glob("_progress*.log"):
        old.unlink(missing_ok=True)
    log_cb(f"日志目录: {log_dir}")

    # 按 voucher_no 分组后再轮询分片：同凭证所有测试同行，避免重复开卡
    keys = sorted({(it.voucher_no, it.audit_test) for it in items})
    by_vn = {}
    for k in keys:
        by_vn.setdefault(k[0], []).append(k)
    vns = sorted(by_vn)
    shards = [[] for _ in range(workers)]
    for i, vn in enumerate(vns):
        shards[i % workers].extend(by_vn[vn])

    # 清理上一次同目录残留（只清并发产物，不动公司目录）
    for f in out_dir.glob("_part_w*.json"):
        f.unlink()

    app_dir = Path(__file__).resolve().parent
    ctx = mp.get_context("spawn")
    procs = []
    t0 = time.time()
    log_cb(f"并发模式: {workers} workers，{len(vns)} 个凭证，"
           f"分片 {[len(s) for s in shards]}")
    for i, shard in enumerate(shards):
        if not shard:
            continue
        part = out_dir / f"_part_w{i}.json"
        log_name = f"_progress_w{i}.log"
        p = ctx.Process(target=_worker_entry, args=(
            str(input_xlsx), str(out_dir), shard, str(part),
            str(app_dir / f"profile_w{i}"), naming_style, ui_fallback, log_name,
            approval, creds_path, str(log_dir), keep_alive))
        p.start()
        procs.append((i, p, part, shard))
        log_cb(f"  worker {i}: {len(shard)} 个凭证，profile={app_dir / f'profile_w{i}'}")

    # 超时按分片规模动态给：每键预留 ~75s（含开卡/发票/回单/源单，留出余量）
    # + 15 分钟准备期；固定 3600s 会在 ~130+ 张/worker 时腰斩合法批次（评审 P0）
    def _timeout_of(shard):
        return 900 + len(shard) * 75

    for i, p, part, shard in procs:
        p.join(timeout=_timeout_of(shard))
        if p.is_alive():
            p.terminate()
            p.join(10)
            if p.is_alive():
                p.kill()          # Windows 上 terminate 杀不掉时兜底
                p.join(5)
            log_cb(f"  !! worker {i} 超时被终止（>{_timeout_of(shard)}s，"
                   f"分片 {len(shard)} 键）——未完成凭证将标失败，请检查网络后重跑")
            # 进程被杀时分片可能缺失若干键：按“只补缺失”口径补失败记录，
            # 已写出的成功行原样保留
            try:
                n, kept = _write_failed_shard(part, set(shard), "worker超时被终止")
                log_cb(f"     分片补记：共 {n} 键，保留已成功 {kept} 行")
            except Exception as e:
                log_cb(f"     分片补记失败: {type(e).__name__}: {e}")
        log_cb(f"  worker {i} 结束 exit={p.exitcode}（{time.time()-t0:.0f}s）")

    merged = {}
    for i, p, part, shard in procs:
        if not part.exists():
            log_cb(f"  worker {i} 未产出分片 JSON")
            continue
        try:
            for row in json.loads(part.read_text(encoding="utf-8")):
                merged[(row["voucher_no"], row["audit_test"])] = row
        except Exception as e:
            log_cb(f"  worker {i} 分片解析失败: {e}")

    # 源单附件共享缓存只在本次运行内有意义，合并完成后清掉，批次目录不留多余层级
    try:
        shutil.rmtree(out_dir / "_cache_src", ignore_errors=True)
    except OSError:
        pass

    missing = 0
    for it in items:
        row = merged.get((it.voucher_no, it.audit_test))
        if row and row.get("status"):
            it.status = row["status"]
            it.attachments = row.get("attachments") or []
            it.local_dir = row.get("local_dir") or ""
            it.note = row.get("note") or ""
        else:
            it.status = STATUS_FAILED
            it.note = "并发 worker 未返回结果"
            missing += 1

    # 先合并 worker 的凭证头 sidecar 分片，再写清单，确保清单含日期/金额/摘要
    try:
        from . import voucher_head as VH
        n_heads = VH.merge_shards(out_dir)
        log_cb(f"凭证头 sidecar 合并: {n_heads} 个凭证")
    except Exception as e:
        log_cb(f"凭证头 sidecar 合并失败（不影响产物）: {type(e).__name__}: {e}")
    # 清单写入兜底（批次15 B：IllegalCharacterError 不走 PermissionError 分支，
    # 两趟全批清单覆没——任何写失败都要尝试另存 _最新，绝不静默丢弃整份清单）
    try:
        write_workbook(items, params, out_dir / "输出产物清单.xlsx")
    except Exception as e:
        alt = out_dir / "输出产物清单_最新.xlsx"
        try:
            write_workbook(items, params, alt)
            log_cb(f"!! 输出产物清单.xlsx 写入失败（{type(e).__name__}: {e}），"
                   f"已另存: {alt.name}——请关闭 Excel 后手动改名")
        except Exception as e2:
            log_cb(f"!! 输出产物清单写入失败且另存也失败"
                   f"（{type(e2).__name__}: {e2}）——结果仅存于日志与分片")
    _combine_logs(log_dir, workers)
    stats = {"workers": workers, "vouchers": len(vns),
             "shards": [len(s) for s in shards], "missing": missing,
             "elapsed_s": round(time.time() - t0, 1)}
    (log_dir / "_parallel_stats.json").write_text(
        json.dumps(stats, ensure_ascii=False, indent=1), encoding="utf-8")
    for i, p, part, shard in procs:
        try:
            part.unlink(missing_ok=True)
        except OSError:
            pass
    log_cb(f"并发完成: {stats}")
    log_cb(f"日志: {log_dir}")
    if reset_template and "模板" in input_xlsx.stem:
        try:
            from .template import reset_task_template
            if reset_task_template(input_xlsx):
                log_cb(f"输入模板已复位: {input_xlsx.name}（明细清空、日期恢复默认；"
                       f"序时账/凭证说明列一并清除）")
        except Exception as e:
            log_cb(f"输入模板复位失败（不影响产物；请关闭 Excel 后手动清空）: {e}")
    return out_dir
