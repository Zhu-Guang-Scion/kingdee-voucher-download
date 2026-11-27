# -*- coding: utf-8 -*-
"""命令行入口。

用法:
  python -m app.cli template [输出路径]            # 生成空白输入模板
  python -m app.cli validate <任务.xlsx>           # 离线预检输入（不启动浏览器）
  python -m app.cli download <任务.xlsx> [输出目录] [--naming docno|voucher] [--workers 1~3] [--approval] [--keep-alive 秒] [--reset-template] [--ui-fallback] [--reuse-session] [--creds <凭据.xls>]
                                                  # docno=回单按回单号命名（默认，OCR 失败回退凭证号）；voucher=回单按凭证号命名
                                                  # 发票始终按 NO.<发票号> 命名，不受该开关影响
                                                  # 旧别名 phase1/phase2 仍可用但会提示
                                                  # --keep-alive: 长批次每 N 秒轻量保活（默认关）
                                                  # --reset-template: 任务完成后清空输入模板明细（默认保留，序时账/凭证说明列不丢）
                                                  # --no-reset-template: 兼容参数（当前即默认行为）
                                                  # --ui-fallback: API 失败时降级 UI 链路
                                                  # --reuse-session: 复用持久化登录（不推荐）
                                                  # --creds: 凭据文件（默认 教程文件/账号密码.xls）
  python -m app.cli check                         # 环境自检（网络/凭据/浏览器）
  python -m app.cli merge <主批次> <补充目录...> [--dry-run]
                                                  # 主批次 ∪ 复跑：缺件补齐、同内容跳过、
                                                  # 同名不同内容另存 -复跑 后缀（只增不改）
  python -m app.cli archive-check <批次> [--voucher 号] [--download-missing] [--dry-run]
                                                  # 逐凭证读「查看归档影像→批量调阅」树，
                                                  # 与落盘产物比对；补件写 _归档影像补件/
  python -m app.cli review <批次|清单.xlsx> [--status 部分下载] [--voucher 号,号] [--company 关键词] [--max N] [--hold 秒]
                                                  # 人工复核：把待核查凭证开成同一浏览器
                                                  # 的多个标签页（有头，保持打开到按回车）
  python -m app.cli contract-template [输出路径]   # 生成「收入合同检查」输入模板
  python -m app.cli contract-check <任务.xlsx> [--out 输出根目录] [--ocr auto|gpu|cpu] [--manual 人工判断.json] [--no-pages]
                                                  # 对已下载批次做收入合同检查及真实性测试
"""
import sys
from pathlib import Path


def cmd_template(args):
    from .template import generate_template
    path = Path(args[1]) if len(args) > 1 else Path(__file__).parent.parent / "抽凭任务模板.xlsx"
    saved = generate_template(path)   # 已存在时自动另存新文件，绝不覆盖已填内容
    print(f"模板已生成: {saved}")


def cmd_validate(args):
    """离线预检：只解析 Excel，不启动浏览器/不连 VPN。"""
    if len(args) < 2:
        print("用法: python -m app.cli validate <任务.xlsx>")
        return 1
    from .template import validate_task
    path = Path(args[1])
    if path.is_dir():
        print(f"!! 给出的是文件夹，需要 .xlsx 任务文件（如 抽凭任务模板.xlsx）: {path}")
        return 1
    if not path.exists():
        print(f"!! 任务文件不存在: {path}")
        return 1
    try:
        info = validate_task(path)
    except ValueError as e:
        print(f"!! 任务文件内容有问题: {e}")
        print("   请按 README 第 3 节检查 Sheet1「任务参数」/ Sheet2「抽凭清单」是否填好"
              "（凭证编号为 13~14 位数字）")
        return 1
    except Exception as e:
        if path.suffix.lower() not in (".xlsx", ".xls") or "Excel file format" in str(e):
            print(f"!! 不是有效的 Excel 文件: {path}")
            print("   请用 Excel 打开原文件，「另存为」→ 文件类型选 .xlsx 后再试")
            return 1
        print(f"!! 输入文件不可用: {type(e).__name__}: {e}")
        return 1

    p = info["params"]
    print(f"任务文件: {path}")
    print(f"核算组织范围: {'，'.join(p.org_scope)}"
          f"（包含下级: {'是' if p.include_children else '否'}）")
    print(f"记账日期: {p.date_start or '（空）'} ~ {p.date_end or '（空）'}")
    print(f"下载审批流: {'是' if info.get('approval') else '否'}"
          "（Sheet1「是否下载审批流」；命令行 --approval 可覆盖为是）")
    print(f"明细行: {info['rows']}；公司: {info['companies']}；"
          f"凭证: {info['vouchers']}；待下载任务: {info['tasks']}")
    if info["merged_rows"]:
        print(f"重复行: {info['merged_rows']} 行与前面的"
              "（公司+凭证编号+所属科目和审计程序）相同，运行时只下载一次")
    multi = info["same_voucher_tests"]
    if multi:
        print(f"同凭证多个所属科目和审计程序: {len(multi)} 个凭证（各测试目录复用同一次下载结果）")
    missing_cols = info.get("missing_columns") or []
    if missing_cols:
        shown = "、".join(missing_cols[:8]) + ("…" if len(missing_cols) > 8 else "")
        if "公司" in missing_cols:
            print("⚠ 抽凭清单缺少「公司」列：下载虽按凭证号仍可进行，但输出目录的公司"
                  "层级与「同凭证多公司」核对将不可用，建议补齐后重跑预检")
        else:
            print(f"⚠ 抽凭清单缺少序时账列 {len(missing_cols)} 个: {shown}"
                  "（对应底稿列为空，不影响下载）")
    if info["date_values"]:
        print(f"总账日期: {info['date_first']} ~ {info['date_last']}"
              f"（{info['date_values']} 个不同值）")
    cross = info.get("cross_company") or {}
    if cross:
        print(f"⚠ 同凭证号出现在多个公司: {len(cross)} 个凭证"
              "（下载以卡片实际公司为准，请核对序时账）")
        for vn, companies in list(cross.items())[:5]:
            print(f"  * {vn}: {' / '.join(companies)}")
    if info.get("dated"):
        if info.get("date_filter_checked"):
            n = info["out_of_range"]
            print(f"总账日期区间核对: {info['dated']} 行有日期，"
                  + ("全部落在 Sheet1 记账日期范围内" if n == 0 else
                     f"{n} 行超出范围（仅供参考，不影响下载）"))
        else:
            print(f"总账日期: {info['dated']} 行有日期；"
                  "Sheet1 日期不是 YYYY-MM-DD，未做区间核对")
    vyears = info.get("voucher_years") or {}
    if vyears:
        print("凭证号年份分布: " + "，".join(f"{y}年×{n}" for y, n in vyears.items()))
    mismatch = info.get("year_mismatch") or []
    if mismatch:
        print(f"⚠ {len(mismatch)} 个凭证号年份不在 Sheet1 日期范围内"
              "（年审调整可能合法跨年，仅供参考）")
        for m in mismatch[:5]:
            print(f"  * {m['voucher_no']}（{m['year']}）")
    if not p.date_start or not p.date_end:
        print("提示: 记账日期起/止为空；下载按凭证号中的年份定位，不依赖这两个值")
    if getattr(p, "contract_link", False):
        import re as _re
        files = [x for x in _re.split(r"[\n;；]+", str(p.contract_files or ""))
                 if x.strip()]
        folder = str(p.contract_folder or "").strip()
        print(f"下载后联动收入合同检查: 是（合同文件 {len(files)} 个"
              + (f" + 文件夹 {folder}" if folder else "") + "）")
        missing = [x for x in files if not Path(x).exists()]
        if missing:
            print(f"⚠ 联动合同文件不存在 {len(missing)} 个: {'；'.join(missing[:3])}")
        if folder and not Path(folder).exists():
            print(f"⚠ 联动合同文件夹不存在: {folder}")
        if not files and not folder:
            print("⚠ 开关为「是」但未填合同路径——本次将只下载不检查")

    warnings = info["warnings"]
    if info.get("bad_date_rows"):
        rows_ = info["bad_date_rows"]
        print(f"⚠ 总账日期列有 {len(rows_)} 行不是 YYYY-MM-DD 格式"
              f"（行号：{', '.join(map(str, rows_[:8]))}）——这些日期将按原文保留、"
              f"期间推导失效，请改为如 2026-06-30 的写法")
    if info.get("bad_amount_rows"):
        rows_ = info["bad_amount_rows"]
        print(f"⚠ 发生额列有 {len(rows_)} 行不是数字（行号：{', '.join(map(str, rows_[:8]))}）"
              f"——这些行的金额将被留空，请改为如 510000.00 的写法")
    if info.get("lead_zero"):
        print(f"提示: {len(info['lead_zero'])} 个凭证号以 0 开头"
              f"（如 {info['lead_zero'][0]}）——请确认不是 Excel 吃掉了前导零")
    if warnings:
        print(f"\n输入告警: {len(warnings)} 条")
        for w in warnings[:20]:
            print(f"  * {w}")
        if len(warnings) > 20:
            print(f"  ... 另有 {len(warnings) - 20} 条")
        print("预检完成（有告警，请核对；可下载的行仍会尝试）")
    else:
        print("预检通过 ✓")
    print("下一步: python -m app.cli check（自检 VPN/凭据/浏览器）→ "
          "python -m app.cli download 任务.xlsx output/本批次")
    return 0


def cmd_check(args):
    from .config import HOST_CONFIGURED, LOGIN_URL
    from .creds import read_creds
    import requests
    if not HOST_CONFIGURED:
        print("   !! 系统地址未配置：设置环境变量 KINGDEE_BASE_HOST / KINGDEE_LOGIN_URL，")
        print("   !! 或在项目根创建 本地配置.ini：[kingdee] base_host = https://<内网系统域名>")
        return 1
    print("1) 网络连通性…")
    try:
        r = requests.get(LOGIN_URL, timeout=10, verify=False)
        print(f"   {LOGIN_URL} → HTTP {r.status_code}")
        if r.status_code != 200:
            print("   !! 请确认 EasyConnect 已登录")
            return 1
    except Exception as e:
        print(f"   !! 无法访问系统: {e}")
        print("   !! 请先登录内网 VPN（EasyConnect 类；地址由管理员提供，见使用前必读）")
        return 1
    print("2) 凭据文件…")
    try:
        user, _ = read_creds()
        print(f"   账号: {user[:4]}****")
    except Exception as e:
        print(f"   !! {e}")
        return 1
    print("3) Playwright 浏览器…")
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            b.close()
        print("   Chromium 可用")
    except Exception as e:
        print(f"   !! {e}")
        return 1
    print("自检通过 ✓")
    return 0




def _warn_out_dir_date(out_dir, today: str | None = None) -> str:
    """E9：输出目录名日期段与当天不一致时告警（批次7 曾把 10-25 写成 10-23）。

    返回告警文本（空串=无告警），便于测试；目录名无日期段时不检查。
    """
    import datetime as _dt
    import re as _re
    m = _re.match(r"^(\d{8})[_-]", Path(out_dir).name)
    if not m:
        return ""
    today = today or _dt.date.today().strftime("%Y%m%d")
    if m.group(1) == today:
        return ""
    msg = (f"⚠ 输出目录名日期 {m.group(1)} 与今天 {today} 不一致"
           f"（{Path(out_dir).name}）——确认没有沿用旧日期；"
           f"需要更名请先关闭占用目录内文件的程序")
    print(msg)
    return msg


def cmd_download(args):
    from .config import HOST_CONFIGURED
    if not HOST_CONFIGURED:
        print('!! 系统地址未配置：设置环境变量 KINGDEE_BASE_HOST / KINGDEE_LOGIN_URL，')
        print('!! 或在项目根创建 本地配置.ini：[kingdee] base_host = https://<内网系统域名>')
        return 1
    from .task import TaskRunner
    import datetime
    raw = args[1:]
    flags = []
    from .naming import normalize_naming
    pos = []
    naming = "docno"   # 默认按回单号（OCR）；失败回退凭证号
    workers = 1
    keep_alive = 0
    reset_template = False   # P2-6 既定口径：默认保留明细（凭证编号/凭证说明/序时账列），
                             # 显式 --reset-template 才清空（仅 *模板*.xlsx）。此默认值已被
                             # 并发会话误改回 True 三次（见回归日志 §28），改动前先核对
                             # README「默认不复位」与 test_contract_watermark 断言。
    creds = None
    i = 0
    while i < len(raw):
        a = raw[i]
        if a == "--creds":
            if i + 1 >= len(raw):
                print("--creds 需要凭据文件路径（.xls/.xlsx/.csv）")
                return 1
            creds = raw[i + 1]
            i += 2
            continue
        if a == "--naming":
            if i + 1 >= len(raw):
                print("--naming 需要值: voucher 或 docno（旧别名 phase1/phase2）")
                return 1
            try:
                naming = normalize_naming(raw[i + 1], warn=True)
            except ValueError as e:
                print(e)
                return 1
            i += 2
            continue
        if a == "--keep-alive":
            if i + 1 >= len(raw):
                print("--keep-alive 需要秒数（如 60；默认 0=关闭）")
                return 1
            try:
                keep_alive = int(raw[i + 1])
            except ValueError:
                print("--keep-alive 必须是整数秒（如 60）")
                return 1
            if keep_alive < 0:
                print("--keep-alive 不能为负数")
                return 1
            i += 2
            continue
        if a == "--reset-template":
            reset_template = True
            i += 1
            continue
        if a == "--no-reset-template":
            # 兼容参数：当前默认即“不复位”
            reset_template = False
            i += 1
            continue
        if a == "--workers":
            if i + 1 >= len(raw):
                print("--workers 需要值: 1~3")
                return 1
            try:
                workers = int(raw[i + 1])
            except ValueError:
                print("--workers 必须是整数 1~3")
                return 1
            i += 2
            continue
        if a.startswith("--creds="):
            creds = a.split("=", 1)[1]
            i += 1
            continue
        if a.startswith("--naming="):
            try:
                naming = normalize_naming(a.split("=", 1)[1], warn=True)
            except ValueError as e:
                print(e)
                return 1
            i += 1
            continue
        if a.startswith("--"):
            if a not in ("--approval", "--ui-fallback", "--reuse-session"):
                # 拼错的参数静默吞掉会导致行为无声偏移（--approvall 不开审批流等）
                print(f"⚠ 未识别的参数「{a}」已忽略（可用参数见 --help；"
                      f"--creds/--naming 也支持 --creds=路径 写法）")
            flags.append(a)
            i += 1
            continue
        pos.append(a)
        i += 1
    if workers not in (1, 2, 3):
        print("--workers 只支持 1~3（建议 2）")
        return 1
    if not pos:
        print("用法: python -m app.cli download <任务.xlsx> [输出目录] "
              "[--naming voucher|docno] [--workers 1~3] [--approval] "
              "[--keep-alive 秒] [--reset-template|--no-reset-template] [--ui-fallback] "
              "[--reuse-session] [--creds <凭据.xls>]\n"
              "  docno=回单按回单号命名（默认，OCR；失败回退凭证号）；voucher=回单按凭证号；"
              "发票始终 NO.发票号；旧别名 phase1/phase2 仍可用")
        return 1
    task_file = Path(pos[0])
    out_dir = Path(pos[1]) if len(pos) > 1 else (
        Path("output") / f"任务_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}")
    _warn_out_dir_date(out_dir)
    from .template import parse_task
    try:
        params, _items = parse_task(task_file)
    except Exception as e:
        print(f"!! 输入文件不可用: {type(e).__name__}: {e}")
        return 1
    approval = bool(("--approval" in flags) or params.approval)
    # 凭据早期校验：路径不存在/类型不支持在启动浏览器前就报，
    # 不浪费一轮 Playwright 启动（2026-10-24 评审 P2）
    if creds is not None:
        cp = Path(creds)
        if not cp.exists():
            print(f"!! 凭据文件不存在: {cp}（请检查 --creds 路径）")
            return 1
        if cp.suffix.lower() not in (".xls", ".xlsx", ".csv"):
            print(f"!! 不支持的凭据文件类型: {cp.suffix}（支持 .xls/.xlsx/.csv）")
            return 1
    print(f"审批流: {'是' if approval else '否'}"
          f"（{'命令行 --approval' if '--approval' in flags else 'Sheet1 是否下载审批流'}）")
    if workers > 1:
        from .parallel import run_parallel
        if "--reuse-session" in flags:
            print("并发模式忽略 --reuse-session（每个 worker 都必须用独立新会话）")
        result = run_parallel(task_file, out_dir=out_dir, workers=workers,
                              naming_style=naming,
                              ui_fallback="--ui-fallback" in flags,
                              approval=approval,
                              creds_path=creds,
                              keep_alive=keep_alive,
                              reset_template=reset_template,
                              log_cb=print)
    else:
        runner = TaskRunner(task_file, out_dir=out_dir, headless=True,
                            creds_path=creds,
                            ui_fallback="--ui-fallback" in flags,
                            fresh_session="--reuse-session" not in flags,
                            naming_style=naming,
                            approval=approval,
                            keep_alive=keep_alive,
                            reset_template=reset_template)
        result = runner.run()
    print(f"\n输出目录: {result}")
    if getattr(params, "contract_link", False):
        from .linkage import maybe_run_contract_check
        maybe_run_contract_check(params, result)
    return 0


def cmd_merge(args):
    """主批次 ∪ 复跑：把补充目录里缺的凭证附件并进主目录（只增不改）。"""
    from .merge_out import merge_batch_dirs, print_summary
    consume = "--consume" in args[1:]
    dry = "--dry-run" in args[1:]
    raw = [a for a in args[1:] if a not in ("--dry-run", "--consume")]
    if len(raw) < 2:
        print("用法: python -m app.cli merge <主批次目录> <补充目录> [<补充目录>...] "
              "[--dry-run] [--consume]")
        print("    只增不改：缺件复制、同内容跳过、同名不同内容另存 -复跑 后缀")
        print("    --consume：合并完成后删除补充目录（无冲突时），只留主目录一份")
        return 1
    try:
        stats = merge_batch_dirs(Path(raw[0]), [Path(x) for x in raw[1:]],
                                 dry_run=dry, log=print)
    except Exception as e:
        print(f"!! 合并失败: {type(e).__name__}: {e}")
        return 1
    print_summary(stats, dry, log=print)
    if consume and not dry:
        if stats["conflicts"]:
            print("⚠ 存在同名冲突，为免误删，未删除补充目录；请人工确认后再删")
        else:
            import shutil
            for src in raw[1:]:
                try:
                    shutil.rmtree(src)
                    print(f"已删除补充目录: {src}")
                except Exception as e:
                    print(f"!! 删除补充目录失败（{src}）: {type(e).__name__}: {e}")
    return 0


def cmd_archive_check(args):
    """归档影像核对/补件（批次级兜底，不改主下载链路）。"""
    from .archive_check import run_archive_check
    raw = args[1:]
    if not raw:
        print("用法: python -m app.cli archive-check <批次目录> "
              "[--voucher 凭证号[,凭证号]] [--download-missing] [--dry-run]")
        print("    逐凭证打开「查看归档影像」比对发票/附件；补件写到 <批次>/_归档影像补件/")
        return 1
    batch = Path(raw[0])
    only = None
    i = 1
    while i < len(raw):
        if raw[i] == "--voucher" and i + 1 < len(raw):
            only = set(x.strip() for x in raw[i + 1].split(",") if x.strip())
            i += 2
            continue
        if raw[i].startswith("--voucher="):
            only = set(x.strip() for x in raw[i].split("=", 1)[1].split(",") if x.strip())
            i += 1
            continue
        if raw[i] not in ("--download-missing", "--dry-run"):
            print(f"⚠ 未识别的参数「{raw[i]}」已忽略")
        i += 1
    try:
        run_archive_check(batch, vouchers=only,
                          download_missing="--download-missing" in raw,
                          dry_run="--dry-run" in raw, log=print)
    except Exception as e:
        print(f"!! 归档影像核对失败: {type(e).__name__}: {e}")
        return 1
    return 0


def cmd_review(args):
    """人工复核：把待核查凭证开成同一浏览器的多个标签页（有头，保持打开）。"""
    from .review_tabs import run_review_tabs
    rest = args[1:]
    raw = [a for a in rest if not a.startswith("--")]
    status_kw = "部分下载"
    vouchers = None
    company = ""
    max_n = 10
    org = None
    children = None
    hold = 3600
    par = 4
    par_mode = "wave"
    i = 0
    while i < len(rest):
        a = rest[i]
        if a.startswith("--") and "=" not in a and i + 1 < len(rest) \
                and not rest[i + 1].startswith("--"):
            val = rest[i + 1]
            i += 2
        elif "=" in a:
            a, val = a.split("=", 1)
            i += 1
        else:
            val = ""
            i += 1
        if a == "--status":
            status_kw = val
        elif a == "--voucher":
            vouchers = [x.strip() for x in val.split(",") if x.strip()]
        elif a == "--company":
            company = val
        elif a == "--max":
            try:
                max_n = max(1, int(val))
            except ValueError:
                print("--max 需要整数"); return 1
        elif a == "--org":
            org = val
        elif a == "--children":
            children = val in ("是", "1", "true", "yes")
        elif a == "--hold":
            try:
                hold = max(0, int(val))
            except ValueError:
                print("--hold 需要整数秒"); return 1
        elif a == "--par":
            try:
                par = min(10, max(1, int(val)))
            except ValueError:
                print("--par 需要整数 1~10"); return 1
        elif a == "--par-mode":
            if val not in ("wave", "cdp"):
                print("--par-mode 只支持 wave（默认，稳定）/ cdp（实验，快但不稳）")
                return 1
            par_mode = val
        elif a.startswith("--"):
            print(f"⚠ 未识别的参数「{a}」已忽略")
    if not raw:
        print("用法: python -m app.cli review <批次目录|输出产物清单.xlsx> "
              "[--status 部分下载] [--voucher 号,号] [--company 关键词] [--max N] "
              "[--org 板块名] [--children 是] [--hold 秒] [--par 4] [--par-mode wave|cdp]")
        print("    默认打开下载状态含「部分下载」的凭证；有头浏览器多标签页，保持打开；")
        print("    --par N 波次并发开标签页（1=逐张，默认 4，上限 10）；")
        print("    --par-mode wave=波次流水（默认，稳定）/ cdp=CDP 真并发（实验，"
              "快约 2 倍但 DevTools 多连接间歇超时，失败自动逐张重试）")
        return 1
    try:
        opened = run_review_tabs(raw[0], status_kw=status_kw, vouchers=vouchers,
                                 company_kw=company, max_n=max_n, org=org,
                                 include_children=children, hold_s=hold, par=par,
                                 par_mode=par_mode, log=print)
        return 0 if opened else 1
    except Exception as e:
        print(f"!! 复核标签页打开失败: {type(e).__name__}: {e}")
        return 1


def main(argv=None):
    argv = argv if argv is not None else sys.argv[1:]
    if not argv or argv[0] in ("-h", "--help", "help"):
        print(__doc__)
        return 0
    cmd = argv[0]
    if cmd == "template":
        return cmd_template(argv)
    if cmd == "validate":
        return cmd_validate(argv)
    if cmd == "download":
        return cmd_download(argv)
    if cmd == "check":
        return cmd_check(argv)
    if cmd == "merge":
        return cmd_merge(argv)
    if cmd in ("archive-check", "archive_check"):
        return cmd_archive_check(argv)
    if cmd in ("review", "review-tabs", "review_tabs"):
        return cmd_review(argv)
    if cmd in ("contract-template", "contract_template"):
        from .contract_check import cmd_contract_template
        return cmd_contract_template(argv)
    if cmd in ("contract-check", "contract_check"):
        from .contract_check import cmd_contract_check
        return cmd_contract_check(argv[1:])
    print(f"未知命令: {cmd}")
    print(__doc__)
    return 1


if __name__ == "__main__":
    sys.exit(main())
