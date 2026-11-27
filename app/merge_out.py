# -*- coding: utf-8 -*-
"""跨批次目录合并（批次14 D）。

场景：主批次里某个 worker 被超时终止，复跑只补下了缺的那几张凭证；归档时要
「主批次 ∪ 复跑」一起用，人工拷目录容易漏件或覆盖错内容。

规则（只增不改，保证可追溯）：
- 只处理形如 13~14 位凭证号的目录（公司/科目/凭证号 的相对路径原样保留）；
- 目标目录缺的附件 → 复制；同名同内容 → 跳过；同名不同内容 → 记为冲突，
  两份都保留（补充件存为 `<名>-复跑.ext`），由人工判定，绝不静默覆盖；
- `凭证头数据.json` 按凭证号合并，主目录已有记录优先（复跑不覆盖主批次结论）。
"""
import hashlib
import json
import re
import shutil
from pathlib import Path

VN_DIR = re.compile(r"^\d{13,14}$")


def _md5(path: Path) -> str:
    h = hashlib.md5()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def find_voucher_dirs(root) -> dict:
    """{相对路径: 绝对路径}，只收 13~14 位数字目录。"""
    root = Path(root)
    out = {}
    if not root.is_dir():
        return out
    for p in root.rglob("*"):
        if p.is_dir() and VN_DIR.match(p.name):
            out[p.relative_to(root).as_posix()] = p
    return out


def _copy_file(src: Path, dst: Path, dry_run: bool):
    if not dry_run:
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)


def merge_batch_dirs(target, sources, dry_run: bool = False, log=print):
    """把 sources 的凭证附件并入 target（只增不改）。返回统计 dict。"""
    target = Path(target)
    if not target.is_dir():
        raise FileNotFoundError(f"目标目录不存在: {target}")
    stats = {"copied": 0, "skipped": 0, "conflicts": [],
             "vouchers_added": 0, "heads_added": 0}

    for src in sources:
        src = Path(src)
        if not src.is_dir():
            log(f"!! 跳过不存在的补充目录: {src}")
            continue
        vdirs = find_voucher_dirs(src)
        log(f"补充目录 {src.name}: {len(vdirs)} 个凭证目录")
        for rel, sdir in sorted(vdirs.items()):
            tdir = target / rel
            if not tdir.exists():
                stats["vouchers_added"] += 1
                log(f"  + 新增凭证目录 {rel}")
            for f in sorted(sdir.iterdir()):
                if not f.is_file():
                    continue
                dst = tdir / f.name
                if not dst.exists():
                    _copy_file(f, dst, dry_run)
                    stats["copied"] += 1
                    continue
                try:
                    same = dst.stat().st_size == f.stat().st_size and _md5(dst) == _md5(f)
                except OSError:
                    same = False
                if same:
                    stats["skipped"] += 1
                    continue
                alt = dst.with_name(f"{dst.stem}-复跑{dst.suffix}")
                n = 2
                while alt.exists():
                    alt = dst.with_name(f"{dst.stem}-复跑{n}{dst.suffix}")
                    n += 1
                _copy_file(f, alt, dry_run)
                stats["conflicts"].append(f"{rel}/{f.name}")
                stats["copied"] += 1
                log(f"  ! 同名不同内容，补充件另存 {alt.name}（{rel}）")

    # 凭证头 sidecar：按凭证号合并，主目录已有优先
    tf = target / "凭证头数据.json"
    heads = None
    if tf.exists():
        try:
            heads = json.loads(tf.read_text(encoding="utf-8"))
        except Exception as e:
            log(f"!! 目标 凭证头数据.json 解析失败（不合并）: {e}")
    if not isinstance(heads, dict) or not isinstance(heads.get("vouchers"), dict):
        import datetime
        heads = {"batch": target.name,
                 "generated_at": datetime.datetime.now().isoformat(timespec="seconds"),
                 "source": "merge", "vouchers": {}}
    base_vouchers = heads["vouchers"]
    for src in sources:
        sf = Path(src) / "凭证头数据.json"
        if not sf.exists():
            continue
        try:
            sdata = json.loads(sf.read_text(encoding="utf-8"))
        except Exception as e:
            log(f"!! {src.name}/凭证头数据.json 解析失败: {e}")
            continue
        for vn, rec in (sdata.get("vouchers") or {}).items():
            if vn not in base_vouchers:
                base_vouchers[vn] = rec
                stats["heads_added"] += 1
    if stats["heads_added"] and not dry_run:
        tmp = tf.with_name(f".{tf.name}.merge.tmp")
        tmp.write_text(json.dumps(heads, ensure_ascii=False, indent=1), encoding="utf-8")
        tmp.replace(tf)
    return stats


def print_summary(stats, dry_run: bool, log=print):
    log(f"{'[预览] ' if dry_run else ''}合并完成: 新增凭证目录 {stats['vouchers_added']}，"
        f"复制文件 {stats['copied']}，同内容跳过 {stats['skipped']}，"
        f"同名冲突 {len(stats['conflicts'])}，凭证头补充 {stats['heads_added']}")
    for c in stats["conflicts"][:20]:
        log(f"  ! 冲突: {c}")
    if stats["conflicts"]:
        log("  冲突件已另存 `-复跑` 后缀，请人工确认取哪一份")
