# -*- coding: utf-8 -*-
"""源单附件共享下载缓存（批次14 A）。

背景：多张凭证共用同一批上游单据（如对公报销单多件、合同台账大 PDF）。
分片按单据号轮转，可能把这些键分到不同 worker，两个会话并发拉同一批
几十 MB 文件 → 服务端/隧道拥塞放大，曾把 worker 拖死 45 分钟。

做法：批次目录下 `_cache_src/`，键 = 单据类型 + 单据号 + 文件名 + 附件路径：
- 命中缓存 → 直接读本地，不再发请求；
- 未命中 → O_CREAT|O_EXCL 抢锁，抢到的负责下载并回写；
- 没抢到 → 等缓存出现（最长 wait_s），超时/owner 失败则自行下载（宁可重复，
  不可卡死——这条与页内下载熔断（apiclient.download）共同兜底）。

缓存只在本次批次内共享：单进程任务结束、或并发父进程合并收尾时整目录删除。
worker 崩溃留下的 .lock/.bin 会在下一次清理 `_cache_src` 时一并移除。
"""
import hashlib
import os
import shutil
import time
import uuid
from pathlib import Path
from urllib.parse import parse_qs, urlparse

CACHE_DIRNAME = "_cache_src"


class SharedDownloadCache:
    def __init__(self, root, log=print, wait_s: int = 600, stale_s: int = 1800):
        self.root = Path(root)
        self.log = log or (lambda *_a, **_k: None)
        self.wait_s = max(30, int(wait_s or 600))
        self.stale_s = max(self.wait_s, int(stale_s or 1800))
        self._owned = set()
        self._token = f"{os.getpid()}-{uuid.uuid4().hex[:8]}"
        try:
            self.root.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            self.log(f"  · 下载缓存目录不可用（{type(e).__name__}: {e}），改为直连下载")

    # ---------- 键 ----------
    @staticmethod
    def key_for(bill_type, billno, name, url) -> str:
        path = ""
        try:
            q = parse_qs(urlparse(url or "").query)
            path = (q.get("path") or [""])[0]
        except Exception:
            path = ""
        raw = "\n".join(str(x or "") for x in
                        (bill_type, billno, name, path or (url or "").split("?")[0]))
        return hashlib.md5(raw.encode("utf-8")).hexdigest()

    def _cache_path(self, key) -> Path:
        return self.root / f"{key}.bin"

    def _lock_path(self, key) -> Path:
        return self.root / f"{key}.lock"

    # ---------- 状态机 ----------
    def get(self, key):
        """缓存命中返回 bytes，否则 None（空文件视为未命中）。"""
        try:
            p = self._cache_path(key)
            if p.exists():
                data = p.read_bytes()
                if data:
                    return data
        except OSError:
            return None
        return None

    def begin(self, key):
        """返回 (state, data)：state ∈ hit / owner / wait / bypass。

        owner = 本进程抢到锁，负责下载并 put()；wait = 别的 worker 正在下。
        """
        data = self.get(key)
        if data is not None:
            return "hit", data
        try:
            fd = os.open(str(self._lock_path(key)),
                         os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            try:
                os.write(fd, self._token.encode("ascii", "ignore"))
            finally:
                os.close(fd)
            self._owned.add(key)
            return "owner", None
        except FileExistsError:
            # owner 崩溃会留下永久锁：超过 stale_s 直接接管（正常 owner 早已完成，
            # 页内下载也有停滞熔断兜底，不会长时间占锁）
            try:
                lock = self._lock_path(key)
                if time.time() - lock.stat().st_mtime > self.stale_s:
                    self.log(f"  · 清理超时下载锁（>{self.stale_s}s，owner 疑已崩溃）")
                    lock.unlink(missing_ok=True)
                    fd = os.open(str(lock), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                    try:
                        os.write(fd, self._token.encode("ascii", "ignore"))
                    finally:
                        os.close(fd)
                    self._owned.add(key)
                    return "owner", None
            except OSError:
                pass
            return "wait", None
        except OSError as e:
            self.log(f"  · 下载缓存不可用（{type(e).__name__}: {e}），本次直连下载")
            return "bypass", None

    def wait(self, key):
        """等 owner 回写缓存；owner 失败/超时返回 None（调用方应自行下载）。"""
        deadline = time.time() + self.wait_s
        lock = self._lock_path(key)
        while time.time() < deadline:
            data = self.get(key)
            if data is not None:
                return data
            if not lock.exists():
                return None        # owner 已释放锁但没留下缓存 = 下载失败
            time.sleep(2)
        self.log(f"  · 等待其他 worker 下载同一附件超过 {self.wait_s}s，改为自行下载")
        return None

    def put(self, key, data):
        """原子回写缓存（先写 .tmp 再 replace，避免读到半截文件）。"""
        if not data:
            return
        p = self._cache_path(key)
        tmp = p.with_name(f"{p.name}.{os.getpid()}.tmp")
        try:
            tmp.write_bytes(data)
            os.replace(tmp, p)
        except OSError:
            try:
                tmp.unlink()
            except OSError:
                pass

    def release(self, key):
        if key not in self._owned:
            return
        self._owned.discard(key)
        lock = self._lock_path(key)
        try:
            # 只删自己创建的锁：超时接管后旧 owner 才收尾时不能把新锁删掉
            if lock.exists() and lock.read_text(encoding="utf-8").strip() == self._token:
                lock.unlink()
        except OSError:
            pass

    def cleanup(self):
        # 只删本缓存目录；worker 模式各进程共享，父进程统一调用
        shutil.rmtree(self.root, ignore_errors=True)
