#!/usr/bin/env python3
"""只提供 mirror_map 用到的介面：``word_lock(target, owner, ...)``、``WordGuardError``、
``LockBusy``。鎖用核心的 flock，行程結束（含當掉）時由核心自動釋放，因此沒有逾時回收。
"""
from __future__ import annotations

import errno
import json
import os
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Iterator

try:
    import fcntl
except ImportError:  # 原生 Windows 沒有 flock；呼叫端會轉成拒跑。
    fcntl = None  # type: ignore[assignment]


class WordGuardError(Exception):
    """無法安全取得或釋放鎖。"""


class LockBusy(WordGuardError):
    """鎖已被其他持有者占用。"""


DEFAULT_LOCK_PATH = str(Path.home() / ".brief-format" / "word.lock")

# 同一行程內的持有狀態：鎖檔路徑 -> [fd, owner, 深度]。flock 對同行程的另一個 fd 也會互斥，
# 所以重入要靠這張表，不能再開一次檔案。
_HELD: dict[str, list] = {}


def lock_path() -> str:
    base = os.environ.get("WORD_GUARD_LOCK") or DEFAULT_LOCK_PATH
    return os.path.abspath(os.path.expanduser(base)) + ".fallback"


def _read_holder(fd: int) -> str:
    try:
        os.lseek(fd, 0, os.SEEK_SET)
        raw = os.read(fd, 4096).decode("utf-8", "replace").strip()
    except OSError:
        return ""
    if not raw:
        return ""
    try:
        info = json.loads(raw)
    except ValueError:
        return raw[:200]
    return "持有者 {owner}（pid {pid}），目標 {target}，自 {since}".format(
        owner=info.get("owner", "?"), pid=info.get("pid", "?"),
        target=info.get("target", "?"), since=info.get("acquired_at", "?"))


@contextmanager
def word_lock(target: str, owner: str, stale_sec: int | None = None, wait: float = 0.0,
              reason: str = "") -> Iterator[dict]:
    if fcntl is None:
        raise WordGuardError("這台機器沒有 flock（原生 Windows），請在 WSL 內執行")
    path = lock_path()
    held = _HELD.get(path)
    if held is not None:
        if held[1] != owner:
            raise LockBusy(f"同一行程內已由 {held[1]} 持有：{path}")
        held[2] += 1
        try:
            yield {"owner": owner, "target": target, "reentrant": held[2] - 1}
        finally:
            held[2] -= 1
        return

    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        fd = os.open(path, os.O_RDWR | os.O_CREAT, 0o600)
    except OSError as exc:
        raise WordGuardError(f"無法開啟鎖檔 {path}：{exc}") from exc
    try:
        deadline = time.monotonic() + max(wait, 0.0)
        while True:
            try:
                fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
                break
            except OSError as exc:
                if exc.errno not in (errno.EAGAIN, errno.EACCES, errno.EWOULDBLOCK):
                    raise WordGuardError(f"取鎖失敗 {path}：{exc}") from exc
                if time.monotonic() >= deadline:
                    raise LockBusy(_read_holder(fd) or f"鎖被占用：{path}") from None
                time.sleep(0.1)
        info = {
            "owner": owner,
            "pid": os.getpid(),
            "target": os.path.abspath(target),
            "reason": reason,
            "acquired_at": datetime.now().isoformat(timespec="seconds"),
            "impl": "brief-format word_lock_fallback",
        }
        try:
            os.ftruncate(fd, 0)
            os.lseek(fd, 0, os.SEEK_SET)
            os.write(fd, json.dumps(info, ensure_ascii=False).encode("utf-8"))
        except OSError as exc:
            fcntl.flock(fd, fcntl.LOCK_UN)
            raise WordGuardError(f"無法寫入鎖檔 {path}：{exc}") from exc
        _HELD[path] = [fd, owner, 1]
        try:
            yield info
        finally:
            _HELD.pop(path, None)
            try:
                os.ftruncate(fd, 0)
            except OSError:
                pass
            fcntl.flock(fd, fcntl.LOCK_UN)
    finally:
        os.close(fd)
