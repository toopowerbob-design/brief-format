#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""在 Mac 用背景的 Microsoft Word 把 DOCX 轉成 PDF，不搶前景。設計見 docs/DESIGN.md。

離開碼：0 成功；2 輸入有問題；3 Word 卡住且開著你的文件（不動它）；4 轉檔失敗或逾時；5 等鎖逾時。
"""

from __future__ import annotations

import argparse
import fcntl
import hashlib
import json
import os
import re
import shutil
import signal
import struct
import subprocess
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path

HOME = Path.home()
DEFAULT_RUNTIME = HOME / ".brief-format" / "word-pdf"
DEFAULT_EXPORT_ROOT = (
    HOME / "Library" / "Containers" / "com.microsoft.Word" / "Data" / "Documents" / "brief_format_export"
)
DEFAULT_AUTORECOVERY_DIR = (
    HOME
    / "Library"
    / "Containers"
    / "com.microsoft.Word"
    / "Data"
    / "Library"
    / "Preferences"
    / "AutoRecovery"
)

WORD_BUNDLE_ID = "com.microsoft.Word"
WORD_PROCESS_NAME = "Microsoft Word"

TEMP_PREFIX = "bf_"
DOC_EXTS = (".docx", ".doc", ".docm", ".rtf")
AUTORECOVERY_PREFIXES = ("儲存自動回復", "AutoRecovery save of ")
MIN_PDF_BYTES = 1000

PROBE_SCRIPT_TIMEOUT = 6      # AppleScript with timeout of 6 seconds
PROBE_SUBPROCESS_TIMEOUT = 8  # 外層 subprocess.run / Popen 逾時
LAUNCH_WAIT_SECS = 90         # 冷啟動後等 Word 就緒的上限
LAUNCH_POLL_SECS = 2          # 探測間隔
LOCK_POLL_SECS = 2            # 等鎖重試間隔
TERM_WAIT_SECS = 5            # SIGTERM 後等幾秒才 SIGKILL
QUIT_WAIT_SECS = 10           # quit 後等幾秒才 SIGKILL
DEFAULT_HUNG_GRACE = 45       # 探測失敗後判定卡死的寬限秒數（期間每 5 秒再探測）
DEFAULT_RESET_LOCK_WAIT = 60  # reset 子命令取鎖上限秒數
DEFAULT_RESET_GRACE = 45      # reset 子命令寬限秒數
QUARANTINE_DIRNAME = "autorecovery_quarantine"  # 自動回復檔隔離夾（RUNTIME 之下）

# 內嵌字型 fsType 預檢與唯讀防護
FS_TYPE_RESTRICTED = 0x0002         # OS/2.fsType bit 1：Restricted（受限）
FS_TYPE_PREVIEW_PRINT = 0x0004      # OS/2.fsType bit 2：Preview & Print（僅供預覽列印）
EMBEDDED_FONT_MEMBER_EXTS = (".odttf", ".ttf", ".otf")
EMBEDDED_FONT_READONLY_HINT = "請改用允許編輯內嵌的字型，或取消內嵌字型。"

EXIT_OK = 0
EXIT_USAGE = 2
EXIT_WORD_UNSAFE = 3
EXIT_CONVERT_FAIL = 4
EXIT_LOCK_TIMEOUT = 5


# ---------------------------------------------------------------------------
# 路徑與小工具
# ---------------------------------------------------------------------------


def runtime_dir() -> Path:
    return Path(os.environ.get("BRIEF_FORMAT_PDF_RUNTIME", str(DEFAULT_RUNTIME))).expanduser()


def export_root() -> Path:
    return Path(os.environ.get("BRIEF_FORMAT_PDF_EXPORT_ROOT", str(DEFAULT_EXPORT_ROOT))).expanduser()


def autorecovery_dir() -> Path:
    """Word 自動回復資料夾（測試可以 BRIEF_FORMAT_PDF_AUTORECOVERY_DIR 覆寫）。"""
    return Path(
        os.environ.get("BRIEF_FORMAT_PDF_AUTORECOVERY_DIR", str(DEFAULT_AUTORECOVERY_DIR))
    ).expanduser()


class DocsInspectionError(RuntimeError):
    """無法確認 Word 開著哪些文件（lsof 失敗或回傳碼非 0）→ 一律視為不安全。"""


class WordReadOnlyError(RuntimeError):
    """Word 以唯讀開啟轉檔副本（內嵌字型 fsType 受限／僅供預覽列印）
    → 不重試，直接 exit 4。"""


def autorecovery_original_base(filename: str):
    """自動回復檔名 → 對應原檔名（去「儲存自動回復」／「AutoRecovery save of 」
    前綴與 .docx／.doc／.docm／.rtf 副檔名）。還原不出來時回 None。"""
    name = str(filename)
    for prefix in AUTORECOVERY_PREFIXES:
        if name.startswith(prefix):
            name = name[len(prefix):].lstrip()
            break
    stem, ext = os.path.splitext(name)
    if not stem or ext.lower() not in DOC_EXTS:
        return None
    return stem


def find_export_original(base: str, root):
    """EXPORT_ROOT 之下（遞迴、不分大小寫）找 base＋相同副檔名（DOC_EXTS）的原檔。"""
    root = Path(root)
    if not base or not root.is_dir():
        return None
    targets = {f"{base}{ext}".lower() for ext in DOC_EXTS}
    try:
        for dirpath, _dirnames, filenames in os.walk(root):
            for fn in filenames:
                if fn.lower() in targets:
                    p = Path(dirpath) / fn
                    if p.is_file():
                        return p
    except OSError:
        return None
    return None


def is_safe_document(path, root, auto_dir=None) -> bool:
    """Word 開著的文件是否安全（可重置）：

    * 在 EXPORT_ROOT 之下 → 安全。
    * 在 AUTORECOVERY_DIR 之下且其原檔存在於 EXPORT_ROOT 之下 → 安全。
    * 其他 → 不安全。
    """
    if is_within(path, root):
        return True
    if auto_dir is not None and is_within(path, auto_dir):
        base = autorecovery_original_base(Path(str(path)).name)
        if base and find_export_original(base, root) is not None:
            return True
    return False


def is_within(path, root) -> bool:
    """path 是否位於 root 之下（realpath 正規化後比對，容忍 /private 等 symlink 差異）。"""
    try:
        p = os.path.realpath(os.path.abspath(str(path)))
        r = os.path.realpath(os.path.abspath(str(root)))
        return os.path.commonpath([p, r]) == r
    except (ValueError, OSError):
        return False


def sha256_file(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def read_owner(runtime: Path):
    owner_file = Path(runtime) / "owner.json"
    if not owner_file.is_file():
        return None
    try:
        return json.loads(owner_file.read_text(encoding="utf-8"))
    except Exception as e:  # noqa: BLE001 — owner.json 壞掉不該讓工具炸掉
        return {"error": f"owner.json 無法解析：{e!r}"}


def write_owner(runtime: Path, payload: dict) -> None:
    runtime.mkdir(parents=True, exist_ok=True)
    (Path(runtime) / "owner.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def clear_owner(runtime: Path) -> None:
    try:
        (Path(runtime) / "owner.json").unlink()
    except FileNotFoundError:
        pass


def append_job(job: dict) -> None:
    """不留轉檔紀錄：檔名常含當事人姓名。"""


def make_temp_dir(root: Path) -> Path:
    """在 EXPORT_ROOT 下建 mwp_<YYYYmmddHHMMSS>_<pid>（全 ASCII、名稱唯一）。"""
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    base = f"{TEMP_PREFIX}{datetime.now().strftime('%Y%m%d%H%M%S')}_{os.getpid()}"
    d = root / base
    n = 0
    while d.exists():
        n += 1
        d = root / f"{base}_{n}"
    d.mkdir()
    return d


def safe_rmtree(path, root) -> bool:
    """只在『路徑位於 EXPORT_ROOT 之下』且『資料夾名以 mwp_ 開頭』時才刪除。"""
    if path is None:
        return False
    p = Path(path)
    r = Path(root)
    if not p.name.startswith(TEMP_PREFIX):
        return False
    if os.path.realpath(os.path.abspath(str(p))) == os.path.realpath(os.path.abspath(str(r))):
        return False
    if not is_within(p, r):
        return False
    shutil.rmtree(p, ignore_errors=True)
    return True


def validate_pdf(path) -> tuple:
    """輸出存在、> 1000 bytes、檔頭 %PDF。回傳 (ok, 說明)。"""
    p = Path(path)
    if not p.is_file():
        return False, f"輸出不存在：{p}"
    size = p.stat().st_size
    if size <= MIN_PDF_BYTES:
        return False, f"輸出過小（{size} bytes，門檻 >{MIN_PDF_BYTES}）"
    with open(p, "rb") as fh:
        head = fh.read(8)
    if not head.startswith(b"%PDF"):
        return False, f"輸出檔頭不是 %PDF：{head[:8]!r}"
    return True, ""


# ---------------------------------------------------------------------------
# 內嵌字型 fsType 預檢（開 Word 前；純標準庫）
# ---------------------------------------------------------------------------


def _deobfuscate_odttf(data: bytes, font_key: str) -> bytes:
    """設計見 docs/DESIGN.md。"""
    hex_str = font_key.strip("{}").replace("-", "")
    if len(hex_str) != 32:
        raise ValueError(f"無效的 w:fontKey 格式：{font_key!r}")
    key = bytes.fromhex(hex_str)[::-1]
    buf = bytearray(data)
    for i in range(min(32, len(buf))):
        buf[i] ^= key[i % 16]
    return bytes(buf)


def _sfnt_fs_type(data: bytes):
    """解析 sfnt 表目錄找 OS/2 表，讀 fsType（表內 offset 8、uint16 big-endian）。
    非 sfnt／無 OS/2／越界 → None（視為無法解析）。"""
    if len(data) < 12 or data[:4] not in (b"\x00\x01\x00\x00", b"true", b"OTTO"):
        return None
    num_tables = struct.unpack(">H", data[4:6])[0]
    for i in range(num_tables):
        rec = 12 + 16 * i
        if rec + 16 > len(data):
            return None
        if data[rec : rec + 4] == b"OS/2":
            off = struct.unpack(">I", data[rec + 8 : rec + 12])[0]
            if off + 10 > len(data):
                return None
            return struct.unpack(">H", data[off + 8 : off + 10])[0]
    return None


_FONT_KEY_RE = re.compile(r"\{[0-9A-Fa-f]{8}-(?:[0-9A-Fa-f]{4}-){3}[0-9A-Fa-f]{12}\}")


def check_embedded_fonts_readonly(docx_path) -> "str | None":
    """ 預檢（開 Word 前）：DOCX 內 word/fonts/*.odttf（或 *.ttf/*.otf）的
    OS/2.fsType 若含 0x0002（Restricted）或 0x0004（Preview & Print）→ 回傳錯誤
    訊息（呼叫端 exit 2、不開 Word）。沒有可疑字型、或無法解析 → 只警告、回 None。
    """
    p = Path(docx_path)
    try:
        zf = zipfile.ZipFile(p, "r")
    except (zipfile.BadZipFile, OSError) as exc:
        print(f"🟡 內嵌字型預檢略過（無法讀取 zip：{exc}）", file=sys.stderr)
        return None
    with zf:
        names = zf.namelist()
        font_members = [
            n
            for n in names
            if n.startswith("word/fonts/")
            and n.lower().endswith(EMBEDDED_FONT_MEMBER_EXTS)
        ]
        if not font_members:
            return None
        keys = []
        if "word/fontTable.xml" in names:
            font_table = zf.read("word/fontTable.xml").decode("utf-8", errors="replace")
            keys = _FONT_KEY_RE.findall(font_table)
        for member in sorted(font_members):
            raw = zf.read(member)
            candidates = keys if member.lower().endswith(".odttf") else [""]
            fs_type = None
            for key in candidates:
                try:
                    data = _deobfuscate_odttf(raw, key) if key else raw
                except ValueError as exc:
                    print(
                        f"🟡 預檢：{member} 的 w:fontKey 無效（{exc}），略過。",
                        file=sys.stderr,
                    )
                    continue
                fs_type = _sfnt_fs_type(data)
                if fs_type is not None:
                    break
            if fs_type is None:
                print(
                    f"🟡 預檢：{member} 無法解析（非 sfnt／缺 OS/2／越界），僅警告不擋。",
                    file=sys.stderr,
                )
                continue
            if fs_type & (FS_TYPE_RESTRICTED | FS_TYPE_PREVIEW_PRINT):
                return (
                    f"內嵌字型 {member} 的 fsType={fs_type}（僅供預覽列印／受限），"
                    "Mac Word 會以唯讀開啟而無法另存 PDF。"
                    + EMBEDDED_FONT_READONLY_HINT
                )
    return None




def as_escape(value: str) -> str:
    """AppleScript 字串字面值跳脫：先反斜線、再雙引號。"""
    return str(value).replace("\\", "\\\\").replace('"', '\\"')


def as_count_documents(timeout: int = PROBE_SCRIPT_TIMEOUT) -> str:
    return (
        f"with timeout of {int(timeout)} seconds\n"
        '  tell application "Microsoft Word"\n'
        "    count of documents\n"
        "  end tell\n"
        "end timeout\n"
    )


def as_convert_docx_to_pdf(docx_path, pdf_path, timeout: int) -> str:
    """開暫存 docx → 另存 PDF → 關閉（不存回 docx）。

    ① 取得 theDoc 後先驗 `read only of theDoc`——唯讀（例如內嵌
    字型 fsType 受限／僅供預覽列印）→ 先關檔再 `error "WORD_READONLY" number 9001`，
    Python 端據此 exit 4 不重試。② `save as` 包 try／on error：任何失敗都先在
    AppleScript 內 `close theDoc saving no` 再把原錯誤往外丟——任何失敗都不把
    文件留在 Word。
"""
    docx_raw = str(docx_path)
    d = as_escape(docx_raw)
    p = as_escape(str(pdf_path))
    name_token = as_escape(Path(docx_raw).name)
    return (
        f"with timeout of {int(timeout)} seconds\n"
        '  tell application "Microsoft Word"\n'
        f'    open file name "{d}"\n'
        f'    set theDoc to (first document whose name contains "{name_token}")\n'
        "    if read only of theDoc then\n"
        "      try\n"
        "        close theDoc saving no\n"
        "      end try\n"
        '      error "WORD_READONLY" number 9001\n'
        "    end if\n"
        "    try\n"
        f'      save as theDoc file name "{p}" file format format PDF\n'
        "    on error errMsg number errNum\n"
        "      try\n"
        "        close theDoc saving no\n"
        "      end try\n"
        "      error errMsg number errNum\n"
        "    end try\n"
        "    close theDoc saving no\n"
        "  end tell\n"
        "end timeout\n"
    )


def as_quit_word(timeout: int = 20) -> str:
    return (
        f"with timeout of {int(timeout)} seconds\n"
        '  tell application "Microsoft Word"\n'
        "    quit saving no\n"
        "  end tell\n"
        "end timeout\n"
    )


# ---------------------------------------------------------------------------
# Runner：所有外部動作的唯一出口（測試以假 runner 整類替換）
# ---------------------------------------------------------------------------


class Runner:
    """osascript／pgrep／lsof／kill／open／sleep／時間，全部集中在這裡。"""

    def run(self, argv, timeout: int = 60):
        return subprocess.run(
            [str(a) for a in argv], capture_output=True, text=True, timeout=timeout
        )

    def popen(self, argv):
        return subprocess.Popen(
            [str(a) for a in argv],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )

    def communicate_hard_timeout(self, proc, input_text, timeout):
        """communicate；逾時就 kill 該子行程（硬逾時，不留掛住的 osascript）。"""
        try:
            return proc.communicate(input_text, timeout=timeout)
        except subprocess.TimeoutExpired:
            self.kill_popen(proc)
            raise

    @staticmethod
    def kill_popen(proc) -> None:
        try:
            proc.kill()
        except Exception:  # noqa: BLE001
            pass
        try:
            proc.communicate(timeout=5)
        except Exception:  # noqa: BLE001
            pass

    def osascript(self, script: str, timeout):
        """經 stdin 送 AppleScript；逾時確實 kill 該 osascript 後拋 TimeoutExpired。"""
        proc = self.popen(["osascript", "-"])
        out, err = self.communicate_hard_timeout(proc, script, timeout)
        return subprocess.CompletedProcess(["osascript", "-"], proc.returncode, out, err)

    def word_pids(self):
        r = self.run(["pgrep", "-x", WORD_PROCESS_NAME], timeout=10)
        if r.returncode != 0:
            return []
        return [int(x) for x in (r.stdout or "").split() if x.strip().isdigit()]

    def word_open_docs(self, pid):
        """列出該 pid 開著的 Word 文件（.docx/.doc/.docm/.rtf 與 ~$ 鎖定檔）。

        lsof 回傳碼非 0 或執行失敗 → DocsInspectionError（呼叫端一律視為
        不安全，不重置）。
        """
        try:
            r = self.run(["lsof", "-p", str(pid), "-Fn"], timeout=20)
        except Exception as e:  # noqa: BLE001
            raise DocsInspectionError(f"lsof 執行失敗（pid={pid}）：{e!r}") from e
        if r.returncode != 0:
            raise DocsInspectionError(
                f"lsof 回傳碼 {r.returncode}（pid={pid}）：{(r.stderr or '').strip()[:200]}"
            )
        docs = []
        for line in (r.stdout or "").splitlines():
            if not line.startswith("n"):
                continue
            p = line[1:].strip()
            if not p.startswith("/"):
                continue
            if os.path.basename(p).startswith("~$") or p.lower().endswith(DOC_EXTS):
                docs.append(p)
        return list(dict.fromkeys(docs))

    def launch_word(self):
        """背景、隱藏啟動（不搶前景；不用 -a 名稱、不用 activate）。"""
        return self.run(["open", "-g", "-j", "-b", WORD_BUNDLE_ID], timeout=30)

    def kill_pid(self, pid, sig) -> None:
        os.kill(int(pid), sig)

    def pid_alive(self, pid) -> bool:
        try:
            os.kill(int(pid), 0)
            return True
        except ProcessLookupError:
            return False
        except PermissionError:
            return True

    def sleep(self, seconds) -> None:
        time.sleep(seconds)

    def monotonic(self) -> float:
        return time.monotonic()

    def now(self) -> str:
        return datetime.now().strftime("%Y-%m-%dT%H:%M:%S")


# ---------------------------------------------------------------------------
# Word 狀態探測／重置
# ---------------------------------------------------------------------------


def probe_word(runner) -> tuple:
    """探測 Word 是否有回應（tell Word to count documents，AppleScript 6 秒、
    外層 8 秒硬逾時）。回傳 (responsive, doc_count, detail)。"""
    script = as_count_documents(PROBE_SCRIPT_TIMEOUT)
    try:
        r = runner.osascript(script, PROBE_SUBPROCESS_TIMEOUT)
    except subprocess.TimeoutExpired:
        return False, None, f"osascript 探測逾時（{PROBE_SUBPROCESS_TIMEOUT}s，已殺該 osascript）"
    except Exception as e:  # noqa: BLE001
        return False, None, f"探測異常：{e!r}"
    if r.returncode != 0:
        return False, None, f"osascript rc={r.returncode}：{(r.stderr or '').strip()[:200]}"
    try:
        n = int((r.stdout or "").strip())
    except ValueError:
        return False, None, f"回傳非整數：{(r.stdout or '')!r}"
    return True, n, "ok"


def collect_open_docs(runner, pids):
    """收集 Word 開著的文件；lsof 失敗時往上拋 DocsInspectionError。"""
    docs = []
    for pid in pids:
        docs += runner.word_open_docs(pid)
    return list(dict.fromkeys(docs))


def assess_word_documents(runner, pids, root, auto_dir=None) -> dict:
    """收集並分類 Word 開著的文件。

    回傳 {"ok", "error", "docs", "classes", "unsafe"}；ok=False 表 lsof 失敗
    （無法確認 Word 開著哪些文件）→ 呼叫端一律當不安全（exit 3）。
    """
    auto_dir = Path(auto_dir) if auto_dir is not None else autorecovery_dir()
    try:
        docs = collect_open_docs(runner, pids)
    except DocsInspectionError as e:
        return {
            "ok": False,
            "error": f"無法確認 Word 開著哪些文件（{e}）",
            "docs": [],
            "classes": {},
            "unsafe": [],
        }
    classes = {
        d: ("safe" if is_safe_document(d, root, auto_dir) else "unsafe") for d in docs
    }
    unsafe = [d for d in docs if classes[d] == "unsafe"]
    return {"ok": True, "error": None, "docs": docs, "classes": classes, "unsafe": unsafe}


def print_reset_refusal(assessment: dict) -> None:
    """拒絕重置時的中文說明（無法確認文件／開著非轉檔文件清單）。"""
    if not assessment.get("ok"):
        print(f"{assessment['error']}，請自行處理（本工具不動 Word）。", file=sys.stderr)
        return
    print("Word 卡住且開著非轉檔文件，請自行處理（本工具不動 Word）：", file=sys.stderr)
    for d in assessment.get("unsafe", []):
        print(f"　　- {d}", file=sys.stderr)


def quarantine_autorecovery_files(runtime, root, auto_dir=None) -> tuple:
    """把 AUTORECOVERY_DIR 中「判定為安全」的自動回復檔搬到
    RUNTIME/autorecovery_quarantine/<YYYYmmdd-HHMMSS>/（shutil.move，不刪除；
    同名不覆蓋）。回傳 (moved_names, quarantine_dir)；沒有搬動時 ([], None)。

    目的：自動回復檔留著的話，下次 Word 啟動會跳「文件回復」面板，又可能卡住
    Apple Event。
    """
    auto_dir = Path(auto_dir) if auto_dir is not None else autorecovery_dir()
    if not auto_dir.is_dir():
        return [], None
    try:
        candidates = sorted(
            (
                e
                for e in auto_dir.iterdir()
                if e.is_file() and is_safe_document(e, root, auto_dir)
            ),
            key=lambda e: str(e),
        )
    except OSError:
        return [], None
    if not candidates:
        return [], None
    dest = Path(runtime) / QUARANTINE_DIRNAME / datetime.now().strftime("%Y%m%d-%H%M%S")
    moved = []
    for src_file in candidates:
        try:
            dest.mkdir(parents=True, exist_ok=True)
            target = dest / src_file.name
            n = 0
            while target.exists():
                n += 1
                target = dest / f"{src_file.stem}.dup{n}{src_file.suffix}"
            shutil.move(str(src_file), str(target))
            moved.append(src_file.name)
        except OSError:
            continue
    return moved, (str(dest) if moved else None)


def terminate_with_escalation(runner, pid) -> str:
    """SIGTERM → 等 5 秒 → 仍活著才 SIGKILL。回傳 'gone'|'term'|'kill'。"""
    if not runner.pid_alive(pid):
        return "gone"
    runner.kill_pid(pid, signal.SIGTERM)
    waited = 0.0
    while waited < TERM_WAIT_SECS:
        runner.sleep(1.0)
        waited += 1.0
        if not runner.pid_alive(pid):
            return "term"
    if runner.pid_alive(pid):
        runner.kill_pid(pid, signal.SIGKILL)
        return "kill"
    return "term"


def reset_hung_word_if_safe(runner, runtime: Path, root: Path, pids) -> tuple:
    """Word 無回應時的安全重置。回傳 (reset_done, assessment)。

    只有『lsof 可確認』且『Word 開著的文件全部安全』（見 is_safe_document；
    或完全沒有文件）才終止 Word；有任何一份不安全、或無法確認，就完全不動
    Word（由呼叫端 exit 3）。重置成功後把 AUTORECOVERY_DIR 中判定為安全的
    自動回復檔搬進 RUNTIME/autorecovery_quarantine/<時間戳>/。
    """
    auto_dir = autorecovery_dir()
    assessment = assess_word_documents(runner, pids, root, auto_dir)
    if not assessment["ok"] or assessment["unsafe"]:
        return False, assessment
    terminations = [
        {"pid": pid, "terminate": terminate_with_escalation(runner, pid)} for pid in pids
    ]
    moved, quarantine_dir = quarantine_autorecovery_files(runtime, root, auto_dir)
    append_job(
        {
            "ts": runner.now(),
            "event": "reset_hung_word",
            "pids": list(pids),
            "documents": assessment["docs"],
            "document_classes": assessment["classes"],
            "terminations": terminations,
            "quarantined_autorecovery": moved,
            "quarantine_dir": quarantine_dir,
        }
    )
    return True, assessment


def wait_word_ready(runner, timeout_s: int = LAUNCH_WAIT_SECS) -> tuple:
    """每 2 秒探測一次，最多 timeout_s 秒。回傳 (ready, pids)。"""
    waited = 0.0
    while True:
        pids = runner.word_pids()
        if pids:
            responsive, _, _ = probe_word(runner)
            if responsive:
                return True, pids
        if waited >= timeout_s:
            return False, runner.word_pids()
        runner.sleep(LAUNCH_POLL_SECS)
        waited += LAUNCH_POLL_SECS


def wait_until_responsive(runner, grace_sec, interval=5) -> tuple:
    """步驟 3 探測失敗後的寬限期：每 interval 秒再探測一次 Word。"""
    grace_sec = max(0, int(grace_sec))
    if grace_sec <= 0:
        return False, "寬限期 0 秒（不等待）"
    interval = max(1, int(interval))
    waited = 0
    detail = "寬限期內尚未探測"
    while waited < grace_sec:
        step = min(interval, grace_sec - waited)
        runner.sleep(step)
        waited += step
        responsive, _, detail = probe_word(runner)
        if responsive:
            return True, f"Word 忙碌 {waited} 秒後恢復回應"
    return False, detail


# ---------------------------------------------------------------------------
# 取鎖／釋鎖
# ---------------------------------------------------------------------------


def acquire_lock(lock_wait: int, runner):
    """flock(LOCK_EX|LOCK_NB) 每 2 秒重試直到 lock_wait 秒；逾時回 None。"""
    rt = runtime_dir()
    rt.mkdir(parents=True, exist_ok=True)
    fh = open(rt / "word.lock", "a+")
    deadline = runner.monotonic() + max(0, int(lock_wait))
    while True:
        try:
            fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            return fh
        except OSError:
            remaining = deadline - runner.monotonic()
            if remaining <= 0:
                fh.close()
                return None
            runner.sleep(min(LOCK_POLL_SECS, remaining))


def release_lock(fh) -> None:
    if fh is None:
        return
    try:
        fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
    except Exception:  # noqa: BLE001
        pass
    try:
        fh.close()
    except Exception:  # noqa: BLE001
        pass


# ---------------------------------------------------------------------------
# convert
# ---------------------------------------------------------------------------


def run_one_attempt(runner, src: Path, out: Path, root: Path, timeout: int):
    """單次轉檔（暫存複製 → AppleScript → 驗證 → 搬出）。成功回 None，否則回錯誤字串。"""
    tmp_dir = make_temp_dir(root)
    try:
        tmp_docx = tmp_dir / f"{tmp_dir.name}.docx"
        tmp_pdf = tmp_dir / f"{tmp_dir.name}.pdf"
        try:
            shutil.copy2(src, tmp_docx)
        except OSError as e:
            return f"複製輸入到暫存夾失敗：{e}"

        script = as_convert_docx_to_pdf(tmp_docx, tmp_pdf, timeout)
        try:
            r = runner.osascript(script, timeout=timeout + 15)
        except subprocess.TimeoutExpired:
            return f"osascript 逾時（>{timeout + 15}s，已殺該 osascript）"
        if r.returncode != 0:
            err_text = (r.stderr or "").strip()
            # Word 以唯讀開啟（內嵌字型 fsType 受限）→ 不重試、exit 4
            if "WORD_READONLY" in err_text or "9001" in err_text:
                raise WordReadOnlyError(
                    "內嵌字型 fsType 受限（僅供預覽列印），Mac Word 以唯讀開啟而"
                    "無法另存 PDF。" + EMBEDDED_FONT_READONLY_HINT
                    + f"（osascript：{err_text[:200]}）"
                )
            return f"osascript rc={r.returncode}：{err_text[:300]}"

        ok, why = validate_pdf(tmp_pdf)
        if not ok:
            return why

        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(tmp_pdf), str(out))
        return None
    finally:
        safe_rmtree(tmp_dir, root)


def maybe_quit_word(runner, root=None, auto_dir=None) -> str:
    """收尾：Word 有回應且 count documents 為 0 → quit saving no（20 秒），
    10 秒後仍在就 SIGKILL——但 送 SIGKILL 前先重驗文件分類，只有全部安全
    （全在轉檔暫存夾／安全自動回復檔，或沒有文件）才殺；否則不殺並在 stderr
    警告。回傳處置字串。"""
    pids = runner.word_pids()
    if not pids:
        return "not_running"
    responsive, n_docs, _ = probe_word(runner)
    if not responsive:
        return "unresponsive_skip"
    if n_docs != 0:
        return f"docs_open_skip:{n_docs}"
    try:
        runner.osascript(as_quit_word(20), timeout=20)
    except Exception:  # noqa: BLE001
        pass
    waited = 0.0
    while waited < QUIT_WAIT_SECS and runner.word_pids():
        runner.sleep(1.0)
        waited += 1.0
    still = runner.word_pids()
    if not still:
        return "quit"
    root = Path(root) if root is not None else export_root()
    assessment = assess_word_documents(runner, still, root, auto_dir)
    if not assessment["ok"] or assessment["unsafe"]:
        why = assessment["error"] or "、".join(assessment["unsafe"])
        print(
            f"⚠️ Word quit 後仍在，但重驗不過（{why}），不送 SIGKILL。",
            file=sys.stderr,
        )
        return "quit_pending_unsafe"
    for pid in still:
        runner.kill_pid(pid, signal.SIGKILL)
    return "killed"


def cmd_convert(args, runner) -> int:
    rt = runtime_dir()
    root = export_root()

    src = Path(args.input).expanduser()
    if not src.is_file():
        print(f"找不到輸入檔：{src}", file=sys.stderr)
        return EXIT_USAGE
    if src.suffix.lower() != ".docx":
        print(f"輸入必須是 .docx：{src}", file=sys.stderr)
        return EXIT_USAGE
    # ---- 開 Word 前預檢內嵌字型 fsType（受限／僅供預覽列印 → 不開 Word、exit 2）----
    readonly_msg = check_embedded_fonts_readonly(src)
    if readonly_msg is not None:
        print(readonly_msg, file=sys.stderr)
        return EXIT_USAGE
    out = Path(args.output).expanduser()
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        print(f"無法建立輸出目錄 {out.parent}：{e}", file=sys.stderr)
        return EXIT_USAGE
    try:
        root.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        print(f"無法建立 Word 沙盒暫存根 {root}：{e}", file=sys.stderr)
        return EXIT_CONVERT_FAIL

    sha = sha256_file(src)
    t_start = runner.monotonic()

    # ---- 步驟 2：取全域排隊鎖（flock；行程死掉自動釋放） ----
    lock_fh = acquire_lock(args.lock_wait, runner)
    if lock_fh is None:
        owner = read_owner(rt)
        print(
            f"等候 Word 轉檔鎖逾時（--lock-wait {args.lock_wait}s）："
            "另一個轉檔還在進行中。",
            file=sys.stderr,
        )
        print(
            "　　現任持有者 owner.json："
            + (json.dumps(owner, ensure_ascii=False) if owner else "(無 owner.json)"),
            file=sys.stderr,
        )
        append_job(
            {
                "ts": runner.now(),
                "event": "convert",
                "input": str(src),
                "input_sha256": sha,
                "output": str(out),
                "elapsed_sec": round(runner.monotonic() - t_start, 2),
                "result": "lock_timeout",
                "resets": 0,
                "launched_by_us": False,
                "exit_code": EXIT_LOCK_TIMEOUT,
            }
        )
        return EXIT_LOCK_TIMEOUT

    write_owner(
        rt,
        {
            "pid": os.getpid(),
            "ppid": os.getppid(),
            "started_at": runner.now(),
            "input": str(src),
            "input_name": src.name,
            "cwd": os.getcwd(),
        },
    )

    launched_by_us = False
    resets = 0
    exit_code = EXIT_CONVERT_FAIL
    result = "fail"
    attempt = 0
    last_err = "（未嘗試）"

    try:
        # ---- 步驟 3：健康檢查探測失敗先給寬限期，不立即判卡死） ----
        ready = False
        pids = runner.word_pids()
        if pids:
            responsive, _, detail = probe_word(runner)
            if responsive:
                ready = True
            else:
                grace = max(0, int(args.hung_grace))
                responsive, grace_detail = wait_until_responsive(runner, grace)
                if responsive:
                    ready = True
                    print(f"🟡 {grace_detail}，未重置", file=sys.stderr)
                else:
                    ok, assessment = reset_hung_word_if_safe(runner, rt, root, pids)
                    if not ok:
                        print_reset_refusal(assessment)
                        exit_code = EXIT_WORD_UNSAFE
                        result = "word_unsafe"
                        return exit_code
                    resets += 1
                    print(
                        f"🟡 Word 無回應（{detail}），已等寬限 {grace} 秒仍未恢復，"
                        "開著的文件全在安全範圍內（轉檔暫存夾／對應暫存原檔的自動"
                        "回復檔），已安全重置，繼續轉檔。",
                        file=sys.stderr,
                    )

        # ---- 步驟 4：沒在跑（或剛重置）→ 背景啟動、不搶前景 ----
        if not ready:
            runner.launch_word()
            launched_by_us = True
            ready, pids = wait_word_ready(runner, LAUNCH_WAIT_SECS)
            if not ready:
                print(
                    f"啟動 Word 後 {LAUNCH_WAIT_SECS}s 內未就緒，放棄轉檔。",
                    file=sys.stderr,
                )
                exit_code = EXIT_CONVERT_FAIL
                result = "fail"
                return exit_code

        # ---- 步驟 5–7：暫存複製 → 轉檔 → 驗證 → 搬出（含重試） ----
        attempts = 1 + max(0, int(args.retries))
        while True:
            attempt += 1
            try:
                err = run_one_attempt(runner, src, out, root, int(args.timeout))
            except WordReadOnlyError as exc:
                # 唯讀（內嵌字型 fsType 受限）→ 不重試、exit 4；訊息已含原因
                last_err = str(exc)
                print(last_err, file=sys.stderr)
                exit_code, result = EXIT_CONVERT_FAIL, "word_readonly"
                break
            if err is None:
                exit_code, result = EXIT_OK, "ok"
                break
            last_err = err
            print(f"🟡 第 {attempt}/{attempts} 次轉檔失敗：{err}", file=sys.stderr)

            if attempt >= attempts:
                exit_code, result = EXIT_CONVERT_FAIL, "fail"
                break

            # 失敗後先看 Word 狀態；掛住就依第 3 步安全規則重置
            pids_now = runner.word_pids()
            if pids_now:
                responsive, _, _ = probe_word(runner)
                if not responsive:
                    ok, assessment = reset_hung_word_if_safe(runner, rt, root, pids_now)
                    if not ok:
                        print_reset_refusal(assessment)
                        exit_code, result = EXIT_WORD_UNSAFE, "word_unsafe"
                        break
                    resets += 1
                    runner.launch_word()
                    launched_by_us = True
                    ready, _ = wait_word_ready(runner, LAUNCH_WAIT_SECS)
                    if not ready:
                        print(
                            f"重置 Word 後 {LAUNCH_WAIT_SECS}s 內未就緒，停止重試。",
                            file=sys.stderr,
                        )
                        exit_code, result = EXIT_CONVERT_FAIL, "fail"
                        break

        if exit_code == EXIT_OK:
            print(str(out))  # stdout 成功時只印輸出路徑
        else:
            print(
                f"轉檔失敗（已嘗試 {attempt} 次，最後錯誤：{last_err}）。",
                file=sys.stderr,
            )
        return exit_code
    finally:
        # ---- 步驟 8：finally——關 Word（僅限我們開的）→ 清 owner → 釋鎖 → 記帳 ----
        try:
            if launched_by_us and not args.keep_word:
                outcome = maybe_quit_word(runner, root)
                if outcome not in ("quit", "not_running"):
                    print(f"⚠️ 收尾關閉 Word：{outcome}", file=sys.stderr)
        except Exception as e:  # noqa: BLE001
            print(f"⚠️ 收尾關閉 Word 異常：{e!r}", file=sys.stderr)
        clear_owner(rt)
        release_lock(lock_fh)
        try:
            append_job(
                {
                    "ts": runner.now(),
                    "event": "convert",
                    "input": str(src),
                    "input_sha256": sha,
                    "output": str(out),
                    "elapsed_sec": round(runner.monotonic() - t_start, 2),
                    "result": result,
                    "resets": resets,
                    "launched_by_us": launched_by_us,
                    "exit_code": exit_code,
                }
            )
        except Exception as e:  # noqa: BLE001
            print(f"⚠️ 收尾失敗：{e!r}", file=sys.stderr)


# ---------------------------------------------------------------------------
# status / reset
# ---------------------------------------------------------------------------


def cmd_status(args, runner) -> int:
    rt = runtime_dir()
    root = export_root()
    auto = autorecovery_dir()
    info = {
        "runtime": str(rt),
        "export_root": str(root),
        "autorecovery_dir": str(auto),
        "lock_owner": read_owner(rt),
        "lock_file": str(rt / "word.lock"),
    }
    # 自動回復檔清單與每份的判定（safe＝對應得到暫存原檔／unsafe＝其他）
    auto_files = []
    if auto.is_dir():
        try:
            for e in sorted(auto.iterdir(), key=lambda x: str(x)):
                if not e.is_file():
                    continue
                auto_files.append(
                    {
                        "path": str(e),
                        "classification": (
                            "safe" if is_safe_document(e, root, auto) else "unsafe"
                        ),
                    }
                )
        except OSError:
            auto_files = []
    info["autorecovery_files"] = auto_files

    pids = runner.word_pids()
    if not pids:
        info["word"] = {
            "running": False,
            "pids": [],
            "responsive": None,
            "responsive_detail": "Word 未執行",
            "documents": [],
            "document_classes": {},
            "all_documents_in_export_root": True,
            "documents_inspection_error": None,
        }
    else:
        responsive, n_docs, detail = probe_word(runner)
        docs_err = None
        try:
            docs = collect_open_docs(runner, pids)
        except DocsInspectionError as e:
            docs = []
            docs_err = str(e)
        info["word"] = {
            "running": True,
            "pids": pids,
            "responsive": responsive,
            "responsive_detail": detail,
            "document_count": n_docs,
            "documents": docs,
            "document_classes": {
                d: ("safe" if is_safe_document(d, root, auto) else "unsafe") for d in docs
            },
            "all_documents_in_export_root": (docs_err is None)
            and all(is_safe_document(d, root, auto) for d in docs),
            "documents_inspection_error": docs_err,
        }
    print(json.dumps(info, ensure_ascii=False, indent=2))
    return EXIT_OK


def cmd_reset(args, runner) -> int:
    root = export_root()
    rt = runtime_dir()
    # 先取全域鎖（避免與進行中的 convert 打架）；取不到 → exit 5
    lock_fh = acquire_lock(args.lock_wait, runner)
    if lock_fh is None:
        owner = read_owner(rt)
        print(
            f"等候重置鎖逾時（--lock-wait {args.lock_wait}s）："
            "另一個轉檔還在進行中。",
            file=sys.stderr,
        )
        print(
            "　　現任持有者 owner.json："
            + (json.dumps(owner, ensure_ascii=False) if owner else "(無 owner.json)"),
            file=sys.stderr,
        )
        return EXIT_LOCK_TIMEOUT
    try:
        pids = runner.word_pids()
        if not pids:
            print("ℹ️ Word 未執行，無需重置。")
            return EXIT_OK

        responsive, n_docs, detail = probe_word(runner)
        if responsive:
            print(
                f"Word 有回應（documents={n_docs}），拒絕重置；請自行處理。",
                file=sys.stderr,
            )
            return EXIT_WORD_UNSAFE

        # 探測失敗先走寬限期；寬限內恢復回應就不重置（exit 0）
        grace = max(0, int(args.hung_grace))
        recovered, grace_detail = wait_until_responsive(runner, grace)
        if recovered:
            print(f"✅ Word 有回應，未重置（{grace_detail}；寬限 {grace} 秒內）。")
            return EXIT_OK

        assessment = assess_word_documents(runner, pids, root)
        if not assessment["ok"] or assessment["unsafe"]:
            print_reset_refusal(assessment)
            return EXIT_WORD_UNSAFE

        owner = read_owner(rt)
        if owner:
            print(f"ℹ️ 目前 owner.json：{json.dumps(owner, ensure_ascii=False)}")
        terminations = []
        for pid in pids:
            terminations.append(
                {"pid": pid, "terminate": terminate_with_escalation(runner, pid)}
            )
        moved, quarantine_dir = quarantine_autorecovery_files(rt, root)
        append_job(
            {
                "ts": runner.now(),
                "event": "reset_hung_word",
                "pids": pids,
                "documents": assessment["docs"],
                "document_classes": assessment["classes"],
                "terminations": terminations,
                "quarantined_autorecovery": moved,
                "quarantine_dir": quarantine_dir,
                "trigger": "cli_reset",
            }
        )
        print(
            f"✅ 已終止卡住的 Word（{detail}）："
            + "、".join(f"pid={t['pid']}→{t['terminate']}" for t in terminations)
        )
        return EXIT_OK
    finally:
        release_lock(lock_fh)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="mac_word_pdf.py",
        description=(
            "Mac 本機 Word 的 DOCX→PDF 唯一入口：全域排隊鎖＋每次呼叫硬逾時＋"
            "卡死安全重置＋背景啟動不搶前景＋轉完自動關 Word。"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "離開碼：0 成功／2 用法或輸入錯／3 Word 卡住且開著非轉檔文件（拒絕）／"
            "4 轉檔逾時或失敗／5 等鎖逾時"
        ),
    )
    sub = ap.add_subparsers(dest="command", required=True)

    p = sub.add_parser("convert", help="轉一份 docx 成 pdf")
    p.add_argument("input", help="來源 docx 路徑")
    p.add_argument("output", help="輸出 pdf 路徑")
    p.add_argument("--timeout", type=int, default=180, help="單次轉檔硬逾時秒數（預設 180）")
    p.add_argument("--lock-wait", type=int, default=900, help="等鎖上限秒數（預設 900）")
    p.add_argument("--retries", type=int, default=1, help="失敗後重試次數（預設 1）")
    p.add_argument("--keep-word", action="store_true", help="轉完不關閉本工具啟動的 Word")
    p.add_argument(
        "--hung-grace",
        type=int,
        default=DEFAULT_HUNG_GRACE,
        help=(
            "Word 探測失敗後的寬限秒數：期間每 5 秒再探測，累計滿此秒數仍無回應"
            f"才判定卡死並安全重置（預設 {DEFAULT_HUNG_GRACE}；0＝立即重置）"
        ),
    )
    p.set_defaults(func=cmd_convert)

    s = sub.add_parser("status", help="印目前鎖與 Word 狀態（JSON）")
    s.set_defaults(func=cmd_status)

    r = sub.add_parser(
        "reset", help="Word 無回應且只開著轉檔暫存文件／安全自動回復檔時，終止 Word"
    )
    r.add_argument(
        "--lock-wait",
        type=int,
        default=DEFAULT_RESET_LOCK_WAIT,
        help=f"等鎖上限秒數（預設 {DEFAULT_RESET_LOCK_WAIT}；取不到鎖 exit 5）",
    )
    r.add_argument(
        "--hung-grace",
        type=int,
        default=DEFAULT_RESET_GRACE,
        help=(
            "探測失敗後的寬限秒數：期間每 5 秒再探測，恢復回應即不重置（預設"
            f" {DEFAULT_RESET_GRACE}；0＝立即重置）"
        ),
    )
    r.set_defaults(func=cmd_reset)
    return ap


def main(argv=None, runner=None) -> int:
    args = build_parser().parse_args(argv)
    runner = runner if runner is not None else Runner()
    return args.func(args, runner)


if __name__ == "__main__":
    sys.exit(main())
