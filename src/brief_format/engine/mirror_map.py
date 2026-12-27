#!/usr/bin/env python3
"""本模組故意不修改既有 ``extract_brief.py``：受控入口為::

    python3 mirror_map.py extract 書狀.docx -o 書狀.md \
        --case-id <案件識別碼> --expect <當事人字串>
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator

import char_assert


SCHEMA_VERSION = 2
_SUPPORTED_SCHEMA_VERSIONS = {1, SCHEMA_VERSION}
TOOL_VERSION = "5.7.1"
_HERE = Path(__file__).resolve().parent
_BUNDLED_WORD_GUARD = _HERE / "word_lock_fallback.py"
# Mac 上其他 Word 工具都靠共用 word_guard 互斥；找不到共用程式時照舊拒跑，不得改用備援鎖。
_WORD_GUARD_REQUIRED_ATTRS = ("word_lock", "LockBusy", "WordGuardError")
_WORD_GUARD_MODULES: dict[str, object] = {}
_EXTRACT_CONTROL_RE = re.compile(r"^<!--\s*extract:\s*.*\s+-->$")
_EXTRACT_ANCHOR_RE = re.compile(r"^<!-- extract: anchor=([^\s]+) source=")
_RSID_ROOT_RE = re.compile(rb"(?:[A-Za-z_][\w.-]*:)?rsidRoot\s*=\s*[\"']([^\"']+)[\"']")
_PARA_ID_RE = re.compile(rb"(?:[A-Za-z_][\w.-]*:)?paraId\s*=\s*[\"']([^\"']+)[\"']")
_MIRROR_BOOKMARK_RE = re.compile(r"_mir_p\d{4,}\Z")
DEFAULT_SNAPSHOT_ROOT = Path.home() / ".brief-format" / "snapshots"
DEFAULT_SNAPSHOT_TTL_DAYS = 30
DEFAULT_SNAPSHOT_MAX_COUNT = 20


class MirrorError(RuntimeError):
    """鏡像層的一般 fail-closed 錯誤。"""


class MirrorBlocked(MirrorError):
    """staleness、串台或鎖使本次 build 不能繼續。"""


class MapSchemaError(MirrorError):
    """map.json 不是本版可安全理解的 schema。"""


@dataclass(frozen=True)
class ParagraphLocation:
    """base 段落對現場 DOCX 的三層定位結果；index 皆為 0-based。"""

    base_index: int
    current_index: int | None
    method: str
    content_changed: bool


@dataclass(frozen=True)
class MirrorDecision:
    """以內容 hash 得出的裁決；mtime 只供 doctor 衝突副本提示使用。"""

    action: str
    md_changed: bool
    docx_changed: bool
    word_intervened: bool
    base_hashes: tuple[str, ...]
    md_hashes: tuple[str, ...]
    docx_hashes: tuple[str, ...]
    detail: str


def _absolute(path: str | Path) -> Path:
    return Path(os.path.abspath(os.path.expanduser(str(path))))


def map_path_for(md_path: str | Path) -> Path:
    """回傳與 MD 同目錄、同 basename 的唯一 map 路徑。"""
    md = _absolute(md_path)
    return md.with_name(md.stem + ".map.json")


def map_path_for_docx(docx_path: str | Path) -> Path:
    docx = _absolute(docx_path)
    return docx.with_name(docx.stem + ".map.json")


normalize_paragraph = char_assert.canonicalize_paragraph
"""相容舊呼叫端的別名；實作唯一在 char_assert.canonicalize_paragraph。"""


def paragraph_sha1(text: str) -> str:
    return hashlib.sha1(normalize_paragraph(text).encode("utf-8")).hexdigest()


def _is_extract_control(line: str) -> bool:
    return bool(_EXTRACT_CONTROL_RE.fullmatch(line.strip()))


CONTENT_DOMAIN_WT = "wt"
"""舊有比對域：DOCX 只收 ``w:t``（活編號 marker 不在內）；未記錄 domain 的 map 一律用此域。"""
CONTENT_DOMAIN_PROJECTION = "visible-projection-v1"
"""LiveList 比對域：DOCX 取 Word 可見投影（含活編號 marker），兩側再摺疊標籤後半形空白。"""
CONTENT_DOMAINS = (CONTENT_DOMAIN_WT, CONTENT_DOMAIN_PROJECTION)


def _heading_label_patterns() -> list[re.Pattern[str]]:
    # 唯一來源是 format_brief.HEADING_LEVELS（LiveList 判定死編號 label 也用它）。
    import format_brief

    return [entry[0] for entry in format_brief.HEADING_LEVELS.values()]


def _fold_label_space(snapshot: char_assert.Snapshot) -> char_assert.Snapshot:
    """摺疊段首死編號 label 後緊接的半形空白／tab。

    LiveList 剝除死編號時連同其後空白一併剝除（「1. 正文」→ 活編號「1.」＋「正文」），
    Word 可見投影因此是「1.正文」。兩側同套此摺疊，只抹平純空白差異，不吞內容。
    """

    patterns = _heading_label_patterns()
    folded: dict[str, list[str]] = {}
    for story, paragraphs in snapshot.items():
        result = []
        for text in paragraphs:
            for pattern in patterns:
                match = pattern.match(text)
                if match:
                    text = text[:match.end()] + text[match.end():].lstrip(" \t")
                    break
            result.append(text)
        folded[story] = result
    return folded


def md_paragraphs_from_text(text: str) -> list[str]:
    """與 md_paragraphs 同規則，但作用於尚未落盤的 MD 文字（extract 先驗後寫用）。"""
    return [line for line in text.splitlines()
            if normalize_paragraph(line) and not _is_extract_control(line)]


def md_paragraphs(md_path: str | Path) -> list[str]:
    """依 build 的一行一段規則取得可見 MD 段落（不含 extract 控制註解）。"""
    source = _absolute(md_path)
    try:
        text = source.read_text(encoding="utf-8")
    except OSError as exc:
        raise MirrorError(f"無法讀取 MD：{source}（{exc}）") from exc
    return md_paragraphs_from_text(text)


def md_hashes(md_path: str | Path) -> list[str]:
    """供 pre-commit／舊 API 使用的預設 build 語意 hash 索引。

    不可再把 raw MD 直接與 OOXML after 比較；預設 build policy 的純函式重放才是
    與 docx_hashes 相同的內容 domain。
    """

    return build_normalized_md_hashes(md_path, punct_fix=True)


def _build_replay_policy(*, punct_fix: bool, fix_typos: bool = True) -> char_assert.ReplayPolicy:
    """mirror 與 build 共用 W0 的封閉重放規則；不保有第二套規則表。

    ``fix_typos=False`` 僅供 extract：extract 不經 build，MD 與 DOCX 是同一份可見
    文字，不得因重放錯字規則而產生假差異。
    """

    return char_assert.ReplayPolicy(
        remove_invisible=True,
        normalize_punctuation=punct_fix,
        fix_typos=fix_typos,
    )


def build_normalized_md_snapshot(md_path: str | Path, *, punct_fix: bool,
                                 fix_typos: bool = True,
                                 md_text: str | None = None,
                                 domain: str = CONTENT_DOMAIN_WT) -> char_assert.Snapshot:
    """從 raw MD 以 W0 純函式重放出 build 後應有的可見正文快照。

    ``md_text`` 提供時以該文字取代磁碟上的 MD（extract 先在記憶體裁決、通過才落盤）。
    """

    paragraphs = md_paragraphs_from_text(md_text) if md_text is not None else md_paragraphs(md_path)
    before = char_assert.snapshot_from_paragraphs(paragraphs)
    replayed = char_assert.replay_snapshot(
        before, _build_replay_policy(punct_fix=punct_fix, fix_typos=fix_typos))
    visible = char_assert.visible_body_scope(replayed)
    if domain == CONTENT_DOMAIN_PROJECTION:
        return _fold_label_space(visible)
    if domain != CONTENT_DOMAIN_WT:
        raise MirrorBlocked(f"未知的鏡像比對域：{domain}")
    return visible


def build_normalized_md_paragraphs(md_path: str | Path, *, punct_fix: bool,
                                   domain: str = CONTENT_DOMAIN_WT,
                                   fix_typos: bool = True) -> list[str]:
    """相容 API；內容唯一由 W0 replay 產生。"""

    return list(build_normalized_md_snapshot(md_path, punct_fix=punct_fix, domain=domain,
                                             fix_typos=fix_typos)[
        char_assert.DOCUMENT_BODY_STORY
    ])


def build_normalized_md_hashes(md_path: str | Path, *, punct_fix: bool,
                               domain: str = CONTENT_DOMAIN_WT,
                               fix_typos: bool = True) -> list[str]:
    return [paragraph_sha1(line) for line in build_normalized_md_paragraphs(
        md_path, punct_fix=punct_fix, domain=domain, fix_typos=fix_typos
    )]


def _extract_module():
    """延遲載入既有抽取器，避免 build 端產生循環 import。"""
    try:
        import extract_brief  # type: ignore
        return extract_brief
    except ImportError:
        spec = importlib.util.spec_from_file_location("brief_format_extract", _HERE / "extract_brief.py")
        if spec is None or spec.loader is None:
            raise MirrorError("無法載入 extract_brief.py")
        module = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = module
        spec.loader.exec_module(module)
        return module


def extract_markdown(docx_path: str | Path) -> str:
    """以既有 fail-closed extractor 讀取 DOCX；絕不以 python-docx 靜默降級。"""
    source = _absolute(docx_path)
    # 鏡像裁決必須唯讀且 hash／anchor 取自同一份檔：extract_document 遇到追蹤修訂會在
    # 案件目錄落盤「已接受修訂」副本並改讀副本，鏡像路徑一律在此先 fail-closed。
    import docx_safety

    try:
        docx_safety.assert_no_tracked_changes(source, action="鏡像裁決／抽取")
    except docx_safety.DocxSafetyError as exc:
        raise MirrorBlocked(
            f"DOCX 含追蹤修訂，鏡像流程拒絕處理：{exc}。請先在 Word 中接受或拒絕全部修訂。"
        ) from exc
    try:
        return _extract_module().extract_document(source)
    except Exception as exc:
        raise MirrorError(f"無法安全抽取 DOCX：{source}（{exc}）") from exc


def _ensure_mirror_bookmarks(docx_path: str | Path) -> list[str]:
    """只透過 extractor 的 OOXML helper 植入 bookmark，失敗一律不進抽取。"""
    source = _absolute(docx_path)
    try:
        return _extract_module().ensure_mirror_bookmarks(source)
    except Exception as exc:
        raise MirrorError(f"無法安全植入 mirror bookmark：{source}（{exc}）") from exc


def is_mirror_bookmark(anchor: str | None) -> bool:
    return bool(anchor and _MIRROR_BOOKMARK_RE.fullmatch(anchor))


def markdown_paragraph_anchors(markdown: str) -> list[str | None]:
    """由 extractor 中繼資料取得 bookmark；內容裁決另由 OOXML snapshot 執行。"""
    pending_anchor: str | None = None
    anchors: list[str | None] = []
    for line in markdown.splitlines():
        match = _EXTRACT_ANCHOR_RE.match(line)
        if match:
            candidate = match.group(1)
            pending_anchor = candidate if is_mirror_bookmark(candidate) else None
            continue
        if _is_extract_control(line) or not normalize_paragraph(line):
            continue
        anchors.append(pending_anchor)
        pending_anchor = None
    return anchors


def _docx_has_live_numbering(docx_path: str | Path) -> bool:
    """DOCX 的 Word 可見投影與 w:t 快照不同，代表有自動編號 marker（或其他只在投影出現的字）。"""
    try:
        projected = char_assert.visible_projection_docx(docx_path)
        plain = char_assert.visible_body_scope(char_assert.snapshot_docx(docx_path))
    except (char_assert.ExtractProjectionError, char_assert.SnapshotError):
        return False
    return (projected.get(char_assert.DOCUMENT_BODY_STORY)
            != plain.get(char_assert.DOCUMENT_BODY_STORY))


def _docx_body_snapshot(docx_path: str | Path,
                        domain: str = CONTENT_DOMAIN_WT) -> char_assert.Snapshot:
    if domain == CONTENT_DOMAIN_PROJECTION:
        try:
            return _fold_label_space(char_assert.visible_projection_docx(docx_path))
        except char_assert.ExtractProjectionError as exc:
            raise MirrorError(f"無法建立 DOCX 可見投影快照：{docx_path}（{exc}）") from exc
    if domain != CONTENT_DOMAIN_WT:
        raise MirrorBlocked(f"未知的鏡像比對域：{domain}")
    try:
        return char_assert.visible_body_scope(char_assert.snapshot_docx(docx_path))
    except char_assert.SnapshotError as exc:
        raise MirrorError(f"無法建立 DOCX OOXML 內容快照：{docx_path}（{exc}）") from exc


def docx_hashes(docx_path: str | Path, domain: str = CONTENT_DOMAIN_WT) -> list[str]:
    snapshot = _docx_body_snapshot(docx_path, domain)
    return [paragraph_sha1(line) for line in snapshot[char_assert.DOCUMENT_BODY_STORY]]


def docx_paragraph_records(docx_path: str | Path,
                           domain: str = CONTENT_DOMAIN_WT) -> list[tuple[str | None, str]]:
    anchors = markdown_paragraph_anchors(extract_markdown(docx_path))
    hashes = docx_hashes(docx_path, domain)
    if len(anchors) != len(hashes):
        raise MirrorBlocked(
            "DOCX extract anchor 與 W0 OOXML 可見段落數不一致，拒絕以不同視圖建立 map。"
        )
    return list(zip(anchors, hashes))


def document_metadata(docx_path: str | Path) -> dict[str, str | None]:
    """讀取 document.xml 的 SHA1 與 rsidRoot；兩者均用來偵測 Word 重存。"""
    source = _absolute(docx_path)
    try:
        with zipfile.ZipFile(source) as package:
            data = package.read("word/document.xml")
    except (OSError, KeyError, zipfile.BadZipFile) as exc:
        raise MirrorError(f"無法讀取 DOCX 的 word/document.xml：{source}（{exc}）") from exc
    match = _RSID_ROOT_RE.search(data)
    return {
        "document_xml_sha1": hashlib.sha1(data).hexdigest(),
        "rsidRoot": match.group(1).decode("ascii", "replace") if match else None,
    }


def paragraph_para_ids(docx_path: str | Path) -> list[str]:
    """記錄可見的 w14:paraId 供診斷；Word 重存會整批改寫，絕不參與裁決。"""
    source = _absolute(docx_path)
    try:
        with zipfile.ZipFile(source) as package:
            data = package.read("word/document.xml")
    except (OSError, KeyError, zipfile.BadZipFile) as exc:
        raise MirrorError(f"無法讀取 DOCX 的段落 paraId：{source}（{exc}）") from exc
    return [match.group(1).decode("ascii", "replace") for match in _PARA_ID_RE.finditer(data)]


def _validate_paths(md_path: str | Path, docx_path: str | Path, map_path: str | Path | None = None) -> tuple[Path, Path, Path]:
    md = _absolute(md_path)
    docx = _absolute(docx_path)
    expected_map = map_path_for(md)
    map_file = _absolute(map_path) if map_path is not None else expected_map
    if md.parent != docx.parent:
        raise MirrorBlocked("防串台拒絕：MD 與 DOCX 不在同一目錄。")
    if md.stem != docx.stem:
        raise MirrorBlocked("防串台拒絕：MD 與 DOCX basename 不一致。")
    if map_file.parent != md.parent:
        raise MirrorBlocked("防串台拒絕：map.json 與 MD 不在同一目錄。")
    if map_file.name != expected_map.name:
        raise MirrorBlocked("防串台拒絕：map.json 與 MD basename 不一致。")
    return md, docx, map_file


_REQUIRED_FIELDS = {
    "schema_version", "case_id", "party_string", "md_path", "md_basename",
    "docx_path", "docx_basename", "base_paragraph_hashes", "document_xml_sha1",
    "rsidRoot", "last_build", "tool_version",
}
_V57_REQUIRED_FIELDS = _REQUIRED_FIELDS | {"base_paragraph_anchors"}


def read_map(map_path: str | Path) -> dict[str, Any]:
    source = _absolute(map_path)
    try:
        value = json.loads(source.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise MirrorBlocked(f"找不到 map.json：{source}")
    except (OSError, json.JSONDecodeError) as exc:
        raise MapSchemaError(f"map.json 無法安全解析：{source}（{exc}）") from exc
    if not isinstance(value, dict) or not _REQUIRED_FIELDS <= value.keys():
        raise MapSchemaError("map.json 欄位不完整，拒絕猜測或補值。")
    version = value.get("schema_version")
    if version not in _SUPPORTED_SCHEMA_VERSIONS:
        raise MapSchemaError(
            f"不認識的 map.json schema_version={version!r}；拒絕 build。"
        )
    hashes = value.get("base_paragraph_hashes")
    if not isinstance(hashes, list) or not all(isinstance(item, str) for item in hashes):
        raise MapSchemaError("map.json 的 base_paragraph_hashes 不合法。")
    if not isinstance(value.get("case_id"), str) or not value["case_id"]:
        raise MapSchemaError("map.json 的 case_id 不合法。")
    if not isinstance(value.get("party_string"), str) or not value["party_string"]:
        raise MapSchemaError("map.json 的 party_string 不合法。")
    if version == SCHEMA_VERSION:
        if not _V57_REQUIRED_FIELDS <= value.keys():
            raise MapSchemaError("map.json 缺少 bookmark anchor 欄位，拒絕猜測。")
        anchors = value.get("base_paragraph_anchors")
        if (not isinstance(anchors, list) or len(anchors) != len(hashes)
                or not all(isinstance(anchor, str) and is_mirror_bookmark(anchor)
                           for anchor in anchors)
                or len(set(anchors)) != len(anchors)):
            raise MapSchemaError("map.json 的 base_paragraph_anchors 不合法。")
    return value


def _validate_binding(data: dict[str, Any], md: Path, docx: Path, case_id: str, party_string: str) -> None:
    """路徑＋案件識別＋當事人三重綁定；任一不符均禁止寫檔。"""
    if not case_id or not party_string:
        raise MirrorBlocked("防串台拒絕：鏡像 build 必須同時提供非空的 --case-id 與 --expect。")
    expected = {
        "md_path": str(md), "md_basename": md.name,
        "docx_path": str(docx), "docx_basename": docx.name,
    }
    for field, value in expected.items():
        if data.get(field) != value:
            raise MirrorBlocked(f"防串台拒絕：map.json 的 {field} 與本次目標不一致。")
    if data.get("case_id") != case_id:
        raise MirrorBlocked("防串台拒絕：map.json 的 case_id 與本次 --case-id 不一致。")
    if data.get("party_string") != party_string:
        raise MirrorBlocked("防串台拒絕：map.json 的當事人字串與本次 --expect 不一致。")


def _new_map(md: Path, docx: Path, case_id: str, party_string: str, *, punct_fix: bool = True,
             fix_typos: bool = True, md_text: str | None = None) -> dict[str, Any]:
    if not case_id or not party_string:
        raise MirrorBlocked("建立 map.json 必須提供非空的 --case-id 與 --expect。")
    _ensure_mirror_bookmarks(docx)
    # W2：內容裁決唯一走 W0 的 raw-MD 純函式重放＋存檔後 OOXML 快照。hash
    # 只留作 map 的穩定基準／三方定位索引，不能再當成另一套 canonicalization。
    # 先用舊有 w:t 域；只有對不上時才改用 Word 可見投影域（LiveList／活編號：
    # 死編號已由 numbering 顯示，w:t 不含 marker）。選中的域寫進 map，之後的
    # staleness 裁決一律沿用同一域，不在兩域間挑對自己有利的結果。
    first_differences = None
    for domain in CONTENT_DOMAINS:
        if domain == CONTENT_DOMAIN_PROJECTION and not _docx_has_live_numbering(docx):
            # 沒有自動編號時投影域只會多做「摺疊標籤後空白」，不能拿它把真實差異
            # （例如「1. 5萬元」對「1.5萬元」）解釋掉。
            break
        md_snapshot = build_normalized_md_snapshot(md, punct_fix=punct_fix, fix_typos=fix_typos,
                                                   md_text=md_text, domain=domain)
        try:
            docx_snapshot = _docx_body_snapshot(docx, domain)
        except MirrorError:
            if domain == CONTENT_DOMAIN_WT:
                raise
            break
        differences = char_assert.compare_snapshots(md_snapshot, docx_snapshot)
        if not differences:
            break
        if first_differences is None:
            first_differences = differences
    if differences:
        raise MirrorBlocked(
            "拒絕建立 map.json：MD 純函式重放與 DOCX OOXML 快照有 {} 筆未解釋差異，"
            "請先人工裁決。".format(len(first_differences or differences))
        )
    current_md_hashes = [
        paragraph_sha1(line)
        for line in md_snapshot[char_assert.DOCUMENT_BODY_STORY]
    ]
    records = docx_paragraph_records(docx, domain)
    current_docx_hashes = [item[1] for item in records]
    if current_md_hashes != current_docx_hashes:
        raise MirrorBlocked("拒絕建立 map.json：OOXML snapshot 與 map hash 索引不一致。")
    anchors = [item[0] for item in records]
    if (len(anchors) != len(current_docx_hashes)
            or not all(is_mirror_bookmark(anchor) for anchor in anchors)
            or len(set(anchors)) != len(anchors)):
        raise MirrorBlocked("拒絕建立 map.json：DOCX paragraph mirror bookmark 不完整或重複。")
    metadata = document_metadata(docx)
    return {
        "schema_version": SCHEMA_VERSION,
        "case_id": case_id,
        "party_string": party_string,
        "md_path": str(md),
        "md_basename": md.name,
        "docx_path": str(docx),
        "docx_basename": docx.name,
        "base_paragraph_hashes": current_md_hashes,
        "base_paragraph_anchors": anchors,
        "base_w14_para_ids": paragraph_para_ids(docx),
        "build_normalization": {
            "invisible_removed": True,
            "punct_fix": punct_fix,
            "fix_typos": fix_typos,
        },
        "content_domain": domain,
        "document_xml_sha1": metadata["document_xml_sha1"],
        "rsidRoot": metadata["rsidRoot"],
        "last_build": datetime.now().astimezone().isoformat(timespec="seconds"),
        "tool_version": TOOL_VERSION,
    }


def write_map(map_path: str | Path, data: dict[str, Any]) -> Path:
    """以同目錄原子 replace 更新 map，避免半寫入成為繞過偵測的缺口。"""
    destination = _absolute(map_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix="." + destination.name + ".", suffix=".tmp", dir=destination.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(data, handle, ensure_ascii=False, indent=2, sort_keys=True)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary, destination)
    finally:
        try:
            os.unlink(temporary)
        except FileNotFoundError:
            pass
    return destination


def _atomic_write_text(destination: str | Path, content: str) -> Path:
    """原子寫入 MD；extract／--take-docx 不可留下半份工作稿。"""
    target = _absolute(destination)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix="." + target.name + ".", suffix=".tmp", dir=target.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary, target)
    finally:
        try:
            os.unlink(temporary)
        except FileNotFoundError:
            pass
    return target


def _snapshot_root(override: str | Path | None = None) -> Path:
    """解析本機快照根目錄；已知雲端／NAS 掛載點一律拒用。"""
    raw = override or os.environ.get("BRIEF_FORMAT_SNAPSHOT_ROOT") or DEFAULT_SNAPSHOT_ROOT
    # resolve symlink，避免以本機路徑名稱連到 Drive／NAS 而繞過熱寫政策。
    root = _absolute(raw).resolve()
    prohibited_prefixes = (Path("/Volumes"), Path("/Network"), Path("/System/Volumes"))
    if any(root == prefix or prefix in root.parents for prefix in prohibited_prefixes):
        raise MirrorBlocked("快照路徑不可位於 NAS／掛載磁碟。")
    parts = {part.lower() for part in root.parts}
    if "cloudstorage" in parts or "gdrive-ai-memory" in parts or "google drive" in parts:
        raise MirrorBlocked("快照路徑不可位於 Drive／雲端同步目錄。")
    return root


def _snapshot_limits() -> tuple[int, int]:
    def integer(name: str, default: int) -> int:
        raw = os.environ.get(name, str(default))
        try:
            value = int(raw)
        except ValueError as exc:
            raise MirrorBlocked(f"{name} 必須是正整數。") from exc
        if value <= 0:
            raise MirrorBlocked(f"{name} 必須是正整數。")
        return value
    return (integer("BRIEF_FORMAT_SNAPSHOT_TTL_DAYS", DEFAULT_SNAPSHOT_TTL_DAYS),
            integer("BRIEF_FORMAT_SNAPSHOT_MAX_COUNT", DEFAULT_SNAPSHOT_MAX_COUNT))


_SNAPSHOT_BUCKET_RE = re.compile(r"^mirror-.+?-src([0-9a-f]{12})-")


def _snapshot_bucket(path: Path) -> str:
    """設計見 docs/DESIGN.md。"""
    match = _SNAPSHOT_BUCKET_RE.match(path.name)
    return match.group(1) if match else "legacy"


def _source_fingerprint(source: Path) -> str:
    return hashlib.sha1(str(source).encode("utf-8")).hexdigest()[:12]


def prune_snapshots(snapshot_root: str | Path | None = None, *, now: float | None = None) -> list[Path]:
    """依 TTL 與最多份數清理本工具快照；只觸及該明確根目錄的檔案。"""
    root = _snapshot_root(snapshot_root)
    ttl_days, max_count = _snapshot_limits()
    if not root.exists():
        return []
    if not root.is_dir():
        raise MirrorBlocked(f"快照路徑不是目錄：{root}")
    current = datetime.now().timestamp() if now is None else now
    removed: list[Path] = []
    snapshots = [path for path in root.iterdir() if path.is_file() and path.name.startswith("mirror-")]
    for path in snapshots:
        try:
            if current - path.stat().st_mtime > ttl_days * 86400:
                path.unlink()
                removed.append(path)
        except OSError as exc:
            raise MirrorBlocked(f"快照 TTL 清理失敗：{path}（{exc}）") from exc
    retained = sorted((path for path in root.iterdir()
                       if path.is_file() and path.name.startswith("mirror-")),
                      key=lambda path: path.stat().st_mtime, reverse=True)
    buckets: dict[str, list[Path]] = {}
    for path in retained:
        buckets.setdefault(_snapshot_bucket(path), []).append(path)
    excess = [path for paths in buckets.values() for path in paths[max_count:]]
    for path in excess:
        try:
            path.unlink()
            removed.append(path)
        except OSError as exc:
            raise MirrorBlocked(f"快照份數上限清理失敗：{path}（{exc}）") from exc
    return removed


def snapshot_overwritten_side(source_path: str | Path, side: str,
                              snapshot_root: str | Path | None = None) -> Path:
    """快照即將被覆蓋的單側；任何失敗都會在覆蓋前丟出例外。"""
    source = _absolute(source_path)
    if not source.is_file():
        raise MirrorBlocked(f"無法快照不存在的將覆蓋側：{source}")
    root = _snapshot_root(snapshot_root)
    try:
        root.mkdir(mode=0o700, parents=True, exist_ok=True)
        if not root.is_dir():
            raise OSError("不是目錄")
        prune_snapshots(root)
        stamp = datetime.now().astimezone().strftime("%Y%m%dT%H%M%S%f%z")
        # 來源路徑指紋放在 side 之前，保留既有「…-{side}-{檔名}」結尾供使用者辨識。
        destination = root / f"mirror-{stamp}-src{_source_fingerprint(source)}-{side}-{source.name}"
        fd, temporary = tempfile.mkstemp(prefix=".mirror-snapshot-", suffix=".tmp", dir=root)
        os.close(fd)
        try:
            shutil.copyfile(source, temporary)
            os.replace(temporary, destination)
        finally:
            try:
                os.unlink(temporary)
            except FileNotFoundError:
                pass
        # copyfile 的時間戳為本次快照，不繼承來源舊 mtime；TTL 才能正確工作。
        os.utime(destination, None)
        prune_snapshots(root)
        return destination
    except MirrorError:
        raise
    except OSError as exc:
        raise MirrorBlocked(f"快照建立失敗，拒絕覆蓋：{source}（{exc}）") from exc


def _ensure_clean_worktree(path: str | Path) -> Path:
    """逃生口只能在 git clean 的工作樹執行，避免把未提交工作當成可丟棄側。"""
    location = _absolute(path)
    root_result = subprocess.run(
        ["git", "-C", str(location.parent), "rev-parse", "--show-toplevel"],
        text=True, capture_output=True, check=False,
    )
    if root_result.returncode != 0:
        raise MirrorBlocked("逃生口需要可驗證的 Git working tree，找不到 git repository。")
    git_root = Path(root_result.stdout.strip())
    status = subprocess.run(
        ["git", "-C", str(git_root), "status", "--porcelain=v1"],
        text=True, capture_output=True, check=False,
    )
    if status.returncode != 0:
        raise MirrorBlocked("無法檢查 Git working tree，拒絕執行逃生口。")
    if status.stdout.strip():
        raise MirrorBlocked("Git working tree dirty：拒絕執行 --take-md／--take-docx。")
    return git_root


def capture_current_map(md_path: str | Path, docx_path: str | Path, case_id: str, party_string: str,
                        *, punct_fix: bool = True, fix_typos: bool = True) -> Path:
    """在成功 build / extract 後記錄新的共同 base 快照。"""
    md, docx, map_file = _validate_paths(md_path, docx_path)
    return write_map(map_file, _new_map(md, docx, case_id, party_string, punct_fix=punct_fix,
                                        fix_typos=fix_typos))


def _map_punct_fix(data: dict[str, Any]) -> bool:
    """讀取建立 map 時的 build 正規化政策；舊 map 一律採嚴格原始比對。"""
    policy = data.get("build_normalization")
    if policy is None:
        return False
    if (not isinstance(policy, dict)
            or policy.get("invisible_removed") is not True
            or not isinstance(policy.get("punct_fix"), bool)):
        raise MapSchemaError("map.json 的 build_normalization 不合法，拒絕猜測。")
    return policy["punct_fix"]


def recorded_punct_fix(md_path: str | Path) -> bool | None:
    """回傳 MD 同 basename map.json 記錄的標點政策；沒有 map 或無法讀取時回 None。

    讀取失敗不在此處裁決：交給 prepare_build 以完整錯誤訊息 fail-closed。
    """
    map_file = map_path_for(md_path)
    if not map_file.exists():
        return None
    try:
        return _map_punct_fix(read_map(map_file))
    except MirrorError:
        return None


def _map_fix_typos(data: dict[str, Any]) -> bool:
    """設計見 docs/DESIGN.md。"""
    policy = data.get("build_normalization")
    value = policy.get("fix_typos", True) if isinstance(policy, dict) else True
    if not isinstance(value, bool):
        raise MapSchemaError("map.json 的 build_normalization.fix_typos 不合法，拒絕猜測。")
    return value


def map_comparison_hashes(md_path: str | Path, docx_path: str | Path,
                          map_path: str | Path) -> tuple[list[str], list[str]]:
    """依 map 記錄的正規化政策與比對域，回傳 MD 與 DOCX 目前的段落 hash（唯讀）。

    precommit 等只驗不改的入口必須用與 map base 相同的 domain，否則 extract 或
    LiveList 建立的鏡像對會被誤判不一致。
    """
    data = read_map(map_path)
    domain = _map_content_domain(data)
    mine = build_normalized_md_hashes(md_path, punct_fix=_map_punct_fix(data), domain=domain,
                                      fix_typos=_map_fix_typos(data))
    theirs = docx_hashes(docx_path, domain)
    return mine, theirs


def _map_content_domain(data: dict[str, Any]) -> str:
    """讀取建立 map 時選定的比對域；舊 map 未記錄者一律是 w:t 域。"""
    domain = data.get("content_domain", CONTENT_DOMAIN_WT)
    if domain not in CONTENT_DOMAINS:
        raise MapSchemaError("map.json 的 content_domain 不認識，拒絕猜測。")
    return domain


def _changed_indexes(left: tuple[str, ...], right: tuple[str, ...], limit: int = 6) -> str:
    changed = [str(index + 1) for index in range(max(len(left), len(right)))
               if (left[index] if index < len(left) else None) != (right[index] if index < len(right) else None)]
    if not changed:
        return "無"
    suffix = "…" if len(changed) > limit else ""
    return "、".join(changed[:limit]) + suffix


def three_way_summary(base: tuple[str, ...], mine: tuple[str, ...], theirs: tuple[str, ...]) -> str:
    """只輸出段落位置與 hash 摘要，不把案件文字印到 console。"""
    return (
        "三方 diff 摘要（段落內容 hash）："
        f"base={len(base)}、mine={len(mine)}、theirs={len(theirs)}；"
        f"mine≠base 段={_changed_indexes(base, mine)}；"
        f"theirs≠base 段={_changed_indexes(base, theirs)}。"
    )


def locate_paragraphs(base_hashes: tuple[str, ...], base_anchors: tuple[str, ...],
                      current_hashes: tuple[str, ...], current_anchors: tuple[str | None, ...]
                      ) -> list[ParagraphLocation]:
    """依 hash → bookmark → 原段落序號定位，絕不把 paraId 當錨點。

    hash 相同者仍是內容真源；只有 hash 無法指向同一現場段落時才使用自植
    bookmark。三層都沒有候選才回傳 ``unlocated``，供呼叫端 fail-closed。
    """
    if len(base_hashes) != len(base_anchors):
        raise MirrorBlocked("map.json hash 與 bookmark anchor 長度不一致，拒絕定位。")
    available = set(range(len(current_hashes)))
    locations: list[ParagraphLocation] = []

    def choose(candidates: list[int], preferred: int) -> int:
        if preferred in candidates:
            return preferred
        return min(candidates, key=lambda index: (abs(index - preferred), index))

    for base_index, (base_hash, base_anchor) in enumerate(zip(base_hashes, base_anchors)):
        hash_candidates = [index for index in available if current_hashes[index] == base_hash]
        if hash_candidates:
            current_index = choose(hash_candidates, base_index)
            available.remove(current_index)
            locations.append(ParagraphLocation(base_index, current_index, "hash", False))
            continue
        bookmark_candidates = [
            index for index in available
            if current_anchors[index] == base_anchor and is_mirror_bookmark(base_anchor)
        ]
        if bookmark_candidates:
            current_index = choose(bookmark_candidates, base_index)
            available.remove(current_index)
            locations.append(ParagraphLocation(
                base_index, current_index, "bookmark",
                current_hashes[current_index] != base_hash,
            ))
            continue
        if base_index in available:
            available.remove(base_index)
            locations.append(ParagraphLocation(
                base_index, base_index, "index", current_hashes[base_index] != base_hash,
            ))
            continue
        locations.append(ParagraphLocation(base_index, None, "unlocated", True))
    return locations


def location_summary(locations: list[ParagraphLocation]) -> str:
    counts = {method: sum(item.method == method for item in locations)
              for method in ("hash", "bookmark", "index", "unlocated")}
    edited = [str(item.base_index + 1) for item in locations
              if item.method == "bookmark" and item.content_changed]
    summary = ("三層定位（hash→bookmark→段落序號）："
               f"hash={counts['hash']}、bookmark={counts['bookmark']}、"
               f"index={counts['index']}、無法定位={counts['unlocated']}。")
    if edited:
        summary += " hash 已變但 bookmark 命中之 DOCX 編輯段=" + "、".join(edited) + "。"
    return summary


def prepare_build(md_path: str | Path, docx_path: str | Path, case_id: str, party_string: str,
                  *, punct_fix: bool = True) -> MirrorDecision:
    """執行狀態機與四象限裁決；此函式沒有任何寫入副作用。"""
    md, docx, map_file = _validate_paths(md_path, docx_path)
    if not md.is_file():
        raise MirrorBlocked(f"找不到 MD：{md}")
    if not case_id or not party_string:
        raise MirrorBlocked("鏡像 build 必須同時提供非空的 --case-id 與 --expect。")

    if not docx.exists():
        if map_file.exists():
            _validate_binding(read_map(map_file), md, docx, case_id, party_string)
        return MirrorDecision("build", True, False, False, (),
                              tuple(build_normalized_md_hashes(md, punct_fix=punct_fix)), (),
                              "DOCX 不存在：純起草流程，允許 build 並建立／更新 map.json。")

    if not map_file.exists():
        raise MirrorBlocked(
            "拒絕 build：DOCX 已存在但 map.json 不存在（unknown）。"
            "請先跑 mirror_map.py extract；不得以刪除 map.json 繞過 Word 介入偵測。"
        )

    data = read_map(map_file)
    _validate_binding(data, md, docx, case_id, party_string)
    if data["schema_version"] != SCHEMA_VERSION:
        raise MirrorBlocked(
            "map.json 沒有 bookmark anchor；請先以 mirror_map.py extract 重新建立 base。"
        )
    map_punct_fix = _map_punct_fix(data)
    if map_punct_fix != punct_fix:
        raise MirrorBlocked(
            "鏡像 build 的 --no-punct-fix 與建立 map.json 時的授權正規化設定不一致；"
            "請維持原設定，或先 extract 重新建立 base。"
        )
    domain = _map_content_domain(data)
    base = tuple(data["base_paragraph_hashes"])
    mine = tuple(build_normalized_md_hashes(md, punct_fix=punct_fix, domain=domain,
                                            fix_typos=_map_fix_typos(data)))
    docx_records = docx_paragraph_records(docx, domain)
    theirs = tuple(item[1] for item in docx_records)
    locations = locate_paragraphs(
        base, tuple(data["base_paragraph_anchors"]), theirs,
        tuple(item[0] for item in docx_records),
    )
    locator_detail = location_summary(locations)
    metadata = document_metadata(docx)
    word_intervened = (
        metadata["document_xml_sha1"] != data.get("document_xml_sha1")
        or metadata["rsidRoot"] != data.get("rsidRoot")
    )
    md_changed, docx_changed = mine != base, theirs != base
    if not md_changed and not docx_changed:
        detail = "MD 與 DOCX 均未變更：no-op。"
        detail += " " + locator_detail
        if word_intervened:
            detail += " 偵測到 Word 重存（rsidRoot/document.xml 已變）；下次可 build 時必走完整重建。"
        return MirrorDecision("no-op", False, False, word_intervened, base, mine, theirs, detail)
    if md_changed and not docx_changed:
        detail = "只有 MD 內容變更：允許 build。"
        detail += " " + locator_detail
        if word_intervened:
            detail += " 偵測到 Word 重存；Patch 快路徑作廢，本次將走完整重建。"
        return MirrorDecision("build", True, False, word_intervened, base, mine, theirs, detail)
    if not md_changed and docx_changed:
        return MirrorDecision(
            "block-docx", False, True, word_intervened, base, mine, theirs,
            "只有 DOCX 內容變更：拒絕 build，請先 extract-first。 " + locator_detail,
        )
    return MirrorDecision(
        "block-conflict", True, True, word_intervened, base, mine, theirs,
        "MD 與 DOCX 都有內容變更：拒絕同步，需由人裁決。 "
        + three_way_summary(base, mine, theirs) + " " + locator_detail,
    )


def describe_decision(decision: MirrorDecision) -> str:
    prefix = {
        "build": "MIRROR BUILD",
        "no-op": "MIRROR NO-OP",
        "block-docx": "MIRROR BLOCKED",
        "block-conflict": "MIRROR CONFLICT",
    }[decision.action]
    return f"{prefix}: {decision.detail}"


def _build_module():
    """延遲載入 build 通道，避免 mirror_map ↔ build_brief 的 import cycle。"""
    try:
        import build_brief  # type: ignore
        return build_brief
    except ImportError:
        spec = importlib.util.spec_from_file_location("brief_format_build", _HERE / "build_brief.py")
        if spec is None or spec.loader is None:
            raise MirrorBlocked("無法載入 build_brief.py")
        module = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = module
        spec.loader.exec_module(module)
        return module


def take_conflict_side(md_path: str | Path, docx_path: str | Path, case_id: str,
                       party_string: str, take: str,
                       snapshot_root: str | Path | None = None) -> tuple[Path, Path]:
    """明示處置「兩邊都改」衝突；快照失敗絕不覆蓋。

    ``take='md'`` 以 MD 完整重建 DOCX；``take='docx'`` 以 DOCX fresh extract 覆蓋 MD。
    這是資料恢復逃生口，不是 Patch 快路徑。
    """
    if take not in {"md", "docx"}:
        raise MirrorBlocked("逃生口只接受 take='md' 或 take='docx'。")
    md, docx, _map_file = _validate_paths(md_path, docx_path)
    map_policy_punct_fix = _map_punct_fix(read_map(_map_file))
    decision = prepare_build(md, docx, case_id, party_string, punct_fix=map_policy_punct_fix)
    if decision.action != "block-conflict":
        raise MirrorBlocked("--take-md／--take-docx 僅可處理『MD 與 DOCX 都已變更』衝突。")
    _ensure_clean_worktree(md)
    discarded = docx if take == "md" else md
    discarded_kind = "docx" if take == "md" else "md"
    snapshot = snapshot_overwritten_side(discarded, f"discard-{discarded_kind}", snapshot_root)
    print(f"快照已建立（本機）：{snapshot}")
    side_name = "DOCX" if take == "md" else "MD"
    print(f"--take-{take} 將丟棄 {side_name} 側：{three_way_summary(decision.base_hashes, decision.md_hashes, decision.docx_hashes)}")
    try:
        with word_lock(docx):
            if take == "md":
                _build_module().build_brief(str(md), str(docx), punct_fix=map_policy_punct_fix)
            else:
                _ensure_mirror_bookmarks(docx)
                _atomic_write_text(md, extract_markdown(docx) + "\n")
            if take == "md":
                map_file = capture_current_map(
                    md, docx, case_id, party_string, punct_fix=map_policy_punct_fix
                )
            else:
                # MD 是 DOCX 的原樣抽取，記法與 extract 一致：不重放標點與錯字。
                map_file = capture_current_map(
                    md, docx, case_id, party_string, punct_fix=False, fix_typos=False
                )
    except MirrorError:
        raise
    except Exception as exc:
        raise MirrorBlocked(f"逃生口覆蓋失敗；快照保留在 {snapshot}：{exc}") from exc
    print(f"逃生口完成：map.json 已更新：{map_file}")
    return snapshot, map_file


def _word_guard_path() -> Path:
    """回傳這台機器要用的鎖程式路徑；指定了卻不存在時由 _word_guard_module 拒跑。"""
    override = os.environ.get("BRIEF_FORMAT_WORD_GUARD", "").strip()
    if override:
        return Path(override).expanduser()
    return _BUNDLED_WORD_GUARD


def _login_home() -> Path | None:
    """登入帳號的家目錄（不受 HOME 環境變數影響）；查不到時回 None。"""
    try:
        import pwd
        return Path(pwd.getpwuid(os.getuid()).pw_dir)
    except Exception:
        return None


def _word_guard_module():
    path = _word_guard_path()
    if not path.is_file():
        raise MirrorBlocked(f"找不到指定的 word_guard.py：{path}")
    key = str(path.resolve())
    cached = _WORD_GUARD_MODULES.get(key)
    if cached is not None:
        return cached
    name = f"brief_format_word_guard_{len(_WORD_GUARD_MODULES)}"
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None or spec.loader is None:
        raise MirrorBlocked(f"無法載入 word_guard.py：{path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    try:
        spec.loader.exec_module(module)
    except Exception as exc:
        sys.modules.pop(spec.name, None)
        raise MirrorBlocked(f"無法載入 word_guard.py：{path}：{exc}") from exc
    missing = [name for name in _WORD_GUARD_REQUIRED_ATTRS if not hasattr(module, name)]
    if missing:
        sys.modules.pop(spec.name, None)
        raise MirrorBlocked(f"word_guard.py 缺少必要介面 {', '.join(missing)}：{path}")
    _WORD_GUARD_MODULES[key] = module
    if path == _BUNDLED_WORD_GUARD:
        print(f"提示：這台機器沒有共用 word_guard.py，鏡像鎖改用技能內附備援鎖 {path.name}",
              file=sys.stderr)
    return module


@contextmanager
def word_lock(target_docx: str | Path) -> Iterator[None]:
    """沿用 word_guard.word_lock；沒有共用 word_guard 的機器改用內附 flock 備援鎖。"""
    guard = _word_guard_module()
    owner = f"brief-format-v{TOOL_VERSION}:{os.getpid()}"
    try:
        with guard.word_lock(str(_absolute(target_docx)), owner=owner, wait=0,
                             reason="brief-format mirror build "):
            yield
    except guard.LockBusy as exc:
        raise MirrorBlocked(f"防串台鎖被占用，拒絕 build：{exc}") from exc
    except guard.WordGuardError as exc:
        raise MirrorBlocked(f"word_guard 無法安全取得鎖：{exc}") from exc


def conflict_copies(docx_path: str | Path) -> list[Path]:
    """回傳較 map.last_build 晚的雲端同步衝突副本；沒有 map 時不猜。"""
    docx = _absolute(docx_path)
    map_file = map_path_for_docx(docx)
    if not map_file.exists():
        return []
    try:
        data = read_map(map_file)
        last_build = datetime.fromisoformat(str(data["last_build"])).timestamp()
    except (MirrorError, TypeError, ValueError, OverflowError):
        return []
    base = re.escape(docx.stem)
    pattern = re.compile(rf"^{base}(?: \(\d+\)|\s*的副本(?: \(\d+\))?)\.docx$", re.IGNORECASE)
    result = []
    for candidate in docx.parent.glob("*.docx"):
        if candidate == docx or not pattern.fullmatch(candidate.name):
            continue
        try:
            if candidate.stat().st_mtime > last_build:
                result.append(candidate)
        except OSError:
            continue
    return sorted(result)


def _cli_extract(args: argparse.Namespace) -> int:
    docx = _absolute(args.docx)
    md = _absolute(args.output) if args.output else docx.with_suffix(".md")
    try:
        _md, _docx, map_path = _validate_paths(md, docx)
        # extract 會原地植入 bookmark 改寫 DOCX，必須與 build／resolve 同樣持有 Word 鎖。
        with word_lock(docx):
            return _cli_extract_locked(args, md, docx, map_path)
    except MirrorError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


def _cli_extract_locked(args: argparse.Namespace, md: Path, docx: Path, map_path: Path) -> int:
    snapshot: Path | None = None
    try:
        _ensure_mirror_bookmarks(docx)
        markdown = extract_markdown(docx)
        md_content = markdown + "\n"
        # 先在記憶體完成 MD↔DOCX 裁決，通過後才碰磁碟上的 MD：目前無法對位的
        # DOCX（活編號、軟換行等）必須 fail-closed，且既有 MD 原封不動。
        # extract 不會經過 build；它的可見 DOCX 與新 MD 必須嚴格原樣對位，
        # 因此標點與錯字規則都不重放，map 的標點政策記為關閉，不能假裝已做過正規化。
        map_data = _new_map(md, docx, args.case_id, args.expect, punct_fix=False,
                            fix_typos=False, md_text=md_content)
        if md.exists():
            snapshot = snapshot_overwritten_side(md, "extract-overwrite-md", args.snapshots_root)
        _atomic_write_text(md, md_content)
        map_file = write_map(map_path, map_data)
    except MirrorError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        if snapshot is not None:
            print(f"MD 原稿備份（本機）：{snapshot}", file=sys.stderr)
        return 2
    print(f"extract 完成：{md}")
    if snapshot is not None:
        print(f"MD 原稿已自動備份（本機）：{snapshot}")
    print(f"map.json：{map_file}")
    return 0


def _cli_resolve(args: argparse.Namespace) -> int:
    take = "md" if args.take_md else "docx"
    try:
        take_conflict_side(args.md, args.docx, args.case_id, args.expect, take, args.snapshots_root)
    except MirrorError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="brief-format map.json／bookmark 鏡像層")
    sub = parser.add_subparsers(dest="command", required=True)
    extract = sub.add_parser("extract", help="DOCX→MD，並建立同 basename 的 map.json")
    extract.add_argument("docx", help="來源 DOCX")
    extract.add_argument("-o", "--output", help="輸出 MD（預設同 basename）")
    extract.add_argument("--case-id", required=True, help="本次案件識別碼（精確比對）")
    extract.add_argument("--expect", required=True, help="當事人字串（精確比對）")
    extract.add_argument("--snapshots-root", help="既有 MD 覆寫前的本機快照根目錄；雲端與 NAS 路徑拒用")
    resolve = sub.add_parser(
        "resolve",
        help="僅在兩邊都改衝突時明示取一側；先快照被覆蓋側，Git dirty 時拒跑",
    )
    resolve.add_argument("md", help="與 DOCX 同目錄同 basename 的 MD")
    resolve.add_argument("docx", help="與 MD 同目錄同 basename 的 DOCX")
    resolve.add_argument("--case-id", required=True, help="須與 map.json 精確一致")
    resolve.add_argument("--expect", required=True, help="須與 map.json 精確一致")
    choice = resolve.add_mutually_exclusive_group(required=True)
    choice.add_argument("--take-md", action="store_true", help="明示以 MD 重建 DOCX（快照舊 DOCX）")
    choice.add_argument("--take-docx", action="store_true", help="明示以 DOCX 覆蓋 MD（快照舊 MD）")
    resolve.add_argument("--snapshots-root", help="本機快照根目錄；雲端與 NAS 路徑拒用")
    args = parser.parse_args(argv)
    if args.command == "extract":
        return _cli_extract(args)
    if args.command == "resolve":
        return _cli_resolve(args)
    parser.error("未知命令")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
