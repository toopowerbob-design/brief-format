#!/usr/bin/env python3
"""將書狀 DOCX 抽取為 Markdown，並把 Word 活編號固化為死編號。

本模組是 brief-format 鏡像轉譯層的 Extract 通道。它刻意採取
fail-closed 策略：修訂追蹤、不能解析的活編號，或不能安全走訪的文字框
都會拒絕產出，避免看似成功卻少字的 Markdown 進入下一個通道。

用法：
    python3 extract_brief.py input.docx [-o output.md]
"""

from __future__ import annotations

import argparse
import hmac
import os
import re
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterator, Optional

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from lxml import etree

import char_assert

from docx_safety import (
    DocxSafetyError,
    TrackedChangesError as _CommonTrackedChangesError,
    RevisionAcceptanceResult,
    accept_all_revisions,
    assert_no_tracked_changes as _assert_no_tracked_changes,
    print_revision_notice,
)


WNS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
MIRROR_BOOKMARK_PREFIX = "_mir_p"
_MIRROR_BOOKMARK_RE = re.compile(r"_mir_p\d{4,}\Z")


class ExtractError(RuntimeError):
    """安全抽取失敗；CLI 應以非零狀態碼結束。"""


class TrackedChangesError(ExtractError):
    """來源仍有 Word 修訂追蹤，python-docx 會靜默略過其中部分文字。"""


class NumberingResolutionError(ExtractError):
    """活編號無法確定地轉為死編號。"""


class UnsupportedContentError(ExtractError):
    """偵測到本版不能完整保留的文字內容。"""


class BookmarkError(ExtractError):
    """鏡像 bookmark 無法安全建立、保留或對位。"""


class ExtractAssertionBlocked(ExtractError):
    """W3 strict 模式發現未解釋投影差異，最終 Markdown 不得產生。"""



def is_mirror_bookmark(name: Optional[str]) -> bool:
    """回傳是否為本工具唯一認可的不可見段落錨點名稱。"""
    return bool(name and _MIRROR_BOOKMARK_RE.fullmatch(name))


def paragraph_mirror_bookmark(paragraph: Paragraph) -> Optional[str]:
    """取得段落直屬的 mirror bookmark；不把任意使用者 bookmark 當成錨點。"""
    names = [item.get(qn("w:name")) for item in paragraph._p.xpath("./w:bookmarkStart")]
    matched = [name for name in names if is_mirror_bookmark(name)]
    if len(matched) > 1:
        raise BookmarkError(f"同一段落有多個 mirror bookmark，拒絕猜測：{matched}")
    return matched[0] if matched else None


def _all_body_paragraph_elements(document: Document):
    """依 document.xml 的文序走訪本文、表格與文字框的所有 w:p。"""
    return list(document._body._element.xpath(".//w:p"))


def _next_bookmark_id(document: Document) -> int:
    identifiers: list[int] = []
    for start in document._body._element.xpath(".//w:bookmarkStart"):
        raw = start.get(qn("w:id"))
        if raw is not None and raw.isdigit():
            identifiers.append(int(raw))
    return max(identifiers, default=-1) + 1


def _next_mirror_number(names: set[str]) -> int:
    numbers = [int(name[len(MIRROR_BOOKMARK_PREFIX):]) for name in names
               if is_mirror_bookmark(name)]
    return max(numbers, default=0) + 1


def _append_bookmark(paragraph_element, name: str, identifier: int) -> None:
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(identifier))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(identifier))
    p_pr = paragraph_element.find(WNS + "pPr")
    paragraph_element.insert(1 if p_pr is not None else 0, start)
    paragraph_element.append(end)


def _validate_existing_mirror_bookmarks(document: Document) -> set[str]:
    """檢查 name/id 唯一性與起迄配對；壞 anchor 不可靜默覆寫。"""
    names: set[str] = set()
    starts: set[str] = set()
    ends: set[str] = set()
    for start in document._body._element.xpath(".//w:bookmarkStart"):
        name = start.get(qn("w:name"))
        if is_mirror_bookmark(name):
            if name in names:
                raise BookmarkError(f"mirror bookmark 名稱重複：{name}")
            names.add(name)
            identifier = start.get(qn("w:id"))
            if identifier is None:
                raise BookmarkError(f"mirror bookmark 缺少 w:id：{name}")
            starts.add(identifier)
    for end in document._body._element.xpath(".//w:bookmarkEnd"):
        identifier = end.get(qn("w:id"))
        if identifier is not None:
            ends.add(identifier)
    if not starts <= ends:
        raise BookmarkError("mirror bookmark 起迄不完整，拒絕靜默補寫。")
    return names


def _save_document_atomically(document: Document, destination: Path) -> None:
    """先寫同目錄暫存檔，再 replace；bookmark 植入不可留下半個 DOCX。"""
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix="." + destination.stem + ".", suffix=".docx", dir=destination.parent)
    os.close(fd)
    try:
        document.save(temporary)
        os.replace(temporary, destination)
    finally:
        try:
            os.unlink(temporary)
        except FileNotFoundError:
            pass


def ensure_mirror_bookmarks(path: str | Path) -> list[str]:
    """為本文每一個段落植入不可見 bookmark，並原子回寫 DOCX。

    只由鏡像受控入口呼叫。bookmark 不含文字 run，因此不會改變可見文字或段數。
    """
    source = Path(path)
    # 這條路會用 python-docx 重存 DOCX；必須早於 Document()，否則 bookmark
    # 寫回本身就可能把 w:ins 等容器內的文字吃掉。
    assert_no_tracked_changes(source)
    try:
        document = Document(source)
    except Exception as exc:
        raise BookmarkError(f"無法開啟 DOCX 以植入 mirror bookmark：{source}") from exc
    names = _validate_existing_mirror_bookmarks(document)
    identifier = _next_bookmark_id(document)
    number = _next_mirror_number(names)
    changed = False
    for element in _all_body_paragraph_elements(document):
        paragraph = Paragraph(element, document)
        if paragraph_mirror_bookmark(paragraph):
            continue
        name = f"{MIRROR_BOOKMARK_PREFIX}{number:04d}"
        while name in names:
            number += 1
            name = f"{MIRROR_BOOKMARK_PREFIX}{number:04d}"
        _append_bookmark(element, name, identifier)
        names.add(name)
        identifier += 1
        number += 1
        changed = True
    if changed:
        try:
            _save_document_atomically(document, source)
        except OSError as exc:
            raise BookmarkError(f"mirror bookmark 植入回寫失敗：{source}（{exc}）") from exc
    return sorted(names)


def apply_mirror_bookmarks(document: Document, anchor_names: list[Optional[str]]) -> int:
    """把 extract 保留的 anchor 回寫到 build 產出的每一正文段。

    無 extract 控制註解的新段落會取得下一個可用名稱；因此 build 後所有正文段都有
    anchor，但既有 `_mir_pNNNN` 名稱絕不被改號。
    """
    paragraphs = list(document.paragraphs)
    if len(paragraphs) != len(anchor_names):
        raise BookmarkError("build 段落與 mirror anchor 數量不一致，拒絕錯位寫入。")
    requested = [name for name in anchor_names if name is not None]
    if any(not is_mirror_bookmark(name) for name in requested):
        raise BookmarkError("extract 控制註解含不合法的 mirror bookmark 名稱。")
    if len(set(requested)) != len(requested):
        raise BookmarkError("extract 控制註解重複指定 mirror bookmark，拒絕錯位寫入。")
    names = _validate_existing_mirror_bookmarks(document)
    identifier = _next_bookmark_id(document)
    number = _next_mirror_number(names | set(requested))
    written = 0
    for paragraph, requested_name in zip(paragraphs, anchor_names):
        existing = paragraph_mirror_bookmark(paragraph)
        if existing:
            if requested_name and existing != requested_name:
                raise BookmarkError("build 既有 mirror bookmark 與 extract anchor 不一致。")
            continue
        name = requested_name
        if name is None:
            name = f"{MIRROR_BOOKMARK_PREFIX}{number:04d}"
            while name in names:
                number += 1
                name = f"{MIRROR_BOOKMARK_PREFIX}{number:04d}"
            number += 1
        if name in names:
            raise BookmarkError(f"mirror bookmark 名稱已被另一段使用：{name}")
        _append_bookmark(paragraph._p, name, identifier)
        names.add(name)
        identifier += 1
        written += 1
    return written


# ---------- CJK 數字渲染 ----------

DIG_TW = "零一二三四五六七八九"
DIG_LEGAL = "零壹貳參肆伍陸柒捌玖"


def _counting(n: int, digits: str, ten: str, hundred: str, thousand: str) -> str:
    """中式計數（一、十一、二十一、一百……），支援 1–9999。"""
    if n <= 0:
        return digits[0]
    if n > 9999:
        raise NumberingResolutionError(
            f"台式編號值 {n} 超過本版安全支援上限 9999，拒絕猜測其文字表示"
        )

    parts: list[str] = []
    thousands, remainder = divmod(n, 1000)
    hundreds, remainder = divmod(remainder, 100)
    tens, units = divmod(remainder, 10)

    if thousands:
        parts.append(digits[thousands] + thousand)
    if hundreds:
        parts.append(digits[hundreds] + hundred)
    elif thousands and (tens or units):
        parts.append(digits[0])
    if tens:
        # 十、拾在 10–19 時不寫「一」；111、1010 等則保留中間零。
        prefix = digits[tens] if tens > 1 or (thousands or hundreds) else ""
        parts.append(prefix + ten)
    elif (thousands or hundreds) and units:
        parts.append(digits[0])
    if units:
        parts.append(digits[units])
    return "".join(parts) or digits[0]


def fmt_taiwanese_counting(n: int) -> str:
    return _counting(n, DIG_TW, "十", "百", "千")


def fmt_ideograph_legal_traditional(n: int) -> str:
    return _counting(n, DIG_LEGAL, "拾", "佰", "仟")


def fmt_ideograph_digital(n: int) -> str:
    if n < 0:
        raise NumberingResolutionError(f"ideographDigital 不支援負數 {n}")
    return "".join("〇一二三四五六七八九"[int(ch)] for ch in str(n))


def _roman(n: int) -> str:
    if n <= 0 or n >= 4000:
        raise NumberingResolutionError(f"Roman 編號值 {n} 不在安全支援範圍 1–3999")
    values = (
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
        (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
        (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    )
    out: list[str] = []
    for value, glyph in values:
        while n >= value:
            out.append(glyph)
            n -= value
    return "".join(out)


def _letter(n: int, upper: bool) -> str:
    if n <= 0:
        raise NumberingResolutionError(f"英文字母編號不支援 {n}")
    # Word 的 lowerLetter/upperLetter 為 aa, ab…，不是 26 後回到 a。
    chars: list[str] = []
    while n:
        n, remainder = divmod(n - 1, 26)
        chars.append(chr((ord("A") if upper else ord("a")) + remainder))
    return "".join(reversed(chars))


def _heavenly_stems(n: int) -> str:
    stems = "甲乙丙丁戊己庚辛壬癸"
    if not 1 <= n <= len(stems):
        raise NumberingResolutionError(
            f"ideographTraditional 編號值 {n} 超出甲至癸範圍，拒絕錯誤循環"
        )
    return stems[n - 1]


NUMFMT_RENDER = {
    "decimal": str,
    "decimalZero": lambda n: str(n).zfill(2),
    "taiwaneseCounting": fmt_taiwanese_counting,
    "taiwaneseCountingThousand": fmt_taiwanese_counting,
    "chineseCounting": fmt_taiwanese_counting,
    "chineseCountingThousand": fmt_taiwanese_counting,
    "ideographDigital": fmt_ideograph_digital,
    "ideographLegalTraditional": fmt_ideograph_legal_traditional,
    "ideographTraditional": _heavenly_stems,
    "lowerLetter": lambda n: _letter(n, upper=False),
    "upperLetter": lambda n: _letter(n, upper=True),
    "lowerRoman": lambda n: _roman(n).lower(),
    "upperRoman": _roman,
    "bullet": lambda _n: "",
    "none": lambda _n: "",
}


def _attr(element, local_name: str) -> Optional[str]:
    """回傳 w:val 之類的 namespace 屬性。"""
    if element is None:
        return None
    return element.get(WNS + local_name)


def _child_value(element, child_name: str) -> Optional[str]:
    child = element.find(WNS + child_name)
    return _attr(child, "val")


@dataclass(frozen=True)
class LevelDefinition:
    num_fmt: str
    level_text: str
    start: int
    # None 表示採 Word 預設重啟語意；0 表示不重啟；其餘為 1-based level。
    restart: Optional[int]


def _parse_level(level_element) -> LevelDefinition:
    num_fmt = _child_value(level_element, "numFmt") or "decimal"
    level_text = _child_value(level_element, "lvlText")
    ilvl = _attr(level_element, "ilvl") or "0"
    if level_text is None:
        level_text = f"%{int(ilvl) + 1}."
    start_value = _child_value(level_element, "start") or "1"
    restart_value = _child_value(level_element, "lvlRestart")
    try:
        start = int(start_value)
        restart = int(restart_value) if restart_value is not None else None
    except ValueError as exc:
        raise NumberingResolutionError("numbering.xml 含非整數的 start/lvlRestart") from exc
    if start < 0:
        raise NumberingResolutionError(f"numbering.xml 含不合法的 start={start}")
    return LevelDefinition(num_fmt, level_text, start, restart)


def _parse_num_pr(num_pr) -> tuple[Optional[str], Optional[int], bool]:
    """回傳 numId、ilvl、是否存在 numPr；None 代表該欄位未設定。"""
    if num_pr is None:
        return None, None, False
    num_id_value = _child_value(num_pr, "numId")
    ilvl_value = _child_value(num_pr, "ilvl")
    try:
        ilvl = int(ilvl_value) if ilvl_value is not None else None
    except ValueError as exc:
        raise NumberingResolutionError(f"段落 numPr 的 ilvl 非整數：{ilvl_value!r}") from exc
    return num_id_value, ilvl, True


class StyleNumberingModel:
    """解析 pStyle 本身與 basedOn 鏈上的 numPr。"""

    def __init__(self, styles_element):
        self._styles: dict[str, tuple[Optional[str], Optional[str], Optional[int]]] = {}
        self._cache: dict[str, tuple[Optional[str], Optional[int]]] = {}
        if styles_element is None:
            return

        for style in styles_element.findall(WNS + "style"):
            if _attr(style, "type") != "paragraph":
                continue
            style_id = _attr(style, "styleId")
            if not style_id:
                continue
            based_on = _child_value(style, "basedOn")
            p_pr = style.find(WNS + "pPr")
            num_pr = p_pr.find(WNS + "numPr") if p_pr is not None else None
            num_id, ilvl, _present = _parse_num_pr(num_pr)
            self._styles[style_id] = (based_on, num_id, ilvl)

    def resolve(self, style_id: Optional[str]) -> tuple[Optional[str], Optional[int]]:
        if not style_id:
            return None, None
        return self._resolve(style_id, set())

    def _resolve(self, style_id: str, seen: set[str]) -> tuple[Optional[str], Optional[int]]:
        if style_id in self._cache:
            return self._cache[style_id]
        if style_id in seen:
            raise NumberingResolutionError(f"styles.xml 的 basedOn 鏈循環於 {style_id!r}")
        seen.add(style_id)
        based_on, own_num_id, own_ilvl = self._styles.get(style_id, (None, None, None))
        base_num_id, base_ilvl = self._resolve(based_on, seen) if based_on else (None, None)
        # numId=0 是 Word 的「無編號」，應截斷父樣式的 list 設定。
        if own_num_id == "0":
            resolved = (None, None)
        else:
            resolved = (
                own_num_id if own_num_id is not None else base_num_id,
                own_ilvl if own_ilvl is not None else base_ilvl,
            )
        seen.remove(style_id)
        self._cache[style_id] = resolved
        return resolved


class NumberingModel:
    """numbering.xml 的 abstractNum/num/lvlOverride 解析器。"""

    def __init__(self, numbering_element, styles: StyleNumberingModel):
        self.styles = styles
        self.abstract: dict[str, dict[int, LevelDefinition]] = {}
        self.abstract_links: dict[str, tuple[Optional[str], Optional[str]]] = {}
        self.num2abs: dict[str, tuple[str, dict[int, tuple[Optional[int], Optional[LevelDefinition]]]]] = {}
        if numbering_element is None:
            return

        for abstract_num in numbering_element.findall(WNS + "abstractNum"):
            abstract_id = _attr(abstract_num, "abstractNumId")
            if abstract_id is None:
                continue
            levels: dict[int, LevelDefinition] = {}
            for level in abstract_num.findall(WNS + "lvl"):
                ilvl_value = _attr(level, "ilvl")
                if ilvl_value is None:
                    raise NumberingResolutionError("abstractNum 的 lvl 缺少 ilvl")
                try:
                    levels[int(ilvl_value)] = _parse_level(level)
                except ValueError as exc:
                    raise NumberingResolutionError(
                        f"abstractNum {abstract_id} 的 ilvl 非整數：{ilvl_value!r}"
                    ) from exc
            self.abstract[abstract_id] = levels
            self.abstract_links[abstract_id] = (
                _child_value(abstract_num, "numStyleLink"),
                _child_value(abstract_num, "styleLink"),
            )

        for num in numbering_element.findall(WNS + "num"):
            num_id = _attr(num, "numId")
            abstract_id = _child_value(num, "abstractNumId")
            if not num_id or abstract_id is None:
                continue
            overrides: dict[int, tuple[Optional[int], Optional[LevelDefinition]]] = {}
            for override in num.findall(WNS + "lvlOverride"):
                ilvl_value = _attr(override, "ilvl")
                if ilvl_value is None:
                    raise NumberingResolutionError(f"numId {num_id} 的 lvlOverride 缺少 ilvl")
                try:
                    ilvl = int(ilvl_value)
                except ValueError as exc:
                    raise NumberingResolutionError(
                        f"numId {num_id} 的 lvlOverride ilvl 非整數：{ilvl_value!r}"
                    ) from exc
                start_value = _child_value(override, "startOverride")
                try:
                    start_override = int(start_value) if start_value is not None else None
                except ValueError as exc:
                    raise NumberingResolutionError(
                        f"numId {num_id} 的 startOverride 非整數：{start_value!r}"
                    ) from exc
                level_override_element = override.find(WNS + "lvl")
                level_override = (
                    _parse_level(level_override_element)
                    if level_override_element is not None
                    else None
                )
                overrides[ilvl] = (start_override, level_override)
            self.num2abs[num_id] = (abstract_id, overrides)

    def effective_num_id(self, num_id: str, ilvl: int) -> str:
        """處理無 lvl 定義而以 numStyleLink/styleLink 指向另一清單的案例。"""
        seen: set[str] = set()
        current = num_id
        while True:
            if current in seen:
                raise NumberingResolutionError(f"numbering.xml 的 styleLink 形成循環（numId {num_id}）")
            seen.add(current)
            item = self.num2abs.get(current)
            if item is None:
                raise NumberingResolutionError(f"段落引用不存在的 numId={current}")
            abstract_id, _overrides = item
            if ilvl in self.abstract.get(abstract_id, {}):
                return current
            num_style_link, style_link = self.abstract_links.get(abstract_id, (None, None))
            target_num_id: Optional[str] = None
            for style_id in (num_style_link, style_link):
                linked_num_id, _linked_ilvl = self.styles.resolve(style_id)
                if linked_num_id and linked_num_id != "0":
                    target_num_id = linked_num_id
                    break
            if target_num_id is None:
                return current
            current = target_num_id

    def level_def(self, num_id: str, ilvl: int) -> Optional[LevelDefinition]:
        item = self.num2abs.get(num_id)
        if item is None:
            return None
        abstract_id, overrides = item
        base = self.abstract.get(abstract_id, {}).get(ilvl)
        start_override, level_override = overrides.get(ilvl, (None, None))
        level = level_override or base
        if level is None:
            return None
        if start_override is not None:
            level = LevelDefinition(level.num_fmt, level.level_text, start_override, level.restart)
        return level


class Counter:
    """每個 numId 一組 Word 清單計數狀態。"""

    def __init__(self, model: NumberingModel):
        self.model = model
        self.state: dict[str, dict[int, int]] = {}

    def hit(self, num_id: str, ilvl: int) -> dict[int, int]:
        level = self.model.level_def(num_id, ilvl)
        if level is None:
            raise NumberingResolutionError(f"numId={num_id} 沒有可用的第 {ilvl} 層定義")
        levels = self.state.setdefault(num_id, {})
        levels[ilvl] = levels.get(ilvl, level.start - 1) + 1

        for deeper_ilvl in list(levels):
            if deeper_ilvl <= ilvl:
                continue
            deeper_level = self.model.level_def(num_id, deeper_ilvl)
            if deeper_level is None:
                raise NumberingResolutionError(
                    f"numId={num_id} 的既有第 {deeper_ilvl} 層缺少定義"
                )
            # 未明定時沿用 Word 常見的父層前進即重置行為；明定 lvlRestart
            # 時依其 1-based level 設定，0 表示不重啟。
            if deeper_level.restart is None or deeper_level.restart == ilvl + 1:
                del levels[deeper_ilvl]
        return dict(levels)

    def render(self, num_id: str, ilvl: int, snapshot: dict[int, int]) -> str:
        level = self.model.level_def(num_id, ilvl)
        if level is None:
            raise NumberingResolutionError(f"numId={num_id} 無法渲染第 {ilvl} 層")
        marker = level.level_text
        for placeholder_number in range(9, 0, -1):
            placeholder = f"%{placeholder_number}"
            if placeholder not in marker:
                continue
            referenced_ilvl = placeholder_number - 1
            referenced_level = self.model.level_def(num_id, referenced_ilvl)
            if referenced_level is None:
                raise NumberingResolutionError(
                    f"numId={num_id} 的 lvlText={level.level_text!r} 引用不存在的 %{placeholder_number}"
                )
            value = snapshot.get(referenced_ilvl, referenced_level.start)
            renderer = NUMFMT_RENDER.get(referenced_level.num_fmt)
            if renderer is None:
                raise NumberingResolutionError(
                    f"numId={num_id} 第 {referenced_ilvl} 層 numFmt="
                    f"{referenced_level.num_fmt!r} 尚未安全支援，拒絕改寫為錯誤編號"
                )
            marker = marker.replace(placeholder, renderer(value))
        return marker


def assert_no_tracked_changes(path: Path) -> None:
    """保留既有公開函式名；真正掃描實作集中於 docx_safety.py。"""
    try:
        _assert_no_tracked_changes(path, action="抽取")
    except _CommonTrackedChangesError as exc:
        raise TrackedChangesError(str(exc)) from exc
    except DocxSafetyError as exc:
        raise ExtractError(str(exc)) from exc


_PAGE_NUMBER_VALUE = r"[0-9０-９IVXLCDMivxlcdm〇零一二三四五六七八九十百千壹貳參肆伍陸柒捌玖拾佰仟]+"
_PAGE_NUMBER_FOOTER_PATTERNS = (
    # Word 常見的純 PAGE 欄位，儲存的 field result 可能是阿拉伯、羅馬或中文數字。
    re.compile(rf"^\s*{_PAGE_NUMBER_VALUE}\s*$"),
    # build_brief.py 產生的「第 X 頁，共 Y 頁」格式。
    re.compile(
        rf"^\s*第\s*{_PAGE_NUMBER_VALUE}\s*頁\s*"
        rf"(?:[,，]\s*共\s*{_PAGE_NUMBER_VALUE}\s*頁\s*)?$"
    ),
    # 英文 Word 常見的 Page X of Y 格式。
    re.compile(rf"^\s*Page\s+{_PAGE_NUMBER_VALUE}\s+of\s+{_PAGE_NUMBER_VALUE}\s*$", re.I),
)


def _paragraph_visible_text(paragraph) -> str:
    """只串接 w:t；欄位指令 w:instrText 不是文件可見文字。"""
    return "".join(node.text or "" for node in paragraph.iter(WNS + "t"))


def _has_page_field(paragraph) -> bool:
    """確認段落真的含 PAGE 欄位，避免把人寫的頁碼樣式當成系統欄位放行。"""
    complex_instruction = "".join(
        instruction.text or "" for instruction in paragraph.iter(WNS + "instrText")
    )
    if re.search(r"\bPAGE\b", complex_instruction, flags=re.I):
        return True
    for field in paragraph.iter(WNS + "fldSimple"):
        if re.search(r"\bPAGE\b", field.get(WNS + "instr") or "", flags=re.I):
            return True
    return False


def _is_system_page_number_footer(paragraph, part_name: str) -> bool:
    """只放行可證明為系統 PAGE 欄位的純頁碼 footer 段落。

    不能只看 w:instrText：Word 會把欄位結果存為 w:t，而 build_brief.py
    也會在欄位前後加入「第／頁／共」。因此同時要求 footer、PAGE 欄位，
    以及整段可見文字完全符合受限頁碼格式；任何其他文字仍會被拒絕。
    """
    if not part_name.startswith("word/footer"):
        return False
    visible_text = _paragraph_visible_text(paragraph)
    return (
        _has_page_field(paragraph)
        and any(pattern.fullmatch(visible_text) for pattern in _PAGE_NUMBER_FOOTER_PATTERNS)
    )


def _containing_paragraph(node):
    for ancestor in node.iterancestors():
        if ancestor.tag == WNS + "p":
            return ancestor
    return None


def assert_no_unextractable_story_objects(path: Path) -> None:
    """拒絕所有未抽取的 non-body story 可見文字，避免靜默漏字。"""
    supported_part = "word/document.xml"
    try:
        with zipfile.ZipFile(path) as package:
            for part_name in package.namelist():
                if (part_name == supported_part or not part_name.startswith("word/")
                        or not part_name.endswith(".xml")):
                    continue
                try:
                    root = etree.fromstring(package.read(part_name))
                except etree.XMLSyntaxError as exc:
                    raise ExtractError(f"DOCX XML 損毀，無法安全讀取 {part_name}") from exc
                for text_node in root.iter(WNS + "t"):
                    if not (text_node.text or "").strip():
                        continue
                    paragraph = _containing_paragraph(text_node)
                    if paragraph is not None:
                        if _is_system_page_number_footer(paragraph, part_name):
                            continue
                        excerpt = _paragraph_visible_text(paragraph).strip()[:30]
                    else:
                        excerpt = (text_node.text or "").strip()[:30]
                    raise UnsupportedContentError(
                        f"偵測到 non-body story part {part_name} 內含未抽取文字「{excerpt}」；"
                        "本版僅安全抽取 word/document.xml，為避免靜默漏字已拒絕輸出"
                    )
    except zipfile.BadZipFile as exc:
        raise ExtractError(f"不是可讀取的 DOCX/ZIP：{path}") from exc


def _numbering_element(document: Document):
    try:
        return document.part.numbering_part._element
    except (KeyError, NotImplementedError):
        return None


def _style_id(paragraph: Paragraph) -> str:
    p_style = paragraph._p.find(WNS + "pPr")
    p_style = p_style.find(WNS + "pStyle") if p_style is not None else None
    explicit = _attr(p_style, "val")
    if explicit:
        return explicit
    # python-docx 會解析預設段落樣式；若 styles.xml 缺失，維持可讀 anchor。
    try:
        return paragraph.style.style_id if paragraph.style else ""
    except (KeyError, ValueError):
        return ""


def _paragraph_num_props(
    paragraph: Paragraph,
    styles: StyleNumberingModel,
) -> tuple[Optional[str], int]:
    """合併段落直掛 numPr 與 pStyle/basedOn 層的 numPr。"""
    style_id = _style_id(paragraph)
    style_num_id, style_ilvl = styles.resolve(style_id)
    p_pr = paragraph._p.find(WNS + "pPr")
    direct_num_pr = p_pr.find(WNS + "numPr") if p_pr is not None else None
    direct_num_id, direct_ilvl, _present = _parse_num_pr(direct_num_pr)

    if direct_num_id == "0":
        return None, 0
    num_id = direct_num_id if direct_num_id is not None else style_num_id
    ilvl = direct_ilvl if direct_ilvl is not None else style_ilvl
    if num_id is None or num_id == "0":
        return None, 0
    return num_id, (ilvl if ilvl is not None else 0)


def _iter_visible_textboxes(root):
    """列出 root 底下的 w:txbxContent，略過位於 mc:Fallback（VML 後備）子樹內者。

    mc:AlternateContent 的 Choice 與 Fallback 各帶一份相同文字框；Word 只渲染 Choice，
    兩份都走會讓文字框內容在 Markdown 重複。位置判斷含 root 以上的祖先。
    """
    for textbox in root.iter(WNS + "txbxContent"):
        if any(ancestor.tag == MC_FALLBACK for ancestor in textbox.iterancestors()):
            continue
        yield textbox


class _Extractor:
    def __init__(self, document: Document):
        styles = StyleNumberingModel(document.styles.element if document.styles else None)
        self.model = NumberingModel(_numbering_element(document), styles)
        self.styles = styles
        self.counter = Counter(self.model)
        self.document = document
        self.lines: list[str] = []
        self.paragraph_index = 0
        self.table_index = 0
        self.textbox_index = 0
        # lxml 的 XPath／iter 可能各回傳不同 Python proxy；不可用 id(element) 當
        # 穩定身分，否則加一個 bookmark 查詢就可能讓既有文字框被誤報為漏抽。
        self.seen_textboxes: set[str] = set()

    def extract(self) -> str:
        self._walk_container(self.document._body._element, "body")
        self._assert_all_body_textboxes_seen()
        return "\n".join(self.lines)

    def _walk_container(self, container, context: str) -> None:
        for child in container.iterchildren():
            if child.tag == WNS + "p":
                self._emit_paragraph(Paragraph(child, self.document), context)
            elif child.tag == WNS + "tbl":
                self._emit_table(Table(child, self.document), context)
            elif child.tag == WNS + "sectPr":
                continue
            elif "".join(child.itertext()).strip():
                raise UnsupportedContentError(
                    f"{context} 含未支援且有文字的 OOXML 元素 {etree.QName(child).localname}，"
                    "拒絕靜默略過"
                )

    def _emit_table(self, table: Table, parent_context: str) -> None:
        self.table_index += 1
        table_id = f"t{self.table_index:04d}"
        self.lines.append(
            f"<!-- extract: table={table_id} source={parent_context} start; structure=protected -->"
        )
        for row_index, tr in enumerate(table._tbl.tr_lst, start=1):
            for cell_index, tc in enumerate(tr.tc_lst, start=1):
                cell_context = f"table={table_id} r={row_index} c={cell_index}"
                self.lines.append(f"<!-- extract: {cell_context} -->")
                self._walk_container(_Cell(tc, table)._tc, cell_context)
        self.lines.append(f"<!-- extract: table={table_id} end -->")

    def _emit_paragraph(self, paragraph: Paragraph, context: str) -> None:
        # 只有裝文字框的 host paragraph 沒有可見正文時，不輸出空白假段；文字框另走。
        has_textbox = any(True for _ in _iter_visible_textboxes(paragraph._p))
        if paragraph.text or not has_textbox:
            self.paragraph_index += 1
            anchor = paragraph_mirror_bookmark(paragraph)
            if anchor is None:
                anchor = f"p{self.paragraph_index - 1:04d}"
                para_id = paragraph._p.get(W14 + "paraId")
                if para_id:
                    anchor += f"#{para_id}"
            style_id = _style_id(paragraph)
            num_id, ilvl = _paragraph_num_props(paragraph, self.styles)
            comment = f"<!-- extract: anchor={anchor} source={context}"
            if num_id is not None:
                effective_num_id = self.model.effective_num_id(num_id, ilvl)
                snapshot = self.counter.hit(effective_num_id, ilvl)
                marker = self.counter.render(effective_num_id, ilvl, snapshot)
                comment += f" num={effective_num_id}.{ilvl}"
                text = "　" * ilvl + marker + paragraph.text
            else:
                text = paragraph.text
            if style_id:
                comment += f" style={style_id}"
            self.lines.append(comment + " -->")
            self.lines.append(text)
        self._emit_embedded_textboxes(paragraph._p, context)

    def _emit_embedded_textboxes(self, paragraph_element, parent_context: str) -> None:
        for textbox in _iter_visible_textboxes(paragraph_element):
            identifier = textbox.getroottree().getpath(textbox)
            if identifier in self.seen_textboxes:
                continue
            self.seen_textboxes.add(identifier)
            self.textbox_index += 1
            textbox_id = f"x{self.textbox_index:04d}"
            context = f"textbox={textbox_id} parent={parent_context}"
            self.lines.append(f"<!-- extract: {context} start; structure=protected -->")
            self._walk_container(textbox, context)
            self.lines.append(f"<!-- extract: textbox={textbox_id} end -->")

    def _assert_all_body_textboxes_seen(self) -> None:
        for textbox in _iter_visible_textboxes(self.document._body._element):
            if textbox.getroottree().getpath(textbox) not in self.seen_textboxes:
                raise UnsupportedContentError(
                    "偵測到正文文字框，但其位置不在可抽取的段落／表格流程中，拒絕靜默略過"
                )


def _w3_difference_context(expected, actual):
    """回傳首個不同碼點前後各 20 字，供 report-only 收斂與 strict 核對。"""

    if not isinstance(expected, str) or not isinstance(actual, str):
        return repr(expected)[:40], repr(actual)[:40]
    common = 0
    for old, new in zip(expected, actual):
        if old != new:
            break
        common += 1
    start = max(common - 20, 0)
    return expected[start:common + 20], actual[start:common + 20]


def _w3_codepoints(value):
    if value is None:
        return "[無]"
    if not isinstance(value, str):
        return " ".join(f"U+{ord(char):04X}" for char in repr(value))
    return " ".join(f"U+{ord(char):04X}" for char in value)


def _w3_table_cell(value):
    return str(value).replace("|", "\\|").replace("\n", "\\n")


def _w3_assertion_markdown(result, *, strict, accept_delta, accepted):
    """設計見 docs/DESIGN.md。"""

    lines = [
        "# W3 extract 字元級可見內容投影斷言\n",
        "- **本報告含來源／輸出案件文字，請勿公開。**",
        f"- 模式：{'strict' if strict else 'report-only（預設）'}",
        "- 比較：獨立 OOXML parser 的 `word/document.xml#body` 可見投影（活編號 marker、正文 table、正文 textbox） vs. extract MD。",
        "- MD metadata：僅剝除 extract_brief 精確輸出的封閉 grammar；一般 HTML comment 為可見本文。",
        "- non-body story：獨立重驗既有拒絕規則；非空白 header/footer/footnote/endnote 不得被投影靜默略過（系統 PAGE footer 例外維持既有行為）。",
        "- source：長度 {}，SHA-256 `{}`".format(
            char_assert.snapshot_text_length(result.source),
            char_assert.snapshot_sha256(result.source),
        ),
        "- markdown：長度 {}，SHA-256 `{}`".format(
            char_assert.snapshot_text_length(result.markdown),
            char_assert.snapshot_sha256(result.markdown),
        ),
    ]
    if not result.differences:
        lines.extend(["", "## 未解釋差異\n", "- 0 筆（PASS）。"])
        if accept_delta:
            lines.append("- 提供的 `--accept-delta` 未使用：本次沒有未解釋差異。")
        return "\n".join(lines) + "\n"

    delta_sha = char_assert.delta_sha256(result.differences)
    lines.extend([
        "",
        "## 未解釋差異（每筆均未獲全域豁免）\n",
        f"- 未解釋差異：{len(result.differences)} 筆",
        f"- 差異摘要 SHA-256：`{delta_sha}`",
        "| 類型 | story | 段落序號 | source 前後 20 字 | MD 前後 20 字 | source 碼點 | MD 碼點 |",
        "| --- | --- | ---: | --- | --- | --- | --- |",
    ])
    for difference in result.differences:
        source_context, markdown_context = _w3_difference_context(
            difference.expected, difference.actual
        )
        index = "-" if difference.paragraph_index is None else str(difference.paragraph_index + 1)
        lines.append(
            "| {} | {} | {} | {} | {} | {} | {} |".format(
                difference.kind,
                _w3_table_cell(difference.story),
                index,
                _w3_table_cell(source_context),
                _w3_table_cell(markdown_context),
                _w3_table_cell(_w3_codepoints(difference.expected)),
                _w3_table_cell(_w3_codepoints(difference.actual)),
            )
        )
    if accepted:
        lines.append(f"- strict 放行紀錄：接受 `--accept-delta {delta_sha}`。")
    elif strict:
        lines.append(
            "- strict 裁決：**BLOCKED**；未寫最終 Markdown。放行須重跑並帶 "
            f"`--accept-delta {delta_sha}`。"
        )
    else:
        lines.append("- report-only 裁決：**WARNING**；已保留抽取結果供人工收斂，尚未放行 strict。")
    return "\n".join(lines) + "\n"


def _verify_extract_projection(
    source: Path,
    markdown: str,
    *,
    assert_strict: bool,
    accept_delta: str | None,
    report_path: str | Path | None,
):
    """W3 斷言位於 extract 函式路徑內，任何 direct/wrapper 呼叫都不能繞過。"""

    try:
        result = char_assert.verify_extract_projection(source, markdown)
    except char_assert.ExtractProjectionError as exc:
        raise ExtractAssertionBlocked(f"W3 無法建立可見內容投影：{exc}") from exc
    delta_sha = char_assert.delta_sha256(result.differences) if result.differences else None
    accepted = bool(
        assert_strict and delta_sha and accept_delta
        and hmac.compare_digest(str(accept_delta), delta_sha)
    )
    if report_path is not None:
        report = Path(report_path)
        if report.resolve() == source.resolve():
            raise ExtractAssertionBlocked("拒絕以 W3 斷言報告覆寫來源 DOCX")
        try:
            report.write_text(
                _w3_assertion_markdown(
                    result,
                    strict=assert_strict,
                    accept_delta=accept_delta,
                    accepted=accepted,
                ),
                encoding="utf-8",
            )
        except OSError as exc:
            raise ExtractAssertionBlocked(f"無法寫入 W3 斷言報告：{report}（{exc}）") from exc
    if result.differences and assert_strict and not accepted:
        report_hint = str(report_path) if report_path is not None else "（未指定 --report）"
        raise ExtractAssertionBlocked(
            "W3 strict 已擋下 {} 筆未解釋差異；未寫最終 Markdown。"
            "請先檢閱斷言報告 {}，確認後以 --accept-delta {} 重跑。".format(
                len(result.differences), report_hint, delta_sha
            )
        )
    return result


def _prepare_extract_input(path: str | Path) -> tuple[Path, RevisionAcceptanceResult | None]:
    """在進入 python-docx 前取得原檔或已接受修訂副本。"""
    source = Path(path)
    if not source.is_file():
        raise ExtractError(f"找不到輸入 DOCX：{source}")
    try:
        accepted = accept_all_revisions(source)
    except DocxSafetyError as exc:
        raise ExtractError(str(exc)) from exc
    return (accepted.clean_copy_path if accepted else source), accepted


def _extract_clean_document(
    source: Path,
    *,
    assert_strict: bool = False,
    accept_delta: str | None = None,
    report_path: str | Path | None = None,
) -> str:
    """抽取已確認不含追蹤標記的來源；W3 斷言必須在此函式內完成。"""
    assert_no_unextractable_story_objects(source)
    try:
        document = Document(source)
    except Exception as exc:  # python-docx 對壞檔會丟多種低階例外
        raise ExtractError(f"無法開啟 DOCX：{source}") from exc
    markdown = _Extractor(document).extract()
    assertion_result = _verify_extract_projection(
        source,
        markdown,
        assert_strict=assert_strict,
        accept_delta=accept_delta,
        report_path=report_path,
    )
    if assertion_result.differences:
        delta_sha = char_assert.delta_sha256(assertion_result.differences)
        print(
            "WARNING: W3 字元級投影斷言發現 {} 筆未解釋差異（SHA-256：{}）；{}".format(
                len(assertion_result.differences),
                delta_sha,
                "已以 strict 摘要放行" if assert_strict else "report-only 已保留輸出",
            ),
            file=sys.stderr,
        )
    return markdown


def extract_document(
    path: str | Path,
    *,
    assert_strict: bool = False,
    accept_delta: str | None = None,
    report_path: str | Path | None = None,
) -> str:
    """抽取一個 DOCX；預設 report-only，strict 僅接受逐次精確摘要。"""
    source, _accepted = _prepare_extract_input(path)
    return _extract_clean_document(
        source,
        assert_strict=assert_strict,
        accept_delta=accept_delta,
        report_path=report_path,
    )


def _same_file(first: Path, second: Path) -> bool:
    """兩個路徑指向同一檔（含符號連結、硬連結）；任一不存在時退回 resolve 比對。"""
    try:
        if first.resolve() == second.resolve():
            return True
        return first.exists() and second.exists() and os.path.samefile(first, second)
    except OSError:
        return False


def _atomic_write_text(destination: Path, text: str) -> None:
    """同目錄暫存檔＋os.replace，寫入中途失敗不會留下半截輸出或破壞既有檔。"""
    target = destination.resolve()
    descriptor, temp_name = tempfile.mkstemp(
        prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent)
    )
    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
            handle.write(text)
            handle.flush()
            os.fsync(handle.fileno())
        if target.exists():
            os.chmod(temp_name, target.stat().st_mode & 0o7777)
        os.replace(temp_name, target)
    except BaseException:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="DOCX → Markdown 抽取器（活編號固化、fail-closed）")
    parser.add_argument("input", help="來源 .docx")
    parser.add_argument("-o", "--output", help="輸出 .md；未指定時寫至 stdout")
    parser.add_argument("--report", help="W3 可見內容投影斷言報告路徑（含案件字串，限案件內保存）")
    parser.add_argument("--assert-strict", action="store_true",
                        help="W3 字元級斷言 strict：未解釋差異時零 Markdown 輸出")
    parser.add_argument("--accept-delta", metavar="SHA256",
                        help="strict 模式僅接受本次逐差異摘要 SHA-256；不可作全域豁免")
    args = parser.parse_args(argv)
    if args.output and args.report and Path(args.output).resolve() == Path(args.report).resolve():
        parser.error("--output 與 --report 不可使用同一路徑")
    try:
        source, accepted = _prepare_extract_input(args.input)
        if accepted:
            # stdout 可能是 Markdown 管線；必要告知改送 stderr，避免污染資料流。
            print_revision_notice(accepted, stream=sys.stderr)
        markdown = _extract_clean_document(
            source,
            assert_strict=args.assert_strict,
            accept_delta=args.accept_delta,
            report_path=args.report,
        )
    except ExtractError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if args.output:
        destination = Path(args.output)
        if accepted and destination.resolve() in {
            accepted.clean_copy_path.resolve(), accepted.summary_report_path.resolve(),
        }:
            print("ERROR: 拒絕以 Markdown 輸出覆寫已接受修訂副本或修訂摘要", file=sys.stderr)
            return 2
        # 輸出不得與來源是同一檔（resolve 相等或 samefile），否則會用 Markdown 覆蓋來源 DOCX。
        if _same_file(destination, Path(args.input)):
            print(f"ERROR: 拒絕以 Markdown 輸出覆寫來源 DOCX：{destination}", file=sys.stderr)
            return 2
        try:
            _atomic_write_text(destination, markdown + "\n")
        except OSError as exc:
            print(f"ERROR: 無法寫入輸出檔 {destination}: {exc}", file=sys.stderr)
            return 2
    else:
        print(markdown)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
