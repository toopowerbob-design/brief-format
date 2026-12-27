#!/usr/bin/env python3
"""本模組刻意不使用 python-docx 讀取快照，也不呼叫任何段落 mutator。
快照只讀存檔後 DOCX 的 OOXML ``w:t``，並以 story/paragraph 邊界保存內容。
"""

from __future__ import annotations

import hashlib
import hmac
import json
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Mapping

import format_brief as _format_brief
from build_normalization import INVISIBLE_RE, normalize_punct


Snapshot = dict[str, list[str]]
DOCUMENT_BODY_STORY = "word/document.xml#body"


def canonicalize_paragraph(text: str) -> str:
    """所有內容斷言與 mirror 裁決共用的唯一段落 canonicalization。

    全形空格是 build 狀頭／簽名欄的版面屬性，不能被當成內容差異；其餘
    空白（尤其是 tab）不在此處猜測性刪除。OOXML snapshot 本身只收 ``w:t``，
    因此 ``w:tab`` 的處理必須由實際 ledger event 明示。
    """

    return unicodedata.normalize("NFC", text).strip().replace("\u3000", "")


class SnapshotError(RuntimeError):
    """DOCX 無法被完整且可重現地快照。"""


class RuleSetFreezeError(RuntimeError):
    """現場規則表已偏離 22 條具名封閉集合。"""


@dataclass(frozen=True)
class ReplayPolicy:
    """只能開關程式內建的封閉規則族，不能注入外部規則。"""

    remove_invisible: bool = True
    normalize_punctuation: bool = True
    fix_typos: bool = True


@dataclass(frozen=True)
class SnapshotDifference:
    kind: str
    story: str
    paragraph_index: int | None
    expected: object
    actual: object


class CharAssertionError(AssertionError):
    """after 與純函式重放出的 expected 不一致。"""

    def __init__(self, differences: tuple[SnapshotDifference, ...]):
        self.differences = differences
        preview = "; ".join(
            f"{item.kind}:{item.story}:p{item.paragraph_index}"
            for item in differences[:5]
        )
        if len(differences) > 5:
            preview += f"; ...（共 {len(differences)} 項）"
        super().__init__(f"字元級斷言失敗：{preview}")


class LedgerError(RuntimeError):
    """W1 逐改寫點 ledger 無法以細粒度白名單解釋。"""


@dataclass(frozen=True)
class LedgerEvent:
    """一筆只在實際 mutation site 產生的 W1 內容例外。"""

    kind: str
    paragraph_index: int
    old: str
    new: str


LIVELIST_LABEL_EVENT_KIND = "livelist-exact-label-removal"


@dataclass(frozen=True)
class LiveListLabelEvent:
    """LiveList 實際剝除段首死編號時產生的一段一 event。

    ``original_label`` 與 ``generated_label`` 都是完整可視標籤，包含頓號、
    句點或括號；不能先去標點再比較。``removed_prefix`` 則保留實際從
    ``w:t`` run 剝掉的前綴（含標籤前後版面空白），供純函式重放核對。
    """

    paragraph_index: int
    original_label: str
    generated_label: str
    removed_prefix: str
    before: str
    after: str
    renumber_authorized: bool = False
    kind: str = LIVELIST_LABEL_EVENT_KIND

    @property
    def paragraph_number(self) -> int:
        """供報告使用的一基段落序號。"""

        return self.paragraph_index + 1


@dataclass(frozen=True)
class BodyAssertionResult:
    """W1 body/body-table 驗證結果，供 caller 寫入案件內報告。"""

    before: Snapshot
    expected: Snapshot
    actual: Snapshot
    events: tuple[LedgerEvent, ...]
    differences: tuple[SnapshotDifference, ...]


# 每一條 ID 都是字面常數；絕不以 enumerate 或規則表位置生成。
_LITERAL_RULE_IDS = {
    "辨護": "TYPO-L01-BIANHU",
    "辨論": "TYPO-L02-BIANLUN",
    "抗辨": "TYPO-L03-KANGBIAN",
    "原吿": "TYPO-L04-YUANGAO",
    "偵察": "TYPO-L05-ZHENCHA",
    "言辭辯論": "TYPO-L06-YANCI",
    "羈壓": "TYPO-L07-JIYA",
    "傳換": "TYPO-L08-CHUANHUAN",
    "準備成序": "TYPO-L09-CHENGXU",
    "上愬": "TYPO-L10-SHANGSU",
    "駁會": "TYPO-L11-BOHUI",
    "管瞎": "TYPO-L12-GUANXIA",
    "撤消": "TYPO-L13-CHEXIAO",
    "拘堤": "TYPO-L14-JUTI",
    "俱狀人": "TYPO-L15-JUZHUANGREN",
    "均院": "TYPO-L16-JUNYUAN",
    "公訴不受里": "TYPO-L17-BUSHOLI",
}

_CONTEXT_RULE_IDS = {
    "合解": "TYPO-C01-HEJIE",
    "訴原": "TYPO-C02-SUYUAN",
    "附代": "TYPO-C03-FUDAI",
    "緩行": "TYPO-C04-HUANXING",
    "庭迅": "TYPO-C05-TINGXUN",
}

EXPECTED_RULE_COUNT = 22


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _namespace(tag: str) -> str:
    if not tag.startswith("{") or "}" not in tag:
        raise SnapshotError("OOXML 根元素沒有 namespace，拒絕猜測 w:t。")
    return tag[1:].split("}", 1)[0]


def _part_kind(name: str) -> str | None:
    if name == "word/document.xml":
        return "document"
    if name.startswith("word/header") and name.endswith(".xml"):
        return "header"
    if name.startswith("word/footer") and name.endswith(".xml"):
        return "footer"
    if name == "word/footnotes.xml":
        return "footnotes"
    if name == "word/endnotes.xml":
        return "endnotes"
    return None


def _natural_key(value: str) -> tuple[tuple[object, ...], ...]:
    return tuple(
        (1, int(piece), piece) if piece.isdigit() else (0, piece)
        for piece in re.split(r"(\d+)", value)
    )


def _part_sort_key(name: str) -> tuple[object, ...]:
    rank = {
        "document": 0,
        "header": 1,
        "footer": 2,
        "footnotes": 3,
        "endnotes": 4,
    }[_part_kind(name)]
    return (rank, _natural_key(name), name)


def _paragraph_text_nodes(paragraph: ET.Element, p_tag: str, t_tag: str) -> list[ET.Element]:
    """收最近祖先為此段落的 w:t；巢狀文字方塊段落不重複計數。"""

    found: list[ET.Element] = []

    def visit(node: ET.Element) -> None:
        for child in node:
            if child.tag == p_tag:
                continue
            if child.tag == t_tag:
                found.append(child)
            visit(child)

    visit(paragraph)
    return found


def _snapshot_story(story: ET.Element, namespace: str) -> tuple[list[str], set[int]]:
    p_tag = f"{{{namespace}}}p"
    t_tag = f"{{{namespace}}}t"
    paragraphs: list[str] = []
    claimed: set[int] = set()
    for paragraph in story.iter(p_tag):
        nodes = _paragraph_text_nodes(paragraph, p_tag, t_tag)
        claimed.update(id(node) for node in nodes)
        paragraphs.append(canonicalize_paragraph("".join(node.text or "" for node in nodes)))

    all_text_nodes = {id(node) for node in story.iter(t_tag)}
    if claimed != all_text_nodes:
        raise SnapshotError("發現不隸屬任何 w:p 的 w:t，拒絕遺漏字元。")
    return paragraphs, claimed


def _part_stories(
    part_name: str, root: ET.Element, namespace: str
) -> list[tuple[str, ET.Element]]:
    kind = _part_kind(part_name)
    expected_roots = {
        "document": "document",
        "header": "hdr",
        "footer": "ftr",
        "footnotes": "footnotes",
        "endnotes": "endnotes",
    }
    if kind is None or _local_name(root.tag) != expected_roots[kind]:
        raise SnapshotError(f"{part_name} 的根元素不符合 OOXML story 類型。")

    if kind in {"document", "header", "footer"}:
        return [(f"{part_name}#{'body' if kind == 'document' else kind}", root)]

    note_name = "footnote" if kind == "footnotes" else "endnote"
    id_attr = f"{{{namespace}}}id"
    notes = [child for child in root if _local_name(child.tag) == note_name]
    if not notes:
        return [(f"{part_name}#{note_name}[empty]", root)]
    return [
        (
            f"{part_name}#{note_name}[{ordinal:04d},id={note.get(id_attr, '[missing]')}]",
            note,
        )
        for ordinal, note in enumerate(notes)
    ]


def snapshot_docx(path: str | Path) -> Snapshot:
    """從存檔後 DOCX 的 zip/OOXML 取得固定順序 story→paragraph 快照。"""

    source = Path(path)
    snapshot: Snapshot = {}
    try:
        with zipfile.ZipFile(source) as archive:
            relevant = [name for name in archive.namelist() if _part_kind(name) is not None]
            if "word/document.xml" not in relevant:
                raise SnapshotError("DOCX 缺少 word/document.xml。")
            duplicates = {name for name in relevant if relevant.count(name) > 1}
            if duplicates:
                raise SnapshotError(f"DOCX 含重複 OOXML part：{sorted(duplicates)}")

            for part_name in sorted(relevant, key=_part_sort_key):
                try:
                    root = ET.fromstring(archive.read(part_name))
                except ET.ParseError as exc:
                    raise SnapshotError(f"{part_name} XML 解析失敗：{exc}") from exc
                namespace = _namespace(root.tag)
                stories = _part_stories(part_name, root, namespace)
                part_t_tag = f"{{{namespace}}}t"
                part_text_nodes = {id(node) for node in root.iter(part_t_tag)}
                part_claimed: set[int] = set()
                for story_id, story_root in stories:
                    if story_id in snapshot:
                        raise SnapshotError(f"story ID 重複：{story_id}")
                    paragraphs, claimed = _snapshot_story(story_root, namespace)
                    snapshot[story_id] = paragraphs
                    part_claimed.update(claimed)
                if part_claimed != part_text_nodes:
                    raise SnapshotError(f"{part_name} 有 w:t 未納入任何 story。")
    except SnapshotError:
        raise
    except (OSError, zipfile.BadZipFile, KeyError) as exc:
        raise SnapshotError(f"無法讀取 DOCX OOXML：{source}（{exc}）") from exc
    return snapshot


def _rule_rows() -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    seen_ids: set[str] = set()

    for wrong, correct in _format_brief.TYPO_MAP.items():
        rule_id = _LITERAL_RULE_IDS.get(wrong)
        if rule_id is None:
            raise RuleSetFreezeError(f"TYPO_MAP 出現未配置字面 rule_id 的規則：{wrong!r}")
        rows.append({"rule_id": rule_id, "kind": "literal", "wrong": wrong, "correct": correct})
        seen_ids.add(rule_id)

    for pattern, correct, wrong_label in _format_brief.CONTEXT_TYPO_RULES:
        rule_id = _CONTEXT_RULE_IDS.get(wrong_label)
        if rule_id is None:
            raise RuleSetFreezeError(
                f"CONTEXT_TYPO_RULES 出現未配置字面 rule_id 的規則：{wrong_label!r}"
            )
        rows.append({
            "rule_id": rule_id,
            "kind": "context",
            "wrong": wrong_label,
            "correct": correct,
            "pattern": pattern.pattern,
            "flags": pattern.flags,
        })
        seen_ids.add(rule_id)

    configured = set(_LITERAL_RULE_IDS.values()) | set(_CONTEXT_RULE_IDS.values())
    if len(rows) != EXPECTED_RULE_COUNT or seen_ids != configured or len(seen_ids) != len(rows):
        raise RuleSetFreezeError("22 條規則與字面 rule_id 未形成一對一封閉集合。")
    return rows


def rule_manifest() -> tuple[dict[str, object], ...]:
    """回傳 22 條現場規則及字面 ID 的唯讀副本。"""

    return tuple(dict(row) for row in _rule_rows())


def rule_table_sha256() -> str:
    """對現場規則內容、順序、regex flags 與字面 ID 建立穩定雜湊。"""

    payload = json.dumps(
        _rule_rows(), ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def rules_match_fixture(expected_sha256: str) -> bool:
    """規則增刪改或缺少字面 ID 時一律回 False。"""

    try:
        actual = rule_table_sha256()
    except RuleSetFreezeError:
        return False
    return hmac.compare_digest(actual, expected_sha256)


def replay_text(text: str, policy: ReplayPolicy = ReplayPolicy()) -> str:
    """只重放既有純字串規則；不接觸 Document、paragraph 或 mutator。"""

    replayed = text
    if policy.remove_invisible:
        replayed = INVISIBLE_RE.sub("", replayed)
    if policy.normalize_punctuation:
        replayed, _converted = normalize_punct(replayed)
    if policy.fix_typos:
        for wrong, correct in _format_brief.TYPO_MAP.items():
            replayed = replayed.replace(wrong, correct)
        for pattern, correct, _wrong_label in _format_brief.CONTEXT_TYPO_RULES:
            replayed = pattern.sub(correct, replayed)
    return canonicalize_paragraph(replayed)


def replay_snapshot(
    before: Mapping[str, list[str]], policy: ReplayPolicy = ReplayPolicy()
) -> Snapshot:
    """逐 story、逐段重放，保留所有結構邊界與 traversal 順序。"""

    return {
        story: [replay_text(paragraph, policy) for paragraph in paragraphs]
        for story, paragraphs in before.items()
    }


def snapshot_from_paragraphs(
    paragraphs: Iterable[str], *, story: str = DOCUMENT_BODY_STORY
) -> Snapshot:
    """把非 DOCX 來源（例如 raw MD）建立為同一種段落快照。

    呼叫端必須先依自己 lane 的明確 grammar 移除控制行與不會建段的空行；本函式
    只負責把每個原始段落放進與 OOXML snapshot 相同的 canonical domain。
    """

    return {
        story: [canonicalize_paragraph(wtext_equivalent(paragraph)) for paragraph in paragraphs]
    }


def visible_body_scope(snapshot: Mapping[str, list[str]]) -> Snapshot:
    """取 mirror/build 可見正文段落，並排除 canonicalization 後為空的段。"""

    body = body_scope(snapshot)
    return {
        DOCUMENT_BODY_STORY: [
            paragraph for paragraph in body[DOCUMENT_BODY_STORY] if paragraph
        ]
    }


# ---------- W3：DOCX → Markdown 可見內容投影 ----------

class ExtractProjectionError(SnapshotError):
    """無法以獨立 OOXML parser 建立 extract 的可見內容投影。"""


class ExtractMetadataError(ExtractProjectionError):
    """看似 extract 控制註解卻不屬於此版本封閉 grammar。"""


@dataclass(frozen=True)
class ExtractProjectionResult:
    """設計見 docs/DESIGN.md。"""

    source: Snapshot
    markdown: Snapshot
    differences: tuple[SnapshotDifference, ...]


# 這不是通用 HTML comment parser。只接受 _Extractor 現在逐字輸出的控制語言；
# 一個看似 extract 的未知鍵必須 fail-loud，普通使用者 HTML comment 則是正文。
_EXTRACT_LIKE_RE = re.compile(r"<!--\s*extract\s*:", re.IGNORECASE)
_EXTRACT_PARAGRAPH_ID_RE = re.compile(r"(?:p\d{4,}(?:#[0-9A-Fa-f]{8})?|_mir_p\d{4,})\Z")
_EXTRACT_TABLE_ID_RE = re.compile(r"t\d{4,}\Z")
_EXTRACT_TEXTBOX_ID_RE = re.compile(r"x\d{4,}\Z")
_EXTRACT_POSITIVE_INT_RE = re.compile(r"[1-9]\d*\Z")
_EXTRACT_NUM_RE = re.compile(r"\d+\.\d+\Z")
_EXTRACT_STYLE_RE = re.compile(r"[^\s<>]+\Z")


def _parse_extract_metadata_source(first: str, tokens: list[str], index: int) -> int:
    """驗證 extract 的遞迴 source grammar，回傳下一個 token 索引。"""

    if first == "body":
        return index
    if first.startswith("table=") and _EXTRACT_TABLE_ID_RE.fullmatch(first[6:]):
        if index + 1 >= len(tokens):
            raise ExtractMetadataError("table source 缺少 r/c")
        row, column = tokens[index:index + 2]
        if not (
            row.startswith("r=")
            and column.startswith("c=")
            and _EXTRACT_POSITIVE_INT_RE.fullmatch(row[2:])
            and _EXTRACT_POSITIVE_INT_RE.fullmatch(column[2:])
        ):
            raise ExtractMetadataError("table source 的 r/c 格式不合法")
        return index + 2
    if first.startswith("textbox=") and _EXTRACT_TEXTBOX_ID_RE.fullmatch(first[8:]):
        if index >= len(tokens) or not tokens[index].startswith("parent="):
            raise ExtractMetadataError("textbox source 缺少 parent")
        return _parse_extract_metadata_source(tokens[index][7:], tokens, index + 1)
    raise ExtractMetadataError(f"未知 source={first!r}")


def _is_exact_extract_metadata(line: str) -> bool:
    """只認出 extract_brief.py 精確生成的一個控制行。"""

    if not _EXTRACT_LIKE_RE.search(line):
        return False
    prefix, suffix = "<!-- extract: ", " -->"
    if not (line.startswith(prefix) and line.endswith(suffix)):
        raise ExtractMetadataError("類 extract 註解不是 extract_brief.py 的精確輸出格式")
    payload = line[len(prefix):-len(suffix)]
    if not payload or payload != payload.strip() or "  " in payload:
        raise ExtractMetadataError("extract 控制註解含不允許的空白格式")
    tokens = payload.split(" ")

    if tokens[0].startswith("anchor="):
        if (
            len(tokens) < 2
            or not _EXTRACT_PARAGRAPH_ID_RE.fullmatch(tokens[0][7:])
            or not tokens[1].startswith("source=")
        ):
            raise ExtractMetadataError("anchor 註解缺少合法 anchor 或 source")
        index = _parse_extract_metadata_source(tokens[1][7:], tokens, 2)
        if index < len(tokens) and tokens[index].startswith("num="):
            if not _EXTRACT_NUM_RE.fullmatch(tokens[index][4:]):
                raise ExtractMetadataError("anchor 註解的 num 格式不合法")
            index += 1
        if index < len(tokens) and tokens[index].startswith("style="):
            if not _EXTRACT_STYLE_RE.fullmatch(tokens[index][6:]):
                raise ExtractMetadataError("anchor 註解的 style 格式不合法")
            index += 1
        if index != len(tokens):
            raise ExtractMetadataError("anchor 註解含未知鍵或鍵序")
        return True

    if tokens[0].startswith("table="):
        if not _EXTRACT_TABLE_ID_RE.fullmatch(tokens[0][6:]):
            raise ExtractMetadataError("table 註解的 ID 格式不合法")
        if len(tokens) == 2 and tokens[1] == "end":
            return True
        if len(tokens) >= 4 and tokens[1].startswith("source="):
            index = _parse_extract_metadata_source(tokens[1][7:], tokens, 2)
            if index == len(tokens) - 2 and tokens[index:index + 2] == ["start;", "structure=protected"]:
                return True
        if (
            len(tokens) == 3
            and tokens[1].startswith("r=")
            and tokens[2].startswith("c=")
            and _EXTRACT_POSITIVE_INT_RE.fullmatch(tokens[1][2:])
            and _EXTRACT_POSITIVE_INT_RE.fullmatch(tokens[2][2:])
        ):
            return True
        raise ExtractMetadataError("table 註解不符合已知 start/cell/end grammar")

    if tokens[0].startswith("textbox="):
        if not _EXTRACT_TEXTBOX_ID_RE.fullmatch(tokens[0][8:]):
            raise ExtractMetadataError("textbox 註解的 ID 格式不合法")
        if len(tokens) == 2 and tokens[1] == "end":
            return True
        if len(tokens) >= 3 and tokens[1].startswith("parent="):
            index = _parse_extract_metadata_source(tokens[1][7:], tokens, 2)
            if index == len(tokens) - 2 and tokens[index:index + 2] == ["start;", "structure=protected"]:
                return True
        raise ExtractMetadataError("textbox 註解不符合已知 start/end grammar")

    raise ExtractMetadataError("extract 控制註解缺少已知類型（anchor/table/textbox）")


def strip_extract_metadata(raw_lines: Iterable[str]) -> tuple[list[str], int]:
    """移除封閉 grammar 的 extract metadata；普通 HTML comment 保持可見。"""

    kept: list[str] = []
    stripped = 0
    for line_number, line in enumerate(raw_lines, start=1):
        try:
            is_metadata = _is_exact_extract_metadata(line)
        except ExtractMetadataError as exc:
            raise ExtractMetadataError(f"第 {line_number} 行：{exc}") from exc
        if is_metadata:
            stripped += 1
        else:
            kept.append(line)
    return kept, stripped


def markdown_visible_projection(markdown: str) -> Snapshot:
    """將 extract 輸出的 MD 轉為與 OOXML 同一 canonical 可見內容域。"""

    visible_lines, _stripped = strip_extract_metadata(markdown.splitlines())
    return visible_body_scope(snapshot_from_paragraphs(visible_lines))


_PROJECTION_WNS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_PROJECTION_MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_PROJECTION_PAGE_NUMBER_VALUE = r"[0-9０-９IVXLCDMivxlcdm〇零一二三四五六七八九十百千壹貳參肆伍陸柒捌玖拾佰仟]+"
_PROJECTION_PAGE_FOOTER_PATTERNS = (
    re.compile(rf"^\s*{_PROJECTION_PAGE_NUMBER_VALUE}\s*$"),
    re.compile(rf"^\s*第\s*{_PROJECTION_PAGE_NUMBER_VALUE}\s*頁\s*(?:[,，]\s*共\s*{_PROJECTION_PAGE_NUMBER_VALUE}\s*頁\s*)?$"),
    re.compile(rf"^\s*Page\s+{_PROJECTION_PAGE_NUMBER_VALUE}\s+of\s+{_PROJECTION_PAGE_NUMBER_VALUE}\s*$", re.I),
)


def _projection_attr(element: ET.Element | None, name: str) -> str | None:
    return element.get(_PROJECTION_WNS + name) if element is not None else None


def _projection_child_value(element: ET.Element | None, name: str) -> str | None:
    return _projection_attr(element.find(_PROJECTION_WNS + name) if element is not None else None, "val")


def _projection_iter_textboxes(root: ET.Element):
    """依文件順序列出 w:txbxContent，略過 mc:Fallback（VML 後備）子樹，與 extract_brief 一致。"""

    stack = [root]
    while stack:
        node = stack.pop()
        for child in reversed(list(node)):
            if child.tag == _PROJECTION_MC_FALLBACK:
                continue
            stack.append(child)
        if node is not root and node.tag == _PROJECTION_WNS + "txbxContent":
            yield node


def _projection_text_nodes(paragraph: ET.Element) -> str:
    """獨立模擬 Paragraph.text 的可見字串，且不把巢狀文字框重複算進 host。"""

    p_tag = _PROJECTION_WNS + "p"
    t_tag = _PROJECTION_WNS + "t"
    chunks: list[str] = []

    def visit(node: ET.Element) -> None:
        for child in node:
            if child.tag == p_tag:
                continue
            if child.tag == t_tag:
                chunks.append(child.text or "")
            elif child.tag == _PROJECTION_WNS + "tab":
                chunks.append("\t")
            elif child.tag in {_PROJECTION_WNS + "br", _PROJECTION_WNS + "cr"}:
                chunks.append("\n")
            else:
                visit(child)

    visit(paragraph)
    return "".join(chunks)


def _projection_paragraph_wtext(paragraph: ET.Element) -> str:
    """non-body footer gate 專用：只取 w:t，與既有 extractor 行為一致。"""

    return "".join(node.text or "" for node in paragraph.iter(_PROJECTION_WNS + "t"))


def _projection_has_page_field(paragraph: ET.Element) -> bool:
    instruction = "".join(
        node.text or "" for node in paragraph.iter(_PROJECTION_WNS + "instrText")
    )
    if re.search(r"\bPAGE\b", instruction, flags=re.I):
        return True
    return any(
        re.search(r"\bPAGE\b", field.get(_PROJECTION_WNS + "instr") or "", flags=re.I)
        for field in paragraph.iter(_PROJECTION_WNS + "fldSimple")
    )


def _projection_system_page_footer(paragraph: ET.Element, part_name: str) -> bool:
    return (
        part_name.startswith("word/footer")
        and _projection_has_page_field(paragraph)
        and any(pattern.fullmatch(_projection_paragraph_wtext(paragraph))
                for pattern in _PROJECTION_PAGE_FOOTER_PATTERNS)
    )


def _projection_nonbody_scope_is_safe(archive: zipfile.ZipFile) -> None:
    """獨立確認 extraction 不會靜默遺漏 non-body story 文字。"""

    word_xml = [name for name in archive.namelist() if name.startswith("word/") and name.endswith(".xml")]
    duplicates = {name for name in word_xml if word_xml.count(name) > 1}
    if duplicates:
        raise ExtractProjectionError(f"DOCX 含重複 word XML part：{sorted(duplicates)}")
    for part_name in word_xml:
        if part_name == "word/document.xml":
            continue
        try:
            root = ET.fromstring(archive.read(part_name))
        except ET.ParseError as exc:
            raise ExtractProjectionError(f"DOCX XML 損毀，無法安全讀取 {part_name}") from exc
        parent_map = {child: parent for parent in root.iter() for child in parent}
        for text_node in root.iter(_PROJECTION_WNS + "t"):
            if not (text_node.text or "").strip():
                continue
            ancestor = parent_map.get(text_node)
            paragraph = None
            while ancestor is not None:
                if ancestor.tag == _PROJECTION_WNS + "p":
                    paragraph = ancestor
                    break
                ancestor = parent_map.get(ancestor)
            if paragraph is not None and _projection_system_page_footer(paragraph, part_name):
                continue
            excerpt = (
                _projection_paragraph_wtext(paragraph).strip()[:30]
                if paragraph is not None
                else (text_node.text or "").strip()[:30]
            )
            raise ExtractProjectionError(
                f"偵測到 non-body story part {part_name} 內含未抽取文字「{excerpt}」；"
                "本版僅安全抽取 word/document.xml，為避免斷言與抽取範圍不一致已拒絕輸出"
            )


@dataclass(frozen=True)
class _ProjectionLevel:
    num_fmt: str
    level_text: str
    start: int
    restart: int | None


def _projection_level(element: ET.Element) -> _ProjectionLevel:
    ilvl = _projection_attr(element, "ilvl") or "0"
    try:
        parsed_ilvl = int(ilvl)
        start = int(_projection_child_value(element, "start") or "1")
        restart_raw = _projection_child_value(element, "lvlRestart")
        restart = int(restart_raw) if restart_raw is not None else None
    except ValueError as exc:
        raise ExtractProjectionError("numbering.xml 含非整數的 ilvl/start/lvlRestart") from exc
    if start < 0:
        raise ExtractProjectionError(f"numbering.xml 含不合法的 start={start}")
    return _ProjectionLevel(
        _projection_child_value(element, "numFmt") or "decimal",
        _projection_child_value(element, "lvlText") or f"%{parsed_ilvl + 1}.",
        start,
        restart,
    )


def _projection_num_pr(element: ET.Element | None) -> tuple[str | None, int | None]:
    if element is None:
        return None, None
    raw_ilvl = _projection_child_value(element, "ilvl")
    try:
        return _projection_child_value(element, "numId"), int(raw_ilvl) if raw_ilvl is not None else None
    except ValueError as exc:
        raise ExtractProjectionError(f"段落 numPr 的 ilvl 非整數：{raw_ilvl!r}") from exc


class _ProjectionStyles:
    """W3 的獨立 OOXML pStyle/basedOn parser，不能借用 extractor 物件模型。"""

    def __init__(self, root: ET.Element | None):
        self.rows: dict[str, tuple[str | None, str | None, int | None]] = {}
        self.cache: dict[str, tuple[str | None, int | None]] = {}
        self.default_style: str | None = None
        if root is None:
            return
        for style in root.findall(_PROJECTION_WNS + "style"):
            if _projection_attr(style, "type") != "paragraph":
                continue
            style_id = _projection_attr(style, "styleId")
            if not style_id:
                continue
            if _projection_attr(style, "default") == "1":
                self.default_style = style_id
            based_on = _projection_child_value(style, "basedOn")
            p_pr = style.find(_PROJECTION_WNS + "pPr")
            self.rows[style_id] = (based_on, *_projection_num_pr(
                p_pr.find(_PROJECTION_WNS + "numPr") if p_pr is not None else None
            ))
        if self.default_style is None and "Normal" in self.rows:
            self.default_style = "Normal"

    def resolve(self, style_id: str | None) -> tuple[str | None, int | None]:
        return self._resolve(style_id, set()) if style_id else (None, None)

    def _resolve(self, style_id: str, seen: set[str]) -> tuple[str | None, int | None]:
        if style_id in self.cache:
            return self.cache[style_id]
        if style_id in seen:
            raise ExtractProjectionError(f"styles.xml 的 basedOn 鏈循環於 {style_id!r}")
        seen.add(style_id)
        based_on, own_num_id, own_ilvl = self.rows.get(style_id, (None, None, None))
        base_num_id, base_ilvl = self._resolve(based_on, seen) if based_on else (None, None)
        value = (
            (None, None)
            if own_num_id == "0"
            else (own_num_id if own_num_id is not None else base_num_id,
                  own_ilvl if own_ilvl is not None else base_ilvl)
        )
        seen.remove(style_id)
        self.cache[style_id] = value
        return value


class _ProjectionNumbering:
    def __init__(self, root: ET.Element | None, styles: _ProjectionStyles):
        self.styles = styles
        self.abstract: dict[str, dict[int, _ProjectionLevel]] = {}
        self.links: dict[str, tuple[str | None, str | None]] = {}
        self.numbers: dict[str, tuple[str, dict[int, tuple[int | None, _ProjectionLevel | None]]]] = {}
        if root is None:
            return
        for abstract in root.findall(_PROJECTION_WNS + "abstractNum"):
            abstract_id = _projection_attr(abstract, "abstractNumId")
            if abstract_id is None:
                continue
            levels: dict[int, _ProjectionLevel] = {}
            for level in abstract.findall(_PROJECTION_WNS + "lvl"):
                raw_ilvl = _projection_attr(level, "ilvl")
                try:
                    if raw_ilvl is None:
                        raise ValueError("missing ilvl")
                    ilvl = int(raw_ilvl)
                except ValueError as exc:
                    raise ExtractProjectionError(f"abstractNum {abstract_id} 的 lvl 缺少或含非整數 ilvl") from exc
                levels[ilvl] = _projection_level(level)
            self.abstract[abstract_id] = levels
            self.links[abstract_id] = (
                _projection_child_value(abstract, "numStyleLink"),
                _projection_child_value(abstract, "styleLink"),
            )
        for number in root.findall(_PROJECTION_WNS + "num"):
            number_id = _projection_attr(number, "numId")
            abstract_id = _projection_child_value(number, "abstractNumId")
            if not number_id or abstract_id is None:
                continue
            overrides: dict[int, tuple[int | None, _ProjectionLevel | None]] = {}
            for override in number.findall(_PROJECTION_WNS + "lvlOverride"):
                raw_ilvl = _projection_attr(override, "ilvl")
                try:
                    ilvl = int(raw_ilvl) if raw_ilvl is not None else None
                    start_raw = _projection_child_value(override, "startOverride")
                    start = int(start_raw) if start_raw is not None else None
                except ValueError as exc:
                    raise ExtractProjectionError(f"numId {number_id} 的 lvlOverride 含非整數") from exc
                if ilvl is None:
                    raise ExtractProjectionError(f"numId {number_id} 的 lvlOverride 缺少 ilvl")
                level = override.find(_PROJECTION_WNS + "lvl")
                overrides[ilvl] = (start, _projection_level(level) if level is not None else None)
            self.numbers[number_id] = (abstract_id, overrides)

    def effective_id(self, number_id: str, ilvl: int) -> str:
        seen: set[str] = set()
        current = number_id
        while True:
            if current in seen:
                raise ExtractProjectionError(f"numbering.xml 的 styleLink 形成循環（numId {number_id}）")
            seen.add(current)
            item = self.numbers.get(current)
            if item is None:
                raise ExtractProjectionError(f"段落引用不存在的 numId={current}")
            abstract_id, _overrides = item
            if ilvl in self.abstract.get(abstract_id, {}):
                return current
            target = None
            for style_id in self.links.get(abstract_id, (None, None)):
                candidate, _candidate_ilvl = self.styles.resolve(style_id)
                if candidate and candidate != "0":
                    target = candidate
                    break
            if target is None:
                return current
            current = target

    def level(self, number_id: str, ilvl: int) -> _ProjectionLevel | None:
        item = self.numbers.get(number_id)
        if item is None:
            return None
        abstract_id, overrides = item
        base = self.abstract.get(abstract_id, {}).get(ilvl)
        start_override, level_override = overrides.get(ilvl, (None, None))
        level = level_override or base
        if level is None:
            return None
        return (
            _ProjectionLevel(level.num_fmt, level.level_text, start_override, level.restart)
            if start_override is not None else level
        )


def _projection_counting(n: int, digits: str, ten: str, hundred: str, thousand: str) -> str:
    if n <= 0:
        return digits[0]
    if n > 9999:
        raise ExtractProjectionError(f"台式編號值 {n} 超過安全支援上限 9999")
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
        prefix = digits[tens] if tens > 1 or (thousands or hundreds) else ""
        parts.append(prefix + ten)
    elif (thousands or hundreds) and units:
        parts.append(digits[0])
    if units:
        parts.append(digits[units])
    return "".join(parts) or digits[0]


def _projection_roman(n: int) -> str:
    if n <= 0 or n >= 4000:
        raise ExtractProjectionError(f"Roman 編號值 {n} 不在安全支援範圍 1–3999")
    values = ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"),
              (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"),
              (5, "V"), (4, "IV"), (1, "I"))
    result: list[str] = []
    for value, glyph in values:
        while n >= value:
            result.append(glyph)
            n -= value
    return "".join(result)


def _projection_letter(n: int, *, upper: bool) -> str:
    if n <= 0:
        raise ExtractProjectionError(f"英文字母編號不支援 {n}")
    chars: list[str] = []
    while n:
        n, remainder = divmod(n - 1, 26)
        chars.append(chr((ord("A") if upper else ord("a")) + remainder))
    return "".join(reversed(chars))


def _projection_render_number(fmt: str, value: int) -> str:
    renderers = {
        "decimal": lambda n: str(n),
        "decimalZero": lambda n: str(n).zfill(2),
        "taiwaneseCounting": lambda n: _projection_counting(n, "零一二三四五六七八九", "十", "百", "千"),
        "taiwaneseCountingThousand": lambda n: _projection_counting(n, "零一二三四五六七八九", "十", "百", "千"),
        "chineseCounting": lambda n: _projection_counting(n, "零一二三四五六七八九", "十", "百", "千"),
        "chineseCountingThousand": lambda n: _projection_counting(n, "零一二三四五六七八九", "十", "百", "千"),
        "ideographDigital": lambda n: "".join("〇一二三四五六七八九"[int(char)] for char in str(n)),
        "ideographLegalTraditional": lambda n: _projection_counting(n, "零壹貳參肆伍陸柒捌玖", "拾", "佰", "仟"),
        "ideographTraditional": lambda n: "甲乙丙丁戊己庚辛壬癸"[n - 1] if 1 <= n <= 10 else (_ for _ in ()).throw(ExtractProjectionError(f"ideographTraditional 編號值 {n} 超出甲至癸範圍")),
        "lowerLetter": lambda n: _projection_letter(n, upper=False),
        "upperLetter": lambda n: _projection_letter(n, upper=True),
        "lowerRoman": lambda n: _projection_roman(n).lower(),
        "upperRoman": _projection_roman,
        "bullet": lambda _n: "",
        "none": lambda _n: "",
    }
    try:
        return renderers[fmt](value)
    except KeyError as exc:
        raise ExtractProjectionError(f"numFmt={fmt!r} 尚未安全支援，拒絕猜測 marker") from exc


class _ProjectionCounter:
    def __init__(self, model: _ProjectionNumbering):
        self.model = model
        self.state: dict[str, dict[int, int]] = {}

    def hit(self, number_id: str, ilvl: int) -> dict[int, int]:
        level = self.model.level(number_id, ilvl)
        if level is None:
            raise ExtractProjectionError(f"numId={number_id} 沒有可用的第 {ilvl} 層定義")
        levels = self.state.setdefault(number_id, {})
        levels[ilvl] = levels.get(ilvl, level.start - 1) + 1
        for deeper in list(levels):
            if deeper <= ilvl:
                continue
            deeper_level = self.model.level(number_id, deeper)
            if deeper_level is None:
                raise ExtractProjectionError(f"numId={number_id} 的既有第 {deeper} 層缺少定義")
            if deeper_level.restart is None or deeper_level.restart == ilvl + 1:
                del levels[deeper]
        return dict(levels)

    def marker(self, number_id: str, ilvl: int, values: Mapping[int, int]) -> str:
        level = self.model.level(number_id, ilvl)
        if level is None:
            raise ExtractProjectionError(f"numId={number_id} 無法渲染第 {ilvl} 層")
        marker = level.level_text
        for placeholder_number in range(9, 0, -1):
            placeholder = f"%{placeholder_number}"
            if placeholder not in marker:
                continue
            reference = placeholder_number - 1
            reference_level = self.model.level(number_id, reference)
            if reference_level is None:
                raise ExtractProjectionError(f"numId={number_id} 的 lvlText 引用不存在的 %{placeholder_number}")
            marker = marker.replace(placeholder, _projection_render_number(
                reference_level.num_fmt, values.get(reference, reference_level.start)
            ))
        return marker


class _VisibleProjectionWalker:
    """以 OOXML direct-child 文序重放 extractor 的可見 scope，不載入 extract_brief。"""

    def __init__(self, styles: _ProjectionStyles, numbering: _ProjectionNumbering):
        self.styles = styles
        self.numbering = numbering
        self.counter = _ProjectionCounter(numbering)
        self.lines: list[str] = []
        self.seen_textboxes: set[int] = set()

    def walk(self, container: ET.Element, context: str) -> None:
        for child in container:
            if child.tag == _PROJECTION_WNS + "p":
                self.emit_paragraph(child, context)
            elif child.tag == _PROJECTION_WNS + "tbl":
                self.emit_table(child, context)
            elif child.tag == _PROJECTION_WNS + "sectPr":
                continue
            elif "".join(child.itertext()).strip():
                raise ExtractProjectionError(
                    f"{context} 含未支援且有文字的 OOXML 元素 {_local_name(child.tag)}，拒絕靜默略過"
                )

    def emit_table(self, table: ET.Element, context: str) -> None:
        for row_index, row in enumerate(table.findall(_PROJECTION_WNS + "tr"), start=1):
            for cell_index, cell in enumerate(row.findall(_PROJECTION_WNS + "tc"), start=1):
                self.walk(cell, f"table r={row_index} c={cell_index} parent={context}")

    def emit_paragraph(self, paragraph: ET.Element, context: str) -> None:
        textboxes = list(_projection_iter_textboxes(paragraph))
        text = _projection_text_nodes(paragraph)
        if text or not textboxes:
            p_pr = paragraph.find(_PROJECTION_WNS + "pPr")
            style = _projection_child_value(p_pr, "pStyle") or self.styles.default_style
            style_num_id, style_ilvl = self.styles.resolve(style)
            direct_num_id, direct_ilvl = _projection_num_pr(
                p_pr.find(_PROJECTION_WNS + "numPr") if p_pr is not None else None
            )
            number_id = direct_num_id if direct_num_id is not None else style_num_id
            ilvl = direct_ilvl if direct_ilvl is not None else style_ilvl
            if number_id == "0":
                number_id = None
            if number_id is not None:
                effective = self.numbering.effective_id(number_id, ilvl if ilvl is not None else 0)
                level = ilvl if ilvl is not None else 0
                text = "　" * level + self.counter.marker(effective, level, self.counter.hit(effective, level)) + text
            self.lines.extend(text.split("\n"))
        for textbox in textboxes:
            identifier = id(textbox)
            if identifier in self.seen_textboxes:
                continue
            self.seen_textboxes.add(identifier)
            self.walk(textbox, f"textbox parent={context}")

    def assert_all_textboxes_seen(self, body: ET.Element) -> None:
        unseen = [textbox for textbox in _projection_iter_textboxes(body) if id(textbox) not in self.seen_textboxes]
        if unseen:
            raise ExtractProjectionError("偵測到正文文字框，但其位置不在可抽取段落／表格流程中，拒絕靜默略過")


def visible_projection_docx(path: str | Path) -> Snapshot:
    """從來源 DOCX 以獨立 OOXML parser 產出 extract 可見內容（含活編號 marker）。"""

    source = Path(path)
    try:
        with zipfile.ZipFile(source) as archive:
            names = archive.namelist()
            if names.count("word/document.xml") != 1:
                raise ExtractProjectionError("DOCX 必須恰有一份 word/document.xml")
            try:
                document = ET.fromstring(archive.read("word/document.xml"))
                styles = ET.fromstring(archive.read("word/styles.xml")) if "word/styles.xml" in names else None
                numbering = ET.fromstring(archive.read("word/numbering.xml")) if "word/numbering.xml" in names else None
            except ET.ParseError as exc:
                raise ExtractProjectionError("DOCX 的 document/styles/numbering XML 解析失敗") from exc
            if document.tag != _PROJECTION_WNS + "document":
                raise ExtractProjectionError("word/document.xml 根元素不符合 WordprocessingML document")
            _projection_nonbody_scope_is_safe(archive)
            body = document.find(_PROJECTION_WNS + "body")
            if body is None:
                raise ExtractProjectionError("word/document.xml 缺少 w:body")
            projection_styles = _ProjectionStyles(styles)
            walker = _VisibleProjectionWalker(projection_styles, _ProjectionNumbering(numbering, projection_styles))
            walker.walk(body, "body")
            walker.assert_all_textboxes_seen(body)
            # 來源投影也必須走 W0 唯一 canonicalization；否則 DOCX 內原有的
            # tab／全形版面空格會和 MD 端的 w:t-equivalent 域產生假差異。
            return visible_body_scope(snapshot_from_paragraphs(walker.lines))
    except ExtractProjectionError:
        raise
    except (OSError, zipfile.BadZipFile, KeyError) as exc:
        raise ExtractProjectionError(f"無法讀取 DOCX OOXML：{source}（{exc}）") from exc


def verify_extract_projection(source_docx: str | Path, markdown: str) -> ExtractProjectionResult:
    """W3 比較入口：來源可見投影 vs. 僅剝封閉 metadata grammar 的 MD。"""

    source = visible_projection_docx(source_docx)
    actual = markdown_visible_projection(markdown)
    return ExtractProjectionResult(source, actual, compare_snapshots(source, actual))


def compare_snapshots(
    expected: Mapping[str, list[str]], actual: Mapping[str, list[str]]
) -> tuple[SnapshotDifference, ...]:
    differences: list[SnapshotDifference] = []
    expected_stories = list(expected)
    actual_stories = list(actual)
    if expected_stories != actual_stories:
        differences.append(SnapshotDifference(
            "story-order-or-membership", "[stories]", None, expected_stories, actual_stories
        ))

    for story in expected_stories:
        if story not in actual:
            differences.append(SnapshotDifference(
                "missing-story", story, None, expected[story], None
            ))
            continue
        expected_paragraphs = expected[story]
        actual_paragraphs = actual[story]
        if len(expected_paragraphs) != len(actual_paragraphs):
            differences.append(SnapshotDifference(
                "paragraph-count", story, None,
                len(expected_paragraphs), len(actual_paragraphs)
            ))
        for index, (expected_text, actual_text) in enumerate(
            zip(expected_paragraphs, actual_paragraphs)
        ):
            if expected_text != actual_text:
                differences.append(SnapshotDifference(
                    "paragraph-text", story, index, expected_text, actual_text
                ))

    for story in actual_stories:
        if story not in expected:
            differences.append(SnapshotDifference(
                "extra-story", story, None, None, actual[story]
            ))
    return tuple(differences)


def assert_snapshot(
    before: Mapping[str, list[str]],
    after: Mapping[str, list[str]],
    policy: ReplayPolicy = ReplayPolicy(),
) -> Snapshot:
    """after 必須逐 story、逐段等於 before 的純函式重放結果。"""

    expected = replay_snapshot(before, policy)
    differences = compare_snapshots(expected, after)
    if differences:
        raise CharAssertionError(differences)
    return expected


def assert_docx(
    before_path: str | Path,
    after_path: str | Path,
    policy: ReplayPolicy = ReplayPolicy(),
) -> Snapshot:
    """便利 API；只讀兩份存檔後 DOCX，絕不重跑整形流程。"""

    return assert_snapshot(snapshot_docx(before_path), snapshot_docx(after_path), policy)


def body_scope(snapshot: Mapping[str, list[str]]) -> Snapshot:
    """    W1 不把 header/footer/footnote 納入可放行 scope。它們仍由 W0 snapshot API
    可見，但必須在後續波次各自建立明確的系統生成／人工內容規則。
"""

    if DOCUMENT_BODY_STORY not in snapshot:
        raise SnapshotError(f"快照缺少 W1 必要的 {DOCUMENT_BODY_STORY}。")
    return {DOCUMENT_BODY_STORY: list(snapshot[DOCUMENT_BODY_STORY])}


def snapshot_text_length(snapshot: Mapping[str, list[str]]) -> int:
    """回傳 snapshot 中所有可見 w:t 字元數（不含 story／段落 metadata）。"""

    return sum(len(text) for paragraphs in snapshot.values() for text in paragraphs)


def snapshot_sha256(snapshot: Mapping[str, list[str]]) -> str:
    """設計見 docs/DESIGN.md。"""

    payload = json.dumps(
        {story: list(paragraphs) for story, paragraphs in snapshot.items()},
        ensure_ascii=False,
        separators=(",", ":"),
    ).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def delta_sha256(differences: Iterable[SnapshotDifference]) -> str:
    """以完整逐差異資料產生接受摘要；不能以泛用旗標取代。"""

    rows = [
        {
            "kind": difference.kind,
            "story": difference.story,
            "paragraph_index": difference.paragraph_index,
            "expected": difference.expected,
            "actual": difference.actual,
        }
        for difference in differences
    ]
    payload = json.dumps(
        rows, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def wtext_equivalent(text: str) -> str:
    """模擬 W0 快照只收 w:t 的界線；w:tab 不是字元級比較的對象。"""

    return text.replace("\t", "")


def _layout_skeleton(text: str) -> str:
    """只拿掉版面空白與兩種冒號，保留一切實質字元的順序與數量。"""

    return "".join(
        char for char in wtext_equivalent(text)
        if char not in {" ", "\u3000", ":", "："}
    )


def apply_ledger_events(
    expected: Mapping[str, list[str]],
    events: Iterable[LedgerEvent],
    policy: ReplayPolicy,
) -> Snapshot:
    """將 mutation-site ledger 疊在既有純函式 expected 上。

    W1 與 build 都用此函式，不建立第二套「狀頭一律可改」白名單。每筆 event
    都必須能從目前 expected 的原文字重放得到，否則拒絕把它當成合法差異。
    """

    result = {story: list(paragraphs) for story, paragraphs in expected.items()}
    if DOCUMENT_BODY_STORY not in result:
        raise LedgerError(f"快照缺少 ledger 必要的 {DOCUMENT_BODY_STORY}。")
    values = result[DOCUMENT_BODY_STORY]
    removed: set[int] = set()
    for event in events:
        if not 0 <= event.paragraph_index < len(values):
            raise LedgerError(f"ledger event 段落序號越界：{event.paragraph_index + 1}。")
        if event.kind == "empty-paragraph-removal":
            if values[event.paragraph_index] != "":
                raise LedgerError(
                    f"空段刪除 event 第 {event.paragraph_index + 1} 段與 before snapshot 不一致。"
                )
            removed.add(event.paragraph_index)
            continue
        old = replay_text(wtext_equivalent(event.old), policy)
        if values[event.paragraph_index] != old:
            raise LedgerError(
                f"ledger event 第 {event.paragraph_index + 1} 段非從目前 expected 發出，拒絕放行。"
            )
        values[event.paragraph_index] = replay_text(
            wtext_equivalent(event.new), policy
        )
    result[DOCUMENT_BODY_STORY] = [
        value for index, value in enumerate(values) if index not in removed
    ]
    return result


def apply_livelist_label_events(
    expected: Mapping[str, list[str]],
    events: Iterable[LiveListLabelEvent],
) -> Snapshot:
    """逐段重放 LiveList 的精確死編號剝除，不提供籠統編號豁免。

    每一 event 必須同時證明：(1) 段落對位；(2) 剝除前綴確實包含所列
    原標籤且其餘僅為空白；(3) 原標籤與 Word 將生成的完整可視 label 完全
    相同。只有該筆 event 明載 ``renumber_authorized`` 時，(3) 才可在
    ``--allow-renumber`` 的既有明示逃生口下放行。相同段落不得重複記帳。
    """

    result = {story: list(paragraphs) for story, paragraphs in expected.items()}
    if DOCUMENT_BODY_STORY not in result:
        raise LedgerError(f"快照缺少 LiveList ledger 必要的 {DOCUMENT_BODY_STORY}。")
    values = result[DOCUMENT_BODY_STORY]
    claimed: set[int] = set()

    for event in events:
        if event.kind != LIVELIST_LABEL_EVENT_KIND:
            raise LedgerError(f"未知 LiveList event kind：{event.kind!r}。")
        index = event.paragraph_index
        if not 0 <= index < len(values):
            raise LedgerError(f"LiveList event 段落序號越界：{index + 1}。")
        if index in claimed:
            raise LedgerError(f"LiveList 第 {index + 1} 段 event 重複記帳。")
        claimed.add(index)

        before = canonicalize_paragraph(wtext_equivalent(event.before))
        after = canonicalize_paragraph(wtext_equivalent(event.after))
        if values[index] != before:
            raise LedgerError(
                f"LiveList event 第 {index + 1} 段非從目前 expected 發出，拒絕放行。"
            )
        if event.original_label != event.generated_label and not event.renumber_authorized:
            raise LedgerError(
                f"LiveList 第 {index + 1} 段原標籤 {event.original_label!r} 與生成 label "
                f"{event.generated_label!r} 不完全相同。"
            )
        if not event.original_label:
            raise LedgerError(f"LiveList 第 {index + 1} 段不得以空標籤建立 event。")
        if not event.before.startswith(event.removed_prefix):
            raise LedgerError(f"LiveList 第 {index + 1} 段剝除前綴與 before 不一致。")
        label_at = event.removed_prefix.find(event.original_label)
        if label_at < 0:
            raise LedgerError(f"LiveList 第 {index + 1} 段剝除前綴未含原標籤。")
        outside_label = (
            event.removed_prefix[:label_at]
            + event.removed_prefix[label_at + len(event.original_label):]
        )
        if outside_label.strip():
            raise LedgerError(
                f"LiveList 第 {index + 1} 段剝除前綴除原標籤外含非空白字元。"
            )
        replayed_after = event.before[len(event.removed_prefix):]
        if replayed_after != event.after:
            raise LedgerError(f"LiveList 第 {index + 1} 段 after 不是精確剝除前綴的結果。")
        values[index] = after

    return result


class BodyAssertionLedger:
    """W1 的細粒度 body ledger。

    這不是靜態白名單：每筆 event 都由 ``_rewrite_para_text`` 或空段刪除的
    實際 mutation site 呼叫。event 只能改變空白／tab 與半形、全形冒號；其餘
    任一字元（姓名、案號、地址等）不同即在 mutation 前拒絕記帳。
    """

    def __init__(
        self,
        before: Mapping[str, list[str]],
        paragraph_elements: Iterable[object],
        policy: ReplayPolicy,
    ) -> None:
        self.before = body_scope(before)
        self.policy = policy
        elements = list(paragraph_elements)
        expected_count = len(self.before[DOCUMENT_BODY_STORY])
        if len(elements) != expected_count:
            raise LedgerError(
                "W1 OOXML paragraph 對位失敗："
                f"Document 取得 {len(elements)} 段，快照取得 {expected_count} 段。"
            )
        # lxml/python-docx 可能為同一 XML node 建立新的 Python proxy，不能用 id()
        # 當作段落身分。每次 mutation 以現場 tree path 找目前序位，再由此陣列映回
        # before snapshot 的原始段落序位；空段刪除會同步 pop。
        self._active_original_indices = list(range(expected_count))
        self._events: list[LedgerEvent] = []
        self._removed: set[int] = set()

    @property
    def events(self) -> tuple[LedgerEvent, ...]:
        return tuple(self._events)

    def _index_for(self, paragraph: object) -> tuple[int, int]:
        element = getattr(paragraph, "_element", paragraph)
        get_tree = getattr(element, "getroottree", None)
        tag = getattr(element, "tag", None)
        if get_tree is None or tag is None:
            raise LedgerError("W1 mutation 的段落不在 before OOXML snapshot，拒絕放行。")
        tree = get_tree()
        target_path = tree.getpath(element)
        current_index = next(
            (
                index for index, candidate in enumerate(tree.getroot().iter(tag))
                if tree.getpath(candidate) == target_path
            ),
            None,
        )
        if current_index is None or current_index >= len(self._active_original_indices):
            raise LedgerError("W1 mutation 的段落無法對位到 before OOXML snapshot，拒絕放行。")
        return current_index, self._active_original_indices[current_index]

    def record_layout_rewrite(self, paragraph: object, replacement: str, kind: str) -> None:
        """在整段 rewrite 前記錄唯一允許的細粒度 whitespace／colon event。"""

        _current_index, index = self._index_for(paragraph)
        if index in self._removed:
            raise LedgerError("已刪除段落不可再寫入 W1 ledger。")
        original = str(getattr(paragraph, "text"))
        if _layout_skeleton(original) != _layout_skeleton(replacement):
            raise LedgerError(
                f"{kind} 第 {index + 1} 段含非白名單字元差異，拒絕以整段重寫放行。"
            )
        self._events.append(LedgerEvent(kind, index, original, replacement))

    def record_empty_paragraph_removal(self, paragraph: object) -> None:
        """在實際刪除前只允許刪掉 replay 後仍為空的 body 段落。"""

        current_index, index = self._index_for(paragraph)
        original = str(getattr(
            paragraph, "text", self.before[DOCUMENT_BODY_STORY][index]
        ))
        if replay_text(wtext_equivalent(original), self.policy) != "":
            raise LedgerError(f"第 {index + 1} 段不是空白段落，拒絕刪除。")
        self._events.append(LedgerEvent("empty-paragraph-removal", index, original, ""))
        self._removed.add(index)
        self._active_original_indices.pop(current_index)

    def expected_snapshot(self) -> Snapshot:
        """把 W0 純重放結果加上實際 ledger event，仍保留段落邊界。"""

        return apply_ledger_events(
            replay_snapshot(self.before, self.policy), self._events, self.policy
        )

    def verify(self, after: Mapping[str, list[str]]) -> BodyAssertionResult:
        """以落盤後 OOXML 的 body snapshot 驗證 W1 expected。"""

        actual = body_scope(after)
        expected = self.expected_snapshot()
        return BodyAssertionResult(
            before=self.before,
            expected=expected,
            actual=actual,
            events=self.events,
            differences=compare_snapshots(expected, actual),
        )
