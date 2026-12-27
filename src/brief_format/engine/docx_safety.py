"""DOCX 進場安全閘門與追蹤修訂淨化。

``python-docx`` 不會把修訂追蹤容器中的所有可見文字交給
``Paragraph.text``。因此所有會讀取或改寫 DOCX 的通道都必須先在
OOXML/ZIP 層處理修訂，絕不能把來源檔交給物件模型後才判斷。

本模組的接受動作一律產生同目錄、不可覆寫的副本；來源檔只讀，永不
寫回。修訂摘要也是接受動作的一部分，不能由呼叫端省略。
"""

from __future__ import annotations

import hashlib
import os
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, TextIO

from lxml import etree


WNS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 文字／移動修訂的最終內容語意：ins、moveTo 保留；del、moveFrom 移除。
CONTENT_REVISION_TYPES = {
    "ins": "插入",
    "del": "刪除",
    "moveFrom": "移動（移出）",
    "moveTo": "移動（移入）",
}

# Word 對格式修訂使用多種 *PrChange 容器；接受目前版本時只須移除其中
# 保存「舊格式」的容器，外層的目前格式仍完整保留。tblGridChange 和
# numberingChange 雖然不是 *PrChange，語意相同。
PROPERTY_CHANGE_TYPES = {
    "tblGridChange",
    "numberingChange",
}

# 表格列／儲存格與 custom XML range 的修訂標記通常是純 marker。接受目前
# 版本時移除 marker 而保留所在結構；它們不能交給 python-docx 靜默重存。
RANGE_MARKER_TYPES = {
    "cellIns",
    "cellDel",
    "cellMerge",
    "customXmlInsRangeStart",
    "customXmlInsRangeEnd",
    "customXmlDelRangeStart",
    "customXmlDelRangeEnd",
    "customXmlMoveFromRangeStart",
    "customXmlMoveFromRangeEnd",
    "customXmlMoveToRangeStart",
    "customXmlMoveToRangeEnd",
    "moveFromRangeStart",
    "moveFromRangeEnd",
    "moveToRangeStart",
    "moveToRangeEnd",
}

_TEXT_TAGS = {WNS + "t", WNS + "delText"}

_PARTY_LABEL_RE = __import__("re").compile(
    r"(?:原告|被告|聲請人|相對人|上訴人|被上訴人|抗告人|被抗告人|"
    r"再審原告|再審被告|告訴人|被告人|自訴人|被告知人|參加人|法定代理人)\s*[：:]"
)
_MONEY_RE = __import__("re").compile(
    r"\d[\d,]*(?:\.\d+)?\s*(?:元|萬(?:元)?|千(?:元)?|億(?:元)?)"
)
_DATE_RE = __import__("re").compile(
    r"(?:中華民國|民國)\s*[〇零一二三四五六七八九十百千\d]+年\s*"
    r"[〇零一二三四五六七八九十\d]+月\s*[〇零一二三四五六七八九十\d]+日|"
    r"\d{3,4}年\s*\d{1,2}月\s*\d{1,2}日|\d{4}[./-]\d{1,2}[./-]\d{1,2}"
)
_CASE_NUMBER_RE = __import__("re").compile(r"\d{2,3}年度.{0,16}?字第\d+號")
_STATUTE_RE = __import__("re").compile(r"(?:[\u4e00-\u9fff]{1,14}法)?第\s*\d+(?:-\d+)?\s*條(?:之\d+)?")


class DocxSafetyError(RuntimeError):
    """DOCX 結構無法安全通過共用進場閘門。"""


class TrackedChangesError(DocxSafetyError):
    """來源仍含 Word 修訂追蹤，尚未建立可安全使用的副本。"""


@dataclass(frozen=True)
class RevisionRecord:
    """一筆可供律師覆核的 OOXML 修訂紀錄。"""

    revision_type: str
    author: str
    timestamp: str
    part_name: str
    paragraph_index: int | None
    text: str
    paragraph_text: str
    critical_fields: tuple[str, ...]


@dataclass(frozen=True)
class RevisionAcceptanceResult:
    """接受修訂副本及其強制摘要報告。"""

    source_path: Path
    clean_copy_path: Path
    summary_report_path: Path
    source_sha256: str
    records: tuple[RevisionRecord, ...]

    @property
    def revision_count(self) -> int:
        return len(self.records)

    @property
    def critical_fields(self) -> tuple[str, ...]:
        seen: list[str] = []
        for record in self.records:
            for field in record.critical_fields:
                if field not in seen:
                    seen.append(field)
        return tuple(seen)


def _local_name(node: etree._Element) -> str:
    tag = node.tag
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _revision_type(node: etree._Element) -> str | None:
    """回傳 OOXML 標記的法律可讀類型；未知標記不應被靜默當成修訂。"""
    if not isinstance(node.tag, str) or not node.tag.startswith(WNS):
        return None
    local = _local_name(node)
    if local in CONTENT_REVISION_TYPES:
        return CONTENT_REVISION_TYPES[local]
    if local.endswith("PrChange") or local in PROPERTY_CHANGE_TYPES:
        return "格式"
    if local in RANGE_MARKER_TYPES:
        return "格式"
    return None


def _tracked_nodes(root: etree._Element) -> list[etree._Element]:
    return [node for node in root.iter() if _revision_type(node) is not None]


def _read_xml_parts(source: Path) -> list[tuple[zipfile.ZipInfo, bytes]]:
    """讀取封包；一律由呼叫端決定是否寫出副本，絕不寫回 ``source``。"""
    try:
        with zipfile.ZipFile(source) as package:
            return [(item, package.read(item.filename)) for item in package.infolist()]
    except zipfile.BadZipFile as exc:
        raise DocxSafetyError(f"不是可讀取的 DOCX/ZIP：{source}") from exc


def _parse_part(part_name: str, payload: bytes) -> etree._Element:
    try:
        return etree.fromstring(payload)
    except etree.XMLSyntaxError as exc:
        raise DocxSafetyError(f"DOCX XML 損毀，無法安全讀取 {part_name}") from exc


def tracked_change_parts(path: str | Path) -> list[str]:
    """列出含文字、移動或格式修訂標記的 Word XML parts。"""
    source = Path(path)
    parts: list[str] = []
    for item, payload in _read_xml_parts(source):
        part_name = item.filename
        if not (part_name.startswith("word/") and part_name.endswith(".xml")):
            continue
        root = _parse_part(part_name, payload)
        if _tracked_nodes(root):
            parts.append(part_name)
    return parts


def assert_no_tracked_changes(path: str | Path, *, action: str) -> None:
    """供不支援副本轉交的舊 mutator 使用的嚴格閘門。

    format/extract 正式入口改用 :func:`accept_all_revisions`；本函式仍保留給
    會原地寫入來源的 bookmark 或其他舊 API，避免它們意外吃掉修訂文字。
    """
    parts = tracked_change_parts(path)
    if parts:
        joined = ", ".join(parts)
        raise TrackedChangesError(
            "偵測到追蹤修訂（文字／移動／格式）；"
            f"{action} 會原地改寫來源，不能安全進行。"
            f"涉及：{joined}"
        )


def _text_of(node: etree._Element) -> str:
    return "".join((child.text or "") for child in node.iter() if child.tag in _TEXT_TAGS)


def _containing_paragraph(node: etree._Element) -> etree._Element | None:
    if node.tag == WNS + "p":
        return node
    for ancestor in node.iterancestors():
        if ancestor.tag == WNS + "p":
            return ancestor
    return None


def _paragraph_position(paragraph: etree._Element | None) -> int | None:
    """以 OOXML 文序取段號，不能用 lxml Python proxy 的 ``id()``。

    lxml 可能為同一底層節點建立不同 Python proxy；以 ``id(element)`` 當 key
    會令同一段落在摘要中偶發變成「非段落位置」。XPath 的 preceding 軸直接依
    XML 文序計算，對本文、表格與各個 story 均穩定。
    """
    if paragraph is None:
        return None
    return len(paragraph.xpath("preceding::w:p", namespaces={"w": WNS[1:-1]})) + 1


def _critical_fields(text: str, paragraph_text: str) -> tuple[str, ...]:
    source = f"{text}\n{paragraph_text}"
    fields: list[str] = []
    for label, pattern in (
        ("姓名欄位", _PARTY_LABEL_RE),
        ("金額", _MONEY_RE),
        ("日期", _DATE_RE),
        ("案號", _CASE_NUMBER_RE),
        ("法條號碼", _STATUTE_RE),
    ):
        if pattern.search(source):
            fields.append(label)
    return tuple(fields)


def _structural_role(node: etree._Element) -> str | None:
    """辨識會改變結構的修訂標記；其接受語意不是「移除標記即可」。

    - ``row-delete``：``w:trPr/w:del``，接受＝刪除整個 w:tr。
    - ``paragraph-mark-delete``：``w:pPr/w:rPr/w:del``，接受＝本段與下一段合併。
    - ``cell-delete``：``w:tcPr/w:cellDel``，接受需重排表格格線，本工具 fail-closed。
    """
    parent = node.getparent()
    if parent is None:
        return None
    local = _local_name(node)
    if local == "del" and parent.tag == WNS + "trPr":
        return "row-delete"
    if local == "del" and parent.tag == WNS + "rPr":
        grandparent = parent.getparent()
        if grandparent is not None and grandparent.tag == WNS + "pPr":
            return "paragraph-mark-delete"
    if local == "cellDel":
        return "cell-delete"
    return None


def _ancestor(node: etree._Element, tag: str) -> etree._Element | None:
    for ancestor in node.iterancestors():
        if ancestor.tag == tag:
            return ancestor
    return None


def _record_revisions(root: etree._Element, part_name: str) -> list[RevisionRecord]:
    records: list[RevisionRecord] = []
    for node in _tracked_nodes(root):
        revision_type = _revision_type(node)
        assert revision_type is not None
        paragraph = _containing_paragraph(node)
        paragraph_text = _text_of(paragraph) if paragraph is not None else ""
        text = _text_of(node)
        role = _structural_role(node)
        if role == "row-delete":
            row = _ancestor(node, WNS + "tr")
            row_text = _text_of(row) if row is not None else ""
            revision_type = "刪除（整列）"
            text = row_text or "（空白列）"
        elif role == "paragraph-mark-delete":
            revision_type = "刪除（段落標記，與下一段合併）"
            text = paragraph_text or "（空白段落）"
        if revision_type == "格式" and not text:
            text = paragraph_text or "（無直接文字內容）"
        records.append(RevisionRecord(
            revision_type=revision_type,
            author=node.get(WNS + "author") or "未記載",
            timestamp=node.get(WNS + "date") or "未記載",
            part_name=part_name,
            paragraph_index=_paragraph_position(paragraph),
            text=text or "（無文字內容）",
            paragraph_text=paragraph_text or "（無段落文字）",
            critical_fields=_critical_fields(text, paragraph_text),
        ))
    return records


def _unwrap(node: etree._Element) -> None:
    parent = node.getparent()
    if parent is None:
        return
    index = parent.index(node)
    for child in list(node):
        node.remove(child)
        parent.insert(index, child)
        index += 1
    parent.remove(node)


def _accept_revisions_in_root(root: etree._Element) -> None:
    """只以 XML 操作接受目前版本；處理順序由內而外保留巢狀語意。"""
    # 先移除整列刪除的列：Word 刪列時列內段落標記通常也標刪除，若先處理段落合併，
    # 儲存格最後一段後面沒有下一段，會被誤判為無法接受。
    for node in _tracked_nodes(root):
        if _structural_role(node) == "row-delete":
            row = _ancestor(node, WNS + "tr")
            if row is None or row.getparent() is None:
                raise DocxSafetyError("整列刪除修訂找不到所屬表格列，拒絕猜測。")
            table = row.getparent()
            table.remove(row)
            # 最後一列也被刪時連表格一起移除：沒有任何 w:tr 的表格 Word 視為損毀。
            if table.tag == WNS + "tbl" and table.find(WNS + "tr") is None and table.getparent() is not None:
                table.getparent().remove(table)
    for node in reversed(_tracked_nodes(root)):
        parent = node.getparent()
        if parent is None:
            continue
        local = _local_name(node)
        role = _structural_role(node)
        if role == "cell-delete":
            raise DocxSafetyError(
                "偵測到儲存格刪除修訂（w:cellDel）；接受它需重排表格格線，"
                "本工具無法安全產生已接受副本，請先在 Word 中接受或拒絕該修訂。"
            )
        if role == "row-delete":
            row = _ancestor(node, WNS + "tr")
            if row is None or row.getparent() is None:
                raise DocxSafetyError("整列刪除修訂找不到所屬表格列，拒絕猜測。")
            row.getparent().remove(row)
            continue
        if role == "paragraph-mark-delete":
            paragraph = _ancestor(node, WNS + "p")
            parent.remove(node)
            _merge_into_next_paragraph(paragraph)
            continue
        if local in {"del", "moveFrom"}:
            parent.remove(node)
        elif local in {"ins", "moveTo"}:
            _unwrap(node)
        else:
            # *PrChange / tblGridChange 的內容是舊格式；range marker 沒有可見
            # 文字。兩者移除 marker 後均保留文件的目前（接受後）格式／結構。
            parent.remove(node)


def _merge_into_next_paragraph(paragraph: etree._Element | None) -> None:
    """接受段落標記刪除：本段內容併入下一段開頭，沿用下一段的段落標記（段落格式）。

    與 Word 一致：段落格式存於段落標記，刪除本段標記後，本段文字成為下一段的一部分。
    下一個兄弟節點不是段落（表格、儲存格結尾、本文結尾）時 Word 無法合併，保留本段。
    """
    if paragraph is None or paragraph.getparent() is None:
        raise DocxSafetyError("段落標記刪除修訂找不到所屬段落，拒絕猜測。")
    following = paragraph.getnext()
    while following is not None and not isinstance(following.tag, str):
        following = following.getnext()
    if following is None or following.tag != WNS + "p":
        # 後面是表格、儲存格或本文結尾：Word 不會把段落併進表格，該段落標記實際保留；
        # 只移除刪除標記（呼叫端已移除），段落與文字照舊保留。
        return
    content = [child for child in paragraph if child.tag != WNS + "pPr"]
    anchor = following.find(WNS + "pPr")
    index = following.index(anchor) + 1 if anchor is not None else 0
    for child in content:
        following.insert(index, child)
        index += 1
    paragraph.getparent().remove(paragraph)


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _allocate_sidecar_paths(source: Path) -> tuple[Path, Path]:
    """挑選副本與摘要的共同序號，任何既有檔案都不覆蓋。"""
    index = 1
    while True:
        suffix = "" if index == 1 else f"_{index}"
        clean_copy = source.with_name(f"{source.stem}_已接受修訂{suffix}{source.suffix}")
        summary = source.with_name(f"{source.stem}_修訂摘要{suffix}.md")
        if not clean_copy.exists() and not summary.exists():
            return clean_copy, summary
        index += 1


def _markdown_text(text: str) -> str:
    return text.replace("\r", "").replace("\n", "↵").replace("|", "\\|")


def _revision_report(source: Path, source_sha256: str,
                     records: Iterable[RevisionRecord]) -> str:
    record_list = list(records)
    critical: list[str] = []
    for record in record_list:
        for field in record.critical_fields:
            if field not in critical:
                critical.append(field)

    lines = ["# 接受全部修訂摘要報告\n"]
    if critical:
        lines.extend([
            "> [!CAUTION]",
            "> 🚨 **關鍵欄位修訂警示**：本次接受全部修訂命中「{}」。".format("、".join(critical)),
            "> 接受全部修訂是法律文件的實質決定；請律師逐筆覆核下列內容後再使用副本。\n",
        ])
    else:
        lines.extend([
            "> [!WARNING]",
            "> 接受全部修訂是法律文件的實質決定；請律師逐筆覆核下列內容後再使用副本。\n",
        ])
    lines.extend([
        "## 原檔保護",
        f"- 原始檔：`{source}`",
        f"- 原檔 SHA-256（淨化前後已核對一致）：`{source_sha256}`",
        "- 原檔未被修改；下列決定僅寫入新建的已接受修訂副本。\n",
        "## 修訂統計",
        f"- 偵測並接受：{len(record_list)} 筆修訂\n",
        "## 逐筆修訂明細\n",
    ])
    for number, record in enumerate(record_list, start=1):
        location = (f"{record.part_name} 第{record.paragraph_index}段"
                    if record.paragraph_index is not None else f"{record.part_name}（非段落位置）")
        lines.extend([
            f"### {number}. {record.revision_type}",
            f"- 作者：{_markdown_text(record.author)}",
            f"- 時間戳：{_markdown_text(record.timestamp)}",
            f"- 所在段落：{location}",
            f"- 實際文字／作用文字：{_markdown_text(record.text)}",
            f"- 段落上下文：{_markdown_text(record.paragraph_text)}",
            "- 關鍵欄位：{}\n".format("、".join(record.critical_fields) if record.critical_fields else "無"),
        ])
    return "\n".join(lines)


def _atomic_write_text(destination: Path, content: str) -> None:
    temporary = tempfile.NamedTemporaryFile(
        mode="w", encoding="utf-8", dir=destination.parent,
        prefix=f".{destination.name}.", suffix=".tmp", delete=False,
    )
    try:
        with temporary:
            temporary.write(content)
        os.replace(temporary.name, destination)
    except Exception:
        try:
            os.unlink(temporary.name)
        except FileNotFoundError:
            pass
        raise


def _atomic_write_package(destination: Path, entries: list[tuple[zipfile.ZipInfo, bytes]]) -> None:
    temporary = tempfile.NamedTemporaryFile(
        mode="wb", dir=destination.parent, prefix=f".{destination.name}.",
        suffix=".tmp", delete=False,
    )
    temporary.close()
    try:
        with zipfile.ZipFile(temporary.name, "w") as package:
            for item, payload in entries:
                package.writestr(item, payload)
        os.replace(temporary.name, destination)
    except Exception:
        try:
            os.unlink(temporary.name)
        except FileNotFoundError:
            pass
        raise


def accept_all_revisions(path: str | Path) -> RevisionAcceptanceResult | None:
    """偵測到修訂時，以 XML 產生「已接受修訂」副本及強制摘要。

    回傳 ``None`` 代表來源無修訂，因此後續通道可直接讀取原檔。任何有修訂
    的情況都絕不覆蓋原檔、既有副本或既有摘要。
    """
    source = Path(path)
    if not source.is_file():
        raise DocxSafetyError(f"找不到輸入 DOCX：{source}")
    source_sha256 = _sha256(source)
    entries = _read_xml_parts(source)
    records: list[RevisionRecord] = []
    cleaned_entries: list[tuple[zipfile.ZipInfo, bytes]] = []

    for item, payload in entries:
        part_name = item.filename
        if not (part_name.startswith("word/") and part_name.endswith(".xml")):
            cleaned_entries.append((item, payload))
            continue
        root = _parse_part(part_name, payload)
        nodes = _tracked_nodes(root)
        if not nodes:
            cleaned_entries.append((item, payload))
            continue
        records.extend(_record_revisions(root, part_name))
        _accept_revisions_in_root(root)
        cleaned_entries.append((item, etree.tostring(
            root, encoding="UTF-8", xml_declaration=True, standalone=None,
        )))

    if not records:
        return None

    clean_copy, summary_report = _allocate_sidecar_paths(source)
    # 先把兩份新產物以唯一名稱落地；整段流程沒有任何 source 的 write/open-for-write。
    _atomic_write_package(clean_copy, cleaned_entries)
    # 若來源在讀取期間遭其他程序變更，不能把「原檔未動」誤報成我們的結果。
    source_sha256_after = _sha256(source)
    if source_sha256_after != source_sha256:
        raise DocxSafetyError(
            f"來源檔在淨化期間被外部程序變更：{source}；已停止宣告原檔完整性"
        )
    _atomic_write_text(summary_report, _revision_report(source, source_sha256, records))
    return RevisionAcceptanceResult(
        source_path=source,
        clean_copy_path=clean_copy,
        summary_report_path=summary_report,
        source_sha256=source_sha256,
        records=tuple(records),
    )


def revision_notice_lines(result: RevisionAcceptanceResult) -> list[str]:
    """供三個 CLI 共用的必要告知，不把訊息混進抽取輸出的 Markdown。"""
    lines = [
        f"偵測到 {result.revision_count} 筆修訂。",
        f"已接受全部修訂的乾淨副本：{result.clean_copy_path}",
        f"修訂摘要報告：{result.summary_report_path}",
        "原檔未被修改（SHA-256 前後一致）。",
    ]
    if result.critical_fields:
        lines.append("⚠️ 關鍵欄位修訂警示：{}（請律師覆核摘要）".format(
            "、".join(result.critical_fields)))
    return lines


def print_revision_notice(result: RevisionAcceptanceResult, *, stream: TextIO) -> None:
    for line in revision_notice_lines(result):
        print(line, file=stream)
