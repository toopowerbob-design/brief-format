#!/usr/bin/env python3
"""黃金套版 doctor（D1 MVP：extract + build + doctor 的 doctor 起步）。

用法：
    python3 doctor_brief.py <docx>

本波只檢查主文件正文（word/document.xml）。診斷分兩級：
  * ERROR：B2 紅線；只要有一項即以 exit 2 結束。
  * INFO：A3/B4/B5 提示；沒有 ERROR 時以 exit 0 結束。

頁數與第五層段落行數均為啟發式估算：每頁 25 行、每行約 32 字；
它們不取代 Word 實際分頁或人工排版確認。
"""

from __future__ import annotations

import argparse
import math
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

import mirror_map as mm
import format_brief as fb


CHARS_PER_LINE = 32
LINES_PER_PAGE = 25

BRIEF_NAME_STEMS = tuple(fb.BRIEF_NAME_STEMS)
BRIEF_NAME_RE = fb.BRIEF_NAME_RE

# build_brief 的無編號章節標題詞庫。只有詞庫命中且無編號前綴，才是 B2 白名單。
SECTION_TITLES = frozenset({
    "訴之聲明", "事實及理由", "事實與理由", "聲明", "理由", "附表",
    "犯罪事實及證據", "犯罪事實", "訴訟標的", "爭點整理", "不爭執事項",
    "爭執事項", "聲請調查證據", "程序事項", "實體事項", "結論", "陳述意見",
    "答辯聲明", "上訴聲明", "反訴聲明", "抗告意旨", "答辯理由", "上訴理由",
    "聲請理由", "抗告理由", "補充理由", "辯護意旨", "辯護要旨", "辯論意旨",
})

NUMBER_PREFIX_RE = re.compile(
    "|".join(f"(?:{pat.pattern})" for pat, _left, _hang, _tpos in fb.HEADING_LEVELS.values())
)
L5_PREFIX_RE = fb.HEADING_LEVELS["L5_paren"][0]
CONCLUSION_SIGNAL_RE = re.compile(
    r"(?:綜上|綜合上述|為此|爰此|是以|敬請|請鈞院|駁回|准許|判決|裁定|"
    r"無理由|有理由|應予|應認)"
)
DATE_LINE_RE = re.compile(r"^中華民國.*年.*月.*日$")


@dataclass(frozen=True)
class Diagnostic:
    """單一 doctor 診斷。paragraph 為主文件正文的 1 起算段落序號。"""

    level: str
    code: str
    message: str
    paragraph: int | None = None

    def render(self) -> str:
        where = f"第 {self.paragraph} 段：" if self.paragraph is not None else ""
        return f"{self.level} {self.code} {where}{self.message}"


def _compact(text: str) -> str:
    """移除一般與全形空白，供標題／日期／字數判定使用。"""
    return re.sub(r"[\s\u3000]+", "", text)


def _short(text: str, limit: int = 36) -> str:
    text = _compact(text)
    return text if len(text) <= limit else text[:limit] + "…"


def _active(property_element) -> bool:
    """Word 開關元素是否代表啟用；w:val=none/0/false/off 是明確關閉。"""
    value = property_element.get(qn("w:val"))
    return value is None or value.lower() not in {"none", "0", "false", "off"}


def _style_value(style, attribute: str):
    """沿 style basedOn 鏈找第一個明確字元格式值。"""
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        value = getattr(style.font, attribute)
        if value is not None:
            return bool(value)
        style = style.base_style
    return None


def _paragraph_run_property(paragraph: Paragraph, tag: str):
    """讀取 w:pPr/w:rPr 的預設字元格式（少見但合法）。"""
    ppr = paragraph._p.pPr
    # 注意：本機 python-docx 的 CT_PPr 沒有 .rPr 屬性（真實 docx 會 crash），必須走 find。
    rpr = ppr.find(qn("w:rPr")) if ppr is not None else None
    element = rpr.find(qn(tag)) if rpr is not None else None
    return _active(element) if element is not None else None


def _effective_bool(run, paragraph: Paragraph, attribute: str, tag: str) -> bool:
    """取 run、段落預設與 style 鏈的有效布林格式，供「整段粗體」判定。"""
    value = getattr(run.font, attribute)
    if value is not None:
        return bool(value)
    value = _paragraph_run_property(paragraph, tag)
    if value is not None:
        return value
    for style in (run.style, paragraph.style):
        value = _style_value(style, attribute)
        if value is not None:
            return value
    return False


def _has_active(paragraph: Paragraph, tag: str) -> bool:
    return any(_active(element) for element in paragraph._p.iter(qn(tag)))


def _run_has_active(run, tag: str) -> bool:
    return any(_active(element) for element in run._r.iter(qn(tag)))


def _all_text_runs_bold(paragraph: Paragraph) -> bool:
    """僅文字 run 全部為粗體才是「整段粗體」；局部強調不在本條範圍。"""
    text_runs = [run for run in paragraph.runs if _compact(run.text)]
    return bool(text_runs) and all(
        _effective_bool(run, paragraph, "bold", "w:b") for run in text_runs
    )


def _is_brief_name(text: str) -> bool:
    return len(text) <= 20 and bool(BRIEF_NAME_RE.search(text))


def _is_date_line(text: str) -> bool:
    return len(text) <= 20 and bool(DATE_LINE_RE.fullmatch(text))


def _is_unnumbered_section(text: str) -> bool:
    return not NUMBER_PREFIX_RE.match(text) and text in SECTION_TITLES


def _is_conclusion_numbered_heading(text: str) -> bool:
    """B2 特許：15–35 字、帶編號且有明確結論語訊的完整標題句。"""
    return (
        bool(NUMBER_PREFIX_RE.match(text))
        and 15 <= len(text) <= 35
        and bool(CONCLUSION_SIGNAL_RE.search(text))
    )


def _is_bold_whitelisted(text: str) -> bool:
    return (
        _is_brief_name(text)
        or _is_date_line(text)
        or _is_unnumbered_section(text)
        or _is_conclusion_numbered_heading(text)
    )


def _estimate_lines(text: str) -> int:
    """逐行換行後累加，每一段至少 1 行；空段不納入總頁數。"""
    visual_lines = text.splitlines() or [text]
    return sum(max(1, math.ceil(len(_compact(line)) / CHARS_PER_LINE)) for line in visual_lines)


def _is_level_five(paragraph: Paragraph, text: str) -> bool:
    if L5_PREFIX_RE.match(text):
        return True
    ppr = paragraph._p.pPr
    numpr = ppr.numPr if ppr is not None else None
    ilvl = numpr.ilvl if numpr is not None else None
    return ilvl is not None and ilvl.val == 4


def _body_paragraphs(document: Document) -> Iterable[Paragraph]:
    """取得主文件 body 內所有段落（含表格／文字框內的 w:p），不檢查頁首頁尾。"""
    for element in document.element.body.iter(qn("w:p")):
        yield Paragraph(element, document)


def doctor_document(path: str | Path) -> list[Diagnostic]:
    """檢查單一 DOCX，回傳 ERROR 後接 INFO 的穩定順序診斷清單。"""
    document = Document(str(path))
    errors: list[Diagnostic] = []
    infos: list[Diagnostic] = []
    total_lines = 0

    for index, paragraph in enumerate(_body_paragraphs(document), start=1):
        text = _compact(paragraph.text)
        if text:
            total_lines += _estimate_lines(paragraph.text)

        # B2-01：只有「整段」粗體才進白名單審核；局部粗體不由本條處理。
        if text and _all_text_runs_bold(paragraph) and not _is_bold_whitelisted(text):
            errors.append(Diagnostic(
                "ERROR", "B2-01",
                f"白名單外的整段粗體「{_short(text)}」",
                index,
            ))

        # B2-02/B2-03：掃描各段落的所有 w:u / w:i（含段落預設 rPr）。
        has_underline = _has_active(paragraph, "w:u")
        has_italic = _has_active(paragraph, "w:i")
        if has_underline:
            errors.append(Diagnostic(
                "ERROR", "B2-02", "偵測到底線格式（w:u）", index
            ))
        if has_italic:
            errors.append(Diagnostic(
                "ERROR", "B2-03", "偵測到斜體格式（w:i）", index
            ))

        # B2-04：只有同一個 run 的粗體與底線／斜體才算疊加，避免跨 run 誤判。
        for run in paragraph.runs:
            if not _effective_bool(run, paragraph, "bold", "w:b"):
                continue
            if _run_has_active(run, "w:u"):
                errors.append(Diagnostic(
                    "ERROR", "B2-04", "粗體與底線疊加（同一 run）", index
                ))
            if _run_has_active(run, "w:i"):
                errors.append(Diagnostic(
                    "ERROR", "B2-04", "粗體與斜體疊加（同一 run）", index
                ))

        # B4：靜態（1）與 LiveList ilvl=4 均視為第五層。
        if text and _is_level_five(paragraph, text):
            line_count = _estimate_lines(paragraph.text)
            if line_count > 4:
                infos.append(Diagnostic(
                    "INFO", "B4",
                    f"第五層段落估約 {line_count} 行（每行約 {CHARS_PER_LINE} 字）；"
                    "以 3-4 行為度，長論述上移層級或拆點。",
                    index,
                ))

    # A3：每行約 32 字、每頁 25 行的可重現估算，不宣稱 Word 的實際頁數。
    estimated_pages = math.ceil(total_lines / LINES_PER_PAGE) if total_lines else 0
    infos.insert(0, Diagnostic(
        "INFO", "A3",
        f"估算頁數約 {estimated_pages} 頁（估算值：每頁 {LINES_PER_PAGE} 行、"
        f"每行約 {CHARS_PER_LINE} 字）。",
    ))

    # B5：31 頁以上帶出較強的 114 年修正提示；仍保留「建議附目錄」的可行動建議。
    if estimated_pages > 30:
        infos.append(Diagnostic(
            "INFO", "B5",
            "估逾 30 頁：建議附目錄；民訴規則 114 年修正明文應附目錄。",
        ))
    elif estimated_pages > 10:
        infos.append(Diagnostic("INFO", "B5", "估逾 10 頁：建議附目錄。"))

    return errors + infos


def mirror_conflict_diagnostics(path: str | Path) -> list[Diagnostic]:
    """掃描雲端同步常見的「(1)／的副本」DOCX；僅告警，不代替人工裁決。"""
    docx = Path(path)
    try:
        copies = mm.conflict_copies(docx)
    except Exception as exc:
        # doctor 是 read-only 檢查器：map 壞掉時報警但不靜默，也不妨礙既有 B2 診斷輸出。
        return [Diagnostic("WARNING", "MIRROR-00", f"無法掃描鏡像衝突副本：{exc}")]
    return [
        Diagnostic(
            "WARNING", "MIRROR-01",
            f"偵測到晚於 map.last_build 的雲端同步衝突副本「{copy.name}」；"
            "請先確認 Word 改動是否落在該副本，勿直接 build 覆蓋正本。",
        )
        for copy in copies
    ]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="書狀版面檢查")
    parser.add_argument("docx", type=Path, help="待檢查的 .docx 檔")
    args = parser.parse_args(argv)

    if args.docx.suffix.lower() != ".docx":
        print("ERROR INPUT 僅接受 .docx 檔案", file=sys.stderr)
        return 2
    if not args.docx.is_file():
        print(f"ERROR INPUT 找不到檔案：{args.docx}", file=sys.stderr)
        return 2

    try:
        diagnostics = doctor_document(args.docx)
        diagnostics += mirror_conflict_diagnostics(args.docx)
    except Exception as exc:  # 無法讀取 DOCX 時 fail-loud，避免把未檢查誤稱通過。
        print(f"ERROR INPUT 無法讀取 DOCX：{exc}", file=sys.stderr)
        return 2

    for diagnostic in diagnostics:
        print(diagnostic.render())
    return 2 if any(item.level == "ERROR" for item in diagnostics) else 0


if __name__ == "__main__":
    raise SystemExit(main())
