"""把事務所設定寫進文件：替換〔firm_name〕等標記、清除舊的文件屬性。"""

from __future__ import annotations

import sys

from docx import Document
from lxml import etree

from brief_format import office_profile
from brief_format.engine_path import char_assert


def _iter_all_paragraphs(doc):
    """涵蓋內文、表格儲存格、各節頁首／頁尾（含首頁／偶數頁）的全部段落。"""
    for para in doc.paragraphs:
        yield para
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    yield para
    for section in doc.sections:
        for part in (
            section.header, section.first_page_header, section.even_page_header,
            section.footer, section.first_page_footer, section.even_page_footer,
        ):
            # 沿用前一節（沒有自己定義）的頁首頁尾不得存取 .paragraphs：python-docx 會因此
            # 替該節新建空白頁首頁尾 part，改變產物並讓注入後重驗誤判。
            if part is None or part.is_linked_to_previous:
                continue
            for para in part.paragraphs:
                yield para
            for table in part.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            yield para


_W_T = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"
_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
# 整段改寫只准許純文字結構（只准許清單，不用列舉禁止項：清單外的結構一律拒絕）。
_REWRITE_PARAGRAPH_CHILDREN = {_W_NS + name for name in ("pPr", "r", "proofErr", "bookmarkStart", "bookmarkEnd")}
_REWRITE_RUN_CHILDREN = {_W_NS + name for name in ("rPr", "t", "lastRenderedPageBreak")}


def _plain_text_paragraph(para) -> bool:
    for child in para._p:
        if not isinstance(child.tag, str) or child.tag not in _REWRITE_PARAGRAPH_CHILDREN:
            return False
        if child.tag == _W_NS + "r":
            if any(not isinstance(node.tag, str) or node.tag not in _REWRITE_RUN_CHILDREN for node in child):
                return False
    return True


def _stamp_paragraph(para, profile):
    """替換單段 token，回傳替換 token 數。

    先逐一替換 token 所在的 w:t 文字，不動其他 run（頁碼欄位、分頁符號、超連結都保留）。
    token 被拆在多個 w:t 時才需要整段改寫；同段只要有純文字以外的結構（只准許清單判斷），
    整段改寫會把它們刪掉，一律拒絕。設定檔沒提供值的 token 由
    ``_stamp_office`` 事先整份掃描並報錯。
    """
    original = para.text
    if office_profile.apply_office_tokens(original, profile) == original:
        return 0
    delta = sum(1 for _ in office_profile._TOKEN_RE.finditer(original))
    for node in para._p.iter(_W_T):
        if node.text:
            node.text = office_profile.apply_office_tokens(node.text, profile)
    remaining = para.text
    if office_profile.apply_office_tokens(remaining, profile) == remaining:
        return delta
    if not _plain_text_paragraph(para):
        raise office_profile.OfficeProfileError(
            "token 被拆在多段文字中，且同段含純文字以外的結構（欄位、分頁、超連結、符號等），"
            "整段改寫會刪掉它們；請在 Word 中把該 token 重新輸入成連續文字。")
    new = office_profile.apply_office_tokens(remaining, profile)
    if para.runs:
        para.runs[0].text = new
        for run in para.runs[1:]:
            run.text = ""
    else:
        para.add_run(new)
    return delta


def _scrub_metadata(doc, profile: dict) -> None:
    """清空輸入檔帶來的舊 core／app 中繼資料，只留本事務所署名。

    core：title、subject、keywords、category、identifier、language、content_status、
    version 等全部清空，last_printed 移除；author＝lawyer_name、last_modified_by＝firm_name、
    comments 寫事務所註記。app.xml：Manager 清空、Company＝firm_name。
    """
    core = doc.core_properties
    for name in ("title", "subject", "keywords", "category", "identifier",
                 "language", "content_status", "version"):
        setattr(core, name, "")
    # python-docx 不允許把 last_printed 設為 None，直接移除 XML 節點。
    for elem in core._element.findall(
            "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}lastPrinted"):
        core._element.remove(elem)
    core.author = profile["lawyer_name"]
    core.last_modified_by = profile["firm_name"]
    core.comments = f"office_profile: {profile['firm_name']}"

    for part in doc.part.package.iter_parts():
        if str(part.partname) != "/docProps/app.xml":
            continue
        root = etree.fromstring(part.blob)
        ns = root.nsmap.get(None)
        for tag, value in (("Manager", ""), ("Company", profile["firm_name"])):
            qname = f"{{{ns}}}{tag}" if ns else tag
            elem = root.find(qname)
            if elem is None:
                elem = etree.SubElement(root, qname)
            elem.text = value
        # 舊範本名、超連結基底與各部分標題（TitlesOfParts／HeadingPairs 須成對）也可能帶入
        # 前一事務所或案件名稱，一律移除。
        for tag in ("Template", "HyperlinkBase", "TitlesOfParts", "HeadingPairs"):
            qname = f"{{{ns}}}{tag}" if ns else tag
            for elem in root.findall(qname):
                root.remove(elem)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    for part in doc.part.package.iter_parts():
        if str(part.partname) != "/docProps/custom.xml":
            continue
        # 自訂屬性（例如前案當事人、案號）全部清除，保留空的合法 part。
        root = etree.fromstring(part.blob)
        for child in list(root):
            root.remove(child)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _warn_comments(doc) -> None:
    """文件含批註（word/comments.xml）時於 stderr 警告；只提醒，不刪批註。"""
    for part in doc.part.package.iter_parts():
        if str(part.partname) == "/word/comments.xml":
            print("WARNING: 文件含批註（word/comments.xml）；批註內可能含審閱者姓名或內部意見，"
                  "對外送出前請確認是否需要保留。", file=sys.stderr)
            return


def stamp_office(path: str, profile: dict) -> int:
    """token 注入（內文／表格／頁首頁尾）＋docProps 署名；回傳替換的 token 數。"""
    doc = Document(path)
    # 先整份掃描：設定檔沒提供值的 token（例如選填的 email 未填）一律報錯，不可原樣留在正式產物。
    unresolved = []
    for para in _iter_all_paragraphs(doc):
        for field in office_profile.find_unresolved_tokens(para.text, profile):
            if field not in unresolved:
                unresolved.append(field)
    if unresolved:
        raise office_profile.OfficeProfileError(
            "文件含設定檔未提供值的 token：" + "、".join(f"〔{f}〕" for f in unresolved)
            + "；請在 --config 補上對應欄位，或從文件移除該 token。")
    before = char_assert.snapshot_docx(path)
    replaced = 0
    for para in _iter_all_paragraphs(doc):
        replaced += _stamp_paragraph(para, profile)
    _scrub_metadata(doc, profile)
    _warn_comments(doc)
    doc.save(path)
    _verify_stamp(before, char_assert.snapshot_docx(path), profile)
    return replaced


def _verify_stamp(before, after, profile: dict) -> None:
    """注入後重驗：注入只能把 token 換成設定值，其餘可見文字一字不變。

    例如含超連結的段落：python-docx 的 para.text 含超連結文字、runs 不含，整段改寫第一個
    run 會讓超連結文字重複；這種情形必須擋下，不得把改壞的檔案交出去。
    """
    canonical = char_assert.canonicalize_paragraph
    expected = {
        story: [canonical(office_profile.apply_office_tokens(text, profile)) for text in paragraphs]
        for story, paragraphs in before.items()
    }
    actual = {story: [canonical(text) for text in paragraphs] for story, paragraphs in after.items()}
    differences = char_assert.compare_snapshots(expected, actual)
    if differences:
        first = differences[0]
        raise office_profile.OfficeProfileError(
            f"注入後重驗失敗：除 token 外另有 {len(differences)} 處可見文字改變"
            f"（{first.story} 第 {(first.paragraph_index or 0) + 1} 段）；"
            "可能是 token 位在巢狀表格、文字方塊或註腳等本工具不注入的位置，或段落結構特殊；"
            "請改在 Word 中手動填入事務所資訊。")


def scrub_anonymous(path: str) -> None:
    """未提供事務所設定時：清空作者等文件屬性，不留工具或前案痕跡。"""
    doc = Document(path)
    _scrub_metadata(doc, {"lawyer_name": "", "firm_name": ""})
    doc.core_properties.comments = ""
    doc.save(path)
