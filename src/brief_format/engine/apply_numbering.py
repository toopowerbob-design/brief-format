#!/usr/bin/env python3
"""定位：**定稿末端美容**。MD 工作真源仍是死編號（鏡像設計不變）；extract 遇
活編號本會拍回死編號，往返安全。交叉引用（如壹、三、（二）所述）在轉活編號後
若增刪段落會漂移——故只在內容凍結後使用。

用法：
    python3 apply_numbering.py <in.docx> [-o out.docx] [--report r.md] [--allow-renumber]
"""

import argparse
import os
import re
import shutil
import sys
import tempfile
import zipfile

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)
import format_brief as fb  # noqa: E402
import build_brief as bb  # noqa: E402

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import parse_xml
from lxml import etree

import char_assert

NUM_ID = "900"          # 黃金模板首個 num instance（高值避撞既有 numId；island i → numId 900+i）

LEVEL_TO_ILVL = {'L1_major': 0, 'L2_mid': 1, 'L3_sub': 2, 'L4_num': 3, 'L5_paren': 4}

LEVEL_DEFS = [
    ("ideographLegalTraditional", "%1、", 0, 560),
    ("taiwaneseCounting", "%2、", 280, 840),
    ("taiwaneseCounting", "（%3）", 1189, 2029),
    ("decimal", "%4.", 1749, 2169),
    ("decimal", "（%5）", 2149, 2849),
]

W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _w(tag):
    """lxml Clark-notation 標籤名（w 命名空間）。"""
    return f"{{{W_URI}}}{tag}"


def nsid_for(num_id):
    """設計見 docs/DESIGN.md。"""
    return f"{0x10000000 + (int(num_id) & 0xFFFFFFF):08X}"


def _abstract_num_xml(num_id, nsid):
    """單一清單島嶼的 abstractNum 定義：五層 LEVEL_DEFS，不含任何 lvlOverride。"""
    lvls = []
    for i, (fmt, text, num_start, text_left) in enumerate(LEVEL_DEFS):
        hang = text_left - num_start
        lvls.append(
            f'<w:lvl w:ilvl="{i}">'
            f'<w:start w:val="1"/>'
            f'<w:numFmt w:val="{fmt}"/>'
            f'<w:lvlText w:val="{text}"/>'
            f'<w:lvlJc w:val="left"/>'
            f'<w:suff w:val="nothing"/>'
            f'<w:pPr><w:ind w:left="{text_left}" w:hanging="{hang}"/></w:pPr>'
            f'</w:lvl>')
    return (
        f'<w:abstractNum w:abstractNumId="{num_id}">'
        f'<w:nsid w:val="{nsid}"/>'
        f'<w:multiLevelType w:val="multilevel"/>'
        + "".join(lvls) +
        '</w:abstractNum>'
    )


def numbering_xml(num_ids):
    """產 numbering.xml：每個清單島嶼一個專屬 abstractNum（abstractNumId＝
    numId，各自獨立 nsid）＋一個對應 num instance，**不帶任何 lvlOverride**。
"""
    abstracts = "".join(_abstract_num_xml(nid, nsid_for(nid)) for nid in num_ids)
    nums = "".join(
        f'<w:num w:numId="{nid}"><w:abstractNumId w:val="{nid}"/></w:num>'
        for nid in num_ids)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:numbering {W_NS}>'
        + abstracts + nums +
        '</w:numbering>'
    )


# ---------- 台式編號渲染（安全網計數器；範圍 1–99 足敷書狀） ----------

_DIG = "零一二三四五六七八九"
_LEG = "零壹貳參肆伍陸柒捌玖"

_TW_COUNTING_DOMAIN_MAX = 99


class RenumberingMismatchError(RuntimeError):
    """原死編號與 LiveList 重算值不一致；預設不得輸出已改寫內容。"""


class NumberingDomainError(RenumberingMismatchError):
    """設計見 docs/DESIGN.md。"""


class NumberingInjectionCollisionError(RenumberingMismatchError):
    """    收斂依據：現有呼叫端（`apply_numbering()`）只在 `used_num_ids` 非空
    時才呼叫 `_inject_numbering_part`；而 `used_num_ids` 的產生前提是
    `_numbering_plan` 偵測到「未剝除的死編號標題」。既有回歸測試「二次
    套用無害」對已產出的 LiveList docx 再跑一次 apply_numbering 時，
    死編號早已在第一次套用時被剝除，第二次的 `_numbering_plan` 找不到
    任何可綁定標題，`used_num_ids` 恆為空，根本不會呼叫本函式——故本
    例外的 fail-closed 語意目前不影響任何已知呼叫端。若未來真有「對已
    含 LiveList numbering 的檔案疊加套用」的合法用例，屆時應由呼叫端
    明示傳入偏移或另闢放行參數，現階段撞號一律視為輸入異常（例如人工
    手改過 numId，或注入前資料已損毀）。
"""


def _truncate_for_report(text, limit=60):
    """設計見 docs/DESIGN.md。"""
    if len(text) <= limit:
        return text
    return text[:limit] + "…"


def _tw_counting(n, table):
    """1–99：一/十一/二十…（taiwaneseCounting）、壹/拾壹/貳拾…（ideographLegalTraditional）。"""
    if n <= 10:
        return table[n] if n < 10 else ("十" if table is _DIG else "拾")
    tens, ones = divmod(n, 10)
    t = "十" if table is _DIG else "拾"
    return (table[tens] if tens > 1 else "") + t + (table[ones] if ones else "")


def _render_counter_value(ilvl, n):
    fmt = LEVEL_DEFS[ilvl][0]
    if fmt == "decimal":
        return str(n)
    if fmt == "taiwaneseCounting":
        return _tw_counting(n, _DIG)
    return _tw_counting(n, _LEG)  # ideographLegalTraditional


def render_number(ilvl, n):
    """依 numbering.xml 的 lvlText 生成 Word 將顯示的完整可視 label。"""
    fmt = LEVEL_DEFS[ilvl][0]
    if fmt != "decimal" and not (1 <= n <= _TW_COUNTING_DOMAIN_MAX):
        raise NumberingDomainError(
            f"render_number(ilvl={ilvl}, n={n})：非 decimal 層台式數字安全網"
            f"值域為 1–{_TW_COUNTING_DOMAIN_MAX}，n={n} 超出。")

    placeholder = f"%{ilvl + 1}"
    return LEVEL_DEFS[ilvl][1].replace(placeholder, _render_counter_value(ilvl, n))


def _strip_label_from_runs(para, label_len):
    """自段落開頭跨 run 精確剝除字元，並回傳實際被刪的前綴。"""
    remain = label_len
    removed = []
    for run in para.runs:
        if remain <= 0:
            break
        t = run.text or ""
        if len(t) <= remain:
            remain -= len(t)
            removed.append(t)
            run.text = ""
        else:
            removed.append(t[:remain])
            run.text = t[remain:]
            remain = 0
    if remain:
        raise LiveListAssertionError(f"段首剝字長度超出 w:t run 可見文字（尚差 {remain} 字元）。")
    return "".join(removed)


def _label_ind_override(ilvl, generated_label):
    """設計見 docs/DESIGN.md。"""
    if ilvl != 0:
        return None
    width = sum(fb.CHAR_W if ord(ch) > 0xFF else fb.CHAR_W // 2
                for ch in generated_label)
    static_hang = LEVEL_DEFS[0][3] - LEVEL_DEFS[0][2]
    if width == static_hang:
        return None
    left = LEVEL_DEFS[0][2] + width
    return (left, width)


def _bind_numpr(para, ilvl, num_id, ind_override=None):
    pPr = fb._get_pPr(para._element)
    old = pPr.find(qn('w:numPr'))
    if old is not None:
        pPr.remove(old)
    numPr = parse_xml(
        f'<w:numPr {fb.nsdecls("w")}>'
        f'<w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>')
    # numPr 依 CT_PPrBase 序插入（借 _get_or_add 佔位再替換內容較繁，直接依序插）
    anchor = fb._get_or_add(pPr, 'w:numPr', fb._PPR_SEQ)
    pPr.replace(anchor, numPr)
    ind = pPr.find(qn('w:ind'))
    if ind is not None:
        pPr.remove(ind)
    # 複合 L1：以段落級 ind 覆蓋 lvl 靜態值，使折行對齊標籤實寬（見 _label_ind_override）
    if ind_override is not None:
        left, hang = ind_override
        fb._set_indent(para._element, left_val=left, hanging_val=hang)


def _canon_id(val):
    """設計見 docs/DESIGN.md。"""
    if val is None:
        return None
    s = val.strip()
    try:
        return int(s)
    except (TypeError, ValueError):
        return s


def _canon_nsid(val):
    """設計見 docs/DESIGN.md。"""
    if val is None:
        return None
    s = val.strip().upper()
    return s.zfill(8) if s else s


def _detect_legacy_livelist_structure(existing_xml_bytes):
    """    刻意設計成獨立於「是否有 used_num_ids 需要注入」——no-op 重跑
    （used_num_ids 恆空、根本不會呼叫 `_inject_numbering_part`）一樣要
    看得到這個警告，因為使用者關心的是『這份 docx 現在的 numbering.xml
    會不會讓 Word 編號重啟』，跟本次呼叫有沒有新東西要綁完全是兩回事。
"""
    if not existing_xml_bytes:
        return False
    try:
        root = etree.fromstring(existing_xml_bytes)
    except etree.XMLSyntaxError:
        return False
    legacy_abstract_ids = set()
    for ab in root.findall(_w('abstractNum')):
        aid = _canon_id(ab.get(_w('abstractNumId')))
        if isinstance(aid, int) and aid >= int(NUM_ID):
            legacy_abstract_ids.add(ab.get(_w('abstractNumId')))
    if not legacy_abstract_ids:
        return False
    for nm in root.findall(_w('num')):
        aid_el = nm.find(_w('abstractNumId'))
        if aid_el is None or aid_el.get(_w('val')) not in legacy_abstract_ids:
            continue
        if nm.find(_w('lvlOverride')) is not None:
            return True
    return False


LEGACY_LIVELIST_WARNING = (
    "偵測到舊版 LiveList 編號結構（startOverride），"
    "此檔在 Word 可能出現編號重啟；請由死編號 MD 重新 build"
)


def _inject_numbering_xml_tree(existing_xml_bytes, numbering_str):
    """    插入規則（逐一對應 schema「所有 abstractNum 在前、所有 num 居中、
    選用的 numIdMacAtCleanup 殿後」）：
    - abstractNum：插在第一個既有 `w:num` 之前；沒有既有 num 就插在
      `w:numIdMacAtCleanup` 之前；兩者皆無就附加於 part 末端。
    - num：插在最後一個既有 `w:num` 之後（若無既有 num，改插在剛插入的
      最後一個新 abstractNum 之後），恆早於 `w:numIdMacAtCleanup`。
    - 撞號 fail-closed：待注入的 abstractNumId／numId／nsid 任一與既有
      part 內的值相同（比對前先各自 canonical 化，見 `_canon_id`／
      `_canon_nsid`：id 轉整數比對、nsid 不分大小寫＋補滿 8 位十六進位），
      直接 raise `NumberingInjectionCollisionError`，不得靜默跳過或覆蓋
      （見該例外類別 docstring 的既有呼叫端分析）。
"""
    root = etree.fromstring(existing_xml_bytes)
    frag_root = etree.fromstring(numbering_str.encode('utf-8'))
    new_abstracts = frag_root.findall(_w('abstractNum'))
    new_nums = frag_root.findall(_w('num'))

    existing_abstract_ids = {_canon_id(el.get(_w('abstractNumId'))) for el in root.findall(_w('abstractNum'))}
    existing_num_ids = {_canon_id(el.get(_w('numId'))) for el in root.findall(_w('num'))}
    existing_nsids = {
        _canon_nsid(nsid_el.get(_w('val')))
        for ab in root.findall(_w('abstractNum'))
        for nsid_el in ab.findall(_w('nsid'))
    }

    for ab in new_abstracts:
        aid = ab.get(_w('abstractNumId'))
        if _canon_id(aid) in existing_abstract_ids:
            raise NumberingInjectionCollisionError(
                f"注入 numbering part 失敗：abstractNumId={aid} 已存在於既有 part。")
        nsid = ab.find(_w('nsid'))
        nsid_val = nsid.get(_w('val')) if nsid is not None else None
        if nsid_val is not None and _canon_nsid(nsid_val) in existing_nsids:
            raise NumberingInjectionCollisionError(
                f"注入 numbering part 失敗：nsid={nsid_val}（abstractNumId={aid}）"
                "與既有 part 內既有 nsid 撞號。")
    for nm in new_nums:
        nid = nm.get(_w('numId'))
        if _canon_id(nid) in existing_num_ids:
            raise NumberingInjectionCollisionError(
                f"注入 numbering part 失敗：numId={nid} 已存在於既有 part。")

    existing_nums_el = root.findall(_w('num'))
    cleanup_el = root.find(_w('numIdMacAtCleanup'))

    if existing_nums_el:
        abstract_anchor = existing_nums_el[0]
    elif cleanup_el is not None:
        abstract_anchor = cleanup_el
    else:
        abstract_anchor = None
    for ab in new_abstracts:
        if abstract_anchor is not None:
            abstract_anchor.addprevious(ab)
        else:
            root.append(ab)

    num_anchor = existing_nums_el[-1] if existing_nums_el else (
        new_abstracts[-1] if new_abstracts else None)
    for nm in new_nums:
        if num_anchor is not None:
            num_anchor.addnext(nm)
            num_anchor = nm
        else:
            root.append(nm)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _inject_numbering_part(docx_path, numbering_str):
    """zip 層注入 word/numbering.xml＋Content_Types Override＋document rels。
    既有 numbering part 時改為以 lxml 正確插入 abstractNum/num 節點
    （見 `_inject_numbering_xml_tree`）。"""
    tmp = docx_path + ".tmpzip"
    with zipfile.ZipFile(docx_path, 'r') as zin:
        names = zin.namelist()
        has_numbering = 'word/numbering.xml' in names
        items = {n: zin.read(n) for n in names}

    if has_numbering:
        items['word/numbering.xml'] = _inject_numbering_xml_tree(
            items['word/numbering.xml'], numbering_str)
    else:
        items['word/numbering.xml'] = numbering_str.encode('utf-8')
        ct = items['[Content_Types].xml'].decode('utf-8')
        if 'numbering+xml' not in ct:
            ct = ct.replace('</Types>',
                            '<Override PartName="/word/numbering.xml" ContentType='
                            '"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>')
            items['[Content_Types].xml'] = ct.encode('utf-8')
        rels = items['word/_rels/document.xml.rels'].decode('utf-8')
        if 'numbering.xml' not in rels:
            rels = rels.replace('</Relationships>',
                                '<Relationship Id="rIdNum900" Type='
                                '"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" '
                                'Target="numbering.xml"/></Relationships>')
            items['word/_rels/document.xml.rels'] = rels.encode('utf-8')

    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n, data in items.items():
            zout.writestr(n, data)
    shutil.move(tmp, docx_path)


class LiveListAssertionError(RenumberingMismatchError):
    """LiveList event 無法精確重放；沿用 exit 4 的 fail-closed 裁決。"""


def _numbering_plan(doc):
    """先純讀取地計算 LiveList 綁定計畫與編號差異，絕不修改 docx。"""
    lines = [p.text for p in doc.paragraphs]
    roles, notes = bb.classify_lines(lines)

    counters = [0, 0, 0, 0, 0]
    plan = []
    mismatches = []
    domain_errors = []
    island = 0
    island_dirty = False      # 本島是否已有綁定（有才耗用 numId）
    island_first_ilvl = None  # 本島第一個綁定層（島內孤兒父層警告用）
    used_num_ids = []

    def cur_num_id():
        return str(int(NUM_ID) + island)

    for idx, (para, role) in enumerate(zip(doc.paragraphs, roles)):
        if role == "SECTION":
            if island_dirty:
                island += 1
                island_dirty = False
                island_first_ilvl = None
            counters[:] = [0, 0, 0, 0, 0]
            continue
        if not role.startswith("HEADING:"):
            continue
        name = role.split(":", 1)[1]
        ilvl = LEVEL_TO_ILVL[name]
        if not island_dirty:
            used_num_ids.append(cur_num_id())
            island_dirty = True
            island_first_ilvl = ilvl
        elif island_first_ilvl is not None and ilvl == 0 and island_first_ilvl > 0:
            notes.append(f"第 {idx + 1} 段：本清單島嶼子層先於父層出現，Word 可能將"
                         "父層計數起算為貳，請在 Word 目視確認（必要時於前面補章節標題分島）")
            island_first_ilvl = None  # 每島只警告一次
        # multilevel 語意：本層 +1，子層歸零
        counters[ilvl] += 1
        for j in range(ilvl + 1, 5):
            counters[j] = 0
        # 死編號標籤（含緊接空白）
        text = para.text
        m = fb.HEADING_LEVELS[name][0].match(fb._strip_all_space(text) and text.strip())
        label = m.group(0) if m else ""
        full = text.strip()
        rest = full[len(label):]
        pad = 0
        for ch in rest:
            if ch in (' ', '　'):
                pad += 1
            else:
                break
        fmt = LEVEL_DEFS[ilvl][0]
        n = counters[ilvl]
        if fmt != "decimal" and not (1 <= n <= _TW_COUNTING_DOMAIN_MAX):
            domain_errors.append(
                f"第 {idx + 1} 段層級 {ilvl + 1}：本層第 {n} 個標題已超出台式數字安全網"
                f"值域（1–{_TW_COUNTING_DOMAIN_MAX}）；原稿此行為"
                f"「{_truncate_for_report(full)}」；--allow-renumber 不適用，"
                "請改用 SECTION 分島或維持死編號後重跑。")
            continue
        else:
            generated_label = render_number(ilvl, n)
            if label != generated_label:
                if label:
                    mismatches.append(
                        f"第 {idx + 1} 段層級 {ilvl + 1}：原死編號「{label}」→ 自動編號將顯示"
                        f"「{generated_label}」（完整 label 不同會改變可見內容，請確認）")
                else:
                    # 額外算一次「去空白版」比對，唯讀、僅供提示文字用，
                    # 不影響任何剝字/mismatches 判斷邏輯（remove_len 仍用原本
                    # text.strip() 基準，避免牽動既有字元定位語意）。
                    stripped_variant = fb.HEADING_LEVELS[name][0].match(
                        fb._strip_all_space(full))
                    if stripped_variant:
                        hint = (
                            f"（去除全篇空白後可辨識為「{stripped_variant.group(0)}」，"
                            "研判標籤字元間夾雜空白或前置分類誤判，請人工確認原稿）")
                    else:
                        hint = "（本行未能解析出死編號標籤，可能不是預期的死編號格式，請人工確認原稿）"
                    mismatches.append(
                        f"第 {idx + 1} 段層級 {ilvl + 1}：原稿此行為"
                        f"「{_truncate_for_report(full)}」，未能辨識出可比對的死編號標籤"
                        f"{hint}；LiveList 自動編號將顯示「{generated_label}」，為避免"
                        "內容級竄改已列為不一致並 fail-closed。"
                        "🔴 本行不宜以 --allow-renumber 放行：放行後本行原文將"
                        "整行保留並疊加自動編號（雙重顯示），請先修正原稿再重跑")
        lead_ws = len(text) - len(text.lstrip())
        remove_len = lead_ws + len(label) + pad
        removed_prefix = text[:remove_len]
        plan.append({
            "para": para,
            "paragraph_index": idx,
            "ilvl": ilvl,
            "num_id": cur_num_id(),
            "remove_len": remove_len,
            "removed_prefix": removed_prefix,
            "original_label": label,
            "generated_label": generated_label,
            "before": text,
            "after": text[remove_len:],
        })
    return plan, mismatches, notes, used_num_ids, domain_errors


def _write_numbering_report(input_path, report_path, plan, mismatches, notes,
                            used_num_ids, events=(), blocked=False,
                            allow_renumber=False, assertion_error=None,
                            domain_errors=(), legacy_warning=False):
    """設計見 docs/DESIGN.md。"""
    if blocked:
        status = "## 🔴 已拒絕輸出\n\n"
        if domain_errors:
            status += (
                "- 偵測到同層標題數超出自動編號值域（1–99）：已拒絕輸出，"
                "未變更原編號、未套用自動編號。請將超長章節分拆（SECTION 分島）"
                "或維持死編號後重跑。"
                "（技術附註：此為結構性限制，無法算出可比對的合法 label，"
                "為避免 numPr／event 重放基準失真，未剝除死編號、未 emit "
                "mutation event、未寫入 numPr、未產出／覆寫 LiveList DOCX。）\n"
                "- 🔴 此限制不可用 `--allow-renumber` 繞過。\n"
            )
        elif assertion_error:
            status += (
                "- LiveList staging 的 event／OOXML 重放未通過；未提升、未產出／覆寫最終 DOCX。\n"
                f"- 原始錯誤：{assertion_error}\n"
            )
        else:
            status += (
                "- 偵測到原死編號與 LiveList 完整可視 label 不一致；為避免內容級竄改，"
                "未剝除死編號、未 emit mutation event、未寫入 numPr、未產出／覆寫 LiveList DOCX。\n"
                "- 若經人工確認可接受重設，請明示加 `--allow-renumber` 後重跑；"
                "放行仍會保留以下警告。\n"
            )
    elif allow_renumber and mismatches:
        status = "## ⚠️ 經 --allow-renumber 明示放行\n\n"
        status += "- 原死編號與 LiveList 自動編號不一致；成品已依明示授權輸出，請人工複核。\n"
    else:
        status = ""
    md = ["# 黃金項目編號模板套用報告（LiveList）\n",
          f"- 來源：{os.path.basename(input_path)}",
          f"- 綁定自動編號段落：{len(plan)}（五層 multilevel；清單島嶼 {len(used_num_ids)} 個，numId {'/'.join(used_num_ids) if used_num_ids else '—'}）",
          ("- 死編號字已剝除；段落層縮排讓位給清單層定義"
           if not blocked else "- 預檢完成；因 fail-closed 尚未改寫 DOCX"),
          "- 🔴 出狀前請在 Word 目視一次（台式 numFmt 渲染以真 Word 為準）",
          ""]
    if legacy_warning:
        md.insert(5, f"- 🔴 {LEGACY_LIVELIST_WARNING}")
    if status:
        md.append(status)
    if domain_errors:
        md.append("## 🔴 標題數超出值域（1–99）\n")
        md += [f"- {m}" for m in domain_errors]
        md.append("")
    if mismatches:
        md.append("## ⚠️ 死編號與自動編號不一致（請人工確認）\n")
        md += [f"- {m}" for m in mismatches]
        md.append("")
    if events:
        def report_cell(value):
            return str(value).replace("|", "\\|").replace("\t", "\\t")

        md.append("## 死編號逐段 event（mutation site）\n")
        md.append(
            "| 段落序號 | 原標籤 | 生成可視 label | 實際剝除前綴 | --allow-renumber 授權 |"
        )
        md.append("| ---: | --- | --- | --- | --- |")
        for event in events:
            md.append(
                f"| {event.paragraph_number} | `{report_cell(event.original_label)}` | "
                f"`{report_cell(event.generated_label)}` | `{report_cell(event.removed_prefix)}` | "
                f"{'是' if event.renumber_authorized else '否'} |"
            )
        md.append("")
        md.append(
            f"- event 完整性：{len(events)}/{len(plan)} 筆；每個實際剝字段落恰有一筆。"
        )
        md.append("")
    elif plan:
        md.append("## LiveList event 狀態\n")
        md.append(
            f"- mutation event：0/{len(plan)} 筆；預檢 fail-closed，未發生剝字，故不得偽造 event。"
        )
        md.append("")
    if notes:
        md.append("## 分類警告\n")
        md += [f"- {n}" for n in notes]
        md.append("")
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write("\n".join(md))


def _staged_output_path(output_path):
    """同目錄 staging；所有 event/OOXML 重放通過前不占用最終檔名。"""

    destination = os.path.abspath(output_path)
    fd, staged = tempfile.mkstemp(
        prefix=f".{os.path.splitext(os.path.basename(destination))[0]}.livelist-",
        suffix=os.path.splitext(destination)[1],
        dir=os.path.dirname(destination),
    )
    os.close(fd)
    return staged


def _read_existing_numbering_xml(docx_path):
    """讀取 docx 內既有 `word/numbering.xml` 原始位元組；無此 part 或無法
    以 zip 開啟時回傳 None。純讀取，供 `_detect_legacy_livelist_structure`
    使用，不快取、不修改、不拋出（壞檔留給後續 `char_assert.snapshot_docx`
    的既有錯誤路徑處理，這裡只是儘早、盡力而為地看一眼）。"""
    try:
        with zipfile.ZipFile(docx_path, 'r') as zin:
            if 'word/numbering.xml' in zin.namelist():
                return zin.read('word/numbering.xml')
    except (zipfile.BadZipFile, OSError):
        return None
    return None


def apply_numbering(input_path, output_path=None, report_path=None, allow_renumber=False,
                    event_sink=None):
    if output_path is None:
        base, ext = os.path.splitext(input_path)
        output_path = f"{base}_livelist{ext}"
    if report_path is None:
        report_path = os.path.splitext(output_path)[0] + "_報告.md"

    legacy_warning = _detect_legacy_livelist_structure(_read_existing_numbering_xml(input_path))
    if legacy_warning:
        print(f"⚠️ {LEGACY_LIVELIST_WARNING}")

    try:
        before_snapshot = char_assert.snapshot_docx(input_path)
    except char_assert.SnapshotError as exc:
        raise LiveListAssertionError(f"無法建立剝字前 OOXML 快照：{exc}") from exc
    doc = Document(input_path)
    body_before = before_snapshot.get(char_assert.DOCUMENT_BODY_STORY, [])
    if len(body_before) != len(doc.paragraphs):
        raise LiveListAssertionError(
            "LiveList 僅接受可與 OOXML body 逐段對位的頂層正文；"
            f"python-docx={len(doc.paragraphs)} 段、OOXML={len(body_before)} 段。"
        )
    plan, mismatches, notes, used_num_ids, domain_errors = _numbering_plan(doc)
    if domain_errors:
        _write_numbering_report(input_path, report_path, plan, mismatches, notes,
                                used_num_ids, events=(), blocked=True,
                                domain_errors=tuple(domain_errors),
                                legacy_warning=legacy_warning)
        raise NumberingDomainError(
            f"偵測到 {len(domain_errors)} 處標題數超出台式數字安全網值域"
            f"（1–{_TW_COUNTING_DOMAIN_MAX}）；已拒絕輸出（詳見 {report_path}）。"
            "--allow-renumber 不適用；請改用 SECTION 分島或維持死編號。")
    if mismatches and not allow_renumber:
        _write_numbering_report(input_path, report_path, plan, mismatches, notes,
                                used_num_ids, events=(), blocked=True,
                                legacy_warning=legacy_warning)
        raise RenumberingMismatchError(
            f"偵測到 {len(mismatches)} 處原死編號與自動編號不一致；"
            f"已拒絕輸出（詳見 {report_path}）。如經人工確認，請明示加 --allow-renumber。")

    events = []
    staged_output = _staged_output_path(output_path)
    try:
        for entry in plan:
            paragraph = entry["para"]
            before = paragraph.text
            removed_prefix = _strip_label_from_runs(paragraph, entry["remove_len"])
            after = paragraph.text
            if before != entry["before"] or removed_prefix != entry["removed_prefix"]:
                raise LiveListAssertionError(
                    f"第 {entry['paragraph_index'] + 1} 段實際剝除字元與唯讀計畫不一致。"
                )
            if after != entry["after"]:
                raise LiveListAssertionError(
                    f"第 {entry['paragraph_index'] + 1} 段剝字後文字不是精確移除計畫前綴。"
                )
            _bind_numpr(paragraph, entry["ilvl"], entry["num_id"],
                        ind_override=_label_ind_override(
                            entry["ilvl"], entry["generated_label"]))
            # W4 event 所有權：只在 apply_numbering 的實際 mutation site emit；
            # formatter/build 前處理不得重發這一筆。
            events.append(char_assert.LiveListLabelEvent(
                paragraph_index=entry["paragraph_index"],
                original_label=entry["original_label"],
                generated_label=entry["generated_label"],
                removed_prefix=removed_prefix,
                before=before,
                after=after,
                renumber_authorized=(
                    entry["original_label"] != entry["generated_label"]
                    and allow_renumber
                ),
            ))

        doc.save(staged_output)
        if used_num_ids:
            _inject_numbering_part(staged_output, numbering_xml(used_num_ids))
        try:
            expected = char_assert.apply_livelist_label_events(before_snapshot, events)
            actual = char_assert.snapshot_docx(staged_output)
        except (char_assert.SnapshotError, char_assert.LedgerError) as exc:
            raise LiveListAssertionError(f"LiveList event 無法重放：{exc}") from exc
        differences = char_assert.compare_snapshots(expected, actual)
        if differences:
            raise LiveListAssertionError(
                f"LiveList event 重放後仍有 {len(differences)} 筆未解釋 OOXML 字元差異。"
            )
        if len(events) != len(plan):
            raise LiveListAssertionError(
                f"LiveList event 漏算：計畫 {len(plan)} 段，實際只有 {len(events)} 筆。"
            )
        if event_sink is not None:
            event_sink(tuple(events))
        os.replace(staged_output, output_path)
    except Exception as exc:
        if os.path.exists(staged_output):
            os.unlink(staged_output)
        if isinstance(exc, LiveListAssertionError):
            _write_numbering_report(
                input_path, report_path, plan, mismatches, notes, used_num_ids,
                events=tuple(events), blocked=True,
                allow_renumber=allow_renumber, assertion_error=str(exc),
                legacy_warning=legacy_warning,
            )
        raise

    _write_numbering_report(input_path, report_path, plan, mismatches, notes,
                            used_num_ids, events=tuple(events),
                            allow_renumber=allow_renumber,
                            legacy_warning=legacy_warning)

    print(f"LiveList 完成：{output_path}（綁定 {len(plan)} 段）")
    if mismatches:
        print(f"  ⚠️ 死編號不一致 {len(mismatches)} 處（經 --allow-renumber 明示放行；"
              f"見報告 {os.path.basename(report_path)}）")
    print(f"報告：{report_path}")
    return output_path, report_path


def main():
    ap = argparse.ArgumentParser(description="黃金項目編號模板：死編號 docx → Word 原生多層自動編號")
    ap.add_argument("input", help="死編號書狀 docx（build 產物或 V5 整形後檔案）")
    ap.add_argument("-o", "--output", help="輸出路徑（預設 *_livelist.docx）")
    ap.add_argument("--report", help="報告路徑")
    ap.add_argument("--allow-renumber", action="store_true",
                    help="明示允許原死編號與自動編號不一致時仍輸出（仍記警告）")
    args = ap.parse_args()
    if not os.path.exists(args.input):
        print(f"ERROR: 找不到 {args.input}")
        sys.exit(1)
    try:
        apply_numbering(args.input, args.output, args.report,
                        allow_renumber=args.allow_renumber)
    except RenumberingMismatchError as exc:
        print(f"ERROR: LiveList 拒絕輸出：{exc}")
        return 4
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
