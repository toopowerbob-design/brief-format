#!/usr/bin/env python3
"""
台灣訴訟書狀統一排版格式化腳本 V5
====================================
讀取一份書狀 DOCX，按照律師人工定稿的版面規則重新排版。
同時執行錯字掃描。產出格式化後的 DOCX 與變更報告（Markdown）。

保留 V4 優點：A4/2.5cm 邊距、標楷體、行距 28pt exact、
五層標題縮排體系、錯字檢查、排版變更報告。

用法：
    python3 format_brief.py <input.docx> [-o <output.docx>] [--report <report.md>]
                            [--profile=cons]
"""

import sys
import os
import re
import argparse
import hmac
import tempfile
from datetime import datetime

from docx_safety import (
    DocxSafetyError,
    TrackedChangesError,
    accept_all_revisions,
    assert_no_tracked_changes,
    print_revision_notice,
)

try:
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import OxmlElement, parse_xml
except ImportError:
    print("ERROR: python-docx not installed. Run: pip install python-docx --break-system-packages")
    sys.exit(1)


# ============================================================
# 格式常數
# ============================================================

PAGE_WIDTH_TWIPS = 11906      # A4
PAGE_HEIGHT_TWIPS = 16838
PAGE_CODE = "9"

MARGIN_TOP_TWIPS = 1418       # ≈ 2.5cm
MARGIN_BOTTOM_TWIPS = 1418
MARGIN_LEFT_TWIPS = 1418
MARGIN_RIGHT_TWIPS = 1418
HEADER_DISTANCE_TWIPS = 851
FOOTER_DISTANCE_TWIPS = 567
GUTTER_TWIPS = 0

FONT_NAME = "全字庫正楷體"
CONS_FONT_NAME = "標楷體"

# 建狀通道專用的內容字級。docx 整形通道仍只設定 Normal 14pt 基準並尊重原稿
# run 字級；不得使用這兩個常數改寫既有 docx 的內文。
CIVIL_BUILD_BODY_FONT_SIZE_PT = 16
CONS_BUILD_BODY_FONT_SIZE_PT = 14

DEFAULT_PROFILE = "civil"
PROFILE_CONFIGS = {
    "civil": {
        "font_name": FONT_NAME,
        "line_spacing": {"twips": "560", "pt": 28, "rule": "exact"},
        "title": {"font_size_pt": 20},
        "build": {
            "body_font_size_pt": CIVIL_BUILD_BODY_FONT_SIZE_PT,
            "ending_date_font_size_pt": 20,
        },
        # 既有 build footer 為置中；不寫 pgNumType，維持 Word 的隱含起始 1 行為。
        "page_number": {"alignment": "center", "start": None},
    },
    "cons": {
        "font_name": CONS_FONT_NAME,
        "line_spacing": {"twips": "500", "pt": 25, "rule": "exact"},
        "title": {"font_size_pt": 14},
        "build": {
            "body_font_size_pt": CONS_BUILD_BODY_FONT_SIZE_PT,
            # 憲訴 14 號為硬性規定；build 必須明示，不可只繼承 Normal。
            "ending_date_font_size_pt": 14,
        },
        "page_number": {"alignment": "center", "start": 1},
    },
}

ENDING_DATE_FONT_SIZE = Pt(20)

NORMAL_EAST_ASIA_FONT = FONT_NAME
EAST_ASIAN_LANG = "zh-TW"
# 編號段以這些標點收尾是內文（句子、引文、括註），不算標題。
BODY_END_CHARS = ("。", "！", "？", "；", "，", "、", "」", "』", "）", "】", "〕")
NORMAL_SZ = "28"
NORMAL_SZ_CS = "24"
NORMAL_KERN = "2"

ENDING_SPACE_BEFORE = "240"   # 12pt

def char_width_for_font_size(font_size_pt):
    """回傳標楷體一全形字的建模寬度（twips）：14pt→280、16pt→320。"""
    return int(font_size_pt * 20)


CHAR_W = char_width_for_font_size(int(NORMAL_SZ) // 2)  # 280

# 狀頭值欄縮排：標籤 5 字 + 全形冒號 = 6 個全形字
VALUE_COL_INDENT = CHAR_W * 6             # 1680

# 簽名欄縮排：left 是右側用印空間的絕對版面位置，不得隨字級縮放。
# hanging 才是標籤寬（6 個全形字）：14pt=1680、16pt=1920。
# 因而值（姓名）起點永遠是 4480，至版心右緣固定可用 4590 twips。
SIGNATURE_INDENT_LEFT = 4480
SIGNATURE_HANGING = CHAR_W * 6            # 14pt 預設＝1680

ENDING_SCAN_WINDOW = 18

EVIDENCE_WINDOW_EXTRA_MAX = 40

HEADER_SCAN_MAX_NONEMPTY = 40

TAIL_ONLY_SIG_LABELS = {"法定代理人", "代理人", "送達代收人"}

ADDRESS_SET_PAT = re.compile(r'^設(?=[^\n]*[縣市區鄉鎮村里路街道段巷弄號樓])')

# 「住請詳卷」等註記靠右定位點（版心寬度）
RIGHT_TAB_POS = PAGE_WIDTH_TWIPS - MARGIN_LEFT_TWIPS - MARGIN_RIGHT_TWIPS  # 9070

# 證據項目懸掛縮排上限（14pt 整形通道預設；build 依實際字級重算）。
EVIDENCE_HANGING_MAX = CHAR_W * 6         # 1680


def resolve_profile(profile=None):
    """回傳 (名稱, 設定)；None 代表既有民訴預設，不容許靜默回退拼錯 profile。"""
    name = DEFAULT_PROFILE if profile is None else profile
    try:
        return name, PROFILE_CONFIGS[name]
    except KeyError as exc:
        choices = ", ".join(sorted(PROFILE_CONFIGS))
        raise ValueError(f"未知排版 profile：{profile}（可用：{choices}）") from exc


# ============================================================
# 錯字對照表
# ============================================================

TYPO_AUTOFIX = False

TYPO_MAP = {
    "辨護": "辯護", "辨論": "辯論", "抗辨": "抗辯",
    "原吿": "原告", "偵察": "偵查",
    "言辭辯論": "言詞辯論",
    "羈壓": "羈押", "傳換": "傳喚",
    "準備成序": "準備程序", "上愬": "上訴",
    "駁會": "駁回", "管瞎": "管轄",
    "撤消": "撤銷", "拘堤": "拘提", "俱狀人": "具狀人",
    "均院": "鈞院", "公訴不受里": "公訴不受理",
}

CONTEXT_TYPO_RULES = [
    (
        re.compile(r"(?<![符結組集整配綜混融聯契迎磨場化縫癒])合解(?![僱雇職釋析散除決約讀題法說密鎖])"),
        "和解",
        "合解",
    ),
    (
        re.compile(r"(?<![起上自勝敗撤追告濫反公])訴原(?![因告則審判本證狀件被])"),
        "訴願",
        "訴原",
    ),
    (
        re.compile(r"附代(?![理收表位墊償繳辦])"),
        "附帶",
        "附代",
    ),
    (
        re.compile(r"(?<![速徐慢車輛])緩行(?![使政駛車經進])"),
        "緩刑",
        "緩行",
    ),
    (
        re.compile(r"庭迅(?![速即捷])"),
        "庭訊",
        "庭迅",
    ),
]


# ============================================================
# 變更紀錄
# ============================================================

class ChangeLog:
    def __init__(self):
        self.changes = []
        self.warnings = []
        self.typos_fixed = []
        self.typos_suspect = []

    def add_change(self, category, desc):
        self.changes.append((category, desc))

    def add_warning(self, category, desc):
        self.warnings.append((category, desc))

    def add_typo_fixed(self, location, wrong, correct):
        self.typos_fixed.append((location, wrong, correct))

    def add_typo_suspect(self, location, desc):
        self.typos_suspect.append((location, desc))

    def to_markdown(self, filename):
        lines = []
        lines.append("# 書狀排版格式化報告\n")
        lines.append("> **本報告含案件內容，請勿公開。**\n")
        lines.append("## 基本資訊")
        lines.append(f"- 原始檔案：{filename}")
        lines.append(f"- 格式化時間：{datetime.now().strftime('%Y-%m-%d %H:%M')}")
        lines.append(f"- 已套用變更：{len(self.changes)} 項")
        lines.append(f"- 需人工確認：{len(self.warnings)} 項")
        lines.append(f"- 錯字已修正：{len(self.typos_fixed)} 項")
        lines.append(f"- 錯字疑似：{len(self.typos_suspect)} 項")
        lines.append("")

        if self.changes:
            lines.append("## 已套用的格式變更\n")
            by_cat = {}
            for cat, desc in self.changes:
                by_cat.setdefault(cat, []).append(desc)
            for cat, descs in by_cat.items():
                lines.append(f"### {cat}")
                for d in descs:
                    lines.append(f"- {d}")
                lines.append("")

        if self.warnings:
            lines.append("## 需人工確認項目\n")
            for cat, desc in self.warnings:
                lines.append(f"- **[{cat}]** {desc}")
            lines.append("")

        if self.typos_fixed:
            lines.append("## 已修正錯字\n")
            for loc, wrong, correct in self.typos_fixed:
                lines.append(f"- {loc}：「{wrong}」→「{correct}」")
            lines.append("")

        if self.typos_suspect:
            lines.append("## 疑似問題（未修正，請律師確認）\n")
            for loc, desc in self.typos_suspect:
                lines.append(f"- {loc}：{desc}")
            lines.append("")

        if not any([self.changes, self.warnings, self.typos_fixed, self.typos_suspect]):
            lines.append("書狀格式完全符合 V5 標準，無需任何變更。\n")

        return "\n".join(lines)


class CharAssertionBlocked(DocxSafetyError):
    """W1 strict 模式發現未解釋字元差異，最終輸出不得產生。"""


# ============================================================
# 低階工具
# ============================================================

# OOXML 元素合法順序（ECMA-376 CT_PPrBase／CT_RPr／CT_SectPr）。
# Word 對子元素順序非常嚴格，順序錯誤會觸發「無法讀取的內容」修復提示，
# 並在修復時剥除格式（含字型），因此一律透過 _get_or_add 依序插入。
_PPR_SEQ = ('w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr',
            'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd',
            'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
            'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
            'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
            'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
            'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl',
            'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')

_RPR_SEQ = ('w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps',
            'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline', 'w:shadow',
            'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish',
            'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position',
            'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd',
            'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang',
            'w:eastAsianLayout', 'w:specVanish', 'w:oMath')

_SECTPR_SEQ = ('w:headerReference', 'w:footerReference', 'w:footnotePr', 'w:endnotePr',
               'w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc', 'w:pgBorders',
               'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign',
               'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi',
               'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange')


def _get_or_add(parent, tag, seq):
    """取得或新增子元素，並依 ECMA-376 規定順序插入正確位置。"""
    el = parent.find(qn(tag))
    if el is not None:
        return el
    el = parse_xml(f'<{tag} {nsdecls("w")}/>')
    idx = seq.index(tag)
    successors = {qn(t) for t in seq[idx + 1:]}
    for child in parent:
        if child.tag in successors:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


def _get_pPr(element):
    pPr = element.find(qn('w:pPr'))
    if pPr is None:
        pPr = parse_xml(f'<w:pPr {nsdecls("w")}></w:pPr>')
        element.insert(0, pPr)
    return pPr


def _set_indent(element, left_val=None, hanging_val=None, first_line_val=None):
    """設定段落縮排屬性（先清空再設定）。"""
    pPr = _get_pPr(element)
    ind = _get_or_add(pPr, 'w:ind', _PPR_SEQ)

    for attr in ['w:left', 'w:right', 'w:hanging', 'w:hangingChars',
                 'w:firstLine', 'w:firstLineChars']:
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]

    if left_val is not None:
        ind.set(qn('w:left'), str(left_val))
    if hanging_val is not None:
        ind.set(qn('w:hanging'), str(hanging_val))
    if first_line_val is not None:
        ind.set(qn('w:firstLine'), str(first_line_val))
    return pPr


def _set_space_before(para, val):
    pPr = _get_pPr(para._element)
    spacing = _get_or_add(pPr, 'w:spacing', _PPR_SEQ)
    spacing.set(qn('w:before'), val)


def _set_jc(para, val):
    """直接在 XML 設定段落對齊（val: left/both/center/right/distribute）。"""
    pPr = _get_pPr(para._element)
    jc = _get_or_add(pPr, 'w:jc', _PPR_SEQ)
    jc.set(qn('w:val'), val)


def _value_after_spaced_label(raw, label):
    """回傳原文中「可能夾空白的 label」之後的值，保留值內部空白。

    例：raw＝「被　　告　　John Smith」、label＝「被告」→「John Smith」。
    """
    index = 0
    for char in label:
        while index < len(raw) and raw[index] in " \u3000\t":
            index += 1
        if index >= len(raw) or raw[index] != char:
            return _strip_all_space(raw)[len(label):].lstrip("：:、 ")
        index += 1
    return raw[index:].lstrip("：:、 \u3000\t").rstrip()


def _rewrite_para_text(para, text, bold=None, size=None, *, assertion_ledger=None,
                       assertion_event_kind="paragraph-layout-rewrite", font_name=None):
    """設計見 docs/DESIGN.md。"""
    if any(next(para._p.iter(qn(tag)), None) is not None for tag in
           ("w:drawing", "w:pict", "w:object", "w:fldChar", "w:hyperlink", "w:bookmarkStart")):
        return  # 重寫會刪掉這些內容；保留原段落，只由呼叫端調整縮排
    if assertion_ledger is not None:
        # W1：event 必須由真正呼叫 para.clear() 的 mutation site 當場發出；
        # 不得以靜態「狀頭／簽名欄一律可改」白名單取代。
        assertion_ledger.record_layout_rewrite(para, text, assertion_event_kind)
    target_font = font_name or FONT_NAME
    para.clear()
    run = para.add_run(text)
    run.font.name = target_font
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), target_font)
    if size is not None:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    return run


def _set_right_tab(para, pos):
    """設定段落靠右定位點（清除既有定位點）。"""
    pPr = _get_pPr(para._element)
    tabs = _get_or_add(pPr, 'w:tabs', _PPR_SEQ)
    for t in list(tabs):
        tabs.remove(t)
    tab = parse_xml(f'<w:tab {nsdecls("w")} w:val="right" w:pos="{pos}"/>')
    tabs.append(tab)


def _strip_leading_pad(para):
    """移除段落開頭的全形／半形空白與 tab（人工以空格對位的殘留）。"""
    for run in para.runs:
        t = run.text or ""
        nt = t.lstrip(" \u3000\t")
        if nt != t:
            run.text = nt
        if nt:
            break


def _clear_first_line_indent(element):
    """清除段落首行縮排（明確歸零以覆蓋樣式繼承）；懸掛縮排段落不動。"""
    pPr = _get_pPr(element)
    ind = _get_or_add(pPr, 'w:ind', _PPR_SEQ)
    for attr in ('w:firstLine', 'w:firstLineChars'):
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]
    if ind.get(qn('w:hanging')) is None and ind.get(qn('w:hangingChars')) is None:
        ind.set(qn('w:firstLine'), '0')
        ind.set(qn('w:firstLineChars'), '0')


def _has_numpr(p_element):
    """段落是否使用 Word 自動編號（numPr 且 numId≠0）。"""
    pPr = p_element.find(qn('w:pPr'))
    if pPr is None:
        return False
    numPr = pPr.find(qn('w:numPr'))
    if numPr is None:
        return False
    numId = numPr.find(qn('w:numId'))
    return numId is not None and numId.get(qn('w:val')) not in (None, '0')


def _strip_all_space(text):
    return text.replace(" ", "").replace("\u3000", "").replace("\t", "")


_SIG_LABEL_CORE = (
    r'(?:具\s*\u3000*狀\s*\u3000*人|訴訟代理人|法定代理人|選任辯護人|'
    r'辯\s*\u3000*護\s*\u3000*人|複代理人|送達代收人|代\s*\u3000*理\s*\u3000*人|撰狀人)'
)

SIGNATURE_LABEL_RE = re.compile(
    r'^\s*(?:'
    r'(?P<compound>共同)(?P<label_c>' + _SIG_LABEL_CORE + r')(?=[：:\s]|$)'
    r'|'
    r'(?P<label_p>' + _SIG_LABEL_CORE + r')'
    r')\s*(?P<colon>[：:]?)\s*(?P<rest>.*)$'
)

# is_signature_tail_evidence 的整行長度上限（build_brief 佐證分支專用，比
# format_ending_block 改寫層的 len<=30 更緊，因為佐證發生於「尚未確認是否為
# 狀尾」的較早、較不安全階段）。
SIGNATURE_TAIL_EVIDENCE_MAX_LEN = 20

_SIG_REST_NARRATIVE_WORDS = (
    "到庭", "陳述", "略以", "辯稱", "供述", "證述", "表明", "表示",
    "否認", "主張", "詢問", "具結",
    "答辯", "抗辯", "續行", "出庭", "聲請", "閱卷", "爭執", "辯論",
    "調查", "補陳", "自認", "結稱", "陳明", "陳報", "無意見", "和解",
    "調解", "同意",
)
# rest 非空時的姓名樣態長度上限（真實姓名/事務所名稱極少超過此長度）。
_SIG_REST_NAMELIKE_MAX_LEN = 8
_SIG_REST_PUNCT_CHARS = "。，；、：（）「」！？『』…—.,;:!?()\"'"

_TW_COMMON_SURNAMES = frozenset(
    "陳林黃張李王吳劉蔡楊許鄭謝郭洪曾邱廖賴徐周葉蘇莊江呂何羅高蕭潘朱簡"
    "鍾彭游詹胡施沈余趙盧梁顏柯翁魏孫戴范宋方鄧杜傅侯曹溫薛丁馬蔣唐卓藍"
    "馮姚石董紀歐程連古汪湯姜田康鄒白塗尤巫韓龔嚴袁鐘黎金阮陸倪夏童邵"
    "柳錢韋段覃"
)
# 常見台灣複姓（前兩字比對）。
_TW_COMPOUND_SURNAMES = ("歐陽", "張簡", "范姜", "司徒", "諸葛", "周黃", "江謝")
_SIG_REST_TITLE_SUFFIXES = ("律師", "會計師", "專利師")
_SIG_REST_FIRM_SUFFIXES = ("事務所",)
# 供沿革／既有呼叫端參考的合併值域（S3-1 前的舊常數，保留供外部 import 相容）。
_SIG_REST_PROFESSIONAL_SUFFIXES = _SIG_REST_TITLE_SUFFIXES + _SIG_REST_FIRM_SUFFIXES

_NON_NAME_FUNCTION_CHARS = "不未無非也而即且或於被仍該係皆此"


def sig_label_match(text):
    """對單行文字比對 SIGNATURE_LABEL_RE，回傳 Match 或 None。"""
    return SIGNATURE_LABEL_RE.match(text)


def _sig_rest_is_namelike(rest):
    """判斷 SIGNATURE_LABEL_RE 命中後的 rest（簽名欄標籤後段文字）是否
    「像姓名」而非散文敘述句：
"""
    rest_ns = _strip_all_space(rest)
    if not rest_ns:
        return True
    if len(rest_ns) > _SIG_REST_NAMELIKE_MAX_LEN:
        return False
    if any(c in rest_ns for c in _SIG_REST_PUNCT_CHARS):
        return False
    if any(word in rest_ns for word in _SIG_REST_NARRATIVE_WORDS):
        return False

    def _surname_prefix_ok(candidate):
        """candidate（去尾綴或原 rest_ns）首字／前兩字是否為姓氏，且姓氏
        後剩餘字不含功能字。回傳 True/False；candidate 非姓氏開頭時 False。"""
        if candidate and candidate[0] in _TW_COMMON_SURNAMES:
            return not any(c in _NON_NAME_FUNCTION_CHARS for c in candidate[1:])
        if candidate[:2] in _TW_COMPOUND_SURNAMES:
            return not any(c in _NON_NAME_FUNCTION_CHARS for c in candidate[2:])
        return False

    # (1) 稱謂尾綴優先：律師／會計師／專利師 —— prefix 須自身通過姓氏檢查。
    for suffix in _SIG_REST_TITLE_SUFFIXES:
        if rest_ns.endswith(suffix):
            prefix = rest_ns[:-len(suffix)]
            if not prefix or len(prefix) > 4:
                return False
            return _surname_prefix_ok(prefix)
    # 事務所結尾：維持現行單純 endswith 放行（firm 名不必姓氏開頭）。
    if rest_ns.endswith(_SIG_REST_FIRM_SUFFIXES):
        return True

    # (2) 未命中任何稱謂尾綴：落回單姓／複姓分支。
    return _surname_prefix_ok(rest_ns)


def is_signature_tail_evidence(raw_line):
    """狀尾日期斷尾佐證用（供 build_brief.classify_lines.tail_confirmed 呼叫）：
    raw 行（未 _strip_all_space，供正則抓分隔字元邊界）命中 SIGNATURE_LABEL_RE
    的 compound 分支（「共同○○人」）、整行去空白後長度
    ≤ SIGNATURE_TAIL_EVIDENCE_MAX_LEN、且 rest 像姓名（_sig_rest_is_namelike）
    才算佐證。
"""
    m = SIGNATURE_LABEL_RE.match(raw_line)
    if not m or not m.group('compound'):
        return False
    if len(_strip_all_space(raw_line)) > SIGNATURE_TAIL_EVIDENCE_MAX_LEN:
        return False
    return _sig_rest_is_namelike(m.group('rest'))


# ============================================================
# 標籤撐開（全形空格 padding）
# ============================================================

def _pad_label(label):
    """依人工定稿慣例撐開標籤：
    案號 → 案　　　號（2字撐5格）
    股別 → 股　　　別
    原告／被告 → 原　　　告（2字撐5格，與訴訟代理人冒號切齊）
    上訴人／抗告人／聲請人／相對人 → 上　訴　人（3字撐5格）
    具狀人 → 具　狀　人
    訴訟代理人／選任辯護人／被上訴人即…等 4 字以上 → 原樣
    """
    if label in ("案號", "股別"):
        return label[0] + "\u3000\u3000\u3000" + label[1]
    if len(label) == 2:
        return label[0] + "\u3000\u3000\u3000" + label[1]
    if len(label) == 3:
        return label[0] + "\u3000" + label[1] + "\u3000" + label[2]
    return label


# 狀頭主要角色與從屬角色
MAIN_ROLES = ["原告", "被告", "聲請人", "相對人", "上訴人", "被上訴人",
              "抗告人", "再抗告人", "債權人", "債務人", "告訴人", "自訴人",
              "參加人", "第三人", "陳報人"]
SUB_ROLES = ["訴訟代理人", "選任辯護人", "辯護人", "法定代理人", "代表人",
             "複代理人", "送達代收人"]

HEADER_LEAD_PAD_CHARS = (" ", "　")
HEADER_LABEL_PREFIXES = ("案號", "股別", "案由") + tuple(MAIN_ROLES) + tuple(SUB_ROLES)

# 句末標點或冒號結尾＝正文句／標題，非值欄續行（無開頭句書狀的狀頭掃描滲入正文防護）。
HEADER_CONT_EXCLUDE_ENDINGS = ("。", "！", "？", "：", ":")


def header_line_label_like(text_ns):
    """整形 pass 狀頭續行判定用（角色／案號起首、「即」「兼」複合稱謂續寫視為標籤樣式）。"""
    return text_ns.startswith(HEADER_LABEL_PREFIXES) or text_ns.startswith(("即", "兼"))


COLON_REQUIRED_LABELS = {"陳報人", "案由"}

def _is_compound_sub_label(label_ns):
    """有前綴的複合附屬角色標籤（「原告共同訴訟代理人」「上五人共同訴訟代理人」
    「被上訴人共同訴訟代理人」「法定代理人兼送達代收人」）。判定哲學與
    party_lint._is_sub_role_label 的 endswith 對齊（該處另收短稱「代理人」，
    此處沿用 SUB_ROLES 不收短稱維持狀頭語意）；只供 format_header_block 冒號
    分支引用，無冒號 fallback 不引用。恰為標準附屬角色者走既有分支。"""
    if not label_ns or label_ns in SUB_ROLES:
        return False
    return any(label_ns.endswith(kw) for kw in SUB_ROLES)


# 無冒號舊式複合寫法用：值以（共同）從屬角色起頭時，把該段併回標籤
# （「原告共同訴訟代理人　甲律師」→ 標籤＝原告共同訴訟代理人）。
_COMPOUND_SUB_ALT = "|".join(sorted(SUB_ROLES, key=len, reverse=True))
_COMPOUND_TAIL_RE = re.compile(rf"^(?:共同)?(?:{_COMPOUND_SUB_ALT})")

_COMPOUND_MAIN_ALT = "|".join(sorted(MAIN_ROLES, key=len, reverse=True))
_COMPOUND_MAIN_RE = re.compile(
    rf"^(?:{_COMPOUND_MAIN_ALT})即(?:{_COMPOUND_MAIN_ALT})$")


def _is_compound_main_label(label_ns):
    """設計見 docs/DESIGN.md。"""
    if not label_ns:
        return False
    return bool(_COMPOUND_MAIN_RE.match(label_ns))


BRIEF_NAME_PATTERNS = [
    "辯護狀", "答辯狀", "起訴狀", "告訴狀", "上訴狀", "抗告狀", "聲明狀",
    "陳報狀", "準備書狀", "聲請狀", "異議狀", "上訴理由狀", "辯論意旨狀",
    "爭點整理狀", "撤回起訴狀", "陳述意見狀", "聲復狀", "補充理由狀",
]

# 狀名語幹。實務狀名常在語幹與「狀」之間插字（答辯「三」狀、辯論意旨「補充」狀、
# 聲請「准許提起自訴」狀），完整名稱做子字串比對會漏判，故改以語幹＋結尾「狀」判定。
BRIEF_NAME_STEMS = [
    "辯護", "答辯", "起訴", "告訴", "上訴理由", "上訴", "抗告", "聲明",
    "陳報", "準備書", "準備", "聲請", "異議", "辯論意旨", "爭點整理",
    "撤回起訴", "撤回告訴", "陳述意見", "聲復", "補充理由", "補充", "自訴", "反訴",
    "告發", "再議", "再審", "意見", "補正", "更正", "陳明", "說明", "撤回",
    "參加訴訟", "訴訟參加", "承受訴訟", "告知訴訟", "訴訟告知", "請假", "查報",
]
# 語幹到結尾「狀」之間不得有子句標點，且不得以「謹狀」結尾：狀名不含逗號、句號、冒號、
# 分號，也不會收在「謹狀」。「特此陳明，謹狀」「特此陳明　謹狀」（呼叫端先去空白）
# 「以上補充，謹狀」這類正文短句不得因含語幹又以「狀」結尾而誤判。
BRIEF_NAME_RE = re.compile(
    r'(?:' + '|'.join(BRIEF_NAME_STEMS) + r')[^，。：；,:;]*(?<!謹)狀$'
)


def is_brief_name(text):
    """判定是否為書狀名稱（標題行）。text 須為已去空白之字串。"""
    if any(pat in text for pat in BRIEF_NAME_PATTERNS):
        return True
    return bool(BRIEF_NAME_RE.search(text))


HEADING_STEP = 709
HEADING_SUB_STEP = 480
HEADING_L4_INDENT = 1749
HEADING_LEVELS = {
    'L1_major': (re.compile(r'^(?:[貳參肆伍陸柒捌玖]?拾[壹貳參肆伍陸柒捌玖]?|[壹貳參肆伍陸柒捌玖])、'), HEADING_STEP, HEADING_STEP, HEADING_STEP),
    'L2_mid':   (re.compile(r'^[一二三四五六七八九十]+、'), HEADING_STEP, HEADING_STEP, HEADING_STEP),
    'L3_sub':   (re.compile(r'^[（\(][一二三四五六七八九十]+[）\)]'), HEADING_STEP + HEADING_SUB_STEP, 0, HEADING_STEP + HEADING_SUB_STEP),
    'L4_num':   (re.compile(r'^\d+[\.、]'), HEADING_L4_INDENT, 0, HEADING_L4_INDENT),
    'L5_paren': (re.compile(r'^[（\(]\d+[）\)]'), HEADING_STEP + HEADING_SUB_STEP * 3, 0, HEADING_STEP + HEADING_SUB_STEP * 3),
}


OPENING_PAT = re.compile(r'^為.*事(?:[件，：:、。]|$)')
EVIDENCE_HEADER_ALT = (
    r'附呈證據|證據清單|證物清單|附件清單|證據|附件|附呈文件|證物|所附證據'
    r'|證物名稱及件數|證據名稱及件數|附件名稱及件數'
)
EVIDENCE_HEADER_PAT = re.compile(r'^(?:' + EVIDENCE_HEADER_ALT + r')[：:]?$')

EVIDENCE_ITEM_HEAD_ALT = (
    r'反原證|反被證|被上證|原證|被證|異證|聲證|上證|抗證|相證|再證|參證|告證|辯證|陳證|甲證|乙證|丙證'
    r'|附件|附表|證物|證'
)
EVIDENCE_ITEM_PAT = re.compile(
    r'^((?:' + EVIDENCE_ITEM_HEAD_ALT + r')\s*[0-9０-９一二三四五六七八九十]+\s*(?:號)?)\s*[：:、]\s*')


def is_ending_line(tns):
    """嚴格判斷狀尾起始行（輸入須為去空白字串），避免誤判內文。"""
    if '謹' in tns and '狀' in tns and len(tns) <= 6:
        return True  # 謹狀／謹具答辯狀 等短行
    if '公鑒' in tns and len(tns) <= 20 and not any(c in tns for c in '，。！？；'):
        return True
    if tns == '此致':
        return True
    if tns.startswith('中華民國') and all(c in tns for c in ('年', '月', '日')) and len(tns) <= 16:
        return True  # 日期行
    if (tns.startswith('具狀人') or tns.startswith('撰狀人')) and len(tns) <= 30:
        return True  # 簽名行
    if EVIDENCE_HEADER_PAT.match(tns):
        return True  # 證據欄標題（須為整行）
    return False


# ============================================================
# 格式化函數
# ============================================================

def clean_doc_defaults(doc, log):
    """清理 docDefaults 的全域縮排與行距（避免干擾段落排版）。"""
    styles_element = doc.styles.element
    doc_defaults = styles_element.find(qn('w:docDefaults'))
    if doc_defaults is not None:
        pPr_default = doc_defaults.find(qn('w:pPrDefault'))
        if pPr_default is not None:
            pPr = pPr_default.find(qn('w:pPr'))
            if pPr is not None:
                ind = pPr.find(qn('w:ind'))
                if ind is not None:
                    pPr.remove(ind)
                    log.add_change("縮排", "移除 docDefaults 的全域縮排設定")
                spacing = pPr.find(qn('w:spacing'))
                if spacing is not None:
                    pPr.remove(spacing)


_RFONTS_SLOTS = ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs')
_RFONTS_THEME_SLOTS = ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme')


def _strip_theme_fonts(rFonts):
    """移除 rFonts 上的主題字型屬性；回傳是否有改動。"""
    changed = False
    for attr in _RFONTS_THEME_SLOTS:
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]
            changed = True
    return changed


def _pin_rfonts(rPr, target_font):
    """把 rPr 的 rFonts 四槽釘為 target_font、移除主題字型屬性；回傳是否有改動。"""
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    changed = _strip_theme_fonts(rFonts)
    for attr in _RFONTS_SLOTS:
        if rFonts.get(qn(attr)) != target_font:
            rFonts.set(qn(attr), target_font)
            changed = True
    return changed


def set_normal_style(doc, log, font_name=None):
    """設定 Normal style：字體（西文、東亞、複雜文字四槽同一字型）、字級、kern；
    docDefaults 的預設字型同步釘死，不留主題字型（Cambria／Calibri）退路。"""
    target_font = font_name or NORMAL_EAST_ASIA_FONT
    normal = doc.styles['Normal']
    style_elem = normal.element

    rPr = style_elem.find(qn('w:rPr'))
    if rPr is None:
        rPr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>')
        style_elem.append(rPr)

    if _pin_rfonts(rPr, target_font):
        log.add_change("字體", f"Normal style 西文／東亞字型設為「{target_font}」")

    styles_element = doc.styles.element
    doc_defaults = styles_element.find(qn('w:docDefaults'))
    if doc_defaults is None:
        doc_defaults = parse_xml(f'<w:docDefaults {nsdecls("w")}/>')
        styles_element.insert(0, doc_defaults)
    rpr_default = doc_defaults.find(qn('w:rPrDefault'))
    if rpr_default is None:
        rpr_default = parse_xml(f'<w:rPrDefault {nsdecls("w")}/>')
        doc_defaults.insert(0, rpr_default)
    def_rPr = rpr_default.find(qn('w:rPr'))
    if def_rPr is None:
        def_rPr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
        rpr_default.append(def_rPr)
    if _pin_rfonts(def_rPr, target_font):
        log.add_change("字體", f"docDefaults 預設字型設為「{target_font}」（取代主題字型）")

    for tag, val in [('w:kern', NORMAL_KERN), ('w:sz', NORMAL_SZ), ('w:szCs', NORMAL_SZ_CS)]:
        el = _get_or_add(rPr, tag, _RPR_SEQ)
        el.set(qn('w:val'), val)


def set_east_asian_lang(doc, log):
    """    python-docx 內建樣板為 eastAsia="en-US"，Microsoft 雲端轉檔依此不套避頭點。
    只改 w:eastAsia 屬性，西文與 bidi 語言不動。
"""
    attr = qn('w:eastAsia')
    changed = 0
    for lang in doc.styles.element.iter(qn('w:lang')):
        if lang.get(attr) not in (None, EAST_ASIAN_LANG):
            lang.set(attr, EAST_ASIAN_LANG)
            changed += 1
    if changed:
        log.add_change("語言", f"styles 東亞語言設為 {EAST_ASIAN_LANG}（{changed} 處，避頭點）")


def set_section_properties(doc, log):
    """V5：A4 + 2.5cm 邊距。移除 V4 的頁面邊框、行號、文件格線。"""
    for section in doc.sections:
        sectPr = section._sectPr

        # 頁面尺寸
        pgSz = _get_or_add(sectPr, 'w:pgSz', _SECTPR_SEQ)
        old_w = pgSz.get(qn('w:w'))
        pgSz.set(qn('w:w'), str(PAGE_WIDTH_TWIPS))
        pgSz.set(qn('w:h'), str(PAGE_HEIGHT_TWIPS))
        pgSz.set(qn('w:code'), PAGE_CODE)
        if old_w != str(PAGE_WIDTH_TWIPS):
            log.add_change("頁面", "頁面尺寸設為 A4")

        # 邊距
        pgMar = _get_or_add(sectPr, 'w:pgMar', _SECTPR_SEQ)
        margin_changed = False
        for attr, val in [('w:top', MARGIN_TOP_TWIPS), ('w:right', MARGIN_RIGHT_TWIPS),
                          ('w:bottom', MARGIN_BOTTOM_TWIPS), ('w:left', MARGIN_LEFT_TWIPS),
                          ('w:header', HEADER_DISTANCE_TWIPS), ('w:footer', FOOTER_DISTANCE_TWIPS),
                          ('w:gutter', GUTTER_TWIPS)]:
            if pgMar.get(qn(attr)) != str(val):
                pgMar.set(qn(attr), str(val))
                margin_changed = True
        if margin_changed:
            log.add_change("頁面", "邊距設為上下左右各 2.5cm")

        # V5：移除頁面邊框（V4 的左邊虛線框）
        pgBorders = sectPr.find(qn('w:pgBorders'))
        if pgBorders is not None:
            sectPr.remove(pgBorders)
            log.add_change("頁面", "移除頁面左邊虛線框（人工定稿版無邊框）")

        # V5：移除行號
        lnNumType = sectPr.find(qn('w:lnNumType'))
        if lnNumType is not None:
            sectPr.remove(lnNumType)
            log.add_change("頁面", "移除行號（人工定稿版無行號）")

        # V5：移除文件格線
        docGrid = sectPr.find(qn('w:docGrid'))
        if docGrid is not None:
            sectPr.remove(docGrid)
            log.add_change("頁面", "移除文件格線（人工定稿版不使用格線）")

        cols = _get_or_add(sectPr, 'w:cols', _SECTPR_SEQ)
        cols.set(qn('w:space'), "425")


def set_paragraph_line_spacing(doc, log, profile_config):
    """依 profile 對每個段落設定固定行距。"""
    line_config = profile_config["line_spacing"]
    count = 0
    all_paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                all_paragraphs.extend(cell.paragraphs)

    for para in all_paragraphs:
        pPr = _get_pPr(para._element)
        spacing = _get_or_add(pPr, 'w:spacing', _PPR_SEQ)
        if (spacing.get(qn('w:line')) != line_config["twips"] or
                spacing.get(qn('w:lineRule')) != line_config["rule"]):
            spacing.set(qn('w:line'), line_config["twips"])
            spacing.set(qn('w:lineRule'), line_config["rule"])
            count += 1

    if count > 0:
        log.add_change("行距", f"設定 {count} 個段落行距為 {line_config['pt']}pt exact")


def set_body_left_alignment(doc, log):
    """V5 核心變更：全文改為靠左對齊（移除分散對齊／左右對齊）。
    日期行的分散對齊由 format_ending_block 之後重新套用。"""
    count = 0
    for para in doc.paragraphs:
        pPr = para._element.find(qn('w:pPr'))
        jc = pPr.find(qn('w:jc')) if pPr is not None else None
        old = jc.get(qn('w:val')) if jc is not None else None
        if old != 'left':
            _set_jc(para, 'left')
            count += 1
    if count > 0:
        log.add_change("對齊", f"{count} 個段落改為靠左對齊（內文不再分散／左右對齊）")


def remove_empty_paragraphs(doc, log, keep_empty=False, assertion_ledger=None):
    """    安全保留（不刪）：含 sectPr（分節符）、圖片／物件（drawing/pict/object）、
    分頁／分欄符（w:br type=page/column）、數學式（oMath）之段落；表格內段落不碰。
    keep_empty=True 時整步跳過（--keep-empty 逃生口）。
"""
    if keep_empty:
        return
    body = doc.element.body
    keep_tags = [qn('w:drawing'), qn('w:pict'), qn('w:object'), qn('w:sectPr')]
    remove_list = []
    for child in body:
        tag = child.tag.split('}')[1] if '}' in child.tag else child.tag
        if tag != 'p':
            continue
        text = ''.join(r.text or '' for r in child.findall('.//' + qn('w:t')))
        if text.strip():
            continue
        if any(child.find('.//' + t) is not None for t in keep_tags):
            continue
        if any(br.get(qn('w:type')) in ('page', 'column')
               for br in child.findall('.//' + qn('w:br'))):
            continue
        if child.find('.//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath') is not None:
            continue
        remove_list.append(child)
    for elem in remove_list:
        if assertion_ledger is not None:
            # 只記真正將被移除的 body 空段；table 內段落本函式從不刪。
            assertion_ledger.record_empty_paragraph_removal(elem)
        body.remove(elem)
    if remove_list:
        log.add_change("空白段落", f"移除全文 {len(remove_list)} 個空白段落"
                                  "（保留分頁符／圖片／分節符段落；--keep-empty 可跳過）")


def format_title(doc, log, profile_config):
    """書狀名稱依 profile 靠左、粗體、無縮排（段落版，不轉表格）。
    回傳標題段落 index（找不到回傳 -1）。
"""
    target_font = profile_config.get("font_name", FONT_NAME)
    header_kw = ["案號", "股別", "案由"] + MAIN_ROLES + SUB_ROLES
    contact_pat = re.compile(r'^(地址|電話|傳真|住居所|居所|住址|送達處所|電子郵件)')
    for i, para in enumerate(doc.paragraphs[:8]):
        text = _strip_all_space(para.text)
        if not text:
            continue
        if len(text) <= 20 and is_brief_name(text):
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=0, first_line_val=0)
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(profile_config["title"]["font_size_pt"])
                run.font.name = target_font
            log.add_change("狀頭", "書狀名稱「{}」設為靠左、粗體 {}pt".format(
                text, profile_config["title"]["font_size_pt"]))
            return i
        if (any(text.startswith(kw) for kw in header_kw)
                or contact_pat.match(text) or ADDRESS_SET_PAT.match(text)
                or text.endswith("請詳卷")):
            continue  # 狀頭欄位行：跳過，續找狀名
        # 非狀頭欄位的其他段落 → 視為已進正文，停止搜尋
        log.add_warning("狀頭", "未偵測到書狀名稱（狀名未套粗體 20pt），請人工確認狀名位置與格式。")
        return -1
    log.add_warning("狀頭", "前 8 段未偵測到書狀名稱（狀名未套粗體 20pt），請人工確認狀名位置與格式。")
    return -1


def format_header_block(doc, log, layout_char_width=CHAR_W, punct_fix=True,
                        assertion_ledger=None, pad_hint=None, font_name=None,
                        skip_hint=None):
    """V5 第 3、4 項：案號／股別／當事人欄位格式化。
    - 全部靠左段落（不轉表格）
    - 標籤以全形空格撐開；預設接全形冒號，build 的 punct_fix=False 則保留來源冒號
    - 律師事務所地址／電話／傳真等續行：值欄起點（6 全形字）。
      預設為 14pt 的 1680；build 通道可依明示字級改算。
    回傳狀頭結束的段落 index。"""
    opening_pat = OPENING_PAT
    contact_pat = re.compile(r'^(地址|電話|傳真|住居所|居所|住址|送達處所|電子郵件)[：:]?')
    label_pat = re.compile(r'^([^：:]{1,12})([：:])\s*(.*)$')
    # 「住請詳卷」「設請詳卷」「住均請詳卷」等註記
    tail_pat = re.compile(r'^(.*?)[\s\u3000]*((?:住居所|住址|居所|住|設|所)?均?請詳卷)$')
    detail_only_pat = re.compile(r'^(?:住居所|住址|居所|住|設|所)?均?請詳卷$')
    value_col_indent = layout_char_width * 6

    count = 0
    header_end = 0
    in_header = False
    scanned = 0
    prev_anchor = False   # 上一個非空狀頭段落是否為「已認定的狀頭列」（供續行對位判斷）
    hint_mismatch = False  # build 傳入的 pad_hint 與段落文字對不上時留痕警告

    for i, para in enumerate(doc.paragraphs):
        raw = para.text.strip()
        if not raw:
            continue
        text_ns = _strip_all_space(raw)
        lead_pad = para.text[:1] in HEADER_LEAD_PAD_CHARS
        if not lead_pad and pad_hint and i in pad_hint:
            if pad_hint[i] == text_ns:
                lead_pad = True
            else:
                hint_mismatch = True

        if opening_pat.match(text_ns) or any(
                pat.match(text_ns) for pat, _l, _h, _t in HEADING_LEVELS.values()):
            header_end = i
            break
        scanned += 1
        if scanned > HEADER_SCAN_MAX_NONEMPTY:
            if in_header:
                log.add_warning(
                    "狀頭",
                    f"狀頭掃描達安全上限（{HEADER_SCAN_MAX_NONEMPTY} 個非空段落）"
                    "仍未見開頭句（為…事件），其後之狀頭欄位未格式化，"
                    "請人工確認多當事人欄位是否完整。")
            header_end = i
            break

        if skip_hint and skip_hint.get(i) == text_ns:
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=0, first_line_val=0)
            in_header = True
            prev_anchor = True
            header_end = i + 1
            continue

        # 書狀名稱（已由 format_title 處理）
        if len(text_ns) <= 20 and is_brief_name(text_ns) and not in_header:
            in_header = True
            prev_anchor = False
            continue

        # 律師聯絡資訊續行（地址／電話／傳真）：對齊值欄（標籤+冒號之後）
        if contact_pat.match(text_ns):
            _set_jc(para, 'left')
            _strip_leading_pad(para)
            _set_indent(para._element, left_val=value_col_indent, first_line_val=0)
            count += 1
            in_header = True
            prev_anchor = True
            continue

        if ADDRESS_SET_PAT.match(text_ns) and not text_ns.endswith("請詳卷"):
            _set_jc(para, 'left')
            _strip_leading_pad(para)
            _set_indent(para._element, left_val=value_col_indent, first_line_val=0)
            count += 1
            in_header = True
            prev_anchor = True
            continue

        # 案號／股別／當事人欄位
        m = label_pat.match(raw)
        matched_label = None
        if m:
            label_ns = _strip_all_space(m.group(1))
            if (label_ns in ("案號", "股別", "案由") or label_ns in MAIN_ROLES
                    or label_ns in SUB_ROLES or _is_compound_sub_label(label_ns)
                    or _is_compound_main_label(label_ns)):
                matched_label = label_ns
                source_colon = m.group(2)
                value = m.group(3).strip()
        if matched_label is None:
            source_colon = None
            explicit_label = bool(m) and not any(
                c in m.group(1) for c in "（）()")
            if explicit_label and any(
                    text_ns.startswith(kw) for kw in MAIN_ROLES + SUB_ROLES):
                log.add_warning(
                    "狀頭",
                    f"「{text_ns[:20]}」含冒號但標籤無法認定，未格式化，請人工確認")
            if not explicit_label:
                for kw in ["案號", "股別"] + MAIN_ROLES + SUB_ROLES:
                    if kw in COLON_REQUIRED_LABELS:
                        continue
                    if text_ns.startswith(kw):
                        matched_label = kw
                        value = _value_after_spaced_label(raw, kw)
                        if kw in MAIN_ROLES:
                            value_ns = text_ns[len(kw):].lstrip("：:、 ")
                            m2 = _COMPOUND_TAIL_RE.match(value_ns)
                            if m2:
                                matched_label = kw + m2.group(0)
                                value = value_ns[len(m2.group(0)):].lstrip("：:、 ")
                        break

        # 複合稱謂保護：「被告即」「上訴人即被告」等多行角色寫法不可改寫
        if matched_label and (value.startswith(("即", "兼")) or re.match(
                re.escape(matched_label) + r"[、及暨]", text_ns)):
            log.add_warning("狀頭", f"複合稱謂「{text_ns[:20]}」未改寫，請人工確認對齊")
            matched_label = None

        if matched_label:
            padded = _pad_label(matched_label)
            # build 的 --no-punct-fix 必須一路約束整形 pass；否則 parse 階段雖
            # 未轉換，狀頭重寫仍會把半形冒號偷換成全形，並使 map 比對失真。
            colon = "：" if punct_fix or not source_colon else source_colon
            tail_m = tail_pat.match(value)
            if tail_m and _strip_all_space(tail_m.group(1)):
                # 名稱與「住請詳卷」間改用靠右定位點，各行註記統一對齊
                main_val = tail_m.group(1).rstrip(" \u3000")
                _rewrite_para_text(
                    para, f"{padded}{colon}{main_val}\t{tail_m.group(2)}",
                    assertion_ledger=assertion_ledger,
                    assertion_event_kind="header-label-rewrite",
                    font_name=font_name,
                )
                _set_right_tab(para, RIGHT_TAB_POS)
            else:
                _rewrite_para_text(
                    para, f"{padded}{colon}{value}",
                    assertion_ledger=assertion_ledger,
                    assertion_event_kind="header-label-rewrite",
                    font_name=font_name,
                )
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=0, first_line_val=0)
            count += 1
            in_header = True
            prev_anchor = True
            header_end = i + 1
        elif in_header:
            # 狀頭內的續行：請詳卷註記靠右、律師續行／前導空白續行對齊值欄、其餘保持靠左
            _set_jc(para, 'left')
            is_lawyer_cont = ("律師" in text_ns and len(text_ns) <= 16
                              and "：" not in raw and ":" not in raw)
            is_pad_cont = (lead_pad and prev_anchor
                           and not header_line_label_like(text_ns)
                           and not (len(text_ns) <= 20 and is_brief_name(text_ns))
                           and not text_ns.endswith(HEADER_CONT_EXCLUDE_ENDINGS))
            cont_taken = False
            if detail_only_pat.match(text_ns):
                _rewrite_para_text(
                    para, "\t" + text_ns,
                    assertion_ledger=assertion_ledger,
                    assertion_event_kind="header-detail-rewrite",
                    font_name=font_name,
                )
                _set_right_tab(para, RIGHT_TAB_POS)
                _set_indent(para._element, left_val=0, first_line_val=0)
                count += 1
                cont_taken = True
            elif is_lawyer_cont or is_pad_cont:
                body_txt = raw.strip(" \u3000\t")
                tail_m = tail_pat.match(body_txt)
                if tail_m and _strip_all_space(tail_m.group(1)):
                    cont_main = tail_m.group(1).rstrip(" \u3000")
                    _rewrite_para_text(
                        para, f"{cont_main}\t{tail_m.group(2)}",
                        assertion_ledger=assertion_ledger,
                        assertion_event_kind="header-continuation-rewrite",
                        font_name=font_name,
                    )
                    _set_right_tab(para, RIGHT_TAB_POS)
                else:
                    _rewrite_para_text(
                        para, body_txt,
                        assertion_ledger=assertion_ledger,
                        assertion_event_kind="header-continuation-rewrite",
                        font_name=font_name,
                    )
                _set_indent(para._element, left_val=value_col_indent, first_line_val=0)
                count += 1
                cont_taken = True
            header_end = i + 1
            prev_anchor = True if cont_taken else header_line_label_like(text_ns)
        else:
            prev_anchor = False

    if hint_mismatch:
        log.add_warning(
            "狀頭",
            "build 前導空白提示與段落文字不符，已忽略該提示（續行可能未對齊值欄），"
            "請人工確認")

    if count > 0:
        log.add_change("狀頭", f"格式化 {count} 個狀頭欄位（標籤全形空格撐開、靠左、冒號對齊）")
    return header_end


def _keep_heading_with_next(element, text):
    """設計見 docs/DESIGN.md。"""
    if text.endswith(BODY_END_CHARS):
        return 0
    pPr = element.get_or_add_pPr()
    if pPr.find(qn('w:keepNext')) is not None:
        return 0
    _get_or_add(pPr, 'w:keepNext', _PPR_SEQ)
    return 1


def fix_numbered_paragraph_indent(doc, log):
    """設計見 docs/DESIGN.md。"""

    opening_pat = OPENING_PAT

    fix_count = 0
    body_count = 0
    keep_count = 0
    in_body = False
    in_ending = False

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        if not in_body:
            if opening_pat.match(text):
                in_body = True
                _set_indent(para._element, left_val=0, first_line_val=0)
                fix_count += 1
                continue
            if _has_numpr(para._element):
                in_body = True
            else:
                for name, (pat, left, hang, tpos) in HEADING_LEVELS.items():
                    if pat.match(text):
                        in_body = True
                        break
            if not in_body:
                continue

        if in_ending:
            continue
        text_no_space = _strip_all_space(text)
        if is_ending_line(text_no_space):
            in_ending = True
            continue

        # Word 自動編號段落：尊重原稿（編號縮排定義在 numbering.xml）
        if _has_numpr(para._element):
            keep_count += _keep_heading_with_next(para._element, text)
            continue

        matched_heading = False
        for name, (pat, left, hang, tpos) in HEADING_LEVELS.items():
            if pat.match(text):
                if hang > 0:
                    _set_indent(para._element, left_val=left, hanging_val=hang)
                else:
                    _set_indent(para._element, left_val=left)
                fix_count += 1
                keep_count += _keep_heading_with_next(para._element, text)
                matched_heading = True
                break

        if not matched_heading:
            _clear_first_line_indent(para._element)
            body_count += 1

    if fix_count > 0:
        log.add_change("縮排", f"設定 {fix_count} 個手動編號標題段落縮排（五層體系）")
    if body_count > 0:
        log.add_change("縮排", f"{body_count} 個內文段落首行縮排歸零（內文不空兩格）")
    if keep_count > 0:
        log.add_change("分頁", f"{keep_count} 個編號標題設為與下一段同頁")


def adjust_decimal_numpr_indent(doc, log):
    """設計見 docs/DESIGN.md。"""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    num_part = None
    for rel in doc.part.rels.values():
        if rel.reltype == RT.NUMBERING:
            num_part = rel.target_part
            break
    if num_part is None:
        return
    try:
        num_root = num_part.element
    except AttributeError:
        from lxml import etree
        num_root = etree.fromstring(num_part.blob)

    num_to_abs = {}
    for num in num_root.findall(qn('w:num')):
        nid = num.get(qn('w:numId'))
        a = num.find(qn('w:abstractNumId'))
        if nid and a is not None:
            num_to_abs[nid] = a.get(qn('w:val'))

    lvl_info = {}
    for absnum in num_root.findall(qn('w:abstractNum')):
        aid = absnum.get(qn('w:abstractNumId'))
        for lvl in absnum.findall(qn('w:lvl')):
            ilvl = lvl.get(qn('w:ilvl'))
            fmt_el = lvl.find(qn('w:numFmt'))
            fmt = fmt_el.get(qn('w:val')) if fmt_el is not None else None
            ppr = lvl.find(qn('w:pPr'))
            ind = ppr.find(qn('w:ind')) if ppr is not None else None
            left = hang = None
            if ind is not None:
                if ind.get(qn('w:left')):
                    left = int(ind.get(qn('w:left')))
                if ind.get(qn('w:hanging')):
                    hang = int(ind.get(qn('w:hanging')))
            lvl_info[(aid, ilvl)] = (fmt, left, hang)

    count = 0
    for para in doc.paragraphs:
        pPr = para._element.find(qn('w:pPr'))
        if pPr is None:
            continue
        numPr = pPr.find(qn('w:numPr'))
        if numPr is None:
            continue
        numId_el = numPr.find(qn('w:numId'))
        if numId_el is None:
            continue
        nid = numId_el.get(qn('w:val'))
        if nid in (None, '0'):
            continue
        ilvl_el = numPr.find(qn('w:ilvl'))
        ilvl = ilvl_el.get(qn('w:val')) if ilvl_el is not None else '0'
        info = lvl_info.get((num_to_abs.get(nid), ilvl))
        if not info:
            continue
        fmt, left, hang = info
        if fmt == 'decimal' and left is not None and left <= 1000:
            _set_indent(para._element, left_val=left + 480,
                        hanging_val=(hang if hang else 360))
            count += 1

    if count > 0:
        log.add_change("縮排", f"{count} 個自動編號數字項（1.、2.）縮排加深 480 twips")


def format_runs(doc, log, font_name=None):
    """設計見 docs/DESIGN.md。"""
    target_font = font_name or FONT_NAME
    font_fixes = 0

    def process_runs(paragraphs):
        nonlocal font_fixes
        for para in paragraphs:
            for run in para.runs:
                if run.font.name and run.font.name != target_font:
                    run.font.name = target_font
                    font_fixes += 1
                rPr = run._element.find(qn('w:rPr'))
                if rPr is not None:
                    rStyle = rPr.find(qn('w:rStyle'))
                    if rStyle is not None and rStyle.get(qn('w:val')):
                        used_styles.add(rStyle.get(qn('w:val')))
                    rFonts = rPr.find(qn('w:rFonts'))
                    if rFonts is not None:
                        if _strip_theme_fonts(rFonts):
                            font_fixes += 1
                        for attr in ['w:ascii', 'w:hAnsi']:
                            if rFonts.get(qn(attr)) != target_font:
                                rFonts.set(qn(attr), target_font)
                                font_fixes += 1
                        ea = rFonts.get(qn('w:eastAsia'))
                        if ea and ea != target_font and ea != "Times New Roman":
                            rFonts.set(qn('w:eastAsia'), target_font)
                            font_fixes += 1

    used_styles = set()

    def collect_para_styles(paragraphs):
        for para in paragraphs:
            pStyle = para._p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
            if pStyle is not None and pStyle.get(qn('w:val')):
                used_styles.add(pStyle.get(qn('w:val')))

    process_runs(doc.paragraphs)
    collect_para_styles(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                process_runs(cell.paragraphs)
                collect_para_styles(cell.paragraphs)

    style_fixes = 0
    by_id = {st.get(qn('w:styleId')): st for st in doc.styles.element.iter(qn('w:style'))}
    seen = set()
    pending = list(used_styles)
    while pending:
        sid = pending.pop()
        if sid in seen or sid not in by_id:
            continue
        seen.add(sid)
        st = by_id[sid]
        st_rPr = st.find(qn('w:rPr'))
        if st_rPr is not None and st_rPr.find(qn('w:rFonts')) is not None:
            if _pin_rfonts(st_rPr, target_font):
                style_fixes += 1
        based = st.find(qn('w:basedOn'))
        if based is not None and based.get(qn('w:val')):
            pending.append(based.get(qn('w:val')))

    numbering_fixes = 0
    try:
        numbering_elem = doc.part.numbering_part.element
    except (NotImplementedError, KeyError, AttributeError):
        numbering_elem = None
    if numbering_elem is not None:
        for lvl_rFonts in numbering_elem.iter(qn('w:rFonts')):
            if any(lvl_rFonts.get(qn(a)) is not None for a in _RFONTS_THEME_SLOTS):
                # 只換「原本走主題」或「沒寫字名」的槽；明示 Wingdings 等字名的槽保留。
                for attr, theme_attr in zip(_RFONTS_SLOTS, _RFONTS_THEME_SLOTS):
                    if lvl_rFonts.get(qn(theme_attr)) is not None or not lvl_rFonts.get(qn(attr)):
                        lvl_rFonts.set(qn(attr), target_font)
                _strip_theme_fonts(lvl_rFonts)
                numbering_fixes += 1
    if style_fixes or numbering_fixes:
        log.add_change("字體", f"正文用到的樣式 {style_fixes} 個、編號層 {numbering_fixes} 處改為「{target_font}」（不留主題字型）")

    if font_fixes > 0:
        log.add_change("字體", f"統一 {font_fixes} 處字體為「{target_font}」（字級尊重原稿）")


def format_evidence_block(doc, log, layout_char_width=CHAR_W):
    """V5 第 5 項：狀尾證據欄位編排。
    - 證據標題行（附呈證據：／證據清單：／附件：／證物名稱及件數）靠左、無縮排
    - 證據項目（被證X：／上證X：／原證X：／附件X：／聲證X：／異證X：／相證X：／附表X：…，字頭見
      EVIDENCE_ITEM_HEAD_ALT）採懸掛縮排，
      懸掛量 = 標籤寬度（含冒號），折行文字對齊標籤後方。"""
    evid_header_pat = EVIDENCE_HEADER_PAT
    evid_header_loose = re.compile(r'^[^，。]{0,12}(證據|附件|證物)[^，。]{0,10}[：:]$')
    evid_item_pat = EVIDENCE_ITEM_PAT

    header_count = 0
    item_count = 0
    in_evidence = False

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        text_ns = _strip_all_space(text)

        if evid_header_pat.match(text_ns) or (len(text_ns) <= 16 and evid_header_loose.match(text_ns) and not evid_item_pat.match(text)):
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=0, first_line_val=0)
            _set_space_before(para, ENDING_SPACE_BEFORE)
            header_count += 1
            in_evidence = True
            continue

        if not in_evidence:
            continue

        m = evid_item_pat.match(text)
        if m:
            label = m.group(0)  # 含冒號與空白
            width = 0
            for ch in label:
                if ch in ' \t':
                    continue
                width += layout_char_width if ord(ch) > 0xFF else layout_char_width // 2
            evidence_hanging_max = layout_char_width * 6
            hang = min(max(width, layout_char_width * 2), evidence_hanging_max)
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=hang, hanging_val=hang)
            item_count += 1

    if header_count or item_count:
        log.add_change("證據欄", f"格式化證據區：標題 {header_count} 行靠左、{item_count} 個證據項目懸掛縮排（折行對齊標籤後）")


def format_ending_block(doc, log, layout_char_width=CHAR_W, punct_fix=True,
                        assertion_ledger=None, font_name=None):
    """設計見 docs/DESIGN.md。"""
    paragraphs = doc.paragraphs
    if len(paragraphs) < 4:
        return
    # left 是功能性絕對位置（右側用印空間），不可因 16pt 而右推到 5120；
    # hanging 是標籤實寬，才需要隨字級調整。
    signature_indent_left = SIGNATURE_INDENT_LEFT
    signature_hanging = layout_char_width * 6

    evid_line_pat = re.compile(
        r'^(?:(?:' + EVIDENCE_HEADER_ALT + r')[：:]?$'
        r'|(?:' + EVIDENCE_ITEM_HEAD_ALT + r')\s*[0-9０-９一二三四五六七八九十]+)')
    probe_start = max(len(paragraphs) - ENDING_SCAN_WINDOW - EVIDENCE_WINDOW_EXTRA_MAX, 0)
    evid_count = sum(
        1 for p in paragraphs[probe_start:]
        if evid_line_pat.match(_strip_all_space(p.text)))
    scan_window = ENDING_SCAN_WINDOW + min(evid_count, EVIDENCE_WINDOW_EXTRA_MAX)
    scan_stop = max(len(paragraphs) - scan_window, -1)

    # === 日期行 ===
    # date_idx 同時界定狀尾區：其後才是簽名欄，其前可能有同名的狀頭欄位
    date_idx = None
    for i in range(len(paragraphs) - 1, scan_stop, -1):
        para = paragraphs[i]
        text_ns = _strip_all_space(para.text)
        if len(text_ns) > 16:
            continue
        if "中華民國" in text_ns and "年" in text_ns and "月" in text_ns and "日" in text_ns:
            date_idx = i
            _set_jc(para, 'distribute')
            for run in para.runs:
                run.font.bold = True
                run.font.size = ENDING_DATE_FONT_SIZE
            _set_indent(para._element, left_val=0, first_line_val=0)
            _set_space_before(para, ENDING_SPACE_BEFORE)
            log.add_change("狀尾", "民國年月日行設為分散對齊、粗體 20pt")
            break

    sig_pat = SIGNATURE_LABEL_RE

    for i in range(len(paragraphs) - 1, scan_stop, -1):
        para = paragraphs[i]
        text = para.text.strip()
        if not text:
            continue
        text_ns = _strip_all_space(text)

        if text_ns in ("謹狀", "謹呈") or (len(text_ns) <= 4 and "謹" in text_ns and "狀" in text_ns):
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=330, hanging_val=330)
            _set_space_before(para, ENDING_SPACE_BEFORE)
            log.add_change("狀尾", "謹狀設為 L=330 H=330")
            continue

        if text_ns == "此致":
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=0, first_line_val=0)
            _set_space_before(para, ENDING_SPACE_BEFORE)
            log.add_change("狀尾", "此致設為靠左（與受文法院行首行同緣）")
            continue

        if "公鑒" in text_ns and "院" in text_ns:
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=1059, hanging_val=1059)
            log.add_change("狀尾", "法院公鑒設為 L=1059 H=1059")
            continue

        if "中華民國" in text_ns:
            continue  # 日期行已處理

        m = sig_pat.match(text)
        if m and len(text_ns) <= 30:
            # base_label_ns：不含「共同」前綴的核心標籤（compound/label_p 兩分支
            # 恰有一個命中）；label_ns：實際顯示/改寫用的完整標籤（含前綴）。
            # 🔴 TAIL_ONLY_SIG_LABELS 判定用 base_label_ns 而非 label_ns——
            # 若改用含前綴的 label_ns，「共同法定代理人」不在集合中會意外繞過
            # 既有 fail-closed 安全閘。
            base_label_ns = _strip_all_space(m.group('label_c') or m.group('label_p'))
            compound_ns = _strip_all_space(m.group('compound') or "")
            label_ns = compound_ns + base_label_ns
            if date_idx is not None:
                if i <= date_idx:
                    continue
            elif compound_ns or base_label_ns in TAIL_ONLY_SIG_LABELS:
                log.add_warning(
                    "狀尾",
                    f"未偵測到民國年月日行，無法界定狀尾區；「{label_ns}」未套簽名欄縮排"
                    "（避免誤改狀頭同名欄位）。請確認狀尾日期行是否存在或格式正確。")
                continue
            if compound_ns and not _sig_rest_is_namelike(m.group('rest')):
                log.add_warning(
                    "狀尾",
                    f"「{text_ns[:20]}」共同標籤後接敘述文字，疑為引用筆錄，"
                    "並非簽名欄，未套簽名欄縮排。")
                continue
            source_colon = m.group('colon')
            name_text = m.group('rest').strip()
            padded = _pad_label(label_ns)
            colon = "：" if punct_fix or not source_colon else source_colon
            _rewrite_para_text(
                para, f"{padded}{colon}{name_text}",
                assertion_ledger=assertion_ledger,
                assertion_event_kind="signature-label-rewrite",
                font_name=font_name,
            )
            _set_jc(para, 'left')
            _set_indent(para._element, left_val=signature_indent_left,
                        hanging_val=signature_hanging)
            _set_space_before(para, ENDING_SPACE_BEFORE)
            log.add_change("狀尾", f"簽名欄「{label_ns}」懸掛縮排（L=4480 固定、標籤寬隨字級，折行對齊冒號後並保留用印位置）")

    for i in range(0, scan_stop + 1):
        tns = _strip_all_space(paragraphs[i].text)
        if not tns:
            continue
        if (tns in ("謹狀", "謹呈")
                or (len(tns) <= 4 and "謹" in tns and "狀" in tns)
                or ("公鑒" in tns and "院" in tns and len(tns) <= 20)):
            log.add_warning(
                "狀尾",
                f"疑似狀尾行「{tns[:12]}」（第 {i + 1} 段）落在狀尾掃描窗口之外，"
                "未套用狀尾縮排，請人工確認。")


def check_header_table(doc, log):
    """V5 不再使用狀頭表格。若偵測到既有狀頭表格，提出警告供人工處理。"""
    header_keywords = ["原告", "被告", "案號", "股別", "聲請人", "相對人",
                       "上訴人", "被上訴人", "抗告人", "辯護人"]
    for table in doc.tables:
        all_text = _strip_all_space("".join(
            cell.text for row in table.rows[:5] for cell in row.cells))
        first_row = [_strip_all_space(c.text) for c in table.rows[0].cells] if table.rows else []
        is_evidence = any(t in ["編號", "證明事項", "卷頁", "出處", "名稱", "頁碼"] for t in first_row)
        if not is_evidence and any(kw in all_text for kw in header_keywords):
            log.add_warning("狀頭", "偵測到表格版狀頭。V5 標準為段落版狀頭（靠左、標籤撐開），"
                                   "建議手動將表格內容改為段落，或保留表格但確認欄寬與對齊。")
            break


def fix_typos(doc, log):
    """掃描並修正高信心度錯字。"""
    def typo_location(loc_prefix, paragraph_index, run_index, char_index):
        """回傳可人工定位到單一 occurrence 的報告位置（字元索引採 1-based）。"""
        prefix = (f"{loc_prefix}第{paragraph_index + 1}段"
                  if loc_prefix else f"第{paragraph_index + 1}段")
        return f"{prefix}、run {run_index + 1}、第{char_index + 1}字"

    def autofix(paragraphs, loc_prefix=""):
        for pi, para in enumerate(paragraphs):
            runs = para.runs
            for ri, run in enumerate(runs):
                original = run.text
                fixed = original
                for wrong, correct in TYPO_MAP.items():
                    matches = list(re.finditer(re.escape(wrong), fixed))
                    if matches:
                        for occurrence_index, match in enumerate(matches):
                            log.add_typo_fixed(
                                typo_location(
                                    loc_prefix, pi, ri,
                                    match.start() + occurrence_index,
                                ),
                                wrong, correct,
                            )
                        fixed = fixed.replace(wrong, correct)
                for pattern, correct, wrong_label in CONTEXT_TYPO_RULES:
                    if wrong_label not in fixed:
                        continue
                    prev_ch = runs[ri - 1].text[-1:] if ri > 0 else ""
                    next_ch = runs[ri + 1].text[:1] if ri + 1 < len(runs) else ""
                    ctx = prev_ch + fixed + next_ch
                    matches = [
                        match for match in pattern.finditer(ctx)
                        if 0 <= match.start() - len(prev_ch)
                        and match.end() - len(prev_ch) <= len(fixed)
                    ]
                    for match in matches:
                        log.add_typo_fixed(
                            typo_location(loc_prefix, pi, ri, match.start() - len(prev_ch)),
                            wrong_label, correct,
                        )
                        begin = match.start() - len(prev_ch)
                        fixed = fixed[:begin] + correct + fixed[begin + len(correct):]
                if fixed != original:
                    run.text = fixed

    def suggest(paragraphs, loc_prefix=""):
        for pi, para in enumerate(paragraphs):
            text = para.text
            hits = [(m.start(), w, c) for w, c in TYPO_MAP.items() for m in re.finditer(re.escape(w), text)]
            hits += [(m.start(), label, c) for pat, c, label in CONTEXT_TYPO_RULES for m in pat.finditer(text)]
            for pos, wrong, correct in sorted(hits):
                log.add_typo_suspect(f"{loc_prefix}第{pi + 1}段第{pos + 1}字",
                                     f"「{wrong}」是否應為「{correct}」？未改動，請確認")

    fix_in_runs = autofix if TYPO_AUTOFIX else suggest
    fix_in_runs(doc.paragraphs)
    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                fix_in_runs(cell.paragraphs, f"表格{ti}[{ri},{ci}]")

    full_text = "\n".join(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                full_text += "\n" + "\n".join(p.text for p in cell.paragraphs)

    if "台灣" in full_text and "臺灣" in full_text:
        log.add_typo_suspect("全文", "「臺灣」與「台灣」混用——正式文書建議統一為「臺灣」")


# ============================================================
# 頁碼（build 與 docx 整形通道共用）
# ============================================================

def _add_page_field_code(paragraph, field_name):
    """插入 Word 欄位代碼；每個 fldChar/instrText 皆獨立包在 w:r。"""
    r1 = OxmlElement('w:r')
    fld = OxmlElement('w:fldChar'); fld.set(qn('w:fldCharType'), 'begin')
    r1.append(fld); paragraph._element.append(r1)
    r2 = OxmlElement('w:r')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve')
    instr.text = f' {field_name} '
    r2.append(instr); paragraph._element.append(r2)
    r3 = OxmlElement('w:r')
    fld = OxmlElement('w:fldChar'); fld.set(qn('w:fldCharType'), 'separate')
    r3.append(fld); paragraph._element.append(r3)
    r4 = OxmlElement('w:r')
    text = OxmlElement('w:t'); text.text = '1'
    r4.append(text); paragraph._element.append(r4)
    r5 = OxmlElement('w:r')
    fld = OxmlElement('w:fldChar'); fld.set(qn('w:fldCharType'), 'end')
    r5.append(fld); paragraph._element.append(r5)


def _footer_run(para, text, font_name=None):
    target_font = font_name or FONT_NAME
    run = para.add_run(text)
    run.font.name = target_font
    run.font.size = Pt(10)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), target_font)
    return run


def add_page_footer(doc, profile_config):
    """以 profile 的對齊與起始值設定所有節的 PAGE／NUMPAGES footer。"""
    page_config = profile_config["page_number"]
    target_font = profile_config.get("font_name", FONT_NAME)
    for section in doc.sections:
        if page_config["start"] is not None:
            pg_num_type = _get_or_add(section._sectPr, 'w:pgNumType', _SECTPR_SEQ)
            pg_num_type.set(qn('w:start'), str(page_config["start"]))

        footer = section.footer
        footer.is_linked_to_previous = False
        for para in list(footer.paragraphs[1:]):
            para._element.getparent().remove(para._element)
        para = footer.paragraphs[0]
        for run in list(para.runs):
            run._element.getparent().remove(run._element)
        _set_jc(para, page_config["alignment"])
        _footer_run(para, '第 ', font_name=target_font)
        _add_page_field_code(para, 'PAGE')
        _footer_run(para, ' 頁，共 ', font_name=target_font)
        _add_page_field_code(para, 'NUMPAGES')
        _footer_run(para, ' 頁', font_name=target_font)
        for run in para.runs:  # 頁碼數字與前後文字同字級、同字型
            run.font.size, run.font.name = Pt(10), target_font


def _w1_context(value):
    """差異報告只列首個差點前後各 20 字；報告仍屬案件內容。"""
    if value is None:
        return "[無]"
    if not isinstance(value, str):
        return repr(value)
    return value


def _w1_difference_context(expected, actual):
    """回傳 expected/actual 第一個差異附近的 20 字上下文。"""
    expected_text = _w1_context(expected)
    actual_text = _w1_context(actual)
    if not isinstance(expected, str) or not isinstance(actual, str):
        return expected_text, actual_text
    common = 0
    for old, new in zip(expected, actual):
        if old != new:
            break
        common += 1
    start = max(common - 20, 0)
    return expected[start:common + 20], actual[start:common + 20]


def _w1_codepoints(value):
    if value is None:
        return "[無]"
    if not isinstance(value, str):
        return " ".join(f"U+{ord(char):04X}" for char in repr(value))
    return " ".join(f"U+{ord(char):04X}" for char in value)


def _w1_table_cell(value):
    """Markdown table 的 PII 字串要保留，但不得破壞表格。"""
    return value.replace("|", "\\|").replace("\n", "\\n")


def _w1_assertion_markdown(char_assert, result, *, strict, accept_delta, accepted):
    """設計見 docs/DESIGN.md。"""
    lines = [
        "## W1 字元級內容斷言（正文＋正文內表格）\n",
        "- **本節含 old/new 案件文字，請勿公開。**",
        f"- 模式：{'strict' if strict else 'report-only（預設）'}",
        "- scope：`word/document.xml#body`（含 body 內 table；header/footer/註腳不在 W1 放行範圍）",
        "- before：長度 {}，SHA-256 `{}`".format(
            char_assert.snapshot_text_length(result.before),
            char_assert.snapshot_sha256(result.before),
        ),
        "- after：長度 {}，SHA-256 `{}`".format(
            char_assert.snapshot_text_length(result.actual),
            char_assert.snapshot_sha256(result.actual),
        ),
        "- ledger event：{} 筆（均由實際 mutation site 產生）".format(len(result.events)),
    ]
    if result.events:
        lines.extend([
            "",
            "### 已授權細粒度 ledger events\n",
            "| 類型 | 段落序號 | old | new |",
            "| --- | ---: | --- | --- |",
        ])
        for event in result.events:
            lines.append(
                "| {} | {} | {} | {} |".format(
                    event.kind,
                    event.paragraph_index + 1,
                    _w1_table_cell(event.old),
                    _w1_table_cell(event.new),
                )
            )

    if result.differences:
        delta_sha = char_assert.delta_sha256(result.differences)
        lines.extend([
            "",
            "### 未解釋差異（每筆均未獲全域豁免）\n",
            f"- 未解釋差異：{len(result.differences)} 筆",
            f"- 差異摘要 SHA-256：`{delta_sha}`",
            "| 類型 | story | 段落序號 | expected 前後 20 字 | actual 前後 20 字 | expected 碼點 | actual 碼點 |",
            "| --- | --- | ---: | --- | --- | --- | --- |",
        ])
        for difference in result.differences:
            old_context, new_context = _w1_difference_context(
                difference.expected, difference.actual
            )
            index = "-" if difference.paragraph_index is None else str(difference.paragraph_index + 1)
            lines.append(
                "| {} | {} | {} | {} | {} | {} | {} |".format(
                    difference.kind,
                    _w1_table_cell(difference.story),
                    index,
                    _w1_table_cell(old_context),
                    _w1_table_cell(new_context),
                    _w1_table_cell(_w1_codepoints(difference.expected)),
                    _w1_table_cell(_w1_codepoints(difference.actual)),
                )
            )
        if accepted:
            lines.append(f"- strict 放行紀錄：接受 `--accept-delta {delta_sha}`。")
        elif strict:
            lines.append(
                "- strict 裁決：**BLOCKED**；未寫最終 DOCX。放行須重跑並帶 "
                f"`--accept-delta {delta_sha}`。"
            )
        else:
            lines.append("- report-only 裁決：**WARNING**；已保留輸出供人工收斂，尚未放行 strict。")
    else:
        lines.extend(["", "### 未解釋差異\n", "- 0 筆（PASS）。"])
        if accept_delta:
            lines.append("- 提供的 `--accept-delta` 未使用：本次沒有未解釋差異。")
    return "\n".join(lines) + "\n"


def _w1_existing_footer_warning(before_snapshot):
    """W1 尚未驗 footer；先把既有非空白 footer 明確交給人工確認。"""
    entries = []
    for story, paragraphs in before_snapshot.items():
        if story.startswith("word/footer"):
            text = "".join(paragraphs).strip()
            if text:
                entries.append((story, text))
    return entries


def _w1_temp_output_path(output_path):
    destination = os.path.abspath(os.fspath(output_path))
    directory = os.path.dirname(destination) or "."
    stem, suffix = os.path.splitext(os.path.basename(destination))
    fd, temporary = tempfile.mkstemp(prefix=f".{stem}.w1-", suffix=suffix, dir=directory)
    os.close(fd)
    return temporary


# ============================================================
# Main
# ============================================================

def _same_path(a, b):
    """同一檔案（含符號連結、大小寫不分的檔案系統）。"""
    a, b = os.fspath(a), os.fspath(b)
    if os.path.exists(a) and os.path.exists(b):
        return os.path.samefile(a, b)
    return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))


def format_brief(input_path, output_path=None, report_path=None, keep_empty=False,
                 profile=None, add_profile_page_footer=True, layout_char_width=None,
                 punct_fix=True, assert_strict=False, accept_delta=None,
                 w1_result_sink=None, header_pad_hint=None, header_skip_hint=None):
    """主函數：讀取→格式化→儲存。"""
    if not assert_strict and os.environ.get("BRIEF_FORMAT_STRICT_ASSERT") == "1":
        assert_strict = True
    # 必須在 Document() 與任何 mutator 之前處理：python-docx 對 w:ins 等
    # 容器不是保真操作。偵測到修訂時，docx_safety 只讀來源、以 XML 產生已
    # 接受修訂副本及強制摘要，後續整形只會讀寫副本鏈上的新檔。
    source_path = os.path.abspath(os.fspath(input_path))
    accepted = accept_all_revisions(source_path)
    working_path = os.fspath(accepted.clean_copy_path) if accepted else source_path
    if accepted:
        print_revision_notice(accepted, stream=sys.stdout)

    # W1 必須在 Document() 與任何 mutator 前，從 OOXML 取得 body＋body table
    # snapshot。local import 避免 W0 的 char_assert -> format_brief 規則表依賴形成
    # module 載入循環。
    import char_assert
    w1_policy = char_assert.ReplayPolicy(
        remove_invisible=False,
        normalize_punctuation=False,
        fix_typos=TYPO_AUTOFIX,
    )
    try:
        before_snapshot = char_assert.snapshot_docx(working_path)
    except char_assert.SnapshotError as exc:
        raise CharAssertionBlocked(f"W1 無法建立 before OOXML snapshot：{exc}") from exc
    doc = Document(working_path)
    try:
        w1_ledger = char_assert.BodyAssertionLedger(
            before_snapshot,
            doc.element.body.iter(qn('w:p')),
            w1_policy,
        )
    except char_assert.LedgerError as exc:
        raise CharAssertionBlocked(f"W1 無法建立 paragraph ledger：{exc}") from exc
    filename = os.path.basename(source_path)
    profile_name, profile_config = resolve_profile(profile)
    target_font = profile_config.get("font_name", FONT_NAME)
    if layout_char_width is None:
        layout_char_width = CHAR_W
    log = ChangeLog()

    # 格式化順序（重要！）
    clean_doc_defaults(doc, log)            # 1. 清理有害 docDefaults
    set_normal_style(doc, log, font_name=target_font)  # 2. Normal style
    set_east_asian_lang(doc, log)           # 2a. styles 東亞語言 zh-TW（避頭點）
    set_section_properties(doc, log)        # 3. A4 + 邊距；移除邊框/行號/格線
    remove_empty_paragraphs(doc, log, keep_empty, assertion_ledger=w1_ledger)
    set_paragraph_line_spacing(doc, log, profile_config)  # 5. profile 固定行距
    set_body_left_alignment(doc, log)       # 6. 全文靠左（核心）
    format_title(doc, log, profile_config) # 7. profile 書狀名稱格式
    format_header_block(doc, log, layout_char_width=layout_char_width,
                        punct_fix=punct_fix, assertion_ledger=w1_ledger,
                        pad_hint=header_pad_hint, font_name=target_font,
                        skip_hint=header_skip_hint)  # 8. 狀頭欄位
    fix_numbered_paragraph_indent(doc, log) # 9. 五層標題縮排（手動編號）
    adjust_decimal_numpr_indent(doc, log)   # 9.5 自動編號數字層加深
    format_runs(doc, log, font_name=target_font)  # 10. 字體（字級尊重原稿）
    format_evidence_block(doc, log, layout_char_width=layout_char_width)  # 11. 證據欄
    format_ending_block(doc, log, layout_char_width=layout_char_width,
                        punct_fix=punct_fix, assertion_ledger=w1_ledger,
                        font_name=target_font)    # 12. 狀尾
    check_header_table(doc, log)            # 13. 表格版狀頭警告
    fix_typos(doc, log)                     # 14. 錯字
    if add_profile_page_footer and profile_config["page_number"]["start"] is not None:
        add_page_footer(doc, profile_config)
        page_config = profile_config["page_number"]
        log.add_change("頁碼", "頁碼設為{}、起始 {}".format(
            page_config["alignment"], page_config["start"]))

    if output_path is None:
        base, ext = os.path.splitext(working_path)
        output_path = f"{base}_formatted{ext}"
    if report_path is None:
        base = os.path.splitext(working_path)[0]
        report_path = f"{base}_排版報告.md"
    # 不論呼叫端是否手動指定 -o，都不能讓 format 通道寫回原始 DOCX。
    if _same_path(output_path, source_path):
        raise DocxSafetyError(f"拒絕寫回原始 DOCX：{source_path}")
    if _same_path(report_path, source_path):
        raise DocxSafetyError(f"拒絕以報告覆寫原始 DOCX：{source_path}")
    if os.path.abspath(os.fspath(output_path)) == os.path.abspath(os.fspath(report_path)):
        raise DocxSafetyError("輸出 DOCX 與排版報告不可使用同一路徑")
    if accepted:
        protected_sidecars = {
            os.path.abspath(os.fspath(accepted.clean_copy_path)),
            os.path.abspath(os.fspath(accepted.summary_report_path)),
        }
        if os.path.abspath(os.fspath(output_path)) in protected_sidecars:
            raise DocxSafetyError("拒絕以排版輸出覆寫已接受修訂副本或修訂摘要")
        if os.path.abspath(os.fspath(report_path)) in protected_sidecars:
            raise DocxSafetyError("拒絕以排版報告覆寫已接受修訂副本或修訂摘要")
        log.add_change(
            "追蹤修訂淨化",
            "偵測到 {} 筆修訂；已先使用已接受修訂副本 {}（摘要：{}），原檔未修改。".format(
                accepted.revision_count, accepted.clean_copy_path, accepted.summary_report_path,
            ),
        )

    existing_footers = _w1_existing_footer_warning(before_snapshot)
    for story, _text in existing_footers:
        log.add_warning(
            "頁尾",
            f"偵測到既有非空白 footer（{story}）；W1 僅驗正文，人工 footer 不得視為已放行，請人工確認。",
        )

    # strict 的零產出條件要求：先存同目錄 temporary DOCX、重新由磁碟讀 OOXML
    # 驗證；只有 PASS、report-only 或摘要精確放行後才原子替換最終檔名。
    temporary_output = _w1_temp_output_path(output_path)
    promoted = False
    try:
        doc.save(temporary_output)
        try:
            after_snapshot = char_assert.snapshot_docx(temporary_output)
            w1_result = w1_ledger.verify(after_snapshot)
        except (char_assert.SnapshotError, char_assert.LedgerError) as exc:
            raise CharAssertionBlocked(f"W1 無法驗證存檔後 OOXML：{exc}") from exc

        if w1_result_sink is not None:
            w1_result_sink(w1_result)

        delta_sha = (
            char_assert.delta_sha256(w1_result.differences)
            if w1_result.differences else None
        )
        accepted_delta = bool(
            assert_strict and delta_sha and accept_delta
            and hmac.compare_digest(str(accept_delta), delta_sha)
        )
        if w1_result.differences:
            log.add_warning(
                "W1 字元級斷言",
                "偵測到 {} 筆未解釋差異（SHA-256：{}）。".format(
                    len(w1_result.differences), delta_sha
                ),
            )

        report = log.to_markdown(filename) + "\n" + _w1_assertion_markdown(
            char_assert,
            w1_result,
            strict=assert_strict,
            accept_delta=accept_delta,
            accepted=accepted_delta,
        )
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write(report)

        if w1_result.differences and assert_strict and not accepted_delta:
            raise CharAssertionBlocked(
                "W1 strict 已擋下 {} 筆未解釋差異；未寫最終 DOCX。"
                "請先檢閱案件內報告 {}，確認後以 --accept-delta {} 重跑。".format(
                    len(w1_result.differences), report_path, delta_sha
                )
            )

        os.replace(temporary_output, output_path)
        promoted = True
    finally:
        if not promoted and os.path.exists(temporary_output):
            os.unlink(temporary_output)

    print(f"格式化完成：{output_path}")
    if profile_name != DEFAULT_PROFILE:
        print(f"排版 profile：{profile_name}")
    print(f"排版報告：{report_path}")
    print(f"  已套用 {len(log.changes)} 項格式變更")
    print(f"  {len(log.warnings)} 項需人工確認")
    print(f"  修正 {len(log.typos_fixed)} 處錯字")
    print(f"  {len(log.typos_suspect)} 項疑似問題")
    if w1_result.differences:
        print(
            "WARNING: W1 字元級斷言發現 {} 筆未解釋差異（SHA-256：{}）；{}".format(
                len(w1_result.differences),
                delta_sha,
                "已以 strict 摘要放行" if assert_strict else "report-only 已保留輸出",
            ),
            file=sys.stderr,
        )

    return output_path, report_path


def main():
    parser = argparse.ArgumentParser(description="台灣訴訟書狀統一排版格式化工具 V5")
    parser.add_argument("input", help="待格式化的 DOCX 檔案路徑")
    parser.add_argument("-o", "--output", help="格式化後的 DOCX 輸出路徑")
    parser.add_argument("--report", help="排版報告輸出路徑")
    parser.add_argument("--keep-empty", action="store_true",
                        help="保留內文空白段落（預設會全部移除）")
    parser.add_argument("--profile", choices=["cons"],
                        help="排版 profile；cons＝憲訴（25pt exact／狀名20pt／頁碼置中起始1）")
    parser.add_argument("--assert-strict", action="store_true",
                        help="W1 字元級斷言 strict：未解釋差異時零最終輸出")
    parser.add_argument("--accept-delta", metavar="SHA256",
                        help="strict 模式僅接受本次逐差異摘要 SHA-256；不可作全域豁免")
    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"ERROR: File not found: {args.input}")
        sys.exit(1)

    try:
        format_brief(args.input, args.output, args.report, keep_empty=args.keep_empty,
                     profile=args.profile, assert_strict=args.assert_strict,
                     accept_delta=args.accept_delta)
    except DocxSafetyError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
