#!/usr/bin/env python3
"""用法：
    python3 build_brief.py <input.md|txt> [-o out.docx] [--report r.md]
                           [--no-footer] [--allow-pending] [--profile=cons] [--livelist]
                           [--allow-renumber] [--template 同案前狀.docx] [--allow-id]
                           [--no-redpen-rules]
"""

import argparse
import copy
from dataclasses import dataclass
import hmac
import os
import re
import sys
import tempfile
from contextlib import nullcontext
from pathlib import Path
import shlex
import shutil

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)
import format_brief as fb  # noqa: E402

from docx import Document

import char_assert

import mirror_map as mm
import extract_brief as eb
import party_lint
import header_tail_rules as HTR
try:
    import hanzi_lint
except Exception:
    hanzi_lint = None
from build_normalization import INVISIBLE_RE, normalize_build_line, normalize_punct


# ============================================================
# 分類（第 1 段）
# ============================================================

# 章節標題詞庫（V4 RE_SECTION_TITLE 移植＋刑事詞擴充；D8：命中且無編號前綴 → 粗體置中）。
# 🔴 優先序＝狀尾（TAIL）＞章節標題：整行「證據／附件／證物」由 is_ending_line 先判為
# 狀尾證據欄標題（證據欄排在狀尾），故不列入本詞庫；「附表」保留為章節標題
# （表格標題置中），與附件行為刻意分歧。
SECTION_TITLE_RE = re.compile(
    r'^(訴之聲明|事實及理由|事實與理由|聲[　 ]*明|理[　 ]*由|'
    r'附[　 ]*表|犯罪事實及證據|犯罪事實|'
    r'訴訟標的|爭點整理|不爭執事項|爭執事項|'
    r'聲請調查證據|程序事項|實體事項|結[　 ]*論|'
    r'陳述意見|答辯聲明|上訴聲明|反訴聲明|抗告意旨|'
    r'答辯理由|上訴理由|聲請理由|抗告理由|'
    r'補充理由|辯護意旨|辯護要旨|辯論意旨)$'
)

SIG_LINE_RE = re.compile(r'^(具狀人|撰狀人|法定代理人|訴訟代理人|選任辯護人|辯護人|複代理人)')

AGENT_ROLE_RE = re.compile(
    r'^\s*(?:' + '|'.join(sorted(fb.MAIN_ROLES, key=len, reverse=True)) + r')?'
    r'((?:共同)?(?:訴訟代理人|選任辯護人|辯護人|複代理人|告訴代理人|法定代理人|送達代收人))'
    r'\s*[：:　\s]\s*(.+)$')

class ExtractControlParseError(ValueError):
    """extract_brief 控制註解不符合封閉 grammar，不能安全略過。"""


# extract_brief.py 的中繼資料不是通用 HTML；build 只消費這一種精確語言。
# 重要：這些控制行必須在任何 strip／標點正規化／分類之前剝除，否則它們會變成
# 可見正文，或被 normalize_punct 改寫後再也無法辨識。
_EXTRACT_LIKE_RE = re.compile(r'<!--\s*extract\s*:', re.IGNORECASE)
_EXTRACT_PARAGRAPH_ID_RE = re.compile(r'(?:p\d{4,}(?:#[0-9A-Fa-f]{8})?|_mir_p\d{4,})\Z')
_EXTRACT_TABLE_ID_RE = re.compile(r't\d{4,}\Z')
_EXTRACT_TEXTBOX_ID_RE = re.compile(r'x\d{4,}\Z')
_EXTRACT_POSITIVE_INT_RE = re.compile(r'[1-9]\d*\Z')
_EXTRACT_NUM_RE = re.compile(r'\d+\.\d+\Z')
_EXTRACT_STYLE_RE = re.compile(r'[^\s<>]+\Z')


def _parse_extract_source(first, tokens, index):
    """驗證 extractor 的遞迴 source grammar，回傳下一個未消費 token 索引。

    source ::= body | table=<id> r=<n> c=<n> |
                textbox=<id> parent=<source>
    這正是 _Extractor._walk_container() 目前可輸出的 context 形式；不能用
    「見到 HTML comment 就略過」取代，避免吞掉使用者手寫內容或未知版本控制資料。
    """
    if first == 'body':
        return index
    if _EXTRACT_TABLE_ID_RE.fullmatch(first.removeprefix('table=')) and first.startswith('table='):
        if index + 1 >= len(tokens):
            raise ExtractControlParseError('table source 缺少 r/c')
        r_token, c_token = tokens[index:index + 2]
        if not (r_token.startswith('r=') and c_token.startswith('c=')
                and _EXTRACT_POSITIVE_INT_RE.fullmatch(r_token[2:])
                and _EXTRACT_POSITIVE_INT_RE.fullmatch(c_token[2:])):
            raise ExtractControlParseError('table source 的 r/c 格式不合法')
        return index + 2
    if _EXTRACT_TEXTBOX_ID_RE.fullmatch(first.removeprefix('textbox=')) and first.startswith('textbox='):
        if index >= len(tokens) or not tokens[index].startswith('parent='):
            raise ExtractControlParseError('textbox source 缺少 parent')
        return _parse_extract_source(tokens[index][len('parent='):], tokens, index + 1)
    raise ExtractControlParseError(f'未知 source={first!r}')


def _parse_extract_control_line(line):
    """嚴格辨識 extract_brief.py 輸出的單一控制行。

    回傳 True 代表可安全剝除；一般文字（包括一般 HTML comment）回傳 False。
    任何看似 extract 控制行卻不符合既定 grammar 的內容都丟例外，採 fail-loud。
    """
    if not _EXTRACT_LIKE_RE.search(line):
        return False
    prefix, suffix = '<!-- extract: ', ' -->'
    if not (line.startswith(prefix) and line.endswith(suffix)):
        raise ExtractControlParseError('類 extract 註解不是 extract_brief.py 的精確輸出格式')
    payload = line[len(prefix):-len(suffix)]
    if not payload or payload != payload.strip() or '  ' in payload:
        raise ExtractControlParseError('extract 控制註解含不允許的空白格式')
    tokens = payload.split(' ')

    if tokens[0].startswith('anchor='):
        if (len(tokens) < 2 or not _EXTRACT_PARAGRAPH_ID_RE.fullmatch(tokens[0][len('anchor='):])
                or not tokens[1].startswith('source=')):
            raise ExtractControlParseError('anchor 註解缺少合法 anchor 或 source')
        index = _parse_extract_source(tokens[1][len('source='):], tokens, 2)
        if index < len(tokens) and tokens[index].startswith('num='):
            if not _EXTRACT_NUM_RE.fullmatch(tokens[index][len('num='):]):
                raise ExtractControlParseError('anchor 註解的 num 格式不合法')
            index += 1
        if index < len(tokens) and tokens[index].startswith('style='):
            if not _EXTRACT_STYLE_RE.fullmatch(tokens[index][len('style='):]):
                raise ExtractControlParseError('anchor 註解的 style 格式不合法')
            index += 1
        if index != len(tokens):
            raise ExtractControlParseError('anchor 註解含未知鍵或鍵序')
        return True

    if tokens[0].startswith('table='):
        table_id = tokens[0][len('table='):]
        if not _EXTRACT_TABLE_ID_RE.fullmatch(table_id):
            raise ExtractControlParseError('table 註解的 ID 格式不合法')
        if len(tokens) == 2 and tokens[1] == 'end':
            return True
        if len(tokens) >= 4 and tokens[1].startswith('source='):
            index = _parse_extract_source(tokens[1][len('source='):], tokens, 2)
            if index == len(tokens) - 2 and tokens[index:index + 2] == ['start;', 'structure=protected']:
                return True
        if (len(tokens) == 3 and tokens[1].startswith('r=') and tokens[2].startswith('c=')
                and _EXTRACT_POSITIVE_INT_RE.fullmatch(tokens[1][2:])
                and _EXTRACT_POSITIVE_INT_RE.fullmatch(tokens[2][2:])):
            return True
        raise ExtractControlParseError('table 註解不符合已知 start/cell/end grammar')

    if tokens[0].startswith('textbox='):
        textbox_id = tokens[0][len('textbox='):]
        if not _EXTRACT_TEXTBOX_ID_RE.fullmatch(textbox_id):
            raise ExtractControlParseError('textbox 註解的 ID 格式不合法')
        if len(tokens) == 2 and tokens[1] == 'end':
            return True
        if len(tokens) >= 3 and tokens[1].startswith('parent='):
            index = _parse_extract_source(tokens[1][len('parent='):], tokens, 2)
            if index == len(tokens) - 2 and tokens[index:index + 2] == ['start;', 'structure=protected']:
                return True
        raise ExtractControlParseError('textbox 註解不符合已知 start/end grammar')

    raise ExtractControlParseError('extract 控制註解缺少已知類型（anchor/table/textbox）')


def strip_extract_controls(raw_lines):
    """在任何內容處理前剝除已驗證的 extractor 控制行，回傳 (lines, count)。"""
    kept = []
    stripped = 0
    for line_number, line in enumerate(raw_lines, start=1):
        try:
            is_control = _parse_extract_control_line(line)
        except ExtractControlParseError as exc:
            raise ExtractControlParseError(f'第 {line_number} 行：{exc}') from exc
        if is_control:
            stripped += 1
        else:
            kept.append(line)
    return kept, stripped


def extract_anchor_bindings(raw_lines):
    """取回 extract anchor 與其下一個可見 MD 段落的對位。"""
    bindings = []
    pending_anchor = None
    for line_number, raw in enumerate(raw_lines, start=1):
        try:
            is_control = _parse_extract_control_line(raw)
        except ExtractControlParseError as exc:
            raise ExtractControlParseError(f'第 {line_number} 行：{exc}') from exc
        if is_control:
            prefix = '<!-- extract: anchor='
            if raw.startswith(prefix):
                pending_anchor = raw[len(prefix):].split(' ', 1)[0]
            continue
        visible = INVISIBLE_RE.sub('', raw).strip()
        if visible:
            bindings.append(pending_anchor if eb.is_mirror_bookmark(pending_anchor) else None)
            pending_anchor = None
    return bindings


HEADING_NUM_START = {
    'L1_major': 0, 'L2_mid': 280,
    'L3_sub': fb.HEADING_LEVELS['L3_sub'][1],
    'L4_num': fb.HEADING_LEVELS['L4_num'][1],
    'L5_paren': fb.HEADING_LEVELS['L5_paren'][1],
}
# 備援（理論上 BODY:<level> 必有前導標題；防禦深度用層級文字起點近似值）
BODY_FOLLOW_FALLBACK = {name: left for name, (_pat, left, _h, _t) in fb.HEADING_LEVELS.items()}


def _label_width(text, level_name):
    """計算編號標籤實寬（twips）：全形 CHAR_W、半形 CHAR_W//2；
    標籤後緊接的空白（半形/全形）計入，使折行對齊空白後的正文起點。"""
    pat = fb.HEADING_LEVELS[level_name][0]
    m = pat.match(text)
    if not m:
        return None
    label = m.group(0)
    rest = text[len(label):]
    for ch in rest:
        if ch in (' ', '　'):
            label += ch
        else:
            break
    w = 0
    for ch in label:
        w += fb.CHAR_W if ord(ch) > 0xFF else fb.CHAR_W // 2
    return w


def heading_hit(t):
    """設計見 docs/DESIGN.md。"""
    for name, (pat, _l, _h, _t2) in fb.HEADING_LEVELS.items():
        if pat.match(t):
            if name == 'L4_num':
                m = re.match(r'^(\d+)[\.、](\d?)', t)
                if m and (m.group(2) or int(m.group(1)) >= 100):
                    return None
            return name
    return None


def classify_lines(lines, label_rows=()):
    """逐行分類。回傳 (roles, notes)：
    roles 與 lines 等長：HEADER / SECTION / HEADING:<name> / BODY:<name|none> / TAIL
    notes＝分類期警告（狀尾疑誤、全篇無正文等）。"""
    strips = [fb._strip_all_space(x) for x in lines]
    n = len(lines)
    roles = []
    notes = []
    in_header = True
    in_tail = False
    cur_level = None

    _L1_VARIANT_PAT = re.compile(r'^[壹貳參肆伍陸柒捌玖拾]{1,4}[、．.]')

    def _furniture_scan_ok(i):
        """設計見 docs/DESIGN.md。"""
        for s in strips[i + 1:]:
            s2 = s.replace('\xa0', '')
            if _L1_VARIANT_PAT.match(s2):
                return False
            if any(c in s2 for c in "。！？"):
                return False
            if len(s2) > 30:
                return False
        return True

    def tail_confirmed(i, t):
        """設計見 docs/DESIGN.md。"""
        if not t.startswith('中華民國'):
            return True

        near_end = n - i <= 7
        sig_line_hit = any(SIG_LINE_RE.match(w) for w in strips[i + 1:i + 7])
        third_branch_hit = any(
            fb.is_signature_tail_evidence(raw) for raw in lines[i + 1:i + 7])

        if not (near_end or sig_line_hit or third_branch_hit):
            return False

        if not _furniture_scan_ok(i):
            branches = []
            if near_end:
                branches.append("近文末（餘 ≤7 行）")
            if sig_line_hit:
                branches.append("標準簽名行（SIG_LINE_RE）")
            if third_branch_hit:
                branches.append("共同○○人簽名佐證")
            notes.append(
                f"第 {i + 1} 行候選日期斷尾經 {'／'.join(branches)} 命中，"
                "但其後出現正文家具特徵（L1 標題變體／句末標點／長度逾 30 字），"
                "家具掃描終局閘否決，本行判非狀尾，請人工確認狀尾位置無誤。")
            return False

        if third_branch_hit and not near_end and not sig_line_hit:
            notes.append(
                f"第 {i + 1} 行日期斷尾係以「共同○○人」簽名佐證判定，非近文末"
                "亦無標準簽名行佐證，請人工確認狀尾位置無誤。")

        return True

    for i, raw in enumerate(lines):
        t = strips[i]

        if in_tail:
            roles.append("TAIL")
            continue

        if in_header:
            if i in label_rows:  # 狀頭長標籤拆成的行，不拿去比對章節標題
                roles.append("HEADER")
                continue
            if fb.OPENING_PAT.match(t):
                in_header = False
                roles.append("HEADER")  # 開頭句本身屬狀頭尾端
                continue
            if heading_hit(t) or SECTION_TITLE_RE.match(t):
                in_header = False  # 無開頭句的書狀：見標題即入正文
            else:
                roles.append("HEADER")
                continue

        # 正文區：先判狀尾（with 日期佐證），再判章節標題／編號標題
        if fb.is_ending_line(t) and tail_confirmed(i, t):
            in_tail = True
            roles.append("TAIL")
            continue
        if SECTION_TITLE_RE.match(t):
            roles.append("SECTION")
            cur_level = None
            continue
        hit = heading_hit(t)
        if hit:
            roles.append(f"HEADING:{hit}")
            cur_level = hit
            continue
        roles.append(f"BODY:{cur_level or 'none'}")

    if not any(r.startswith(("HEADING", "SECTION", "BODY")) for r in roles):
        notes.append("全篇未辨識出正文（無開頭句、無編號標題、無章節標題）——"
                     "合成層未套任何版面，請人工確認來源格式")
    for i, r in enumerate(roles):
        if r == "TAIL" and heading_hit(strips[i]) and not fb.is_ending_line(strips[i]):
            notes.append(f"狀尾區出現編號標題「{lines[i][:20]}」（第 {i + 1} 行）——"
                         "疑狀尾判定過早，該行之後未套正文版面，請人工確認")
            break
    return roles, notes


# ============================================================
# 頁碼 footer（第 3 段；format_brief 共用實作）
# ============================================================

def add_page_footer(doc, profile=None):
    """保留 build 通道的公開 helper，頁碼規格統一委派給 format_brief。"""
    _profile_name, profile_config = fb.resolve_profile(profile)
    fb.add_page_footer(doc, profile_config)


def set_build_font_size(para, font_size_pt):
    """為 build 產出的單一段落明確寫入字級。"""
    for run in para.runs:
        run.font.size = fb.Pt(font_size_pt)


def set_build_body_font_size(para, profile_config):
    """為純文字／MD 建狀的非狀名、非日期段落寫入 profile 固定字級。

    這是 build 三段式的合成後製專屬行為：來源為零格式 docx，沒有可尊重的
    原稿字級。不可從 format_brief 呼叫，避免違反 docx 整形通道「字級尊重原稿」鐵律。
    """
    body_font_size_pt = profile_config["build"]["body_font_size_pt"]
    set_build_font_size(para, body_font_size_pt)


def is_ending_date_line(text):
    """僅辨識狀尾日期行；與 format_ending_block 的防誤判長度門檻一致。"""
    text_ns = fb._strip_all_space(text)
    return (len(text_ns) <= 16 and "中華民國" in text_ns
            and "年" in text_ns and "月" in text_ns and "日" in text_ns)


@dataclass(frozen=True)
class BuildAssertionResult:
    """W2 一次存檔後的 raw-MD→OOXML 內容驗證結果。"""

    stage: str
    before: char_assert.Snapshot
    expected: char_assert.Snapshot
    actual: char_assert.Snapshot
    formatter_events: tuple[char_assert.LedgerEvent, ...]
    differences: tuple[char_assert.SnapshotDifference, ...]
    livelist_events: tuple["LiveListLabelEvent", ...] = ()


@dataclass(frozen=True)
class LiveListLabelEvent:
    """apply_numbering 已先驗證後才實際剝除的死編號文字。"""

    paragraph_index: int
    old: str
    new: str
    allow_renumber: bool


def _build_replay_policy(*, punct_fix: bool) -> char_assert.ReplayPolicy:
    """build 只重放已列舉的三種隱形字元、五種標點與 W1 錯字規則。"""

    return char_assert.ReplayPolicy(
        remove_invisible=True,
        normalize_punctuation=punct_fix,
        fix_typos=fb.TYPO_AUTOFIX,
    )


def _build_expected_snapshot(
    raw_before: char_assert.Snapshot,
    formatter_result: char_assert.BodyAssertionResult,
    *,
    punct_fix: bool,
) -> char_assert.Snapshot:
    """把 raw MD 純重放與 W1 ledger 組合；build 不重發 formatter event。"""

    build_policy = _build_replay_policy(punct_fix=punct_fix)
    pure_expected = char_assert.replay_snapshot(raw_before, build_policy)
    formatter_pure_expected = char_assert.replay_snapshot(
        formatter_result.before,
        char_assert.ReplayPolicy(
            remove_invisible=False,
            normalize_punctuation=False,
            fix_typos=fb.TYPO_AUTOFIX,
        ),
    )
    input_differences = char_assert.compare_snapshots(
        char_assert.visible_body_scope(pure_expected),
        char_assert.visible_body_scope(formatter_pure_expected),
    )
    if input_differences:
        raise fb.CharAssertionBlocked(
            "W2 raw MD 與 W1 formatter before 無法以同一純函式重放對位（{} 筆差異）。"
            .format(len(input_differences))
        )
    return char_assert.visible_body_scope(char_assert.apply_ledger_events(
        pure_expected, formatter_result.events, build_policy
    ))


def _verify_build_snapshot(
    stage: str,
    raw_before: char_assert.Snapshot,
    expected: char_assert.Snapshot,
    output_path: str | Path,
    formatter_events: tuple[char_assert.LedgerEvent, ...],
    *,
    livelist_events: tuple[LiveListLabelEvent, ...] = (),
) -> BuildAssertionResult:
    """只從存檔後 OOXML 讀 after；驗證器絕不呼叫任何內容 mutator。"""

    try:
        actual = char_assert.visible_body_scope(char_assert.snapshot_docx(output_path))
    except char_assert.SnapshotError as exc:
        raise fb.CharAssertionBlocked(f"W2 無法建立 {stage} 的 after OOXML snapshot：{exc}") from exc
    return BuildAssertionResult(
        stage=stage,
        before=raw_before,
        expected=expected,
        actual=actual,
        formatter_events=formatter_events,
        differences=char_assert.compare_snapshots(expected, actual),
        livelist_events=livelist_events,
    )


class LiveListPrecheckMismatch(Exception):
    """    攜帶完整計畫，供呼叫端 write_build_report 複用
    apply_numbering._write_numbering_report 產出同格式報告區段。不繼承
    apply_numbering.RenumberingMismatchError，避免在模組層對 apply_numbering
    產生新的 import 依賴（apply_numbering.py 在模組層 `import build_brief as
    bb`，若 build_brief.py 模組層也 import apply_numbering 會循環引入；維持
    現狀『函式內 lazy import』的既有慣例）。
"""

    def __init__(self, message, *, plan, mismatches, notes, used_num_ids,
                 domain_errors=()):
        super().__init__(message)
        self.plan = plan
        self.mismatches = mismatches
        self.notes = notes
        self.used_num_ids = used_num_ids
        self.domain_errors = domain_errors


def _render_livelist_mismatch_section(input_path, mismatch: "LiveListPrecheckMismatch") -> str:
    """複用 apply_numbering._write_numbering_report 產生同格式段落，供併入 build 報告。

    刻意複用既有函式而非重寫措辭，保證『同格式』字面一致，不引入第二套
    用語漂移風險。"""

    import apply_numbering as an

    fd, tmp_report = tempfile.mkstemp(prefix=".livelist-precheck-", suffix=".md")
    os.close(fd)
    try:
        an._write_numbering_report(
            input_path, tmp_report, mismatch.plan, mismatch.mismatches,
            mismatch.notes, mismatch.used_num_ids, blocked=True,
            domain_errors=tuple(mismatch.domain_errors),
        )
        with open(tmp_report, encoding="utf-8") as f:
            return f.read()
    finally:
        try:
            os.unlink(tmp_report)
        except OSError:
            pass


def _livelist_expected_snapshot(
    output_path: str | Path,
    expected: char_assert.Snapshot,
    *,
    allow_renumber: bool,
) -> tuple[char_assert.Snapshot, tuple[LiveListLabelEvent, ...]]:
    """以 apply_numbering 的唯讀預檢計畫投影其唯一可見文字改寫。

    LiveList 自己負責「死編號與生成編號」的一對一預檢；W2 只接受該計畫中
    實際會剝除的段首字，並於 apply 後再以 OOXML 快照確認沒有額外字元變動。
    """

    import apply_numbering as an

    document = Document(output_path)
    plan, mismatches, notes, used_num_ids, domain_errors = an._numbering_plan(document)
    if domain_errors:
        raise LiveListPrecheckMismatch(
            f"LiveList 預檢有 {len(domain_errors)} 筆標題數超出台式數字安全網值域"
            f"（1–{an._TW_COUNTING_DOMAIN_MAX}）；--allow-renumber 不適用，"
            "拒絕建立 W2 label event。",
            plan=plan, mismatches=mismatches, notes=notes,
            used_num_ids=used_num_ids, domain_errors=domain_errors,
        )
    if mismatches and not allow_renumber:
        # 正式 apply 也會拒絕；提早拒絕可確保 W2 不把未驗證的標籤列入 expected。
        raise LiveListPrecheckMismatch(
            f"LiveList 預檢有 {len(mismatches)} 筆編號不一致，拒絕建立 W2 label event。",
            plan=plan, mismatches=mismatches, notes=notes,
            used_num_ids=used_num_ids, domain_errors=domain_errors,
        )
    values = list(expected[char_assert.DOCUMENT_BODY_STORY])
    paragraphs = list(document.paragraphs)
    if len(values) != len(paragraphs):
        raise fb.CharAssertionBlocked(
            "W2 LiveList 只支援 build 的頂層正文段落；OOXML snapshot 與 paragraph 對位失敗。"
        )
    event_rows: list[LiveListLabelEvent] = []
    for entry in plan:
        paragraph = entry["para"]
        index = next(
            (i for i, candidate in enumerate(paragraphs)
             if candidate._element is paragraph._element),
            None,
        )
        if index is None:
            raise fb.CharAssertionBlocked("W2 無法對位 LiveList 預檢段落。")
        old = char_assert.canonicalize_paragraph(paragraph.text)
        if values[index] != old:
            raise fb.CharAssertionBlocked(
                f"W2 LiveList 第 {index + 1} 段不是既有 build expected，拒絕記帳。"
            )
        replacement = char_assert.canonicalize_paragraph(
            paragraph.text[entry["remove_len"]:]
        )
        values[index] = replacement
        event_rows.append(LiveListLabelEvent(
            paragraph_index=index,
            old=old,
            new=replacement,
            allow_renumber=bool(mismatches and allow_renumber),
        ))
    projected = dict(expected)
    projected[char_assert.DOCUMENT_BODY_STORY] = values
    return projected, tuple(event_rows)


def _w2_codepoints(value: object) -> str:
    if value is None:
        return "-"
    if not isinstance(value, str):
        return " ".join(f"U+{ord(char):04X}" for char in repr(value))
    return " ".join(f"U+{ord(char):04X}" for char in value)


def _w2_context(value: object) -> str:
    if value is None:
        return "-"
    value = str(value)
    return value if len(value) <= 40 else value[:20] + "…" + value[-20:]


def _w2_assertion_markdown(
    results: list[BuildAssertionResult], *, strict: bool, accept_delta: str | None
) -> str:
    """案件內 build 報告的 W2 收斂證據（內容可含 PII，不得外送）。"""

    lines = [
        "## W2 字元級內容斷言（raw MD → build 全鏈）\n",
        "- **本節含 old/new 案件文字，請勿公開。**",
        f"- 模式：{'strict' if strict else 'report-only（預設）'}",
        "- canonicalization：唯一採 `char_assert.canonicalize_paragraph`；after 一律為存檔後 OOXML `w:t` 快照。",
        "- event 所有權：build 只重放 raw MD 的封閉規則；formatter 的 W1 mutation-site ledger 原樣複用、不重發；LiveList 僅以其唯讀預檢計畫建立段首標籤剝除 event。",
    ]
    for result in results:
        delta = char_assert.delta_sha256(result.differences) if result.differences else None
        accepted = bool(
            strict and delta and accept_delta
            and hmac.compare_digest(str(accept_delta), delta)
        )
        lines.extend([
            "",
            f"### {result.stage}\n",
            "- before：長度 {}，SHA-256 `{}`".format(
                char_assert.snapshot_text_length(result.before),
                char_assert.snapshot_sha256(result.before),
            ),
            "- expected：長度 {}，SHA-256 `{}`".format(
                char_assert.snapshot_text_length(result.expected),
                char_assert.snapshot_sha256(result.expected),
            ),
            "- after：長度 {}，SHA-256 `{}`".format(
                char_assert.snapshot_text_length(result.actual),
                char_assert.snapshot_sha256(result.actual),
            ),
            f"- formatter ledger event：{len(result.formatter_events)} 筆（W1 擁有；build 未重複計算）",
            f"- LiveList label event：{len(result.livelist_events)} 筆（apply_numbering 擁有）",
        ])
        if result.differences:
            lines.extend([
                f"- 未解釋差異：{len(result.differences)} 筆",
                f"- 差異摘要 SHA-256：`{delta}`",
                "| 類型 | story | 段落序號 | expected 前後 20 字 | actual 前後 20 字 | expected 碼點 | actual 碼點 |",
                "| --- | --- | ---: | --- | --- | --- | --- |",
            ])
            for difference in result.differences:
                index = "-" if difference.paragraph_index is None else str(difference.paragraph_index + 1)
                lines.append("| {} | {} | {} | {} | {} | {} | {} |".format(
                    difference.kind,
                    str(difference.story).replace("|", "\\\\|"),
                    index,
                    _w2_context(difference.expected).replace("|", "\\\\|"),
                    _w2_context(difference.actual).replace("|", "\\\\|"),
                    _w2_codepoints(difference.expected).replace("|", "\\\\|"),
                    _w2_codepoints(difference.actual).replace("|", "\\\\|"),
                ))
            lines.append(
                "- strict 裁決：{}。".format(
                    f"接受 `--accept-delta {delta}` 放行" if accepted
                    else ("**BLOCKED**；未寫最終 DOCX" if strict else "report-only WARNING；保留輸出供人工收斂")
                )
            )
        else:
            lines.append("- 未解釋差異：0 筆（PASS）。")
    return "\n".join(lines) + "\n"


def _strict_build_assertion_allows(
    result: BuildAssertionResult, *, strict: bool, accept_delta: str | None
) -> bool:
    if not result.differences or not strict:
        return True
    delta = char_assert.delta_sha256(result.differences)
    return bool(accept_delta and hmac.compare_digest(str(accept_delta), delta))


def _w2_stage_output_path(output_path: str | Path) -> str:
    """在最終檔同目錄建立 W2 staging 名稱，strict 失敗時不占用最終檔名。"""

    destination = Path(output_path).resolve()
    fd, temporary = tempfile.mkstemp(
        prefix=f".{destination.stem}.w2-", suffix=destination.suffix, dir=destination.parent
    )
    os.close(fd)
    return temporary






# ============================================================
# 主流程
# ============================================================

def build_brief(input_path, output_path=None, report_path=None,
                footer=True, allow_pending=False, punct_fix=True, profile=None,
                assert_strict=False, accept_delta=None, livelist=False,
                allow_renumber=False, our_party=None,
                redpen_rules=False, allow_id=False, template=None, text_edits=True):
    """設計見 docs/DESIGN.md。"""
    if not assert_strict and os.environ.get("BRIEF_FORMAT_STRICT_ASSERT") == "1":
        assert_strict = True
    profile_name, profile_config = fb.resolve_profile(profile)
    profile_config = copy.deepcopy(profile_config)
    tpl_prof = None
    if template:
        raise NotImplementedError("開源版尚未提供沿用前狀樣板的功能")
    with open(input_path, encoding='utf-8') as f:
        source_raw_lines = f.read().splitlines()
    # 這一步必須早於 invisible/strip/標點正規化與一切內容分類；extract 的控制
    # 註解一旦先被標點正規化，`<!-- extract:` 就會變成無法辨識的可見本文。
    try:
        line_anchors = extract_anchor_bindings(source_raw_lines)
        raw_lines, n_extract_controls = strip_extract_controls(source_raw_lines)
    except ExtractControlParseError as exc:
        print(f"ERROR: extract 控制註解無法安全解析，拒絕 build：{exc}")
        sys.exit(2)
    lines = []
    raw_visible_lines = []
    lead_pads = []
    n_punct = 0
    for raw_line in raw_lines:
        ln, c = normalize_build_line(raw_line, punct_fix=punct_fix)
        if not ln:
            continue
        n_punct += c
        raw_visible_lines.append(raw_line)
        lines.append(ln)
        m = re.match(r'^[ 　]+', INVISIBLE_RE.sub('', raw_line))
        lead_pads.append(m.group(0) if m else "")
    if len(line_anchors) != len(lines):
        print("ERROR: extract anchor 與可見段落數不一致，拒絕 build 以免 bookmark 錯位。")
        sys.exit(2)
    if not lines:
        print("ERROR: 輸入檔沒有內容")
        sys.exit(1)

    roles, warnings = classify_lines(lines)

    law_notes = []
    law_suppressed = []
    row_tags = {}
    law_criminal = False
    if redpen_rules:
        pre_rows = [HTR.Row(lines[i], raw_visible_lines[i], lead_pads[i], line_anchors[i])
                    for i in range(len(lines))]
        pre = HTR.preprocess(pre_rows, roles, allow_id=allow_id, text_edits=text_edits)
        law_notes, law_suppressed, law_criminal = pre.notes, pre.suppressed, pre.criminal
        if text_edits and pre.changed:
            lines = [r.line for r in pre.rows]
            raw_visible_lines = [r.raw for r in pre.rows]
            lead_pads = [r.pad for r in pre.rows]
            line_anchors = [r.anchor for r in pre.rows]
            row_tags = {i: r.tag for i, r in enumerate(pre.rows) if r.tag}
            roles, warnings = classify_lines(lines, row_tags)

    # E′ 步驟 4：狀頭「我方列前」preflight 警告（唯讀、永不阻擋 build）。
    # party_lint.build_preflight() 自身已全包 try/except 不 raise，這裡再包一層
    # 是雙保險：即使該函式契約被未來改動打破，也不能拖垮 build 主流程。
    try:
        warnings.extend(party_lint.build_preflight(raw_lines, our_party or [], input_path))
    except Exception:
        warnings.append("我方列前：無法判定（preflight 內部錯誤）")

    try:
        if hanzi_lint is not None:
            warnings.extend(hanzi_lint.build_preflight(raw_lines, input_path))
        else:
            warnings.append("繁簡檢查：模組未載入（hanzi_lint 缺檔）——本次未檢查，請人工確認")
    except Exception:
        warnings.append("繁簡檢查：無法判定（preflight 內部錯誤）")

    # 方言檢查
    pending = [ln for ln in lines if "[待填]" in ln]
    for ln in pending:
        warnings.append(f"[待填] 佔位未補：{ln[:40]}")
    for i, ln in enumerate(lines):
        if roles[i] != "HEADER":
            continue
        m = AGENT_ROLE_RE.match(ln)
        if m:
            persons = [seg for seg in re.split(r'[、,，及/／]', m.group(2))
                       if len(fb._strip_all_space(seg)) >= 2]
            if len(persons) >= 2:
                warnings.append(f"多位代理人擠同一行（慣例一人一行、續行自動對齊值欄）：{ln[:40]}")

    if pending and not allow_pending:
        print(f"🔴 擋下 build：{len(pending)} 處 [待填] 佔位未補（六類重大資訊禁猜）。")
        for ln in pending[:5]:
            print(f"   - {ln[:50]}")
        print("   補齊後重跑；確要帶佔位出草稿請加 --allow-pending。")
        sys.exit(3)


    base = os.path.splitext(input_path)[0]
    if output_path is None:
        output_path = base + ".docx"
    if report_path is None:
        report_path = base + "_build報告.md"

    raw_before_snapshot = char_assert.snapshot_from_paragraphs(raw_visible_lines)
    staged_output = _w2_stage_output_path(output_path)

    # 第 1 段：零格式 docx
    tmp = tempfile.mkdtemp(prefix="build_brief_")
    plain = os.path.join(tmp, "plain.docx")
    try:
        d = Document()
        for ln in lines:
            d.add_paragraph(ln)
        d.save(plain)
    except Exception:
        shutil.rmtree(tmp, ignore_errors=True)
        raise

    header_pad_hint = {i: fb._strip_all_space(ln) for i, ln in enumerate(lines)
                       if lead_pads[i] and roles[i] == "HEADER"}
    header_skip_hint = {i: fb._strip_all_space(lines[i]) for i, tg in row_tags.items()
                        if roles[i] == "HEADER"}

    pass_report = os.path.join(tmp, "pass_report.md")
    build_font_size_pt = profile_config["build"]["body_font_size_pt"]
    build_char_width = fb.char_width_for_font_size(build_font_size_pt)
    formatter_results = []

    def receive_w1_result(result):
        formatter_results.append(result)

    try:
        fb.format_brief(plain, staged_output, pass_report, profile=profile,
                        add_profile_page_footer=False, layout_char_width=build_char_width,
                        punct_fix=punct_fix, w1_result_sink=receive_w1_result,
                        header_pad_hint=header_pad_hint, header_skip_hint=header_skip_hint)
        with open(pass_report, encoding='utf-8') as f:
            pass_md = f.read()
    except Exception:
        if os.path.exists(staged_output):
            os.unlink(staged_output)
        raise
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if len(formatter_results) != 1:
        if os.path.exists(staged_output):
            os.unlink(staged_output)
        raise fb.CharAssertionBlocked("W2 未收到唯一的 W1 formatter ledger 結果，拒絕繼續 build。")
    formatter_result = formatter_results[0]

    # 第 3 段：合成層後製
    doc = Document(staged_output)
    if len(doc.paragraphs) != len(lines):
        partial = re.sub(r'\.docx$', '', output_path) + "_partial.docx"
        os.replace(staged_output, partial)
        print(f"ERROR: 整形後段落數 {len(doc.paragraphs)} 與來源行數 {len(lines)} 不符，"
              f"合成層中止。半成品已改名 {os.path.basename(partial)}（未套體文字縮排／章節標題／頁碼）")
        sys.exit(2)

    n_body = n_body_sized = n_heading_sized = n_section = 0
    n_header_sized = n_tail_sized = n_date_sized = 0
    follow_left = None  # 最近一個編號標題的「文字起點」（body 跟隨對象）
    for para, role in zip(doc.paragraphs, roles):
        text_ns = fb._strip_all_space(para.text)
        if (role == "HEADER" and len(text_ns) <= 20 and fb.is_brief_name(text_ns)
                and not fb.OPENING_PAT.match(text_ns)):
            continue
        if is_ending_date_line(para.text):
            set_build_font_size(para, profile_config["build"]["ending_date_font_size_pt"])
            n_date_sized += 1
            continue
        set_build_body_font_size(para, profile_config)
        if role == "HEADER":
            n_header_sized += 1
        elif role == "TAIL":
            n_tail_sized += 1
        if role.startswith("HEADING:"):
            n_heading_sized += 1
            name = role.split(":", 1)[1]
            w = _label_width(fb._strip_all_space(para.text) and para.text.strip(), name)
            if w:
                left = HEADING_NUM_START[name] + w
                fb._set_indent(para._element, left_val=left, hanging_val=w)
                follow_left = left
            else:
                _pat, left, hang, _tpos = fb.HEADING_LEVELS[name]
                if hang > 0:
                    fb._set_indent(para._element, left_val=left, hanging_val=hang)
                else:
                    fb._set_indent(para._element, left_val=left)
                follow_left = left
            continue
        if role == "SECTION":
            fb._set_jc(para, 'center')
            fb._set_indent(para._element, left_val=0, first_line_val=0)
            fb._set_space_before(para, "120")
            fb._keep_heading_with_next(para._element, para.text.strip())
            for run in para.runs:
                run.font.bold = True
                run.font.name = profile_config.get("font_name", fb.FONT_NAME)
            n_section += 1
        elif role.startswith("BODY:"):
            # T1：建狀來源沒有原稿字級，未帶編號體文字已於迴圈入口依 profile 明確寫入。
            n_body_sized += 1
            if role != "BODY:none":
                level = role.split(":", 1)[1]
                left = follow_left if follow_left is not None else BODY_FOLLOW_FALLBACK[level]
                fb._set_indent(para._element, left_val=left, first_line_val=0)
                n_body += 1

    if redpen_rules:
        body_pt = float(profile_config["build"]["body_font_size_pt"])
        header_pt = float((tpl_prof or {}).get("header_size") or body_pt)
        tail_left = fb.SIGNATURE_INDENT_LEFT
        cont_em = 6.0
        if tpl_prof:
            if tpl_prof.get("tail_start_em") is not None:
                tail_left = round((float(tpl_prof["tail_start_em"]) + 6.0) * body_pt * 20)
            if tpl_prof.get("cont_em"):
                cont_em = float(tpl_prof["cont_em"])
        sect = doc.sections[0]
        text_width_tw = (sect.page_width - sect.left_margin - sect.right_margin) / 635.0
        HTR.postprocess(doc, roles, row_tags, body_pt=body_pt, header_pt=header_pt,
                         text_width_tw=text_width_tw, tail_left=tail_left, cont_em=cont_em,
                         notes=law_notes)
        if tpl_prof:
            HTR.apply_template_sizes(doc, roles, title_pt=tpl_prof.get("title_size"),
                                      date_pt=tpl_prof.get("date_size"))

    if footer:
        add_page_footer(doc, profile=profile)
    n_mirror_bookmarks = 0
    # 僅受控 extract 曾給出 `_mir_pNNNN` 時回寫；純文字新稿仍由 mirror mode
    # 成功後的 capture_current_map 植入，避免無鏡像需求的舊 build 改動 DOCX metadata。
    if any(anchor is not None for anchor in line_anchors):
        try:
            n_mirror_bookmarks = eb.apply_mirror_bookmarks(doc, line_anchors)
        except eb.BookmarkError as exc:
            print(f"ERROR: mirror bookmark 無法安全回寫，拒絕 build：{exc}")
            sys.exit(2)
    doc.save(staged_output)

    def write_build_report(assertion_results, livelist_precheck_mismatch=None,
                            livelist_mismatch_source_path=None):
        """即使 strict 擋下最終檔，也留下可重算的案件內差異報告。"""
        md = ["# 書狀 build 報告（三段式：parse → 整形 pass → 合成層後製）\n",
              f"- 來源：{os.path.basename(input_path)}（{len(lines)} 段）",
              f"- extract 控制註解：已嚴格驗證並剝除 {n_extract_controls} 行（在標點正規化前）",
              f"- mirror bookmark：回寫／新植入 {n_mirror_bookmarks} 個（不改可見文字）",
              f"- 章節標題（粗體置中）：{n_section} 段",
              f"- 體文字跟隨層級縮排：{n_body} 段",
              "- build 全狀內容字級：{}pt（明確寫入狀頭 {} 段、無編號章節 {} 段、"
              "未編號正文 {} 段、帶編號標題 {} 段、狀尾 {} 段；狀名與日期行依 profile 例外）".format(
                  profile_config["build"]["body_font_size_pt"], n_header_sized, n_section,
                  n_body_sized, n_heading_sized, n_tail_sized),
              "- 日期行：{}pt 粗體（build 明示 {} 段；civil＝20pt，cons＝14pt 硬性）".format(
                  profile_config["build"]["ending_date_font_size_pt"], n_date_sized),
              f"- 頁碼 footer：{'已加入（第 X 頁，共 Y 頁）' if footer else '略過（--no-footer）'}",
              f"- 標點正規化：{n_punct} 處半形→全形（千分位／時間不動；句點不動）" if punct_fix
              else "- 標點正規化：略過（--no-punct-fix）",
              ""]
        if profile_name != fb.DEFAULT_PROFILE:
            md.insert(2, f"- 排版 profile：{profile_name}")
        if warnings:
            md.append("## 檢查警告（請人工確認）\n")
            md += [f"- {w}" for w in warnings]
            md.append("")
        if redpen_rules:
            md.append("## 狀頭狀尾規則\n")
            md.append(f"- 規則層：開啟｜文字編修：{'開啟' if text_edits else '關閉（只列建議，不改你的文字）'}"
                      + (f"｜樣板：{os.path.basename(template)}" if template else "")
                      + ("｜身分證統編：保留（--allow-id）" if allow_id else ""))
            if law_criminal:
                md.append("- 判定為刑事書狀，依刑事版面排列")
            for code, msg in law_notes:
                md.append(f"- [{code}] {msg}")
            for code, msg in law_suppressed:
                md.append(f"- [{code}] 【建議，未改】{msg}")
            if not law_notes and not law_suppressed:
                md.append("- 沒有需要編修的項目")
            md.append("")
        md.append("---\n\n## 整形 pass 報告\n")
        md.append(pass_md)
        md.append(_w2_assertion_markdown(
            assertion_results, strict=assert_strict, accept_delta=accept_delta
        ))
        if livelist_precheck_mismatch is not None:
            md.append("\n---\n\n## LiveList 唯讀預檢報告（apply_numbering 同格式）\n")
            md.append(_render_livelist_mismatch_section(
                livelist_mismatch_source_path
                if livelist_mismatch_source_path is not None else staged_output,
                livelist_precheck_mismatch,
            ))
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write("\n".join(md))

    results: list[BuildAssertionResult] = []
    try:
        expected = _build_expected_snapshot(
            raw_before_snapshot, formatter_result, punct_fix=punct_fix
        )
        first_result = _verify_build_snapshot(
            "build_brief() 最終 doc.save() 後",
            raw_before_snapshot,
            expected,
            staged_output,
            formatter_result.events,
        )
        results.append(first_result)
        if not _strict_build_assertion_allows(
            first_result, strict=assert_strict, accept_delta=accept_delta
        ):
            write_build_report(results)
            delta = char_assert.delta_sha256(first_result.differences)
            raise fb.CharAssertionBlocked(
                "W2 strict 已擋下 {} 筆未解釋差異；未寫最終 DOCX。"
                "請先檢閱案件內報告 {}，確認後以 --accept-delta {} 重跑。".format(
                    len(first_result.differences), report_path, delta
                )
            )

        if livelist:
            import apply_numbering as an
            livelist_report = os.path.splitext(report_path)[0] + "_LiveList報告.md"
            try:
                projected, livelist_events = _livelist_expected_snapshot(
                    staged_output, expected, allow_renumber=allow_renumber
                )
            except LiveListPrecheckMismatch as precheck_exc:
                partial = _partial_output_path(output_path)
                if os.path.exists(staged_output):
                    os.replace(staged_output, partial)
                write_build_report(results, livelist_precheck_mismatch=precheck_exc,
                                   livelist_mismatch_source_path=partial)
                raise an.RenumberingMismatchError(str(precheck_exc)) from precheck_exc
            try:
                an.apply_numbering(
                    staged_output, staged_output, livelist_report, allow_renumber=allow_renumber
                )
            except an.RenumberingMismatchError:
                partial = _partial_output_path(output_path)
                if os.path.exists(staged_output):
                    os.replace(staged_output, partial)
                write_build_report(results)
                raise
            second_result = _verify_build_snapshot(
                "apply_numbering 後再驗",
                raw_before_snapshot,
                projected,
                staged_output,
                formatter_result.events,
                livelist_events=livelist_events,
            )
            results.append(second_result)
            if not _strict_build_assertion_allows(
                second_result, strict=assert_strict, accept_delta=accept_delta
            ):
                write_build_report(results)
                delta = char_assert.delta_sha256(second_result.differences)
                raise fb.CharAssertionBlocked(
                    "W2 strict 已擋下 LiveList 後 {} 筆未解釋差異；未寫最終 DOCX。"
                    "請先檢閱案件內報告 {}，確認後以 --accept-delta {} 重跑。".format(
                        len(second_result.differences), report_path, delta
                    )
                )

        write_build_report(results)
        os.replace(staged_output, output_path)
    except Exception:
        if os.path.exists(staged_output):
            os.unlink(staged_output)
        raise

    print(f"build 完成：{output_path}")
    print(f"build 報告：{report_path}")
    if warnings:
        print(f"  ⚠️ 檢查警告 {len(warnings)} 項（見報告）")
    return output_path, report_path


def _partial_output_path(output_path):
    """回傳不覆蓋既有半成品的 ``*_partial.docx`` 類路徑。"""
    output = Path(output_path)
    candidate = output.with_name(output.stem + "_partial" + output.suffix)
    sequence = 2
    while candidate.exists():
        candidate = output.with_name(output.stem + f"_partial_{sequence}" + output.suffix)
        sequence += 1
    return candidate


def _capture_mirror_map_or_demote(md_path, output_path, case_id, expect, *, punct_fix):
    """map 裁決失敗時撤下最終檔名，留下可檢視但不會被誤用的半成品。"""
    try:
        return mm.capture_current_map(md_path, output_path, case_id, expect, punct_fix=punct_fix)
    except mm.MirrorError as exc:
        output = Path(output_path)
        partial = _partial_output_path(output)
        try:
            if output.exists():
                os.replace(output, partial)
        except OSError as move_exc:
            raise mm.MirrorBlocked(
                f"建立 map.json 裁決失敗，且無法把最終 DOCX 撤為半成品：{move_exc}；"
                f"原始裁決錯誤：{exc}"
            ) from move_exc
        restore = "mv {} {}".format(shlex.quote(str(partial)), shlex.quote(str(output)))
        continue_command = (
            "python3 {} extract {} -o {} --case-id {} --expect {}".format(
                shlex.quote(str(Path(__file__).with_name("mirror_map.py"))),
                shlex.quote(str(output)), shlex.quote(str(md_path)),
                shlex.quote(case_id), shlex.quote(expect),
            )
        )
        raise mm.MirrorBlocked(
            "建立 map.json 裁決失敗；未建立 map.json，最終檔名 DOCX 已撤為半成品：{}。"
            "請先人工裁決可見文字；若要以此 DOCX 為準，先執行：{}；再執行：{}。"
            "原始裁決錯誤：{}".format(partial, restore, continue_command, exc)
        ) from exc


def main():
    ap = argparse.ArgumentParser(description="書狀 build 三段式：純文字/MD → Word（黃金套版）")
    ap.add_argument("input", help="純文字或 MD 檔（一行＝一段，空行忽略）")
    ap.add_argument("-o", "--output", help="輸出 docx 路徑")
    ap.add_argument("--report", help="build 報告路徑")
    ap.add_argument("--no-footer", action="store_true", help="不加頁碼 footer")
    ap.add_argument("--allow-pending", action="store_true",
                    help="允許 [待填] 佔位仍出草稿（預設擋 build）")
    ap.add_argument("--no-punct-fix", action="store_true",
                    help="不做半形→全形標點正規化")
    ap.add_argument("--profile", choices=["cons"],
                    help="排版 profile；cons＝憲訴（25pt exact／狀名14pt粗體／頁碼置中起始1）")
    ap.add_argument("--livelist", action="store_true",
                    help="產出後套黃金項目編號模板（死編號→Word 原生多層自動編號；定稿末端用）")
    ap.add_argument("--allow-renumber", action="store_true",
                    help="僅搭配 --livelist：明示允許原死編號與自動編號不一致時仍輸出（仍記警告）")
    ap.add_argument("--assert-strict", action="store_true",
                    help="W2 字元級斷言 strict：未解釋差異時零最終 DOCX 輸出")
    ap.add_argument("--accept-delta", metavar="SHA256",
                    help="strict 模式僅接受本次逐差異摘要 SHA-256；不可作全域豁免")
    ap.add_argument("--case-id", help="鏡像案件識別碼；須與 map.json 精確一致")
    ap.add_argument("--expect", help="當事人字串；須與 map.json 精確一致")
    ap.add_argument("--template", metavar="前狀.docx",
                    help="同案最近一份已遞書狀，套用其書狀名稱／狀頭／正文／日期字級、"
                         "狀頭續行縮排、狀尾具狀人縮排")
    ap.add_argument("--allow-id", action="store_true",
                    help="保留狀頭的身分證統一編號／統一編號列（預設拿掉）")
    ap.add_argument("--no-redpen-rules", action="store_true",
                    help="關閉狀頭狀尾規則層")
    ap.add_argument("--our-party", action="append", default=[],
                    help="我方姓名或統編，可重複；僅供我方列前 preflight 警告，與 --expect 完全無關")
    args = ap.parse_args()
    if not os.path.exists(args.input):
        print(f"ERROR: 找不到輸入檔 {args.input}")
        sys.exit(1)
    if args.allow_renumber and not args.livelist:
        ap.error("--allow-renumber 僅可搭配 --livelist")
    if bool(args.case_id) != bool(args.expect):
        ap.error("--case-id 與 --expect 必須同時提供（防串台驗證）")

    # args.output 未指定時，build 的既有預設就是 MD 同 basename 的 docx；在進入裁決前
    # 先具體化，才能驗證 MD／DOCX／map 的三者同目錄同 basename。
    requested_output = args.output or os.path.splitext(args.input)[0] + ".docx"
    mirror_mode = bool(args.case_id)
    punct_fix = not args.no_punct_fix
    if mirror_mode and punct_fix and mm.recorded_punct_fix(args.input) is False:
        # extract 建立的 map 記錄「不做標點正規化」（DOCX 原樣對位）。未明示旗標時
        # 沿用 map 的政策，否則照 extract→build 的流程必定被政策不一致擋下。
        punct_fix = False
        print("沿用 map.json 記錄的標點政策：本鏡像不做標點正規化（等同 --no-punct-fix）。")
    if mirror_mode:
        try:
            decision = mm.prepare_build(args.input, requested_output, args.case_id, args.expect,
                                        punct_fix=punct_fix)
        except mm.MirrorError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 2
        print(mm.describe_decision(decision))
        if decision.action == "no-op":
            return 0
        if decision.action.startswith("block"):
            return 2
        lock_context = mm.word_lock(requested_output)
    else:
        output_exists = os.path.exists(requested_output)
        map_exists = mm.map_path_for(args.input).exists()
        if output_exists or map_exists:
            print("ERROR: 已存在 DOCX 或 map.json 的工作稿必須提供 --case-id 與 --expect；"
                  "請走 鏡像裁決，不能以舊模式繞過。", file=sys.stderr)
            return 2
        lock_context = nullcontext()

    try:
        with lock_context:
            if mirror_mode:
                recheck = mm.prepare_build(args.input, requested_output, args.case_id, args.expect,
                                           punct_fix=punct_fix)
                if (recheck.action, recheck.md_hashes, recheck.docx_hashes) != (
                        decision.action, decision.md_hashes, decision.docx_hashes):
                    raise mm.MirrorBlocked(
                        "取得 Word 鎖後重新裁決，結果與取鎖前不同（期間 DOCX 或 MD 被修改）；"
                        "未寫入任何檔案，請重新執行。"
                        + mm.describe_decision(recheck)
                    )
            out, _rep = build_brief(args.input, requested_output, args.report,
                                    footer=not args.no_footer, allow_pending=args.allow_pending,
                                    punct_fix=punct_fix, profile=args.profile,
                                    assert_strict=args.assert_strict,
                                    accept_delta=args.accept_delta,
                                    livelist=args.livelist,
                                    allow_renumber=args.allow_renumber,
                                    our_party=args.our_party,
                                    redpen_rules=not args.no_redpen_rules,
                                    allow_id=args.allow_id, template=args.template,
                                    text_edits=not mirror_mode)
            if mirror_mode:
                map_file = _capture_mirror_map_or_demote(
                    args.input, out, args.case_id, args.expect,
                    punct_fix=punct_fix,
                )
                print(f"map.json 已更新：{map_file}")
    except fb.CharAssertionBlocked as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    except mm.MirrorError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        try:
            import apply_numbering as an
        except ImportError:
            an = None
        if an is not None and isinstance(exc, an.RenumberingMismatchError):
            print(f"ERROR: LiveList 拒絕輸出：{exc}")
            return 4
        raise
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
