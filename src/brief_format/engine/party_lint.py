#!/usr/bin/env python3
"""狀頭「我方列前」唯讀 parser 與 lint（E′ 步驟 2）。

🔴 唯讀鐵律：本模組全程只用唯讀模式開檔、print 報告、以 exit code 表達判定；
禁止任何寫入模式開檔、禁止呼叫 Path 的寫入方法、禁止產生任何輸出檔。

角色表與狀頭邊界一律重用主線 SSOT，不在本模組另立一份：
  - MAIN_ROLES／SUB_ROLES／TAIL_ONLY_SIG_LABELS／_strip_all_space → format_brief
  - classify_lines()（HEADER/SECTION/HEADING/BODY/TAIL 分類，狀頭邊界唯一權威）
    → build_brief
  - 前處理（strip_extract_controls → 逐行 normalize_build_line(punct_fix=True) →
    丟空行）完全比照 build_brief.build_brief()，不自創前處理管線。

用法：
  python3 party_lint.py FILE.md [--our-party 名字或統編]... [--party-manifest PATH] [--json]
  python3 party_lint.py --scan DIR [--json]
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from dataclasses import dataclass, field

import build_brief as bb
import build_normalization as bn
import format_brief as fb

MAIN_ROLES = fb.MAIN_ROLES
SUB_ROLES = fb.SUB_ROLES
TAIL_ONLY_SIG_LABELS = fb.TAIL_ONLY_SIG_LABELS

SUB_ROLES_LINT = list(SUB_ROLES) + ["代理人"]

META_LABELS = {"案號", "股別", "庭期", "案由"}
AFFILIATE_LABELS = {"未成年子女", "子女", "選定當事人"}

_CONTINUATION_PREFIXES = sorted(
    ["設", "地址", "住址", "住居所", "住居", "住", "居所", "送達處所",
     "電話", "傳真", "行動電話", "電子郵件", "Email"],
    key=len, reverse=True,
)
_CONTINUATION_RE = re.compile("^(" + "|".join(_CONTINUATION_PREFIXES) + ")")

_COLON_REQUIRED_LABELS = fb.COLON_REQUIRED_LABELS

# 無冒號行的「已知標籤最長匹配」候選（降冪排序，避免「被上訴人」被「上訴人」搶走）
_ALL_LABEL_KEYWORDS = sorted(
    (set(META_LABELS) | set(MAIN_ROLES) | set(SUB_ROLES_LINT) | set(AFFILIATE_LABELS))
    - _COLON_REQUIRED_LABELS,
    key=len, reverse=True,
)

_MAIN_ALT = "|".join(sorted(MAIN_ROLES, key=len, reverse=True))
_INSTANCE_PREFIX = "(?:一審|二審|三審|原審|第一審|第二審|原)?"
_COMPOUND_FULL_RE = re.compile(rf"^(?P<main>{_MAIN_ALT})即{_INSTANCE_PREFIX}(?:{_MAIN_ALT})$")
_COMPOUND_PREFIX_RE = re.compile(rf"^(?P<main>{_MAIN_ALT})即{_INSTANCE_PREFIX}(?:{_MAIN_ALT})")
_COMPOUND_SUFFIX_RE = re.compile(rf"^即{_INSTANCE_PREFIX}(?:{_MAIN_ALT})$")

_TYPE3_HEAD_RE = re.compile(rf"^(?P<main>{_MAIN_ALT})即$")

_ID8_RE = re.compile(r"統一編號[：:]?\s*(\d{8})")

UNCERTAIN_FIRST_ROLES = {"參加人", "第三人"}


class PartyLintError(Exception):
    """設計見 docs/DESIGN.md。"""

    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code
        self.message = message


def _strip_all_space(text: str) -> str:
    return fb._strip_all_space(text or "")



# 成對標記：粗體 `**`、底線強調 `__`、行內程式碼反引號。
_MD_PAIRED_TOKENS = ("**", "__", "`")


def _strip_md_decoration(line: str) -> str:
    """剝除 markdown 成對裝飾標記，**只**剝 `**`／`__`／反引號。

    本函式的輸出**只作為 `parse_lines()` 內的判定輸入**（`ns`／
    `_split_label_value()`／`_ID8_RE`／`_signer_hint`）；`PartyBlock.lines`
    一律續存未剝的前處理原始行，doctor 的原始 span 才不會失真。
"""
    if not line:
        return line
    out = line
    for tok in _MD_PAIRED_TOKENS:
        out = out.replace(tok, "")
    return out


# 圍欄式程式碼區塊的分隔行（```／```lang／~~~ 不在本範圍）。圍欄是**區塊分隔符**，
# 天生就是「本行不成對、與另一行成對」，與行內成對標記是不同的 markdown 構造。
_MD_FENCE_RE = re.compile(r"^`{3,}[^`]*$")


def _md_unbalanced_marker(line: str) -> str | None:
    """回傳第一個「出現次數為奇數」的 markdown 成對標記；全部成對回 None。"""
    if _MD_FENCE_RE.match(_strip_all_space(line)):
        return None
    for tok in _MD_PAIRED_TOKENS:
        if line.count(tok) % 2:
            return tok
    return None


def has_md_decoration(line: str) -> bool:
    """本行是否帶 markdown 裝飾（含引用行）。party_doctor 的 `E_MD_SOURCE`
    偵測共用本判定，🔴 不在 doctor 端另立第二份定義。"""
    if not line:
        return False
    if any(tok in line for tok in _MD_PAIRED_TOKENS):
        return True
    return _strip_all_space(line).startswith(">")


def _is_quote_line(ns: str) -> bool:
    """`ns` 須為已去裝飾、去空白之字串。"""
    return ns.startswith(">")


def _quote_content(ns: str) -> str:
    """去掉引用行開頭連續的 `>`（markdown 允許 `>>` 巢狀），回傳內文。"""
    return ns.lstrip(">")


def _looks_like_party_line(content: str) -> bool:
    """    只讀、不拋例外：解析不出來一律回 False（交由「未知狀頭行」路徑處理）。
    🔴 「附屬項」（未成年子女等 `AFFILIATE_LABELS`）不算當事人樣式：它不是角色，
    誤納只會把無害的 front-matter 變成 fail-closed。
"""
    if not content:
        return False
    if content.startswith("即"):
        return bool(_COMPOUND_SUFFIX_RE.match(content))
    label, _value, _had_colon = _split_label_value(content)
    if not label:
        return False
    if "即" in label:
        return bool(_COMPOUND_PREFIX_RE.match(label))
    if label in MAIN_ROLES:
        return True
    return bool(_is_sub_role_label(label))


def _split_label_value(line: str) -> tuple[str | None, str, bool]:
    """回傳 (去空白標籤, 原值字串, 是否有冒號)。無法辨識標籤時回 (None, 去空白全值, False)。

    冒號（全形／半形）優先切；無冒號則去空白後以已知標籤最長匹配（startswith）。
    """
    text = line.strip()
    if not text:
        return None, "", False
    for sep in ("：", ":"):
        if sep in text:
            left, right = text.split(sep, 1)
            return _strip_all_space(left) or None, right.strip(), True
    ns = _strip_all_space(text)
    for kw in _ALL_LABEL_KEYWORDS:
        if ns.startswith(kw):
            return kw, ns[len(kw):], False
    return None, ns, False


def _looks_like_person_name(value: str) -> bool:
    """粗判角色值是否帶人名——僅供「開新區塊」邊界判定，不用於姓名比對（比對用 _clean_name）。"""
    v = _strip_all_space(value)
    if not v:
        return False
    v = re.sub(r"(住居所|住|居所)?(均)?(請)?詳卷.*$", "", v)
    while True:
        nv = re.sub(r"[（(][^（）()]*[）)]$", "", v)
        if nv == v:
            break
        v = nv
    return bool(v) and not v.startswith("即")


def _clean_name(value: str) -> str:
    """設計見 docs/DESIGN.md。"""
    v = (value or "").strip()
    v = re.sub(r"(住居所|住|居所)?(均)?(請)?詳卷.*$", "", v)
    while True:
        nv = re.sub(r"[（(][^（）()]*[）)]\s*$", "", v)
        if nv == v:
            break
        v = nv
    return _strip_all_space(v)


def _is_sub_role_label(label: str | None) -> str | None:
    """設計見 docs/DESIGN.md。"""
    if not label:
        return None
    if label in SUB_ROLES_LINT:
        return label
    for kw in sorted(SUB_ROLES_LINT, key=len, reverse=True):
        if label.endswith(kw):
            return kw
    return None


def _try_compound_from_label(label: str) -> tuple[str, str]:
    """label 含「即」時嘗試解析複合歷審角色。成功回 (本審角色, 複合描述)；
    失敗（含「即」卻無法解析，含前後審角色不在 MAIN_ROLES 內）一律 fail-closed（E_COMPOUND）。
    """
    m = _COMPOUND_FULL_RE.fullmatch(label)
    if not m:
        raise PartyLintError("E_COMPOUND", f"複合歷審角色標籤無法解析：「{label}」")
    return m.group("main"), label


# ============================================================
# 資料結構
# ============================================================

@dataclass
class PartyBlock:
    kind: str  # 固定 "party"
    role: str  # 本審角色（比較一律用本審角色）
    compound: str | None = None
    type3: bool = False
    names: list[str] = field(default_factory=list)       # 主角色行的人名（供 our-party 比對）
    affiliates: list[str] = field(default_factory=list)  # 附屬項人名（未成年子女等，僅供顯示）
    ids: list[str] = field(default_factory=list)         # 區塊內抽出的統一編號（8 碼）
    lines: list[tuple[int, str]] = field(default_factory=list)  # (前處理後行號, 原文)

    @property
    def start_line(self):
        return self.lines[0][0] if self.lines else None

    @property
    def end_line(self):
        return self.lines[-1][0] if self.lines else None


@dataclass
class ParseResult:
    blocks: list[PartyBlock]
    notes: list[str]           # build_brief.classify_lines() 的分類期警告
    parse_notes: list[str]     # 本模組的附註（未知行歸屬等，僅供參考不影響判定）
    header_lines: list[str]    # 前處理後、HEADER 範圍內的行（供純度測試核對「不含正文」）
    signer_hint: str | None    # 狀尾具狀人推斷（僅供提示，不作權威判定）


@dataclass
class LintResult:
    verdict: str          # OK / NOT_FIRST / UNCERTAIN
    reason: str
    hits: list[int]        # 命中的 party block 索引（在 [b for b in blocks if kind=="party"] 內）
    exit_code: int


# ============================================================
# 前處理（完全比照 build_brief.build_brief()，不得自創）
# ============================================================

def _preprocess(raw_lines: list[str]) -> list[str]:
    """strip_extract_controls → 逐行 normalize_build_line(punct_fix=True) → 丟空行。"""
    kept, _n = bb.strip_extract_controls(list(raw_lines))
    out: list[str] = []
    for raw in kept:
        ln, _c = bn.normalize_build_line(raw, punct_fix=True)
        if not ln:
            continue
        out.append(ln)
    return out


def _signer_hint(lines: list[str], roles: list[str]) -> str | None:
    """設計見 docs/DESIGN.md。"""
    prefixes = sorted(("具狀人", "撰狀人"), key=len, reverse=True)
    for i, r in enumerate(roles):
        if r != "TAIL":
            continue
        ns = _strip_all_space(_strip_md_decoration(lines[i]))
        for p in prefixes:
            if not ns.startswith(p):
                continue
            v = ns[len(p):].lstrip("：:")
            for role in sorted(MAIN_ROLES, key=len, reverse=True):
                if v.startswith(role):
                    v = v[len(role):]
                    break
            v = _clean_name(v)
            if v:
                return v
    return None


# ============================================================
# Parser（唯讀）
# ============================================================

def parse_lines(raw_lines: list[str]) -> ParseResult:
    """唯讀 parse 狀頭當事人區塊。不修改 raw_lines；重跑須得到相同結果（冪等）。"""
    lines = _preprocess(raw_lines)
    roles, notes = bb.classify_lines(lines)

    boundary_note = next((n for n in notes if "全篇未辨識出正文" in n), None)
    if boundary_note:
        raise PartyLintError("E_BOUNDARY", boundary_note)

    header_idx = [i for i, r in enumerate(roles) if r == "HEADER"]
    if lines and not header_idx:
        raise PartyLintError("E_BOUNDARY", "狀頭範圍為空（全篇無 HEADER 行）")
    header_lines = [lines[i] for i in header_idx]

    blocks: list[PartyBlock] = []
    current: PartyBlock | None = None
    parse_notes: list[str] = []

    def flush():
        nonlocal current
        if current is not None:
            blocks.append(current)
        current = None

    def note_unknown(line_no: int, raw: str):
        """設計見 docs/DESIGN.md。"""
        if current is not None:
            current.lines.append((line_no, raw))
            parse_notes.append(f"未知狀頭行併入當前區塊「{current.role}」（第 {line_no} 行）：{raw[:30]}")
        else:
            parse_notes.append(f"未知狀頭行歸為非當事人段（第 {line_no} 行）：{raw[:30]}")

    # S3：型三 pending head——(頭行行號, 頭行原文, 本審角色)
    pending: tuple[int, str, str] | None = None

    for i in header_idx:
        raw = lines[i]          # 🔴 前處理原始行；一律原樣存進 PartyBlock.lines
        line_no = i + 1

        bad_tok = _md_unbalanced_marker(raw)
        if bad_tok:
            raise PartyLintError(
                "E_MD_UNBALANCED",
                f"狀頭區 markdown 標記「{bad_tok}」不成對（第 {line_no} 行）：「{raw[:40]}」")

        deco = _strip_md_decoration(raw)   # 只供判定，絕不入 PartyBlock.lines
        ns = _strip_all_space(deco)

        if pending is not None:
            head_line_no, head_raw, head_role = pending
            pending = None
            t_label, t_value, _t_had_colon = _split_label_value(deco)
            if t_label not in MAIN_ROLES or not _looks_like_person_name(t_value):
                raise PartyLintError(
                    "E_COMPOUND",
                    f"型三跨兩行複合角色之尾行不是「主角色＋人名」"
                    f"（頭行第 {head_line_no} 行「{head_raw[:20]}」／"
                    f"尾行第 {line_no} 行「{raw[:30]}」）")
            flush()
            current = PartyBlock(
                kind="party", role=head_role,
                compound=f"{head_role}即{t_label}", type3=True)
            current.names = [v.strip() for v in t_value.split("、") if v.strip()]
            current.lines.append((head_line_no, head_raw))
            current.lines.append((line_no, raw))
            continue

        if not ns:
            continue  # normalize 已丟空行；此處防禦性保留

        if _is_quote_line(ns):
            content = _quote_content(ns)
            if _looks_like_party_line(content):
                if current is None and not blocks:
                    parse_notes.append(
                        f"引用行呈當事人樣式但尚無任何當事人區塊，視為編輯 front-matter"
                        f"（第 {line_no} 行）：{raw[:30]}")
                    continue
                raise PartyLintError(
                    "E_MD_QUOTE_PARTY",
                    f"引用行呈當事人樣式且其前已有當事人區塊，狀頭範圍無法判定"
                    f"（第 {line_no} 行）：「{raw[:40]}」")
            note_unknown(line_no, raw)
            continue

        if fb.OPENING_PAT.match(ns):
            flush()
            continue
        if len(ns) <= 20 and fb.is_brief_name(ns):
            flush()
            continue

        # S3-1：型三頭行偵測（整行精確 `^〈本審角色〉即$`）。🔴 必須在下方
        # 「無冒號 + 值以『即』起首」的型一分支之前接手，否則會被判 E_COMPOUND。
        m_type3 = _TYPE3_HEAD_RE.match(ns)
        if m_type3:
            pending = (line_no, raw, m_type3.group("main"))
            continue

        label, value, had_colon = _split_label_value(deco)

        # 兩行式複合角色續行：獨立一行以「即」起首
        if label is None and ns.startswith("即"):
            if current is None:
                raise PartyLintError(
                    "E_ORPHAN_SUB",
                    f"複合角色續行找不到所屬當事人區塊（第 {line_no} 行）：「{raw}」")
            m = _COMPOUND_SUFFIX_RE.match(ns)
            if not m:
                raise PartyLintError(
                    "E_COMPOUND",
                    f"複合歷審角色續行無法解析（第 {line_no} 行）：「{raw}」")
            if not current.compound:
                current.compound = current.role + ns
            current.lines.append((line_no, raw))
            continue

        if label in META_LABELS:
            flush()
            continue

        # 複合歷審角色（只作用於標籤側；值側「即」為商號連寫，不在此觸發）
        eff_label = label
        compound_desc = None
        if label and "即" in label:
            eff_label, compound_desc = _try_compound_from_label(label)
        elif (not had_colon) and label in MAIN_ROLES and value.startswith("即"):
            combined = label + value
            m = _COMPOUND_PREFIX_RE.match(combined)
            if not m:
                raise PartyLintError(
                    "E_COMPOUND",
                    f"複合歷審角色標籤無法解析（第 {line_no} 行）：「{raw}」")
            eff_label = m.group("main")
            compound_desc = combined[:m.end()]
            value = combined[m.end():]

        if eff_label in MAIN_ROLES:
            flush()  # 帶人名／不帶人名皆一律開新區塊，🔴 禁止往回 merge 同角色前塊
            current = PartyBlock(kind="party", role=eff_label, compound=compound_desc)
            if _looks_like_person_name(value):
                current.names = [v.strip() for v in value.split("、") if v.strip()]
            current.lines.append((line_no, raw))
            continue

        if eff_label in AFFILIATE_LABELS:
            if current is None:
                raise PartyLintError(
                    "E_ORPHAN_SUB",
                    f"附屬項找不到所屬當事人區塊（第 {line_no} 行）：「{raw}」")
            current.lines.append((line_no, raw))
            if value.strip():
                current.affiliates.append(value.strip())
            continue

        sub_hit = _is_sub_role_label(eff_label)
        if sub_hit:
            if current is None:
                raise PartyLintError(
                    "E_ORPHAN_SUB",
                    f"附屬角色找不到所屬當事人區塊（第 {line_no} 行）：「{raw}」")
            current.lines.append((line_no, raw))
            continue

        if _CONTINUATION_RE.match(ns):
            if current is None:
                raise PartyLintError(
                    "E_ORPHAN_SUB",
                    f"續行找不到所屬當事人區塊（第 {line_no} 行）：「{raw}」")
            current.lines.append((line_no, raw))
            continue

        note_unknown(line_no, raw)

    # S3：型三頭行落在狀頭最末（沒有可黏合的尾行）→ fail-closed，🔴 不得建立
    # 只有頭行的半截區塊。
    if pending is not None:
        raise PartyLintError(
            "E_COMPOUND",
            f"型三跨兩行複合角色缺尾行（頭行第 {pending[0]} 行「{pending[1][:20]}」"
            "為狀頭最後一行）")

    flush()

    for b in blocks:
        ids: list[str] = []
        for _, raw in b.lines:
            for m in _ID8_RE.finditer(_strip_all_space(_strip_md_decoration(raw))):
                ids.append(m.group(1))
        b.ids = ids

    hint = _signer_hint(lines, roles)
    return ParseResult(blocks=blocks, notes=notes, parse_notes=parse_notes,
                        header_lines=header_lines, signer_hint=hint)



def _matches_party(block: PartyBlock, tokens: list[tuple[str, bool]]) -> bool:
    """tokens：[(清洗後字串, 是否為統編 token)]。禁止子字串比對，一律精確全等。"""
    name_pool = {_clean_name(n) for n in block.names}
    id_pool = set(block.ids)
    for token, is_id in tokens:
        if is_id:
            if token in id_pool:
                return True
        elif token in name_pool:
            return True
    return False


def _block_label(party_blocks: list[PartyBlock], i: int) -> str:
    b = party_blocks[i]
    return f"#{i + 1} {b.compound or b.role}（第{b.start_line}行起）"


def lint_parties(blocks: list[PartyBlock], our_parties: list[str]) -> LintResult:
    """our_parties 需求非空（CLI 層保證；hint 模式不呼叫本函式）。"""
    party_blocks = [b for b in blocks if b.kind == "party"]

    ours_idx: set[int] = set()
    for raw in our_parties:
        cleaned = _clean_name(raw)
        is_id = cleaned.isdigit() and len(cleaned) == 8
        token_hits = [i for i, b in enumerate(party_blocks) if _matches_party(b, [(cleaned, is_id)])]
        if not token_hits:
            raise PartyLintError("E_ZERO_HIT", f"--our-party 「{raw}」未命中任何狀頭當事人區塊")
        if len(token_hits) >= 2:
            detail = "；".join(_block_label(party_blocks, i) for i in token_hits)
            raise PartyLintError("E_MULTI_HIT", f"--our-party 「{raw}」命中多個區塊：{detail}")
        ours_idx.add(token_hits[0])

    hits = sorted(ours_idx)

    for i in hits:
        if party_blocks[i].role in UNCERTAIN_FIRST_ROLES:
            return LintResult(
                "UNCERTAIN",
                f"我方區塊 {_block_label(party_blocks, i)} 本審角色為「{party_blocks[i].role}」，"
                "角色優先序未定義，無法判定順序",
                hits, 3)

    for i in hits:
        if len(party_blocks[i].names) > 1:
            return LintResult(
                "UNCERTAIN",
                f"我方區塊 {_block_label(party_blocks, i)} 主角色行有多個名字（同一行共同訴訟），無法判定順序",
                hits, 3)

    if hits == list(range(len(hits))):
        return LintResult("OK", "我方在第一造（我方區塊為狀頭最前連續前綴）", hits, 0)

    if 0 not in ours_idx:
        first_role = party_blocks[0].role
        if any(party_blocks[i].role == first_role for i in hits):
            return LintResult(
                "UNCERTAIN",
                "我方側疑共同訴訟（第一個當事人區塊本審角色與我方某區塊相同），語義未定，無法判定順序",
                hits, 3)
        return LintResult("NOT_FIRST", "我方不在第一造", hits, 2)

    return LintResult(
        "UNCERTAIN",
        "我方與對造區塊交錯（我方非狀頭最前連續前綴），無法判定順序",
        hits, 3)



MANIFEST_FILENAME = "_party_manifest.json"
MANIFEST_SCHEMA = "party-manifest-v1"
MANIFEST_MAX_UP = 3  # 從 MD 所在目錄起，最多再往上找 3 層（含自身共 4 層）


def _find_manifest(md_path: str) -> str | None:
    """從 `md_path` 所在目錄起向上最多 3 層找 `_party_manifest.json`，取最近一層；
    絕不越過 `$HOME`（含 HOME 本身仍檢查，但不再往上）。找不到回 None。

    Deterministic：純目錄游走＋`os.path.isfile`，不做任何模糊搜尋或萬用字元。
    """
    try:
        d = os.path.dirname(os.path.abspath(md_path)) or "."
    except Exception:
        return None
    home = os.path.abspath(os.path.expanduser("~"))
    hops = 0
    while True:
        candidate = os.path.join(d, MANIFEST_FILENAME)
        if os.path.isfile(candidate):
            return candidate
        if os.path.abspath(d) == home or hops >= MANIFEST_MAX_UP:
            return None
        parent = os.path.dirname(d)
        if parent == d:  # 已到檔案系統根
            return None
        d = parent
        hops += 1


def _load_manifest(path: str) -> list[str]:
    """讀取＋schema 驗證 party manifest。任何不符一律 fail-closed（E_MANIFEST）。"""
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except OSError as exc:
        raise PartyLintError("E_MANIFEST", f"manifest 讀取失敗（{path}）：{exc}")
    except json.JSONDecodeError as exc:
        raise PartyLintError("E_MANIFEST", f"manifest 非合法 JSON（{path}）：{exc}")

    if not isinstance(data, dict) or data.get("schema") != MANIFEST_SCHEMA:
        raise PartyLintError(
            "E_MANIFEST",
            f"manifest schema 不符（{path}）：須為 \"schema\": \"{MANIFEST_SCHEMA}\"")

    parties = data.get("our_parties")
    if (not isinstance(parties, list) or not parties
            or not all(isinstance(p, str) and p.strip() for p in parties)):
        raise PartyLintError(
            "E_MANIFEST", f"manifest our_parties 須為非空字串陣列（{path}）")

    return [p.strip() for p in parties]


def resolve_our_parties(
    md_path: str | None, cli_parties: list[str] | None, manifest_path: str | None = None,
) -> tuple[list[str], str]:
    """我方身分來源解析（party_lint／party_doctor／build_brief 三工具共用唯一入口）。

    回傳 `(effective_parties, source)`，`source ∈ {"manifest", "cli", "none"}`。
"""
    cli_parties = list(cli_parties or [])
    manifest_file = manifest_path or (_find_manifest(md_path) if md_path else None)

    if manifest_file:
        manifest_parties = _load_manifest(manifest_file)
        if cli_parties:
            manifest_cleaned = {_clean_name(p) for p in manifest_parties}
            bad = [t for t in cli_parties if _clean_name(t) not in manifest_cleaned]
            if bad:
                raise PartyLintError(
                    "E_MANIFEST_MISMATCH",
                    f"--our-party {bad} 不在 manifest 我方集合 {manifest_parties}"
                    f"（{manifest_file}）")
        return manifest_parties, "manifest"

    if cli_parties:
        return cli_parties, "cli"
    return [], "none"


# ============================================================
# build preflight（E′ 步驟 4：供 build_brief.py 整合的唯讀警告產生器）
# ============================================================

def build_preflight(
    raw_lines: list[str], our_parties: list[str], source_path: str | None = None,
) -> list[str]:
    """回傳要併入 build warnings 的字串清單。

    `source_path`（E′ 步驟 5 新增，預設 None＝行為與步驟 4 完全相同、向後相容）：
    給定時以它為基準探索 party manifest（`resolve_our_parties()`）；探索到 manifest
    → 走正式判定（措辭標明「依 party manifest」）；manifest 存在但壞掉（schema 錯／
    不合法 JSON／與 CLI 值不符）→ 降級為一條「無法判定（manifest 錯誤：…）」警告，
    **不阻擋**；探索不到 manifest → 退回步驟 4 現行為（`our_parties` 旗標或 hint）。
"""
    parties = list(our_parties or [])
    try:
        if source_path:
            try:
                effective, source = resolve_our_parties(source_path, parties, None)
            except PartyLintError as exc:
                return [f"我方列前：無法判定（manifest 錯誤：{exc.message}）"]
        else:
            effective, source = (parties, "cli") if parties else ([], "none")

        if source in ("manifest", "cli"):
            return _preflight_explicit(raw_lines, effective, via_manifest=(source == "manifest"))
        return _preflight_hint(raw_lines)
    except Exception as exc:  # noqa: BLE001 - 雙保險：任何未預期例外一律降級為警告
        if parties:
            return [f"我方列前：無法判定（preflight 內部錯誤：{type(exc).__name__}: {exc}）"]
        return []


def _preflight_explicit(
    raw_lines: list[str], our_parties: list[str], via_manifest: bool = False,
) -> list[str]:
    """已明示我方（CLI 旗標或 manifest）：NOT_FIRST／UNCERTAIN 各出一條警告，OK 不出聲。"""
    try:
        result = parse_lines(raw_lines)
        lint = lint_parties(result.blocks, our_parties)
    except PartyLintError as exc:
        return [f"我方列前：無法判定（{exc.message}）"]

    tag = "（依 party manifest）" if via_manifest else ""
    if lint.verdict == "OK":
        return []
    if lint.verdict == "NOT_FIRST":
        detail = f"（{lint.reason}）" if lint.reason != "我方不在第一造" else ""
        return [f"我方列前：我方不在第一造{tag}{detail}，可用 party_doctor 產生可覆核 patch"]
    return [f"我方列前：無法判定{tag}（{lint.reason}）"]


def _preflight_hint(raw_lines: list[str]) -> list[str]:
    """未給 --our-party：僅具狀人推斷成功且以推斷值 lint 得到確定 NOT_FIRST 時
    才出一條「（提示）」警告；其餘一律靜默，不干擾既有 build 輸出。"""
    try:
        result = parse_lines(raw_lines)
    except PartyLintError:
        return []
    hint = result.signer_hint
    if not hint:
        return []
    try:
        lint = lint_parties(result.blocks, [hint])
    except PartyLintError:
        return []
    if lint.verdict != "NOT_FIRST":
        return []
    return [f"我方列前：（提示）具狀人推斷我方＝{hint}，{hint} 不在第一造"
            f"（{lint.reason}），可用 party_doctor 產生可覆核 patch"]


# ============================================================
# 報告輸出（stdout only；--json 給機器可讀版）
# ============================================================

def _format_report(result: ParseResult, lint_result: LintResult | None, our_parties: list[str],
                    source_note: str | None = None) -> str:
    out = []
    if source_note:
        out.append(source_note)
    party_blocks = [b for b in result.blocks if b.kind == "party"]
    hits = set(lint_result.hits) if lint_result else set()
    for i, b in enumerate(party_blocks):
        role_disp = b.compound or b.role
        marker = "　←命中" if i in hits else ""
        out.append(f"[{i + 1}] {role_disp}　姓名={b.names}　統編={b.ids}　行 {b.start_line}-{b.end_line}{marker}")
    if lint_result:
        out.append(f"判定：{lint_result.verdict}　理由：{lint_result.reason}")
    if not our_parties and not source_note and result.signer_hint:
        out.append(f"（提示）具狀人推斷我方＝{result.signer_hint}（未給 --our-party，僅供參考，不作權威判定）")
    if result.notes:
        out.append("—— classify_lines 警告 ——")
        out.extend(result.notes)
    if result.parse_notes:
        out.append("—— party_lint 附註 ——")
        out.extend(result.parse_notes)
    return "\n".join(out)


def _to_jsonable(result: ParseResult, lint_result: LintResult | None, our_parties: list[str],
                  source: str | None = None, manifest_path: str | None = None) -> dict:
    party_blocks = [b for b in result.blocks if b.kind == "party"]
    return {
        "blocks": [
            {
                "role": b.role, "compound": b.compound, "names": b.names,
                "ids": b.ids, "start_line": b.start_line, "end_line": b.end_line,
            }
            for b in party_blocks
        ],
        "verdict": lint_result.verdict if lint_result else None,
        "reason": lint_result.reason if lint_result else None,
        "hits": lint_result.hits if lint_result else [],
        "signer_hint": result.signer_hint,
        "notes": result.notes,
        "parse_notes": result.parse_notes,
        "our_parties": our_parties,
        "source": source,
        "manifest_path": manifest_path,
    }


def _emit_error(exc: PartyLintError, as_json: bool) -> None:
    if as_json:
        print(json.dumps({"error_code": exc.code, "message": exc.message}, ensure_ascii=False))
    else:
        print(f"[{exc.code}] {exc.message}", file=sys.stderr)


# ============================================================
# CLI
# ============================================================

class _ArgParser(argparse.ArgumentParser):
    def error(self, message):  # noqa: D401 - argparse 覆寫，統一用法錯誤退出碼
        print(f"用法錯誤：{message}", file=sys.stderr)
        sys.exit(64)


def _build_arg_parser() -> _ArgParser:
    p = _ArgParser(description="狀頭「我方列前」唯讀 parser 與 lint")
    p.add_argument("file", nargs="?", help="狀頭 MD 檔路徑")
    p.add_argument("--our-party", action="append", default=[], help="我方姓名或統編，可重複")
    p.add_argument("--party-manifest", metavar="PATH",
                    help="明示 party manifest 路徑（最高優先；未給則自動探索）")
    p.add_argument("--json", action="store_true", help="輸出機器可讀 JSON")
    p.add_argument("--scan", metavar="DIR", help="走訪 DIR 內 *.md，逐檔探索 manifest；"
                   "有 manifest 者出正式判定，沒有者維持 hint 模式")
    return p


def _run_single(path: str, our_parties: list[str], as_json: bool,
                 manifest_path: str | None = None) -> int:
    try:
        with open(path, encoding="utf-8") as f:
            raw_lines = f.read().splitlines()
    except OSError as exc:
        print(f"讀取檔案失敗：{exc}", file=sys.stderr)
        return 64

    try:
        effective, source = resolve_our_parties(path, our_parties, manifest_path)
    except PartyLintError as exc:
        _emit_error(exc, as_json)
        return 4

    try:
        result = parse_lines(raw_lines)
    except PartyLintError as exc:
        _emit_error(exc, as_json)
        return 4

    if source == "none":
        if as_json:
            print(json.dumps(_to_jsonable(result, None, our_parties, source), ensure_ascii=False, indent=2))
        else:
            print(_format_report(result, None, our_parties))
        return 0

    manifest_file = manifest_path or (_find_manifest(path) if source == "manifest" else None)
    source_note = f"我方來源＝manifest（{manifest_file}）" if source == "manifest" else None

    try:
        lint_result = lint_parties(result.blocks, effective)
    except PartyLintError as exc:
        _emit_error(exc, as_json)
        return 4

    if as_json:
        print(json.dumps(
            _to_jsonable(result, lint_result, effective, source, manifest_file),
            ensure_ascii=False, indent=2))
    else:
        print(_format_report(result, lint_result, effective, source_note))
    return lint_result.exit_code


def _run_scan(directory: str, as_json: bool) -> int:
    if not os.path.isdir(directory):
        print(f"--scan 目錄不存在：{directory}", file=sys.stderr)
        return 64
    rows = []
    for root, _dirs, files in os.walk(directory):
        for fn in sorted(files):
            if not fn.endswith(".md"):
                continue
            path = os.path.join(root, fn)
            with open(path, encoding="utf-8") as f:
                raw_lines = f.read().splitlines()
            try:
                effective, source = resolve_our_parties(path, [], None)
                result = parse_lines(raw_lines)
            except PartyLintError as exc:
                rows.append({"file": path, "blocks": None,
                             "error": f"[{exc.code}] {exc.message}", "signer_hint": None,
                             "source": None, "verdict": None})
                continue
            party_n = len([b for b in result.blocks if b.kind == "party"])
            if source == "manifest":
                try:
                    lint_result = lint_parties(result.blocks, effective)
                    rows.append({
                        "file": path, "blocks": party_n, "error": None, "signer_hint": None,
                        "source": "manifest", "verdict": lint_result.verdict,
                    })
                except PartyLintError as exc:
                    rows.append({"file": path, "blocks": party_n,
                                 "error": f"[{exc.code}] {exc.message}", "signer_hint": None,
                                 "source": "manifest", "verdict": None})
            else:
                rows.append({
                    "file": path, "blocks": party_n, "error": None,
                    "signer_hint": result.signer_hint, "source": "none", "verdict": None,
                })
    if as_json:
        print(json.dumps(rows, ensure_ascii=False, indent=2))
    else:
        print(f"{'檔名':<50}{'區塊數':>6}  備註")
        for r in rows:
            if r["error"]:
                print(f"{r['file']:<50}{'—':>6}  {r['error']}")
            elif r["source"] == "manifest":
                print(f"{r['file']:<50}{r['blocks']:>6}  （manifest 判定＝{r['verdict']}）")
            else:
                hint = f"（提示我方＝{r['signer_hint']}）" if r["signer_hint"] else ""
                print(f"{r['file']:<50}{r['blocks']:>6}  {hint}")
    return 0


def main(argv=None) -> int:
    args = _build_arg_parser().parse_args(argv)
    if args.scan and args.file:
        print("用法錯誤：--scan 與 FILE 不可同時給定", file=sys.stderr)
        return 64
    if args.scan:
        return _run_scan(args.scan, args.json)
    if not args.file:
        print("用法錯誤：需要 FILE 或 --scan DIR", file=sys.stderr)
        return 64
    return _run_single(args.file, args.our_party, args.json, args.party_manifest)


if __name__ == "__main__":
    sys.exit(main())
