#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""分工（為什麼分兩段）：
  W1/W2 字元級斷言只允許「空白與冒號」的版面改寫，不允許增刪文字、增刪段落。所以
  - preprocess()  ：文字層編修（刪身分證統編列、刪撰狀人與繕本句、住址佔位符留空白、
                    送達處所→住／設、長標籤拆行、固定事務所三行、證物欄移位、具狀人稱謂）。
                    在 W2 取 raw 快照「之前」改 MD 行，所以斷言基準與成品一致。
  - postprocess() ：版面層（標籤撐五字寬、續行對齊冒號後第一字、懸掛縮排、日期行分散
                    對齊、狀尾具狀人縮排、同案前狀樣板字級）。只動段落屬性與 run 屬性，
                    文字只可能多出全形空格（W2 canonicalize 會濾掉）。

鏡像模式（--case-id）要求 MD 與 DOCX 逐段一致，文字層編修會破壞這個不變量，所以鏡像
模式只做版面層，並把「該改 MD 的項目」列進 build 報告。
"""
from __future__ import annotations

import copy
import re
import unicodedata
from dataclasses import dataclass, field

import format_brief as fb

SPACES = " 　\t "

# ---------------------------------------------------------------------------
# 固定資料
# ---------------------------------------------------------------------------
FIRM_CONTACT_LINES = ()
_UNSET = "\0"          # 未設定時不可能命中任何文字
OUR_LAWYER = _UNSET
OUR_SERVICE_AGENT = _UNSET
LABEL_EM = 5.0

ROLE_WORDS = (
    "被上訴人", "上訴人", "被抗告人", "抗告人", "再抗告人", "被告", "原告", "聲請人", "相對人",
    "債權人", "債務人", "告訴人", "自訴人", "被害人", "再審原告", "再審被告", "反請求原告",
    "反請求被告", "選任辯護人", "辯護人", "異議人", "參加人", "受刑人", "陳報人", "第三人",
    "訴訟代理人", "法定代理人", "代理人", "代表人", "複代理人", "送達代收人",
)
# 拆行時用來認「尾端角色詞」（長者在前）
SPLIT_ROLES = sorted(set(ROLE_WORDS), key=len, reverse=True)
AGENT_SUFFIXES = ("訴訟代理人", "代理人", "選任辯護人", "辯護人", "送達代收人", "複代理人")
NON_PARTY_LABELS = {"案號", "股別", "案由", "訴訟標的", "訴訟標的金額", "訴訟標的價額",
                    "訴訟標的金額或價額"}
CONT_LABELS = {"住", "設", "居", "住所", "居所", "住居所", "住址", "地址", "電話", "傳真", "營業所",
               "事務所", "送達處所", "送達地址", "通訊地址", "聯絡電話", "電子郵件", "手機",
               "身分證統一編號", "國民身分證統一編號", "統一編號", "身分證字號", "出生年月日", "性別"}
ADDR_LABELS = {"住", "設", "居", "住所", "居所", "住居所", "住址", "地址", "送達處所", "送達地址",
               "通訊地址", "營業所"}

RE_ID_LABEL = re.compile(
    r"^(?:國民)?(?:身分證|身份證)(?:統一)?(?:編號|字號)?$|^統一編號$|^統編$|^身分證字號$")
RE_ID_INLINE = re.compile(
    r"[ 　]*(?:國民)?(?:身分證|身份證)(?:統一)?(?:編號|字號)[：:]?[ 　]*[A-Za-z][12]\d{8}"
    r"|[ 　]*統一編號[：:]?[ 　]*\d{8}"
    r"|[ 　]*(?<![A-Za-z])[A-Z][12]\d{8}(?!\d)")
RE_PLACEHOLDER = re.compile(r"[\[【［]\s*待[^\]】］]*[\]】］]|待\s*[填核補]|待\s*確\s*認|待\s*查\s*證")
RE_NEWCASE = re.compile(r"[（(]\s*新\s*案\s*[）)]")
RE_CORP = re.compile(
    r"公司|股份|有限|商行|企業社|工作室|協會|基金會|事務所|醫院|診所|學校|大學|銀行|合作社|美容院|"
    r"管理委員會|社團|財團|法人|機關|政府|局$|處$|署$")
RE_APPEAL_CASE = re.compile(r"上[^\s　]{0,3}字")
RE_FIRM_NAME = re.compile(r"(?!)")
RE_FIRM_PAREN = re.compile(r"(?!)")


def configure_office(profile):
    """以事務所設定檔（dict）設定我方身分；傳 None 還原成未設定。"""
    global FIRM_CONTACT_LINES, OUR_LAWYER, OUR_SERVICE_AGENT, RE_FIRM_NAME, RE_FIRM_PAREN
    if not profile:
        FIRM_CONTACT_LINES, OUR_LAWYER, OUR_SERVICE_AGENT = (), _UNSET, _UNSET
        RE_FIRM_NAME = RE_FIRM_PAREN = re.compile(r"(?!)")
        return
    FIRM_CONTACT_LINES = tuple(f"{label}：{profile[key]}" for label, key in
                               (("地址", "address"), ("電話", "phone"), ("傳真", "fax")) if profile.get(key))
    lawyer = ns(profile["lawyer_name"])
    OUR_LAWYER = lawyer if lawyer.endswith("律師") else lawyer + "律師"
    OUR_SERVICE_AGENT = ns(profile.get("deliver_agent") or "") or _UNSET
    gap = r"[\s\u3000]*"
    name = gap.join(re.escape(ch) for ch in ns(profile["firm_name"]))
    RE_FIRM_NAME = re.compile(name)
    RE_FIRM_PAREN = re.compile(r"[（(]" + gap + name + gap + r"[）)]")

# 狀尾結構
RE_DATE = re.compile(r"^[\s　]*中[\s　]*華[\s　]*民[\s　]*國[\s　]*"
                     r"[0-9０-９一二三四五六七八九十百〇○＿_]*[\s　]*年")
RE_COURT = re.compile(r"公[\s　]*鑒|鈞[\s　]*鑒")
RE_SALUTE = re.compile(r"^[\s　]*(謹[\s　]*狀|此[\s　]*致)")
RE_EVID_HEAD = re.compile(
    r"^[\s　]*(證[\s　]*物|證[\s　]*據)[\s　]*(名[\s　]*稱)?[\s　]*"
    r"(及|暨|與)?[\s　]*(件[\s　]*數|附[\s　]*件)?[\s　]*[：:]?[\s　]*$|"
    r"^[\s　]*(證物|證據)名稱|^[\s　]*證據及附件")
RE_EVID_ITEM = re.compile(
    r"^[\s　]*((原|被|上|聲|相|抗|再|甲|乙|丙|告|附)[\s　]*證|附[\s　]*件)"
    r"[\s　]*[0-9０-９一二三四五六七八九十百]+")
RE_EVID_NARR = re.compile(r"^[\s　]*(其餘|其他|餘均|餘|以上|均)")
RE_DRAFTER = re.compile(r"^[\s　]*撰[\s　]*狀[\s　]*人")
RE_COPIES_LINE = re.compile(r"^[\s　]*繕[\s　]*本")
RE_COPIES_ANY = re.compile(r"繕本.{0,20}(份|紙)")
RE_COPIES_LABEL = re.compile(r"^[\s　]*繕[\s　]*本[^，。；]{0,8}[：:]")
RE_SIGNER_ROW = re.compile(r"人|代理|辯護|代收|具狀")
RE_OPENING = fb.OPENING_PAT


def ns(s):
    return "".join(ch for ch in s if ch not in SPACES)


def char_em(ch):
    if ch == "　":
        return 1.0
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    return 0.5


def width_em(s):
    return sum(char_em(c) for c in s if c not in "\n\t")


def parse_label(t, limit=20, balanced=True):
    """回傳 (標籤原文, 冒號, 值) 或 None。標籤內不得有句讀、括號要成對、不得以括號起頭。
    balanced=False 供標籤拆行的最後一行使用（如「被告）：王小明」，括號被拆在前一行）。"""
    m = re.match(r"^([^：:\t]{1,%d})([：:])(.*)$" % limit, t)
    if not m:
        return None
    lab = m.group(1)
    if any(p in lab for p in "，。；、！？"):
        return None
    if balanced:
        if lab.lstrip(SPACES).startswith(("（", "(", "）", ")")):
            return None
        if lab.count("（") != lab.count("）") or lab.count("(") != lab.count(")"):
            return None
    if not ns(lab):
        return None
    return lab, m.group(2), m.group(3)


def _cut_ok(s, idx):
    if idx <= 0 or idx >= len(s):
        return False
    if s[idx - 1] in "（(":
        return False
    if s[idx] in "）)":
        return False
    return True


def _balanced_split(s):
    n = len(s)
    k = -(-n // 5)
    base, extra = divmod(n, k)
    sizes = [base + (1 if i < extra else 0) for i in range(k)]
    cuts, pos = [], 0
    for sz in sizes[:-1]:
        pos += sz
        cuts.append(pos)
    # 不在「（」之後、「）」之前切
    fixed = []
    for c in cuts:
        while c < n and not _cut_ok(s, c):
            c += 1
        fixed.append(c)
    out, prev = [], 0
    for c in fixed:
        if c > prev:
            out.append(s[prev:c])
            prev = c
    out.append(s[prev:])
    return [p for p in out if p]


def _break_unit(s):
    if width_em(s) <= LABEL_EM:
        return [s]
    # 0. 訴訟標的金額／價額
    if s.startswith("訴訟標的") and len(s) > 4 and _cut_ok(s, 4):
        return _break_unit(s[:4]) + _break_unit(s[4:])
    cands = []
    # 0.5 括號起頭的「（即…）」：「（即」自成一段，不把「（」留在行尾或把角色詞攔腰切開
    if s[:2] in ("（即", "(即") and _cut_ok(s, 2):
        cands.append(2)
    # 1. 「共同」之後
    i = s.find("共同")
    if i >= 0 and _cut_ok(s, i + 2):
        cands.append(i + 2)
    # 2. 最後一組括號之前
    j = max(s.rfind("（"), s.rfind("("))
    if j > 0 and _cut_ok(s, j):
        cands.append(j)
    # 3. 「即」「兼」之前（取最靠中間者）
    pts = [k for k, ch in enumerate(s) if ch in "即兼" and _cut_ok(s, k)]
    if pts:
        mid = len(s) / 2
        cands.append(min(pts, key=lambda k: abs(k - mid)))
    # 4. 尾端角色詞之前（尾端若是「）」，看「）」之前）
    core = s[:-1] if s[-1:] in "）)" else s
    for role in SPLIT_ROLES:
        if core.endswith(role) and len(core) > len(role) and _cut_ok(s, len(core) - len(role)):
            cands.append(len(core) - len(role))
            break
    for c in cands:
        left, right = s[:c], s[c:]
        if left and right:
            return _break_unit(left) + _break_unit(right)
    return _balanced_split(s)


def split_label(label_ns):
    """label_ns（已去空白）超過 5 字寬時拆成多行，每行 ≤5 字寬；否則回傳 [label_ns]。"""
    if width_em(label_ns) <= LABEL_EM:
        return [label_ns]
    pieces = _break_unit(label_ns)
    lines, cur = [], ""
    for p in pieces:
        if cur and width_em(cur) + width_em(p) <= LABEL_EM:
            cur += p
        else:
            if cur:
                lines.append(cur)
            cur = p
    if cur:
        lines.append(cur)
    return lines


def splittable(label_ns):
    """只拆「看得出是角色／標的」的標籤，避免把整句話當標籤切碎。"""
    if len(label_ns) > 24:
        return False
    if label_ns.startswith("訴訟標的"):
        return True
    return any(r in label_ns for r in SPLIT_ROLES) or "共同" in label_ns


# ---------------------------------------------------------------------------
# 資料結構
# ---------------------------------------------------------------------------
@dataclass
class Row:
    line: str
    raw: str
    pad: str = ""
    anchor: object = None
    tag: str = ""        # "frag"＝標籤拆行的非最後行；"fraglast"＝拆行的最後行（含冒號）


@dataclass
class PreResult:
    rows: list
    notes: list = field(default_factory=list)         # (規則碼, 說明)
    suppressed: list = field(default_factory=list)    # 鏡像模式下不改、請人工改 MD 的項目
    criminal: bool = False
    changed: bool = False


def _mk(line, like=None, tag=""):
    """新增的一行（沒有 extract 錨點）；前導空白沿用 like。"""
    return Row(line, line, like.pad if like is not None else "", None, tag)


# ---------------------------------------------------------------------------
# 文字層編修（preprocess）
# ---------------------------------------------------------------------------
def _is_corp(name):
    return bool(RE_CORP.search(name))


def _party_name(value):
    v = ns(value)
    # 姓名後面接住址的情況：切在「住／設／居」+ 縣市之前
    m = re.search(r"(住|設|居)(?=[一-鿿]{1,3}[縣市])", v)
    if m and m.start() > 0:
        v = v[:m.start()]
    return v.split("（")[0]


def _is_cont_text(t):
    """沒有冒號的續行：住／設／居／地址…開頭，且像地址。"""
    s = ns(t)
    return bool(re.match(r"^(住居所|住所|居所|住址|住|設|居|地址|電話|傳真|營業所|送達處所)", s))


LAYOUT_CODES = {"A1", "A2", "C13", "OFFICE", "E"}
ADVICE_CODES = {"A3", "A4", "A5"}


class _Edit:
    """記錄編修並支援鏡像模式（只記不改）。"""

    def __init__(self, text_edits, notes, suppressed):
        self.on = self.allowed = text_edits
        self.notes = notes
        self.suppressed = suppressed

    def note(self, code, msg):
        # 只有搬動位置、拆行、帶入設定檔資料可以執行；會刪改使用者文字的一律只提醒
        self.on = self.allowed and code in LAYOUT_CODES
        if self.on:
            self.notes.append((code, msg))
        elif code in ADVICE_CODES:
            self.suppressed.append((code, msg))


def _strip_firm_name(t):
    t2 = RE_FIRM_PAREN.sub("", t)
    return t2


RE_INLINE_ADDR = re.compile(r"(?:[ 　\t]+|[，,]|(?<=[）)]))(住居所|住所|居所|住|設|居)([：:]?)(?=[一-鿿]{1,4}[縣市])")


def _split_inline_address(hdr, ed):
    """「被告：姓名　住○○市…」同列時，把住址拆成下一列續行（對齊冒號後第一個字）。"""
    out = []
    for r in hdr:
        pl = parse_label(r.line)
        if pl and ns(pl[0]) not in CONT_LABELS and ns(pl[0]) not in NON_PARTY_LABELS:
            m = RE_INLINE_ADDR.search(pl[2])
            if m and ns(pl[2][:m.start()]):
                ed.note("A1", f"「{ns(pl[0])}」列的住址拆成下一列續行")
                if ed.on:
                    first = f"{pl[0]}{pl[1]}{pl[2][:m.start()].rstrip(SPACES + '，,')}"
                    addr = pl[2][m.start(1):]
                    out.append(Row(first, first, r.pad, r.anchor, r.tag))
                    out.append(Row(addr, addr, "", None, ""))
                    continue
        out.append(r)
    return out


def _edit_header(hdr, case_no, ed, allow_id):
    """hdr：狀頭各列（不含狀名、不含開頭句）。回傳新 list[Row]。"""
    appeal = bool(RE_APPEAL_CASE.search(case_no))
    out = []
    last_name, last_corp = "", False
    i = 0
    n = len(hdr)
    while i < n:
        r = hdr[i]
        t = r.line
        pl = parse_label(t)
        lab = ns(pl[0]) if pl else ""
        val = pl[2] if pl else ""
        # ---- 事務所名稱（主檔：訴訟代理人下方不列事務所名稱）----
        if RE_FIRM_NAME.search(t):
            t2 = _strip_firm_name(t)
            if RE_FIRM_NAME.search(t2):
                t3 = RE_FIRM_NAME.sub("", t2).rstrip()
                pl3 = parse_label(t3)
                rest = ns(pl3[2]) if pl3 else ns(t3)
                if not rest or (pl3 and ns(pl3[0]) in ("事務所", "律師事務所")):
                    ed.note("C17", f"刪除狀頭事務所名稱列：「{lab or ns(t)[:12]}」")
                    if ed.on:
                        i += 1
                        continue
                else:
                    ed.note("C17", "去掉狀頭列內的事務所名稱")
                    if ed.on:
                        r = Row(t3, t3, r.pad, r.anchor, r.tag)
                        t = t3
                        pl = parse_label(t)
                        lab = ns(pl[0]) if pl else ""
                        val = pl[2] if pl else ""
            elif t2 != t:
                ed.note("C17", "去掉狀頭括號內的事務所名稱")
                if ed.on:
                    r = Row(t2, t2, r.pad, r.anchor, r.tag)
                    t = t2
                    pl = parse_label(t)
                    lab = ns(pl[0]) if pl else ""
                    val = pl[2] if pl else ""
        # ---- A4 身分證統編 ----
        if not allow_id:
            if pl and RE_ID_LABEL.match(lab):
                ed.note("A4", f"移除狀頭「{lab}」列")
                if ed.on:
                    i += 1
                    continue
            elif RE_ID_INLINE.search(t):
                t2 = RE_ID_INLINE.sub("", t)
                t2 = re.sub(r"[（(][\s　]*[、，,]?[\s　]*[）)]", "", t2).rstrip()   # 「ABC公司（統一編號：…）」不留「（）」
                ed.note("A4", "移除狀頭列內的身分證統一編號")
                if ed.on:
                    r = Row(t2, t2, r.pad, r.anchor, r.tag)
                    t = t2
                    pl = parse_label(t)
                    lab = ns(pl[0]) if pl else ""
                    val = pl[2] if pl else ""
        # ---- A8 上訴審不寫訴訟標的 ----
        if pl and lab.startswith("訴訟標的") and appeal:
            ed.note("A8", f"上訴審案號，移除「{lab}」列")
            if ed.on:
                i += 1
                continue
        # ---- F7/A1 案號 (新案) → 留空白 ----
        if RE_NEWCASE.search(t):
            t2 = RE_NEWCASE.sub("", t).rstrip()
            ed.note("A8", "案號欄「(新案)」改留空白")
            if ed.on:
                r = Row(t2, t2, r.pad, r.anchor, r.tag)
                t = t2
                pl = parse_label(t)
                lab = ns(pl[0]) if pl else ""
                val = pl[2] if pl else ""
        # ---- 對造代理人找不到（佔位符）→ 整列拿掉 ----
        is_agent = bool(pl) and lab.endswith(AGENT_SUFFIXES) and not ns(val).startswith(
            (OUR_LAWYER, OUR_SERVICE_AGENT))
        if is_agent and RE_PLACEHOLDER.search(val):
            ed.note("A5", f"「{lab}」只有佔位符，整列拿掉（連同其下地址續行）")
            if ed.on:
                i += 1
                while i < n:
                    p2 = parse_label(hdr[i].line)
                    l2 = ns(p2[0]) if p2 else ""
                    if (p2 and l2 in CONT_LABELS) or (not p2 and _is_cont_text(hdr[i].line)):
                        i += 1
                    else:
                        break
                continue
        # ---- 地址列：佔位符留空白；送達處所改住／設；住／設對照自然人／法人 ----
        key = None
        body = ""
        if pl and lab in ADDR_LABELS:
            key, body, colon = lab, val, pl[1]
        elif not pl and _is_cont_text(t):
            m = re.match(r"^[\s　]*(住居所|住所|居所|住址|住|設|居|送達處所|地址)(.*)$", t)
            if m:
                key, body, colon = m.group(1), m.group(2), ""
        if key is not None:
            new_key = key
            if key == "住" and last_corp and last_name:
                new_key = "設"
            elif key == "設" and (not last_corp) and last_name and len(last_name) <= 4:
                ed.note("A3", f"「{last_name}」寫「設」，若是自然人請改「住」（商號、法人照寫「設」）")
            new_body = body
            if RE_PLACEHOLDER.search(body):
                new_body = ""
            if new_key != key or new_body != body:
                t2 = f"{new_key}{colon}{new_body}".rstrip() if colon else f"{new_key}{new_body}"
                if new_key != key:
                    ed.note("A3", f"「{key}」改寫成「{new_key}」（{'法人／商號' if new_key == '設' else '自然人'}）")
                if new_body != body:
                    ed.note("A4", "地址佔位符改留空白")
                if ed.on:
                    r = Row(t2, t2, r.pad, r.anchor, r.tag)
                    t = t2
        # ---- 當事人姓名（供下一個住／設判斷）----
        if pl and lab not in NON_PARTY_LABELS and lab not in CONT_LABELS:
            nm = _party_name(val)
            if nm:
                last_name, last_corp = nm, _is_corp(nm)
        out.append(r)
        i += 1
    return out


def _fix_firm_contact(hdr, ed):
    """我方律師與送達代收人下方固定列出設定檔的地址、電話、傳真。"""
    if not FIRM_CONTACT_LINES:
        return hdr
    out = []
    i, n = 0, len(hdr)
    while i < n:
        r = hdr[i]
        out.append(r)
        pl = parse_label(r.line)
        ours = False
        if pl:
            lab, val = ns(pl[0]), ns(pl[2])
            ours = (lab.endswith(AGENT_SUFFIXES) and val.startswith(OUR_LAWYER)) or \
                   (lab == "送達代收人" and val.startswith(OUR_SERVICE_AGENT))
        i += 1
        if not ours:
            continue
        keep, drop = [], []
        j = i
        while j < n:
            t = hdr[j].line
            p2 = parse_label(t)
            l2 = ns(p2[0]) if p2 else ""
            if p2 and l2 in ("地址", "電話", "傳真", "事務所", "律所") or RE_FIRM_NAME.search(t):
                drop.append(hdr[j])
                j += 1
            elif not p2 and "律師" in ns(t) and len(ns(t)) <= 16:
                keep.append(hdr[j])      # 共同代理人第二行等
                j += 1
            else:
                break
        want = [ns(x) for x in FIRM_CONTACT_LINES]
        have = [ns(x.line).replace(":", "：").replace("臺", "台") for x in drop]
        if have != want:
            ed.note("OFFICE", f"「{ns(pl[0])}」下方補齊固定地址、電話、傳真三行"
                           + ("（取代原有續行）" if drop else ""))
        if ed.on:
            out.extend(keep)
            out.extend(_mk(x, r) for x in FIRM_CONTACT_LINES)
            i = j
    return out


def _split_header_labels(hdr, ed):
    out = []
    for r in hdr:
        pl = parse_label(r.line)
        if not pl:
            out.append(r)
            continue
        lab = ns(pl[0])
        if lab in CONT_LABELS or width_em(lab) <= LABEL_EM or not splittable(lab):
            out.append(r)
            continue
        parts = split_label(lab)
        if len(parts) < 2:
            out.append(r)
            continue
        ed.note("A2", f"標籤「{lab}」超過五字，拆成 {len(parts)} 行")
        if not ed.on:
            out.append(r)
            continue
        for p in parts[:-1]:
            out.append(Row(p, p, "", None, "frag"))
        last = f"{parts[-1]}：{pl[2].lstrip()}"
        out.append(Row(last, last, r.pad, r.anchor, "fraglast"))
    return out


def _defendants(hdr):
    names = []
    for r in hdr:
        pl = parse_label(r.line)
        if not pl:
            continue
        lab = ns(pl[0])
        if lab == "被告" or lab.endswith("即被告") or lab.startswith("被告即"):
            v = pl[2].strip(SPACES)
            m = re.search(r"[ 　]*(住|設|居)(?=[一-鿿]{1,3}[縣市])", v)
            if m and m.start() > 0:
                v = v[:m.start()]
            v = v.strip(SPACES)
            if v:
                names.append(v)
    return names


def is_criminal(title, hdr_lines):
    t = ns(title or "")
    if t.startswith("刑事"):
        return True
    j = "".join(ns(x) for x in hdr_lines)
    return "選任辯護人" in j and "被告" in j and "原告" not in j


_ROLE_ALT = "|".join(re.escape(r) for r in sorted(set(ROLE_WORDS), key=len, reverse=True))
RE_TITLE_PREFIX = re.compile(r"^(?:(?:" + _ROLE_ALT + r")(?:即|兼)?[\s　]*)+")


def _strip_title(value):
    v = value.strip(SPACES)
    m = RE_TITLE_PREFIX.match(v)
    if m and len(v) > m.end():
        return v[m.end():].strip(SPACES), v[:m.end()]
    return v, ""


def _find_structure(texts, lo):
    date = court = salute = None
    for i in range(len(texts) - 1, -1, -1):
        if RE_DATE.match(texts[i]) and len(ns(texts[i])) <= 20:
            date = i
            break
    heads = []
    for i in range(lo + 1, len(texts)):
        t = texts[i]
        if RE_COURT.search(t) and len(ns(t)) <= 40:
            court = i
        if RE_SALUTE.match(t) and salute is None and len(ns(t)) <= 12:
            salute = i
        if RE_EVID_HEAD.match(t):
            heads.append(i)
    return date, court, salute, heads


def _edit_tail(rows, lo, title, hdr_lines, defendants, ed):
    """lo：開頭句索引（沒有時用狀頭結束位置）。回傳 (rows, criminal)。"""
    # ---- C16 撰狀人、繕本句 ----
    texts = [r.line for r in rows]
    date, court, salute, heads = _find_structure(texts, lo)
    tail_from = salute if salute is not None else court
    keep = []
    for k, r in enumerate(rows):
        t = r.line
        if k > lo and RE_DRAFTER.match(t):
            ed.note("C16", "刪除「撰狀人」列")
            if ed.on:
                continue
        in_tail = tail_from is not None and k >= tail_from
        if k > lo and len(ns(t)) <= 60 and (
                RE_COPIES_LABEL.match(t) or (in_tail and (RE_COPIES_LINE.match(t) or RE_COPIES_ANY.search(t)))):
            ed.note("C16", "刪除繕本份數句")
            if ed.on:
                continue
        keep.append(r)
    rows = keep

    # ---- C13 證物欄位置 ----
    rows = _move_evidence(rows, lo, ed)

    # ---- C15 具狀人 ----
    texts = [r.line for r in rows]
    date, court, salute, heads = _find_structure(texts, lo)
    criminal = is_criminal(title, hdr_lines)
    if date is None:
        return rows, criminal
    out = rows[:date + 1]
    tail = rows[date + 1:]
    new_tail = []
    have_lawyer_row = any(
        (parse_label(x.line) and ns(parse_label(x.line)[0]).endswith(("選任辯護人", "辯護人"))
         and ns(parse_label(x.line)[2]).startswith(OUR_LAWYER)) for x in tail)
    other_signers = any(
        (parse_label(x.line) and ns(parse_label(x.line)[0]) == "具狀人"
         and "律師" not in parse_label(x.line)[2]) for x in tail)
    for r in tail:
        pl = parse_label(r.line)
        if not pl:
            new_tail.append(r)
            continue
        lab = ns(pl[0])
        if lab == "具狀人":
            val = pl[2]
            if "律師" in val and criminal and (defendants or other_signers):
                # 具狀人寫被告姓名，下一列另列選任辯護人
                ed.note("C15", "刑事辯護狀具狀人改寫被告姓名，律師另列「選任辯護人」")
                if ed.on:
                    if not other_signers:       # 狀尾已另有被告具狀人列時，不重複列
                        for d in defendants:
                            s = f"具狀人：{d}"
                            new_tail.append(Row(s, s, r.pad, None, ""))
                    if not have_lawyer_row:
                        s = f"選任辯護人：{val.strip() if OUR_LAWYER == _UNSET else OUR_LAWYER}"
                        new_tail.append(Row(s, s, "", None, ""))
                        have_lawyer_row = True
                    continue
            else:
                v2, removed = _strip_title(val)
                if removed:
                    ed.note("C15", f"具狀人冒號後去掉稱謂「{ns(removed)}」")
                    if ed.on:
                        s = f"{pl[0]}{pl[1]}{v2}"
                        r = Row(s, s, r.pad, r.anchor, r.tag)
        new_tail.append(r)
    # 刑事：辯護人／訴訟代理人列統一寫「選任辯護人」
    if criminal:
        fixed = []
        for r in new_tail:
            pl = parse_label(r.line)
            if pl and ns(pl[0]) in ("辯護人", "訴訟代理人") and ns(pl[2]).startswith(OUR_LAWYER):
                ed.note("C15", f"刑事辯護狀「{ns(pl[0])}」列改寫「選任辯護人」")
                if ed.on:
                    s = f"選任辯護人：{pl[2].lstrip()}"
                    r = Row(s, s, r.pad, r.anchor, r.tag)
            fixed.append(r)
        new_tail = fixed
    # ---- A2 狀尾長標籤拆行 ----
    final_tail = []
    for r in new_tail:
        pl = parse_label(r.line)
        if pl:
            lab = ns(pl[0])
            if (width_em(lab) > LABEL_EM and RE_SIGNER_ROW.search(lab) and splittable(lab)
                    and lab not in CONT_LABELS):
                parts = split_label(lab)
                if len(parts) >= 2:
                    ed.note("A2", f"狀尾標籤「{lab}」超過五字，拆成 {len(parts)} 行")
                    if ed.on:
                        for p in parts[:-1]:
                            final_tail.append(Row(p, p, "", None, "frag"))
                        s = f"{parts[-1]}：{pl[2].lstrip()}"
                        final_tail.append(Row(s, s, r.pad, r.anchor, "fraglast"))
                        continue
        final_tail.append(r)
    return out + final_tail, criminal


def _move_evidence(rows, lo, ed):
    texts = [r.line for r in rows]
    n = len(texts)
    date, court, salute, heads = _find_structure(texts, lo)
    # 純「證據」「證物」標題若不是接著證據項目，視為正文章節，不搬
    real_heads = []
    for h in heads:
        bare = ns(texts[h]).rstrip("：:") in ("證據", "證物")
        nxt = texts[h + 1] if h + 1 < n else ""
        if bare and not RE_EVID_ITEM.match(nxt):
            continue
        real_heads.append(h)
    cands = [x for x in (salute, court) if x is not None] + real_heads
    if not cands:
        return rows
    tail_lo = min(cands)
    items = [i for i in range(tail_lo, n)
             if RE_EVID_ITEM.match(texts[i]) and 0 < _first_colon(texts[i], 16)]
    ev = set(real_heads) | set(items)
    if not ev:
        return rows
    # 緊接在證據列之後的「其餘均援引…」類說明句
    for i in sorted(ev):
        j = i + 1
        while j < n and j not in ev and RE_EVID_NARR.match(texts[j]) and len(ns(texts[j])) <= 150:
            ev.add(j)
            j += 1
    if court is None or date is None:
        ed.note("C13", "找不到「○○法院 公鑒」或「中華民國 年 月 日」行，證物欄位置無法調整")
        return rows
    if all(court < k < date for k in ev):
        return rows
    ed.note("C13", "證物欄移到「○○法院 公鑒」與「中華民國 年 月 日」之間")
    if not ed.on:
        return rows
    block = [rows[k] for k in sorted(ev)]
    rest = [r for k, r in enumerate(rows) if k not in ev]
    # 重新找日期位置（移除後索引變動）
    rt = [r.line for r in rest]
    d2 = None
    for i in range(len(rt) - 1, -1, -1):
        if RE_DATE.match(rt[i]) and len(ns(rt[i])) <= 20:
            d2 = i
            break
    if d2 is None:
        return rows
    return rest[:d2] + block + rest[d2:]


def _first_colon(text, limit=24):
    for i, ch in enumerate(text[:limit]):
        if ch in "：:":
            lab = text[:i]
            if any(p in lab for p in "，。；、！？") or not ns(lab):
                return -1
            return i
        if ch in "，。；！？\t":
            return -1
    return -1


def preprocess(rows, roles0, *, allow_id=False, text_edits=True):
    """文字層編修。rows：list[Row]（與 roles0 等長）。"""
    res = PreResult(rows=list(rows))
    ed = _Edit(text_edits, res.notes, res.suppressed)
    n = len(rows)
    if n < 3:
        return res
    start = 1 if (len(ns(rows[0].line)) <= 20 and fb.is_brief_name(ns(rows[0].line))) else 0
    hdr_idx = []
    for i in range(start, n):
        if roles0[i] != "HEADER":
            break
        hdr_idx.append(i)
    opening = None
    if hdr_idx and RE_OPENING.match(ns(rows[hdr_idx[-1]].line)):
        opening = hdr_idx.pop()
    if opening is None:
        # 沒有開頭句（見標題即入正文）的書狀：狀頭界線不明，只套狀尾規則
        ed.note("E", "找不到開頭「為…事：」句，狀頭規則未套用，只套狀尾規則")
        title = rows[0].line if start else ""
        lo = hdr_idx[-1] if hdr_idx else 0
        rows3, criminal = _edit_tail(list(rows), lo, title, [], [], ed)
        res.criminal = criminal
        res.rows = rows3
        res.changed = [r.line for r in rows3] != [r.line for r in rows] or any(r.tag for r in rows3)
        return res
    hdr = [rows[i] for i in hdr_idx]
    case_no = ""
    for r in hdr:
        pl = parse_label(r.line)
        if pl and ns(pl[0]) == "案號":
            case_no = ns(pl[2])
    hdr = _split_inline_address(hdr, ed)
    new_hdr = _edit_header(hdr, case_no, ed, allow_id)
    new_hdr = _fix_firm_contact(new_hdr, ed)
    new_hdr = _split_header_labels(new_hdr, ed)
    title = rows[0].line if start else ""
    head_part = rows[:start] + new_hdr
    open_idx_new = len(head_part)
    rows2 = head_part + [rows[opening]] + rows[opening + 1:]
    defendants = _defendants(new_hdr)
    rows3, criminal = _edit_tail(rows2, open_idx_new, title, [r.line for r in new_hdr], defendants, ed)
    res.criminal = criminal
    res.rows = rows3
    res.changed = [r.line for r in rows3] != [r.line for r in rows] or any(r.tag for r in rows3)
    return res


# ---------------------------------------------------------------------------
# 版面層（postprocess）
# ---------------------------------------------------------------------------
def _qn(tag):
    from docx.oxml.ns import qn
    return qn(tag)


def _run_size(run, default):
    if run.font.size is not None:
        return run.font.size.pt
    return default


def _label_width_em(p, default_size):
    """冒號前的實際寬度（字），與 brief_format_gate.label_width_em 同算法（含 w:spacing）。"""
    qn = _qn
    tw, ref = 0.0, None
    for r in p.runs:
        size = _run_size(r, default_size)
        ref = ref or size
        spacing = 0.0
        rpr = r._r.rPr
        if rpr is not None:
            sp = rpr.find(qn("w:spacing"))
            if sp is not None and sp.get(qn("w:val")):
                spacing = float(sp.get(qn("w:val")))
        for ch in r.text:
            if ch in "：:":
                return tw / ((ref or size) * 20.0)
            tw += char_em(ch) * size * 20.0 + spacing
    return tw / ((ref or default_size) * 20.0)


def _set_runs(p, segments, rpr_src):
    """用 segments=[(文字, spacing_twips|None)] 重建段落的 run（保留 rPr）。"""
    qn = _qn
    for r in list(p._p.findall(qn("w:r"))):
        p._p.remove(r)
    for text, spacing in segments:
        run = p.add_run(text)
        if rpr_src is not None:
            old = run._r.rPr
            if old is not None:
                run._r.remove(old)
            run._r.insert(0, copy.deepcopy(rpr_src))
        if spacing:
            rpr = run._r.get_or_add_rPr()
            sp = fb._get_or_add(rpr, "w:spacing", fb._RPR_SEQ)
            sp.set(qn("w:val"), str(int(spacing)))


def relabel(p, label_ns, colon_and_rest, char_w, size_pt):
    """把段落標籤撐成 5 字寬。2–3 字用全形空格（沿用既有慣例）；其餘用字元間距。回傳是否改動。"""
    qn = _qn
    cur_w = _label_width_em(p, size_pt)
    old_text = p.text
    if abs(cur_w - LABEL_EM) <= 0.05 and not old_text.startswith("\t"):
        ci = _first_colon(old_text, 24)
        if ci > 0 and ns(old_text[:ci]) == label_ns:
            return False
    runs = p.runs
    rpr_src = copy.deepcopy(runs[0]._r.rPr) if runs and runs[0]._r.rPr is not None else None
    L = len(label_ns)
    has_paren = any(c in label_ns for c in "（）()")
    if L == 5 or width_em(label_ns) >= LABEL_EM:
        segs = [(label_ns + colon_and_rest, None)]
    elif L in (2, 3) and not has_paren:
        segs = [(fb._pad_label(label_ns) + colon_and_rest, None)]
    elif L >= 1:
        per = round(char_w * (LABEL_EM - width_em(label_ns)) / L)
        segs = [(label_ns, per), (colon_and_rest, None)]
    else:
        return False
    _set_runs(p, segs, rpr_src)
    return True


def _set_sizes(p, pt):
    for r in p.runs:
        r.font.size = fb.Pt(pt)


def _estimate_em(p):
    return width_em(p.text.replace("\t", ""))


def postprocess(doc, roles, tags, *, body_pt, header_pt, text_width_tw, tail_left, notes,
                cont_em=6.0):
    """版面層。doc.paragraphs 與 roles 等長；tags：{段落索引: "frag"|"fraglast"}。"""
    qn = _qn
    paras = doc.paragraphs
    n = len(paras)
    texts = [p.text for p in paras]
    # ---- 結構 ----
    start = 1 if (n and len(ns(texts[0])) <= 20 and fb.is_brief_name(ns(texts[0]))) else 0
    hdr_idx = []
    for i in range(start, n):
        if roles[i] != "HEADER":
            break
        hdr_idx.append(i)
    opening = None
    if hdr_idx and RE_OPENING.match(ns(texts[hdr_idx[-1]])):
        opening = hdr_idx.pop()
    if opening is not None:
        _set_sizes(paras[opening], body_pt)
    hcw = round(header_pt * 20)             # 狀頭 1 字寬（twips）
    value_col = round(hcw * cont_em)
    cap_em = text_width_tw / (header_pt * 20.0)
    # ---- 狀頭（沒有開頭句時界線不明，不動）----
    prev_kind = None
    for k, i in enumerate(hdr_idx if opening is not None else []):
        p = paras[i]
        t = p.text
        _set_sizes(p, header_pt)
        if "\t" in t:
            prev_kind = "label"
            continue
        tag = tags.get(i, "")
        pl = parse_label(t, balanced=(tag != "fraglast"))
        lab = ns(pl[0]) if pl else ""
        nxt = next((j for j in hdr_idx[k + 1:] if paras[j].text.strip()), None)
        nxt_pl = (parse_label(paras[nxt].text, balanced=(tags.get(nxt, "") != "fraglast"))
                  if nxt is not None else None)
        if tag == "frag" or (not pl and len(ns(t)) <= 5 and not _is_cont_text(t) and nxt is not None
                             and nxt_pl and ns(nxt_pl[0]) not in CONT_LABELS and len(ns(nxt_pl[0])) <= 5):
            fb._set_indent(p._element, left_val=0, first_line_val=0)
            prev_kind = "frag"
            continue
        if pl and (lab in CONT_LABELS or (lab in ADDR_LABELS)):
            fb._set_indent(p._element, left_val=value_col, first_line_val=0)
            prev_kind = "cont"
            continue
        if not pl and prev_kind in ("label", "cont", "fraglast") and (
                _is_cont_text(t) or ns(t).startswith(("（", "(")) or ns(t).endswith("請詳卷")):
            # 沒有冒號的續行（住／設／居／地址…、括號備註、請詳卷）→ 對齊冒號後第一個字
            fb._set_indent(p._element, left_val=value_col, first_line_val=0)
            prev_kind = "cont"
            continue
        if pl:
            colon_rest = t[len(pl[0]):]      # 冒號沿用來源（--no-punct-fix 時半形冒號不可偷換）
            relabel(p, lab, colon_rest, hcw, header_pt)
            if _estimate_em(p) >= cap_em - 1.0:
                fb._set_indent(p._element, left_val=value_col, hanging_val=value_col)
            else:
                fb._set_indent(p._element, left_val=0, first_line_val=0)
            prev_kind = "fraglast" if tag == "fraglast" else "label"
            continue
        prev_kind = "label"
    # ---- 證物欄各項懸掛縮排一致（冒號後的折行文字切齊）----
    court_i = None
    for i in range(n - 1, -1, -1):
        if RE_COURT.search(texts[i]) and len(ns(texts[i])) <= 40:
            court_i = i
            break
    date_pre = None
    for i in range(n - 1, -1, -1):
        if RE_DATE.match(texts[i]) and len(ns(texts[i])) <= 20:
            date_pre = i
            break
    if court_i is not None and date_pre is not None and court_i < date_pre:
        bcw = round(body_pt * 20)
        items = [i for i in range(court_i + 1, date_pre)
                 if RE_EVID_ITEM.match(texts[i]) and _first_colon(texts[i], 16) > 0]
        if len(items) >= 2:
            hangs = []
            for i in items:
                ci = _first_colon(texts[i], 16)
                hangs.append(sum(bcw if ord(c) > 0xFF else bcw // 2 for c in ns(texts[i][:ci + 1])))
            hang = min(max(max(hangs), bcw * 2), bcw * 6)
            for i in items:
                fb._set_jc(paras[i], "left")
                fb._set_indent(paras[i]._element, left_val=hang, hanging_val=hang)
    # ---- 狀尾 ----
    date_i = None
    for i in range(n - 1, -1, -1):
        if RE_DATE.match(texts[i]) and len(ns(texts[i])) <= 20:
            date_i = i
            break
    if date_i is not None:
        dp = paras[date_i]
        fb._set_jc(dp, "distribute")
        fb._set_indent(dp._element, left_val=0, first_line_val=0)
        sign_left = tail_left
        sign_hang = round(body_pt * 20) * 6
        last_was_sig = False
        k = date_i + 1
        while k < n:
            p = paras[k]
            t = p.text
            if not t.strip():
                k += 1
                continue
            tag = tags.get(k, "")
            pl = parse_label(t, balanced=(tag != "fraglast")) if "\t" not in t else None
            lab = ns(pl[0]) if pl else ""
            nxt = next((j for j in range(k + 1, n) if paras[j].text.strip()), None)
            nxt_pl = parse_label(paras[nxt].text, balanced=(tags.get(nxt, "") != "fraglast")) if nxt is not None else None
            is_sig = bool(pl) and (RE_SIGNER_ROW.search(lab) or lab in ("原告", "被告")) and len(lab) <= 12
            is_frag = (not pl) and (tag == "frag" or (len(ns(t)) <= 6 and nxt_pl is not None
                                                      and RE_SIGNER_ROW.search(ns(nxt_pl[0]))))
            if is_sig:
                colon_rest = t[len(pl[0]):]
                _set_sizes(p, body_pt)
                relabel(p, lab, colon_rest, round(body_pt * 20), body_pt)
                fb._set_jc(p, "left")
                fb._set_indent(p._element, left_val=sign_left, hanging_val=sign_hang)
                last_was_sig = True
            elif is_frag:
                _set_sizes(p, body_pt)
                fb._set_jc(p, "left")
                fb._set_indent(p._element, left_val=sign_left, hanging_val=sign_hang)
                last_was_sig = True
            elif last_was_sig and not pl and len(ns(t)) <= 40:
                fb._set_jc(p, "left")
                fb._set_indent(p._element, left_val=sign_left, first_line_val=0)
            else:
                break
            k += 1
    return notes


def apply_template_sizes(doc, roles, *, title_pt=None, date_pt=None):
    """樣板：書狀名稱與日期行字級。其餘字級由 build 的 profile 設定一次寫入。"""
    paras = doc.paragraphs
    n = len(paras)
    if title_pt and n and len(ns(paras[0].text)) <= 20 and fb.is_brief_name(ns(paras[0].text)):
        _set_sizes(paras[0], title_pt)
    if date_pt:
        for i in range(n - 1, -1, -1):
            if RE_DATE.match(paras[i].text) and len(ns(paras[i].text)) <= 20:
                _set_sizes(paras[i], date_pt)
                break
