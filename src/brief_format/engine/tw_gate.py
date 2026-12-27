#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""設計見 docs/DESIGN.md。"""
import os
import unicodedata

_CHARSET = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tw_simplified_charset.txt")


def _load_charset():
    with open(_CHARSET, encoding="utf-8") as handle:
        chars = set(handle.read()) - {"\n"}
    if not 3500 < len(chars) < 4000:
        raise RuntimeError(f"簡體字集大小異常（{len(chars)}），檔案可能毀損")
    return chars


SIMP_ONLY = _load_charset()

TW_ALLOW = {
    "雇",
    "叁",
    "参",   # 同上，金額大寫異體「参佰萬元整」
    "庄",   # 官方鄉鎮名「苗栗縣南庄鄉」——狀頭地址必寫，誤攔＝擋掉當事人住址
    "霉",
}
SIMP_ONLY -= TW_ALLOW

KNOWN_FP_NEEDS_MANIFEST = {"献", "么", "冲", "恒", "温", "样"}

# 不可見／零寬／變體選擇符 —— 打進檢索框會靜默查無
INVISIBLE = {"​", "‌", "‍", "﻿", "⁠", "­", "᠎"}
FULLWIDTH_SPACE = "　"


def find_simplified(text):
    """回傳文中的簡體專用字（去重排序）。空 list ＝ 字形上無簡體。"""
    return sorted({c for c in text if c in SIMP_ONLY})


def find_invisible(text):
    out = []
    for i, c in enumerate(text):
        if c in INVISIBLE or unicodedata.category(c) == "Cf" or 0xFE00 <= ord(c) <= 0xFE0F:
            out.append((i, hex(ord(c))))
    return out


def check(text, expected=None):
    """閘門主入口。
    expected 有給 → 走主閘（echo 逐字驗證，最可靠）
    expected 沒給 → 走副閘（字集偵測，fail-closed）
    回傳 dict：ok / reason / detail
    """
    problems = []
    inv = find_invisible(text)
    if inv:
        problems.append(f"不可見字元 {inv}")
    if FULLWIDTH_SPACE in text:
        problems.append("含全形空白 U+3000")
    if text != text.strip():
        problems.append("首尾有多餘空白")

    if expected is not None:
        # 🔴 主閘：逐字比對，不做任何正規化寬容
        if text != expected:
            diff = [(i, a, b) for i, (a, b) in
                    enumerate(zip(expected, text)) if a != b]
            problems.append(f"與 controller 標準字串不符：期望『{expected}』實得『{text}』差異位置 {diff[:5]}"
                            + ("" if len(expected) == len(text) else f"（長度 {len(expected)}≠{len(text)}）"))
    else:
        simp = find_simplified(text)
        if simp:
            problems.append(f"含簡體專用字 {''.join(simp)}")

    return {"ok": not problems, "text": text, "problems": problems}


def suggest(text):
    """僅供人工參考的建議轉換值。🔴 絕不可自動套用到法律檢索。"""
    try:
        import opencc
        return opencc.OpenCC("s2twp").convert(text)
    except Exception:
        return None


if __name__ == "__main__":
    print(f"簡體專用字集載入完成：{len(SIMP_ONLY)} 字\n")
    print("=" * 90)
    print("【主閘：echo 逐字驗證】controller 有標準字串時")
    print("=" * 90)
    CASES = [("訴訟費用", "訴訟費用"), ("訴訟費用", "诉讼费用"),
             ("遺產分割", "遗产分割"), ("臺灣臺北地方法院", "台灣台北地方法院"),
             ("余小明", "餘小明"), ("訴訟費用", "訴訟費用 "),
             ("訴訟費用", "訴​訟費用")]
    for exp, got in CASES:
        r = check(got, expected=exp)
        print(f"  期望『{exp}』 實得『{got}』 → {'✅ PASS' if r['ok'] else '⛔ BLOCK'}")
        for p in r["problems"]:
            print(f"       {p}")

    print("\n" + "=" * 90)
    print("【副閘：字集偵測】模型自產字串、無 ground truth 時")
    print("=" * 90)
    FREE = ["訴訟費用", "诉讼费用", "遺產分割與特留分", "遗产分割", "余小明",
            "干擾證據", "臺灣臺北地方法院", "台灣台北地方法院",
            "最高法院112年度台上字第1234號判決", "刑事附帶民事訴訟",
            "刑事附带民事诉讼", "扶養費請求", "扶养费请求"]
    for t in FREE:
        r = check(t)
        mark = "✅ PASS" if r["ok"] else "⛔ BLOCK"
        s = suggest(t) if not r["ok"] else None
        print(f"  『{t}』 → {mark}" + (f"　{r['problems'][0]}　建議值(僅供參考)={s}" if not r["ok"] else ""))
