"""build 與鏡像裁決共用的可授權文字正規化。"""

from __future__ import annotations

import re


# 零寬空格／BOM／word joiner：build 在任何內容分類前一律移除。
INVISIBLE_RE = re.compile('[​﻿⁠]')

# 半形→全形標點：數字千分位與時間冒號是 build 明確授權的例外。
_PUNCT_MAP = {',': '，', ';': '；', ':': '：', '!': '！', '?': '？'}


def normalize_punct(line: str) -> tuple[str, int]:
    """套用 build 的半形標點規則，回傳（新字串、實際轉換次數）。"""
    out: list[str] = []
    converted = 0
    for index, char in enumerate(line):
        if char in _PUNCT_MAP:
            previous = line[index - 1] if index > 0 else ''
            following = line[index + 1] if index + 1 < len(line) else ''
            if char in (',', ':') and previous.isdigit() and following.isdigit():
                out.append(char)
                continue
            out.append(_PUNCT_MAP[char])
            converted += 1
        else:
            out.append(char)
    return ''.join(out), converted


def normalize_build_line(line: str, *, punct_fix: bool) -> tuple[str, int]:
    """完全對應 build 的可見行前處理：去隱形字元、strip、選擇性標點正規化。"""
    visible = INVISIBLE_RE.sub('', line).strip()
    if not visible or not punct_fix:
        return visible, 0
    return normalize_punct(visible)
