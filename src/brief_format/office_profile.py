#!/usr/bin/env python3
"""office_profile：事務所設定載入與驗證（離線 CLI 的唯一身分來源）。

設計：
- 正式 CLI 只吃 ``--config`` 指定的設定檔；本模組永不預設載入 ``office.example.json``
  或任何內建值。
- 驗證 fail-closed：缺欄、空字串、placeholder 值一律拋 ``OfficeProfileError``。
- 文件內 ``〔firm_name〕`` 等全形括號 token 可由 ``apply_office_tokens`` 注入設定值；
  token 語法刻意避開 ``[待填]`` 半形方括號閘門。

placeholder 判準（命中即報錯）：
- 整值為方括號／全形方括號／尖括號包裹（``[...]``、``〔...〕``、``<...>``）
- 含標記字樣：placeholder、tbd、todo、fill-in、待填、待補、待確認、xxx（不分大小寫）
"""

from __future__ import annotations

import json
import re
from pathlib import Path

__all__ = [
    "OfficeProfileError",
    "load_office_profile",
    "apply_office_tokens",
    "find_unresolved_tokens",
    "TOKEN_FIELDS",
    "PLACEHOLDER_RE",
]


class OfficeProfileError(Exception):
    """office_profile 驗證失敗（缺欄／空字串／placeholder／檔案問題）。"""


REQUIRED_FIELDS = ("firm_name", "lawyer_name", "address", "postal_code", "phone", "fax")
OPTIONAL_FIELDS = ("email", "deliver_agent", "second_lawyer")
TOKEN_FIELDS = REQUIRED_FIELDS + OPTIONAL_FIELDS

# token：〔firm_name〕〔lawyer_name〕〔address〕〔postal_code〕〔phone〕〔fax〕〔email〕〔deliver_agent〕〔second_lawyer〕
_TOKEN_RE = re.compile(r"〔(" + "|".join(TOKEN_FIELDS) + r")〕")

WRAPPED_RE = re.compile(r"^(\[.*\]|〔.*〕|<.*>)$")
MARKER_RE = re.compile(
    r"(placeholder|tbd|todo|fill[- ]?in|待填|待補|待確認|xxx)",
    re.IGNORECASE,
)
PLACEHOLDER_RE = re.compile(
    r"(\[.*\]|〔.*〕|<.*>|placeholder|tbd|todo|fill[- ]?in|待填|待補|待確認|xxx)",
    re.IGNORECASE,
)


def _validate_value(field: str, value) -> None:
    if not isinstance(value, str):
        raise OfficeProfileError(f"office_profile.{field} 必須是字串，收到 {type(value).__name__}")
    if value.strip() == "":
        raise OfficeProfileError(f"office_profile.{field} 不得為空字串")
    if WRAPPED_RE.match(value.strip()):
        raise OfficeProfileError(f"office_profile.{field} 是 placeholder 值：{value!r}")
    if MARKER_RE.search(value):
        raise OfficeProfileError(f"office_profile.{field} 含 placeholder 標記：{value!r}")


def load_office_profile(config_path) -> dict:
    """載入並驗證 office_profile。任何失敗一律拋 OfficeProfileError。"""
    path = Path(config_path)
    if not path.is_file():
        raise OfficeProfileError(f"找不到 --config 設定檔：{path}")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise OfficeProfileError(f"設定檔無法解析：{path}（{exc}）") from exc
    if not isinstance(data, dict):
        raise OfficeProfileError("設定檔頂層必須是 JSON 物件")

    for field in REQUIRED_FIELDS:
        if field not in data:
            raise OfficeProfileError(f"office_profile 缺欄：{field}")
        _validate_value(field, data[field])
    for field in OPTIONAL_FIELDS:
        if field in data:
            _validate_value(field, data[field])
    unknown = sorted(set(data) - set(REQUIRED_FIELDS) - set(OPTIONAL_FIELDS))
    if unknown:
        raise OfficeProfileError(f"office_profile 有未知欄位：{', '.join(unknown)}")
    return data


def apply_office_tokens(text: str, profile: dict) -> str:
    """把 ``〔field〕`` token 替換成 office_profile 值；未知 token 原樣保留。"""
    def _sub(m: re.Match) -> str:
        field = m.group(1)
        return str(profile[field]) if field in profile else m.group(0)

    return _TOKEN_RE.sub(_sub, text)


def find_unresolved_tokens(text: str, profile: dict) -> list[str]:
    """回傳文字中「設定檔沒有提供值」的 token 欄位名（依出現順序、可重複）。

    例如選填的 ``〔email〕`` 在設定檔沒寫 email 時：``apply_office_tokens`` 會原樣保留，
    正式產物必須改為報錯，不得把 token 當成已注入。
    """
    return [m.group(1) for m in _TOKEN_RE.finditer(text) if m.group(1) not in profile]
