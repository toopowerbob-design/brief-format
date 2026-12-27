"""載入排版引擎。引擎模組彼此以頂層名稱匯入，集中在這裡處理路徑。"""

import os
import sys

_ENGINE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "engine")
if _ENGINE not in sys.path:
    sys.path.insert(0, _ENGINE)

import apply_numbering  # noqa: E402
import build_brief  # noqa: E402
import char_assert  # noqa: E402
import doctor_brief  # noqa: E402
import docx_safety  # noqa: E402
import format_brief  # noqa: E402
import header_tail_rules  # noqa: E402

__all__ = ["apply_numbering", "build_brief", "char_assert", "doctor_brief",
           "docx_safety", "format_brief", "header_tail_rules"]
