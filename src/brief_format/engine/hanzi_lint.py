"""簡體字殘留檢查：唯讀，只回報、不改字、不中斷建狀。"""
from __future__ import annotations

import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

try:
    import tw_gate as _gate
    _GATE_OK = True
    _GATE_ERR = ""
except Exception as _exc:  # noqa: BLE001 - 缺字集不得害 build 掛掉
    _GATE_OK = False
    _GATE_ERR = repr(_exc)[:120]

NAME_LIKE_FP = set("献么冲恒温样")

MAX_REPORT_LINES = 12          # 報告行數上限，避免整篇簡體時洗版


def scan_lines(raw_lines):
    """回傳 [(行號, 該行文字, 命中的簡體字 list)]。唯讀，不改 raw_lines。"""
    hits = []
    if not _GATE_OK:
        return hits
    for i, ln in enumerate(raw_lines, 1):
        if not ln or not ln.strip():
            continue
        found = _gate.find_simplified(ln)
        if found:
            hits.append((i, ln, found))
    return hits


def scan_invisible(raw_lines):
    """零寬／變體選擇符／全形空白——打進系統或貼進 Word 都會造成比對與檢索異常。"""
    out = []
    if not _GATE_OK:
        return out
    for i, ln in enumerate(raw_lines, 1):
        bad = _gate.find_invisible(ln) if hasattr(_gate, "find_invisible") else []
        if bad:
            out.append((i, ln, bad))
    return out


def build_preflight(raw_lines, source_path=None):
    """回傳要併入 build warnings 的字串清單。

    🔴 契約（比照 party_lint.build_preflight）：不得 raise、不得 sys.exit、
       不得寫檔、不得改動 raw_lines。任何未預期例外一律降級為一條警告。
    """
    try:
        if not _GATE_OK:
            return [f"繁簡檢查：無法執行（字集載入失敗：{_GATE_ERR}）——本次未檢查，請人工確認"]

        warnings = []
        hits = scan_lines(raw_lines)
        if hits:
            shown = hits[:MAX_REPORT_LINES]
            for lineno, ln, found in shown:
                chars = "".join(found)
                name_hint = ""
                if set(found) & NAME_LIKE_FP:
                    name_hint = "（若為當事人法定姓名或引用中國法規原文則屬正確，請確認後忽略）"
                warnings.append(
                    f"繁簡：第 {lineno} 行含簡體字「{chars}」{name_hint}：{ln.strip()[:36]}"
                )
            if len(hits) > MAX_REPORT_LINES:
                warnings.append(f"繁簡：另有 {len(hits) - MAX_REPORT_LINES} 行含簡體字（未逐行列出）")
            warnings.append("繁簡：🔴 請人工確認並改字；系統刻意不自動轉換"
                            "（自動轉會毀掉『系爭→係爭』『准許→準許』『台上字→臺上字』與當事人姓名）")

        inv = scan_invisible(raw_lines)
        for lineno, ln, bad in inv[:MAX_REPORT_LINES]:
            codes = "、".join(c for _, c in bad)
            warnings.append(f"繁簡：第 {lineno} 行含不可見字元（{codes}）：{ln.strip()[:36]}")

        return warnings
    except Exception as exc:  # noqa: BLE001 - 雙保險，與 party_lint 同款
        return [f"繁簡檢查：無法判定（preflight 內部錯誤：{repr(exc)[:80]}）"]


def main():
    ap = argparse.ArgumentParser(
        description="書狀繁簡體 lint（唯讀；偵測不轉換）")
    ap.add_argument("file", help="書狀 MD／純文字檔")
    ap.add_argument("--json", action="store_true", help="輸出 JSON")
    ap.add_argument("--suggest", action="store_true",
                    help="附上建議正體寫法（🔴 僅供人工參考，絕不可自動套用）")
    args = ap.parse_args()

    if not os.path.isfile(args.file):
        print(f"找不到檔案：{args.file}", file=sys.stderr)
        return 64
    if not _GATE_OK:
        print(f"字集載入失敗：{_GATE_ERR}", file=sys.stderr)
        return 4

    with open(args.file, encoding="utf-8", errors="replace") as fh:
        raw_lines = fh.read().splitlines()

    hits = scan_lines(raw_lines)
    inv = scan_invisible(raw_lines)

    if args.json:
        import json
        payload = {
            "file": args.file,
            "simplified": [
                {"line": n, "chars": f, "text": t.strip()[:80],
                 "suggest": (_gate.suggest(t.strip()) if args.suggest else None),
                 "maybe_name": bool(set(f) & NAME_LIKE_FP)}
                for n, t, f in hits
            ],
            "invisible": [{"line": n, "marks": [c for _, c in b]} for n, b, in
                          [(n, b) for n, _, b in inv]],
            "clean": not hits and not inv,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0 if payload["clean"] else 2

    if not hits and not inv:
        print(f"✅ 繁簡檢查通過（{len(raw_lines)} 行，無簡體字、無不可見字元）")
        return 0

    for n, t, f in hits:
        tag = "（可能是姓名／中國法規原文，請確認）" if set(f) & NAME_LIKE_FP else ""
        print(f"🔴 第 {n} 行 簡體「{''.join(f)}」{tag}")
        print(f"     {t.strip()[:70]}")
        if args.suggest:
            print(f"     建議（僅供參考，勿自動套用）：{_gate.suggest(t.strip())}")
    for n, t, b in inv:
        print(f"🔴 第 {n} 行 不可見字元 {[c for _, c in b]}：{t.strip()[:50]}")
    print(f"\n共 {len(hits)} 行含簡體、{len(inv)} 行含不可見字元。")
    print("🔴 系統刻意不自動轉換：自動轉會毀掉『系爭→係爭』『准許→準許』"
          "『台上字→臺上字』與當事人姓名。請人工逐處確認。")
    return 2


if __name__ == "__main__":
    sys.exit(main())
