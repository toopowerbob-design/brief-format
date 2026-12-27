"""brief-format 指令列入口。"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from brief_format import __version__


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="brief-format", description="台灣訴訟書狀自動排版：完全離線，不改你的文字。")
    parser.add_argument("--version", action="version", version=f"brief-format {__version__}")
    actions = parser.add_subparsers(dest="action", required=True)

    def common(sub):
        sub.add_argument("input")
        sub.add_argument("output")
        sub.add_argument("--config", help="事務所設定檔（JSON），選填")
        sub.add_argument("--report", help="另存排版報告（Markdown）")
        sub.add_argument("--force", action="store_true", help="輸出檔已存在時覆蓋")
        sub.add_argument("--no-autonumber", action="store_true", help="保留手打編號，不轉成 Word 自動編號")
        sub.add_argument("--allow-renumber", action="store_true", help="原稿跳號或重號時，照順序重新編號")
        sub.add_argument("--constitutional", action="store_true", help="憲法訴訟書狀版面")
        sub.add_argument("--font", choices=["kai", "tw-kai"], default="kai",
                         help="kai＝標楷體（預設，Windows 內建）；tw-kai＝全字庫正楷體（需自行安裝）")
        sub.add_argument("--pdf", action="store_true", help="排版後直接再出一份同名的 PDF")
        sub.add_argument("--json", action="store_true", help="以 JSON 輸出結果，供程式串接")

    build = actions.add_parser("build", help="純文字或 Markdown → 排好版的 Word")
    common(build)
    build.add_argument("--allow-pending", action="store_true", help="允許文中還有 [待填] 時先出草稿")
    build.add_argument("--our-party", action="append", default=[], help="我方姓名，可重複；只用來提醒列名順序")
    reformat = actions.add_parser("format", help="既有 Word → 重新排版（原檔不動）")
    common(reformat)
    reformat.add_argument("--keep-size", action="store_true", help="保留原稿的字級與章節標題樣式（預設統一）")
    check = actions.add_parser("check", help="只檢查 Word 版面，不改檔")
    check.add_argument("input")
    check.add_argument("--json", action="store_true")
    pdf = actions.add_parser("pdf", help="Word → PDF，在背景進行，不搶你正在用的視窗")
    pdf.add_argument("input")
    pdf.add_argument("output", nargs="?", help="省略時存成同名的 .pdf")
    pdf.add_argument("--engine", choices=["auto", "word", "libreoffice"], default="auto",
                     help="auto＝Mac 有裝 Word 就用 Word，否則用 LibreOffice")
    pdf.add_argument("--force", action="store_true", help="輸出檔已存在時覆蓋")
    pdf.add_argument("--timeout", type=int, default=180, help="轉檔逾時秒數")
    pdf.add_argument("--json", action="store_true")
    serve = actions.add_parser("serve", help="開啟網頁介面")
    serve.add_argument("--host", default="127.0.0.1")
    serve.add_argument("--port", type=int, default=8080)
    serve.add_argument("--config", help="事務所設定檔（JSON），選填")
    return parser


def main(argv=None) -> int:
    parser = _parser()
    args = parser.parse_args(argv)
    if args.action == "serve":
        from brief_format import web
        return web.serve(args.host, args.port, args.config)

    from brief_format import pipeline
    if getattr(args, "allow_renumber", False) and args.no_autonumber:
        parser.error("--allow-renumber 與 --no-autonumber 不能同時使用")
    try:
        if args.action == "check":
            findings = pipeline.check(args.input)
            bad = any(item.startswith("問題") for item in findings)
            print(json.dumps({"ok": not bad, "findings": findings}, ensure_ascii=False) if args.json
                  else "\n".join(findings))
            return 2 if bad else 0
        if args.action == "pdf":
            from brief_format import pdf
            output, notes = pdf.convert(args.input, args.output, engine=args.engine, force=args.force,
                                        timeout=args.timeout)
            print(json.dumps({"ok": True, "output": str(output), "findings": notes}, ensure_ascii=False) if args.json
                  else "\n".join([f"完成：{output}"] + ["  " + n for n in notes]))
            return 0
        pdf_path = Path(args.output).with_suffix(".pdf") if args.pdf else None
        if pdf_path and pdf_path.exists() and not args.force:
            raise pipeline.BriefFormatError(f"{pdf_path} 已經存在；要覆蓋請加 --force", 2)
        options = dict(config=args.config, report=args.report, force=args.force,
                       autonumber=not args.no_autonumber, allow_renumber=args.allow_renumber,
                       layout="cons" if args.constitutional else None, font=args.font)
        if args.action == "build":
            result = pipeline.build(args.input, args.output, allow_pending=args.allow_pending,
                                    our_party=args.our_party, **options)
        else:
            result = pipeline.reformat(args.input, args.output, keep_size=args.keep_size, **options)
    except pipeline.BriefFormatError as exc:
        if args.json:
            print(json.dumps({"ok": False, "code": exc.code, "error": str(exc), "report": exc.report},
                             ensure_ascii=False))
        else:
            print(f"停止：{exc}", file=sys.stderr)
            if exc.code == 4:
                print("可以修正原稿；或加 --allow-renumber 照順序重編；或加 --no-autonumber 保留手打編號。", file=sys.stderr)
        return exc.code
    # Word 已經排好；PDF 就算沒轉成，也不影響 Word 成品
    pdf_error, code, findings = None, 0, list(result.findings)
    if pdf_path:
        from brief_format import pdf
        try:
            findings += pdf.convert(result.output, pdf_path, force=args.force)[1]
        except pipeline.BriefFormatError as exc:
            pdf_error, code = str(exc), exc.code
    if args.json:
        print(json.dumps({"ok": True, "output": str(result.output), "report": result.report, "findings": findings,
                          "pdf": str(pdf_path) if pdf_path and not pdf_error else None, "pdf_error": pdf_error},
                         ensure_ascii=False))
        return code
    print(f"完成：{Path(result.output)}")
    if pdf_path and not pdf_error:
        print(f"完成：{pdf_path}")
    for item in findings:
        print(f"  {item}")
    if args.report:
        print(f"報告：{args.report}")
    if pdf_error:
        print(f"Word 已排好，但 PDF 沒有轉成：{pdf_error}", file=sys.stderr)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
