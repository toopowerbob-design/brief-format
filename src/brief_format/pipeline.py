"""三個動作：build（純文字 → Word）、format（既有 Word → 重新排版）、check（只檢查）。

所有中間檔都放在私有暫存資料夾，全部成功才把成品搬到目的地；失敗時目的地不會多出任何檔案，
原稿在任何情況下都不會被改寫。
"""

from __future__ import annotations

import contextlib
import io
import os
import re
import shutil
import tempfile
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from docx.oxml.ns import qn

from brief_format import office_profile, stamp
from brief_format.engine_path import (
    apply_numbering, build_brief, char_assert, doctor_brief, docx_safety, format_brief, header_tail_rules,
)

TEXT_EXTS = (".txt", ".md", ".markdown")
FONTS = {"kai": "標楷體", "tw-kai": "全字庫正楷體"}
MAX_UNZIPPED = 200 * 1024 * 1024


class BriefFormatError(Exception):
    """可直接顯示給使用者的錯誤。code：2＝擋下，1＝輸入或環境問題，4＝編號不一致。"""

    def __init__(self, message: str, code: int = 2, log: str = "", report: str = ""):
        super().__init__(message)
        self.code, self.log, self.report = code, log, report


@dataclass
class Result:
    output: Path
    report: str
    log: str
    numbering: str = ""
    findings: list[str] = field(default_factory=list)


def _same(a: Path, b: Path) -> bool:
    if a.exists() and b.exists():
        return os.path.samefile(a, b)
    return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))


def _guard_paths(source: Path, output: Path, report: Path | None, force: bool, exts: tuple[str, ...]) -> None:
    if not source.is_file():
        raise BriefFormatError(f"找不到輸入檔：{source}", 1)
    if source.suffix.lower() not in exts:
        raise BriefFormatError(f"這個動作只接受 {'／'.join(exts)}，收到的是 {source.name}", 1)
    if output.suffix.lower() != ".docx":
        raise BriefFormatError("輸出檔名必須以 .docx 結尾", 1)
    targets = [output] + ([report] if report else [])
    for target in targets:
        if _same(source, target):
            raise BriefFormatError("輸出不可以和原稿是同一個檔案；原稿永遠不會被改寫。", 2)
        if not target.parent.is_dir():
            raise BriefFormatError(f"輸出資料夾不存在：{target.parent}", 1)
        if target.exists() and not force:
            raise BriefFormatError(f"{target} 已經存在；要覆蓋請加 --force", 2)
    if report and _same(output, report):
        raise BriefFormatError("成品與報告不可以是同一個檔案", 2)


def _use_font(font: str) -> None:
    """設定全文字型。標楷體是 Windows 與 Office 內建；全字庫正楷體可免費下載、缺字較少。"""
    if font not in FONTS:
        raise BriefFormatError(f"字型只能選 {'、'.join(FONTS)}", 1)
    name = FONTS[font]
    format_brief.FONT_NAME = format_brief.NORMAL_EAST_ASIA_FONT = name
    for layout in format_brief.PROFILE_CONFIGS.values():
        layout["font_name"] = name


def _guard_docx(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as archive:
            if sum(item.file_size for item in archive.infolist()) > MAX_UNZIPPED:
                raise BriefFormatError("這份 Word 解壓後超過 200 MB，拒絕處理。", 2)
            if "word/document.xml" not in archive.namelist():
                raise BriefFormatError("這不是 Word 文件（.docx）。", 1)
    except zipfile.BadZipFile as exc:
        raise BriefFormatError("檔案毀損，或不是 .docx（舊版 .doc 請先另存成 .docx）。", 1) from exc


def _explain_numbering(exc: BaseException, args) -> str:
    """把編號不一致說清楚：哪一段、原稿寫什麼、照順序應該是什麼。"""
    cause = exc
    while cause is not None and not hasattr(cause, "mismatches"):
        cause = cause.__cause__
    if cause is not None:
        plan, problems = cause.plan, list(cause.mismatches)
    else:
        try:
            plan, problems, _, _, _ = apply_numbering._numbering_plan(format_brief.Document(args[0]))
        except Exception:  # noqa: BLE001 - 只是補充說明，失敗時退回原訊息
            plan, problems = [], []
    lines = _numbering_lines(plan, problems)
    return "編號和順序對不上，已停止，沒有產生檔案。\n" + "\n".join(f"・{x}" for x in lines or [str(exc)])


def _numbering_lines(plan, problems) -> list[str]:
    texts = {item["paragraph_index"]: item["para"].text.strip() for item in plan}
    lines = []
    for problem in problems:
        found = re.match(r"第 (\d+) 段層級 \d+：原死編號「(.+?)」→ 自動編號將顯示「(.+?)」", problem)
        if found:
            text = texts.get(int(found[1]) - 1, found[2])
            lines.append(f"「{text[:24]}{'…' if len(text) > 24 else ''}」：照順序應該是「{found[3]}」")
        else:
            lines.append(problem.split("；LiveList")[0])
    return lines


def _has_page_field(part) -> bool:
    codes = [e.text or "" for e in part._element.iter(qn("w:instrText"))]
    codes += [e.get(qn("w:instr")) or "" for e in part._element.iter(qn("w:fldSimple"))]
    return any(re.search(r"\bPAGE\b", code) for code in codes)


def _page_number_state(doc) -> str:
    """ok＝頁尾有頁碼；empty＝頁首頁尾都空著，可以補；custom＝已有別的內容，只提醒。"""
    if all(_has_page_field(s.footer) for s in doc.sections):
        return "ok"
    for section in doc.sections:
        parts = [section.header, section.footer, section.first_page_header, section.first_page_footer,
                 section.even_page_header, section.even_page_footer]
        for part in parts:
            if part.is_linked_to_previous:
                continue
            if any((t.text or "").strip() for t in part._element.iter(qn("w:t"))) or _has_page_field(part) \
                    or any(True for _ in part._element.iter(qn("w:drawing"), qn("w:pict"), qn("w:tbl"))):
                return "custom"
    return "empty"


def _add_page_number(path: Path, layout: str | None) -> str:
    doc = format_brief.Document(str(path))
    if _page_number_state(doc) != "empty":
        return ""
    format_brief.add_page_footer(doc, format_brief.resolve_profile(layout)[1])
    doc.save(str(path))
    return "## 已套用的格式變更\n\n### 頁碼\n- 頁面底端加上「第 X 頁，共 Y 頁」"


def _content_findings(path: Path, level: str = "提醒") -> list[str]:
    """文字內容要人看一眼的地方：待填、跳號、疑似錯字。只看不改。"""
    doc = format_brief.Document(str(path))
    found, typos = [], []
    for para in doc.paragraphs:
        text = para.text.strip()
        if header_tail_rules.RE_PLACEHOLDER.search(text):
            found.append(f"{level}：還有待填的地方：「{text[:40]}」")
        hits = [(wrong, right) for wrong, right in format_brief.TYPO_MAP.items() if wrong in text]
        hits += [(m[0], right) for rule, right, _ in format_brief.CONTEXT_TYPO_RULES for m in rule.finditer(text)]
        typos += [f"提醒：「{wrong}」是否應為「{right}」？在「{text[:24]}」這一段" for wrong, right in hits]
    plan, problems, *_ = apply_numbering._numbering_plan(doc)
    found += [f"{level}：編號跳號或重號：{line}" for line in _numbering_lines(plan, problems)]
    if _page_number_state(doc) != "ok":
        found.append("提醒：頁面底端沒有頁碼。民事訴訟書狀規則第 3 條要求電腦製作的書狀在頁面底端編列頁碼")
    return list(dict.fromkeys(found + typos))


def _describe(item) -> str:
    where = f"第 {item.paragraph} 段：" if item.paragraph is not None else ""
    return f"{'問題' if item.level == 'ERROR' else '提醒'}：{where}{item.message}"


def _call(func, *args, **kwargs):
    """執行引擎函式並收集輸出；把引擎的各種中止方式統一成 BriefFormatError。"""
    buffer = io.StringIO()
    try:
        with contextlib.redirect_stdout(buffer), contextlib.redirect_stderr(buffer):
            value = func(*args, **kwargs)
        return value, buffer.getvalue()
    except SystemExit as exc:
        log = buffer.getvalue()
        code = exc.code if isinstance(exc.code, int) else 1
        raise BriefFormatError(log.strip() or "排版引擎中止", code or 1, log) from exc
    except apply_numbering.RenumberingMismatchError as exc:
        raise BriefFormatError(_explain_numbering(exc, args), 4, buffer.getvalue()) from exc
    except (format_brief.CharAssertionBlocked, docx_safety.DocxSafetyError) as exc:
        raise BriefFormatError(f"文字保全檢查沒有通過，已停止，沒有產生檔案。\n{exc}", 2, buffer.getvalue()) from exc
    except BriefFormatError:
        raise
    except Exception as exc:  # noqa: BLE001 - 對外邊界：任何未預期錯誤都不得留下成品
        raise BriefFormatError(f"排版失敗：{type(exc).__name__}：{exc}", 1, buffer.getvalue()) from exc


def _profile(config):
    if not config:
        return None
    try:
        return office_profile.load_office_profile(config)
    except office_profile.OfficeProfileError as exc:
        raise BriefFormatError(f"事務所設定檔有問題：{exc}", 2) from exc


def _uniform_look(path: Path, layout: str | None) -> str:
    """整理既有 Word 時統一字級、置中章節標題，和從純文字建立的成品一致；只動格式，不動文字。"""
    _, rules = format_brief.resolve_profile(layout)
    before = char_assert.snapshot_docx(path)
    doc = format_brief.Document(str(path))
    roles, _ = build_brief.classify_lines([p.text for p in doc.paragraphs])
    for index, (para, role) in enumerate(zip(doc.paragraphs, roles)):
        text = "".join(para.text.split())
        if not text or build_brief.is_ending_date_line(para.text) or (
                index == 0 and len(text) <= 20 and format_brief.is_brief_name(text)):
            continue
        build_brief.set_build_body_font_size(para, rules)
        if role == "SECTION":
            para.alignment = 1
            para.paragraph_format.left_indent = para.paragraph_format.first_line_indent = 0
            for run in para.runs:
                run.font.bold = True
        elif role == "HEADER" and "：" not in text:
            para.paragraph_format.left_indent = para.paragraph_format.first_line_indent = 0
    doc.save(str(path))
    if char_assert.compare_snapshots(before, char_assert.snapshot_docx(path)):
        raise BriefFormatError("統一字級時文字出現變動，已停止，沒有產生檔案。", 2)
    size = rules["build"]["body_font_size_pt"]
    return f"## 已套用的格式變更\n\n### 字級\n- 內文統一為 {size:g} 點，章節標題置中加粗\n"


_LEADING_NUMBER = re.compile(r"^\s*[（(]?[壹貳參肆伍陸柒捌玖拾一二三四五六七八九十百\d]+[)）、.．]\s*")


def _letters(text: str) -> str:
    """只留文字與數字：空白、標點、全半形的差異不算內容。"""
    return "".join(c for c in unicodedata.normalize("NFKC", text) if unicodedata.category(c)[0] in "LN")


def _missing_lines(source_text: str, path: Path) -> list[str]:
    """原稿有、成品找不到的行。獨立於引擎自己的比對，直接拿最初的原稿對最後的成品。"""
    whole = "".join(_letters(p.text) for p in format_brief.Document(str(path)).paragraphs)
    wanted, missing = Counter(), []
    for line in source_text.splitlines():
        if line.lstrip().startswith("<!--") or not _letters(line):
            continue
        full, bare = _letters(line), _letters(_LEADING_NUMBER.sub("", line))
        wanted[bare] += 1
        if full not in whole and whole.count(bare) < wanted[bare]:
            missing.append(line.strip())
    return missing


def _summary(source: Path, parts: list[str], findings: list[str]) -> str:
    """從引擎的技術紀錄整理出使用者要看的部分：改了什麼、哪些要自己確認。"""
    changed, confirm = [], [f.split("：", 1)[1] for f in findings]
    section = group = ""
    for line in "\n".join(parts).splitlines():
        if line.startswith("## "):
            section, group = line[3:].strip(), ""
        elif line.startswith("### "):
            group = line[4:].strip()
        elif line.startswith("- ") and section == "已套用的格式變更":
            changed.append(f"{group}：{line[2:]}" if group else line[2:])
        elif section == "狀頭狀尾規則" and (note := re.match(r"- \[\w+\] (【建議，未改】)?(.+)", line)):
            (confirm if note[1] else changed).append(f"狀頭狀尾：{'可考慮' if note[1] else ''}{note[2]}")
        elif line.startswith("- ") and "是否應為" not in line and any(
                key in section for key in ("確認", "疑似", "警告", "警示")):
            confirm.append(f"{group}：{line[2:]}" if group else line[2:])
    out = [f"# 排版報告：{source.name}", "", "> 含案件內容，請勿公開。", "", "## 改了什麼", ""]
    out += [f"- {item}" for item in dict.fromkeys(changed)] or ["- 版面已符合規則，沒有變更"]
    out += ["", "## 請你確認", ""]
    out += [f"- {item}" for item in dict.fromkeys(confirm)] or ["- 沒有"]
    return "\n".join(out + ["", "## 技術紀錄", ""])


def _finish(staged: Path, work: Path, source: Path, output: Path, report: Path | None,
            profile, parts: list[str], log: str, blank_metadata: bool) -> Result:
    if profile:
        _, more = _call(stamp.stamp_office, str(staged), profile)
        log += more
    elif blank_metadata:
        _call(stamp.scrub_anonymous, str(staged))
    diagnostics, _ = _call(doctor_brief.doctor_document, staged)
    content, _ = _call(_content_findings, staged)
    findings = [_describe(d) for d in diagnostics] + content
    text = _summary(source, parts, findings) + "\n\n".join(p.strip() for p in parts if p.strip()) + "\n"
    text = text.replace(os.path.realpath(work) + os.sep, "").replace(str(work) + os.sep, "")
    _publish(staged, output)
    if report:
        note = work / "report.md"
        note.write_text(text, encoding="utf-8")
        _publish(note, report)
    return Result(output, text, log, findings=findings)


def _publish(staged: Path, target: Path) -> None:
    """先複製到目的地同資料夾再改名：成品要嘛完整出現，要嘛完全不出現。"""
    handle, temporary = tempfile.mkstemp(prefix=".brief-format-", dir=target.parent)
    os.close(handle)
    try:
        shutil.copyfile(staged, temporary)
        os.chmod(temporary, 0o644)
        os.replace(temporary, target)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def _read_text(path: Path) -> str:
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "cp950"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise BriefFormatError("文字檔不是 UTF-8 或 Big5 編碼，請另存成 UTF-8。", 1)


def build(source, output, *, config=None, report=None, force=False, autonumber=True, allow_renumber=False,
          allow_pending=False, layout=None, our_party=(), font="kai") -> Result:
    _use_font(font)
    source, output = Path(source), Path(output)
    report = Path(report) if report else None
    _guard_paths(source, output, report, force, TEXT_EXTS)
    profile = _profile(config)
    text = _read_text(source)
    if profile:
        text = office_profile.apply_office_tokens(text, profile)
    if not text.strip():
        raise BriefFormatError("輸入檔是空的。", 1)
    with tempfile.TemporaryDirectory(prefix="brief-format-") as tmp:
        work = Path(tmp)
        copy, staged, note = work / (source.stem + ".md"), work / "out.docx", work / "build.md"
        copy.write_text(text, encoding="utf-8")
        header_tail_rules.configure_office(profile)
        try:
            _, log = _call(build_brief.build_brief, str(copy), str(staged), str(note),
                           allow_pending=allow_pending, profile=layout, assert_strict=True,
                           livelist=autonumber, allow_renumber=allow_renumber,
                           our_party=list(our_party), redpen_rules=True)
        except BriefFormatError as exc:
            exc.report = note.read_text("utf-8") if note.exists() else ""
            raise
        finally:
            header_tail_rules.configure_office(None)
        parts = [note.read_text("utf-8")]
        missing = _missing_lines(text, staged)
        if missing and not profile:
            raise BriefFormatError("原稿有幾行在成品裡找不到，已停止，沒有產生檔案。\n"
                                   + "\n".join(f"・「{line[:40]}」" for line in missing), 2, log, parts[0])
        if missing:  # 有設定檔時，律師聯絡資料會換成設定檔的內容
            parts.append("## 請確認\n\n" + "\n".join(f"- 原稿這一行已換成設定檔的內容：「{m[:40]}」" for m in missing))
        return _finish(staged, work, source, output, report, profile, parts, log, blank_metadata=True)


def reformat(source, output, *, config=None, report=None, force=False, autonumber=True, allow_renumber=False,
             layout=None, font="kai", keep_size=False) -> Result:
    _use_font(font)
    source, output = Path(source), Path(output)
    report = Path(report) if report else None
    _guard_paths(source, output, report, force, (".docx",))
    _guard_docx(source)
    profile = _profile(config)
    with tempfile.TemporaryDirectory(prefix="brief-format-") as tmp:
        work = Path(tmp)
        copy, staged, note = work / source.name, work / "out.docx", work / "format.md"
        shutil.copyfile(source, copy)
        try:
            _, log = _call(format_brief.format_brief, str(copy), str(staged), str(note),
                           profile=layout, assert_strict=True,
                           layout_char_width=None if keep_size else format_brief.char_width_for_font_size(
                               format_brief.resolve_profile(layout)[1]["build"]["body_font_size_pt"]))
        except BriefFormatError as exc:
            exc.report = note.read_text("utf-8") if note.exists() else ""
            raise
        parts = [note.read_text("utf-8")]
        parts += [p.read_text("utf-8") for p in sorted(work.glob("*.md")) if p != note]
        if not keep_size:
            uniform, _ = _call(_uniform_look, staged, layout)
            parts.append(uniform)
        page_note, _ = _call(_add_page_number, staged, layout)
        if page_note:
            parts.append(page_note)
        if autonumber:
            numbered, numbering_note = work / "numbered.docx", work / "numbering.md"
            _, more = _call(apply_numbering.apply_numbering, str(staged), str(numbered), str(numbering_note),
                            allow_renumber=allow_renumber)
            log += more
            staged = numbered
            if numbering_note.exists():
                detail = numbering_note.read_text("utf-8")
                count = re.search(r"綁定自動編號段落：(\d+)", detail)
                if count and int(count[1]):
                    parts.append(f"## 已套用的格式變更\n\n### 編號\n- {count[1]} 段改成 Word 自動編號")
                parts.append("## 自動編號紀錄\n\n" + detail)
        return _finish(staged, work, source, output, report, profile, parts, log, blank_metadata=False)


def check(source) -> list[str]:
    source = Path(source)
    if not source.is_file():
        raise BriefFormatError(f"找不到輸入檔：{source}", 1)
    _guard_docx(source)
    diagnostics, _ = _call(doctor_brief.doctor_document, source)
    content, _ = _call(_content_findings, source, "問題")
    return [_describe(item) for item in diagnostics] + content
