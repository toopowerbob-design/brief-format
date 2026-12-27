"""Word 轉 PDF，過程不搶前景。

兩條路：Mac 用你自己的 Microsoft Word，在背景隱藏執行，版面和 Word 一致；
其他系統用 LibreOffice，沒有視窗，但斷行可能和 Word 不同，適合預覽。
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path

from brief_format.pipeline import BriefFormatError, _guard_docx, _publish, _same

MAC_WORD = Path("/Applications/Microsoft Word.app")
MAC_OFFICE = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
KAI = re.compile(r"kai|標楷|楷", re.I)


def _soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    windows = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice/program/soffice.exe"
    return next((str(p) for p in (MAC_OFFICE, windows) if p.exists()), None)


def _pick(engine: str) -> str:
    if engine == "auto":
        engine = "word" if sys.platform == "darwin" and MAC_WORD.exists() else "libreoffice"
    if engine == "word" and sys.platform != "darwin":
        raise BriefFormatError("背景 Word 轉檔目前只支援 Mac。Windows 請在 Word 裡另存成 PDF，"
                               "或改用 --engine libreoffice 產生預覽。", 1)
    if engine == "word" and not MAC_WORD.exists():
        raise BriefFormatError("這台 Mac 沒有安裝 Microsoft Word；可改用 --engine libreoffice 產生預覽。", 1)
    if engine == "libreoffice" and not _soffice():
        raise BriefFormatError("找不到 LibreOffice。請先安裝，或直接在 Word 裡另存成 PDF。", 1)
    return engine


def _with_word(source: Path, target: Path, timeout: int) -> None:
    script = Path(__file__).parent / "engine" / "mac_word_pdf.py"
    done = subprocess.run([sys.executable, str(script), "convert", str(source), str(target),
                           "--timeout", str(timeout), "--lock-wait", str(timeout)], capture_output=True, text=True)
    if done.returncode:
        raise BriefFormatError("PDF 沒有產生。\n" + (done.stderr or done.stdout).strip()[-800:], done.returncode)


def _with_libreoffice(source: Path, target: Path, work: Path, timeout: int) -> None:
    # 使用獨立的設定夾：不碰你正在開的 LibreOffice，也不會跳出視窗
    command = [_soffice(), f"-env:UserInstallation={(work / 'profile').as_uri()}", "--headless", "--norestore",
               "--convert-to", "pdf", "--outdir", str(work), str(source)]
    try:
        done = subprocess.run(command, capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired as exc:
        raise BriefFormatError(f"LibreOffice 超過 {timeout} 秒沒有完成，已停止。", 4) from exc
    made = work / (source.stem + ".pdf")
    if done.returncode or not made.exists():
        raise BriefFormatError("LibreOffice 沒有產生 PDF。\n" + (done.stderr or done.stdout).strip()[-400:], 4)
    if made != target:
        os.replace(made, target)


def fonts_in(path: Path) -> set[str]:
    """讀出 PDF 實際使用的字型名稱。"""
    raw = path.read_bytes()
    chunks = [raw]
    for match in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", raw, re.S):
        try:
            chunks.append(zlib.decompress(match[1]))
        except zlib.error:
            continue
    names = {m for chunk in chunks for m in re.findall(rb"/BaseFont\s*/([^\s/<>\[\]()]+)", chunk)}
    return {n.decode("latin-1").split("+")[-1] for n in names}


def convert(source, output=None, *, engine="auto", force=False, timeout=180) -> tuple[Path, list[str]]:
    source = Path(source)
    output = Path(output) if output else source.with_suffix(".pdf")
    if not source.is_file():
        raise BriefFormatError(f"找不到輸入檔：{source}", 1)
    if source.suffix.lower() != ".docx" or output.suffix.lower() != ".pdf" or _same(source, output):
        raise BriefFormatError("用法：輸入 .docx，輸出 .pdf。", 1)
    if output.exists() and not force:
        raise BriefFormatError(f"{output} 已經存在；要覆蓋請加 --force", 2)
    if not output.parent.is_dir():
        raise BriefFormatError(f"輸出資料夾不存在：{output.parent}", 1)
    _guard_docx(source)
    engine = _pick(engine)
    with tempfile.TemporaryDirectory(prefix="brief-format-pdf-") as tmp:
        work = Path(tmp).resolve()
        copy, made = work / "in.docx", work / "out.pdf"
        shutil.copyfile(source, copy)
        if engine == "word":
            _with_word(copy, made, timeout)
        else:
            _with_libreoffice(copy, made, work, timeout)
        if not made.exists() or made.read_bytes()[:5] != b"%PDF-":
            raise BriefFormatError("轉出來的檔案不是有效的 PDF，已停止。", 4)
        notes = []
        fonts = fonts_in(made)
        if fonts and not any(KAI.search(name) for name in fonts):
            notes.append(f"提醒：PDF 裡沒有楷體，實際用的是 {'、'.join(sorted(fonts))}。請確認這台電腦裝了標楷體。")
        if engine == "libreoffice":
            notes.append("提醒：這是 LibreOffice 轉的，斷行和頁數可能和 Word 不同，正式遞狀請用 Word 轉。")
        _publish(made, output)
    return output, notes
