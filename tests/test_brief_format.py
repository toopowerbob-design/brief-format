"""公開測試：全部使用虛構資料。"""
import json
import re
import shutil
import threading
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

from brief_format import pipeline, web
from brief_format.cli import main

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / "examples" / "民事起訴狀.txt"
CONFIG = ROOT / "config" / "office.example.json"
strip = lambda text: re.sub(r"\s+", "", text)


def text_of(path):
    return [strip(p.text) for p in Document(str(path)).paragraphs if strip(p.text)]


@pytest.fixture
def word(tmp_path):
    doc = Document()
    for line in SAMPLE.read_text("utf-8").splitlines():
        doc.add_paragraph(line)
    path = tmp_path / "原稿.docx"
    doc.save(str(path))
    return path


def test_build_uses_native_numbering_and_keeps_text(tmp_path):
    out = tmp_path / "a.docx"
    pipeline.build(SAMPLE, out, report=tmp_path / "a.md")
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    assert xml.count("<w:numPr>") >= 14
    body = "".join(text_of(out))
    assert "被告並未爭執簽名真正" in body and "2.被告並未爭執" not in body
    assert "新臺幣500,000元" in body
    assert str(tmp_path) not in (tmp_path / "a.md").read_text("utf-8")


def test_split_header_label_is_not_a_section_title(tmp_path):
    out = tmp_path / "a.docx"
    pipeline.build(SAMPLE, out)
    para = next(p for p in Document(str(out)).paragraphs if strip(p.text) == "訴訟標的")
    assert para.alignment != 1 and not any(run.bold for run in para.runs)


def test_engine_is_loaded_once():
    from brief_format import engine_path as engine
    assert engine.build_brief.fb is engine.format_brief is engine.apply_numbering.fb is engine.header_tail_rules.fb
    assert engine.apply_numbering.bb is engine.build_brief


@pytest.mark.parametrize("font,name,other", [("kai", "標楷體", "全字庫正楷體"), ("tw-kai", "全字庫正楷體", "標楷體")])
def test_font_choice_reaches_every_part(tmp_path, font, name, other):
    out = tmp_path / "a.docx"
    pipeline.build(SAMPLE, out, font=font)
    parts = zipfile.ZipFile(out)
    xml = "".join(parts.read(n).decode() for n in parts.namelist() if n.startswith("word/") and n.endswith(".xml"))
    assert name in xml and other not in xml


def test_keep_typed_numbers(tmp_path):
    out = tmp_path / "a.docx"
    pipeline.build(SAMPLE, out, autonumber=False)
    assert "2.被告並未爭執" in "".join(text_of(out))


def test_format_never_touches_source(word, tmp_path):
    before = word.read_bytes()
    out = tmp_path / "out.docx"
    pipeline.reformat(word, out)
    assert word.read_bytes() == before
    assert sorted(p.name for p in tmp_path.iterdir()) == ["out.docx", "原稿.docx"]


def test_format_gives_messy_word_one_size_unless_told_not_to(word, tmp_path):
    doc = Document(str(word))
    for i, para in enumerate(doc.paragraphs):
        for run in para.runs:
            run.font.size = Pt(11 + i % 5)
    doc.save(str(word))
    sizes = {}
    for keep in (False, True):
        out = tmp_path / f"{keep}.docx"
        pipeline.reformat(word, out, keep_size=keep)
        sizes[keep] = {run.font.size.pt for p in Document(str(out)).paragraphs for run in p.runs if run.font.size}
    assert sizes[False] == {16, 20}
    assert len(sizes[True]) > 3


def test_format_is_idempotent(word, tmp_path):
    one, two = tmp_path / "1.docx", tmp_path / "2.docx"
    pipeline.reformat(word, one)
    pipeline.reformat(one, two)
    assert text_of(one) == text_of(two)


def test_same_file_is_refused_even_with_force(word, tmp_path):
    before = word.read_bytes()
    link = tmp_path / "link.docx"
    link.symlink_to(word)
    for target in (word, link):
        assert main(["format", str(word), str(target), "--force"]) == 2
    assert main(["format", str(word), str(tmp_path / "o.docx"), "--report", str(word), "--force"]) == 2
    assert word.read_bytes() == before


def test_existing_output_needs_force(word, tmp_path):
    out = tmp_path / "o.docx"
    out.write_bytes(b"keep")
    assert main(["format", str(word), str(out)]) == 2
    assert out.read_bytes() == b"keep"
    assert main(["format", str(word), str(out), "--force"]) == 0


def test_wrong_number_is_explained_in_both_modes(tmp_path):
    source = tmp_path / "in.txt"
    source.write_text(SAMPLE.read_text("utf-8").replace("二、訴訟費用", "四、訴訟費用"), "utf-8")
    pipeline.build(source, tmp_path / "typed.docx", autonumber=False)
    for run, path in ((pipeline.build, source), (pipeline.reformat, tmp_path / "typed.docx")):
        with pytest.raises(pipeline.BriefFormatError) as stopped:
            run(path, tmp_path / "o.docx")
        message = str(stopped.value)
        assert "四、訴訟費用由被告負擔" in message and "應該是「二、」" in message
        assert "LiveList" not in message and "--" not in message


def test_wrong_number_stops_without_leaving_files(tmp_path):
    source = tmp_path / "in.txt"
    source.write_text(SAMPLE.read_text("utf-8").replace("二、訴訟費用", "四、訴訟費用"), "utf-8")
    assert main(["build", str(source), str(tmp_path / "o.docx")]) == 4
    assert [p.name for p in tmp_path.iterdir()] == ["in.txt"]
    assert main(["build", str(source), str(tmp_path / "o.docx"), "--allow-renumber"]) == 0


def test_pending_marker_stops(tmp_path):
    source = tmp_path / "in.txt"
    source.write_text(SAMPLE.read_text("utf-8").replace("王小明", "[待填]", 1), "utf-8")
    assert main(["build", str(source), str(tmp_path / "o.docx")]) != 0
    assert not (tmp_path / "o.docx").exists()
    assert main(["build", str(source), str(tmp_path / "o.docx"), "--allow-pending"]) == 0


def test_typo_is_suggested_not_changed(word, tmp_path):
    doc = Document(str(word))
    doc.paragraphs[12].add_run("被告抗辨已清償。")
    doc.save(str(word))
    result = pipeline.reformat(word, tmp_path / "o.docx")
    assert "抗辨已清償" in "".join(text_of(tmp_path / "o.docx"))
    assert "是否應為「抗辯」" in result.report


def test_picture_in_signature_survives(word, tmp_path):
    import base64
    import io
    png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
    doc = Document(str(word))
    doc.paragraphs[-1].add_run().add_picture(io.BytesIO(png), width=Pt(40))
    doc.save(str(word))
    pipeline.reformat(word, tmp_path / "o.docx")
    assert "<w:drawing" in zipfile.ZipFile(tmp_path / "o.docx").read("word/document.xml").decode()


def test_compound_party_label_is_left_alone(tmp_path):
    source = Document()
    for line in ("民事答辯狀", "被告兼法定代理人：陳大華", "原告：王小明", "為返還借款事件，依法答辯事：",
                 "一、原告之訴駁回。", "謹狀", "臺灣臺北地方法院 公鑒", "中華民國115年1月5日", "具狀人：陳大華"):
        source.add_paragraph(line)
    path = tmp_path / "in.docx"
    source.save(str(path))
    pipeline.reformat(path, tmp_path / "o.docx")
    assert "被告兼法定代理人：陳大華" in text_of(tmp_path / "o.docx")


def test_office_profile_tokens_and_metadata(tmp_path):
    source = tmp_path / "in.txt"
    source.write_text(SAMPLE.read_text("utf-8").replace(
        "被告：陳大華", "訴訟代理人：〔lawyer_name〕\n被告：陳大華"), "utf-8")
    out = tmp_path / "o.docx"
    pipeline.build(source, out, config=CONFIG)
    office = json.loads(CONFIG.read_text("utf-8"))
    body = "".join(text_of(out))
    assert "〔" not in body and strip(office["lawyer_name"]) in body and strip(office["address"]) in body
    assert Document(str(out)).core_properties.author == office["lawyer_name"]


def test_bad_input_is_explained(tmp_path, capsys):
    fake = tmp_path / "x.docx"
    fake.write_bytes(b"not a word file")
    assert main(["format", str(fake), str(tmp_path / "o.docx")]) == 1
    assert ".docx" in capsys.readouterr().err


def test_check_blank_day_is_not_an_error(tmp_path):
    source = tmp_path / "in.txt"
    source.write_text(SAMPLE.read_text("utf-8").replace("115年1月5日", "115年1月　日"), "utf-8")
    pipeline.build(source, tmp_path / "o.docx")
    assert not [f for f in pipeline.check(tmp_path / "o.docx") if f.startswith("問題")]


@pytest.fixture
def site():
    server = web.make_server("127.0.0.1", 0)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{server.server_address[1]}"
    server.shutdown()
    server.server_close()


def post(url, body, **headers):
    request = urllib.request.Request(url, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(request, timeout=60) as answer:
            return answer.status, json.load(answer)
    except urllib.error.HTTPError as exc:
        return exc.code, json.load(exc)


def test_web_round_trip(site, tmp_path):
    import base64
    page = urllib.request.urlopen(site, timeout=10).read().decode()
    assert "書狀排版" in page and "http://" not in page and "https://" not in page
    status, answer = post(site + "/api/build", SAMPLE.read_bytes(), **{"X-Brief-Format": "1"})
    assert status == 200 and answer["ok"]
    out = tmp_path / "web.docx"
    out.write_bytes(base64.b64decode(answer["docx"]))
    assert "被告並未爭執簽名真正" in "".join(text_of(out))
    status, answer = post(site + "/api/format", out.read_bytes(), **{"X-Brief-Format": "1"})
    assert status == 200 and answer["ok"]


def test_web_rejects_foreign_and_bad_requests(site):
    assert post(site + "/api/build", b"x")[0] == 403
    status, answer = post(site + "/api/format", b"junk", **{"X-Brief-Format": "1"})
    assert status == 422 and "/" not in answer["error"].replace("brief-format", "")


HOUSE_STYLE_TRAPS = """民事上訴狀
案號：112年度訴字第1號
訴訟標的金額：新臺幣500,000元
上訴人：王小明
身分證統一編號：A000000000
住臺北市範例區測試路1號
送達處所：臺北市範例區收信路9號
被上訴人：陳大華
送達處所同上
訴訟代理人：林小美律師
虛構法律事務所
為請求返還借款事件，依法提起上訴事：
上訴理由
壹、原判決應予廢棄
一、原判決認定事實有誤。
謹狀
臺灣高等法院 公鑒
證據：
上證1：借據影本1份。
中華民國115年1月5日
具狀人：上訴人王小明
撰狀人：林小美
附繕本2份
"""


CRIMINAL_TRAPS = """刑事答辯狀
案號：112年度易字第1號
被告：陳大華
身分證統一編號：A000000000
設新北市範例區測試街2號
選任辯護人：林小美律師
為被告涉嫌詐欺案件，依法提出答辯事：
答辯理由
壹、被告否認犯罪
一、被告並無詐欺之故意。
謹狀
臺灣新北地方法院刑事庭 公鑒
中華民國115年1月5日
具狀人：林小美律師
辯護人：林小美律師
繕本已逕送對造
"""


@pytest.mark.parametrize("traps", [HOUSE_STYLE_TRAPS, CRIMINAL_TRAPS])
def test_build_never_drops_or_rewrites_a_line(tmp_path, traps):
    """律師慣例各所不同：送達處所、證號、撰狀人、繕本句都要原樣留著，最多提醒。"""
    source, out = tmp_path / "in.txt", tmp_path / "out.docx"
    source.write_text(traps, encoding="utf-8")
    result = pipeline.build(source, out)
    assert "可考慮移除狀頭「身分證統一編號」列" in result.report.split("## 技術紀錄")[0]
    text = "".join("".join(p.text.split()) for p in Document(str(out)).paragraphs)
    for line in traps.splitlines():
        line = "".join(line.split())
        assert line in text or line.split("、", 1)[-1] in text, line


def test_build_stops_when_a_source_line_is_missing(tmp_path, monkeypatch):
    source, out = tmp_path / "in.txt", tmp_path / "out.docx"
    source.write_text(HOUSE_STYLE_TRAPS, encoding="utf-8")
    real = pipeline.build_brief.build_brief

    def lossy(copy, *args, **kwargs):
        path = Path(copy)
        path.write_text(path.read_text("utf-8").replace("附繕本2份\n", ""), encoding="utf-8")
        return real(copy, *args, **kwargs)

    monkeypatch.setattr(pipeline.build_brief, "build_brief", lossy)
    with pytest.raises(pipeline.BriefFormatError, match="附繕本2份"):
        pipeline.build(source, out)
    assert not out.exists()


def test_check_points_at_gaps_jumps_and_typos(tmp_path, capsys):
    doc, path = Document(), tmp_path / "check.docx"
    text = SAMPLE.read_text(encoding="utf-8").replace("二、訴訟費用", "四、訴訟費用")
    for line in text.replace("王小明", "[待填]", 1).replace("並未爭執", "抗辨未爭執").splitlines():
        doc.add_paragraph(line)
    doc.save(str(path))
    before = path.read_bytes()
    assert main(["check", str(path)]) != 0
    shown = capsys.readouterr().out
    assert "還有待填的地方" in shown and "照順序應該是「二、」" in shown and "是否應為「抗辯」" in shown
    assert path.read_bytes() == before


def test_check_is_quiet_on_finished_output(tmp_path):
    out = tmp_path / "out.docx"
    pipeline.build(SAMPLE, out)
    assert [item for item in pipeline.check(out) if "估算" not in item] == []


def test_readable_report_has_no_engine_jargon(word, tmp_path):
    built = pipeline.build(SAMPLE, tmp_path / "a.docx")
    formatted = pipeline.reformat(word, tmp_path / "b.docx")
    for result in (built, formatted):
        readable = result.report.split("## 技術紀錄")[0]
        assert not re.search(r"numId|multilevel|numFmt|bookmark|extract|LiveList|out\.docx", readable), readable


def test_mac_pdf_never_takes_the_foreground(monkeypatch):
    mac = pytest.importorskip("brief_format.engine.mac_word_pdf")
    script = mac.as_convert_docx_to_pdf("/x/in.docx", "/x/out.pdf", 60) + mac.as_quit_word() + mac.as_count_documents()
    assert "activate" not in script and "frontmost" not in script
    ran = []
    monkeypatch.setattr(mac.subprocess, "run", lambda command, **_: ran.append(command) or
                        mac.subprocess.CompletedProcess(command, 0, "", ""))
    mac.Runner().launch_word()
    assert ran and ran[0][0].endswith("open") and "-g" in ran[0] and "-j" in ran[0] and "-a" not in ran[0]


def test_pdf_with_libreoffice_publishes_and_warns(tmp_path, monkeypatch):
    from brief_format import pdf
    word, out = tmp_path / "a.docx", tmp_path / "a.pdf"
    pipeline.build(SAMPLE, word)

    def fake(command, **_):
        Path(command[command.index("--outdir") + 1], "in.pdf").write_bytes(b"%PDF-1.7\n<</BaseFont /AAAAAA+PMingLiU>>")
        return pdf.subprocess.CompletedProcess(command, 0, "", "")

    monkeypatch.setattr(pdf, "_soffice", lambda: "soffice")
    monkeypatch.setattr(pdf.subprocess, "run", fake)
    _, notes = pdf.convert(word, engine="libreoffice")
    assert out.read_bytes().startswith(b"%PDF-")
    assert "PMingLiU" in notes[0] and "斷行" in notes[1]
    with pytest.raises(pipeline.BriefFormatError, match="已經存在"):
        pdf.convert(word, engine="libreoffice")


def test_pdf_failure_leaves_nothing_behind(tmp_path, monkeypatch):
    from brief_format import pdf
    word = tmp_path / "a.docx"
    pipeline.build(SAMPLE, word)
    monkeypatch.setattr(pdf, "_soffice", lambda: "soffice")
    monkeypatch.setattr(pdf.subprocess, "run", lambda c, **_: pdf.subprocess.CompletedProcess(c, 1, "", "壞了"))
    with pytest.raises(pipeline.BriefFormatError, match="沒有產生"):
        pdf.convert(word, engine="libreoffice")
    assert [p.name for p in tmp_path.iterdir()] == ["a.docx"]


def test_build_can_publish_pdf_in_one_step(tmp_path, monkeypatch, capsys):
    from brief_format import cli, pdf
    text, word, out = tmp_path / "a.txt", tmp_path / "a.docx", tmp_path / "a.pdf"
    text.write_bytes(Path(SAMPLE).read_bytes())
    monkeypatch.setattr(pdf, "convert", lambda src, dst, **_: (dst.write_bytes(b"%PDF-1.7"), ["提醒：測試"]))
    assert cli.main(["build", str(text), str(word), "--pdf", "--json"]) == 0
    answer = json.loads(capsys.readouterr().out)
    assert answer["pdf"] == str(out) and out.exists() and "提醒：測試" in answer["findings"]
    word.unlink()
    assert cli.main(["build", str(text), str(word), "--pdf"]) == 2 and not word.exists()


def test_word_survives_when_pdf_fails(tmp_path, monkeypatch, capsys):
    from brief_format import cli, pdf

    def broken(*_, **__):
        raise pipeline.BriefFormatError("沒有 Word", 4)

    monkeypatch.setattr(pdf, "convert", broken)
    word = tmp_path / "a.docx"
    assert cli.main(["build", str(SAMPLE), str(word), "--pdf"]) == 4
    assert word.exists() and "PDF 沒有轉成" in capsys.readouterr().err


def footer_xml(path):
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode("utf-8") for n in z.namelist() if re.match(r"word/footer\d*\.xml", n))


def test_format_adds_page_number_when_missing(word, tmp_path):
    out = tmp_path / "out.docx"
    result = pipeline.reformat(word, out)
    assert "PAGE" in footer_xml(out) and "頁碼" in result.report
    assert {run.font.size for run in Document(str(out)).sections[0].footer.paragraphs[0].runs} == {Pt(10)}


def test_existing_footer_is_kept_and_reported(word, tmp_path):
    doc = Document(str(word))
    doc.sections[0].footer.paragraphs[0].text = "機密文件"
    doc.save(str(word))
    out = tmp_path / "out.docx"
    result = pipeline.reformat(word, out)
    assert "機密文件" in footer_xml(out) and "NUMPAGES" not in footer_xml(out)
    assert any("頁碼" in f for f in result.findings)


def test_check_reports_missing_page_number(word):
    assert any("頁碼" in f for f in pipeline.check(word))
