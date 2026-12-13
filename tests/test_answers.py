import re
import shutil
import zipfile

import docx
import pytest
from conftest import make_docx, p
from sqlalchemy import select

from eduq import export as exp
from eduq import render, richtext
from eduq.assets import AssetStore
from eduq.db import Question, open_db
from eduq.importer import import_docx
from eduq.package import NS, q

HAS_NODE = shutil.which("node") is not None
NEEDS_KATEX = pytest.mark.skipif(not HAS_NODE, reason="cần node + katex (tools/)")


@pytest.fixture()
def env(tmp_path):
    Session = open_db(f"sqlite:///{tmp_path}/t.db")
    store = AssetStore(tmp_path / "assets")
    f = tmp_path / "a.docx"
    f.write_bytes(make_docx(p("Câu 1. Tính 1+1?") + p("Câu 2. Tính 2+2?") + p("Câu 3. Tính 3+3?")))
    import_docx(f, "Toán", Session, store)
    return Session, store, tmp_path


# ---------------------------------------------------------------- richtext


def test_parse_paragraphs_and_math():
    blocks = richtext.parse("a) $x=\\frac{1}{2}$\n\nb) giá \\$5 và \\(y\\)")
    assert len(blocks) == 2  # dòng trống bị bỏ
    assert richtext.latexes(blocks) == ["x=\\frac{1}{2}", "y"]
    assert "$5" in "".join(n.get("text", "") for n in blocks[1]["inlines"])  # \$ là ký tự đô la


@pytest.mark.parametrize("bad", ["giá $5", "rỗng $$ nè", "x" * (richtext.MAX_LEN + 1)])
def test_parse_rejects_bad_text(bad):
    with pytest.raises(richtext.RichTextError):
        richtext.parse(bad)


def test_format_text_roundtrip():
    text = "a) $x=1$\nb) tiền \\$3 và $\\frac{1}{3}$"
    assert richtext.format_text(richtext.parse(text)) == text


@NEEDS_KATEX
def test_build_answer_choice_and_validation():
    a = richtext.build_answer("b", "multiple_choice")
    assert a["choice"] == "B" and a["source_text"] == "b"
    assert "choice" not in richtext.build_answer("B", "essay")
    assert richtext.build_answer("   ") is None
    with pytest.raises(richtext.RichTextError):
        richtext.build_answer("sai $\\frac{1}$")


@NEEDS_KATEX
def test_set_answers_partial_failure_and_clear(env):
    Session, _, _ = env
    with Session() as s, s.begin():
        res = richtext.set_answers(s, {"C0000001": "A", "C0000002": "$\\frac{1}$", "C0000099": "x", "C0000003": "Ta có $x^2$"})
    assert res["C0000001"] is None and res["C0000003"] is None
    assert "Công thức không hợp lệ" in res["C0000002"] and "không có trong kho" in res["C0000099"]
    with Session() as s:
        got = {x.code: x.answer for x in s.scalars(select(Question))}
    assert got["C0000001"]["source_text"] == "A" and got["C0000002"] is None and got["C0000003"]
    with Session() as s, s.begin():
        richtext.set_answers(s, {"C0000001": ""})  # rỗng = xóa
    with Session() as s:
        assert s.scalars(select(Question).where(Question.code == "C0000001")).one().answer is None


# ---------------------------------------------------------------- render


def test_answer_html_escapes_and_labels():
    a = {"blocks": richtext.parse("<b>x</b> $y$")}
    html = render.answer_html(a)
    assert "&lt;b&gt;" in html and "<b>x" not in html and "Đáp án:" in html and 'data-latex="y"' in html
    assert render.answer_html(None) == "" and render.answer_html({"blocks": []}) == ""
    assert "\\n.ans" not in render.PAGE_CSS  # chống lỗi chuỗi \n nguyên văn trong CSS


# ---------------------------------------------------------------- docx có đáp án


@pytest.mark.skipif(not shutil.which("pandoc"), reason="cần pandoc")
@NEEDS_KATEX
@pytest.mark.parametrize("mode", ["inline", "end"])
def test_export_docx_with_answers(env, mode):
    Session, store, tmp = env
    with Session() as s, s.begin():
        richtext.set_answers(s, {"C0000001": "B", "C0000002": "Ta có $\\frac{1}{2}+\\frac{1}{2}=1$ và $x^2$"})
    out = tmp / f"o_{mode}.docx"
    with Session() as s:
        qs = exp.select_questions(s, codes=["C0000001", "C0000002", "C0000003"])
        tpl, _ = exp.template_for(s, store, qs)
        res = exp.export_docx(qs, tpl, store, out, answers=mode)
    assert any("C0000003" in w and "đáp án" in w for w in res.warnings)  # câu thiếu đáp án được báo
    assert exp.check_docx(out) == []
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    assert len(re.findall(r"<m:oMath[ >]", xml)) == 2  # đúng số công thức trong đáp án (câu 2 có 2 công thức)
    assert ("ĐÁP ÁN" in xml) == (mode == "end")
    assert ("Đáp án" in xml) == (mode == "inline")
    texts = [x.text for x in docx.Document(out).paragraphs]  # python-docx mở được
    assert any("Tính 1+1?" in t for t in texts)


def test_export_docx_default_has_no_answers(env):
    Session, store, tmp = env
    out = tmp / "o.docx"
    with Session() as s:
        qs = exp.select_questions(s, codes=["C0000001"])
        tpl, _ = exp.template_for(s, store, qs)
        res = exp.export_docx(qs, tpl, store, out)
    assert res.warnings == []
    assert "Đáp án" not in zipfile.ZipFile(out).read("word/document.xml").decode()


def test_invalid_answers_mode_rejected(env):
    Session, store, tmp = env
    with Session() as s:
        qs = exp.select_questions(s, codes=["C0000001"])
        tpl, _ = exp.template_for(s, store, qs)
        with pytest.raises(exp.ExportError):
            exp.export_docx(qs, tpl, store, tmp / "x.docx", answers="bogus")


# ---------------------------------------------------------------- CLI / CSV


@NEEDS_KATEX
def test_cli_csv_roundtrip_multiline_and_semicolon(env, capsys):
    from eduq import cli

    _, _, tmp = env
    data = tmp / "clidata"
    src = tmp / "a.docx"
    base = ["--data", str(data)]
    assert cli.main(base + ["import", str(src), "--topic", "Toán"]) == 0
    Session = open_db(f"sqlite:///{data / 'eduq.db'}")
    csvf = tmp / "ans.csv"
    cli.main(base + ["answer-template", "--out", str(csvf)])
    assert csvf.read_bytes().startswith(b"\xef\xbb\xbf")  # BOM để Excel đọc đúng tiếng Việt
    # Excel tiếng Việt hay lưu bằng dấu ; và ô nhiều dòng trong ngoặc kép
    csvf.write_text('code;exam;number;type;answer\nC0000001;;1;x;"a) $x$\nb) $y$"\nC0000002;;2;x;\n', encoding="utf-8-sig")
    assert cli.main(base + ["answer-import", str(csvf)]) == 0
    with Session() as s:
        a = s.scalars(select(Question).where(Question.code == "C0000001")).one().answer
        assert a["source_text"] == "a) $x$\nb) $y$" and len(a["blocks"]) == 2
        assert s.scalars(select(Question).where(Question.code == "C0000002")).one().answer is None
