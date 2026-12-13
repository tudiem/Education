"""Văn bản có công thức do người dùng gõ (đáp án) ⇄ khối nội dung giống nội dung câu hỏi.

Cú pháp: dòng mới = đoạn mới; công thức trong `$...$` hoặc `\\(...\\)`; `\\$` là ký tự đô la.
Ví dụ:  "B. Ta có $\\frac{1}{2}+\\frac{1}{3}=\\frac{5}{6}$ nên chọn B."
"""
from __future__ import annotations

import re

from sqlalchemy import select

from . import latexcheck
from .db import Question

_MATH = re.compile(r"(?<!\\)\$(.+?)(?<!\\)\$|\\\((.+?)\\\)", re.S)
MAX_LEN = 20000


class RichTextError(ValueError):
    """Văn bản đáp án không hợp lệ (công thức lỗi, dấu $ không khớp…)."""


def parse(text: str) -> list[dict]:
    """Văn bản → các khối {"type":"paragraph","inlines":[text|math]}. Chưa kiểm tra công thức."""
    if len(text) > MAX_LEN:
        raise RichTextError(f"Văn bản quá dài (tối đa {MAX_LEN} ký tự)")
    blocks: list[dict] = []
    for line in text.replace("\r\n", "\n").split("\n"):
        if not line.strip():
            continue
        inlines: list[dict] = []
        pos = 0
        for m in _MATH.finditer(line):
            _add_text(inlines, line[pos : m.start()])
            latex = (m.group(1) if m.group(1) is not None else m.group(2)).strip()
            if not latex:
                raise RichTextError("Có công thức rỗng ($$)")
            inlines.append({"type": "math", "source": "manual", "latex": latex, "status": "ok"})
            pos = m.end()
        rest = line[pos:]
        if re.search(r"(?<!\\)\$", rest):
            raise RichTextError(f"Dấu $ không khớp trong dòng: {line.strip()[:60]!r}")
        _add_text(inlines, rest)
        blocks.append({"type": "paragraph", "inlines": inlines})
    return blocks


def _add_text(inlines: list[dict], s: str) -> None:
    s = s.replace("\\$", "$")
    if s:
        inlines.append({"type": "text", "text": s})


def format_text(blocks: list[dict]) -> str:
    """Ngược lại của parse(): để điền lại vào ô soạn thảo."""
    lines = []
    for b in blocks:
        parts = []
        for n in b.get("inlines", []):
            if n["type"] == "text":
                parts.append(n["text"].replace("$", "\\$"))
            elif n["type"] == "math" and n.get("latex"):
                parts.append(f"${n['latex']}$")
            elif n["type"] == "br":
                parts.append(" ")
        lines.append("".join(parts))
    return "\n".join(lines)


def latexes(blocks: list[dict]) -> list[str]:
    return [n["latex"] for b in blocks for n in b.get("inlines", []) if n["type"] == "math" and n.get("latex")]


def _make_answer(text: str, blocks: list[dict], qtype: str | None) -> dict:
    ans: dict = {"blocks": blocks, "source_text": text}
    if qtype == "multiple_choice" and re.fullmatch(r"[A-Da-d]", text):
        ans["choice"] = text.upper()
    return ans


def _bad_formulas(blocks: list[dict], errors: dict[str, str]) -> list[str]:
    return [f"${lx}$: {errors[lx]}" for lx in latexes(blocks) if lx in errors]


def _katex_errors(all_latex: list[str]) -> dict[str, str]:
    uniq = sorted(set(all_latex))
    errs = latexcheck.validate(uniq) or []  # không có node/KaTeX → bỏ qua bước kiểm tra
    return {lx: e for lx, e in zip(uniq, errs) if e}


def build_answer(text: str, qtype: str | None = None) -> dict | None:
    """Giá trị lưu vào Question.answer (None nếu rỗng). Công thức được KaTeX kiểm tra (nếu có)."""
    text = text.strip()
    if not text:
        return None
    blocks = parse(text)
    bad = _bad_formulas(blocks, _katex_errors(latexes(blocks)))
    if bad:
        raise RichTextError("Công thức không hợp lệ: " + "; ".join(bad[:3]))
    return _make_answer(text, blocks, qtype)


def set_answers(session, mapping: dict[str, str]) -> dict[str, str | None]:
    """Gán đáp án hàng loạt {mã: văn bản} (văn bản rỗng = xóa). Trả {mã: None nếu OK | lỗi}.
    Câu có lỗi không được lưu; các câu khác vẫn lưu. KaTeX chạy 1 lần cho cả lô."""
    result: dict[str, str | None] = {}
    rows = {q.code: q for q in session.scalars(select(Question).where(Question.code.in_(list(mapping))))}
    parsed: dict[str, list[dict]] = {}
    for code, text in mapping.items():
        if code not in rows:
            result[code] = "không có trong kho"
            continue
        try:
            parsed[code] = parse(text.strip()) if text.strip() else []
        except RichTextError as e:
            result[code] = str(e)
    errors = _katex_errors([lx for b in parsed.values() for lx in latexes(b)])
    for code, blocks in parsed.items():
        bad = _bad_formulas(blocks, errors)
        if bad:
            result[code] = "Công thức không hợp lệ: " + "; ".join(bad[:3])
            continue
        text = mapping[code].strip()
        rows[code].answer = _make_answer(text, blocks, rows[code].qtype) if blocks else None
        result[code] = None
    return result
