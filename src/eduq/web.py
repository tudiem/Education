"""Giao diện web (FastAPI, HTML dựng phía server): nhập file, duyệt kho, review, nhập đáp án, xuất đề.

Bảo mật: công cụ chạy trên máy giáo viên, KHÔNG có đăng nhập → mặc định chỉ lắng nghe 127.0.0.1.
Dù vậy vẫn chặn: Host lạ (DNS rebinding), POST từ trang web khác (CSRF, kiểm tra Origin/Referer),
file upload không phải .docx hoặc quá lớn, mọi dữ liệu hiển thị đều được escape.
"""
from __future__ import annotations

import os
import re
import secrets
import shutil
import tempfile
import threading
import time
import unicodedata
from html import escape
from pathlib import Path
from urllib.parse import urlsplit

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, PlainTextResponse, RedirectResponse, Response
from fastapi.staticfiles import StaticFiles
from sqlalchemy import case, func, select

from . import export as exp
from . import render, richtext
from .assets import AssetStore
from .db import Asset, Question, SourceFile, Topic, open_db
from .importer import AlreadyImported, import_docx
from .package import DocxError

MAX_UPLOAD = 50 * 1024 * 1024
PAGE_SIZE = 100
EXPORT_TTL = 3600  # giây giữ file xuất để tải
SAFE_IMAGE_MIME = {"image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp", "image/x-wmf", "image/x-emf", "image/wmf", "image/emf"}
TOKEN_RE = re.compile(r"^[0-9a-f]{32}\.(docx|pdf)$")

CSS = """
*{box-sizing:border-box}body{margin:0;font:15px/1.5 system-ui,"Segoe UI",sans-serif;background:#f6f7f9;color:#1b1f24}
header{background:#1f3a5f;color:#fff;padding:10px 20px;display:flex;gap:20px;align-items:center}
header a{color:#cfe0ff;text-decoration:none}header a:hover{color:#fff}header b{margin-right:10px}
main{max-width:1000px;margin:0 auto;padding:20px}h1{font-size:22px}h2{font-size:18px;margin-top:28px}
.card{background:#fff;border:1px solid #dde1e6;border-radius:8px;padding:14px 16px;margin:10px 0}
table.t{border-collapse:collapse;width:100%;background:#fff}table.t th,table.t td{border-bottom:1px solid #e5e8ec;padding:6px 10px;text-align:left}
.q{background:#fff;border:1px solid #dde1e6;border-radius:8px;margin:10px 0;padding:10px 14px}
.q .hd{font-size:12px;color:#556;display:flex;gap:10px;align-items:center;margin-bottom:4px}.q .hd a{font-weight:bold;color:#0b5cad}
.badge{border-radius:10px;padding:0 8px;font-size:12px}.b-ok{background:#e3f4e1;color:#1d6b1d}.b-rev{background:#fde8e8;color:#a11}.b-ans{background:#e3eefc;color:#145}
.warn{background:#fff6e0;border:1px solid #f0d58a;border-radius:6px;padding:8px 12px;margin:8px 0}
.err{background:#fde8e8;border:1px solid #e5a3a3;border-radius:6px;padding:8px 12px;margin:8px 0}
.ok{background:#e8f6e6;border:1px solid #a9d6a2;border-radius:6px;padding:8px 12px;margin:8px 0}
input,select,textarea,button{font:inherit}input[type=text],input[type=file],select,textarea{padding:6px 8px;border:1px solid #bcc3cc;border-radius:5px}
textarea{width:100%;min-height:110px;font-family:ui-monospace,Menlo,monospace}
button,.btn{background:#1f6feb;color:#fff;border:0;border-radius:5px;padding:7px 14px;cursor:pointer;text-decoration:none;display:inline-block}
button.sec,.btn.sec{background:#e6e9ed;color:#1b1f24}.bar{position:sticky;bottom:0;background:#fff;border:1px solid #ccd;border-radius:8px 8px 0 0;padding:10px;margin-top:12px;box-shadow:0 -2px 8px #0002;display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.row{display:flex;gap:12px;flex-wrap:wrap;align-items:center}.muted{color:#667}.pv{background:#fafbfc;border:1px dashed #bcc3cc;border-radius:6px;padding:6px 10px;min-height:32px}
"""

KATEX_JS = (
    "document.querySelectorAll('span.math').forEach(function(e){"
    "try{katex.render(e.dataset.latex,e,{throwOnError:false})}catch(x){e.textContent=e.dataset.latex}})"
)

# xem trước đáp án khi gõ: tách $...$ giống richtext.parse (phía trình duyệt chỉ để xem; máy chủ vẫn kiểm tra lại)
PREVIEW_JS = """
(function(){var ta=document.getElementById('ans'),pv=document.getElementById('pv');if(!ta||!pv)return;
function esc(s){return s.replace(/&/g,'&amp;').replace(/</g,'&lt;')}
function draw(){var out=[],lines=ta.value.split('\\n');lines.forEach(function(l){if(!l.trim())return;
var h='',pos=0,re=/(?<!\\\\)\\$(.+?)(?<!\\\\)\\$|\\\\\\((.+?)\\\\\\)/g,m;
while((m=re.exec(l))){h+=esc(l.slice(pos,m.index)).replace(/\\\\\\$/g,'$');var tx=(m[1]||m[2]||'').trim(),s=document.createElement('span');
try{katex.render(tx,s,{throwOnError:true})}catch(e){s.className='err';s.textContent='Lỗi công thức: '+tx}h+=s.outerHTML;pos=m.index+m[0].length}
h+=esc(l.slice(pos)).replace(/\\\\\\$/g,'$');out.push('<p>'+h+'</p>')});pv.innerHTML=out.join('')||'<span class="muted">(xem trước)</span>'}
ta.addEventListener('input',draw);draw()})();
"""

SELECT_JS = """
var pe=document.getElementById('pickexam');if(pe)pe.addEventListener('click',function(){var g=document.getElementById('examsel').value;
document.querySelectorAll('input.pick').forEach(function(c){if(c.dataset.exam===g)c.checked=true})});
document.querySelectorAll('[data-sel]').forEach(function(b){b.addEventListener('click',function(){
var g=b.dataset.sel,on=b.dataset.on!=='0';document.querySelectorAll('input.pick'+(g?'[data-exam="'+g.replace(/"/g,'')+'"]':'')).forEach(function(c){c.checked=on})})});
"""


def _slug(text: str, default: str = "de-thi") -> str:
    t = unicodedata.normalize("NFKD", text or "").replace("đ", "d").replace("Đ", "D")
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"[^A-Za-z0-9]+", "-", t).strip("-").lower()
    return t[:60] or default


def _hostname(header: str) -> str:
    h = header.strip().lower()
    return h[: h.index("]") + 1] if h.startswith("[") and "]" in h else h.split(":")[0]


def layout(title: str, body: str, *, scripts: str = "") -> HTMLResponse:
    html = (
        f'<!doctype html><html lang="vi"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>{escape(title)} – Kho bài tập</title>"
        f'<link rel="stylesheet" href="/katex/katex.min.css"><style>{render.PAGE_CSS}{CSS}</style><body>'
        '<header><b>Kho bài tập</b><a href="/">Tổng quan</a><a href="/review">Cần kiểm tra</a></header>'
        f'<main>{body}</main><script src="/katex/katex.min.js"></script><script>{KATEX_JS}</script>'
        f"<script>{scripts}</script></body></html>"
    )
    return HTMLResponse(html, headers={"Cache-Control": "no-store"})


def _msg(kind: str, text: str) -> str:
    return f'<div class="{kind}">{escape(text)}</div>'


def create_app(data_dir: str | Path = "data", *, allowed_hosts: set[str] | None = None) -> FastAPI:
    data = Path(data_dir)
    data.mkdir(parents=True, exist_ok=True)
    Session = open_db(f"sqlite:///{data / 'eduq.db'}")
    store = AssetStore(data / "assets")
    exports_dir = data / "exports"
    exports_dir.mkdir(exist_ok=True)
    lock = threading.Lock()  # nhập/ghi đáp án tuần tự (SQLite + sinh mã câu)
    hosts = {"localhost", "127.0.0.1", "[::1]", "testserver"} | set(allowed_hosts or ())

    app = FastAPI(title="eduq", docs_url=None, redoc_url=None, openapi_url=None)

    @app.middleware("http")
    async def guard(request: Request, call_next):
        if _hostname(request.headers.get("host") or "") not in hosts:
            return PlainTextResponse("Host không được phép", status_code=403)
        if request.method not in ("GET", "HEAD"):
            origin = request.headers.get("origin") or request.headers.get("referer")
            if not origin or urlsplit(origin).netloc.lower() != (request.headers.get("host") or "").lower():
                return PlainTextResponse("Yêu cầu bị từ chối (sai nguồn gốc)", status_code=403)
        resp = await call_next(request)
        resp.headers.setdefault("X-Content-Type-Options", "nosniff")
        resp.headers.setdefault("X-Frame-Options", "DENY")
        resp.headers.setdefault("Referrer-Policy", "same-origin")
        return resp

    kdist = exp.TOOLS_DIR / "node_modules" / "katex" / "dist"
    if kdist.is_dir():
        app.mount("/katex", StaticFiles(directory=kdist), name="katex")

    def asset_url(sha: str) -> str:
        return f"/asset/{sha}"

    # ------------------------------------------------------------------ tổng quan + nhập file

    @app.get("/")
    def home(msg: str = "") -> HTMLResponse:
        with Session() as s:
            topics = s.execute(
                select(
                    Topic.id, Topic.name, func.count(Question.id),
                    func.sum(case((Question.answer.is_not(None), 1), else_=0)),
                    func.sum(case((Question.status != "ok", 1), else_=0)),
                ).join(Question, Question.topic_id == Topic.id, isouter=True).group_by(Topic.id).order_by(Topic.name)
            ).all()
        rows = "".join(
            f'<tr><td><a href="/topic/{i}">{escape(n)}</a></td><td>{c}</td><td>{a or 0}</td><td>{r or 0}</td></tr>'
            for i, n, c, a, r in topics
        ) or '<tr><td colspan="4" class="muted">Chưa có dữ liệu. Hãy nhập file Word bên dưới.</td></tr>'
        names = "".join(f'<option value="{escape(n, quote=True)}">' for _, n, *_ in topics)
        body = (
            "<h1>Tổng quan</h1>" + (_msg("ok", msg) if msg else "")
            + '<table class="t"><tr><th>Chủ đề</th><th>Số câu</th><th>Đã có đáp án</th><th>Cần kiểm tra</th></tr>' + rows + "</table>"
            '<h2>Nhập file Word (.docx)</h2><div class="card"><form method="post" action="/import" enctype="multipart/form-data" class="row">'
            f'<input type="text" name="topic" list="tp" placeholder="Tên chủ đề" required maxlength="200"><datalist id="tp">{names}</datalist>'
            '<input type="file" name="file" accept=".docx" required><button>Nhập vào kho</button></form>'
            f'<p class="muted">Mỗi file một chủ đề; tối đa {MAX_UPLOAD // 1024 // 1024} MB. Công thức MathType được chuyển và kiểm tra tự động.</p></div>'
        )
        return layout("Tổng quan", body)

    @app.post("/import")
    def import_file(topic: str = Form(...), file: UploadFile = File(...)) -> HTMLResponse:
        topic = topic.strip()
        if not topic or len(topic) > 200:
            return layout("Lỗi", _msg("err", "Tên chủ đề phải có từ 1 đến 200 ký tự.") + '<a href="/">Quay lại</a>')
        if not (file.filename or "").lower().endswith(".docx"):
            return layout("Lỗi", _msg("err", "Chỉ nhận file .docx.") + '<a href="/">Quay lại</a>')
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "upload.docx"  # không dùng tên file do người dùng gửi làm đường dẫn
            size = 0
            with path.open("wb") as f:
                while chunk := file.file.read(1 << 20):
                    size += len(chunk)
                    if size > MAX_UPLOAD:
                        return layout("Lỗi", _msg("err", "File quá lớn.") + '<a href="/">Quay lại</a>')
                    f.write(chunk)
            try:
                with lock:
                    r = import_docx(path, topic, Session, store)
            except (DocxError, AlreadyImported) as e:
                return layout("Lỗi", _msg("err", str(e)) + '<a href="/">Quay lại</a>')
        # tên file gốc chỉ dùng để hiển thị
        r.filename = Path(file.filename or "").name or r.filename
        with Session() as s:
            tid = s.scalar(select(Topic.id).where(Topic.name == topic))
        issues = "".join(f"<li>{escape(i)}</li>" for i in r.issues)
        body = (
            f"<h1>Đã nhập “{escape(r.filename)}”</h1>"
            + _msg("ok", f"{r.questions} câu ({r.multiple_choice} trắc nghiệm, {r.free_response} tự luận), {r.formulas_total} công thức, {r.images} hình → chủ đề “{topic}”.")
            + (_msg("warn", f"{r.questions_needs_review} câu cần kiểm tra, {r.formulas_needs_review} công thức chưa chắc chắn.") if r.questions_needs_review or r.formulas_needs_review else "")
            + (_msg("warn", f"{r.duplicates} câu trùng với câu đã có (đã đánh dấu).") if r.duplicates else "")
            + (f"<ul>{issues}</ul>" if issues else "")
            + f'<p class="muted">Mã câu: {escape(r.codes[0]) if r.codes else "-"} … {escape(r.codes[-1]) if r.codes else "-"} | Kiểm tra KaTeX: {escape(r.katex_validation)}</p>'
            + (f'<a class="btn" href="/topic/{tid}">Xem các câu</a> ' if tid else "") + '<a class="btn sec" href="/review">Câu cần kiểm tra</a>'
        )
        return layout("Kết quả nhập", body)

    # ------------------------------------------------------------------ danh sách câu

    def question_card(q: Question, *, selectable: bool) -> str:
        label = f"Câu {q.number}:"
        status = '<span class="badge b-ok">ok</span>' if q.status == "ok" else '<span class="badge b-rev">cần kiểm tra</span>'
        ans = '<span class="badge b-ans">có đáp án</span>' if q.answer else '<span class="badge muted">chưa có đáp án</span>'
        chk = f'<input class="pick" type="checkbox" name="codes" value="{q.code}" data-exam="{escape(q.exam or "", quote=True)}">' if selectable else ""
        issues = f'<div class="warn">{escape("; ".join(q.issues))}</div>' if q.issues else ""
        return (
            f'<div class="q"><div class="hd">{chk}<a href="/q/{q.code}">{q.code}</a><span>{escape(q.exam or "")}</span>'
            f"<span>{escape(q.section or '')}</span>{status}{ans}</div>{issues}"
            + render.question_html(q.content, asset_url, label) + render.answer_html(q.answer, asset_url, "Đáp án:")
            + "</div>"
        )

    @app.get("/topic/{topic_id}")
    def topic_page(topic_id: int, exam: str = "", status: str = "", noans: int = 0, page: int = 1) -> HTMLResponse:
        with Session() as s:
            topic = s.get(Topic, topic_id)
            if not topic:
                return layout("Không tìm thấy", _msg("err", "Không có chủ đề này."))
            stmt = select(Question).where(Question.topic_id == topic_id)
            if exam:
                stmt = stmt.where(Question.exam == exam)
            if status in ("ok", "needs_review"):
                stmt = stmt.where(Question.status == status)
            if noans:
                stmt = stmt.where(Question.answer.is_(None))
            total = s.scalar(select(func.count()).select_from(stmt.subquery()))
            page = max(1, page)
            qs = list(s.scalars(stmt.order_by(Question.id).offset((page - 1) * PAGE_SIZE).limit(PAGE_SIZE)))
            exams = [e for e in s.scalars(select(Question.exam).where(Question.topic_id == topic_id).distinct().order_by(Question.exam)) if e]
            cards = "".join(question_card(q, selectable=True) for q in qs) or '<p class="muted">Không có câu nào khớp.</p>'
        eopts = '<option value="">Tất cả đề</option>' + "".join(
            f'<option value="{escape(e, quote=True)}"{" selected" if e == exam else ""}>{escape(e)}</option>' for e in exams)
        sopts = "".join(
            f'<option value="{v}"{" selected" if v == status else ""}>{t}</option>'
            for v, t in (("", "Mọi trạng thái"), ("ok", "Ổn"), ("needs_review", "Cần kiểm tra")))
        pages = (total + PAGE_SIZE - 1) // PAGE_SIZE
        nav = ""
        if pages > 1:
            base = f"/topic/{topic_id}?exam={escape(exam, quote=True)}&status={status}&noans={noans}"
            nav = '<p class="row">' + "".join(
                f'<a class="btn {"" if i == page else "sec"}" href="{base}&page={i}">{i}</a>' for i in range(1, pages + 1)) + "</p>"
        eg = ('<select id="examsel">' + "".join(f'<option value="{escape(e, quote=True)}">{escape(e)}</option>' for e in exams)
              + '</select><button type="button" class="sec" id="pickexam">Chọn đề này</button>') if exams else ""
        pdf_ok = "chrome" in exp.pdf_engines() or "libreoffice" in exp.pdf_engines()
        body = (
            f"<h1>{escape(topic.name)}</h1>"
            f'<form method="get" class="row card"><select name="exam">{eopts}</select><select name="status">{sopts}</select>'
            f'<label><input type="checkbox" name="noans" value="1"{" checked" if noans else ""}> chưa có đáp án</label><button>Lọc</button>'
            f'<span class="muted">{total} câu</span></form>'
            '<form method="post" action="/export" id="ex">' + nav + cards + nav +
            '<div class="bar"><button type="button" class="sec" data-sel="">Chọn tất cả</button>'
            '<button type="button" class="sec" data-sel="" data-on="0">Bỏ chọn</button>' + eg +
            '<input type="text" name="title" placeholder="Tiêu đề đề thi" maxlength="200">'
            '<select name="paper"><option value="a4">A4</option><option value="source">Khổ file nguồn</option></select>'
            '<select name="answers"><option value="none">Không đáp án</option><option value="inline">Đáp án dưới từng câu</option><option value="end">Đáp án cuối đề</option></select>'
            '<select name="format"><option value="docx">Word (.docx)</option>' + ('<option value="pdf">PDF</option>' if pdf_ok else "") + "</select>"
            "<button>Xuất đề</button></div></form>"
        )
        return layout(topic.name, body, scripts=SELECT_JS)

    @app.get("/review")
    def review() -> HTMLResponse:
        with Session() as s:
            qs = list(s.scalars(select(Question).where(Question.status != "ok").order_by(Question.id).limit(300)))
            cards = "".join(question_card(q, selectable=False) for q in qs)
        body = "<h1>Câu cần kiểm tra</h1>" + (cards or '<p class="muted">Không có câu nào cần kiểm tra.</p>')
        return layout("Cần kiểm tra", body)

    # ------------------------------------------------------------------ một câu + đáp án

    def question_page(code: str, text: str | None = None, error: str = "", saved: bool = False, status: int = 200) -> HTMLResponse:
        with Session() as s:
            q = s.scalar(select(Question).where(Question.code == code))
            if not q:
                r = layout("Không tìm thấy", _msg("err", "Không có câu này."))
                r.status_code = 404
                return r
            current = text if text is not None else (q.answer or {}).get("source_text", "")
            src = s.get(SourceFile, q.source_file_id)
            body = (
                f'<p><a href="/topic/{q.topic_id}">← Chủ đề</a></p><h1>{q.code}</h1>'
                + (_msg("ok", "Đã lưu đáp án.") if saved else "") + (_msg("err", error) if error else "")
                + (f'<p class="muted">Nguồn: {escape(src.filename)}</p>' if src else "")
                + question_card(q, selectable=False)
                + '<h2>Đáp án</h2><form method="post" action="/q/' + q.code + '/answer" class="card">'
                '<textarea id="ans" name="text" maxlength="20000" placeholder="Gõ đáp án. Công thức đặt trong $...$, vd: $\\frac{1}{2}$. Xuống dòng = đoạn mới.">'
                + escape(current) + '</textarea><p class="muted">Xem trước:</p><div id="pv" class="pv"></div>'
                '<p><button>Lưu đáp án</button> <span class="muted">Để trống rồi lưu = xóa đáp án.</span></p></form>'
            )
        r = layout(code, body, scripts=PREVIEW_JS)
        r.status_code = status
        return r

    @app.get("/q/{code}")
    def question_view(code: str, saved: int = 0):
        return question_page(code, saved=bool(saved))

    @app.post("/q/{code}/answer")
    def save_answer(code: str, text: str = Form("")):
        with lock, Session() as s, s.begin():
            res = richtext.set_answers(s, {code: text})
        if res.get(code):
            if res[code] == "không có trong kho":
                return question_page(code)
            return question_page(code, text=text, error=res[code], status=400)
        return RedirectResponse(f"/q/{code}?saved=1", status_code=303)

    # ------------------------------------------------------------------ tài sản + xuất đề

    @app.get("/asset/{sha}")
    def asset(sha: str):
        if not re.fullmatch(r"[0-9a-f]{64}", sha):
            return PlainTextResponse("Không hợp lệ", status_code=404)
        with Session() as s:
            a = s.get(Asset, sha)
        if not a or a.mime not in SAFE_IMAGE_MIME or not store.path(sha).is_file():
            return PlainTextResponse("Không có", status_code=404)
        return Response(store.read(sha), media_type=a.mime, headers={"Cache-Control": "public, max-age=86400"})

    def _cleanup_exports() -> None:
        now = time.time()
        for f in exports_dir.iterdir():
            try:
                if f.is_file() and now - f.stat().st_mtime > EXPORT_TTL:
                    f.unlink()
            except OSError:
                pass

    @app.post("/export")
    def export_view(codes: list[str] = Form(default=[]), title: str = Form(""), paper: str = Form("a4"),
                    answers: str = Form("none"), format: str = Form("docx")) -> HTMLResponse:
        back = '<p><a href="javascript:history.back()">← Quay lại</a></p>'
        if not codes:
            return layout("Xuất đề", _msg("err", "Chưa chọn câu nào.") + back)
        if len(codes) > 500:
            return layout("Xuất đề", _msg("err", "Chọn tối đa 500 câu một lần.") + back)
        if paper not in ("a4", "source") or format not in ("docx", "pdf") or answers not in exp.ANSWER_MODES:
            return layout("Xuất đề", _msg("err", "Tùy chọn không hợp lệ.") + back)
        title = title.strip()[:200]
        _cleanup_exports()
        token = secrets.token_hex(16)
        out = exports_dir / f"{token}.{format}"
        try:
            with Session() as s:
                qs = exp.select_questions(s, codes=exp.parse_codes(",".join(codes)))
                if format == "docx":
                    tpl, w = exp.template_for(s, store, qs)
                    res = exp.export_docx(qs, tpl, store, out, title or None, paper, answers)
                    res.warnings = w + res.warnings
                else:
                    res = exp.export_pdf(qs, s, store, out, title or None, "auto", paper, answers)
        except exp.ExportError as e:
            return layout("Xuất đề", _msg("err", str(e)) + back)
        name = _slug(title) + "." + format
        warns = "".join(f"<li>{escape(w)}</li>" for w in res.warnings)
        body = (
            "<h1>Đã tạo đề</h1>" + _msg("ok", f"{res.questions} câu, định dạng .{format}.")
            + (f'<div class="warn"><b>Lưu ý:</b><ul>{warns}</ul></div>' if warns else "")
            + f'<p><a class="btn" href="/download/{token}.{format}?name={escape(name, quote=True)}">Tải {escape(name)}</a></p>'
            '<p class="muted">Liên kết tải có hiệu lực khoảng 1 giờ.</p>'
        )
        return layout("Xuất đề", body)

    @app.get("/download/{fname}")
    def download(fname: str, name: str = "de-thi"):
        if not TOKEN_RE.match(fname):
            return PlainTextResponse("Không hợp lệ", status_code=404)
        path = exports_dir / fname
        if not path.is_file():
            return PlainTextResponse("File đã hết hạn, hãy xuất lại", status_code=404)
        ext = fname.rsplit(".", 1)[1]
        mime = {"docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "pdf": "application/pdf"}[ext]
        return FileResponse(path, media_type=mime, filename=_slug(Path(name).stem) + "." + ext)

    return app


def serve(data_dir: str, host: str = "127.0.0.1", port: int = 8000) -> None:
    import uvicorn

    if host not in ("127.0.0.1", "localhost", "::1"):
        print("CẢNH BÁO: giao diện không có đăng nhập; chỉ mở ra mạng khi bạn tin tưởng mọi người trong mạng đó.")
    app = create_app(data_dir, allowed_hosts={host})
    print(f"Mở http://{'localhost' if host == '127.0.0.1' else host}:{port}  (Ctrl+C để dừng)")
    uvicorn.run(app, host=host, port=port, log_level="warning")
