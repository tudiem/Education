import io
import shutil
import zipfile

import pytest
from conftest import PNG, make_docx, p, p_image

pytest.importorskip("fastapi")
from fastapi.testclient import TestClient  # noqa: E402

from eduq.web import create_app  # noqa: E402

HAS_KATEX = shutil.which("node") is not None
H = {"Origin": "http://testserver"}  # trình duyệt luôn gửi Origin khi POST


def docx_bytes():
    return make_docx(p("Câu 1. Tính &lt;b&gt;1+1&lt;/b&gt;?") + p("Câu 2. Tính 2+2?") + p_image("Câu 3. Có hình", "rId7", floating=True),
                     images={"rId7": PNG})


@pytest.fixture()
def client(tmp_path):
    return TestClient(create_app(tmp_path / "data"))


def upload(client, topic="Toán 7", data=None, name="de.docx"):
    return client.post("/import", data={"topic": topic}, files={"file": (name, data or docx_bytes())}, headers=H)


def test_empty_home_and_upload_flow(client):
    r = client.get("/")
    assert r.status_code == 200 and "Chưa có dữ liệu" in r.text
    r = upload(client)
    assert r.status_code == 200 and "3 câu" in r.text and "C0000001" in r.text
    home = client.get("/").text
    assert "Toán 7" in home and "/topic/1" in home
    page = client.get("/topic/1").text
    assert "C0000003" in page and "&lt;b&gt;1+1&lt;/b&gt;" in page and "<b>1+1</b>" not in page  # escape nội dung
    assert 'src="/asset/' in page  # hình của câu 3
    assert client.get("/topic/1?exam=khong-co").text.count('class="q"') == 0
    assert client.get("/topic/99").status_code == 200  # trang báo lỗi, không crash


def test_upload_validation(client):
    assert "Chỉ nhận file .docx" in upload(client, name="x.txt").text
    assert "Tên chủ đề" in upload(client, topic="  ").text
    assert "không phải" in upload(client, data=b"not a zip").text.lower() or "docx" in upload(client, data=b"not a zip").text.lower()
    assert upload(client).status_code == 200
    assert "đã được nhập" in upload(client).text  # nhập lại cùng file


def test_asset_serving_is_restricted(client):
    upload(client)
    import re
    sha = re.search(r"/asset/([0-9a-f]{64})", client.get("/topic/1").text).group(1)
    r = client.get(f"/asset/{sha}")
    assert r.status_code == 200 and r.content == PNG and r.headers["content-type"] == "image/png"
    assert r.headers["x-content-type-options"] == "nosniff"
    for bad in ("../etc/passwd", "zz", "0" * 64):
        assert client.get(f"/asset/{bad}").status_code == 404


@pytest.mark.skipif(not HAS_KATEX, reason="cần node + katex")
def test_answer_edit_flow(client):
    upload(client)
    assert client.get("/q/C0000001").status_code == 200 and client.get("/q/C9999999").status_code == 404
    r = client.post("/q/C0000001/answer", data={"text": "Ta có $1+1=2$"}, headers=H, follow_redirects=False)
    assert r.status_code == 303
    page = client.get("/q/C0000001?saved=1").text
    assert "Đã lưu đáp án" in page and "1+1=2" in page
    bad = client.post("/q/C0000001/answer", data={"text": "sai $\\frac{1}$"}, headers=H)
    assert bad.status_code == 400 and "Công thức không hợp lệ" in bad.text and "sai $\\frac{1}$" in bad.text.replace("&#x27;", "'")
    assert "Ta có" in client.get("/q/C0000001").text  # đáp án cũ không bị ghi đè khi lỗi
    client.post("/q/C0000001/answer", data={"text": ""}, headers=H)
    assert "Ta có" not in client.get("/q/C0000001").text
    xss = client.post("/q/C0000002/answer", data={"text": "<script>alert(1)</script>"}, headers=H, follow_redirects=True)
    assert "<script>alert(1)</script>" not in xss.text


@pytest.mark.skipif(not HAS_KATEX or not shutil.which("pandoc"), reason="cần node + pandoc")
def test_export_docx_download(client):
    upload(client)
    client.post("/q/C0000001/answer", data={"text": "A"}, headers=H)
    r = client.post("/export", data={"codes": ["C0000002", "C0000001"], "title": "Đề Thử Nghiệm", "answers": "inline", "format": "docx"}, headers=H)
    assert r.status_code == 200 and "Đã tạo đề" in r.text and "chưa có đáp án" in r.text
    import re
    href = re.search(r'href="(/download/[^"]+)"', r.text).group(1)
    d = client.get(href.replace("&amp;", "&"))
    assert d.status_code == 200 and "attachment" in d.headers["content-disposition"] and "de-thu-nghiem.docx" in d.headers["content-disposition"]
    z = zipfile.ZipFile(io.BytesIO(d.content))
    assert "word/document.xml" in z.namelist()


def test_export_validation(client):
    upload(client)
    assert "Chưa chọn" in client.post("/export", data={}, headers=H).text
    assert "không hợp lệ" in client.post("/export", data={"codes": ["C0000001"], "paper": "x"}, headers=H).text
    assert "Không có trong kho" in client.post("/export", data={"codes": ["C0000099"]}, headers=H).text
    assert "Không có trong kho" not in client.post("/export", data={"codes": ["bad code"]}, headers=H).text  # parse_codes từ chối trước


def test_download_rejects_traversal(client):
    for bad in ("..%2f..%2feduq.db", "x.docx", "0" * 32 + ".exe"):
        assert client.get(f"/download/{bad}").status_code == 404


def test_csrf_and_host_guards(client):
    assert client.post("/import", data={"topic": "x"}, files={"file": ("a.docx", docx_bytes())}).status_code == 403  # thiếu Origin
    evil = {"Origin": "http://evil.example"}
    assert client.post("/q/C0000001/answer", data={"text": "x"}, headers=evil).status_code == 403
    assert client.get("/", headers={"Host": "evil.example"}).status_code == 403  # chống DNS rebinding
    assert client.get("/", headers={"Host": "localhost:8000"}).status_code == 200


def test_review_lists_flagged(client):
    # câu 3 có hình nổi nhưng không có câu hình học kế tiếp → không bị gắn cờ; chỉ kiểm tra trang chạy được
    upload(client)
    assert client.get("/review").status_code == 200
