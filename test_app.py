"""python3 test_app.py — 檢查本機 API 的上傳／移除／版本建議與基本存取控制。"""
import http.client
import io
import json
import tempfile
import threading
import zipfile
from http.server import ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote

import app

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def docx(text):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("word/document.xml", f"<w:document {NS}><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>")
    return buf.getvalue()


def request(port, method, path, body=None, headers=None):
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
    conn.request(method, path, body=body, headers=headers or {})
    res = conn.getresponse()
    data = res.read()
    conn.close()
    return res.status, json.loads(data) if data else None


with tempfile.TemporaryDirectory() as tmp:
    old_root, old_port = app.ROOT, app.PORT
    try:
        app.ROOT = Path(tmp)
        (app.ROOT / "templates").mkdir()
        (app.ROOT / "contracts").mkdir()
        (app.ROOT / "templates" / "測試範本.docx").write_bytes(docx("第一條 付款\n廠商應於30日內付款。"))
        server = ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        app.PORT = server.server_address[1]
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            port = app.PORT
            code, docs = request(port, "GET", "/api/docs")
            assert code == 200 and docs["templates"] == ["測試範本.docx"] and docs["contracts"] == [], (code, docs)
            (app.ROOT / "templates" / "農業部_測試_1150101.txt").write_text("第一條 付款\n廠商應於30日內付款。", "utf-8")
            pick = lambda src: request(port, "GET", "/api/suggest?doc=" + quote("templates/測試範本.docx") + "&src=" + quote(src))
            assert pick("農業部")[1]["name"] == "農業部_測試_1150101.txt" and pick("工程會")[1]["name"] == "測試範本.docx"
            (app.ROOT / "templates" / "農業部_測試_1150101.txt").unlink()
            code, res = request(port, "GET", "/api/suggest?doc=" + "templates/" + "%E6%B8%AC%E8%A9%A6%E7%AF%84%E6%9C%AC.docx")
            assert code == 200 and {"name", "score", "exact", "cos"} <= res.keys(), (code, res)
            # 上傳與移除都要自訂標頭，避免跨站表單／GET 觸發
            code, res = request(port, "POST", "/api/upload?name=x.docx", docx("測試"), {"Content-Type": "application/octet-stream"})
            assert code == 403, (code, res)
            code, res = request(port, "POST", "/api/upload?name=x.docx", docx("第一條 付款\n廠商應於30日內付款。"),
                                {"Content-Type": "application/octet-stream", "X-Upload": "1"})
            assert code == 200 and res["name"] == "x.docx" and (app.ROOT / "contracts" / "x.docx").exists(), (code, res)
            code, res = request(port, "POST", "/api/remove?name=x.docx")
            assert code == 403, (code, res)
            code, res = request(port, "POST", "/api/remove?name=x.docx", b"", {"X-Upload": "1"})
            assert code == 200 and not (app.ROOT / "contracts" / "x.docx").exists(), (code, res)
            # 移除只是移到 contracts/removed/，內容不變、不出現在清單；同名再移除一次也不互相覆蓋
            removed = app.ROOT / "contracts" / "removed"
            assert (removed / "x.docx").exists() and res["moved"] == "contracts/removed/x.docx", res
            first = (removed / "x.docx").read_bytes()
            (app.ROOT / "contracts" / "x.docx").write_bytes(b"second")
            code, res = request(port, "POST", "/api/remove?name=x.docx", b"", {"X-Upload": "1"})
            assert code == 200 and (app.ROOT / res["moved"]).read_bytes() == b"second", (code, res)
            assert (removed / "x.docx").read_bytes() == first and len(list(removed.iterdir())) == 2
            assert request(port, "GET", "/api/docs")[1]["contracts"] == []
            # 路徑穿越會被縮成檔名，不會寫到 contracts/ 以外
            code, res = request(port, "POST", "/api/upload?name=../evil.docx", docx("第一條 付款\n廠商應於30日內付款。"),
                                {"Content-Type": "application/octet-stream", "X-Upload": "1"})
            assert code == 200 and res["name"] == "evil.docx" and (app.ROOT / "contracts" / "evil.docx").exists()
            assert not (app.ROOT / "evil.docx").exists()
            code, res = request(port, "POST", "/api/upload?name=evil.txt", docx("x"), {"X-Upload": "1"})
            assert code == 400, (code, res)
            # 移除合約時應一併清掉 cache/contracts/ 轉檔快取
            cached = app.ROOT / "cache" / "contracts" / "evil.docx.docx"
            cached.parent.mkdir(parents=True, exist_ok=True)
            cached.write_bytes(b"cached")
            code, res = request(port, "POST", "/api/remove?name=evil.docx", b"", {"X-Upload": "1"})
            assert code == 200 and not cached.exists(), (code, res, cached.exists())
            # 非預期內部例外應回 500，不偽裝成 400
            import contextlib
            with contextlib.redirect_stderr(io.StringIO()):
                code, res = request(port, "GET", "/")  # tmp 裡沒有 index.html
            assert code == 500, (code, res)
            # .pdf 壞檔應回 400；文字型 .pdf 可與 .docx 範本直接跨格式比對
            code, res = request(port, "POST", "/api/upload?name=bad.pdf", b"not a pdf", {"X-Upload": "1"})
            assert code == 400 and not (app.ROOT / "contracts" / "bad.pdf").exists(), (code, res)
            import compare as _cmp
            old_pdf_text = _cmp.pdf_text
            try:
                _cmp.pdf_text = lambda p: "第一條 付款\n廠商應於60日內付款。" if b"%PDF-" in Path(p).read_bytes() else (_ for _ in ()).throw(ValueError("bad"))
                code, res = request(port, "POST", "/api/upload?name=c.pdf", b"%PDF-1.4\n%%EOF",
                                    {"Content-Type": "application/pdf", "X-Upload": "1"})
                assert code == 200 and res["name"] == "c.pdf", (code, res)
                code, rep = request(port, "GET", "/api/compare?a=templates/%E6%B8%AC%E8%A9%A6%E7%AF%84%E6%9C%AC.docx&b=contracts/c.pdf")
                assert code == 200 and {"unfilled", "key_terms", "external_refs"} <= rep.keys(), (code, rep)
                assert any(r["status"] == "修改" and "30" in r["a"] and "60" in r["b"] for r in rep["rows"]), (code, rep)
            finally:
                _cmp.pdf_text = old_pdf_text
            # DNS rebinding 防護：錯誤的 Host 不可讀
            code, res = request(port, "GET", "/api/docs", headers={"Host": "evil.example"})
            assert code == 403, (code, res)
        finally:
            server.shutdown()
            server.server_close()
    finally:
        app.ROOT, app.PORT = old_root, old_port

print("ok app")
