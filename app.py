"""合約比較工具。執行：python3 app.py → 開啟 http://127.0.0.1:8841
合約放在 contracts/（用檔名管理），範本放在 templates/。只在本機監聽，不連外。"""
import json
import pathlib
import sys
import traceback
import urllib.parse
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from compare import EXTS, ROOT, best_template, from_source, load, report

PORT = 8841
MAX_UPLOAD = 50 * 1024 * 1024


def docs(folder):
    d = ROOT / folder
    d.mkdir(exist_ok=True)
    exts = EXTS | {".txt"} if folder == "templates" else EXTS
    return sorted((p for p in d.iterdir() if p.suffix.lower() in exts and not p.name.startswith((".", "~"))),
                  key=lambda p: p.name, reverse=True)


def find(doc_id):
    """只接受清單裡有的檔案，避免讀到資料夾以外。"""
    for folder in ("templates", "contracts"):
        for p in docs(folder):
            if f"{folder}/{p.name}" == doc_id:
                return p
    raise ValueError("找不到檔案，請重新整理頁面")


class Handler(BaseHTTPRequestHandler):
    def reply(self, code, body, ctype="application/json"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype + "; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Security-Policy", "default-src 'self' 'unsafe-inline'")
        self.end_headers()
        self.wfile.write(data)

    def handle_req(self, fn):
        # 擋掉其他網站借瀏覽器存取本機服務（DNS rebinding）
        if self.headers.get("Host") not in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
            return self.reply(403, {"error": "forbidden"})
        url = urllib.parse.urlparse(self.path)
        q = {k: v[0] for k, v in urllib.parse.parse_qs(url.query).items()}
        try:
            fn(url.path, q)
        except ValueError as e:  # 單一檔案壞掉或輸入錯誤不該讓整個服務停擺
            self.reply(400, {"error": str(e) or type(e).__name__})
        except Exception:
            traceback.print_exc(file=sys.stderr)
            self.reply(500, {"error": "伺服器內部錯誤"})

    def do_GET(self):
        self.handle_req(self.get)

    def do_POST(self):
        self.handle_req(self.post)

    def get(self, path, q):
        if path == "/":
            self.reply(200, (ROOT / "index.html").read_bytes(), "text/html")
        elif path in ("/judgments.html", "/judgments.json"):
            self.reply(200, (ROOT / path[1:]).read_bytes(), "text/html" if path.endswith("html") else "application/json")
        elif path == "/api/docs":
            self.reply(200, {f: [p.name for p in docs(f)] for f in ("templates", "contracts")})
        elif path == "/api/suggest":  # 最像的工程會範本版本
            if "doc" not in q:
                raise ValueError("缺少 doc 參數")
            names = from_source([p.name for p in docs("templates")], q.get("src"))
            name, score, exact, cos = best_template(load(find(q["doc"])), {n: load(ROOT / "templates" / n) for n in names})
            self.reply(200, {"name": name, "score": score, "exact": exact, "cos": cos})
        elif path == "/api/compare":
            if "a" not in q or "b" not in q:
                raise ValueError("缺少比對檔案參數")
            self.reply(200, report(load(find(q["a"])), load(find(q["b"]))))
        else:
            self.reply(404, {"error": "not found"})

    def post(self, path, q):
        if self.headers.get("X-Upload") != "1":  # 自訂標頭：跨站表單送不出來
            return self.reply(403, {"error": "forbidden"})
        if path == "/api/remove":
            target = next((p for p in docs("contracts") if p.name == q.get("name", "")), None)
            if target is None:
                raise ValueError("找不到合約，請重新整理頁面")
            # 可能是使用者唯一的一份：移到 contracts/removed/ 而不刪除，同名時加編號避免覆蓋
            bin_dir = target.parent / "removed"
            bin_dir.mkdir(exist_ok=True)
            dest, n = bin_dir / target.name, 1
            while dest.exists():
                n += 1
                dest = bin_dir / f"{target.stem} ({n}){target.suffix}"
            target.rename(dest)
            (ROOT / "cache" / "contracts" / (target.name + ".docx")).unlink(missing_ok=True)
            return self.reply(200, {"name": target.name, "moved": f"contracts/removed/{dest.name}"})
        if path != "/api/upload":
            return self.reply(403, {"error": "forbidden"})
        raw_name = q.get("name", "")
        name = pathlib.PurePath(raw_name.replace("\\", "/")).name
        if not name or pathlib.PurePath(name).suffix.lower() not in EXTS or name.startswith((".", "~")):
            raise ValueError("只支援 .docx、.doc、.odt、.pdf")
        size = int(self.headers.get("Content-Length", 0))
        if not 0 < size <= MAX_UPLOAD:
            raise ValueError("檔案是空的或超過 50MB")
        dest = ROOT / "contracts" / name
        docs("contracts")
        data = self.rfile.read(size)
        try:
            with open(dest, "xb") as f:
                f.write(data)
        except FileExistsError:
            raise ValueError(f"已有同名合約「{name}」，請改檔名再加入") from None
        try:
            if not load(dest):
                raise ValueError("讀不到文字（可能是掃描圖片）")
        except Exception:
            dest.unlink(missing_ok=True)
            raise
        self.reply(200, {"name": name})

    def log_message(self, *a):
        pass


if __name__ == "__main__":
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"http://127.0.0.1:{PORT}（Ctrl+C 結束）")
    if "--no-browser" not in sys.argv:
        webbrowser.open(f"http://127.0.0.1:{PORT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
