"""把網頁版依賴的執行環境下載到 vendor/，讓網頁預設完全自託管、不從第三方 CDN 執行程式碼。

執行：python3 fetch_vendor.py
版本與 index.html／worker.js／pdf_text.js 寫的版本要一致；已存在且雜湊相符的檔案會略過。
PDF.js 的 cmaps 是字型對照表資料，會從 jsDelivr 清單下載；其他會執行的檔案都有固定 SHA-256。
"""
import hashlib
import json
import pathlib
import urllib.parse
import urllib.request

HERE = pathlib.Path(__file__).parent
PYODIDE_VER = "v314.0.8"
PDFJS_VER = "4.10.38"
PYODIDE_BASE = f"https://cdn.jsdelivr.net/pyodide/{PYODIDE_VER}/full/"
PDFJS_BASE = f"https://cdn.jsdelivr.net/npm/pdfjs-dist@{PDFJS_VER}/"
PDFJS_API = f"https://data.jsdelivr.com/v1/packages/npm/pdfjs-dist@{PDFJS_VER}"

# 相對路徑 -> SHA-256（只有會執行的程式碼與 Python 執行環境需要固定）
PINNED = {
    "pyodide/pyodide.mjs": "1bb8cc14f9405aaa7cd4e00c12edd0a8539de9cc026618d6ee5a9663f367dc70",
    "pyodide/pyodide-lock.json": "5dc2fc119108bc148c7457dc86e7675b5c87e1cafd420b9c34c1eaef7b36c010",
    "pyodide/pyodide.asm.mjs": "22514b8be6980e28a02c8b1d6387ce8dfe666fc4edf8d547cff5dce29ff4d972",
    "pyodide/pyodide.asm.wasm": "e14d49ceca9b4a0e274ea918f3a898de2d3880b6e5573a6cfe1a2267ecc70329",
    "pyodide/python_stdlib.zip": "2bd3394a145bfbbe5bbc9d9d6ab9136abbb986c6fef6c142b3a2962227aa5c28",
    "pdfjs/pdf.min.mjs": "27fc2a057a00f92a4334ad06e17dbd7259912954e9fb7f76400bcca5fd190a9c",
    "pdfjs/pdf.worker.min.mjs": "1baa1844c89c80a5b2797c916e75ab29254be46d8e9cb53cb6364d7aad84be36",
}


def get(url):
    req = urllib.request.Request(url, headers={"User-Agent": "contract-compare vendor fetcher"})
    with urllib.request.urlopen(req, timeout=180) as resp:
        return resp.read()


def save(rel, data):
    dest = HERE / "vendor" / rel
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(data)
    return dest


def main():
    for rel in PINNED:
        dest = HERE / "vendor" / rel
        if dest.exists() and hashlib.sha256(dest.read_bytes()).hexdigest() == PINNED[rel]:
            print("skip", rel)
            continue
        url = (PYODIDE_BASE if rel.startswith("pyodide/") else PDFJS_BASE + "build/") + dest.name
        data = get(url)
        got = hashlib.sha256(data).hexdigest()
        if got != PINNED[rel]:
            raise SystemExit(f"{rel}: SHA-256 不符（下載到 {got}），可能是 CDN 內容變更，請確認版本")
        save(rel, data)
        print(rel, len(data))
    # PDF.js 的 cmaps（字型對照表，只是資料）；缺少時中文 PDF 可能讀不到文字
    cmaps = sorted(f["name"] for f in _files(json.loads(get(PDFJS_API))) if f["name"].startswith("cmaps/"))
    for name in cmaps:
        dest = HERE / "vendor" / "pdfjs" / name
        if dest.exists():
            continue
        data = get(PDFJS_BASE + urllib.parse.quote(name))
        if data[:1] == b"<" or not data:
            raise SystemExit(f"{name}: 下載內容不像 cmap")
        save("pdfjs/" + name, data)
    print("cmaps", len(cmaps), "files")


def _files(node, prefix=""):
    for f in node.get("files", []):
        if "files" in f:
            yield from _files(f, prefix + f["name"] + "/")
        else:
            yield {"name": prefix + f["name"], "size": f.get("size", 0)}


if __name__ == "__main__":
    main()
