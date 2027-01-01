// 網頁版後端：在瀏覽器裡用 Pyodide 跑同一套 Python。合約只存這個瀏覽器的 IndexedDB，不會送出。
// 預設用站內 vendor/pyodide/；只有 vendor 不存在時才回退到 jsDelivr（見 README／fetch_vendor.py）。
const queue = [];
self.onmessage = e => queue.push(e);
const CDN = 'https://cdn.jsdelivr.net/pyodide/v314.0.8/full/pyodide.mjs';
let loadPyodide;
try {
  ({ loadPyodide } = await import('./vendor/pyodide/pyodide.mjs'));
} catch {
  ({ loadPyodide } = await import(CDN));
}

const MAX_UPLOAD = 50 * 1024 * 1024;
let idbP;
const openIdb = () => idbP || (idbP = new Promise((ok, no) => {
  const r = indexedDB.open('contract-compare', 1);
  r.onupgradeneeded = () => r.result.createObjectStore('contracts');
  r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
}).catch(e => { idbP = null; throw e; }));
const store = async (mode, fn) => {
  const t = (await openIdb()).transaction('contracts', mode), r = fn(t.objectStore('contracts'));
  return new Promise((ok, no) => { t.oncomplete = () => ok(r.result); t.onerror = t.onabort = () => no(t.error || r.error); });
};

let ready;
const init = () => ready || (ready = (async () => {
  const get = async f => { const r = await fetch(f, { cache: 'no-cache' }); if (!r.ok) throw Error(`讀不到 ${f}`); return r; };
  const [py, a, o, b, d, c, e, zip] = await Promise.all([loadPyodide(),
    get('docx_text.py').then(r => r.text()), get('odt_text.py').then(r => r.text()), get('compare.py').then(r => r.text()), get('disputes.txt').then(r => r.text()), get('cases.txt').then(r => r.text()), get('agency.txt').then(r => r.text()), get('templates.zip').then(r => r.arrayBuffer())]);
  py.FS.writeFile('docx_text.py', a); py.FS.writeFile('odt_text.py', o); py.FS.writeFile('compare.py', b); py.FS.writeFile('disputes.txt', d); py.FS.writeFile('cases.txt', c); py.FS.writeFile('agency.txt', e);
  py.FS.writeFile('pdf_text.py', 'def pdf_text(p): raise ValueError("PDF 由瀏覽器直接讀取")\n');
  py.FS.writeFile('templates.zip', new Uint8Array(zip));
  py.runPython(`
import json, sys, zipfile
sys.path.insert(0, "")
from functools import lru_cache
from compare import best_template, from_source, parse, report
from docx_text import docx_text
with zipfile.ZipFile("templates.zip") as z:
    texts = {"templates/" + n: z.read(n).decode() for n in z.namelist()}

@lru_cache(maxsize=128)
def paras(text):
    return parse(text)

def get(i):
    if i not in texts:
        raise ValueError("找不到檔案，請重新整理頁面")
    return paras(texts[i])

def names(folder):
    return sorted((k.split("/", 1)[1] for k in texts if k.startswith(folder + "/")), reverse=True)

def call(path, q):
    q = json.loads(q)
    if path == "/api/docs":
        out = {f: names(f) for f in ("templates", "contracts")}
    elif path == "/api/suggest":
        n, s, exact, cos = best_template(get(q["doc"]), {n: get("templates/" + n) for n in from_source(names("templates"), q.get("src"))})
        out = {"name": n, "score": s, "exact": exact, "cos": cos}
    elif path == "/api/compare":
        out = report(get(q["a"]), get(q["b"]))
    else:
        raise ValueError("不支援的請求")
    return json.dumps(out, ensure_ascii=False)

def check_name(name):
    if not name or "/" in name or "\\\\" in name or name.startswith((".", "~")):
        raise ValueError("檔名無效")
    low = name.lower()
    if not low.endswith((".docx", ".pdf")):
        raise ValueError("網頁版只支援 .docx 與文字型 .pdf；.doc、.odt 請先另存成 .docx 或 .pdf")
    if "contracts/" + name in texts:
        raise ValueError(f"已有同名合約「{name}」，請改檔名再加入")
    return ".pdf" if low.endswith(".pdf") else ".docx"

def add(name, data):
    check_name(name)
    text = docx_text(bytes(data))
    if not parse(text):
        raise ValueError("讀不到文字（可能是掃描圖片）")
    return text

def add_text(name, text):
    check_name(name)
    if not parse(text):
        raise ValueError("讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）")
    return text

def put(name, text):
    texts["contracts/" + name] = text

def drop(name):
    texts.pop("contracts/" + name, None)
    paras.cache_clear()  # 移除後不要把合約文字留在記憶體快取
`);
  // 快取 PyProxy，避免每次呼叫 py.globals.get() 洩漏記憶體
  const fns = Object.fromEntries(['call', 'check_name', 'add', 'add_text', 'put', 'drop'].map(n => [n, py.globals.get(n)]));
  const keys = await store('readonly', s => s.getAllKeys()), vals = await store('readonly', s => s.getAll());
  keys.forEach((k, i) => fns.put(k, vals[i]));
  return fns;
})().catch(e => { ready = null; throw e; }));

onmessage = async ({ data: { id, path, q, file } }) => {
  try {
    const fns = await init();
    let out;
    if (path == '/api/upload') {
      if (!file || !file.size || file.size > MAX_UPLOAD) throw Error('檔案是空的或超過 50MB');
      const ext = fns.check_name(q.name);
      const buf = await file.arrayBuffer();
      let text;
      if (ext == '.pdf') {
        const { extractPdfText } = await import('./pdf_text.js');
        const extracted = await extractPdfText(buf);
        text = fns.add_text(q.name, extracted.text);
      } else {
        text = fns.add(q.name, new Uint8Array(buf));
      }
      await store('readwrite', s => s.put(text, q.name)); fns.put(q.name, text); out = { name: q.name };
    } else if (path == '/api/remove') {
      await store('readwrite', s => s.delete(q.name)); fns.drop(q.name); out = {};
    } else out = JSON.parse(fns.call(path, JSON.stringify(q)));
    postMessage({ id, out });
  } catch (e) {
    // Python 例外只留最後一行的訊息
    const m = String(e.message || e).trim().split('\n').pop().replace(/^\w+Error: /, '');
    postMessage({ id, error: m });
  }
};
for (const e of queue.splice(0)) onmessage(e);
