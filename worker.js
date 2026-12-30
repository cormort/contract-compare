// 網頁版後端：在瀏覽器裡用 Pyodide 跑同一套 Python。合約只存這個瀏覽器的 IndexedDB，不會送出。
import { loadPyodide } from 'https://cdn.jsdelivr.net/pyodide/v314.0.8/full/pyodide.mjs';

const idb = new Promise((ok, no) => {
  const r = indexedDB.open('contract-compare', 1);
  r.onupgradeneeded = () => r.result.createObjectStore('contracts');
  r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
});
const store = async (mode, fn) => {
  const t = (await idb).transaction('contracts', mode), r = fn(t.objectStore('contracts'));
  return new Promise((ok, no) => { t.oncomplete = () => ok(r.result); t.onerror = t.onabort = () => no(t.error); });
};

const ready = (async () => {
  const get = async f => { const r = await fetch(f); if (!r.ok) throw Error(`讀不到 ${f}`); return r; };
  const [py, a, b, d, c, zip] = await Promise.all([loadPyodide(),
    get('docx_text.py').then(r => r.text()), get('compare.py').then(r => r.text()), get('disputes.txt').then(r => r.text()), get('cases.txt').then(r => r.text()), get('templates.zip').then(r => r.arrayBuffer())]);
  py.FS.writeFile('docx_text.py', a); py.FS.writeFile('compare.py', b); py.FS.writeFile('disputes.txt', d); py.FS.writeFile('cases.txt', c);
  py.FS.writeFile('templates.zip', new Uint8Array(zip));
  py.runPython(`
import json, sys, zipfile
sys.path.insert(0, "")
from functools import lru_cache
from compare import best_template, parse, report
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
        n, s = best_template(get(q["doc"]), {n: get("templates/" + n) for n in names("templates")})
        out = {"name": n, "score": s}
    else:
        out = report(get(q["a"]), get(q["b"]))
    return json.dumps(out, ensure_ascii=False)

def add(name, data):
    if not name.lower().endswith(".docx"):
        raise ValueError("網頁版只支援 .docx；.doc、.odt 請先用 Word 另存成 .docx")
    if "contracts/" + name in texts:
        raise ValueError(f"已有同名合約「{name}」，請改檔名再加入")
    text = docx_text(bytes(data))
    if not parse(text):
        raise ValueError("讀不到文字（可能是掃描圖片）")
    return text

def put(name, text):
    texts["contracts/" + name] = text

def drop(name):
    texts.pop("contracts/" + name, None)
`);
  const g = n => py.globals.get(n);
  const keys = await store('readonly', s => s.getAllKeys()), vals = await store('readonly', s => s.getAll());
  keys.forEach((k, i) => g('put')(k, vals[i]));
  return g;
})();

onmessage = async ({ data: { id, path, q, file } }) => {
  try {
    const g = await ready;
    let out;
    if (path == '/api/upload') {
      const text = g('add')(q.name, new Uint8Array(await file.arrayBuffer()));
      await store('readwrite', s => s.put(text, q.name)); g('put')(q.name, text); out = { name: q.name };
    } else if (path == '/api/remove') {
      await store('readwrite', s => s.delete(q.name)); g('drop')(q.name); out = {};
    } else out = JSON.parse(g('call')(path, JSON.stringify(q)));
    postMessage({ id, out });
  } catch (e) {
    // Python 例外只留最後一行的訊息
    const m = String(e.message || e).trim().split('\n').pop().replace(/^\w+Error: /, '');
    postMessage({ id, error: m });
  }
};
