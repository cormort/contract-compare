"""契約條款解析與比對（只用標準庫；檔案轉文字靠本機 LibreOffice）。"""
import collections
import difflib
import math
import os
import pathlib
import re
import shutil
import subprocess
import tempfile
import threading
import unicodedata
from functools import lru_cache

from docx_text import docx_text

ROOT = pathlib.Path(__file__).resolve().parent
CACHE = ROOT / "cache"
EXTS = {".docx", ".doc", ".odt"}
_lock = threading.Lock()

CHECKED = "■█☑☒▣✓✔✅\uf052\uf0fe\uf0fd\uf0fc\uf06e"
BOX = str.maketrans({**{c: "■" for c in CHECKED}, **{c: "□" for c in "☐▢◻\uf0a8\uf06f\uf0a3\uf071"}})
NUM = "一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾"
LABELS = [  # 由上而下的編號層級樣式
    ("條", rf"第[{NUM}\d]+條(?:之[{NUM}\d]+)?(?![第之款項目及至、,附])"),
    ("一、", rf"[{NUM}]+[、.]"),
    ("(一)", rf"\([{NUM}]+\)"),
    ("1.1", r"\d+(?:\.\d+)+\.?(?=\s)"),
    ("1.", r"\d{1,2}[.、](?!\d)"),
    ("(1)", r"\(\d{1,2}\)"),
    ("【1】", r"【\d+】"),
]
LABEL_RE = re.compile(r"\s*(□|■)?\s*(?:" + "|".join(f"({p})" for _, p in LABELS) + r")\s*")
ATTACH_RE = re.compile(rf"^(?:第[{NUM}\d]+條(?:其他)?附件|附件|附錄|附表)")
TOC_RE = re.compile(r"^第.{1,4}條.*[\t.…·]\s*\d+$")
# 空格欄位：底線、連續空白、○○
BLANK_RE = re.compile(r"\s*_[_\s]*|\s*[○◎][○◎\s]*|\s{2,}")
NOTE_RE = re.compile(r"\([^()]*(?:載明|填寫|勾選|填列|免填)[^()]*\)")
WORD_RE = re.compile(r"\w")
WS_RE = re.compile(r"\s+")
AFTER_END_RE = re.compile(r"(?<=[。;])\s+")
TITLE_RE = re.compile(rf"^(?:第[{NUM}\d]+條(?:之[{NUM}\d]+)?|[{NUM}]+[、.])\s*")
BOX_RE = re.compile(r"[□■]([^□■]*)")
PARTY_HEAD_RE = re.compile(r"([^、,。及與和\n]{0,40})\(以下簡稱[「『\"]?甲方")
DIGIT_RE = re.compile(r"\d")
LEAD_RE = re.compile(r"[^。]*$")
COLON_END_RE = re.compile(r":(?:\([^()]*\))?$")
PCT_CN_RE = re.compile(r"([百千])分之([零一二三四五六七八九十百]+|\d+(?:\.\d+)?)")
NUM_CN_RE = re.compile(r"([零一二三四五六七八九十百]+)(?=個?(?:倍|次|日|天|工作天|月|年|小時))")
AMOUNT_RE = re.compile(r"(\d+(?:\.\d+)?)(?:個?(?:工作|日曆)?)([‰%倍次日天月年]|小時)")
VALID_UNITS = set("‰%倍次日天月年小時")
CASE_ID_RE = re.compile(r"[A-Z]+,\d+,[^,]+,\d+,\d{8},\d+")
B = "\0"  # 空格欄位的內部標記


def to_text(path):
    """轉成純文字。.docx 直接讀；.doc、.odt 先用 LibreOffice 轉成 .docx（依修改時間快取）。"""
    path = pathlib.Path(path)
    if path.suffix.lower() == ".docx":
        return docx_text(path.read_bytes())
    out = CACHE / path.parent.name / (path.name + ".docx")
    mtime = path.stat().st_mtime
    if not out.exists() or out.stat().st_mtime < mtime:
        with _lock:
            if not out.exists() or out.stat().st_mtime < mtime:
                exe = shutil.which("soffice") or shutil.which("libreoffice")
                if not exe and pathlib.Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
                    exe = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
                if not exe:
                    raise ValueError("讀取 .doc／.odt 需要安裝 LibreOffice")
                out.parent.mkdir(parents=True, exist_ok=True)
                with tempfile.TemporaryDirectory() as tmp:
                    src = pathlib.Path(tmp) / ("in" + path.suffix.lower())
                    shutil.copy(path, src)
                    try:
                        subprocess.run([exe, "--headless", f"-env:UserInstallation={(CACHE / 'lo').as_uri()}",
                                        "--convert-to", "docx", "--outdir", tmp, str(src)],
                                       capture_output=True, timeout=120)
                    except subprocess.TimeoutExpired:
                        raise ValueError(f"轉換 {path.name} 逾時") from None
                    made = src.with_suffix(".docx")
                    if not made.exists():
                        raise ValueError(f"無法讀取 {path.name}（檔案可能損壞或有密碼）")
                    part = out.with_suffix(".docx.tmp")
                    shutil.copyfile(made, part)
                    os.replace(part, out)
    return docx_text(out.read_bytes())


def norm(s):
    return unicodedata.normalize("NFKC", s.translate(BOX))


def squash(s):
    """標出空格欄位後去掉其餘空白。句號後與句尾非冒號處的多餘空白不算欄位。"""
    s = AFTER_END_RE.sub("", s.strip("\n\r\t")).lstrip()
    s = BLANK_RE.sub(lambda m: m[0] if m[0].isspace() and m.end() == len(s) and s[m.start() - 1] not in ":為" else B, s)
    return WS_RE.sub("", s)


def party_map(text, normalized=False):
    """甲方／乙方 → 機關／廠商，合約 → 契約。預設甲方是機關；開頭寫明「廠商（以下簡稱甲方）」時對調。
    兩組詞等長，所以換過的比對字串和原文逐字對得上，畫面能照樣顯示原文。"""
    head = text[:3000] if normalized else norm(text[:3000])
    m = PARTY_HEAD_RE.search(head)
    a, b = ("廠商", "機關") if m and "廠商" in m[1] else ("機關", "廠商")
    return lambda s: s.replace("甲方", a).replace("乙方", b).replace("合約", "契約")


def parse(text):
    normed = norm(text)
    paras = _parse(normed, "條")
    if len({p["sec"] for p in paras}) < 3:  # 沒有「第X條」的合約，改用「一、標題」分條
        alt = _parse(normed, "一、")
        if len({p["sec"] for p in alt}) >= 3:
            return alt
    return paras


def _parse(normed, head):
    """→ [{sec, label, text, m, key}]；m 為標出空格的比對字串，key 再去掉空格與勾選狀態。"""
    paras, sec, stack, party = [], "前言", [], party_map(normed, normalized=True)
    style = None  # 條號用國字或數字，以第一個為準；附件表單裡另一種寫法的「第1條」不算本文的條
    for s in normed.splitlines():
        if not WORD_RE.search(s.replace("_", "")) or TOC_RE.match(s.strip()):
            continue
        m = LABEL_RE.match(s)
        kind = label = ""
        body = s
        st = s.strip()
        if ATTACH_RE.match(st) and len(st) < 40 and "。" not in s:
            sec, stack = WS_RE.sub(" ", st), []
        elif m:
            i = next(i for i, g in enumerate(m.groups()[1:]) if g)
            kind, label = LABELS[i][0], m[i + 2]
            body = (m[1] or "") + s[m.end():]
            title = NOTE_RE.sub("", body).strip(" ::")
            arabic = bool(DIGIT_RE.search(label))
            is_head = kind == head and title and style in (None, arabic)
            if is_head and len(title) <= 25 and "。" not in title:
                sec, stack, style = f"{label} {title}", [], arabic
                label = ""
            elif is_head:  # 條號後直接接內文、沒有條名
                sec, stack, style = f"{label} {title[:15]}…", [], arabic
                label = ""
            else:
                kinds = [k for k, _ in stack]
                if kind in kinds:
                    stack = stack[:kinds.index(kind)]
                stack = stack + [(kind, label)]
        mm = squash(body)
        text_ = mm.replace(B, "＿＿")
        mm = party(mm)
        key = mm.replace(B, "").replace("■", "□")
        if not WORD_RE.search(key):
            continue
        paras.append({"sec": sec, "label": "".join(l for _, l in stack) if label else "",
                      "text": text_, "m": mm, "key": key})
    return paras


@lru_cache(maxsize=128)
def _load(path, mtime):
    return parse(to_text(path))


def load(path):
    return _load(str(path), pathlib.Path(path).stat().st_mtime)


def _fill(tpl, con):
    """con 是否只是把 tpl 的空格填上？是 → 填入值列表，否 → None。"""
    segs = tpl.replace("■", "□").split(B)
    con = con.replace(B, "")
    flat = con.replace("■", "□")
    if len(segs) == 1:
        return [] if flat == segs[0] else None
    if len("".join(segs)) < 2 or not flat.startswith(segs[0]) or not flat.endswith(segs[-1]):
        return None
    pos, end, fills = len(segs[0]), len(flat) - len(segs[-1]), []
    for seg in segs[1:-1]:
        i = flat.find(seg, pos, end)
        if i < 0:
            return None
        fills.append(con[pos:i])
        pos = i + len(seg)
    return fills + [con[pos:end]] if pos <= end else None


def fill_match(tpl, con):
    """→ (填入值, 被刪掉的填寫說明) 或 None。合約若改寫了說明文字，不算單純填空。"""
    f = _fill(tpl, con)
    if f is not None:
        return [x for x in f if x], []
    clean = lambda s: s.replace(B, "")
    tn, cn = [clean(n) for n in NOTE_RE.findall(tpl)], [clean(n) for n in NOTE_RE.findall(con)]
    if not tn or collections.Counter(cn) - collections.Counter(tn):
        return None
    f = _fill(NOTE_RE.sub("", tpl), NOTE_RE.sub("", con))
    if f is None:
        return None
    for n in cn:
        tn.remove(n)
    return [x for x in f if x], tn


def checks(tpl, con):
    """勾選狀態變動的說明。"""
    def boxes(s):
        return [(m[0][0], m[1].replace(B, "")[:20]) for m in BOX_RE.finditer(s)]
    a, b = boxes(tpl), boxes(con)
    if len(a) != len(b):
        return []
    return [("勾選：" if y[0] == "■" else "取消勾選：") + y[1] for x, y in zip(a, b) if x[0] != y[0]]


def inline(pa, pb):
    """逐字差異 → [[op, a片段, b片段]]。用統一稱謂後的字串比，切回原文顯示。"""
    a, b, out = pa["text"], pb["text"], []
    ka, kb = pa["m"].replace(B, "＿＿"), pb["m"].replace(B, "＿＿")
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        # 夾在兩處改動間的單一相同字併入改動，避免碎片
        if op == "equal" and i2 - i1 < 2 and out and i2 < len(a) and j2 < len(b):
            op = "replace"
        if out and op != "equal" and out[-1][0] != "equal":
            out[-1][1] += a[i1:i2]
            out[-1][2] += b[j1:j2]
        else:
            out.append(["equal" if op == "equal" else "change", a[i1:i2], b[j1:j2]])
    return out


def _title(sec):
    return TITLE_RE.sub("", sec)


def _bigrams(s):
    return {s[i:i + 2] for i in range(len(s) - 1)} or {s}


def align(A, B_):
    """→ {b索引: a索引}。先對齊完全相同段落，再配填空，最後配相似段落。"""
    pair = {}
    sm = difflib.SequenceMatcher(None, [p["key"] for p in A], [p["key"] for p in B_], autojunk=False)
    for i, j, n in sm.get_matching_blocks():
        pair.update((j + k, i + k) for k in range(n))
    matched_a = set(pair.values())
    left_a = [i for i in range(len(A)) if i not in matched_a]
    left_b = [j for j in range(len(B_)) if j not in pair]

    grams_a = {i: _bigrams(A[i]["key"]) for i in left_a}
    grams_b = {j: _bigrams(B_[j]["key"]) for j in left_b}
    title_a = {i: _title(A[i]["sec"]) for i in left_a}
    title_b = {j: _title(B_[j]["sec"]) for j in left_b}
    b_of_a = {i: j for j, i in pair.items()}
    # 每個範本段落在合約中的預期位置，用來在同分時挑最近的
    expect, last = {}, -1
    for i in range(len(A)):
        last = b_of_a.get(i, last + 1)
        expect[i] = last

    b_by_title = {}
    inv_b = {}
    for j in left_b:
        b_by_title.setdefault(title_b[j], []).append(j)
        if len(B_[j]["key"]) >= 10:
            for g in grams_b[j]:
                inv_b.setdefault(g, []).append(j)

    cand = []
    # 同條內配對（含填空與 dice >= 0.45）
    for i in left_a:
        ta, ga, am, ei = title_a[i], grams_a[i], A[i]["m"], expect[i]
        la, has_blank = len(ga), B in am
        for j in b_by_title.get(ta, ()):
            near = -abs(ei - j)
            if has_blank and fill_match(am, B_[j]["m"]) is not None:
                cand.append((2, near, i, j))
                continue
            gb = grams_b[j]
            lb = len(gb)
            if 2 * min(la, lb) < 0.45 * (la + lb):
                continue
            dice = 2 * len(ga & gb) / (la + lb)
            if dice >= 0.45:
                cand.append((dice + 0.1, near, i, j))
        # 跨條配對（dice >= 0.75 且兩邊皆 >= 10 字）：用前綴倒排索引只檢最罕見的 ⌊0.4|ga|⌋+1 個 bigram（數學等價）
        if len(A[i]["key"]) < 10 or not inv_b:
            continue
        probe = sorted(ga, key=lambda g: len(inv_b.get(g, ())))[: (2 * la) // 5 + 1]
        seen = set()
        for g in probe:
            for j in inv_b.get(g, ()):
                if j in seen or title_b[j] == ta:
                    continue
                seen.add(j)
                gb = grams_b[j]
                lb = len(gb)
                if 2 * min(la, lb) < 0.75 * (la + lb):
                    continue
                dice = 2 * len(ga & gb) / (la + lb)
                if dice >= 0.75:
                    cand.append((dice, -abs(ei - j), i, j))

    used = set()
    for _, _, i, j in sorted(cand, reverse=True):
        if i not in used and j not in pair:
            pair[j] = i
            used.add(i)
    return pair


def compare(A, B_):
    """A 為基準、B_ 為合約 → 依合約順序排列的差異列。"""
    pair = align(A, B_)
    b_of_a = {i: j for j, i in pair.items()}
    deleted_after, last = {}, -1
    for i in range(len(A)):
        if i in b_of_a:
            last = b_of_a[i]
        else:
            deleted_after.setdefault(last, []).append(i)

    def row(status, i=None, j=None, notes=(), diff=None):
        a, b = None if i is None else A[i], None if j is None else B_[j]
        p = b or a
        return {"status": status, "i": i, "j": j, "sec": p["sec"], "notes": list(notes), "diff": diff,
                "la": a["label"] if a else "", "lb": b["label"] if b else "",
                "a": a["text"] if a else "", "b": b["text"] if b else ""}

    # 合約把同一段寫了好幾次（比範本多）的，之後只改一處就會前後矛盾；太短的和附件裡的多是表單用語，不算
    n_a, same = collections.Counter(p["key"] for p in A), {}
    for j, b in enumerate(B_):
        if len(b["key"]) >= 10 and not ATTACH_RE.match(b["sec"]):
            same.setdefault(b["key"], []).append(j)

    def repeats(j):
        js = same.get(B_[j]["key"], [])
        if j not in js or len(js) <= max(1, n_a[B_[j]["key"]]):
            return []
        return ["重複：與" + "、".join("「" + (B_[k]["sec"] + " " + B_[k]["label"]).strip() + "」" for k in js if k != j) + "的條文相同"]

    rows = [row("刪除", i) for i in deleted_after.get(-1, [])]
    for j, b in enumerate(B_):
        if j not in pair:
            rows.append(row("新增", None, j, repeats(j)))
        else:
            a = A[pair[j]]
            f = fill_match(a["m"], b["m"])
            notes = checks(a["m"], b["m"])
            if a["key"] == b["key"]:
                status = "填空" if notes else "相同"
            elif f is not None:
                status = "填空"
                notes += [f"填入：{x}" for x in f[0]] + [f"刪去說明：{x}" for x in f[1]]
            else:
                status = "修改"
                notes += repeats(j)
            ta, tb = _title(a["sec"]), _title(b["sec"])
            if ta != tb and difflib.SequenceMatcher(None, ta, tb).ratio() < 0.5 and len(a["key"]) >= 10:
                notes.append(f"移動：原在「{a['sec']}」")
                status = "移動" if status == "相同" else status
            rows.append(row(status, pair[j], j, notes, inline(a, b) if status in ("修改", "填空") else None))
        rows += [row("刪除", i) for i in deleted_after.get(j, [])]
    return rows


def similarity(A, B_):
    a, b = {p["key"] for p in A}, {p["key"] for p in B_}
    return len(a & b) / (len(a | b) or 1)


# 同一主題的常見條名寫法；自擬合約的條名通常和範本不同字
TOPICS = [re.compile(t) for t in (
    "標的|服務內容|服務範圍|工作內容|工作範圍|工作項目|委託事項|委託內容", "價金之(?:給付|計算方式)$|總價|金額|報酬|費用$|計價",
    "給付條件|付款|請款|支付", "稅", "期限|期間", "驗收|交付及審查", "保險", "保證金", "保固", "遲延|逾期|罰則|罰款",
    "智慧財產|著作|權利(?:及責任|歸屬|義務)", "契約變更|轉讓|轉包", "終止|解除|解約", "爭議|涉訟|訴訟|管轄|仲裁|準據法", "保密|機密|個人資料|個資")]


def sections(A, B_):
    """逐條對照：依條名與用字把兩邊的條配對。給結構或用語與範本差很多的合約用。
    → [{a, b, pa, pb}]，依合約順序；a 或 b 為 None 表示另一邊找不到對應的條。"""
    def group(P):
        g = {}
        for p in P:
            g.setdefault(p["sec"], []).append(p)
        return g
    ga, gb = group(A), group(B_)

    # 罕見字詞權重高，避免「機關」「廠商」這種每條都有的詞主導配對
    count = {(s, k): collections.Counter(x for p in v for x in _bigrams(p["key"]))
             for s, g in (("a", ga), ("b", gb)) for k, v in g.items()}
    df = collections.Counter(x for c in count.values() for x in c)
    vec = {}
    for k, c in count.items():
        v = {x: (1 + math.log(n)) * math.log(len(count) / df[x] + 1) for x, n in c.items()}
        length = math.sqrt(sum(w * w for w in v.values())) or 1
        vec[k] = {x: w / length for x, w in v.items()}

    ta_map = {i: _title(i) for i in ga}
    tb_map = {j: _title(j) for j in gb}
    topic_a = {i: sum(1 << idx for idx, t in enumerate(TOPICS) if t.search(ta_map[i])) for i in ga}
    topic_b = {j: sum(1 << idx for idx, t in enumerate(TOPICS) if t.search(tb_map[j])) for j in gb}

    cand = []
    for i in ga:
        va, ta, top_a = vec["a", i], ta_map[i], topic_a[i]
        for j in gb:
            if (i == "前言") != (j == "前言"):
                continue
            vb, tb = vec["b", j], tb_map[j]
            body = sum(va[x] * vb[x] for x in (va.keys() & vb.keys()))
            title = difflib.SequenceMatcher(None, ta, tb).ratio() if ta and tb else 0
            topic = bool(top_a & topic_b[j])
            if topic or title >= 0.75 or body >= 0.2 or body + title * 0.3 >= 0.25:
                cand.append((body + title + topic * 0.5, i, j))
    pair, used = {}, set()
    for _, i, j in sorted(cand, key=lambda c: -c[0]):
        if i not in used and j not in pair:
            pair[j] = i
            used.add(i)

    keys_a, keys_b = {p["key"] for p in A}, {p["key"] for p in B_}
    show = lambda P, other: [[p["label"], p["text"], p["key"] in other] for p in P]
    out = [{"a": i, "b": None, "pa": show(ga[i], keys_b), "pb": []} for i in ga if i not in used]
    return out + [{"a": pair.get(j), "b": j, "pa": show(ga[pair[j]], keys_b) if j in pair else [],
                   "pb": show(gb[j], keys_a)} for j in gb]


# 風險條款分類：（名稱, 條名樣式, 條文樣式）。條名符合時整條都算；條文比對的是統一稱謂後的字串
RISKS = [(n, re.compile(t), re.compile(k)) for n, t, k in (
    ("違約金", "遲延|逾期|罰則|罰款|違約", "違約金|罰款|罰金|計罰|扣罰|每逾|(?:逾期|遲延|每日).{0,20}(?:[千百]分之|‰)"),
    ("責任上限與損害賠償", "賠償|責任(?:上限|限制)", "賠償|所失利益|追償|責任.{0,10}(?:上限|為限)|(?:一切|全部|完全|無限|連帶).{0,6}責任|責任.{0,40}(?:減少|減輕|免除)"),
    ("終止解除", "終止|解除|解約", "終止|解除|解約|暫停執行|暫停履約"),
    ("智慧財產權", "智慧財產|著作|權利歸屬", "智慧財產|著作|專利|商標|營業秘密"),
    ("保密與個資", "保密|機密|個人資料|個資", "保密|機密|洩漏|個人資料|個資"),
    ("轉包分包", "轉包|分包|複委託", "轉包|分包|複委託|再委託"),
    ("付款與扣款", "付款|請款|支付|給付條件", "付款|請款|扣抵|扣款|減價|暫停給付"))]


def risk_tags(P):
    """每段屬於哪些風險類別 → [set(RISKS 索引)]。以「:」帶出細目的段落，細目跟著算同一類。"""
    out, parents, sec, sec_tags, is_attach = [], [], None, set(), False  # parents: [(編號, 類別)]，有細目的上層
    for p in P:
        if p["sec"] != sec:
            sec, parents, last = p["sec"], [], ""
            tsec = _title(sec)
            sec_tags = {i for i, (_, t, _) in enumerate(RISKS) if t.search(tsec)}
            is_attach = bool(ATTACH_RE.match(sec))
        label = p["label"]
        if label:
            last = label
            parents = [x for x in parents if label != x[0] and label.startswith(x[0])]
        else:  # 沒有編號的段落接在前一個編號底下
            parents = [x for x in parents if last.startswith(x[0])]
        key = p["key"]
        tags = sec_tags | {i for i, (_, _, k) in enumerate(RISKS) if i not in sec_tags and k.search(key)}
        if parents:
            tags = tags.union(*(x[1] for x in parents))
        if label and not is_attach:  # 附件的作業流程層層用「:」帶出，傳下去全是雜訊
            lead = LEAD_RE.search(key)[0]  # 帶出細目的那一句；前面幾句提到別類的詞不往下傳
            if COLON_END_RE.search(lead):
                down = {i for i, (_, _, k) in enumerate(RISKS) if k.search(lead)}
                if down:
                    parents.append((label, down))
        out.append(tags)
    return out


def risks(A, B_, rows):
    """→ [{name, a, b, rows}]：a、b 為兩邊這類條款的段數，rows 為 compare() 結果的索引。"""
    ta, tb = risk_tags(A), risk_tags(B_)
    out = [{"name": n, "a": sum(i in t for t in ta), "b": sum(i in t for t in tb), "rows": []}
           for i, (n, _, _) in enumerate(RISKS)]
    for n, r in enumerate(rows):
        for i in (ta[r["i"]] if r["i"] is not None else set()) | (tb[r["j"]] if r["j"] is not None else set()):
            out[i]["rows"].append(n)
    return out


def _phrase(w):
    return "[^,。;:、]{0,15}?".join(re.escape(norm(x)) for x in w.split("…"))


def load_disputes(text):
    """履約爭議用語字典（格式見 disputes.txt）→ (用語規則, 數字規則)。寫錯格式就直接報錯，免得規則默默失效。"""
    words, nums = [], []
    for n, line in enumerate(text.splitlines(), 1):
        line = line.split("#")[0].strip()
        if not line:
            continue
        m = re.fullmatch(r"(?:數字變大\s+(\S+?):)?(.+?)=\s*(不利|有利|注意)\s*\|\s*(\S.*)", line)
        if not m:
            raise ValueError(f"disputes.txt 第 {n} 行格式不對：{line}")
        terms = [w.strip() for w in m[2].split(",") if w.strip()]
        if not terms:
            raise ValueError(f"disputes.txt 第 {n} 行沒有關鍵詞：{line}")
        if m[1]:
            if not set(m[1]) <= VALID_UNITS:
                raise ValueError(f"disputes.txt 第 {n} 行單位不支援：{m[1]}")
            nums.append((m[1], re.compile("|".join(map(_phrase, terms))), m[3], m[4]))
        else:
            for w in terms:
                parts = tuple(norm(x) for x in w.split("…") if x)
                words.append((w, parts, re.compile(_phrase(w)), m[3], m[4]))
    return sorted(words, key=lambda w: -len(w[0].replace("…", ""))), nums


DISPUTES = load_disputes((ROOT / "disputes.txt").read_text("utf-8"))
OPPOSITE = {"不利": "有利", "有利": "不利", "注意": "注意"}


def _hits(s):
    """→ {(影響, 提醒): 條文裡實際的字}。長的先比，比過的字遮掉。"""
    if not s:
        return {}
    out = {}
    for _, parts, pat, effect, tip in DISPUTES[0]:
        if not all(p in s for p in parts):
            continue
        found = False
        for m in pat.finditer(s):
            out.setdefault((effect, tip), m[0])
            found = True
        if found:
            s = pat.sub(lambda m: "\1" * len(m[0]), s)
    return out


def _cn(s):
    """國字數字（百以內）→ int。"""
    if s.isdigit():
        return int(s)
    total, d = 0, 0
    for c in s:
        if c in "十百":
            total += (d or 1) * (10 if c == "十" else 100)
            d = 0
        else:
            d = "零一二三四五六七八九".index(c)
    return total + d


def _amounts(s):
    """→ [(數值, 單位)]；百分之二十與 20% 視為相同。"""
    s = PCT_CN_RE.sub(lambda m: (m[2] if "." in m[2] else str(_cn(m[2]))) + "%‰"[m[1] == "千"], s)
    s = NUM_CN_RE.sub(lambda m: str(_cn(m[1])), s)
    return [(float(x), u) for x, u in AMOUNT_RE.findall(s)]


def judge(a, b):
    """依字典判斷改動對廠商的影響。a、b 為比對字串（沒有就是空字串）→ [[影響, 說明]]。"""
    a, b = a.replace(B, ""), b.replace(B, "")
    ha, hb = _hits(a), _hits(b)
    out = [[k[0], f"多了「{w}」：{k[1]}"] for k, w in hb.items() if k not in ha]
    out += [[OPPOSITE[k[0]], f"少了「{w}」（{k[1]}）"] for k, w in ha.items() if k not in hb]
    if a and b:
        amt_a = amt_b = None
        for units, pat, effect, tip in DISPUTES[1]:
            if pat.search(a) and pat.search(b):
                if amt_a is None:
                    amt_a, amt_b = _amounts(a), _amounts(b)
                x = [n for n in amt_a if n[1][-1] in units]
                y = [n for n in amt_b if n[1][-1] in units]
                if len(x) == len(y) and [n[1] for n in x] == [n[1] for n in y]:
                    for (p, u), (q, _) in zip(x, y):
                        if p != q:
                            out.append([effect if q > p else OPPOSITE[effect],
                                        f"{p:g}{u} → {q:g}{u}：{tip if q > p else '與「' + tip + '」相反'}"])
    return out


def load_cases(text):
    """判決提醒（格式見 cases.txt）→ [{reason, tip, refs: [[簡稱, 裁判書 ID]], checks: [[前|中, 事項]], pat}]。"""
    out = []
    for n, line in enumerate(text.splitlines(), 1):
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        m = re.fullmatch(r"(.+?)=([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)", line)
        refs = [[p.strip() for p in x.split("@", 1)] for x in m[4].split(";")] if m else []
        terms = [w.strip() for w in m[1].split(",") if w.strip()] if m else []
        checks = [[p.strip() for p in x.split(":", 1)] for x in m[5].split(";")] if m else []
        if (not terms or not refs or any(len(x) != 2 or not x[0] or not CASE_ID_RE.fullmatch(x[1]) for x in refs)
                or any(len(x) != 2 or x[0] not in ("前", "中") or not x[1] for x in checks)):
            raise ValueError(f"cases.txt 第 {n} 行格式不對：{line}")
        out.append({"reason": m[2].strip(), "tip": m[3].strip(), "refs": refs, "checks": checks,
                    "pat": re.compile("|".join(map(_phrase, terms)))})
    return out


CASES = load_cases((ROOT / "cases.txt").read_text("utf-8"))
LAW_REF_RE = re.compile(r"\s*([^@\s][^@]*)@([A-Z]\d{7}),(\d+(?:-\d+)?)\s*")


def load_agency(text):
    """機關重點（格式見 agency.txt）→ [{unit, title, look, prep, refs: [[法規與條號, 代碼, 條號]], pat}]；沒有對應條文的 pat 為 None。"""
    out = []
    for n, line in enumerate(text.splitlines(), 1):
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        f = [x.strip() for x in line.split("|")]
        refs = [LAW_REF_RE.fullmatch(x) for x in f[-1].split(";")]
        terms = [w.strip() for w in f[4].split(",") if w.strip()] if len(f) == 6 else []
        if not all(f) or not terms or not all(refs):
            raise ValueError(f"agency.txt 第 {n} 行格式不對：{line}")
        out.append({"unit": f[0], "title": f[1], "look": f[2], "prep": f[3],
                    "refs": [[m[1].strip(), m[2], m[3]] for m in refs],
                    "pat": None if terms == ["-"] else re.compile("|".join(map(_phrase, terms)))})
    return out


AGENCY = load_agency((ROOT / "agency.txt").read_text("utf-8"))


def best_template(con, templates):
    """templates: {檔名: 段落}。→ (檔名, 相似度)；跟哪份都不像時，分數沒有意義，用勞務採購最新版。"""
    if not templates:
        raise ValueError("沒有範本可比對，請先執行 python3 fetch_templates.py")
    score, name = max((similarity(p, con), n) for n, p in templates.items())
    if score < 0.05:
        name = max((n for n in templates if n.startswith("勞務採購_")), default=name)
    return name, score


def report(a, b):
    rows, score = compare(a, b), similarity(a, b)
    for r in rows:
        if r["j"] is not None:  # 判決提醒看合約現有的條文，與範本相同也要標
            m = b[r["j"]]["m"].replace(B, "")
            r["cases"] = [i for i, c in enumerate(CASES) if c["pat"].search(m)]
            r["agency"] = [i for i, c in enumerate(AGENCY) if c["pat"] and c["pat"].search(m)]
        # 整份差很多時，範本條文幾乎都「刪除」，逐段判斷沒有意義，只看合約自己的條文
        if r["status"] in ("修改", "填空", "新增") or r["status"] == "刪除" and score >= 0.4:
            r["judge"] = judge(a[r["i"]]["m"] if r["i"] is not None else "", b[r["j"]]["m"] if r["j"] is not None else "")
    return {"score": score, "rows": rows, "sections": sections(a, b), "risks": risks(a, b, rows),
            "cases": [{k: c[k] for k in ("reason", "tip", "refs", "checks")} for c in CASES],
            "agency": [{k: c[k] for k in ("unit", "title", "look", "prep", "refs")} | {"clause": bool(c["pat"])} for c in AGENCY]}
