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
NOTE_RE = re.compile(r"\([^()]*(?:載明|填寫|勾選|填列|免填|擇一|註明|視需要|未載明)[^()]*\)")
WORD_RE = re.compile(r"\w")
WS_RE = re.compile(r"\s+")
AFTER_END_RE = re.compile(r"(?<=[。;])\s+")
TITLE_RE = re.compile(rf"^(?:第[{NUM}\d]+條(?:之[{NUM}\d]+)?|[{NUM}]+[、.])\s*")
BOX_RE = re.compile(r"[□■]([^□■]*)")
PARTY_HEAD_RE = re.compile(r"([^、,。及與和\n]{0,40})\(以下簡稱[「『\"]?甲方")
DIGIT_RE = re.compile(r"\d")
LEAD_RE = re.compile(r"[^。]*$")
COLON_END_RE = re.compile(r":(?:\([^()]*\))?$")
CN_DIGITS = "零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾佰兩"
CN_NORM = str.maketrans("壹貳參肆伍陸柒捌玖拾佰兩仟", "一二三四五六七八九十百二千")
PCT_CN_RE = re.compile(rf"([百千萬])分之([{CN_DIGITS}]+(?:點[{CN_DIGITS}]+)?|\d+(?:\.\d+)?)")
NUM_CN_RE = re.compile(rf"([{CN_DIGITS}]+)(?=個?(?:倍|次|日|天|工作天|日曆天|月|年|小時))")
COMMA_RE = re.compile(r"(?<=\d),(?=\d{3}(?!\d))")
MONEY_RE = re.compile(r"(?<![萬億\d.])(\d+(?:\.\d+)?)([百千仟萬億]+)(?=元)")
MONEY_CN_RE = re.compile(rf"(?<![\d{CN_DIGITS}千仟萬億])[{CN_DIGITS}千仟][{CN_DIGITS}千仟萬億]*(?=元)")
AMOUNT_RE = re.compile(r"(\d+(?:\.\d+)?)(個?(?:工作|日曆)?)(‰|%|倍|次|小時|[日天月年元])")
VALID_UNITS = set("‰%倍次日天月年小時元")
TOKEN_RE = re.compile(r"＿＿|甲方|乙方|合約|機關|廠商|契約|\d+(?:[.,]\d+)?[%‰]?|[A-Za-z]+|.", re.DOTALL)
SEMANTIC_NOISE_RE = re.compile(r"^[，,。；;：:、（）()「」『』\s之的與及或於為以並得應]$")
# 填入值裡有這些，就不只是填空：另起一句，或帶有義務、責任的子句
CLAUSE_RE = re.compile(r"[。;](?!$)|不得|[並且]應|應負|賠償|^(?=.*,).*(?:應|負|逾期)", re.DOTALL)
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
    if len(segs) == 2:
        pos, end = len(segs[0]), len(flat) - len(segs[-1])
        return [con[pos:end]] if pos <= end else None
    # 多空格時用有上限的非貪婪正規表達式回溯，避免填入值含逗號或重複字時提前切斷
    if len(segs) <= 10:
        pat = "^" + "(.{0,400}?)".join(re.escape(s) for s in segs) + "$"
        m = re.match(pat, flat, re.DOTALL)
        return [con[m.start(k):m.end(k)] for k in range(1, len(segs))] if m else None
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


def _tokenize_pair(orig, norm_text):
    """把比對字串切成詞元（數字、英文詞、稱謂詞不拆開），並對應回原文片段。"""
    if len(orig) == len(norm_text):
        spans = [m.span() for m in TOKEN_RE.finditer(norm_text)]
        return [norm_text[s:e] for s, e in spans], [orig[s:e] for s, e in spans]
    return [m[0] for m in TOKEN_RE.finditer(norm_text)], [m[0] for m in TOKEN_RE.finditer(orig)]


def inline(pa, pb):
    """詞元級差異 → [[op, a片段, b片段]]。不拆斷數字與英文，並合併夾在改動間的碎裂相同字。"""
    ka, kb = pa["m"].replace(B, "＿＿"), pb["m"].replace(B, "＿＿")
    ta_k, ta_o = _tokenize_pair(pa["text"], ka)
    tb_k, tb_o = _tokenize_pair(pb["text"], kb)
    raw = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta_k, tb_k, autojunk=False).get_opcodes():
        sa = "".join(ta_o[i1:i2]) if len(ta_o) == len(ta_k) else "".join(ta_k[i1:i2])
        sb = "".join(tb_o[j1:j2]) if len(tb_o) == len(tb_k) else "".join(tb_k[j1:j2])
        kind = "equal" if op == "equal" else "change"
        if raw and kind == "change" and raw[-1][0] == "change":
            raw[-1][1] += sa
            raw[-1][2] += sb
        else:
            raw.append([kind, sa, sb])
    # Semantic cleanup：夾在兩處改動間的極短相同字或純虛字標點，併入改動以減少碎片
    changed = True
    while changed and len(raw) >= 3:
        changed = False
        out = []
        idx = 0
        while idx < len(raw):
            if (0 < idx < len(raw) - 1 and raw[idx][0] == "equal"
                    and out and out[-1][0] == "change" and raw[idx + 1][0] == "change"):
                eq = raw[idx][1]
                prev_len = max(len(out[-1][1]), len(out[-1][2]))
                next_len = max(len(raw[idx + 1][1]), len(raw[idx + 1][2]))
                if (len(eq) <= 1
                        or (len(eq) <= 2 and all(SEMANTIC_NOISE_RE.match(c) for c in eq))
                        or (len(eq) <= 2 and len(eq) * 2 <= min(prev_len, next_len))):
                    out[-1][1] += raw[idx][1] + raw[idx + 1][1]
                    out[-1][2] += raw[idx][2] + raw[idx + 1][2]
                    idx += 2
                    changed = True
                    continue
            out.append(raw[idx])
            idx += 1
        raw = out
    return raw


def _title(sec):
    return TITLE_RE.sub("", sec)


def _bigrams(s):
    return {s[i:i + 2] for i in range(len(s) - 1)} or {s}


def _tfidf_vecs(counts):
    """counts: {key: Counter} → {key: {term: normalized_weight}}。"""
    n_docs = len(counts)
    df = collections.Counter(x for c in counts.values() for x in c)
    vec = {}
    for k, c in counts.items():
        v = {x: (1 + math.log(n)) * math.log(n_docs / df[x] + 1) for x, n in c.items()}
        length = math.sqrt(sum(w * w for w in v.values())) or 1
        vec[k] = {x: w / length for x, w in v.items()}
    return vec


def _cos(va, vb):
    if len(va) > len(vb):
        va, vb = vb, va
    return sum(w * vb[x] for x, w in va.items() if x in vb)


# 同一主題的常見條名寫法；自擬合約的條名通常和範本不同字
TOPICS = [re.compile(t) for t in (
    "標的|服務內容|服務範圍|工作內容|工作範圍|工作項目|委託事項|委託內容", "價金之(?:給付|計算方式)$|總價|金額|報酬|費用$|計價",
    "給付條件|付款|請款|支付", "稅", "期限|期間", "驗收|交付及審查", "保險", "保證金", "保固", "遲延|逾期|罰則|罰款",
    "智慧財產|著作|權利(?:及責任|歸屬|義務)", "契約變更|轉讓|轉包", "終止|解除|解約", "爭議|涉訟|訴訟|管轄|仲裁|準據法", "保密|機密|個人資料|個資")]


def _group_secs(P):
    g = {}
    for p in P:
        g.setdefault(p["sec"], []).append(p)
    return g


def _align_sections(ga, gb):
    """依條名、主題與 TF-IDF 用字配對兩邊的條 → {b條名: a條名}。"""
    count = {(s, k): collections.Counter(x for p in v for x in _bigrams(p["key"]))
             for s, g in (("a", ga), ("b", gb)) for k, v in g.items()}
    vec = _tfidf_vecs(count)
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
            body = _cos(va, vb)
            title = difflib.SequenceMatcher(None, ta, tb).ratio() if ta and tb else 0
            topic = bool(top_a & topic_b[j])
            if topic or title >= 0.75 or body >= 0.2 or body + title * 0.3 >= 0.25:
                cand.append((body + title + topic * 0.5, i, j))
    pair, used = {}, set()
    for _, i, j in sorted(cand, key=lambda c: -c[0]):
        if i not in used and j not in pair:
            pair[j] = i
            used.add(i)
    return pair


def _dp_align_gap(A, B_, ia, ib, grams_a, grams_b, w_a, w_b, idf):
    """在同條的連續未對齊區間內做保序 DP，支援 1-1、1-2（拆段）、2-1（合段）。"""
    m, n = len(ia), len(ib)
    if not m or not n:
        return {}, {}, set(), set()

    def wdice(ga, wa, gb, wb):
        if wa <= 0 or wb <= 0:
            return 0.0
        if len(ga) > len(gb):
            ga, gb = gb, ga
        return 2.0 * sum(idf.get(x, 1.0) for x in ga if x in gb) / (wa + wb)

    def pair_score(i, j):
        ai, bj = A[i], B_[j]
        if ai["key"] == bj["key"]:
            return 2.5
        if B in ai["m"] and fill_match(ai["m"], bj["m"]) is not None:
            return 2.2
        ga, gb = grams_a[i], grams_b[j]
        wa, wb = w_a[i], w_b[j]
        if 2.0 * min(wa, wb) < 0.42 * (wa + wb):
            return -1.0
        s = wdice(ga, wa, gb, wb)
        return s if s >= 0.42 else -1.0

    # 預計算 1-1 分數表
    sim = [[pair_score(ia[p], ib[q]) for q in range(n)] for p in range(m)]
    dp = [[0.0] * (n + 1) for _ in range(m + 1)]
    bt = [[None] * (n + 1) for _ in range(m + 1)]

    for p in range(m + 1):
        for q in range(n + 1):
            cur = dp[p][q]
            if p < m and cur > dp[p + 1][q] or (p < m and bt[p + 1][q] is None and cur == dp[p + 1][q]):
                dp[p + 1][q] = cur
                bt[p + 1][q] = (p, q, "del")
            if q < n and cur > dp[p][q + 1] or (q < n and bt[p][q + 1] is None and cur == dp[p][q + 1]):
                dp[p][q + 1] = cur
                bt[p][q + 1] = (p, q, "ins")
            if p < m and q < n:
                s11 = sim[p][q]
                if s11 > 0 and cur + s11 > dp[p + 1][q + 1]:
                    dp[p + 1][q + 1] = cur + s11
                    bt[p + 1][q + 1] = (p, q, "1-1")
            # 1-to-2 拆段：A[i] 拆成 B_[j] + B_[j+1]
            if p < m and q + 1 < n and sim[p][q] < 2.0 and sim[p][q + 1] < 2.0:
                i, j0, j1 = ia[p], ib[q], ib[q + 1]
                la = len(A[i]["key"])
                lb = len(B_[j0]["key"]) + len(B_[j1]["key"])
                if la >= 12 and lb >= 12 and 2 * min(la, lb) >= 0.72 * (la + lb):
                    ckey = B_[j0]["key"] + B_[j1]["key"]
                    exact = ckey == A[i]["key"]
                    if exact:
                        s12 = 2.35
                    else:
                        cg = _bigrams(ckey)
                        cw = sum(idf.get(x, 1.0) for x in cg)
                        sc = wdice(grams_a[i], w_a[i], cg, cw)
                        best_single = max(sim[p][q], sim[p][q + 1], 0.0)
                        s12 = sc + 0.2 if sc >= 0.78 and sc >= best_single + 0.12 else -1.0
                    if s12 > 0 and cur + s12 > dp[p + 1][q + 2]:
                        dp[p + 1][q + 2] = cur + s12
                        bt[p + 1][q + 2] = (p, q, "1-2-exact" if exact else "1-2")
            # 2-to-1 合段：A[i] + A[i+1] 合併為 B_[j]
            if p + 1 < m and q < n and sim[p][q] < 2.0 and sim[p + 1][q] < 2.0:
                i0, i1, j = ia[p], ia[p + 1], ib[q]
                la = len(A[i0]["key"]) + len(A[i1]["key"])
                lb = len(B_[j]["key"])
                if la >= 12 and lb >= 12 and 2 * min(la, lb) >= 0.72 * (la + lb):
                    ckey = A[i0]["key"] + A[i1]["key"]
                    exact = ckey == B_[j]["key"]
                    if exact:
                        s21 = 2.35
                    else:
                        cg = _bigrams(ckey)
                        cw = sum(idf.get(x, 1.0) for x in cg)
                        sc = wdice(cg, cw, grams_b[j], w_b[j])
                        best_single = max(sim[p][q], sim[p + 1][q], 0.0)
                        s21 = sc + 0.2 if sc >= 0.78 and sc >= best_single + 0.12 else -1.0
                    if s21 > 0 and cur + s21 > dp[p + 2][q + 1]:
                        dp[p + 2][q + 1] = cur + s21
                        bt[p + 2][q + 1] = (p, q, "2-1-exact" if exact else "2-1")

    pair, joins, used_a_extra, used_b_extra = {}, {}, set(), set()
    p, q = m, n
    while p > 0 or q > 0:
        pp, qq, op = bt[p][q]
        if op == "1-1":
            pair[ib[qq]] = ia[pp]
        elif op in ("1-2", "1-2-exact"):
            pair[ib[qq]] = ia[pp]
            used_b_extra.add(ib[qq + 1])
            joins[ib[qq]] = (None, ib[qq + 1])
        elif op in ("2-1", "2-1-exact"):
            pair[ib[qq]] = ia[pp]
            used_a_extra.add(ia[pp + 1])
            joins[ib[qq]] = (ia[pp + 1], None)
        p, q = pp, qq
    return pair, joins, used_a_extra, used_b_extra


def _align_detail(A, B_):
    """階層式對齊：先條對齊 → 條內保序 DP（含填空、拆段、合段）→ 條內亂序與跨條移動。
    → (pair {b索引: a索引}, sec_pair {b條名: a條名}, joins {b索引: (一起對應的下一段 a 索引, 下一段 b 索引)})"""
    pair, joins = {}, {}
    used_a, used_b_skip = set(), set()

    grams_a = [_bigrams(p["key"]) for p in A]
    grams_b = [_bigrams(p["key"]) for p in B_]
    n_total = len(A) + len(B_)
    df = collections.Counter(x for g in grams_a for x in g)
    df.update(x for g in grams_b for x in g)
    idf = {x: math.log((n_total + 1) / (c + 1)) + 1.0 for x, c in df.items()}
    w_a = [sum(idf[x] for x in g) for g in grams_a]
    w_b = [sum(idf[x] for x in g) for g in grams_b]

    ga, gb = _group_secs(A), _group_secs(B_)
    sec_pair = _align_sections(ga, gb)

    idx_a, idx_b = {}, {}
    for i, p in enumerate(A):
        idx_a.setdefault(p["sec"], []).append(i)
    for j, p in enumerate(B_):
        idx_b.setdefault(p["sec"], []).append(j)

    # 第一階段：已對齊的條內，先錨定完全相同區塊，再對空隙做保序 DP（含拆段／合段）
    for sec_b, sec_a in sec_pair.items():
        ia, ib = idx_a[sec_a], idx_b[sec_b]
        ka = [A[i]["key"] for i in ia]
        kb = [B_[j]["key"] for j in ib]
        if ka == kb:
            for i, j in zip(ia, ib):
                pair[j] = i
                used_a.add(i)
            continue
        sm = difflib.SequenceMatcher(None, ka, kb, autojunk=False)
        prev_p = prev_q = 0
        for p, q, n in sm.get_matching_blocks():
            gp, gq = ia[prev_p:p], ib[prev_q:q]
            if gp and gq and len(gp) * len(gq) <= 25000:
                dp_pair, dp_joins, ex_a, ex_b = _dp_align_gap(A, B_, gp, gq, grams_a, grams_b, w_a, w_b, idf)
                pair.update(dp_pair)
                used_a.update(dp_pair.values())
                used_a.update(ex_a)
                used_b_skip.update(ex_b)
                joins.update(dp_joins)
            for k in range(n):
                pair[ib[q + k]] = ia[p + k]
                used_a.add(ia[p + k])
            prev_p, prev_q = p + n, q + n

    # 第二階段：剩餘未配對段落 — 處理條內調序與跨條移動
    left_a = [i for i in range(len(A)) if i not in used_a]
    left_b = [j for j in range(len(B_)) if j not in pair and j not in used_b_skip]
    if not left_a or not left_b:
        return pair, sec_pair, joins

    b_of_a = {i: j for j, i in pair.items()}
    expect, last = {}, -1
    for i in range(len(A)):
        last = b_of_a.get(i, last + 1)
        expect[i] = last

    # 先配完全相同 key（優先同條調序，再跨條移動；跨條限 ≥10 字或唯一，避免短套語亂配）
    b_by_key = {}
    for j in left_b:
        b_by_key.setdefault(B_[j]["key"], []).append(j)
    a_key_cnt = collections.Counter(A[i]["key"] for i in left_a)
    exact_cand = []
    for i in left_a:
        k = A[i]["key"]
        sa = A[i]["sec"]
        for j in b_by_key.get(k, ()):
            same_sec = sec_pair.get(B_[j]["sec"]) == sa or _title(B_[j]["sec"]) == _title(sa)
            if same_sec or len(k) >= 10 or (a_key_cnt[k] == 1 and len(b_by_key[k]) == 1):
                exact_cand.append((1 if same_sec else 0, -abs(expect[i] - j), i, j))
    for _, _, i, j in sorted(exact_cand, reverse=True):
        if i not in used_a and j not in pair:
            pair[j] = i
            used_a.add(i)

    left_a = [i for i in left_a if i not in used_a]
    left_b = [j for j in left_b if j not in pair]
    if not left_a or not left_b:
        return pair, sec_pair, joins

    # 最後以 IDF 加權相似度處理條內調序修改與跨條搬移（前綴倒排索引加速）
    b_by_sec = {}
    inv_b = {}
    for j in left_b:
        mapped = sec_pair.get(B_[j]["sec"])
        if mapped is not None:
            b_by_sec.setdefault(mapped, []).append(j)
        if len(B_[j]["key"]) >= 10:
            for g in grams_b[j]:
                inv_b.setdefault(g, []).append(j)

    def wdice_idx(i, j):
        ga_i, gb_j = grams_a[i], grams_b[j]
        if len(ga_i) > len(gb_j):
            ga_i, gb_j = gb_j, ga_i
        return 2.0 * sum(idf[x] for x in ga_i if x in gb_j) / ((w_a[i] + w_b[j]) or 1.0)

    cand = []
    for i in left_a:
        sa, am, ei = A[i]["sec"], A[i]["m"], expect[i]
        has_blank = B in am
        # 同對齊條內（例如超長區間或條內調序又修改）
        for j in b_by_sec.get(sa, ()):
            near = -abs(ei - j)
            if has_blank and fill_match(am, B_[j]["m"]) is not None:
                cand.append((2.2, near, i, j))
                continue
            if 2.0 * min(w_a[i], w_b[j]) < 0.45 * (w_a[i] + w_b[j]):
                continue
            s = wdice_idx(i, j)
            if s >= 0.45:
                cand.append((s + 0.1, near, i, j))
        # 跨條移動（≥10 字，加權相似度 ≥0.72；用最罕見 bigram 前綴索引篩選）
        if len(A[i]["key"]) < 10 or not inv_b:
            continue
        ga_i = grams_a[i]
        probe = sorted(ga_i, key=lambda g: len(inv_b.get(g, ())))[: (2 * len(ga_i)) // 5 + 1]
        seen = set()
        for g in probe:
            for j in inv_b.get(g, ()):
                if j in seen or sec_pair.get(B_[j]["sec"]) == sa:
                    continue
                seen.add(j)
                if 2.0 * min(w_a[i], w_b[j]) < 0.72 * (w_a[i] + w_b[j]):
                    continue
                s = wdice_idx(i, j)
                if s >= 0.72:
                    cand.append((s, -abs(ei - j), i, j))

    for _, _, i, j in sorted(cand, reverse=True):
        if i not in used_a and j not in pair:
            pair[j] = i
            used_a.add(i)
    return pair, sec_pair, joins


def align(A, B_):
    """→ {b索引: a索引}。先條對齊、再條內保序 DP（含填空／拆段／合段），最後跨條比對。"""
    return _align_detail(A, B_)[0]


def _joined(P, i, i2=None):
    """第 i 段；拆段、合段時把一起對應的下一段接在後面。"""
    if i is None or i2 is None:
        return None if i is None else P[i]
    p, q = P[i], P[i2]
    return {"sec": p["sec"], "label": "＋".join(x for x in (p["label"], q["label"]) if x),
            **{k: p[k] + q[k] for k in ("text", "m", "key")}}


def compare(A, B_):
    """A 為基準、B_ 為合約 → 依合約順序排列的差異列。"""
    pair, sec_pair, joins = _align_detail(A, B_)
    b_of_a = {i: j for j, i in pair.items()}
    deleted_after, last = {}, -1
    joined_a, joined_b = {i2 for i2, _ in joins.values()}, {j2 for _, j2 in joins.values()}
    for i in range(len(A)):
        if i in joined_a:
            continue
        if i in b_of_a:
            last = b_of_a[i]
        else:
            deleted_after.setdefault(last, []).append(i)

    def row(status, i=None, j=None, notes=(), diff=None, i2=None, j2=None):
        a, b = _joined(A, i, i2), _joined(B_, j, j2)
        p = b or a
        return {"status": status, "i": i, "j": j, "i2": i2, "j2": j2, "sec": p["sec"], "notes": list(notes), "diff": diff,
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
    for j in range(len(B_)):
        if j in joined_b:
            continue
        if j not in pair:
            rows.append(row("新增", None, j, repeats(j)))
        else:
            i2, j2 = joins.get(j, (None, None))
            a, b = _joined(A, pair[j], i2), _joined(B_, j, j2)
            f = fill_match(a["m"], b["m"])
            notes = checks(a["m"], b["m"])
            if a["key"] == b["key"]:
                status = "填空" if notes else "相同"
            elif f is not None:
                status = "修改" if any(CLAUSE_RE.search(x) for x in f[0]) else "填空"
                if status == "修改":
                    notes.append("填空處多了條文")
                notes += [f"填入：{x}" for x in f[0]] + [f"刪去說明：{x}" for x in f[1]]
            else:
                status = "修改"
                notes += repeats(j) + (repeats(j2) if j2 is not None else [])
            ta, tb = _title(a["sec"]), _title(b["sec"])
            if (ta != tb and sec_pair.get(b["sec"]) != a["sec"]
                    and difflib.SequenceMatcher(None, ta, tb).ratio() < 0.5 and len(a["key"]) >= 10):
                notes.append(f"移動：原在「{a['sec']}」")
                status = "移動" if status == "相同" else status
            if j2 is not None:
                notes.insert(0, "拆段：範本一段，合約分成兩段")
            elif i2 is not None:
                notes.insert(0, "合段：範本兩段，合約併成一段")
            rows.append(row(status, pair[j], j, notes, inline(a, b) if status in ("修改", "填空") else None, i2, j2))
        rows += [row("刪除", i) for i in deleted_after.get(j, [])]
    return rows


def similarity(A, B_):
    a, b = {p["key"] for p in A}, {p["key"] for p in B_}
    return len(a & b) / (len(a | b) or 1)


def sections(A, B_):
    """逐條對照：依條名與用字把兩邊的條配對。給結構或用語與範本差很多的合約用。
    → [{a, b, pa, pb}]，依合約順序；a 或 b 為 None 表示另一邊找不到對應的條。"""
    ga, gb = _group_secs(A), _group_secs(B_)
    pair = _align_sections(ga, gb)
    used = set(pair.values())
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
        for i in set().union(*(ta[r[k]] for k in ("i", "i2") if r[k] is not None),
                             *(tb[r[k]] for k in ("j", "j2") if r[k] is not None)):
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


OPPOSITE = {"不利": "有利", "有利": "不利", "注意": "注意"}
LAW_REF_RE = re.compile(r"\s*([^@\s][^@]*)@([A-Z]\d{7}),(\d+(?:-\d+)?)\s*")


@lru_cache(maxsize=1)
def _get_disputes():
    return load_disputes((ROOT / "disputes.txt").read_text("utf-8"))


@lru_cache(maxsize=1)
def _get_cases():
    return load_cases((ROOT / "cases.txt").read_text("utf-8"))


@lru_cache(maxsize=1)
def _get_agency():
    return load_agency((ROOT / "agency.txt").read_text("utf-8"))


def _hits(s, disputes=None):
    """→ {(影響, 提醒): [條文裡實際的字, ...]}。長的先比，比過的字遮掉。"""
    if not s:
        return {}
    out = {}
    for _, parts, pat, effect, tip in (disputes or _get_disputes())[0]:
        if not all(p in s for p in parts):
            continue
        found = False
        for m in pat.finditer(s):
            out.setdefault((effect, tip), []).append(m[0])
            found = True
        if found:
            s = pat.sub(lambda m: "\1" * len(m[0]), s)
    return out


def _cn(s):
    """國字數字（含大寫與「兩」）→ int。"""
    if s.isdigit():
        return int(s)
    total = sec = d = 0
    for c in s.translate(CN_NORM):
        if c in "十百千":
            sec += (d or 1) * {"十": 10, "百": 100, "千": 1000}[c]
            d = 0
        elif c == "萬":
            total, sec, d = total + (sec + d) * 10 ** 4, 0, 0
        elif c == "億":
            total, sec, d = (total + sec + d) * 10 ** 8, 0, 0
        else:
            d = "零一二三四五六七八九".index(c)
    return total + sec + d


def _arabic(s):
    """國字的比率、期間、金額改成阿拉伯數字；萬分之換成 ‰，金額去掉千分位並換成元。"""
    def pct(m):
        whole, _, frac = m[2].partition("點")
        n = m[2] if "." in m[2] else str(_cn(whole)) + ("." + "".join(str(_cn(c)) for c in frac) if frac else "")
        return f"{float(n) / 10:g}‰" if m[1] == "萬" else n + "%‰"[m[1] == "千"]

    s = PCT_CN_RE.sub(pct, COMMA_RE.sub("", s))
    s = NUM_CN_RE.sub(lambda m: str(_cn(m[1])), s)
    s = MONEY_RE.sub(lambda m: f"{float(m[1]) * _cn('一' + m[2]):.10g}", s)
    return MONEY_CN_RE.sub(lambda m: str(_cn(m[0])), s)


def _amounts(s):
    """→ [(原始數值, 顯示單位, 基本單位, 維度, 正規化數值)]；支援 ‰↔%、工作天↔日曆天、日↔月↔年換算。"""
    s = _arabic(s)
    out = []
    for num, qual, u in AMOUNT_RE.findall(s):
        val = float(num)
        if u == "‰":
            out.append((val, "‰", u, "ratio", val / 10.0))
        elif u == "%":
            out.append((val, "%", u, "ratio", val))
        elif u == "倍":
            out.append((val, "倍", u, "mult", val))
        elif u == "次":
            out.append((val, "次", u, "count", val))
        elif u == "小時":
            out.append((val, "小時", u, "time", val / 24.0))
        elif u in ("日", "天"):
            if "工作" in qual:
                out.append((val, "工作" + u, u, "time", val * 1.4))
            else:
                out.append((val, ("日曆" if "日曆" in qual else "") + u, u, "time", val))
        elif u == "月":
            out.append((val, "月", u, "time", val * 365.0 / 12))
        elif u == "年":
            out.append((val, "年", u, "time", val * 365.0))
        elif u == "元":
            out.append((val, "元", u, "money", val))
    return out


def _same_amount(x, y):
    """一邊用月、年，另一邊用日數時，大小月的差距不算變動（1 個月與 30 日、1 年與 365 日）。"""
    tol = 0.02 * max(x[4], y[4]) if x[3] == "time" and (x[2] in "月年") != (y[2] in "月年") else 1e-9
    return abs(x[4] - y[4]) <= tol


def _changed_amount_pairs(a, b):
    """從實際改動片段抽出成對的數字變化，避免同段多出無關數字時整段放棄比對。"""
    ta = [m[0] for m in TOKEN_RE.finditer(_arabic(a))]
    tb = [m[0] for m in TOKEN_RE.finditer(_arabic(b))]
    pairs = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        if op == "replace":
            # 向外擴展詞元以保留緊鄰數字的複合單位（例如 15 個工作天）
            sa = "".join(ta[max(0, i1 - 1):min(len(ta), i2 + 4)])
            sb = "".join(tb[max(0, j1 - 1):min(len(tb), j2 + 4)])
            pairs.append((_amounts(sa), _amounts(sb)))
    return pairs


def judge(a, b, disputes=None):
    """依字典判斷改動對廠商的影響。a、b 為比對字串（沒有就是空字串）→ [[影響, 說明]]。"""
    rules = disputes or _get_disputes()
    a, b = a.replace(B, ""), b.replace(B, "")
    ha, hb = _hits(a, rules), _hits(b, rules)
    out = []
    for k, wb in hb.items():
        wa = ha.get(k, [])
        if len(wb) > len(wa):
            w = next((x for x in wb if x not in wa), wb[0])
            out.append([k[0], f"多了「{w}」：{k[1]}"])
    for k, wa in ha.items():
        wb = hb.get(k, [])
        if len(wa) > len(wb):
            w = next((x for x in wa if x not in wb), wa[0])
            out.append([OPPOSITE[k[0]], f"少了「{w}」（{k[1]}）"])
    if a and b:
        amt_a = amt_b = span_pairs = None

        def emit_num(xs, ys, units, effect, tip):
            """兩邊的數字依序同類才逐一比，回傳有沒有比；規則管的單位至少要出現在其中一邊。"""
            if [n[3] for n in xs] != [n[3] for n in ys]:
                return False
            for x, y in zip(xs, ys):
                if (x[2][-1] in units or y[2][-1] in units) and not _same_amount(x, y):
                    up = y[4] > x[4]
                    out.append([effect if up else OPPOSITE[effect],
                                f"{x[0]:,.10g}{x[1]} → {y[0]:,.10g}{y[1]}：{tip if up else '與「' + tip + '」相反'}"])
            return True

        def pick(ns, units):
            return [n for n in ns if n[2][-1] in units]

        for units, pat, effect, tip in rules[1]:
            if pat.search(a) and pat.search(b):
                if amt_a is None:
                    amt_a, amt_b = _amounts(a), _amounts(b)
                if emit_num(pick(amt_a, units), pick(amt_b, units), units, effect, tip):
                    continue
                # 單位換了（1個月 → 60日）：改比同一類的全部數字
                dims = {n[3] for n in pick(amt_a + amt_b, units)}
                if emit_num([n for n in amt_a if n[3] in dims], [n for n in amt_b if n[3] in dims], units, effect, tip):
                    continue
                if span_pairs is None:
                    span_pairs = _changed_amount_pairs(a, b)
                for sx, sy in span_pairs:
                    emit_num([n for n in sx if n[3] in dims], [n for n in sy if n[3] in dims], units, effect, tip)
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


def best_template(con, templates):
    """templates: {檔名: 段落}。→ (檔名, 相似度)；用 TF-IDF + 段落重疊挑選，跟哪份都不像時用勞務採購最新版。"""
    if not templates:
        raise ValueError("沒有範本可比對，請先執行 python3 fetch_templates.py")
    counts = {n: collections.Counter(x for p in ps for x in _bigrams(p["key"])) for n, ps in templates.items()}
    counts["__con__"] = collections.Counter(x for p in con for x in _bigrams(p["key"]))
    vecs = _tfidf_vecs(counts)
    vcon = vecs["__con__"]
    best_key, name, best_cos, best_exact = (-1.0, -1.0), None, 0.0, 0.0
    for n, ps in templates.items():
        cos = _cos(vecs[n], vcon)
        exact = similarity(ps, con)
        # 合併 exact 與 TF-IDF：版本微調看 exact 區分，大量填空靠 TF-IDF 維持準度
        key = (exact + cos * 0.5, cos, n)
        if key > best_key:
            best_key, name, best_cos, best_exact = key, n, cos, exact
    if best_exact < 0.05 and best_cos < 0.35:
        name = max((n for n in templates if n.startswith("勞務採購_")), default=name)
        return name, best_exact
    return name, max(best_exact, best_cos)


def report(a, b, cases=None, agency=None, disputes=None):
    cases_list = _get_cases() if cases is None else cases
    agency_list = _get_agency() if agency is None else agency
    rows = compare(a, b)
    matched = sum(1.0 if r["status"] in ("相同", "填空", "移動") else 0.5 if r["status"] == "修改" else 0.0 for r in rows)
    score = matched / (max(len(a), len(b)) or 1)
    for r in rows:
        pa, pb = _joined(a, r["i"], r["i2"]), _joined(b, r["j"], r["j2"])
        if pb:  # 判決提醒看合約現有的條文，與範本相同也要標
            m = pb["m"].replace(B, "")
            r["cases"] = [i for i, c in enumerate(cases_list) if c["pat"].search(m)]
            r["agency"] = [i for i, c in enumerate(agency_list) if c["pat"] and c["pat"].search(m)]
        # 整份差很多時，範本條文幾乎都「刪除」，逐段判斷沒有意義，只看合約自己的條文
        if r["status"] in ("修改", "填空", "新增") or r["status"] == "刪除" and score >= 0.4:
            r["judge"] = judge(pa["m"] if pa else "", pb["m"] if pb else "", disputes=disputes)
    return {"score": score, "rows": rows, "sections": sections(a, b), "risks": risks(a, b, rows),
            "cases": [{k: c[k] for k in ("reason", "tip", "refs", "checks")} for c in cases_list],
            "agency": [{k: c[k] for k in ("unit", "title", "look", "prep", "refs")} | {"clause": bool(c["pat"])} for c in agency_list]}
