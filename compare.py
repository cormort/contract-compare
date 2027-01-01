"""契約條款解析與比對（只用標準庫；.doc 轉文字靠本機 LibreOffice，.odt 沒有 LibreOffice 時用內建的 odt_text）。"""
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
from odt_text import odt_text
from pdf_text import pdf_text

ROOT = pathlib.Path(__file__).resolve().parent
CACHE = ROOT / "cache"
EXTS = {".docx", ".doc", ".odt", ".pdf"}
_lock = threading.Lock()

CHECKED = "■█☑☒▣✓✔✅\uf052\uf0fe\uf0fd\uf0fc\uf06e"
BOX = str.maketrans({**{c: "■" for c in CHECKED}, **{c: "□" for c in "☐▢◻\uf0a8\uf06f\uf0a3\uf071"}})
NUM = "零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾"
ARTICLE = rf"[{NUM}\d](?:\s*[{NUM}\d])*"
LABELS = [  # 由上而下的編號層級樣式
    ("條", rf"第\s*{ARTICLE}\s*條(?:之\s*{ARTICLE})?(?![第之款項目及至、,附])"),
    ("一、", rf"[{NUM}]+[、.]"),
    ("(一)", rf"\([{NUM}]+\)"),
    ("1.1", r"\d+(?:\.\d+)+\.?(?=\s)"),
    ("1.", r"\d{1,2}[.、](?!\d)"),
    ("(1)", r"\(\d{1,2}\)"),
    ("【1】", r"【\d+】"),
]
LABEL_RE = re.compile(r"\s*(□|■)?\s*(?:" + "|".join(f"({p})" for _, p in LABELS) + r")\s*")
ATTACH_RE = re.compile(rf"^(?:第[{NUM}\d]+條(?:其他)?附件|附件|附錄|附表|【註腳】|【尾註】)")
TOC_RE = re.compile(rf"^第\s*{ARTICLE}\s*條.*[\t.…·]\s*\d+$")
# 空格欄位：底線、連續空白、○○
BLANK_RE = re.compile(r"\s*_[_\s]*|\s*[○◎][○◎\s]*|\s{2,}")
RAW_BLANK_RE = re.compile(r"\s*[＿_﹍﹏][＿_﹍﹏\s]*|\s*[○◎][○◎\s]*|\s{2,}")
NOTE_RE = re.compile(r"\([^()]*(?:載明|填寫|勾選|填列|免填|擇一|註明|視需要|未載明)[^()]*\)")
WORD_RE = re.compile(r"\w")
WS_RE = re.compile(r"\s+")
AFTER_END_RE = re.compile(r"(?<=[。;])\s+")
TITLE_RE = re.compile(rf"^(?:第\s*{ARTICLE}\s*條(?:之\s*{ARTICLE})?|[{NUM}]+[、.])\s*")
REF_RE = re.compile(rf"(?:本契約|本合約|契約|合約)\s*第\s*(\d+(?:\.\d+)+|{ARTICLE})\s*條(?:之\s*({ARTICLE})(?![{NUM}\d般切定併部項款目種個次年月日天]))?")
BOX_RE = re.compile(r"[□■]([^□■]*)")
PARTY_HEAD_RE = re.compile(r"([^\n]{0,80}?)\(以下簡稱[「『\"]?(甲方|乙方)")
PARTY_LINE_RE = re.compile(r"(?:^|[：:；;、,，])\s*(甲方|乙方)\s*[:：]\s*([^，,、；;\n]+)$")
AGENCY_WORDS = ("機關", "政府", "公所", "局", "處", "署", "院", "中心", "學校", "委託人", "招標人", "採購人")
VENDOR_WORDS = ("廠商", "公司", "商號", "受託人", "得標", "企業", "事務所", "合作社", "法人")
DIGIT_RE = re.compile(r"\d")
LEAD_RE = re.compile(r"[^。]*$")
COLON_END_RE = re.compile(r":(?:\([^()]*\))?$")
CN_DIGITS = "零〇一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾佰兩"
CN_NORM = str.maketrans("壹貳參肆伍陸柒捌玖拾佰兩仟〇", "一二三四五六七八九十百二千零")
PCT_CN_RE = re.compile(rf"([百千萬])分之([{CN_DIGITS}]+(?:點[{CN_DIGITS}]+)?|\d+(?:\.\d+)?)")
NUM_CN_RE = re.compile(rf"(?<![第{CN_DIGITS}])([{CN_DIGITS}]+)(?=個?(?:倍|次|日|天|工作天|日曆天|月|年|小時|週|周|季))")
COMMA_RE = re.compile(r"(?<=\d),(?=\d{3}(?!\d))")
AMOUNT_RE = re.compile(r"(?<![第\d])(?<!\d\.)(\d+(?:\.\d+)?)(個?(?:工作|日曆)?)(‰|%|倍|次|小時|週|周|季|[日天月年元])")
# 上限與數字之間不能隔著別的數字或標點，否則是在說另一個數字
CAP_LEFT_RE = re.compile(r"(?<!無)(?<!為)(?<!未設)(?<!不設)上限[^\d，,、。;；]{0,16}$")
CAP_RIGHT_RE = re.compile(r"[^\d，,、。;；]{0,8}(?:為(?:其|最高)?上?限|之上限)")
VALID_UNITS = set("‰%倍次日天月年小時元週周季")
# 日期先遮掉，避免把「114年3月15日」的日、月、年當成期限長度
DATE_RE = re.compile(
    r"(?:(?:中華民國|民國)\s*)?(?:(?:\d{2,4})\s*年\s*)?\d{1,2}\s*月\s*\d{1,2}\s*日"
    r"|(?:(?:中華民國|民國)\s*)?\d{2,4}\s*年\s*\d{1,2}\s*月"
    r"|(?:中華民國|民國)\s*\d{2,4}\s*年|\d{2,4}\s*年度"
    r"|(?:自|於|至|在)\s*(?:中華民國|民國)?\s*\d{2,4}\s*年(?=起|度|間|底|初|中|後|前|止)"
    r"|(?:每|次|本|下|上|同)\s*月\s*\d{1,2}\s*日")
MONEY_TOKEN_RE = re.compile(r"([0-9.,零一二三四五六七八九十百千壹貳參肆伍陸柒捌玖拾佰兩仟萬億]+)(?=元)")
MAX_DP_CELLS = 25000
MAX_JOIN = 8  # 支援 1-8 拆段、8-1 合段
TOKEN_RE = re.compile(r"＿＿|甲方|乙方|合約|機關|廠商|契約|\d+(?:[.,]\d+)?[%‰]?|[A-Za-z]+|.", re.DOTALL)
SEMANTIC_NOISE_RE = re.compile(r"^[，,。；;：:、（）()「」『』\s之的與及或於為以並得應]$")
# 填入值裡有這些，就不只是填空：另起一句，或帶有義務、責任的子句
CLAUSE_RE = re.compile(
    r"[。;](?!$)|不得|[並且]應|(?:廠商|機關|甲方|乙方|受託人|委託人|雙方)應|"
    r"(?:^|[：:,，;；])應(?:於|依|按|負|給付|支付|提供|完成|負擔|辦理|檢附|提出|通知|改善|改正|"
    r"履行|賠償|負責|遵守|配合|維持|確保|使用|取得|交付|返還|繳納|投保|派駐|指派|自)|"
    r"賠償|^(?=.*,).*(?:應|負|逾期)", re.DOTALL)
CASE_ID_RE = re.compile(r"[A-Z]+,\d+,[^,]+,\d+,\d{8},\d+")
B = "\0"  # 空格欄位的內部標記


def to_text(path):
    """轉成純文字。.docx／.pdf 直接讀；.doc、.odt 先用 LibreOffice 轉成 .docx（依修改時間快取）。"""
    path = pathlib.Path(path)
    ext = path.suffix.lower()
    if ext == ".docx":
        return docx_text(path.read_bytes())
    if ext == ".txt":  # 部會範本（fetch_templates.py 已轉好的文字）
        return path.read_text("utf-8")
    if ext == ".pdf":
        return pdf_text(path)
    if ext == ".odt":
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if not exe and pathlib.Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
            exe = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if not exe:  # 沒裝 LibreOffice 時直接解析 ODT（清單自動編號可能不完整）
            return odt_text(path.read_bytes())
    out = CACHE / path.parent.name / (path.name + ".docx")
    mtime = path.stat().st_mtime_ns
    if not out.exists() or out.stat().st_mtime_ns < mtime:
        with _lock:
            if not out.exists() or out.stat().st_mtime_ns < mtime:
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


HYPHENS = str.maketrans({**{c: "-" for c in "\u2010\u2011\u2012\u2013\u2014\u2015\u2212"}, "\u00ad": None})


def norm(s):
    return unicodedata.normalize("NFKC", s.translate(BOX)).translate(HYPHENS)


def squash(s):
    """標出空格欄位後去掉其餘空白。句號後與句尾非冒號處的多餘空白不算欄位。"""
    s = AFTER_END_RE.sub("", s.strip("\n\r\t")).lstrip()
    s = BLANK_RE.sub(lambda m: m[0] if m[0].isspace() and m.end() == len(s) and s[m.start() - 1] not in ":為" else B, s)
    return WS_RE.sub("", s)


def squash_display(s):
    """畫面用：保留原文標點與全半形，只把空白欄位畫成＿＿並去掉多餘空白與不可見軟連字號。"""
    s = s.replace("\u00ad", "")
    s = re.sub(r"(?<=[。；;])\s+", "", s.strip("\n\r\t")).lstrip()
    s = RAW_BLANK_RE.sub(
        lambda m: m[0] if m[0].isspace() and m.end() == len(s) and s[m.start() - 1] not in ":：為" else "＿＿", s)
    return WS_RE.sub("", s)


def _raw_cut(raw, target):
    """正規化後長度達到 target 時，對應的原文切點。"""
    if target <= 0:
        return 0
    for i in range(1, len(raw) + 1):
        if len(norm(raw[:i])) >= target:
            return i
    return len(raw)


def _role(segment):
    """從稱謂前的文字判斷是機關還是廠商。"""
    agency = any(w in segment for w in AGENCY_WORDS)
    vendor = any(w in segment for w in VENDOR_WORDS)
    if vendor and not agency:
        return "vendor"
    if agency and not vendor:
        return "agency"
    if vendor and agency:  # 公司名可能含「中心」「院」等字，先看較明確的角色詞
        if any(w in segment for w in ("公司", "廠商", "受託人", "得標", "商號", "企業")):
            return "vendor"
        if any(w in segment for w in ("機關", "政府", "委託人", "招標人", "採購人")):
            return "agency"
    return None


def party_map(text, normalized=False):
    """甲方／乙方 → 機關／廠商，合約 → 契約。預設甲方是機關；開頭寫明廠商是甲方時對調。
    兩組詞等長，所以換過的比對字串和原文逐字對得上，畫面能照樣顯示原文。"""
    head = text[:3000] if normalized else norm(text[:3000])
    roles = {"甲方": [], "乙方": []}
    for m in PARTY_HEAD_RE.finditer(head):
        r = _role(m[1])
        if r:
            roles[m[2]].append(r)
    for line in head.splitlines():
        m = PARTY_LINE_RE.search(line)
        if m:
            r = _role(m[2])
            if r:
                roles[m[1]].append(r)
    a_role = next((r for r in roles["甲方"] if r), None)
    b_role = next((r for r in roles["乙方"] if r), None)
    # 以甲方稱謂為主；只有乙方有線索時才反推
    swap = a_role == "vendor" or (a_role is None and b_role == "agency")
    a, b = ("廠商", "機關") if swap else ("機關", "廠商")
    return lambda s: s.replace("甲方", a).replace("乙方", b).replace("合約", "契約")


def parse(text):
    normed = norm(text)
    paras = _parse(text, normed, "條")
    if not ({p["sec"] for p in paras} - {"前言"}):  # 完全沒有「第X條」的合約，改用「一、」「1.」「1.1」分條
        for head in ("一、", "1.", "1.1"):
            alt = _parse(text, normed, head)
            if len({p["sec"] for p in alt}) >= 3:
                return alt
    return paras


def _parse(raw_text, normed, head):
    """→ [{sec, label, text, m, key}]；text 保留原文標點，m 為正規化比對字串，key 再去掉空格與勾選狀態。"""
    paras, sec, stack, party = [], "前言", [], party_map(normed, normalized=True)
    style = None  # 條號用國字或數字，以第一個為準；附件表單裡另一種寫法的「第1條」不算本文的條
    raw_lines, norm_lines = raw_text.splitlines(), normed.splitlines()
    if len(raw_lines) != len(norm_lines):  # 極端檔案行數對不上時，寧可退回正規化文字也不要錯位
        raw_lines = norm_lines
    for raw, s in zip(raw_lines, norm_lines):
        if not WORD_RE.search(s.replace("_", "")) or TOC_RE.match(s.strip()):
            continue
        m = LABEL_RE.match(s)
        kind = label = ""
        body = s
        body_raw = raw
        st = s.strip()
        if ATTACH_RE.match(st) and len(st) < 40 and "。" not in s:
            sec, stack = WS_RE.sub(" ", st), []
        elif m:
            i = next(i for i, g in enumerate(m.groups()[1:]) if g)
            kind, label = LABELS[i][0], m[i + 2]
            body = (m[1] or "") + s[m.end():]
            label_end = _raw_cut(raw, m.end())
            checkbox = ""
            if m[1]:
                checkbox = raw[_raw_cut(raw, m.start(1)):_raw_cut(raw, m.end(1))]
            body_raw = checkbox + raw[label_end:]
            title = NOTE_RE.sub("", body).strip(" ::")
            arabic = bool(DIGIT_RE.search(label))
            in_notes = sec in ("【註腳】", "【尾註】")
            is_head = kind == head and title and style in (None, arabic) and not in_notes
            if is_head and len(title) <= 25 and "。" not in title:
                sec, stack, style = f"{label} {title}", [], arabic
                label = ""
            elif is_head:  # 條號後直接接內文、沒有條名
                sec, stack, style = f"{label} {title[:15]}…", [], arabic
                label = ""
            elif kind == head and not title and style in (None, arabic) and not in_notes:
                # 只有「第九條」單獨一行的標題
                sec, stack, style = label, [], arabic
                label = ""
            else:
                kinds = [k for k, _ in stack]
                if kind in kinds:
                    stack = stack[:kinds.index(kind)]
                stack = stack + [(kind, label)]
        mm = squash(body)
        text_ = squash_display(body_raw)
        mm = party(mm)
        key = mm.replace(B, "").replace("■", "□")
        if not WORD_RE.search(key):
            continue
        paras.append({"sec": sec, "label": "".join(l for _, l in stack) if label else "",
                      "text": text_, "m": mm, "key": key})
    return paras


@lru_cache(maxsize=128)
def _load(path, mtime_ns, size):
    return parse(to_text(path))


def load(path):
    st = pathlib.Path(path).stat()
    return _load(str(path), st.st_mtime_ns, st.st_size)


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
    """勾選狀態變動的說明；選項被重排或選項裡有填空時，依文字／填空內容對齊。"""
    def boxes(s):
        def short(t):
            t = t.replace(B, "").strip()
            return t if len(t) <= 40 else t[:39] + "…"
        return [(m[0][0], short(m[1]), m[1]) for m in BOX_RE.finditer(s)]
    a, b = boxes(tpl), boxes(con)
    cand = []
    for i, (_, da, ka) in enumerate(a):
        for j, (_, db, kb) in enumerate(b):
            if da == db:
                cand.append((3, -abs(i - j), i, j))
            elif fill_match(ka, kb) is not None:
                cand.append((2.5, -abs(i - j), i, j))
    pair, used = {}, set()
    for _, _, i, j in sorted(cand, reverse=True):
        if i not in used and j not in pair:
            pair[j] = i
            used.add(i)
    out = []
    for j, (state, display, _) in enumerate(b):
        if j not in pair:
            out.append("新增選項：" + (display or "（未命名）"))
            continue
        old_state, _, _ = a[pair[j]]
        if old_state != state:
            out.append(("勾選：" if state == "■" else "取消勾選：") + display)
    for i, (_, display, _) in enumerate(a):
        if i not in used:
            out.append("移除選項：" + (display or "（未命名）"))
    return out


def _tokenize_pair(orig, norm_text):
    """把比對字串切成詞元（數字、英文詞、稱謂詞不拆開），並對應回原文片段。"""
    if len(orig) == len(norm_text):
        spans = [m.span() for m in TOKEN_RE.finditer(norm_text)]
        return [norm_text[s:e] for s, e in spans], [orig[s:e] for s, e in spans]
    tk = [m[0] for m in TOKEN_RE.finditer(norm_text)]
    to = [m[0] for m in TOKEN_RE.finditer(orig)]
    if len(tk) == len(to):
        return tk, to
    # NFKC 展開（①→1、㎡→m2、㈠→(一)）會讓詞元數量不同；把同一原文字拆出的正規化詞元併回去
    gk, go, idx = [], [], 0
    for token in to:
        want = len(norm(token))
        combined = ""
        while idx < len(tk) and len(combined) < want:
            combined += tk[idx]
            idx += 1
        if len(combined) != want:
            return tk, to
        gk.append(combined)
        go.append(token)
    return (gk, go) if idx == len(tk) else (tk, to)


def _myers_opcodes(a, b, max_d=4000):
    """Myers O((N+M)D) 最短編輯腳本，回傳與 difflib.get_opcodes() 同格式的 (op, i1, i2, j1, j2) 列表。"""
    n, m = len(a), len(b)
    if not n and not m:
        return []
    if not n:
        return [("insert", 0, 0, 0, m)]
    if not m:
        return [("delete", 0, n, 0, 0)]

    # 共同前後綴快速裁剪
    s, ea, eb = 0, n, m
    while s < ea and s < eb and a[s] == b[s]:
        s += 1
    while ea > s and eb > s and a[ea - 1] == b[eb - 1]:
        ea -= 1
        eb -= 1

    out = []
    if s:
        out.append(("equal", 0, s, 0, s))

    N, M = ea - s, eb - s
    if not N and M:
        out.append(("insert", s, s, s, eb))
    elif N and not M:
        out.append(("delete", s, ea, s, s))
    elif N and M:
        limit = min(N + M, max_d)
        off = limit
        v = [0] * (2 * limit + 1)
        trace = []
        found = -1
        for d in range(limit + 1):
            trace.append(v[off - d:off + d + 1])
            for k in range(-d, d + 1, 2):
                if k == -d or (k != d and v[k - 1 + off] < v[k + 1 + off]):
                    x = v[k + 1 + off]
                else:
                    x = v[k - 1 + off] + 1
                y = x - k
                while x < N and y < M and a[s + x] == b[s + y]:
                    x += 1
                    y += 1
                v[k + off] = x
                if x >= N and y >= M:
                    found = d
                    break
            if found != -1:
                break

        if found == -1:
            out.append(("replace", s, ea, s, eb))
        else:
            # 回溯為區段：(kind, i1, i2, j1, j2)
            rev = []
            x, y = N, M
            for d in range(found, 0, -1):
                snap = trace[d]
                k = x - y
                if k == -d or (k != d and snap[k - 1 + d] < snap[k + 1 + d]):
                    prev_k = k + 1
                else:
                    prev_k = k - 1
                prev_x = snap[prev_k + d]
                prev_y = prev_x - prev_k
                if prev_k == k + 1:
                    x_mid, y_mid = prev_x, prev_y + 1
                    if x > x_mid:
                        rev.append(("equal", s + x_mid, s + x, s + y_mid, s + y))
                    rev.append(("insert", s + prev_x, s + prev_x, s + prev_y, s + y_mid))
                else:
                    x_mid, y_mid = prev_x + 1, prev_y
                    if x > x_mid:
                        rev.append(("equal", s + x_mid, s + x, s + y_mid, s + y))
                    rev.append(("delete", s + prev_x, s + x_mid, s + prev_y, s + prev_y))
                x, y = prev_x, prev_y
            if x > 0 and y > 0:
                rev.append(("equal", s, s + x, s, s + y))
            # 合併相鄰的 delete / insert 為單一 delete / insert / replace
            i1 = i2 = j1 = j2 = None
            has_d = has_i = False

            def flush():
                nonlocal i1, i2, j1, j2, has_d, has_i
                if has_d or has_i:
                    op = "replace" if (has_d and has_i) else ("delete" if has_d else "insert")
                    out.append((op, i1, i2, j1, j2))
                    i1 = i2 = j1 = j2 = None
                    has_d = has_i = False

            for op, a1, a2, b1, b2 in reversed(rev):
                if op == "equal":
                    flush()
                    out.append((op, a1, a2, b1, b2))
                else:
                    if not (has_d or has_i):
                        i1, i2, j1, j2 = a1, a2, b1, b2
                    else:
                        i2, j2 = a2, b2
                    if op == "delete":
                        has_d = True
                    else:
                        has_i = True
            flush()

    if ea < n:
        out.append(("equal", ea, n, eb, m))
    return out


def _myers_matching_blocks(a, b, max_d=4000):
    """回傳與 SequenceMatcher.get_matching_blocks() 同格式的 [(i, j, n), ..., (len(a), len(b), 0)]。"""
    blocks = [(i1, j1, i2 - i1) for op, i1, i2, j1, j2 in _myers_opcodes(a, b, max_d) if op == "equal" and i2 > i1]
    blocks.append((len(a), len(b), 0))
    return blocks


def inline(pa, pb):
    """詞元級差異 → [[op, a片段, b片段]]。不拆斷數字與英文，並合併夾在改動間的碎裂相同字。"""
    ka, kb = pa["m"].replace(B, "＿＿"), pb["m"].replace(B, "＿＿")
    ta_k, ta_o = _tokenize_pair(pa["text"], ka)
    tb_k, tb_o = _tokenize_pair(pb["text"], kb)
    raw = []
    for op, i1, i2, j1, j2 in _myers_opcodes(ta_k, tb_k):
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
    """在同條的連續未對齊區間內做保序 DP，支援 1-1、1-k（拆段）、k-1（合段），k ≤ MAX_JOIN。
    當區間面積超過 MAX_DP_CELLS 時自動改用對角線帶狀 DP，避免硬切造成跨切點錯配。"""
    m, n = len(ia), len(ib)
    if not m or not n:
        return {}, {}, set(), set()

    def wdice(ga, wa, gb, wb):
        if wa <= 0 or wb <= 0:
            return 0.0
        if len(ga) > len(gb):
            ga, gb = gb, ga
        return 2.0 * sum(idf.get(x, 1.0) for x in ga if x in gb) / (wa + wb)

    sim_cache = {}

    def get_sim(p, q):
        key = (p, q)
        if key in sim_cache:
            return sim_cache[key]
        i, j = ia[p], ib[q]
        ai, bj = A[i], B_[j]
        if ai["key"] == bj["key"]:
            res = 2.5
        elif B in ai["m"] and fill_match(ai["m"], bj["m"]) is not None:
            res = 2.2
        # 只有填寫說明被刪掉（沒有空白標記）也要配對，否則標題的說明變動會變成刪除＋新增
        elif (ai["key"] and bj["key"] and (ai["key"] in bj["key"] or bj["key"] in ai["key"])
              and fill_match(ai["m"], bj["m"]) is not None):
            res = 2.1
        else:
            wa, wb = w_a[i], w_b[j]
            if 2.0 * min(wa, wb) < 0.42 * (wa + wb):
                res = -1.0
            else:
                s = wdice(grams_a[i], wa, grams_b[j], wb)
                res = s if s >= 0.42 else -1.0
        sim_cache[key] = res
        return res

    if m * n <= MAX_DP_CELLS:
        q_lo = [0] * (m + 1)
        q_hi = [n] * (m + 1)
    else:
        band = abs(m - n) + 40
        if m * (2 * band + 1) > 120000:
            band = max(abs(m - n) + 8, 60000 // max(m, 1))
        band = max(band, math.ceil(n / max(m, 1)) + 2)
        q_lo, q_hi = [], []
        for p in range(m + 1):
            center = p * n / m
            q_lo.append(max(0, math.floor(center - band)))
            q_hi.append(min(n, math.ceil(center + band)))
        q_lo[0] = 0
        q_hi[m] = n

    dp = [[-1.0] * (q_hi[p] - q_lo[p] + 1) for p in range(m + 1)]
    bt = [[None] * (q_hi[p] - q_lo[p] + 1) for p in range(m + 1)]
    dp[0][0] = 0.0

    for p in range(m + 1):
        lo_p, hi_p = q_lo[p], q_hi[p]
        dp_p, bt_p = dp[p], bt[p]
        for q in range(lo_p, hi_p + 1):
            cur = dp_p[q - lo_p]
            if cur < 0:
                continue
            if p < m:
                lo_n, hi_n = q_lo[p + 1], q_hi[p + 1]
                if lo_n <= q <= hi_n:
                    idx = q - lo_n
                    if cur > dp[p + 1][idx] or (bt[p + 1][idx] is None and cur == dp[p + 1][idx]):
                        dp[p + 1][idx] = cur
                        bt[p + 1][idx] = (p, q, "del")
            if q < hi_p:
                idx = q + 1 - lo_p
                if cur > dp_p[idx] or (bt_p[idx] is None and cur == dp_p[idx]):
                    dp_p[idx] = cur
                    bt_p[idx] = (p, q, "ins")
            if p < m and q < n:
                lo_n, hi_n = q_lo[p + 1], q_hi[p + 1]
                if lo_n <= q + 1 <= hi_n:
                    s11 = get_sim(p, q)
                    idx = q + 1 - lo_n
                    if s11 > 0 and cur + s11 > dp[p + 1][idx]:
                        dp[p + 1][idx] = cur + s11
                        bt[p + 1][idx] = (p, q, "1-1")
            # 1-k 拆段：A[i] 拆成 B[j]..B[j+k-1]
            if p < m and q + 1 < n:
                lo_n, hi_n = q_lo[p + 1], q_hi[p + 1]
                i = ia[p]
                akey = A[i]["key"]
                bkeys = []
                for k in range(1, min(MAX_JOIN, n - q) + 1):
                    bkeys.append(B_[ib[q + k - 1]]["key"])
                    if k == 1 or not (lo_n <= q + k <= hi_n):
                        continue
                    if any(get_sim(p, q + r) >= 2.0 for r in range(k)):
                        continue
                    la, lb = len(akey), sum(len(x) for x in bkeys)
                    if la < 12 or lb < 12 or 2 * min(la, lb) < 0.72 * (la + lb):
                        continue
                    ckey = "".join(bkeys)
                    exact = ckey == akey
                    if exact:
                        s1k = 2.35 + 0.02 * (k - 2)
                    else:
                        cg = _bigrams(ckey)
                        cw = sum(idf.get(x, 1.0) for x in cg)
                        sc = wdice(grams_a[i], w_a[i], cg, cw)
                        best_single = max((get_sim(p, q + r) for r in range(k)), default=0.0)
                        s1k = sc + 0.2 + 0.01 * (k - 2) if sc >= 0.78 and sc >= best_single + 0.12 else -1.0
                    idx = q + k - lo_n
                    if s1k > 0 and cur + s1k > dp[p + 1][idx]:
                        dp[p + 1][idx] = cur + s1k
                        bt[p + 1][idx] = (p, q, f"1-{k}-exact" if exact else f"1-{k}")
            # k-1 合段：A[i]..A[i+k-1] 合成 B[j]
            if p + 1 < m and q < n:
                j = ib[q]
                bkey = B_[j]["key"]
                akeys = []
                for k in range(1, min(MAX_JOIN, m - p) + 1):
                    akeys.append(A[ia[p + k - 1]]["key"])
                    if k == 1 or not (q_lo[p + k] <= q + 1 <= q_hi[p + k]):
                        continue
                    if any(get_sim(p + r, q) >= 2.0 for r in range(k)):
                        continue
                    la, lb = sum(len(x) for x in akeys), len(bkey)
                    if la < 12 or lb < 12 or 2 * min(la, lb) < 0.72 * (la + lb):
                        continue
                    ckey = "".join(akeys)
                    exact = ckey == bkey
                    if exact:
                        sk1 = 2.35 + 0.02 * (k - 2)
                    else:
                        cg = _bigrams(ckey)
                        cw = sum(idf.get(x, 1.0) for x in cg)
                        sc = wdice(cg, cw, grams_b[j], w_b[j])
                        best_single = max((get_sim(p + r, q) for r in range(k)), default=0.0)
                        sk1 = sc + 0.2 + 0.01 * (k - 2) if sc >= 0.78 and sc >= best_single + 0.12 else -1.0
                    idx = q + 1 - q_lo[p + k]
                    if sk1 > 0 and cur + sk1 > dp[p + k][idx]:
                        dp[p + k][idx] = cur + sk1
                        bt[p + k][idx] = (p, q, f"{k}-1-exact" if exact else f"{k}-1")

    pair, joins, used_a_extra, used_b_extra = {}, {}, set(), set()
    p, q = m, n
    while p > 0 or q > 0:
        pp, qq, op = bt[p][q - q_lo[p]]
        if op == "1-1":
            pair[ib[qq]] = ia[pp]
        elif op in ("del", "ins"):
            pass
        elif op.startswith("1-"):
            k = int(op[2:].split("-", 1)[0])
            ai = [ia[pp]]
            bj = [ib[qq + r] for r in range(k)]
            pair[bj[0]] = ai[0]
            joins[bj[0]] = (ai, bj)
            used_b_extra.update(bj[1:])
        else:
            k = int(op.split("-", 1)[0])
            ai = [ia[pp + r] for r in range(k)]
            bj = [ib[qq]]
            pair[bj[0]] = ai[0]
            joins[bj[0]] = (ai, bj)
            used_a_extra.update(ai[1:])
        p, q = pp, qq
    return pair, joins, used_a_extra, used_b_extra


def _align_detail(A, B_):
    """階層式對齊：先條對齊 → 條內保序 DP（含填空、拆段、合段）→ 條內亂序與跨條移動。
    → (pair {b索引: a索引}, sec_pair {b條名: a條名}, joins {b首索引: (a索引串, b索引串)})"""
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
        prev_p = prev_q = 0
        for p, q, n in _myers_matching_blocks(ka, kb):
            gp, gq = ia[prev_p:p], ib[prev_q:q]
            if gp and gq:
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
            if (B_[j]["key"] and (am.replace(B, "") in B_[j]["key"] or B_[j]["key"] in am.replace(B, ""))
                    and fill_match(am, B_[j]["m"]) is not None):
                cand.append((2.1, near, i, j))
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


def _joined(P, idx):
    """把一起對應的段落（拆段／合段）接起來；idx 可為單一索引或索引串。"""
    if idx is None:
        return None
    if isinstance(idx, int):
        idx = [idx]
    parts = [P[i] for i in idx]
    if not parts:
        return None
    if len(parts) == 1:
        return parts[0]
    p = parts[0]
    return {"sec": p["sec"], "label": "＋".join(x["label"] for x in parts if x["label"]),
            **{k: "".join(x[k] for x in parts) for k in ("text", "m", "key")}}


def _compare_detail(A, B_):
    """A 為基準、B_ 為合約 → (差異列, {b條名: a條名})。"""
    pair, sec_pair, joins = _align_detail(A, B_)
    b_of_a = {i: j for j, i in pair.items()}
    deleted_after, last = {}, -1
    joined_a = {i for ai, _ in joins.values() for i in ai[1:]}
    joined_b = {j for _, bj in joins.values() for j in bj[1:]}
    for i in range(len(A)):
        if i in joined_a:
            continue
        if i in b_of_a:
            last = b_of_a[i]
        else:
            deleted_after.setdefault(last, []).append(i)

    def row(status, i=None, j=None, notes=(), diff=None, ai=None, bj=None):
        ai = list(ai) if ai is not None else ([i] if i is not None else [])
        bj = list(bj) if bj is not None else ([j] if j is not None else [])
        a, b = _joined(A, ai), _joined(B_, bj)
        p = b or a
        return {"status": status, "i": ai[0] if ai else None, "j": bj[0] if bj else None,
                "i2": ai[1] if len(ai) > 1 else None, "j2": bj[1] if len(bj) > 1 else None,
                "ai": ai, "bj": bj, "sec": p["sec"], "notes": list(notes), "diff": diff,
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
            ai_idx, bj_idx = joins.get(j, ([pair[j]], [j]))
            a, b = _joined(A, ai_idx), _joined(B_, bj_idx)
            f = fill_match(a["m"], b["m"])
            notes = checks(a["m"], b["m"])
            if a["key"] == b["key"]:
                status = "填空" if notes else "相同"
            elif f is not None:
                status = "修改" if any(CLAUSE_RE.search(x) for x in f[0]) else "填空"
                if status == "修改":
                    notes.append("填空處多了條文")
                notes += [f"填入：{x}" for x in f[0]] + [f"刪去說明：{x}" for x in f[1]]
                notes += list(dict.fromkeys(n for jj in bj_idx for n in repeats(jj)))
            else:
                status = "修改"
                notes += list(dict.fromkeys(n for jj in bj_idx for n in repeats(jj)))
            ta, tb = _title(a["sec"]), _title(b["sec"])
            if (ta != tb and sec_pair.get(b["sec"]) != a["sec"]
                    and difflib.SequenceMatcher(None, ta, tb).ratio() < 0.5 and len(a["key"]) >= 10):
                notes.append(f"移動：原在「{a['sec']}」")
                status = "移動" if status == "相同" else status
            if len(bj_idx) > 1:
                notes.insert(0, f"拆段：範本一段，合約分成{'兩' if len(bj_idx) == 2 else len(bj_idx)}段")
            elif len(ai_idx) > 1:
                notes.insert(0, f"合段：範本{'兩' if len(ai_idx) == 2 else len(ai_idx)}段，合約併成一段")
            rows.append(row(status, notes=notes, diff=inline(a, b) if status in ("修改", "填空") else None,
                             ai=ai_idx, bj=bj_idx))
        rows += [row("刪除", i) for i in deleted_after.get(j, [])]
    return rows, sec_pair


def compare(A, B_):
    """A 為基準、B_ 為合約 → 依合約順序排列的差異列。"""
    return _compare_detail(A, B_)[0]


def similarity(A, B_):
    a, b = {p["key"] for p in A}, {p["key"] for p in B_}
    return len(a & b) / (len(a | b) or 1)


def sections(A, B_, sec_pair=None):
    """逐條對照：依條名與用字把兩邊的條配對。給結構或用語與範本差很多的合約用。
    → [{a, b, pa, pb}]，依合約順序；a 或 b 為 None 表示另一邊找不到對應的條。"""
    ga, gb = _group_secs(A), _group_secs(B_)
    pair = _align_sections(ga, gb) if sec_pair is None else sec_pair
    used = set(pair.values())
    keys_a, keys_b = {p["key"] for p in A}, {p["key"] for p in B_}
    show = lambda P, other: [[p["label"], p["text"], p["key"] in other] for p in P]
    out = [{"a": i, "b": None, "pa": show(ga[i], keys_b), "pb": []} for i in ga if i not in used]
    return out + [{"a": pair.get(j), "b": j, "pa": show(ga[pair[j]], keys_b) if j in pair else [],
                   "pb": show(gb[j], keys_a)} for j in gb]


def _art_label(sec):
    """條名開頭的條號 → (顯示字樣, (主號, 之號))；沒有條號或為附件時回傳 (None, None)。"""
    if ATTACH_RE.match(sec):
        return None, None
    m = re.match(rf"^第\s*({ARTICLE})\s*條(?:之\s*({ARTICLE}))?", sec)
    if m:
        def num(x):
            x = WS_RE.sub("", norm(x))
            try:
                return int(x)
            except ValueError:
                try:
                    return _cn(x)
                except (ValueError, IndexError):
                    return x
        return m.group(0).strip(), (num(m.group(1)), num(m.group(2)) if m.group(2) else None)
    m = re.match(rf"^([{NUM}]+)[、.]", sec)
    if m:
        try:
            return m.group(1) + "、", (_cn(WS_RE.sub("", norm(m.group(1)))), None)
        except (ValueError, IndexError):
            return m.group(1) + "、", (m.group(1), None)
    m = re.match(r"^(\d+)\.(?=\s|$)", sec)
    if m:
        return m.group(1), (int(m.group(1)), None)
    m = re.match(r"^(\d+(?:\.\d+)+)\.?(?=\s|$)", sec)
    if m:
        label = m.group(1)
        return label, (int(label.split(".")[0]), ".".join(label.split(".")[1:]))
    return None, None


def structure(A, B_, sec_pair=None):
    """條層結構變更：整條順序、條號變更、疑似失效的「本契約第 X 條」引用。"""
    ga, gb = _group_secs(A), _group_secs(B_)
    pair = _align_sections(ga, gb) if sec_pair is None else sec_pair
    a_pos = {s: i for i, s in enumerate(ga)}
    b_pos = {s: i for i, s in enumerate(gb)}
    paired = [(b, a) for b, a in pair.items() if a in a_pos and b in b_pos]
    a_rank = {a: i for i, (_, a) in enumerate(sorted(paired, key=lambda x: a_pos[x[1]]))}
    b_rank = {b: i for i, (b, _) in enumerate(sorted(paired, key=lambda x: b_pos[x[0]]))}
    moved = [{"from": a, "to": b, "from_pos": a_rank[a], "to_pos": b_rank[b]}
             for b, a in sorted(paired, key=lambda x: b_pos[x[0]]) if a_rank[a] != b_rank[b]]
    renumbered = []
    for b, a in pair.items():
        la, na = _art_label(a)
        lb, nb = _art_label(b)
        if la and lb and na != nb:
            renumbered.append({"from": a, "to": b, "from_no": la, "to_no": lb})
    art_nums_b = {_art_label(s)[1] for s in gb if _art_label(s)[1] is not None}
    main_nums_b = {k[0] for k in art_nums_b}

    def _parse_ref_num(raw):
        raw = WS_RE.sub("", norm(raw))
        try:
            return int(raw)
        except ValueError:
            return _cn(raw)

    broken, seen = [], set()
    for p in B_:
        for m in REF_RE.finditer(p["text"]):
            g1 = WS_RE.sub("", norm(m.group(1)))
            if "." in g1:
                parts = g1.split(".")
                try:
                    key = (int(parts[0]), ".".join(parts[1:]))
                except ValueError:
                    continue
            else:
                try:
                    main = _parse_ref_num(g1)
                    sub = _parse_ref_num(m.group(2)) if m.group(2) else None
                except (ValueError, IndexError):
                    continue
                key = (main, sub)
            exists = (key in art_nums_b or key[0] in main_nums_b) if key[1] is None else (key in art_nums_b)
            if not exists and (p["sec"], m.group(0)) not in seen:
                seen.add((p["sec"], m.group(0)))
                broken.append({"sec": p["sec"], "label": p["label"], "ref": m.group(0)})
    return {"moved": moved, "renumbered": renumbered, "broken_refs": broken}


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
        tags = set()
        for i in r.get("ai", ()):
            tags |= ta[i]
        for j in r.get("bj", ()):
            tags |= tb[j]
        for i in tags:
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
            d = d * 10 + "零一二三四五六七八九".index(c)
    return total + sec + d


_CN_DIGIT_MAP = {**{c: i for i, c in enumerate("零一二三四五六七八九")}, "〇": 0,
                 "壹": 1, "貳": 2, "參": 3, "肆": 4, "伍": 5, "陸": 6, "柒": 7, "捌": 8, "玖": 9, "兩": 2}


def _money_value(token):
    """解析「10萬5千」「壹佰萬」「1,000」「1.5萬」等混寫金額 → float。"""
    s = token.replace(",", "").strip().translate(CN_NORM)
    if not s:
        return None
    total = sec = num = 0.0
    buf = ""

    def flush():
        nonlocal num, buf
        if buf:
            try:
                num = float(buf)
            except ValueError:
                return False
            buf = ""
        return True

    for c in s:
        if c.isdigit() or c == ".":
            buf += c
        elif c in _CN_DIGIT_MAP:
            if not flush():
                return None
            num = num * 10 + _CN_DIGIT_MAP[c] if num else _CN_DIGIT_MAP[c]
        elif c in "十百千":
            if not flush():
                return None
            sec += (num or 1) * {"十": 10, "百": 100, "千": 1000}[c]
            num = 0
        elif c in "萬億":
            if not flush():
                return None
            val = sec + num
            if c == "萬":
                total += (val or 1) * 10 ** 4
            else:
                total = (total + val) * 10 ** 8
            sec = num = 0
        else:
            return None
    if buf and not flush():
        return None
    return total + sec + num


def _num_str(v):
    """金額轉字串：整數不寫成 1e+10，避免後續 AMOUNT_RE 把 e+10 當成 10 元。"""
    if v == int(v):
        return str(int(v))
    return f"{v:.10f}".rstrip("0").rstrip(".")


def _amount_text(v):
    """給人看的金額／數字：整數加千分位，不用科學記號。"""
    s = _num_str(v)
    if "." in s:
        whole, frac = s.split(".", 1)
        return f"{int(whole):,}.{frac}"
    return f"{int(s):,}"


def _arabic(s):
    """國字的比率、期間、金額改成阿拉伯數字；萬分之換成 ‰，混寫金額（10萬5千元）也解析。"""
    def pct(m):
        whole, _, frac = m[2].partition("點")
        n = m[2] if "." in m[2] else str(_cn(whole)) + ("." + "".join(str(_cn(c)) for c in frac) if frac else "")
        return f"{_num_str(float(n) / 10)}‰" if m[1] == "萬" else n + "%‰"[m[1] == "千"]

    s = PCT_CN_RE.sub(pct, COMMA_RE.sub("", s))
    s = NUM_CN_RE.sub(lambda m: str(_cn(m[1])), s)
    s = re.sub(r"(\d+(?:\.\d+)?)\s*個半月", lambda m: f"{float(m[1]) + 0.5}個月", s)
    s = re.sub(r"(\d+(?:\.\d+)?)\s*(年|個月|月|週|周|季|日|天|小時)半",
               lambda m: f"{float(m[1]) + 0.5}{m[2]}", s)
    s = re.sub(r"半\s*(?:個)?\s*(小時|工作天|日曆天|週|周|季|日|天|月|年)",
               lambda m: "0.5" + ("個月" if m[1] == "月" else m[1]), s)
    def money(m):
        v = _money_value(m[1])
        return _num_str(v) if v is not None else m[0]

    return MONEY_TOKEN_RE.sub(money, s)


def _strip_dates(s):
    return DATE_RE.sub(" ", s)


def _amount_item(num, qual, u):
    val = float(num)
    if u == "‰":
        return (val, "‰", u, "ratio", val / 10.0)
    if u == "%":
        return (val, "%", u, "ratio", val)
    if u == "倍":
        return (val, "倍", u, "mult", val)
    if u == "次":
        return (val, "次", u, "count", val)
    if u == "小時":
        return (val, "小時", u, "time", val / 24.0)
    if u in ("日", "天"):
        if "工作" in qual:
            return (val, "工作" + u, u, "time", val * 1.4)
        return (val, ("日曆" if "日曆" in qual else "") + u, u, "time", val)
    if u in ("週", "周"):
        return (val, u, "日", "time", val * 7.0)
    if u == "季":
        return (val, "季", "月", "time", val * 365.0 / 4)
    if u == "月":
        return (val, "月", u, "time", val * 365.0 / 12)
    if u == "年":
        return (val, "年", u, "time", val * 365.0)
    if u == "元":
        return (val, "元", u, "money", val)
    return None


def _amounts(s):
    """→ [(原始數值, 顯示單位, 基本單位, 維度, 正規化數值)]；支援 ‰↔%、工作天↔日曆天、日↔月↔年換算。"""
    s = _strip_dates(_arabic(s))
    out = []
    for num, qual, u in AMOUNT_RE.findall(s):
        item = _amount_item(num, qual, u)
        if item is not None:
            out.append(item)
    return out


def _amounts_with_spans(s):
    """與 _amounts 相同，但保留在正規化後字串中的起訖位置，供單邊條款判斷是否為上限。"""
    normed = _strip_dates(_arabic(s))
    out = []
    for m in AMOUNT_RE.finditer(normed):
        item = _amount_item(m.group(1), m.group(2), m.group(3))
        if item is not None:
            out.append((item, m.start(), m.end()))
    return normed, out


def _same_amount(x, y):
    """一邊用月、年，另一邊用日數時，大小月的差距不算變動（1 個月與 30 日、1 年與 365 日）。"""
    tol = 0.02 * max(x[4], y[4]) if x[3] == "time" and (x[2] in "月年") != (y[2] in "月年") else 1e-9
    return abs(x[4] - y[4]) <= tol


def _changed_amount_pairs(a, b):
    """從實際改動片段抽出成對的數字變化，避免同段多出無關數字時整段放棄比對。"""
    ta = [m[0] for m in TOKEN_RE.finditer(_strip_dates(_arabic(a)))]
    tb = [m[0] for m in TOKEN_RE.finditer(_strip_dates(_arabic(b)))]
    pairs = []
    for op, i1, i2, j1, j2 in _myers_opcodes(ta, tb):
        if op == "replace":
            # 向外擴展詞元以保留緊鄰數字的複合單位（例如 15 個工作天）
            sa = "".join(ta[max(0, i1 - 1):min(len(ta), i2 + 4)])
            sb = "".join(tb[max(0, j1 - 1):min(len(tb), j2 + 4)])
            pairs.append((_amounts(sa), _amounts(sb)))
    return pairs


def _unit_match(n, units):
    return n[2][-1] in units or n[1][-1] in units


def _is_cap_context(text, start, end):
    """這個數字本身是上限（「上限為 X」「以 X 為上限／為限」）才算；同句的罰率與「無上限」不算。"""
    return bool(CAP_LEFT_RE.search(text[:start]) or CAP_RIGHT_RE.match(text[end:]))


def _numeric_judge(a, b, rules):
    """數字規則：兩邊都有時逐項比較；只有一邊時（新增／刪除條款）僅標純負擔類數值，避開上限與無基準期限。"""
    out = []
    if not a and not b:
        return out

    def emit_num(xs, ys, units, effect, tip):
        if [n[3] for n in xs] != [n[3] for n in ys]:
            return False
        for x, y in zip(xs, ys):
            if (_unit_match(x, units) or _unit_match(y, units)) and not _same_amount(x, y):
                up = y[4] > x[4]
                out.append([effect if up else OPPOSITE[effect],
                            f"{_amount_text(x[0])}{x[1]} → {_amount_text(y[0])}{y[1]}：{tip if up else '與「' + tip + '」相反'}"])
        return True

    def pick(ns, units):
        return [n for n in ns if _unit_match(n, units)]

    if not a or not b:
        present = b or a
        normed, span_nums = _amounts_with_spans(present)
        for units, pat, effect, tip in rules[1]:
            if effect != "不利" or not pat.search(present):
                continue
            # 付款／驗收等機關期限沒有基準線，單邊新增或刪除無法判快慢；只判罰扣／保證金／保固負擔
            if not (set(units) & set("‰%倍元") or "保固" in pat.pattern):
                continue
            for n, start, end in span_nums:
                if not _unit_match(n, units) or _is_cap_context(normed, start, end):
                    continue
                if b:
                    out.append([effect, f"新增「{_amount_text(n[0])}{n[1]}」：{tip}"])
                else:
                    out.append([OPPOSITE[effect], f"刪除「{_amount_text(n[0])}{n[1]}」：與「{tip}」相反"])
        return out

    amt_a = amt_b = span_pairs = None
    for units, pat, effect, tip in rules[1]:
        if pat.search(a) and pat.search(b):
            if amt_a is None:
                amt_a, amt_b = _amounts(a), _amounts(b)
            if emit_num(pick(amt_a, units), pick(amt_b, units), units, effect, tip):
                continue
            # 單位換了（1個月 → 60日）：改比同一類的全部數字
            dims = {n[3] for n in pick(amt_a + amt_b, units)}
            if not dims:
                continue
            if emit_num([n for n in amt_a if n[3] in dims], [n for n in amt_b if n[3] in dims], units, effect, tip):
                continue
            if span_pairs is None:
                span_pairs = _changed_amount_pairs(a, b)
            for sx, sy in span_pairs:
                emit_num([n for n in sx if n[3] in dims], [n for n in sy if n[3] in dims], units, effect, tip)
    return out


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
    out += _numeric_judge(a, b, rules)
    return out


def _note_defaults(tpl):
    """填寫說明裡的預設值（未載明者…）→ [(預設金額, 說明前方的本文空格數)]，每個說明取最後一個數字。"""
    out = []
    for m in NOTE_RE.finditer(tpl):
        note = m.group(0)
        if "未載明" not in note and "未填" not in note:
            continue
        # 「為履約期限最後一日」不是數字預設值
        amts = _amounts(re.sub(r"最後\s*[一1]\s*日", " ", note))
        if amts:
            before = NOTE_RE.sub("", tpl[:m.start()]).count(B)
            out.append((amts[-1], before))
    return out


def _fill_units(tpl):
    """每個空白後面緊接的單位（‰、日、工作天、元…），用來把填入值組成可判讀的數字。"""
    segs = tpl.replace("■", "□").split(B)
    units = []
    for i in range(len(segs) - 1):
        m = re.match(r"\s*(個?(?:工作|日曆)?(?:‰|%|倍|次|小時|週|周|季|日|天|月|年|元))", segs[i + 1])
        units.append(m.group(1) if m else "")
    return units


def _date_blanks(tpl):
    """年／月／日欄位不要拿預設值當期限比較。"""
    segs = tpl.split(B)
    out = set()
    for i in range(len(segs) - 1):
        if segs[i + 1].lstrip().startswith("年"):
            nxt = segs[i + 2].lstrip() if i + 2 < len(segs) else ""
            if nxt.startswith("月"):
                out.update((i, i + 1))
                if i + 3 < len(segs) and segs[i + 3].lstrip().startswith("日"):
                    out.add(i + 2)
    return out


def judge_fills(tpl, con, disputes=None):
    """填空值對照填寫說明裡的預設值（例如 5‰ vs 未載明者 1‰）。"""
    rules = disputes or _get_disputes()
    defaults = _note_defaults(tpl)
    if not defaults:
        return []
    tpl_clean = NOTE_RE.sub("", tpl)
    con_clean = NOTE_RE.sub("", con)
    fills = _fill(tpl_clean, con_clean)
    if not fills:
        return []
    units = _fill_units(tpl_clean)
    dates = _date_blanks(tpl_clean)
    if len(fills) != len(units):
        return []
    fill_amts = {}
    for i, fill in enumerate(fills):
        if not fill or i in dates:
            continue
        amt = _amounts(fill + units[i])
        if len(amt) == 1:
            fill_amts[i] = amt[0]
    assigned = {}
    for d, before in defaults:
        # 每個預設值至多配對一個空格，優先綁定說明前面最近且同維度的空格
        cand = next((i for i in range(min(before, len(fills)) - 1, -1, -1)
                     if i in fill_amts and i not in assigned and fill_amts[i][3] == d[3]), None)
        if cand is None and before == 0:
            cand = next((i for i in range(len(fills))
                         if i in fill_amts and i not in assigned and fill_amts[i][3] == d[3]), None)
        if cand is not None:
            assigned[cand] = d
    if not assigned:
        return []
    segs = tpl_clean.replace("■", "□").split(B)
    parts = [segs[0]]
    for i, f in enumerate(fills):
        tail = segs[i + 1]
        if i in assigned:
            d = assigned[i]
            parts.append(f"{_amount_text(d[0])}{d[1]}")
            if units[i]:
                tail = re.sub(r"^\s*" + re.escape(units[i]), "", tail, count=1)
        else:
            parts.append(f)
        parts.append(tail)
    a_syn = "".join(parts)
    b_syn = con_clean.replace(B, "")
    out = []
    for x in _numeric_judge(a_syn, b_syn, rules):
        if x not in out:
            out.append(x)
    return out


def load_cases(text):
    """判決提醒（格式見 cases.txt）→ [{reason, win, tip, refs: [[簡稱, 裁判書 ID]], checks: [[前|中, 事項]], pat}]。"""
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
        reason = m[2].strip()
        out.append({"reason": reason.removeprefix("勝:").strip(), "win": reason.startswith("勝:"), "tip": m[3].strip(), "refs": refs, "checks": checks,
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


def from_source(names, source):
    """範本檔名是「來源_類別_版次」，工程會的沒有來源。沒指定來源就全部回傳。"""
    return [n for n in names if not source or source == (n.split("_")[0] if n.count("_") > 1 else "工程會")]


def best_template(con, templates):
    """templates: {檔名: 段落}。→ (檔名, 綜合分數, 段落完全相同比例, TF-IDF 相似度)；
    用 TF-IDF + 段落重疊挑選，跟哪份都不像時用勞務採購最新版。"""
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
    # 合約首頁常寫明所用範本版次（例如「(112.11.24修正)」）；相鄰版本內容差異很小，
    # 相似度可能挑到前一版，這時以文件自己寫的版次為準。
    labelled = False
    for p in con[:12]:
        # PDF 抽出時版次可能和下一行黏在一起，所以只要求出現在段落開頭，不要求整段只有版次
        m = re.match(r"[（(]\s*(\d{2,3})\s*[./]\s*(\d{1,2})\s*[./]\s*(\d{1,2})\s*(?:修正|增修|版本?)\s*[）)]", p["text"].strip())
        if m:
            ver = "%s%02d%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
            picked = [n for n in templates if n.rsplit("_", 1)[-1].split(".")[0] == ver]
            if best_exact >= 0.05 or best_cos >= 0.35:  # 內容已看得出類別時，版次只用來挑同類別的版本
                picked = [n for n in picked if n.rsplit("_", 1)[0] == name.rsplit("_", 1)[0]]
            if len(picked) == 1:
                name = picked[0]
                best_cos, best_exact = _cos(vecs[name], vcon), similarity(templates[name], con)
                labelled = True
            break
    if not labelled and best_exact < 0.05 and best_cos < 0.35:
        name = max((n for n in templates if n.startswith("勞務採購_")), default=name)
        best_cos, best_exact = _cos(vecs[name], vcon), similarity(templates[name], con)
        return name, best_exact, best_exact, best_cos
    return name, max(best_exact, best_cos), best_exact, best_cos


KEY_TERM_RULES = [
    ("履約期限", re.compile(r"履約期限|工作期限|完工期限|契約期間|交付期限|決標日|簽約日"), re.compile(r"期限|期間"), set("日天時週周季月年")),
    ("付款期限", re.compile(r"付款|請款單據|給付.{0,8}價金|撥付"), re.compile(r"給付條件|付款|價金"), set("日天時週周月")),
    ("驗收與複驗", re.compile(r"驗收|初驗|複驗|限期改善|改正期限"), re.compile(r"驗收|審查"), set("日天時次")),
    ("逾期違約金", re.compile(r"逾期違約金|按日計罰|懲罰性違約金|遲延.{0,6}違約金"), re.compile(r"遲延|逾期|罰"), set("‰%元倍")),
    ("違約金上限", re.compile(r"違約金.{0,16}上限|上限.{0,16}違約金|以契約價金總額.{0,12}為上限"), re.compile(r"遲延|逾期|罰"), set("%‰元")),
    ("保證金", re.compile(r"履約保證金|保固保證金|押標金|預付款還款保證"), re.compile(r"保證金"), set("%‰元日天時")),
    ("保固期間", re.compile(r"保固期|保固年限|免費保固"), re.compile(r"保固"), set("年月日天時")),
    ("責任上限與保密", re.compile(r"損害賠償.{0,16}上限|賠償責任.{0,12}以.{0,12}為限|總額為上限|保密.{0,12}(?:年|月|日|天)|終止後.{0,12}保密"), re.compile(r"責任|賠償|保密"), set("%倍年月日天元")),
]

EXT_DOC_RULES = [
    ("需求說明書／規格書", re.compile(r"需求說明書|需求規範書|工作說明書|服務說明書|規格書|規格表|技術規範|補充規範|採購規範|功能規格")),
    ("服務建議書／工作計畫書", re.compile(r"服務建議書|企劃書|工作計畫書|專案管理計畫書|執行計畫書|服務計畫書")),
    ("招標／投標文件", re.compile(r"招標須知|投標須知|補充投標須知|招標文件|評選須知|決標紀錄")),
    ("契約附件／附表／附錄", re.compile(r"詳如?附件|依附件|本契約附件|契約附件|各附件|附件[一二三四五六七八九十\d]|附表[一二三四五六七八九十\d]*|附錄[一二三四五六七八九十\d]*")),
    ("機關規範／作業要點", re.compile(r"施工規範|作業要點|品質管理作業要點|資[訊通]安全.{0,8}(?:規範|規定|要點|管理)|管理要點|作業規範")),
]


def _is_pdf_note(s):
    return bool(s) and s.startswith("【PDF讀取提醒】")


def unfilled_fields(b, rows):
    """盤點合約中仍留白或整組未勾選的欄位（即使與範本相同也會抓出），並於對應 row 標記 unfilled。"""
    by_row = {}
    clean_m = {}
    for idx, r in enumerate(rows):
        pb = _joined(b, r["bj"])
        if not pb or _is_pdf_note(r["b"]):
            continue
        cm = NOTE_RE.sub("", pb["m"])
        clean_m[idx] = cm
        kinds = []
        if B in cm:
            kinds.append("尚有空白欄位")
        if cm.count("□") >= 2 and "■" not in cm:
            kinds.append("多選項目均未勾選")
        if kinds:
            r["unfilled"] = list(kinds)
            by_row[idx] = {"row": idx, "sec": r["sec"], "lb": r["lb"], "kinds": list(kinds), "text": r["b"][:90]}

    # 相鄰段落組成的勾選群組（例如連續多項 □(1)... □(2)... 均未勾選）
    i = 0
    while i < len(rows):
        if i not in clean_m or not clean_m[i].startswith(("□", "■")):
            i += 1
            continue
        sec = rows[i]["sec"]
        grp = []
        j = i
        while j < len(rows):
            if rows[j]["sec"] != sec:
                break
            if j not in clean_m:
                if not rows[j]["bj"]:  # 範本刪除列不中斷合約相鄰勾選群組
                    j += 1
                    continue
                break
            if not clean_m[j].startswith(("□", "■")):
                break
            grp.append(j)
            j += 1
        if len(grp) >= 2 and not any("■" in clean_m[k] for k in grp):
            reason = f"連續 {len(grp)} 個勾選項目均未勾選"
            for k in grp:
                rows[k].setdefault("unfilled", [])
                if reason not in rows[k]["unfilled"]:
                    rows[k]["unfilled"].append(reason)
            first = grp[0]
            if first in by_row:
                if reason not in by_row[first]["kinds"]:
                    by_row[first]["kinds"].append(reason)
                by_row[first]["rows"] = grp
            else:
                by_row[first] = {"row": first, "sec": sec, "lb": rows[first]["lb"],
                                 "kinds": [reason], "text": rows[first]["b"][:90], "rows": grp}
        i = j
    return [by_row[k] for k in sorted(by_row)]


def _fmt_term_amounts(m, units, fallback_note=False):
    if not m:
        return []
    clean = NOTE_RE.sub("", m)
    amts = [n for n in _amounts(clean) if _unit_match(n, units)]
    vals = []
    if fallback_note and B in clean:
        for d, _ in _note_defaults(m):
            if _unit_match(d, units):
                s = f"預設 {_amount_text(d[0])}{d[1]}"
                if s not in vals:
                    vals.append(s)
    for n in amts:
        s = f"{_amount_text(n[0])}{n[1]}"
        if s not in vals:
            vals.append(s)
    return vals


def _has_unit_blank(m, units):
    if not m:
        return False
    clean = NOTE_RE.sub("", m)
    if B not in clean:
        return False
    return any(u and u[-1] in units for u in _fill_units(clean))


def key_numbers(a, b, rows):
    """抽出關鍵商業數字與期限（範本 vs 合約對照），每類依風險優先度保留精簡清單。"""
    buckets = collections.defaultdict(list)
    for idx, r in enumerate(rows):
        if _is_pdf_note(r["a"]) or _is_pdf_note(r["b"]):
            continue
        pa, pb = _joined(a, r["ai"]), _joined(b, r["bj"])
        ma, mb = (pa["m"] if pa else ""), (pb["m"] if pb else "")
        probe = (mb or ma).replace(B, "")
        if not probe:
            continue
        for cat, pat, sec_re, units in KEY_TERM_RULES:
            if not pat.search(probe):
                continue
            a_vals = _fmt_term_amounts(ma, units, fallback_note=True)
            b_vals = _fmt_term_amounts(mb, units, fallback_note=False)
            b_blank = _has_unit_blank(mb, units)
            # 避免純上限條文重複出現在「逾期違約金」
            if cat == "逾期違約金" and ("上限" in probe or "為限" in probe):
                has_rate = any(v.endswith(("‰", "元", "倍")) for v in a_vals + b_vals)
                if not has_rate:
                    continue
            if not a_vals and not b_vals and not b_blank:
                continue
            jd = r.get("judge", [])
            sec_boost = 40 if sec_re.search(r["sec"]) else 0
            prio = sec_boost + (100 if any(x[0] == "不利" for x in jd) else 0) + (50 if b_blank else 0) + (30 if a_vals != b_vals else 0) + (10 if jd else 0)
            buckets[cat].append((prio, idx, {
                "cat": cat, "row": idx, "sec": r["sec"], "lb": r["lb"] or r["la"],
                "a_vals": a_vals, "b_vals": b_vals, "blank": b_blank,
                "status": r["status"], "judge": jd, "snippet": (r["b"] or r["a"])[:90],
            }))
    out = []
    for cat, _, _, _ in KEY_TERM_RULES:
        picked = sorted(buckets.get(cat, []), key=lambda x: (-x[0], x[1]))[:6]
        picked.sort(key=lambda x: x[1])
        out.extend(item for _, _, item in picked)
    return out


def external_refs(b, rows):
    """盤點主契約指向附件、需求說明書、服務建議書等外部文件的條文位置。"""
    hits = {doc: [] for doc, _ in EXT_DOC_RULES}
    for idx, r in enumerate(rows):
        pb = _joined(b, r["bj"])
        if not pb or _is_pdf_note(r["b"]):
            continue
        m = pb["m"].replace(B, "")
        for doc, pat in EXT_DOC_RULES:
            if pat.search(m):
                hits[doc].append(idx)
    out = [{"doc": doc, "count": len(idxs), "rows": idxs} for doc, idxs in hits.items() if idxs]
    out.sort(key=lambda x: -x["count"])
    return out


def _template_preamble(A):
    """範本前面的「契約範本使用說明及注意事項」索引；合約通常不會納入。"""
    start = next((i for i, p in enumerate(A) if p["text"].strip() == "契約範本使用說明及注意事項"), None)
    if start is None:
        return set()
    end = next((i for i in range(start + 1, len(A)) if A[i]["text"].lstrip().startswith("立契約人")), start + 1)
    return set(range(start, end))


def _attachments(A):
    """附錄、附表的段落 → {段落序: 第幾份}, [各份名稱]。只有一行的（多半是內文剛好以「附表」開頭）併入前一份。"""
    runs = []
    for i, p in enumerate(A):
        if p["sec"].lstrip().startswith(("附表", "附錄")):
            if runs and runs[-1][-1] == i - 1 and A[i - 1]["sec"] == p["sec"]:
                runs[-1].append(i)
            else:
                runs.append([i])
    group, names, last = {}, [], None
    for run in runs:
        if not (len(run) == 1 and last == run[0] - 1):
            names.append(A[run[0]]["sec"].strip())
        group.update(dict.fromkeys(run, len(names) - 1))
        last = run[-1]
    return group, names


def report(a, b, cases=None, agency=None, disputes=None):
    cases_list = _get_cases() if cases is None else cases
    agency_list = _get_agency() if agency is None else agency
    rows, sec_pair = _compare_detail(a, b)
    matched = sum(1.0 if r["status"] in ("相同", "填空", "移動") else 0.5 if r["status"] == "修改" else 0.0 for r in rows)
    score = matched / (max(len(a), len(b)) or 1)
    # 範本自帶的使用說明與附錄、附表，合約整份沒有納入時不逐段列出，免得淹沒真正的條文變動；
    # 只要合約留有該附錄的任何一段，被刪掉的就照常列出
    preamble = _template_preamble(a)
    group, names = _attachments(a)
    used = {group.get(i) for r in rows if r["status"] != "刪除" for i in r["ai"]}
    hidden, hidden_secs = 0, []
    shown = []
    for r in rows:
        only_pre = bool(r.get("ai")) and all(i in preamble for i in r["ai"])
        only_attach = bool(r["ai"]) and all(i in group and group[i] not in used for i in r["ai"])
        if r["status"] == "刪除" and (only_pre or only_attach):
            hidden += 1
            label = "範本使用說明" if only_pre else names[group[r["ai"][0]]]
            if label not in hidden_secs:
                hidden_secs.append(label)
        else:
            shown.append(r)
    rows = shown
    for r in rows:
        pa, pb = _joined(a, r["ai"]), _joined(b, r["bj"])
        if pb:  # 判決提醒看合約現有的條文，與範本相同也要標
            m = pb["m"].replace(B, "")
            r["cases"] = [i for i, c in enumerate(cases_list) if c["pat"].search(m)]
            r["agency"] = [i for i, c in enumerate(agency_list) if c["pat"] and c["pat"].search(m)]
        # 整份差很多時，範本條文幾乎都「刪除」，逐段判斷沒有意義，只看合約自己的條文
        if r["status"] in ("修改", "填空", "新增") or r["status"] == "刪除" and score >= 0.4:
            jd = judge(pa["m"] if pa else "", pb["m"] if pb else "", disputes=disputes)
            if pa and pb and B in pa["m"]:
                seen = {tuple(x) for x in jd}
                jd += [x for x in judge_fills(pa["m"], pb["m"], disputes=disputes) if tuple(x) not in seen]
            r["judge"] = jd
    return {"score": score, "rows": rows, "hidden_template": hidden, "hidden_sections": hidden_secs, "sections": sections(a, b, sec_pair=sec_pair), "risks": risks(a, b, rows),
            "structure": structure(a, b, sec_pair=sec_pair),
            "unfilled": unfilled_fields(b, rows),
            "key_terms": key_numbers(a, b, rows),
            "external_refs": external_refs(b, rows),
            "cases": [{k: c[k] for k in ("reason", "win", "tip", "refs", "checks")} for c in cases_list],
            "agency": [{k: c[k] for k in ("unit", "title", "look", "prep", "refs")} | {"clause": bool(c["pat"])} for c in agency_list]}
