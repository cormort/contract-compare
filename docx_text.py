"""從 .docx 取出純文字，含自動編號；追蹤修訂採「接受全部」的結果。只用標準庫，瀏覽器裡也能跑。"""
import io
import re
import zipfile
import zlib
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
SKIP = {W + "del", W + "moveFrom", W + "instrText", W + "pPr", W + "rPr", MC + "Fallback"}
DIGITS = "零一二三四五六七八九"
LEGAL_MAP = str.maketrans("一二三四五六七八九十百", "壹貳參肆伍陸柒捌玖拾佰")
CHINESE_FMT_RE = re.compile(r"(?i)counting|ideographDigital|koreanDigital2")
PCT_RE = re.compile(r"%(\d)")


def val(el, path, default=None):
    x = el.find(path) if el is not None else None
    return default if x is None else x.get(W + "val", "true")


def chinese(n):
    if n < 0 or n >= 1000:
        return str(n)
    if n >= 100:
        rest = n % 100
        return DIGITS[n // 100] + "百" + ("" if not rest else ("零" if rest < 10 else "一" if rest < 20 else "") + chinese(rest))
    if n < 10:
        return DIGITS[n]
    return ("" if n < 20 else DIGITS[n // 10]) + "十" + (DIGITS[n % 10] if n % 10 else "")


def roman(n):
    if n <= 0:
        return str(n)
    out = []
    for v, s in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
                 (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        if n >= v:
            out.append(s * (n // v))
            n %= v
    return "".join(out)


def number(n, fmt):
    if fmt in ("none", "bullet"):
        return ""
    if fmt == "ideographLegalTraditional":
        return chinese(n).translate(LEGAL_MAP)
    if CHINESE_FMT_RE.search(fmt):
        return chinese(n)
    if fmt == "ideographTraditional" and 1 <= n <= 10:
        return "甲乙丙丁戊己庚辛壬癸"[n - 1]
    if fmt in ("upperLetter", "lowerLetter") and n >= 1:
        s = chr(97 + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s.upper() if fmt[0] == "u" else s
    if fmt in ("upperRoman", "lowerRoman") and n >= 1:
        return roman(n).upper() if fmt[0] == "u" else roman(n)
    return str(n)


class Numbering:
    def __init__(self, numbering, styles):
        self.styles = {s.get(W + "styleId"): s for s in styles.iter(W + "style")} if styles is not None else {}
        self.default = next((k for k, s in self.styles.items()
                             if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true")), None)
        root = numbering if numbering is not None else ET.Element("x")
        self.abstract = {a.get(W + "abstractNumId"): a for a in root.iter(W + "abstractNum")}
        self.nums = {n.get(W + "numId"): n for n in root.iter(W + "num")}
        self.count, self.started = {}, set()
        self._style_cache, self._levels_cache = {}, {}

    def style_num(self, sid):
        """樣式（含上層樣式）帶的編號。"""
        if sid in self._style_cache:
            return self._style_cache[sid]
        num = lvl = None
        cur = sid
        for _ in range(20):
            s = self.styles.get(cur)
            if s is None:
                break
            num = num or val(s, f"{W}pPr/{W}numPr/{W}numId")
            lvl = lvl or val(s, f"{W}pPr/{W}numPr/{W}ilvl")
            cur = val(s, W + "basedOn")
        res = (num, lvl)
        self._style_cache[sid] = res
        return res

    def levels(self, num_id, seen=None):
        if num_id in self._levels_cache:
            return self._levels_cache[num_id]
        seen = set() if seen is None else seen
        seen.add(num_id)
        n = self.nums.get(num_id)
        aid = val(n, W + "abstractNumId")
        a = self.abstract.get(aid)
        link = val(a, W + "numStyleLink")
        if link:
            other = self.style_num(link)[0]
            if other and other not in seen:
                res = self.levels(other, seen)
                self._levels_cache[num_id] = res
                return res
        lv = {l.get(W + "ilvl"): l for l in a.iter(W + "lvl")} if a is not None else {}
        for o in n.iter(W + "lvlOverride") if n is not None else ():
            if o.find(W + "lvl") is not None:
                lv[o.get(W + "ilvl")] = o.find(W + "lvl")
        res = (aid, lv)
        self._levels_cache[num_id] = res
        return res

    def label(self, p):
        ppr = p.find(W + "pPr")
        sid = val(ppr, W + "pStyle", self.default)
        num, lvl = val(ppr, f"{W}numPr/{W}numId"), val(ppr, f"{W}numPr/{W}ilvl")
        s_num, s_lvl = self.style_num(sid)
        num, lvl = num or s_num, lvl or s_lvl
        if not num or num == "0" or num not in self.nums:
            return ""
        aid, lv = self.levels(num)
        if lvl is None:  # 樣式只寫編號、層級由編號定義反查
            lvl = next((k for k, l in lv.items() if val(l, W + "pStyle") == sid), "0")
        if lvl not in lv:
            return ""
        try:
            i = int(lvl)
        except ValueError:
            return ""
        overrides = []
        for o in self.nums[num].iter(W + "lvlOverride"):
            start_ov = val(o, W + "startOverride")
            ilvl_ov = o.get(W + "ilvl")
            if start_ov and ilvl_ov is not None:
                try:
                    overrides.append((int(ilvl_ov), int(start_ov)))
                except ValueError:
                    pass
        key = ("num", num) if overrides else ("abs", aid)
        if key not in self.count:
            self.count[key] = dict(self.count.get(("abs", aid), {})) if overrides else {}
        count = self.count[key]
        if num not in self.started:  # 新的編號清單指定從頭起算
            self.started.add(num)
            for ilvl_ov, start_ov in overrides:
                count[ilvl_ov] = start_ov - 1
                for k in [k for k in count if k > ilvl_ov]:
                    del count[k]

        def start(k):
            try:
                return int(val(lv.get(str(k)), W + "start", "1"))
            except ValueError:
                return 1

        count[i] = count.get(i, start(i) - 1) + 1
        for k in [k for k in count if k > i]:
            del count[k]
        if overrides:  # 後面共用同一份編號定義的清單要接續計數，不是從頭數
            self.count["abs", aid] = dict(count)
        fmt = val(lv[lvl], W + "numFmt", "decimal")
        if fmt == "bullet":
            return "• "

        def sub(m):
            k = int(m[1]) - 1
            f = val(lv.get(str(k)), W + "numFmt", "decimal")
            legal = lv[lvl].find(W + "isLgl") is not None and k != i
            return number(count.setdefault(k, start(k)), "decimal" if legal else f)
        text = PCT_RE.sub(sub, val(lv[lvl], W + "lvlText", ""))
        return text + " " if text else ""


MAX_XML_BYTES = 50 * 1024 * 1024


def docx_text(data):
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            names = set(z.namelist())

            def xml(n):
                if n not in names:
                    return None
                if z.getinfo(n).file_size > MAX_XML_BYTES:
                    raise ValueError("檔案內容異常過大，無法讀取")
                with z.open(n) as f:
                    raw = f.read(MAX_XML_BYTES + 1)
                if len(raw) > MAX_XML_BYTES:
                    raise ValueError("檔案內容異常過大，無法讀取")
                return ET.fromstring(raw)

            doc = xml("word/document.xml")
            body = doc.find(W + "body") if doc is not None else None
            if body is None:
                raise ValueError("檔案損壞、有密碼，或不是真正的 .docx")
            numbering = Numbering(xml("word/numbering.xml"), xml("word/styles.xml"))
            footnotes_root = xml("word/footnotes.xml")
            endnotes_root = xml("word/endnotes.xml")
    except (zipfile.BadZipFile, ET.ParseError, AttributeError, RuntimeError, zlib.error, EOFError):
        raise ValueError("檔案損壞、有密碼，或不是真正的 .docx") from None

    def runs(el, boxes):
        parts = []
        for c in el:
            t = c.tag
            if t in SKIP:
                continue
            if t == W + "t":
                if c.text:
                    parts.append(c.text)
            elif t in (W + "tab", W + "ptab"):
                parts.append("\t")
            elif t in (W + "br", W + "cr"):
                if c.get(W + "type", "textWrapping") == "textWrapping":
                    parts.append("\n")
            elif t == W + "noBreakHyphen":
                parts.append("-")
            elif t == W + "sym":
                try:
                    code = int(c.get(W + "char") or "0", 16)
                except ValueError:
                    code = 0
                if code > 0:
                    ch = code if code >= 0xF000 or code > 0xFF else code + 0xF000
                    if ch <= 0x10FFFF:
                        parts.append(chr(ch))
            elif t == W + "checkBox":  # 舊式表單核取方塊
                on = val(c, W + "checked", val(c, W + "default", "0"))
                parts.append("□" if on in ("0", "false") else "■")
            elif t == W + "txbxContent":
                boxes.append(c)
            else:
                parts.append(runs(c, boxes))
        return "".join(parts)

    def para(p):
        boxes = []
        text = numbering.label(p) + runs(p, boxes)
        inner = []
        for b in boxes:
            inner += block(b)
        return [text] + inner

    def block(el):
        out = []
        for c in el:
            if c.tag == W + "p":
                out += para(c)
            elif c.tag == W + "tr":
                cells = [[x for x in block(tc) if x.strip()] for tc in c.iter(W + "tc")] if c.find(f".//{W}tbl") is None else None
                if cells is None:  # 巢狀表格
                    out += [x for k in c for x in block(k)]
                else:  # 各格第一段併成一行（勾選框常獨立一格），其餘段落照排
                    out.append("\t".join(x[0] if x else "" for x in cells))
                    out += [y for x in cells for y in x[1:]]
            elif c.tag not in SKIP:
                out += block(c)
        return out

    def notes(root, tag):
        if root is None:
            return []
        out = []
        for note in root.iter(tag):
            if note.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                continue
            out += [x for x in block(note) if x.strip()]
        return out

    try:
        lines = block(body)
        footnotes = notes(footnotes_root, W + "footnote")
        endnotes = notes(endnotes_root, W + "endnote")
    except (ET.ParseError, AttributeError, RuntimeError):
        raise ValueError("檔案損壞、有密碼，或不是真正的 .docx") from None
    if footnotes:
        lines += ["【註腳】"] + footnotes
    if endnotes:
        lines += ["【尾註】"] + endnotes
    return "\n".join(lines)
