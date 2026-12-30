"""從 .docx 取出純文字，含自動編號；追蹤修訂採「接受全部」的結果。只用標準庫，瀏覽器裡也能跑。"""
import io
import re
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
SKIP = {W + "del", W + "moveFrom", W + "instrText", W + "pPr", W + "rPr", MC + "Fallback"}
DIGITS = "零一二三四五六七八九"


def val(el, path, default=None):
    x = el.find(path) if el is not None else None
    return default if x is None else x.get(W + "val", "true")


def chinese(n):
    if n >= 100:
        rest = n % 100
        return DIGITS[n // 100] + "百" + ("" if not rest else ("零" if rest < 10 else "一" if rest < 20 else "") + chinese(rest))
    if n < 10:
        return DIGITS[n]
    return ("" if n < 20 else DIGITS[n // 10]) + "十" + (DIGITS[n % 10] if n % 10 else "")


def roman(n):
    out = ""
    for v, s in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
                 (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        out += s * (n // v)
        n %= v
    return out


def number(n, fmt):
    if fmt in ("none", "bullet"):
        return ""
    if fmt == "ideographLegalTraditional":
        return chinese(n).translate(str.maketrans("一二三四五六七八九十百", "壹貳參肆伍陸柒捌玖拾佰"))
    if re.search("(?i)counting|ideographDigital|koreanDigital2", fmt):
        return chinese(n)
    if fmt == "ideographTraditional" and n <= 10:
        return "甲乙丙丁戊己庚辛壬癸"[n - 1]
    if fmt in ("upperLetter", "lowerLetter"):
        s = chr(97 + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s.upper() if fmt[0] == "u" else s
    if fmt in ("upperRoman", "lowerRoman"):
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

    def style_num(self, sid):
        """樣式（含上層樣式）帶的編號。"""
        num = lvl = None
        for _ in range(20):
            s = self.styles.get(sid)
            if s is None:
                break
            num = num or val(s, f"{W}pPr/{W}numPr/{W}numId")
            lvl = lvl or val(s, f"{W}pPr/{W}numPr/{W}ilvl")
            sid = val(s, W + "basedOn")
        return num, lvl

    def levels(self, num_id):
        n = self.nums.get(num_id)
        aid = val(n, W + "abstractNumId")
        a = self.abstract.get(aid)
        link = val(a, W + "numStyleLink")
        if link:
            other = self.style_num(link)[0]
            if other and other != num_id:
                return self.levels(other)
        lv = {l.get(W + "ilvl"): l for l in a.iter(W + "lvl")} if a is not None else {}
        for o in n.iter(W + "lvlOverride") if n is not None else ():
            if o.find(W + "lvl") is not None:
                lv[o.get(W + "ilvl")] = o.find(W + "lvl")
        return aid, lv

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
        i, count = int(lvl), self.count.setdefault(aid, {})
        if num not in self.started:  # 新的編號清單指定從頭起算
            self.started.add(num)
            for o in self.nums[num].iter(W + "lvlOverride"):
                start = val(o, W + "startOverride")
                if start:
                    count[int(o.get(W + "ilvl"))] = int(start) - 1
        start = lambda k: int(val(lv.get(str(k)), W + "start", "1"))
        count[i] = count.get(i, start(i) - 1) + 1
        for k in [k for k in count if k > i]:
            del count[k]
        fmt = val(lv[lvl], W + "numFmt", "decimal")
        if fmt == "bullet":
            return "• "

        def sub(m):
            k = int(m[1]) - 1
            f = val(lv.get(str(k)), W + "numFmt", "decimal")
            legal = lv[lvl].find(W + "isLgl") is not None and k != i
            return number(count.setdefault(k, start(k)), "decimal" if legal else f)
        text = re.sub(r"%(\d)", sub, val(lv[lvl], W + "lvlText", ""))
        return text + " " if text else ""


def docx_text(data):
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        xml = lambda n: ET.fromstring(z.read(n)) if n in z.namelist() else None
        body = xml("word/document.xml").find(W + "body")
        numbering = Numbering(xml("word/numbering.xml"), xml("word/styles.xml"))
    except (zipfile.BadZipFile, ET.ParseError, AttributeError, RuntimeError):
        raise ValueError("檔案損壞、有密碼，或不是真正的 .docx") from None
    lines = []

    def runs(el, boxes):
        out = ""
        for c in el:
            t = c.tag
            if t in SKIP:
                continue
            if t == W + "t":
                out += c.text or ""
            elif t in (W + "tab", W + "ptab"):
                out += "\t"
            elif t in (W + "br", W + "cr"):
                out += "\n" if c.get(W + "type", "textWrapping") == "textWrapping" else ""
            elif t == W + "noBreakHyphen":
                out += "-"
            elif t == W + "sym":
                code = int(c.get(W + "char", "0"), 16)
                out += chr(code if code >= 0xF000 or code > 0xFF else code + 0xF000)
            elif t == W + "checkBox":  # 舊式表單核取方塊
                on = val(c, W + "checked", val(c, W + "default", "0"))
                out += "□" if on in ("0", "false") else "■"
            elif t == W + "txbxContent":
                boxes.append(c)
            else:
                out += runs(c, boxes)
        return out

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

    return "\n".join(block(body))
