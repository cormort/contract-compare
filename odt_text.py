"""從 .odt 取出純文字（只用標準庫）。結構對齊 docx_text：段落、清單、表格與註腳依閱讀順序輸出。"""
import io
import zipfile
from xml.etree import ElementTree as ET

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}
O = "{%s}" % NS["office"]
T = "{%s}" % NS["text"]
MAX_XML_BYTES = 50 * 1024 * 1024


def _text(el, parts):
    """段落內的所有文字，包含 text:s／text:tab／text:line-break 與註腳。"""
    if el.text:
        parts.append(el.text)
    for c in el:
        tag = c.tag
        if tag == T + "s":
            parts.append(" " * int(c.get(T + "c", "1") or 1))
        elif tag == T + "tab":
            parts.append("\t")
        elif tag == T + "line-break":
            parts.append("\n")
        elif tag == T + "note":
            # 註腳／尾註的文字會另外收集，這裡先略過
            pass
        else:
            _text(c, parts)
        if c.tail:
            parts.append(c.tail)


def _paragraph(p):
    parts = []
    _text(p, parts)
    return "".join(parts)


def _notes(root):
    out = []
    for note in root.iter(T + "note"):
        for p in note.iter(T + "p"):
            t = _paragraph(p).strip()
            if t:
                out.append(t)
    return out


def odt_text(data):
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            info = z.getinfo("content.xml")
            if info.file_size > MAX_XML_BYTES:
                raise ValueError("檔案內容異常過大，無法讀取")
            raw = z.read("content.xml")
        if len(raw) > MAX_XML_BYTES:
            raise ValueError("檔案內容異常過大，無法讀取")
        root = ET.fromstring(raw)
    except (zipfile.BadZipFile, KeyError, ET.ParseError, RuntimeError, EOFError):
        raise ValueError("檔案損壞、有密碼，或不是真正的 .odt") from None
    body = root.find(O + "body")
    if body is None:
        raise ValueError("檔案損壞、有密碼，或不是真正的 .odt")
    lines = []
    for el in body:
        tag = el.tag
        if tag == T + "p" or tag == T + "h":
            lines.append(_paragraph(el))
        elif tag == T + "list":
            for item in el.iter(T + "p"):
                lines.append(_paragraph(item))
        else:
            for p in el.iter(T + "p"):
                lines.append(_paragraph(p))
            for h in el.iter(T + "h"):
                lines.append(_paragraph(h))
    # 去掉相鄰的重複（有些容器會遞迴到已在 list 內處理的段落）
    out, seen = [], None
    for line in lines:
        if line == seen:
            continue
        out.append(line)
        seen = line
    return "\n".join(out)
