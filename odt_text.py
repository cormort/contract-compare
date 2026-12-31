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


SKIP = {T + "note", T + "tracked-changes", O + "annotation"}  # 註腳另外收集；修訂前的舊文字與批註不列入


def _text(el, parts):
    """段落內的所有文字，包含 text:s／text:tab／text:line-break；文字方塊裡的段落由 _walk 另外輸出。"""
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
        elif tag not in SKIP and tag not in (T + "p", T + "h"):
            _text(c, parts)
        if c.tail:
            parts.append(c.tail)


def _walk(el, lines, notes=None):
    """依文件順序輸出段落與標題（含清單、表格、區段、文字方塊裡的）；略過修訂紀錄與批註。"""
    for c in el:
        if c.tag == T + "note":
            if notes is not None:
                notes.append(c)
            continue
        if c.tag in SKIP:
            continue
        if c.tag in (T + "p", T + "h"):
            parts = []
            _text(c, parts)
            lines.append("".join(parts))
        _walk(c, lines, notes)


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
    lines, found_notes = [], []
    _walk(body, lines, found_notes)
    for kind, title in (("footnote", "【註腳】"), ("endnote", "【尾註】")):
        notes = []
        for note in found_notes:
            if note.get(T + "note-class", "footnote") == kind:
                _walk(note, notes)
        notes = [x for x in notes if x.strip()]
        if notes:
            lines += [title] + notes
    return "\n".join(lines)
