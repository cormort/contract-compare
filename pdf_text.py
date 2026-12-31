"""本機離線讀取文字型 .pdf 的純文字（優先用 pdftotext，其次 pypdf／PyMuPDF）。"""
import collections
import importlib
import math
import pathlib
import re
import shutil
import subprocess
import unicodedata

# 條號、項次、附件、核取方塊開頭：換行後不可誤併入前一段
LABEL_START_RE = re.compile(
    r"^\s*(?:[□■☐▢◻✓✔☑☒]\s*)?(?:"
    r"第\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+\s*條|"
    r"[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾]+[、.]|"
    r"[（(][零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+[）)]|"
    r"\d+(?:\.\d+)+\.?\s|"
    r"\d{1,2}[.、](?!\d)|"
    r"【\d+】|"
    r"(?:附件|附錄|附表))"
)
PAGE_NUM_RE = re.compile(
    r"^(?:第\s*\d+\s*頁(?:\s*[,，/／]\s*共\s*\d+\s*頁)?|"
    r"共\s*\d+\s*頁\s*[,，/／]?\s*第\s*\d+\s*頁|"
    r"[-–—－]\s*\d+\s*[-–—－]|"
    r"\d+\s*[/／]\s*\d+|"
    r"page\s+\d+(?:\s+of\s+\d+)?|"
    r"p\.?\s*\d+)$",
    re.IGNORECASE,
)
PURE_NUM_RE = re.compile(r"^\d{1,4}$")
END_PUNCT_RE = re.compile(r"[。：:;；！？!?]$")
HEADER_STRIP_RE = re.compile(r"[\s\d零一二三四五六七八九十百]+")


def _is_cjk(ch):
    o = ord(ch)
    return (0x4E00 <= o <= 0x9FFF) or (0x3400 <= o <= 0x4DBF) or (0x3040 <= o <= 0x30FF)


def join_text(a, b):
    """CJK 友善串接：中文字相鄰不插空白，英文／數字詞間補一個空白。"""
    if not a:
        return b or ""
    if not b:
        return a
    if a[-1].isspace() or b[0].isspace() or _is_cjk(a[-1]) or _is_cjk(b[0]):
        return a + b
    return a + " " + b


def _header_key(line):
    return HEADER_STRIP_RE.sub("", unicodedata.normalize("NFKC", line)).strip()


def _display_width(s):
    return sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1 for c in s)


def clean_pdf_pages(pages):
    """清理多頁 PDF 抽出的文字：
    1. 移除 ≥3 頁重複出現的頂部頁首／底部頁尾與獨立頁碼行；
    2. 依行寬與條號開頭合併頁內與跨頁自動換行；
    3. 全無文字層時回報掃描圖檔錯誤。"""
    raw_pages = [[ln.strip() for ln in p.splitlines() if ln.strip()] for p in pages]
    text_pages = sum(1 for ls in raw_pages if ls)
    if not text_pages:
        raise ValueError("讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）")

    top_cnt, bot_cnt = collections.Counter(), collections.Counter()
    if text_pages >= 3:
        for ls in raw_pages:
            if not ls:
                continue
            kt = _header_key(ls[0])
            if kt:
                top_cnt[kt] += 1
            kb = _header_key(ls[-1])
            if kb:
                bot_cnt[kb] += 1
    rep_min = max(3, math.ceil(text_pages * 0.5))
    rep_top = {k for k, c in top_cnt.items() if c >= rep_min}
    rep_bot = {k for k, c in bot_cnt.items() if c >= rep_min}

    cleaned_pages = []
    for ls in raw_pages:
        out = list(ls)
        if out and _header_key(out[0]) in rep_top:
            out.pop(0)
        if out and _header_key(out[-1]) in rep_bot:
            out.pop()
        # 移除獨立頁碼（含頂端／底端純數字頁碼）
        filtered = []
        for idx, line in enumerate(out):
            if PAGE_NUM_RE.match(line):
                continue
            if (idx == 0 or idx == len(out) - 1) and PURE_NUM_RE.match(line):
                continue
            filtered.append(line)
        cleaned_pages.append(filtered)

    paras = []
    prev_page_open = False
    for lines in cleaned_pages:
        if not lines:
            prev_page_open = False
            continue
        max_w = max(_display_width(ln) for ln in lines)
        wrap_w = max(24, int(max_w * 0.78))
        prev = None
        for idx, line in enumerate(lines):
            starts_label = bool(LABEL_START_RE.match(line))
            if idx == 0:
                if prev_page_open and paras and not starts_label:
                    paras[-1] = join_text(paras[-1], line)
                else:
                    paras.append(line)
            else:
                prev_w = _display_width(prev)
                prev_open = not END_PUNCT_RE.search(prev)
                if not starts_label and prev_w >= wrap_w and (prev_open or prev_w >= max(24, int(max_w * 0.9))):
                    paras[-1] = join_text(paras[-1], line)
                else:
                    paras.append(line)
            prev = line
        prev_page_open = bool(prev and _display_width(prev) >= wrap_w and not END_PUNCT_RE.search(prev))

    text = "\n".join(paras).strip()
    if not text:
        raise ValueError("讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）")
    return text


def _extract_pages_pdftotext(path, exe):
    try:
        res = subprocess.run([exe, "-enc", "UTF-8", str(path), "-"],
                             capture_output=True, timeout=60)
    except subprocess.TimeoutExpired:
        raise ValueError(f"讀取 {path.name} 逾時") from None
    if res.returncode != 0:
        err = res.stderr.decode("utf-8", errors="ignore").lower()
        if "password" in err or "encrypt" in err:
            raise ValueError("這份 PDF 有密碼保護，請先解除密碼後再加入")
        raise ValueError("檔案損壞、有密碼，或不是真正的 .pdf")
    raw = res.stdout.decode("utf-8", errors="replace")
    pages = raw.split("\x0c")
    if pages and not pages[-1].strip():
        pages.pop()
    return pages


def _extract_pages_python(path):
    for mod_name in ("pypdf", "PyPDF2"):
        try:
            mod = importlib.import_module(mod_name)
        except ImportError:
            continue
        try:
            reader = mod.PdfReader(str(path))
            if getattr(reader, "is_encrypted", False):
                raise ValueError("這份 PDF 有密碼保護，請先解除密碼後再加入")
            return [page.extract_text() or "" for page in reader.pages]
        except ValueError:
            raise
        except Exception:
            raise ValueError("檔案損壞、有密碼，或不是真正的 .pdf") from None
    try:
        fitz = importlib.import_module("fitz")
    except ImportError:
        return None
    try:
        with fitz.open(str(path)) as doc:
            if getattr(doc, "needs_pass", False):
                raise ValueError("這份 PDF 有密碼保護，請先解除密碼後再加入")
            return [page.get_text("text") or "" for page in doc]
    except ValueError:
        raise
    except Exception:
        raise ValueError("檔案損壞、有密碼，或不是真正的 .pdf") from None


def pdf_text(path):
    """從文字型 .pdf 抽出契約純文字（只在本機執行，不連外）。"""
    path = pathlib.Path(path)
    try:
        head = path.read_bytes()[:1024]
    except OSError:
        raise ValueError("找不到檔案，請重新整理頁面") from None
    if b"%PDF-" not in head:
        raise ValueError("檔案損壞、有密碼，或不是真正的 .pdf")

    exe = shutil.which("pdftotext")
    if exe:
        pages = _extract_pages_pdftotext(path, exe)
    else:
        pages = _extract_pages_python(path)
        if pages is None:
            raise ValueError("本機讀取 .pdf 需要安裝 poppler（pdftotext）或 Python 套件 pypdf（pip install pypdf）")
    return clean_pdf_pages(pages)
