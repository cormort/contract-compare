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
# 引用的條號、附件剛好換行到行首（「…依採購法／第101條規定辦理」）是接續前一行，不是條名
REF_CONT_RE = re.compile(
    r"^\s*(?:第\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+\s*條(?:\s*之\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+)?|"
    r"(?:附件|附錄|附表)\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]*)"
    r"\s*(?:第\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+\s*[項款目]|之?規定(?!事項)|所[定列稱載]|[及與或等至、，,。；;）)]|辦理|約定(?!事項)|但書)"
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
MAX_EDGE_LINES = 5
HEADER_STRIP_RE = re.compile(r"[\s\d零一二三四五六七八九十百]+")


def _starts_label(line, prev_open):
    """這一行是否另起一段；prev_open 表示前一行寫滿且句子未完。"""
    return bool(LABEL_START_RE.match(line)) and not (prev_open and REF_CONT_RE.match(line))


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
    """去掉數字後的頁首頁尾比對字串；條號、項次開頭的是條文，不算頁首頁尾。"""
    if LABEL_START_RE.match(line):
        return ""
    return HEADER_STRIP_RE.sub("", unicodedata.normalize("NFKC", line)).strip()


def _display_width(s):
    return sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1 for c in s)


def clean_pdf_pages(pages):
    """清理多頁 PDF 抽出的文字：
    1. 移除 ≥3 頁重複出現的頂部頁首／底部頁尾（可多行）與獨立頁碼行；
    2. 依行寬與條號開頭合併頁內與跨頁自動換行；
    3. 全無文字層時回報掃描圖檔錯誤；只有部分頁讀不到時，在原位置留下提醒。"""
    raw_pages = [[ln.strip() for ln in p.splitlines() if ln.strip()] for p in pages]
    text_pages = sum(1 for ls in raw_pages if ls)
    if not text_pages:
        raise ValueError("讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）")

    # 頁首頁尾可能有好幾行：由外往內一次移一行，每頁上下緣最多各移一個頁碼
    rep_min = max(3, math.ceil(text_pages * 0.5))
    cleaned_pages = [list(ls) for ls in raw_pages]
    numbered = set()
    for _ in range(MAX_EDGE_LINES):
        changed = False
        for edge in (0, -1):
            cnt = collections.Counter()
            for n, ls in enumerate(cleaned_pages):
                if ls and (n, edge) not in numbered and (PAGE_NUM_RE.match(ls[edge]) or PURE_NUM_RE.match(ls[edge])):
                    ls.pop(edge)
                    numbered.add((n, edge))
                    changed = True
                if ls:
                    cnt[_header_key(ls[edge])] += 1
            rep = {k for k, c in cnt.items() if k and c >= rep_min}
            for ls in cleaned_pages:
                if ls and _header_key(ls[edge]) in rep:
                    ls.pop(edge)
                    changed = True
        if not changed:
            break
    cleaned_pages = [[ln for ln in ls if not PAGE_NUM_RE.match(ln)] for ls in cleaned_pages]
    if not any(cleaned_pages):
        raise ValueError("讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）")

    paras = []
    prev_page_open = False
    for n, lines in enumerate(cleaned_pages):
        if not lines:
            prev_page_open = False
            if n == 0 or cleaned_pages[n - 1]:  # 連續讀不到的頁合成一則提醒
                end = next((k for k in range(n, len(cleaned_pages)) if cleaned_pages[k]), len(cleaned_pages))
                span = f"{n + 1}–{end}" if end > n + 1 else str(end)
                paras.append(f"【PDF讀取提醒】第{span}頁讀不到文字（可能是掃描頁或空白頁），沒有列入比對。")
            continue
        max_w = max(_display_width(ln) for ln in lines)
        wrap_w = max(24, int(max_w * 0.78))
        prev = None
        for idx, line in enumerate(lines):
            if idx == 0:
                if prev_page_open and paras and not _starts_label(line, True):
                    paras[-1] = join_text(paras[-1], line)
                else:
                    paras.append(line)
            else:
                prev_w = _display_width(prev)
                prev_open = not END_PUNCT_RE.search(prev)
                if not _starts_label(line, prev_open and prev_w >= wrap_w) and prev_w >= wrap_w and (prev_open or prev_w >= max(24, int(max_w * 0.9))):
                    paras[-1] = join_text(paras[-1], line)
                else:
                    paras.append(line)
            prev = line
        prev_page_open = bool(prev and _display_width(prev) >= wrap_w and not END_PUNCT_RE.search(prev))

    return "\n".join(paras).strip()


def _extract_pages_pdftotext(path, exe):
    try:
        # -layout：照版面順序輸出，否則有空格欄位的段落會被拆散重排
        res = subprocess.run([exe, "-layout", "-enc", "UTF-8", str(path), "-"],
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
            if getattr(reader, "is_encrypted", False) and not reader.decrypt(""):  # 只限制列印／複製的不用密碼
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
