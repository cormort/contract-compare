"""下載工程會契約範本歷次全文到 templates/（已存在的略過），再打包成網頁版用的 templates.zip。
新版發布時：到 https://www.pcc.gov.tw/content/list?eid=4580 找到該範本頁面，把 fpath 的檔案編號加進下表。

官網同一版本有時只有 .odt、有時同時有 .docx：這裡先試 .docx，404 再抓 .odt。
.docx 用 docx_text 轉；.odt 用 odt_text（純標準庫）轉。舊的 templates.zip 已有的條目會保留原文字，
避免 ODT 清單自動編號轉換差異影響既有的範本。"""
import base64
import os
import pathlib
import urllib.error
import urllib.parse
import urllib.request
import zipfile

from docx_text import docx_text
from odt_text import odt_text

# 類別: {民國日期: 官網檔案編號}（fpath = base64("article/<編號>.docx|.odt")）
FILES = {
    "工程採購": {
        "1141230": 1767057134252, "1140903": 1756891194206, "1131226": 1735264784635,
        "1121115": 1735133851999, "1120707": 1735133469596,
    },
    "統包工程": {
        "1150105": 1767577305055, "1141230": 1767058121844, "1131226": 1735265084045,
        "1121123": 1735134465840, "1120711": 1735134409365,
    },
    "節能績效保證": {
        "1141230": 1767058399024, "1131226": 1735268674740, "1121123": 1735135066112,
        "1120719": 1735135039752,
    },
    "財物採購": {
        "1141230": 1767058717223, "1131226": 1736996063153, "1121123": 1735135614340,
        "1120711": 1735135596043,
    },
    "勞務採購": {
        "1141231": 1767145256646, "1141230": 1767058800976, "1140724": 1753410630044,
        "1140120": 1737423635137, "1131226": 1735807904059, "1121124": 1735173708862,
        "1121123": 1735173688439, "1120711": 1735173650960,
    },
    "公共工程技術服務": {
        "1150423": 1777342553662, "1141230": 1767059292413, "1141205": 1765152507816,
        "1131226": 1735265885873, "1121123": 1735175541100, "1120710": 1735175437534,
        "1120419": 1735175414304, "1110725": 1735175390032, "1100107": 1735175352808,
    },
    "資訊服務採購": {"1131226": 1735266644485, "1121123": 1735179039544, "1120711": 1735179018076},
    "資訊雲端服務採購": {"1141230": 1767059639549, "1130517": 1735127036346},
}


def download(num, name):
    """先抓 .docx，沒有就抓 .odt。回傳 (檔名, bytes)。"""
    for ext in (".docx", ".odt"):
        fpath = base64.b64encode(f"article/{num}{ext}".encode()).decode()
        url = "https://www.pcc.gov.tw/downloadFile?" + urllib.parse.urlencode({"fpath": fpath, "sname": name + ext})
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                data = resp.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                continue
            raise
        if data[:2] != b"PK":
            raise SystemExit(f"{name}{ext}: 下載內容不是 docx／odt")
        return ext, data
    raise SystemExit(f"{name}: 官網找不到 .docx 或 .odt")


if __name__ == "__main__":
    out = pathlib.Path(__file__).parent / "templates"
    out.mkdir(exist_ok=True)
    zip_dest = out.parent / "templates.zip"
    old = {}
    if zip_dest.exists():
        with zipfile.ZipFile(zip_dest) as z:
            old = {n: z.read(n).decode() for n in z.namelist()}
    texts = {}
    for kind, versions in FILES.items():
        for ver, num in versions.items():
            key = f"{kind}_{ver}.txt"
            files = sorted(out.glob(f"{kind}_{ver}.*"))
            if not files:
                ext, data = download(num, f"{kind}_{ver}")
                dest = out / f"{kind}_{ver}{ext}"
                dest.write_bytes(data)
                print(dest.name, len(data))
            else:
                dest = files[0]
            # 舊的 templates.zip 已有文字就沿用（LibreOffice 轉出的段落較完整）；
            # 新版本才用 docx_text／odt_text 轉。
            if key in old:
                texts[key] = old[key]
            elif dest.suffix == ".docx":
                texts[key] = docx_text(dest.read_bytes())
            else:
                texts[key] = odt_text(dest.read_bytes())
    # 其他沒在 FILES 裡、但 templates/ 有的檔案也一起打包
    for p in sorted(out.iterdir()):
        if p.suffix in (".docx", ".odt") and p.stem + ".txt" not in texts:
            key = p.stem + ".txt"
            texts[key] = docx_text(p.read_bytes()) if p.suffix == ".docx" else odt_text(p.read_bytes())
    zip_tmp = out.parent / "templates.zip.tmp"
    with zipfile.ZipFile(zip_tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name in sorted(texts):
            z.writestr(zipfile.ZipInfo(name), texts[name], zipfile.ZIP_DEFLATED)
    os.replace(zip_tmp, zip_dest)
