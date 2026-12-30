"""下載工程會契約範本歷次全文（.odt）到 templates/（已存在的略過），再打包成網頁版用的 templates.zip。
新版發布時：到 https://www.pcc.gov.tw/content/list?eid=4580 找該範本，把 fpath 參數加進下表。"""
import base64
import os
import pathlib
import urllib.parse
import urllib.request
import zipfile

from compare import to_text

# 類別: {民國日期: 官網檔案編號}（fpath = base64("article/<編號>.odt")）
FILES = {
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

if __name__ == "__main__":
    out = pathlib.Path(__file__).parent / "templates"
    out.mkdir(exist_ok=True)
    for kind, versions in FILES.items():
        for ver, num in versions.items():
            dest = out / f"{kind}_{ver}.odt"
            if dest.exists():
                continue
            fpath = base64.b64encode(f"article/{num}.odt".encode()).decode()
            url = "https://www.pcc.gov.tw/downloadFile?" + urllib.parse.urlencode({"fpath": fpath, "sname": dest.name})
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = resp.read()
            if data[:2] != b"PK":
                raise SystemExit(f"{dest.name}: 下載內容不是 odt")
            dest.write_bytes(data)
            print(dest.name, len(data))
    zip_dest = out.parent / "templates.zip"
    zip_tmp = out.parent / "templates.zip.tmp"
    with zipfile.ZipFile(zip_tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(out.glob("*.odt")):
            z.writestr(zipfile.ZipInfo(p.stem + ".txt"), to_text(p), zipfile.ZIP_DEFLATED)
    os.replace(zip_tmp, zip_dest)
