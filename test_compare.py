"""python3 test_compare.py — 用工程會勞務範本改出一份假合約，檢查每種差異都分對類。"""
import collections
import io
import json
import re
import zipfile

from compare import CASE_ID_RE, ROOT, _amounts, best_template, checks, compare, fill_match, from_source, inline, judge, judge_fills, load, load_agency, load_cases, load_disputes, norm, parse, party_map, report, sections, squash, structure, to_text
from docx_text import chinese, docx_text, number
from odt_text import odt_text

T = ROOT / "templates"
if (T / "勞務採購_1141231.odt").exists():
    tpl_name = "勞務採購_1141231.odt"
    A = load(T / tpl_name)
    text = to_text(T / tpl_name)
    B = load(T / "勞務採購_1120711.odt")
    all_tpls = {p.name: load(p) for p in list(T.glob("*.odt")) + list(T.glob("*.docx"))}
else:
    with zipfile.ZipFile(ROOT / "templates.zip") as z:
        tpl_texts = {n: z.read(n).decode() for n in z.namelist()}
    tpl_name = "勞務採購_1141231.txt"
    text = tpl_texts[tpl_name]
    A = parse(text)
    B = parse(tpl_texts["勞務採購_1120711.txt"])
    all_tpls = {n: parse(t) for n, t in tpl_texts.items()}


def edit(*subs):
    t = text
    for old, new in subs:
        assert t.count(old) >= 1, old
        t = t.replace(old, new, 1)
    return [r for r in compare(A, parse(t)) if r["status"] != "相同"]


def one(status, *subs):
    rows = edit(*subs)
    assert [r["status"] for r in rows] == [status], [(r["status"], r["a"][:40], r["b"][:40], r["notes"]) for r in rows]
    return rows[0]


# 相同檔案零差異；全半形與多餘空白不算差異
assert not edit()
assert not edit(("(四)契約文件之一切規定", "（四） 契約文件之一切規定"))
# 填空、勾選
r = one("填空", ("契約價金____%", "契約價金20%"))
assert r["notes"] == ["填入:20"] or r["notes"] == ["填入：20"], r["notes"]
r = one("填空", ("□單價計算法", "■單價計算法"))
assert r["notes"] and r["notes"][0].startswith("勾選：單價計算法"), r["notes"]
r = one("填空", ("副本_____份(請載明)", "副本3份(請載明)"))
# 改寫：一字之差也要抓到；改寫填寫說明裡的預設值不能當成填空
assert one("修改", ("由機關負擔；致履約成本減少者", "由廠商負擔；致履約成本減少者"))["diff"]
one("修改", ("調整契約價金(由機關於招標時載明得調整之標的項目)", "調整契約價金(由機關於招標時載明不得調整之標的項目)"))
# 填空同時又改字 → 仍是修改
one("修改", ("契約價金____% (由機關視需要於招標時載明)減價", "契約價金20% (由機關視需要於招標時載明)加價"))
# 重複的填寫說明超出範本數量不算填空
assert fill_match("副本\0份(請載明)", "副本3份(請載明)(請載明)") is None
# 新增、刪除
one("新增", ("第二條  履約標的\n", "(九)本契約另適用公司資訊安全政策之全部規定。\n第二條  履約標的\n"))
one("刪除", ("4.大比例尺圖者優於小比例尺圖者。\n", ""))
# 移到別條
line = "(六)契約所使用之度量衡單位，除另有規定者外，以法定度量衡單位為之。\n"
r = one("移動", (line, ""), ("第六條  稅捐\n", "第六條  稅捐\n" + line))
assert "第一條" in r["notes"][0]
# 原處保留、別條又寫一次 → 新增並註明和哪一條重複；同條內換順序不提醒；太短的與附件裡的不註記
r = one("新增", ("第六條  稅捐\n", "第六條  稅捐\n" + line))
assert r["notes"] == ["重複：與「第一條 契約文件及效力 (六)」的條文相同"], r["notes"]
assert not [r for r in compare(A, A[:3] + [A[4], A[3]] + A[5:]) if r["status"] != "相同"] and A[3]["sec"] == A[4]["sec"]
assert [r["notes"] for r in edit(("第六條  稅捐\n", "第六條  稅捐\n(六)另行約定。\n(七)另行約定。\n"))] == [[], []]
twice = "附件九 測試表\n(一)本表由機關與廠商共同確認後填寫。\n(二)本表由機關與廠商共同確認後填寫。\n"
assert not any(x.startswith("重複") for r in compare(A, parse(text + "\n" + twice)) for x in r["notes"])
assert any(x.startswith("重複") for r in compare(A, parse(text.replace("第六條  稅捐\n", "第六條  稅捐\n" + twice.split("\n", 1)[1], 1))) for x in r["notes"])
# 每一段都要出現在結果裡，不可漏列
rows = compare(B, A)
assert sum(r["status"] != "刪除" for r in rows) == len(A)
assert sum(r["status"] != "新增" for r in rows) == len(B)
# 能認出合約用的是哪一版範本；無範本時應明確報錯
con = parse(text.replace("契約價金____%", "契約價金20%"))
got, score, exact, cos = best_template(con, all_tpls)
assert got == tpl_name and score == max(exact, cos) and 0 <= exact <= 1 and 0 <= cos <= 1, (got, score, exact, cos)
# 合約首頁明寫版次時，即使內容相似度略低也要優先採用（避免相鄰版本選錯）
con_ver = parse(text.replace("(114.12.31修正)", "(112.11.24修正)", 1))
got_ver, *_ = best_template(con_ver, all_tpls)
assert "1121124" in got_ver, got_ver
# PDF 抽出時版次和下一行黏在一起，也要認得出來
con_merged = parse("(112.11.24修正)招標機關及得標廠商訂定本契約\n第一條 履約標的\n履約內容。\n")
got_merged, *_ = best_template(con_merged, all_tpls)
assert "1121124" in got_merged, got_merged
# 版次只在同類別裡挑：財物合約寫了只有勞務才有的版次，仍要選財物範本
goods = next((ps for n, ps in all_tpls.items() if n.startswith("財物採購_1141230")), None)
if goods:
    got_goods, *_ = best_template(parse("(112.11.24修正)\n") + goods, all_tpls)
    assert got_goods.startswith("財物採購_"), got_goods
# 部會範本：依來源分開挑，填空後仍認得出自己，條文也要分得出條
with zipfile.ZipFile(ROOT / "templates.zip") as z:
    zipped = z.namelist()
    ministry = {n: z.read(n).decode() for n in zipped if n.count("_") > 1}
assert {n.split("_")[0] for n in ministry} >= {"農業部", "衛福部健保署", "交通部公路總局", "經濟部水利署"}, list(ministry)
assert from_source(zipped, "農業部") == ["農業部_科技計畫補助契約_1150722.txt"] and from_source(zipped, None) == zipped
assert set(from_source(zipped, "工程會")) == set(zipped) - set(ministry)
min_tpls = {n: parse(t) for n, t in ministry.items()}
for n, t in ministry.items():
    filled = parse(t.replace("XXX", "115").replace("＿＿", "20").replace("□", "■", 5))
    assert best_template(filled, {**all_tpls, **min_tpls})[0] == n, n
    heads = {p["sec"].split()[0] for p in min_tpls[n] if p["sec"].startswith("第")}
    assert len(heads) >= 18, (n, heads)
assert {f"第{x}條" for x in ("一", "二", "三", "十三", "二十三")} <= {p["sec"].split()[0] for p in min_tpls["農業部_科技計畫補助契約_1150722.txt"]}
try:
    best_template(con, {})
    raise SystemExit("空範本清單沒有被擋下")
except ValueError:
    pass
# 自擬合約：條名、稱謂都和範本不同，也要配到對的條
own = """委託檢測服務合約書
立合約書人：某某機關（以下簡稱甲方）與測試檢驗股份有限公司（以下簡稱乙方）
第一條 服務內容
乙方應依甲方指定之樣品辦理水質檢測，並出具檢測報告。
第二條 合約期間
自民國113年1月1日起至113年12月31日止。
第三條 付款辦法
乙方完成檢測並交付報告後開立發票請款，甲方應於收到請款單據後30日內付款。
第四條 逾期罰則
乙方未依期限交付報告者，每逾一日按合約總價千分之一計算逾期違約金。
第五條 保密義務
乙方對於因履行本合約所知悉之甲方資料應予保密，不得洩漏予第三人。
第六條 合約終止
乙方違反本合約情節重大者，甲方得以書面通知終止或解除合約之全部或一部。
第七條 雙方因本合約涉訟時，同意以臺灣臺北地方法院為第一審管轄法院，並得先行調解或仲裁。
"""
want = ["履約標的", "履約期限", "契約價金之給付條件", "遲延履約", "保密及安全需求", "契約終止解除及暫停執行", "爭議處理"]
for sample in (own, own.replace("條 ", "、")):  # 第二種：以「第一、」以外的「一、」分條
    sample = sample if sample is own else sample.replace("\n第", "\n")
    got = {s["b"]: s["a"] for s in sections(A, parse(sample)) if s["b"]}
    assert [v.split()[-1] for k, v in got.items() if k != "前言"] == want, got
# 只有稱謂不同不算差異，但畫面要保留原文；廠商是甲方時要對調
sw = parse(text.replace("機關", "甲方").replace("廠商", "乙方"))
assert sum(r["status"] != "相同" for r in compare(A, sw)) <= 2
assert any("甲方" in p["text"] for p in sw)
assert parse("得標廠商（以下簡稱甲方）與機關（以下簡稱乙方）\n甲方應交付")[1]["m"] == "廠商應交付"

# 風險條款：改了違約金比率與上限、選了責任上限、刪掉保密條款，都要歸到對的類別並附兩邊原文
lines = text.split("\n")
cap = next(i for i, l in enumerate(lines) if "損害賠償金額上限為" in l)
secret = next(i for i, l in enumerate(lines) if "保密" in l and "。" in l and len(l) > 30)
mod = lines[:]
assert "契約價金總額" in mod[cap + 1] and "□" in mod[cap + 1]
mod[cap + 1] = mod[cap + 1].replace("□", "■")
rate = next(i for i, l in enumerate(lines) if "逾期違約金，以日為單位" in l or "逾期違約金,以日為單位" in l)
mod[rate] = mod[rate].replace("為1‰", "為5‰")
assert mod[rate] != lines[rate]
del mod[secret]
rep = report(parse(text), parse("\n".join(mod)))
got = {k["name"]: [rep["rows"][n] for n in k["rows"] if rep["rows"][n]["status"] != "相同"] for k in rep["risks"]}
assert any(x["status"] == "修改" and "1‰" in x["a"] and "5‰" in x["b"] for x in got["違約金"])
assert [x["notes"] for x in got["責任上限與損害賠償"]] == [["勾選：契約價金總額。"]], got["責任上限與損害賠償"]
assert [x["status"] for x in got["保密與個資"]] == ["刪除"] and got["保密與個資"][0]["a"]
# 自擬合約：條名就能看出類別的條文要抓到；沒寫的類別要是 0 段
tags = {k["name"]: k["b"] for k in report(A, parse(own))["risks"]}
assert {k for k, v in tags.items() if not v} == {"責任上限與損害賠償", "智慧財產權", "轉包分包"}, tags

# 用語字典：改動對廠商不利的要標不利、反過來要標有利；只是換寫法的不可標
CASES = [
    ('逾期違約金，以日為單位，按逾期日數，每日依契約價金總額1‰計算逾期違約金。', '逾期違約金，以日為單位，按逾期日數，每日依契約價金總額5‰計算逾期違約金。', '不利'),
    ('逾期違約金之總額，以契約價金總額之20%為上限。', '逾期違約金之總額，不設上限。', '不利'),
    ('損害賠償金額上限為契約價金總額。但因故意或重大過失所致者，不在此限。', '損害賠償金額上限為契約價金總額之3倍。但因故意或重大過失所致者，不在此限。', '不利'),
    ('廠商所負賠償責任，不包括機關之所失利益。', '廠商所負賠償責任，包括機關之所失利益。', '不利'),
    ('機關於接到廠商提出請款單據後15工作天內付款。', '機關於接到廠商提出請款單據後60工作天內付款。', '不利'),
    ('契約因政策變更而終止者，機關應補償廠商因此所生之損失。', '契約因政策變更而終止者，機關不補償廠商因此所生之損失。', '不利'),
    ('廠商履約所完成之著作，其著作財產權歸廠商所有，並授權機關利用。', '廠商履約所完成之著作，其著作財產權於完成時即讓與機關，廠商不得自行利用。', '不利'),
    ('複驗以3次為限。', '複驗以2次為限。', '不利'),
    ('廠商應於接獲機關通知後，自費予以修正或重做。', '廠商應於收到機關通知後，自費予以修正或重做。', '無'),
    ('逾期違約金之總額，以契約價金總額之20%為上限。', '逾期違約金之總額，以契約價金總額之百分之二十為上限。', '無'),
    ('廠商不得將契約轉包。廠商違反者，機關得終止契約。', '乙方不得將合約轉包。乙方違反者，甲方得終止合約。', '無'),
    ('依第5條第1款辦理付款。', '依第6條第1款辦理付款（原第5條移列第6條，內容未變）。', '無'),
    ('廠商及其人員對於履約所知悉之機密，應予保密。', '對於履約所知悉之機密，廠商及其人員應予保密。', '無'),
    ('廠商應提出服務報告、檢測紀錄及相關文件。', '廠商應提出：服務報告、檢測紀錄，及相關文件。', '無'),
]
say = lambda a, b: {j[0] for j in judge(*(party_map("")(squash(norm(x))) for x in (a, b)))}
for a, b, want in CASES:
    assert say(a, b) == ({want} if want != "無" else set()), (a, b, say(a, b))
    assert say(b, a) == ({"有利"} if want != "無" else set()), (b, a, say(b, a))
for bad_d in ("不設上限=不好 | 說明", "數字變大 旬:付款=不利 | 單位不支援", ",=不利 | 空關鍵詞"):
    try:
        load_disputes(bad_d)
        raise SystemExit(f"字典格式錯誤沒有被擋下：{bad_d}")
    except ValueError:
        pass

# ODT 讀取：段落、換行、空白與清單
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("content.xml", """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
<office:body><office:text>
<text:p>第一條<text:s/>履約</text:p>
<text:list><text:list-item><text:p>項目一</text:p></text:list-item><text:list-item><text:p>項目二</text:p></text:list-item></text:list>
<text:p>甲<text:tab/>乙<text:line-break/>丙</text:p>
</office:text></office:body></office:document-content>""")
assert odt_text(buf.getvalue()) == "第一條 履約\n項目一\n項目二\n甲\t乙\n丙", repr(odt_text(buf.getvalue()))
H = ('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text>%s</office:text></office:body></office:document-content>')
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:  # 標題照順序、相同段落不合併、不讀修訂前的舊文字與舊註腳、註腳放最後
    z.writestr("content.xml", H % ("<text:tracked-changes><text:p>舊文字<text:note text:note-class='footnote'><text:note-body><text:p>舊註</text:p></text:note-body></text:note></text:p></text:tracked-changes><text:h>第一條 付款</text:h><text:p>甲<text:note text:note-class='footnote'><text:note-body><text:p>註</text:p></text:note-body></text:note>乙</text:p>"
                                   "<text:h>第二條 保固</text:h><text:p>＿元</text:p><text:p>＿元</text:p>"))
assert odt_text(buf.getvalue()) == "第一條 付款\n甲乙\n第二條 保固\n＿元\n＿元\n【註腳】\n註", repr(odt_text(buf.getvalue()))
# 範本自帶的使用說明、附表在合約沒有納入時不列為差異
note_tpl = parse("契約範本使用說明及注意事項\n說明一\n說明二\n立契約人：機關\n第一條 履約\n履約內容。\n附表 測試表\n附表內容一\n附表內容二\n")
note_rep = report(note_tpl, parse("立契約人：機關\n第一條 履約\n履約內容。\n"))
assert note_rep["hidden_template"] == 6 and not [r for r in note_rep["rows"] if r["status"] == "刪除"], (note_rep["hidden_template"], note_rep["rows"])
assert note_rep["hidden_sections"] == ["範本使用說明", "附表 測試表"], note_rep["hidden_sections"]
part = report(note_tpl, parse("立契約人：機關\n第一條 履約\n履約內容。\n附表 測試表\n附表內容一\n"))
assert [r["a"] for r in part["rows"] if r["status"] == "刪除"] == ["附表內容二"], "附表只刪一段時要列出來"
# 判決提醒：與範本相同的條文也要標；合約已刪掉的條文不標；資料格式錯要擋下
same = report(A, A)
assert all(r["status"] == "相同" for r in same["rows"])
got = {same["cases"][i]["reason"]: r["b"] for r in same["rows"] for i in r["cases"]}
assert "應繼續履約" in got["有爭議就自行停止履約"] or "因爭議而暫停" in got["有爭議就自行停止履約"]
assert "審查" in got["以為機關看過就沒責任"] and "偽造或變造" in got["文件不實被停權"]
assert sum(bool(r["cases"]) for r in same["rows"]) < 45, "提醒太多等於沒提醒"
cut = report(A, [p for p in A if "不因機關" not in p["key"]])
assert "以為機關看過就沒責任" not in {cut["cases"][i]["reason"] for r in cut["rows"] for i in r.get("cases", [])}
# 機關重點：主計、政風都要有；有設關鍵詞的，在勞務範本裡要找得到條文，也不可過寬
hits = collections.Counter(i for r in same["rows"] for i in r["agency"])
assert {x["unit"] for x in same["agency"]} == {"主計", "政風"}
assert all(1 <= hits[i] <= 20 for i, x in enumerate(same["agency"]) if x["clause"]), hits
assert not any(hits[i] for i, x in enumerate(same["agency"]) if not x["clause"])
bribe = next(i for i, x in enumerate(same["agency"]) if "不正利益" in x["title"])
cut = report(A, [p for p in A if "不正利益" not in p["key"]])
assert hits[bribe] and not any(bribe in r.get("agency", []) for r in cut["rows"])
for bad in ("主計 | 甲 | 乙 | 丙 | -", "主計 | 甲 | 乙 | 丙 | - | 會計法 100", "主計 | 甲 |  | 丙 | - | 會計法 100@T0030001,100",
            "主計 | 甲 | 乙 | 丙 | - |  @T0030001,100"):
    try:
        load_agency(bad)
    except ValueError:
        continue
    raise SystemExit("機關重點格式錯誤沒有被擋下")
J = json.loads((ROOT / "judgments.json").read_text("utf-8"))  # 判決整理頁的資料；提醒引用的判決都要在裡面
names = {d["id"]: d for d in J}
assert len(names) == len(J) and {d["result"] for d in J} == {"廠商勝訴", "一部勝訴", "廠商敗訴", "大部分敗訴"}
REQ_KEYS = {"id", "name", "result", "kind", "topic", "facts", "why", "tip", "date"}
for d in J:
    assert set(d) == REQ_KEYS and all(isinstance(d[k], str) and d[k].strip() for k in REQ_KEYS), d
    assert re.fullmatch(r"\d{4}-\d{2}-\d{2}", d["date"]) and CASE_ID_RE.fullmatch(d["id"]), d
for c in same["cases"]:
    for name, i in c["refs"]:
        assert names[i]["name"] == name and names[i]["result"] in ("廠商敗訴", "大部分敗訴", "廠商勝訴", "一部勝訴"), (name, i)
    assert c["win"] == all("勝訴" in names[i]["result"] for _, i in c["refs"]), ("勝: 標記和 judgments.json 不一致", c["reason"])
todo = [x for c in same["cases"] for x in c["checks"]]
assert {k for k, _ in todo} == {"前", "中"} and len({t for _, t in todo}) == len(todo), "檢核事項不可重複，網頁用文字當鍵"
REF = " | 名稱@TPHV,113,重上,4,20260429,1"
assert load_cases("詞=原因 | 提醒" + REF + " | 前: 甲; 中: 乙")[0]["checks"] == [["前", "甲"], ["中", "乙"]]
for bad in ("詞=原因 | 提醒", "詞=原因 | 提醒" + REF, "詞=原因 | 提醒 | 沒有編號 | 前:甲", "詞=原因 | 提醒 | 名稱@https://example.com | 前:甲",
            ",=原因 | 提醒" + REF + " | 前:甲", "詞=原因 | 提醒" + REF + " | 後:甲", "詞=原因 | 提醒" + REF + " | :甲",
            "詞=原因 | 提醒" + REF + " | 前: "):
    try:
        load_cases(bad)
    except ValueError:
        continue
    raise SystemExit("判決資料格式錯誤沒有被擋下")

# Word 讀取：追蹤修訂（刪除的拿掉、插入的留著）、自動編號、獨立一格的勾選框
P = lambda x, lvl=None: "<w:p>" + (f'<w:pPr><w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="1"/></w:numPr></w:pPr>' if lvl is not None else "") + x + "</w:p>"
R = lambda x: f"<w:r><w:t>{x}</w:t></w:r>"
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
lv = lambda i, f, t: f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{f}"/><w:lvlText w:val="{t}"/></w:lvl>'
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("word/document.xml", f"<w:document {NS}><w:body>"
               + P(R("甲") + '<w:del w:id="2"><w:r><w:delText>乙</w:delText></w:r></w:del><w:ins w:id="3">' + R("丙") + "</w:ins>")
               + P(R("標的"), 0) + P(R("一款"), 1) + P(R("二款"), 1) + P(R("期限"), 0) + P(R("重來"), 1)
               + f"<w:tbl><w:tr><w:tc>{P(R('□'))}</w:tc><w:tc>{P(R('選項'))}{P(R('說明'))}</w:tc></w:tr></w:tbl>"
               + "</w:body></w:document>")
    z.writestr("word/numbering.xml", f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0">'
               + lv(0, "taiwaneseCountingThousand", "第%1條") + lv(1, "decimal", "%2.") + "</w:abstractNum>"
               '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')
assert docx_text(buf.getvalue()).split("\n") == ["甲丙", "第一條 標的", "1. 一款", "2. 二款", "第二條 期限", "1. 重來", "□\t選項", "說明"]
assert [chinese(n) for n in (0, 9, 10, 21, 105, 110, 1000, -1)] == ["零", "九", "十", "二十一", "一百零五", "一百一十", "1000", "-1"]
assert number(0, "ideographTraditional") == "0" and number(1, "ideographTraditional") == "甲"
assert number(0, "lowerLetter") == "0" and number(0, "lowerRoman") == "0"
# 循環 numStyleLink 不會無窮遞迴；缺少 body 要報 ValueError
cyc = io.BytesIO()
with zipfile.ZipFile(cyc, "w") as z:
    z.writestr("word/document.xml", f"<w:document {NS}><w:body>{P(R('測試'), 0)}</w:body></w:document>")
    z.writestr("word/styles.xml", f'<w:styles {NS}>'
               '<w:style w:type="numbering" w:styleId="S1"><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>'
               '<w:style w:type="numbering" w:styleId="S2"><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>')
    z.writestr("word/numbering.xml", f'<w:numbering {NS}>'
               '<w:abstractNum w:abstractNumId="0"><w:numStyleLink w:val="S1"/></w:abstractNum>'
               '<w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="S2"/></w:abstractNum>'
               '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
               '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')
assert docx_text(cyc.getvalue()) == "測試"
empty_doc = io.BytesIO()
with zipfile.ZipFile(empty_doc, "w") as z:
    z.writestr("word/document.xml", f"<w:document {NS}></w:document>")
for bad in (b"junk", empty_doc.getvalue()):
    try:
        docx_text(bad)
        raise SystemExit("壞檔沒有被擋下")
    except ValueError:
        pass
# 新比對引擎：多空格含逗號／重複字回溯、詞元級 diff、條名微調仍配對填空、拆段／合段、保序 DP
assert fill_match("金額\0元，說明\0。", "金額1,000,000元，說明含逗號，測試。") == (["1,000,000", "含逗號，測試"], [])
assert fill_match("自\0年\0月起", "自114年3月起") == (["114", "3"], [])
assert fill_match("方式\0(由機關擇一)", "方式分期給付") == (["分期給付"], ["(由機關擇一)"])

# inline 不拆斷數字 token，且合併夾在改動間的極短虛字
pa, pb = parse("第一條 價金\n廠商應於15%範圍內給付，並負損害賠償之責。")[1], parse("第一條 價金\n廠商應於25%範圍內給付，並負損害賠償之責。")[1]
diff_num = [d for d in compare([pa], [pb])[0]["diff"] if d[0] == "change"]
assert diff_num == [["change", "15%", "25%"]], diff_num
pa2, pb2 = parse("第一條 責任\n甲方應賠償乙方之損失，並支付違約金。")[1], parse("第一條 責任\n甲方不負賠償之責，且免計違約金。")[1]
assert sum(1 for d in inline(pa2, pb2) if d[0] == "change") <= 2

# 條名微調（遲延履約 → 逾期罰則）：條內填空仍應配對成功且不誤標為「移動」
tpl_ren = parse("第十三條 遲延履約\n(一)逾期違約金每日依契約價金總額____‰計算。\n(二)逾期違約金以契約價金總額20%為上限。")
con_ren = parse("第十三條 逾期罰則\n(一)逾期違約金每日依契約價金總額1‰計算。\n(二)逾期違約金以契約價金總額20%為上限。")
ren_rows = [r for r in compare(tpl_ren, con_ren) if r["lb"]]
assert [r["status"] for r in ren_rows] == ["填空", "相同"], ren_rows
assert not any("移動" in n for r in ren_rows for n in r["notes"])

# 拆段（1-to-2）與合段（2-to-1）偵測
tpl_sp = parse("第一條 付款\n(一)機關應於驗收合格後十五日內給付價金。但因預算未完成立法程序者，不在此限。")
con_sp = parse("第一條 付款\n(一)機關應於驗收合格後十五日內給付價金。\n但因預算未完成立法程序者，不在此限。")
for x, y, word in ((tpl_sp, con_sp, "拆段"), (con_sp, tpl_sp, "合段")):
    got = [r for r in compare(x, y) if r["notes"]]
    assert [r["status"] for r in got] == ["相同"] and word in got[0]["notes"][0], got
# 只改分段不可標影響；分段同時改了字，仍要看得出改了什麼，而且只標真的改動
sp_text = "第一條 付款\n(一)機關應於驗收合格後十五日內給付價金。{}但因可歸責於廠商之事由者，逾期違約金之總額以契約價金總額{}為上限。"
one_p, two_p, two_mod = (parse(sp_text.format(*x)) for x in (("", "20%"), ("\n", "20%"), ("\n", "30%")))
for x, y in ((one_p, two_p), (two_p, one_p)):
    rep = report(x, y)
    assert {r["status"] for r in rep["rows"]} == {"相同"} and not any(r.get("judge") for r in rep["rows"]), rep["rows"]
for x, y, want in ((one_p, two_mod, "不利"), (two_mod, one_p, "有利")):
    got = [r for r in report(x, y)["rows"] if r["status"] != "相同"]
    assert [r["status"] for r in got] == ["修改"] and [j[0] for j in got[0]["judge"]] == [want], got
rep = report(one_p, two_p)  # 風險分類與判決提醒要涵蓋併進來的後半段
assert any(rep["rows"][n]["j2"] is not None for k in rep["risks"] if k["name"] == "違約金" for n in k["rows"])

# 填空處夾帶條文要算修改；單純的值（含千分位、日期、名稱、結尾句號）仍是填空
tpl_fill = parse("第一條 付款\n(一)廠商應於____日內完成。\n(二)契約價金新臺幣____元。\n(三)交付地點：____")
def fill_status(day="30", money="1,000,000", place="臺北市信義區，松高路1號。"):
    rows_ = compare(tpl_fill, parse(f"第一條 付款\n(一)廠商應於{day}日內完成。\n(二)契約價金新臺幣{money}元。\n(三)交付地點：{place}"))
    return [r["status"] for r in rows_ if r["la"]]
assert fill_status() == ["填空"] * 3
assert fill_status(place="機關指定之供應商倉庫") == ["填空"] * 3
assert fill_status(day="30日內完成，並應負一切損害賠償責任，且於5") == ["修改", "填空", "填空"]
assert fill_status(day="30日內完成且不得請求展延並於5") == ["修改", "填空", "填空"]
assert fill_status(place="機關指定地點。運費由廠商負擔") == ["填空", "填空", "修改"]
def stuffed(p):
    m = p["m"].replace("\0", "5,且廠商應負一切損害賠償責任並無償配合", 1)
    return {**p, "m": m, "text": m.replace("\0", "＿＿"), "key": m.replace("\0", "")}
missed = [p["m"] for p in A if "\0" in p["m"] and compare([p], [stuffed(p)])[0]["status"] == "填空"]
assert not missed, missed[:3]

# 同條相似多款保序 DP 不交叉錯配
tpl_ord = parse("第一條 付款\n(一)第一期於簽約後三十日內交付工作計畫書並給付價金百分之十。\n(二)第二期於期中審查通過後三十日內交付期中報告並給付價金百分之四十。\n(三)第三期於驗收合格後三十日內交付期末報告並給付價金百分之五十。")
con_ord = parse("第一條 付款\n(一)第一期於簽約後十五日內交付工作計畫書並給付價金百分之十。\n(二)第二期於期中審查通過後十五日內交付期中報告並給付價金百分之四十。\n(三)第三期於驗收合格後十五日內交付期末報告並給付價金百分之五十。")
ord_rows = [r for r in compare(tpl_ord, con_ord) if r["la"] and r["lb"]]
assert [(r["la"], r["lb"]) for r in ord_rows] == [("(一)", "(一)"), ("(二)", "(二)"), ("(三)", "(三)")], ord_rows

# judge 進階：單位換算（‰↔%、日曆天↔工作天、年↔月）、大寫／兩、多出無關數字 fallback、同段重複風險詞刪減
EXTRA_CASES = [
    ("逾期違約金每日依契約價金總額1‰計算。", "逾期違約金每日依契約價金總額1%計算。", "不利"),
    ("機關於接到請款單據後15日曆天內付款。", "機關於接到請款單據後15工作天內付款。", "不利"),
    ("本案保固期間為1年。", "本案保固期間為24月。", "不利"),
    ("複驗以兩次為限。", "複驗以壹次為限。", "不利"),
    ("機關於接到請款單據後15工作天內付款。", "機關於114年3月1日後，接到請款單據後30工作天內付款。", "不利"),
    ("廠商得申請複驗，必要時得申請複驗。", "廠商得申請複驗。", "不利"),
    ("機關應於1個月內付款。", "機關應於60日內付款。", "不利"),
    ("逾期違約金每日1‰。", "逾期違約金每日萬分之五十。", "不利"),
    ("逾期違約金每日萬分之五。", "逾期違約金每日萬分之七點五。", "不利"),
    ("逾期違約金每日新臺幣1,000元。", "逾期違約金每日新臺幣50,000元。", "不利"),
    ("每點扣款新臺幣貳仟元。", "每點扣款新臺幣1萬元。", "不利"),
]
for a, b, want in EXTRA_CASES:
    assert say(a, b) == {want}, (a, b, say(a, b))
    assert say(b, a) == {"有利"}, (b, a, say(b, a))
# 只是換單位或寫法，不算變動；規則不管的數字也不標
for a, b in (("保固期間1年。", "保固期間12個月。"), ("保固期間1年。", "保固期間365日。"), ("機關應於1個月內付款。", "機關應於30日內付款。"),
             ("逾期違約金每日1‰。", "逾期違約金每日萬分之十。"), ("逾期違約金每日新臺幣50,000元。", "逾期違約金每日新臺幣五萬元。"),
             ("逾期違約金每日新臺幣2,000元。", "逾期違約金每日新臺幣貳仟元。"), ("機關應於15日內付款，保固金3萬元。", "機關應於15日內付款，保固金5萬元。")):
    assert say(a, b) == say(b, a) == set(), (a, b, say(a, b))
assert "1,000元 → 50,000元" in judge("違約金1,000元", "違約金50,000元")[0][1]

# docx_text 解壓過大防護
import docx_text as _dt
old_lim = _dt.MAX_XML_BYTES
_dt.MAX_XML_BYTES = 50
try:
    docx_text(buf.getvalue())
    raise SystemExit("解壓過大沒有被擋下")
except ValueError:
    pass
finally:
    _dt.MAX_XML_BYTES = old_lim

# ── 以下對應 2026-12-31 code review 修正 ──
# 甲乙方對調：受託人、公司名含「和」、單純「甲方：公司」都要認得
swapped = parse("甲方：和平股份有限公司\n乙方：某機關\n第一條 費用\n(一)履約費用由甲方負擔。\n(二)其他事項依相關法令辦理。\n(三)本條未盡事宜依相關法令辦理之。\n")
fee_para = next(p for p in swapped if "履約費用" in p["m"])
assert fee_para["m"] == "履約費用由廠商負擔。", fee_para["m"]
for head in ("立契約書人：受託人：和平股份有限公司（以下簡稱甲方）\n委託人：某機關（以下簡稱乙方）",
             "立契約書人：廠商：和平股份有限公司（以下簡稱甲方）\n機關：某機關（以下簡稱乙方）"):
    assert parse(head + "\n甲方應給付價金。\n")[-1]["m"] == "廠商應給付價金。", head
assert parse("甲方：某某研究中心有限公司\n乙方：某機關\n甲方應給付價金。\n")[-1]["m"] == "廠商應給付價金。"
plain = parse("第一條 費用\n(一)履約費用由乙方負擔。\n(二)其他事項依相關法令辦理。\n(三)本條未盡事宜依相關法令辦理之。\n")
swapped_rows = report(plain, swapped)["rows"]
main_row = next(r for r in swapped_rows if "履約費用" in r["b"])
assert main_row["status"] == "相同" and not main_row.get("judge"), main_row

# 日期不是期限：付款日換月、保固起始年變動都不應判成天數變長／變短
assert judge("機關於114年3月15日付款。", "機關於114年4月1日付款。") == []
assert judge("保固期間自114年3月1日起為1年。", "保固期間自115年3月1日起為1年。") == []
assert judge("保固期間自114年3月1日起為1年。", "保固期間自114年3月1日起為2年。") == [["不利", "1年 → 2年：保固期變長"]]
assert judge("保固期間自民國一一四年三月一日起為1年。", "保固期間自民國一一五年三月一日起為1年。") == []
assert judge("保固期間自一一四年三月一日起為1年。", "保固期間自一一五年三月一日起為1年。") == []
assert judge("機關應於每月15日付款。", "機關應於每月20日付款。") == []
assert judge("付款日為每月15日。", "付款日為每月20日。") == []
assert judge("保固期間自114年起為1年。", "保固期間自115年起為1年。") == []

# 新增／刪除條款裡的數字也要標；方向要對
assert any(x[0] == "不利" and x[1] == "新增「5‰」：比率或上限提高" for x in judge("", "逾期違約金每日依契約價金總額5‰計算。"))
assert any(x[0] == "有利" and x[1].startswith("刪除「5‰」") for x in judge("逾期違約金每日依契約價金總額5‰計算。", ""))

# 填空值要跟填寫說明的預設值比較（5‰ vs 未載明者 1‰；1000元 vs 未載明者 500元）
tpl_fill = parse("第一條 付款\n(一)逾期違約金，每日依契約價金總額____‰(由機關於招標時載明比率；未載明者，為1‰)計算。\n(二)本條未盡事宜依相關法令辦理之。\n")
con_fill = parse("第一條 付款\n(一)逾期違約金，每日依契約價金總額5‰(由機關於招標時載明比率；未載明者，為1‰)計算。\n(二)本條未盡事宜依相關法令辦理之。\n")
fill_row = next(r for r in report(tpl_fill, con_fill)["rows"] if "5‰" in r["b"])
assert fill_row["status"] == "填空" and any(j[0] == "不利" and "1‰ → 5‰" in j[1] for j in fill_row.get("judge", [])), fill_row
tpl_money = parse("第一條 付款\n(一)每點扣款新臺幣____元（由機關於招標時載明，未載明者每點以新臺幣500元計）。\n(二)本條未盡事宜依相關法令辦理之。\n")
con_money = parse("第一條 付款\n(一)每點扣款新臺幣1,000元（由機關於招標時載明，未載明者每點以新臺幣500元計）。\n(二)本條未盡事宜依相關法令辦理之。\n")
money_row = next(r for r in report(tpl_money, con_money)["rows"] if "1,000元" in r["b"])
assert any(j[0] == "不利" and "500元 → 1,000元" in j[1] for j in money_row.get("judge", [])), money_row
# 日期欄位（年／月／日）不可拿「最後一日」當數字預設值
tpl_date = parse("第一條 保固\n(一)保固期間自____年__月__日起為1年（未載明者，為履約期限最後一日）。\n(二)本條未盡事宜依相關法令辦理之。\n")
con_date = parse("第一條 保固\n(一)保固期間自114年3月1日起為1年（未載明者，為履約期限最後一日）。\n(二)本條未盡事宜依相關法令辦理之。\n")
date_row = next(r for r in report(tpl_date, con_date)["rows"] if "保固期間" in r["b"])
assert not date_row.get("judge"), date_row

# 填空處的「廠商應……」是義務，不是單純填空
tpl_duty = parse("第一條 付款\n(一)履約期限：＿＿。\n(二)本條未盡事宜依相關法令辦理之。\n")
con_duty = parse("第一條 付款\n(一)履約期限：廠商應於簽約日起30日內完成。\n(二)本條未盡事宜依相關法令辦理之。\n")
duty_row = next(r for r in report(tpl_duty, con_duty)["rows"] if r["status"] != "相同")
assert duty_row["status"] == "修改" and "填空處多了條文" in duty_row["notes"], duty_row

# 整條互換、條號變更、失效的交叉引用
def S(*parts):
    return parse("\n".join(parts))

base_parts = (
    "第一條 付款\n(一)機關應於驗收後30日內付款。\n(二)本條未盡事宜依相關法令辦理之。\n",
    "第二條 保密\n(一)廠商對於所知悉之機密應予保密。\n(二)本條未盡事宜依相關法令辦理之。\n",
    "第三條 爭議\n(一)雙方涉訟時以臺灣臺北地方法院為管轄法院。\n(二)本條未盡事宜依相關法令辦理之。\n",
)
swap_parts = (base_parts[0], base_parts[2].replace("第三條", "第二條"), base_parts[1].replace("第二條", "第三條"))
st_swap = report(S(*base_parts), S(*swap_parts))["structure"]
assert {m["to"] for m in st_swap["moved"]} == {"第二條 爭議", "第三條 保密"}, st_swap
renum_parts = (base_parts[0], base_parts[1].replace("第二條", "第三條"), base_parts[2].replace("第三條", "第四條"))
st_renum = report(S(*base_parts), S(*renum_parts))["structure"]
assert {r["from_no"] for r in st_renum["renumbered"]} == {"第二條", "第三條"}, st_renum
ref_parts = (base_parts[0].replace("(二)本條", "(三)本契約第9條另有約定。\n(二)本條"),) + base_parts[1:]
st_ref = report(S(*base_parts), S(*ref_parts))["structure"]
assert any(x["ref"] == "本契約第9條" for x in st_ref["broken_refs"]), st_ref

# 1.／1.1 分條的結構與交叉引用；只有條號的標題；註腳不搶標題；短合約不誤切
num_sec = parse("1. 付款\n機關應於30日內付款。\n2. 保密\n廠商應保密，依本契約第2條辦理。\n3. 爭議\n雙方以臺北地院為管轄法院。\n")
assert structure(num_sec, num_sec)["broken_refs"] == [] and [p["sec"] for p in num_sec][0] == "1. 付款"
num_sec11 = parse("1.1 付款\n機關應於30日內付款。\n1.2 保密\n廠商應保密，依本契約第1.2條辦理。\n1.3 爭議\n雙方以臺北地院為管轄法院。\n")
assert structure(num_sec11, num_sec11)["broken_refs"] == []
short = parse("第一條 付款\n1. 廠商應開立發票。\n2. 機關應給付價金。\n3. 保固期為1年。\n第二條 其他\n1. 其他約定。\n")
assert list(dict.fromkeys(p["sec"] for p in short)) == ["第一條 付款", "第二條 其他"]
bare = parse("第一條 付款\n機關應付款。\n第二條 保密\n廠商應保密，依本契約第3條。\n第三條 爭議\n法院。\n第九條\n其他事項。\n")
assert "第九條" in {p["sec"] for p in bare} and structure(bare, bare)["broken_refs"] == []
foot = parse("第一條 付款\n機關應付款。\n第二條 保密\n廠商應保密。\n第三條 爭議\n法院。\n【註腳】\n第3條所稱期間\n其他註腳文字。\n")
assert any(p["sec"] == "【註腳】" and p["text"] == "所稱期間" and p["label"] == "第3條" for p in foot)

# 1→3 拆段要偵測成拆段，不是修改＋新增
split_tpl = "第一條 付款\n(一)機關應於驗收合格後十五日內給付價金。但因預算未完成立法程序者，不在此限。另廠商應檢附統一發票及相關文件請款。\n(二)本條未盡事宜依相關法令辦理之。\n"
split_con = "第一條 付款\n(一)機關應於驗收合格後十五日內給付價金。\n(二)但因預算未完成立法程序者，不在此限。\n(三)另廠商應檢附統一發票及相關文件請款。\n(四)本條未盡事宜依相關法令辦理之。\n"
split_row = next(r for r in compare(parse(split_tpl), parse(split_con)) if len(r["bj"]) == 3)
assert split_row["status"] == "相同" and any("拆段" in n for n in split_row["notes"]), split_row

# 標題的填寫說明被刪：應是刪去說明而不是刪除＋新增（真實範本有這情況）
def _tpl(prefix):
    return next((v for n, v in all_tpls.items() if n.startswith(prefix)), None)

old_tpl, new_tpl = _tpl("公共工程技術服務_1141230"), _tpl("公共工程技術服務_1150423")
if old_tpl and new_tpl:
    heading_row = next(r for r in compare(old_tpl, new_tpl) if r["sec"].startswith("第二條") and r["a"].startswith("履約標的"))
    assert heading_row["status"] == "填空" and any("刪去說明" in n for n in heading_row["notes"]), heading_row

# 畫面顯示保留原文標點、圈號；比對字串仍正規化
display = parse("第一條 付款\n(一)契約價金，新臺幣①元。\n")[1]
assert display["text"] == "契約價金，新臺幣①元。" and display["m"] == "契約價金,新臺幣1元。", display
display2 = parse("第一條 付款\n(一)契約價金，新臺幣②元，面積10㎡。\n")[1]
raw_diff = inline(display, display2)
assert any(d[0] == "change" and "①" in d[1] and "②" in d[2] and "㎡" in d[2] for d in raw_diff), raw_diff
blank_raw = parse("第一條 付款\n(一)其他：﹍﹍﹍﹍，新臺幣20元。\n")[1]
assert blank_raw["text"] == "其他：＿＿，新臺幣20元。", blank_raw["text"]
blank_diff = inline(blank_raw, parse("第一條 付款\n(一)其他：支票，新臺幣30元。\n")[1])
assert any(d[0] == "equal" and "，" in d[1] for d in blank_diff), blank_diff

# 條號有空白、「1.」「1.1」分條
for txt in ("第 1 條 付款\n(一)甲。\n第 2 條 期限\n(二)乙。\n第 3 條 其他\n(三)丙。\n",
            "1. 付款\n(一)甲。\n2. 期限\n(二)乙。\n3. 其他\n(三)丙。\n",
            "1.1 付款\n(一)甲。\n1.2 期限\n(二)乙。\n1.3 其他\n(三)丙。\n"):
    secs_n = list(dict.fromkeys(p["sec"] for p in parse(txt) if p["sec"] != "前言"))
    assert len(secs_n) >= 3, (txt, secs_n)

# 複合金額、半、週、季
assert any(x[3] == "money" and x[4] == 105000 for x in _amounts("新臺幣10萬5千元"))
assert judge("逾期違約金新臺幣10萬元。", "逾期違約金新臺幣10萬5千元。") == [["不利", "100,000元 → 105,000元：罰扣金額或上限提高"]]
assert judge("機關應於2週內付款。", "機關應於3週內付款。") == [["不利", "2週 → 3週：付款變慢"]]
assert any(x[4] == 182.5 for x in _amounts("半年")) and any(x[4] == 91.25 for x in _amounts("1季"))
assert any(x[4] == 14 for x in _amounts("兩週")) and any(x[4] == 10.5 for x in _amounts("一週半"))
assert any(x[4] == 10000000000 for x in _amounts("新臺幣10000000000元"))
assert judge("逾期違約金新臺幣10000000000元。", "逾期違約金新臺幣20000000000元。")[0][1].startswith("10,000,000,000元 → 20,000,000,000元")

# 勾選框重排不應誤報；新增選項要註明
assert checks("□甲□乙", "□乙□甲") == []
assert checks("□甲", "□甲□乙") == ["新增選項：乙"]
assert checks("付款方式:□其他:\x00(由機關載明)。", "付款方式:■其他:支票(由機關載明)。") == ["勾選：其他:支票(由機關載明)。"]
assert checks("■不限地域。□限地域:\x00。", "□不限地域。■限地域:台北市。") == ["取消勾選：不限地域。", "勾選：限地域:台北市。"]

# 填空夾帶條文時，重複段落仍要註記
dups_a = parse("第一條 付款\n(一)交付地點：＿＿。\n(二)本條未盡事宜依相關法令辦理之。\n第二條 其他\n(一)其他約定事項如下。\n")
dups_b = parse("第一條 付款\n(一)交付地點：機關指定處所，運費由廠商負擔。\n(二)本條未盡事宜依相關法令辦理之。\n第二條 其他\n(一)其他約定事項如下。\n(二)交付地點：機關指定處所，運費由廠商負擔。\n")
dups_row = next(r for r in compare(dups_a, dups_b) if r["status"] == "修改")
assert any(n.startswith("重複") for n in dups_row["notes"]), dups_row

# 註腳／尾註會附在最後一起比，頁首頁尾仍不列入
fn = io.BytesIO()
with zipfile.ZipFile(fn, "w") as z:
    z.writestr("word/document.xml", f"<w:document {NS}><w:body>{P(R('本文'))}</w:body></w:document>")
    z.writestr("word/footnotes.xml", f'<w:footnotes {NS}><w:footnote w:id="1">{P(R("註腳條文"))}</w:footnote></w:footnotes>')
    z.writestr("word/endnotes.xml", f'<w:endnotes {NS}><w:endnote w:id="1">{P(R("尾註條文"))}</w:endnote></w:endnotes>')
assert docx_text(fn.getvalue()).split("\n") == ["本文", "【註腳】", "註腳條文", "【尾註】", "尾註條文"]

# 單邊新增／刪除：上限條款與無基準期限不應反判或自相矛盾；純負擔數值仍應標示
assert [x[0] for x in judge("", "逾期違約金之總額，以契約價金總額之20%為上限。")] == ["有利"]
assert [x[0] for x in judge("逾期違約金之總額，以契約價金總額之20%為上限。", "")] == ["不利"]
assert judge("", "機關應於15日內付款。") == [] and judge("機關應於15日內付款。", "") == []
assert judge("", "應於2小時內通報機關。") == []
assert [x[0] for x in judge("", "複驗以1次為限。")] == ["不利"]
assert any(x[0] == "不利" and "3年" in x[1] for x in judge("", "保固期間為3年。"))

# 罰則與上限同句：只略過上限的數字，罰率仍要標；「無上限」不是上限
for t in ("逾期違約金每日5‰，上限20%。", "逾期違約金按日依契約價金總額千分之五計罰，上限為20%。", "逾期違約金每日5‰，總額以20%為上限。",
          "逾期違約金每日5‰且以20%為上限。", "逾期違約金以20%為上限，每日按5‰計罰。", "逾期違約金上限為20%且每日5‰。"):
    for x, y, eff, verb in (("", t, "不利", "新增"), (t, "", "有利", "刪除")):
        nums = [n for n in judge(x, y) if n[1].startswith(verb)]
        assert len(nums) == 1 and nums[0][0] == eff and "5‰" in nums[0][1], (t, nums)
assert any("5,000元" in x[1] for x in judge("", "逾期未改善每次罰款5,000元，累計無上限。"))
assert any("5‰" in x[1] for x in judge("", "違約金無上限每日5‰。"))

# judge_fills：說明內有空格、單一預設值不重複套到別的空格、不同單位預設值
t_note_b = parse("第一條 罰則\n(一)(其他____；未載明者，為1‰)逾期違約金，每日____‰計算。\n")[1]
c_note_keep = parse("第一條 罰則\n(一)(其他無；未載明者，為1‰)逾期違約金，每日5‰計算。\n")[1]
c_note_del = parse("第一條 罰則\n(一)逾期違約金，每日5‰計算。\n")[1]
assert judge_fills(t_note_b["m"], c_note_keep["m"]) == [["不利", "1‰ → 5‰：比率或上限提高"]]
assert judge_fills(t_note_b["m"], c_note_del["m"]) == [["不利", "1‰ → 5‰：比率或上限提高"]]
t_multi = parse("第一條 罰則\n(一)每人每日懲罰性違約金新臺幣____元(未載明者以新臺幣5,000元計)；其他：____(由機關載明)。\n")[1]
c_multi = parse("第一條 罰則\n(一)每人每日懲罰性違約金新臺幣5,000元(未載明者以新臺幣5,000元計)；其他：每件20,000元(由機關載明)。\n")[1]
assert judge_fills(t_multi["m"], c_multi["m"]) == []
t_ratio2 = parse("第一條 罰則\n(一)逾期違約金每日____‰(未載明者，為1‰)，上限____%。\n")[1]
c_ratio2 = parse("第一條 罰則\n(一)逾期違約金每日5‰(未載明者，為1‰)，上限20%。\n")[1]
assert judge_fills(t_ratio2["m"], c_ratio2["m"]) == [["不利", "1‰ → 5‰：比率或上限提高"]]

# 序數不是次數或期限長度
assert judge("廠商於第一次複驗不合格者。", "廠商於第二次複驗不合格者。") == []
assert judge("保固期第一年應免費維護。", "保固期第二年應免費維護。") == []
assert judge("廠商於第1次複驗不合格者。", "廠商於第2次複驗不合格者。") == []

for x, y in (("第12次", "第13次"), ("第十二次", "第十三次"), ("第二十次", "第三十次"), ("第九次", "第十次"), ("第十次", "第十一次")):
    assert judge(f"廠商於{x}複驗不合格者。", f"廠商於{y}複驗不合格者。") == [], (x, y)
assert judge("複驗以十二次為限。", "複驗以十三次為限。") and judge("複驗以12次為限。", "複驗以13次為限。")

# 失效引用：支援 1.1／之X 條號，且附件不冒充本文條號
s_11_bad = parse("1.1 付款\n機關應付款。\n1.2 保密\n廠商應依本契約第1.9條辦理。\n1.3 爭議\n法院。\n")
assert [x["ref"] for x in structure(s_11_bad, s_11_bad)["broken_refs"]] == ["本契約第1.9條"]
s_sub = parse("第一條 付款\n依本契約第1條之1與本契約第1條之2辦理。\n第一條之一 補充\n內容。\n")
assert [x["ref"] for x in structure(s_sub, s_sub)["broken_refs"]] == ["本契約第1條之2"]
# 「第5條之一般規定」「之二項事由」的「之一」「之二」不是條號
s_word = parse("第一條 付款\n依本契約第1條之一般規定、本契約第一條之二項事由、本契約第1條之十二款及本契約第9條之一般規定辦理。\n")
assert [x["ref"] for x in structure(s_word, s_word)["broken_refs"]] == ["本契約第9條"]
s_att = parse("第一條 付款\n依本契約第16條辦理。\n第二條 保密\n保密。\n第16條附件\n清單。\n")
assert [x["ref"] for x in structure(s_att, s_att)["broken_refs"]] == ["本契約第16條"]

# 萬分之大數不應出現科學記號
from compare import _arabic as _ar
assert "e+" not in _ar("逾期違約金萬分之10000000")

# docx_text：異常 w:sym 不應崩潰；startOverride 不互相覆寫共用 abstractNumId 的計數
sym_doc = io.BytesIO()
with zipfile.ZipFile(sym_doc, "w") as z:
    z.writestr("word/document.xml", f'<w:document {NS}><w:body><w:p><w:r><w:sym w:char="FFFFFF"/><w:t>正常</w:t></w:r></w:p></w:body></w:document>')
assert docx_text(sym_doc.getvalue()) == "正常"

num_iso = io.BytesIO()
P_num = lambda x, nid: f'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="{nid}"/></w:numPr></w:pPr>{R(x)}</w:p>'
with zipfile.ZipFile(num_iso, "w") as z:
    z.writestr("word/document.xml", f"<w:document {NS}><w:body>"
               + P_num("A1", 1) + P_num("B1", 2) + P_num("A2", 1) + P_num("B2", 2) + "</w:body></w:document>")
    z.writestr("word/numbering.xml", f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0">'
               + lv(0, "decimal", "%1.") + "</w:abstractNum>"
               '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
               '<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>'
               "</w:numbering>")
assert docx_text(num_iso.getvalue()).split("\n") == ["1. A1", "1. B1", "2. A2", "2. B2"]
# 第一項用指定起始值的清單、後面換成共用定義的清單（農業部契約的寫法）→ 接續編號
num_cont = io.BytesIO()
with zipfile.ZipFile(num_iso) as src, zipfile.ZipFile(num_cont, "w") as z:
    z.writestr("word/document.xml", f"<w:document {NS}><w:body>" + P_num("A1", 2) + P_num("A2", 1) + P_num("A3", 1) + "</w:body></w:document>")
    z.writestr("word/numbering.xml", src.read("word/numbering.xml"))
assert docx_text(num_cont.getvalue()).split("\n") == ["1. A1", "2. A2", "3. A3"]

# ── 借鏡 diffpdf-web：破折號正規化、Myers 差異演算法、對角線帶狀 DP ──
# 各種 Unicode 破折號與不可見軟連字號不應造成假差異
h_a = parse("第一條 期限\n(一)廠商應於20-22日內完成編號A-1合約交付作業。\n")
h_b = parse("第一條 期限\n(一)廠商應於20–22日內完成編號A—1合\u00ad約交付作業。\n")
assert all(r["status"] == "相同" for r in compare(h_a, h_b)) and "\u00ad" not in h_b[1]["text"]

# Myers 最短編輯距離不變量（覆蓋空序列、前後綴、插刪替換與 max_d 回退）
from compare import _myers_opcodes
for seq_a, seq_b in (([], []), ([], ["a"]), (["a"], []), (["a", "b"], ["a", "b"]),
                     (["X", "Y"], ["Z", "X", "W"]), (list("ABCABBA"), list("CBABAC")),
                     (["甲", "乙", "丙", "丁"], ["甲", "戊", "丙", "己", "丁"])):
    ops = _myers_opcodes(seq_a, seq_b)
    rec_a, rec_b = [], []
    for op, i1, i2, j1, j2 in ops:
        if op == "equal":
            assert seq_a[i1:i2] == seq_b[j1:j2], (seq_a, seq_b, ops)
        rec_a += seq_a[i1:i2]
        rec_b += seq_b[j1:j2]
    assert rec_a == seq_a and rec_b == seq_b, (seq_a, seq_b, ops)
assert _myers_opcodes(list("ABCDEFGH"), list("12345678"), max_d=4) == [("replace", 0, 8, 0, 8)]

# 對角線帶狀 DP：超長未對齊區間（170×185 > 25000 格）開頭插入 14 段且跨原中點拆段，仍全數正確對齊
long_a = ["第一條 條文"] + [f"({i})第{i}項採購履約交付項目規格說明與驗收標準條款，原訂期間為10日內完成。" for i in range(1, 171)]
long_b = (["第一條 條文"]
          + [f"(新{k})機關另行增訂之補充專案管理規定第{k}項。" for k in range(1, 15)]
          + [f"({i})第{i}項採購履約交付項目規格說明與驗收標準條款，原訂期間為15日內完成。" for i in range(1, 85)]
          + ["(85)第85項採購履約交付項目規格說明與驗收標準條款，", "原訂期間為10日內完成。"]
          + [f"({i})第{i}項採購履約交付項目規格說明與驗收標準條款，原訂期間為15日內完成。" for i in range(86, 171)])
long_rows = compare(parse("\n".join(long_a)), parse("\n".join(long_b)))
assert sum(r["status"] == "修改" for r in long_rows) == 169, collections.Counter(r["status"] for r in long_rows)
assert any(r["status"] == "相同" and len(r["bj"]) == 2 and "拆段" in r["notes"][0] for r in long_rows)
assert sum(r["status"] == "新增" for r in long_rows) == 14

# 文字型 PDF 清理（頁首頁尾、頁碼、跨頁斷行合併）與 DOCX vs PDF 跨格式比對
import tempfile as _tf
from pathlib import Path as _Path
from pdf_text import _extract_pages_python as _pt_pages, clean_pdf_pages, pdf_text

pdf_pages = [
    "勞務採購契約範本（114.12.31）\n第一條 付款\n(一)機關於接到廠商提出請款單據後十五工作天內給付契\n約價金，但有爭議者不在此限。\n(二)廠商應檢附統一發票及驗收紀錄辦理請款，逾期未提\n第 1 頁，共 3 頁",
    "勞務採購契約範本（114.12.31）\n出者應自行補正。\n第二條 保密\n(一)廠商對機密資料應予保密。\n第 2 頁，共 3 頁",
    "勞務採購契約範本（114.12.31）\n第三條 爭議\n(一)以臺灣臺北地方法院為管轄法院。\n第 3 頁，共 3 頁",
]
cleaned_pdf = clean_pdf_pages(pdf_pages)
docx_src = (
    "第一條 付款\n"
    "(一)機關於接到廠商提出請款單據後十五工作天內給付契約價金，但有爭議者不在此限。\n"
    "(二)廠商應檢附統一發票及驗收紀錄辦理請款，逾期未提出者應自行補正。\n"
    "第二條 保密\n"
    "(一)廠商對機密資料應予保密。\n"
    "第三條 爭議\n"
    "(一)以臺灣臺北地方法院為管轄法院。\n"
)
assert all(r["status"] == "相同" for r in compare(parse(docx_src), parse(cleaned_pdf))), compare(parse(docx_src), parse(cleaned_pdf))
# 多行頁首／頁尾逐行移除；讀不到文字的頁（含只剩頁首頁碼的掃描頁）要在原位置留下提醒
pdf_multi = clean_pdf_pages([
    f"勞務採購契約範本\n案號：A114-001\n第{c}條 條名{c}\n(一)第{c}條的內容應依規定辦理。\n機關名稱\n{n}" if c else f"勞務採購契約範本\n案號：A114-001\n機關名稱\n{n}"
    for n, c in enumerate(["一", "二", "", "", "三", "四", ""], 1)])
assert pdf_multi.split("\n") == [
    "第一條 條名一", "(一)第一條的內容應依規定辦理。", "第二條 條名二", "(一)第二條的內容應依規定辦理。",
    "【PDF讀取提醒】第3–4頁讀不到文字（可能是掃描頁或空白頁），沒有列入比對。",
    "第三條 條名三", "(一)第三條的內容應依規定辦理。", "第四條 條名四", "(一)第四條的內容應依規定辦理。",
    "【PDF讀取提醒】第7頁讀不到文字（可能是掃描頁或空白頁），沒有列入比對。"], pdf_multi
assert any(p["text"].startswith("【PDF讀取提醒】") for p in parse(pdf_multi))
# 引用的條號、附件剛好換行到行首要接回前一行；真正的條名、項次仍另起一段
W = "(一)廠商逾期未改善者，機關得依政府採購法施行細則及本契約所載各項規定，並參照"
for ref in ("第101條規定辦理。", "第101條之規定辦理。", "第5條至第8條辦理。", "第五條之一第2項辦理。", "第20條、第21條辦理。", "附件一所列項目辦理。"):
    assert clean_pdf_pages([f"第一條 付款\n{W}\n{ref}\n第二條 保密\n(一)保密。"]).split("\n")[1:3] == [W + ref, "第二條 保密"], ref
    assert W + ref in clean_pdf_pages([f"第一條 付款\n{W}", f"{ref}\n第二條 保密"]), ref
for head in ("第二條 規範及保密", "第二條 保密", "(二)規定如下。", "附件一 服務清單"):
    assert head in clean_pdf_pages([f"第一條 付款\n{W}\n{head}\n(一)保密。"]).split("\n"), head
assert "第二條 規定事項" in clean_pdf_pages([f"第一條 付款\n{W}辦理。\n第二條 規定事項\n(一)保密。"]).split("\n")
# 只限制列印／複製的 PDF 不用密碼就能開，不可誤報有密碼
import sys as _sys, types as _types
class _Reader:
    is_encrypted, need = True, ""
    def __init__(self, p): self.pages = [_types.SimpleNamespace(extract_text=lambda: "第一條 付款")]
    def decrypt(self, pw): return int(pw == self.need)
_old_mod = _sys.modules.get("pypdf")
_sys.modules["pypdf"] = _types.SimpleNamespace(PdfReader=_Reader)
try:
    assert _pt_pages(_Path("a.pdf")) == ["第一條 付款"]
    _Reader.need = "secret"
    try:
        _pt_pages(_Path("a.pdf"))
        raise SystemExit("需要密碼的 PDF 沒有被擋下")
    except ValueError as e:
        assert "密碼保護" in str(e)
finally:
    if _old_mod is None:
        del _sys.modules["pypdf"]
    else:
        _sys.modules["pypdf"] = _old_mod
# pdftotext 要用 -layout，否則空格欄位的段落會被拆散重排
import pdf_text as _pt
_old_run, _seen = _pt.subprocess.run, []
try:
    _pt.subprocess.run = lambda cmd, **k: (_seen.append(cmd), _pt.subprocess.CompletedProcess(cmd, 0, b"x\x0c", b""))[1]
    assert _pt._extract_pages_pdftotext(_Path("a.pdf"), "pdftotext") == ["x"] and "-layout" in _seen[0]
finally:
    _pt.subprocess.run = _old_run
try:
    clean_pdf_pages(["", "   \n"])
    raise SystemExit("全空白掃描 PDF 沒有被擋下")
except ValueError as e:
    assert "掃描圖片" in str(e)
with _tf.TemporaryDirectory() as _d:
    bad_pdf = _Path(_d) / "bad.pdf"
    bad_pdf.write_bytes(b"not a pdf")
    try:
        pdf_text(bad_pdf)
        raise SystemExit("壞掉的 PDF 沒有被擋下")
    except ValueError:
        pass

# 重點盤點：未填寫／未勾選欄位、關鍵數字與期限對照、外指文件清點
audit_tpl = parse(
    "第一條 履約標的\n"
    "(一)工作項目詳如需求說明書及附件一。\n"
    "第二條 付款期限\n"
    "(一)機關應於接到請款單據後15工作天內付款。\n"
    "第三條 保固\n"
    "(一)保固期間為____年（未載明者，為1年）。\n"
    "(二)保固保證金發還方式：\n"
    "□一次發還。\n"
    "□按比例分次發還。\n"
    "第四條 遲延履約\n"
    "(一)逾期違約金，每日依契約價金總額____‰（未載明者，為1‰）計算，以契約價金總額20%為上限。\n"
)
audit_con = parse(
    "第一條 履約標的\n"
    "(一)工作項目詳如需求說明書、服務建議書及附件一。\n"
    "第二條 付款期限\n"
    "(一)機關應於接到請款單據後30工作天內付款。\n"
    "第三條 保固\n"
    "(一)保固期間為____年（未載明者，為1年）。\n"
    "(二)保固保證金發還方式：\n"
    "□一次發還。\n"
    "□按比例分次發還。\n"
    "第四條 遲延履約\n"
    "(一)逾期違約金，每日依契約價金總額5‰（未載明者，為1‰）計算，以契約價金總額20%為上限。\n"
)
audit_rep = report(audit_tpl, audit_con)
assert any("尚有空白欄位" in u["kinds"] and "保固" in u["sec"] for u in audit_rep["unfilled"]), audit_rep["unfilled"]
assert any("勾選" in " ".join(u["kinds"]) and "保固" in u["sec"] for u in audit_rep["unfilled"]), audit_rep["unfilled"]
assert any(k["cat"] == "付款期限" and "15工作天" in k["a_vals"] and "30工作天" in k["b_vals"] for k in audit_rep["key_terms"]), audit_rep["key_terms"]
assert any(k["cat"] == "逾期違約金" and "預設 1‰" in k["a_vals"] and "5‰" in k["b_vals"] for k in audit_rep["key_terms"]), audit_rep["key_terms"]
assert any(k["cat"] == "保固期間" and k["blank"] for k in audit_rep["key_terms"]), audit_rep["key_terms"]
ext_docs = {e["doc"] for e in audit_rep["external_refs"]}
assert {"需求說明書／規格書", "服務建議書／工作計畫書", "契約附件／附表／附錄"} <= ext_docs, ext_docs

print("ok", dict(collections.Counter(r["status"] for r in rows)))
