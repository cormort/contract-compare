// 直接取出 index.html 裡的函式測試：公司紅線、釋疑鍵、去識別化（名稱均為虛構）
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const html = fs.readFileSync(new URL('./index.html', import.meta.url), 'utf8');
const src = html.slice(html.indexOf('const REDLINE_KEY='), html.indexOf('// 本機版（app.py）走 HTTP'));
const page = new Function(`const store={'contract-compare:redact':'1'};
const localStorage={getItem:k=>store[k]??null,setItem:(k,v)=>{store[k]=v},removeItem:k=>{delete store[k]}};
const isPdfNote=()=>false, $=()=>({value:'x'}), bar=()=>{}, draw=()=>{}, document={};
${src}
return {store,extractNumsForUnit,cmpOp,evalRedlines,keyRows,rowKey,redactText};`)();
const row = (sec, b, a = '') => ({ sec, a, b, lb: '', notes: [] });

test('數字紅線會換算單位、認全形，且不把上限與填寫說明當成超標', () => {
  const over = (b, unit, val) => page.extractNumsForUnit(b, unit).some(([v]) => page.cmpOp(v, '>', val));
  for (const [b, u, v] of [
    ['逾期違約金按日計罰2‰', '‰', 1], ['逾期違約金每日0.2%', '‰', 1], ['逾期違約金每日千分之２', '‰', 1],
    ['逾期違約金每日百分之零點二', '‰', 1], ['懲罰性違約金20％', '%', 10], ['懲罰性違約金２０%', '%', 10],
    ['付款45工作天內', '日', 30], ['付款二個月內', '日', 30], ['保固期24個月', '年', 1], ['保固期二年', '年', 1],
    ['罰款壹佰貳拾萬元', '元', 1000000], ['罰款150萬元', '元', 1000000],
  ]) assert.ok(over(b, u, v), b);
  for (const [b, u, v] of [
    ['逾期違約金每日1‰，以契約價金總額20%為上限', '‰', 1], ['逾期違約金每日0.1%', '‰', 1],
    ['逾期違約金每日千分之一，上限為百分之二十', '‰', 1],
    ['付款（由機關載明；未載明者，為45日）20日', '日', 30], ['付款1個月內', '日', 30],
    ['保固期12個月', '年', 1], ['114年度付款', '日', 30], ['付款自民國114年5月起', '日', 30], ['第45日付款', '日', 30], ['未滿1年者依比例付款', '日', 30],
  ]) assert.ok(!over(b, u, v), b);
});

test('同條開頭相同的段落各有自己的釋疑鍵，第一段沿用舊鍵', () => {
  const R = [1, 2, 3].map(() => row('第十條 保險', '每一個人體傷或死亡：＿＿元。'));
  const old = page.rowKey(R[0]);
  page.keyRows(R);
  assert.equal(page.rowKey(R[0]), old);
  assert.equal(new Set(R.map(page.rowKey)).size, 3);
});

test('去識別化遮蔽各種寫法的名稱', () => {
  const body = '由範例檢驗股份有限公司辦理測試局業務';
  for (const heads of [
    ['立契約書人：測試局（以下簡稱機關）及範例檢驗股份有限公司（以下簡稱廠商）'],
    ['招標機關（以下簡稱機關）：測試局', '得標廠商（以下簡稱廠商）：範例檢驗股份有限公司'],
    ['招標機關 測試局 （以下簡稱機關）及得標廠商 範例檢驗股份有限公司 （以下簡稱廠商）'],
    ['甲方：測試局', '乙方：範例檢驗股份有限公司'],
  ]) {
    const R = [...heads.map(h => row('前言', h)), row('第三條', body)];
    for (const r of R) assert.doesNotMatch(page.redactText(r.b, R), /測試局|範例檢驗/, heads[0]);
  }
  const R = [row('附件', '代表人：王小明'), row('附件', '聯絡人：陳大文電話：02-23456789'), row('第八條', '由王小明與陳大文負責')];
  for (const r of R) assert.doesNotMatch(page.redactText(r.b, R), /王小明|陳大文/);
  const R2 = [row('前言', '乙方：Ａ＆Ｂ科技股份有限公司'), row('第三條', '由Ａ＆Ｂ科技股份有限公司負責')];
  for (const r of R2) assert.doesNotMatch(page.redactText(r.b, R2), /Ａ|Ｂ|A&B|科技/);
  page.store['contract-compare:redact-names'] = '範驗、小測';
  assert.doesNotMatch(page.redactText('範驗與小測辦理', []), /範驗|小測/);
});

test('去識別化遮蔽個資與金額，保留比率與期限', () => {
  for (const s of ['新臺幣1,234,567元', '總額為1,234,567元整', '新臺幣（下同）1,234,567元', 'NT$1,234,567', '總價 １，２３４，５６７ 元',
    '總價：1,234,567', '統一編號（12345678）', '營利事業統一編號 １２３４５６７８', '電話：(02)2345-6789', '電話：（０２）２３４５－６７８９', '02-23456789#123',
    '手機0912-345-678', '帳號為012345678901', '帳號：0123-456-789012', '身分證A123456789號', '新竹市光復路二段101號', '臺北市中正區濟南路一段4號'])
    assert.doesNotMatch(page.redactText(s, []), /\d{2}/, s);
  assert.doesNotMatch(page.redactText('新臺幣壹佰貳拾萬元整', []), /[壹貳]/);
  for (const s of ['違約金20%、期限15日', '每日千分之一', '第十三條第2款，1‰', '＿＿元', '新臺幣＿＿萬元整', '工程技字第0920012345號令', '114年12月31日'])
    assert.equal(page.redactText(s, []), s);
});
