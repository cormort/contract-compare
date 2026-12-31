// node --test test_pdf_text.mjs — 檢查瀏覽器版文字型 PDF 抽字、頁首頁尾過濾、斷行合併與掃描頁偵測。
import assert from 'node:assert/strict';
import test from 'node:test';
import {
  isPageNumberLine,
  itemsToPageLines,
  joinText,
  pagesLinesToText,
} from './pdf_text.js';

test('joinText keeps CJK tight and inserts spaces between Latin tokens', () => {
  assert.equal(joinText('第一條', '履約標的'), '第一條履約標的');
  assert.equal(joinText('Article', '1'), 'Article 1');
  assert.equal(joinText('符合', 'ISO'), '符合ISO');
  assert.equal(joinText('ISO', '27001'), 'ISO 27001');
});

test('isPageNumberLine detects Taiwan and English page numbers', () => {
  for (const s of ['第 1 頁，共 15 頁', '第3頁/共10頁', '共 8 頁 第 2 頁', '- 4 -', '— 12 —', '3 / 20', 'Page 2 of 9']) {
    assert.equal(isPageNumberLine(s, 0.5), true, s);
  }
  assert.equal(isPageNumberLine('5', 0.95), true);
  assert.equal(isPageNumberLine('5', 0.5), false);
  assert.equal(isPageNumberLine('第一條 付款', 0.1), false);
});

test('itemsToPageLines sorts visually and keeps text near the page edges', () => {
  const H = 1000;
  const W = 700;
  const items = [
    { str: '極端頁首', x: 50, y: 20, w: 80, h: 12 },        // 邊界很窄的 PDF 內文可能在這裡，不可丟掉
    { str: '履約標的', x: 140, y: 150, w: 80, h: 14 },
    { str: '第一條', x: 50, y: 151, w: 70, h: 14 },          // same visual line, earlier x
    { str: '(一)廠商應交付報告。', x: 50, y: 180, w: 200, h: 14 },
    { str: '極端頁尾', x: 300, y: 990, w: 80, h: 12 },       
    { str: '頁外裁切標記', x: 50, y: 1030, w: 80, h: 12 }
  ];
  const lines = itemsToPageLines(items, W, H);
  assert.deepEqual(lines.map(l => l.text), ['極端頁首', '第一條履約標的', '(一)廠商應交付報告。', '極端頁尾']);
});

test('pagesLinesToText removes repeated running headers/footers and merges wrapped lines without merging new labels', () => {
  const mk = (text, y, right = 560, yRatio = y / 1000) => ({ text, y, h: 14, left: 50, right, yRatio });
  const pages = [
    [
      mk('勞務採購契約範本（114.12.31）', 80, 320, 0.08),
      mk('第一條 付款', 150, 180),
      mk('(一)機關於接到廠商提出請款單據後十五工作天內給付契', 180, 560),
      mk('約價金，但有爭議者不在此限。', 202, 340),
      mk('(二)廠商應檢附統一發票及驗收紀錄辦理請款，逾期未提', 240, 560),
      mk('第 1 頁，共 3 頁', 920, 380, 0.92),
    ],
    [
      mk('勞務採購契約範本（114.12.31）', 80, 320, 0.08),
      mk('出者應自行補正。', 150, 260),
      mk('第二條 保密', 200, 180),
      mk('(一)廠商對機密資料應予保密。', 230, 320),
      mk('第 2 頁，共 3 頁', 920, 380, 0.92),
    ],
    [
      mk('勞務採購契約範本（114.12.31）', 80, 320, 0.08),
      mk('第三條 爭議', 150, 180),
      mk('(一)以臺灣臺北地方法院為管轄法院。', 180, 360),
      mk('第 3 頁，共 3 頁', 920, 380, 0.92),
    ],
  ];
  const res = pagesLinesToText(pages);
  assert.equal(res.totalPages, 3);
  assert.equal(res.textPages, 3);
  assert.equal(res.emptyPages, 0);
  assert.deepEqual(res.text.split('\n'), [
    '第一條 付款',
    '(一)機關於接到廠商提出請款單據後十五工作天內給付契約價金，但有爭議者不在此限。',
    '(二)廠商應檢附統一發票及驗收紀錄辦理請款，逾期未提出者應自行補正。',
    '第二條 保密',
    '(一)廠商對機密資料應予保密。',
    '第三條 爭議',
    '(一)以臺灣臺北地方法院為管轄法院。',
  ]);
});

test('pagesLinesToText rejects fully scanned PDFs and tolerates partial scanned pages', () => {
  assert.throws(() => pagesLinesToText([[], []]), /掃描圖片/);
  const mk = (text, y) => ({ text, y, h: 14, left: 50, right: 300, yRatio: y / 1000 });
  const partial = pagesLinesToText([[mk('第一條 付款', 150), mk('廠商應於30日內交付。', 180)], []]);
  assert.equal(partial.textPages, 1);
  assert.equal(partial.emptyPages, 1);
  assert.match(partial.text, /廠商應於30日內交付/);
});

test('itemsToPageLines only inserts a space where there is a real gap', () => {
  const it = (str, x, w) => ({ str, x, y: 500, w, h: 12 });
  const line = items => itemsToPageLines(items, 700, 1000)[0].text;
  assert.equal(line([it('1', 300, 6), it('8', 306, 6)]), '18');
  assert.equal(line([it('ISO', 50, 20), it('27001', 74, 30)]), 'ISO 27001');
  assert.equal(line([it('ISO ', 50, 24), it('27001', 74, 30)]), 'ISO 27001');
});

test('pagesLinesToText strips multi-line running headers and reports unreadable pages in place', () => {
  const mk = (text, y) => ({ text, y, h: 12, left: 50, right: 300, yRatio: y / 1000 });
  const page = (n, body) => [mk('勞務採購契約範本', 60), mk('案號：A114-001', 80), ...body.map((t, i) => mk(t, 300 + i * 30)), mk('機關名稱', 930), mk(String(n), 950)];
  const res = pagesLinesToText([page(1, ['第一條 付款', '廠商應交付。']), page(2, []), [], page(4, ['第二條 保密']), page(5, ['第三條 爭議'])]);
  assert.deepEqual(res.text.split('\n'), ['第一條 付款', '廠商應交付。',
    '【PDF讀取提醒】第2–3頁讀不到文字（可能是掃描頁或空白頁），沒有列入比對。', '第二條 保密', '第三條 爭議']);
  assert.equal(res.emptyPages, 2);
  assert.equal(res.textPages, 3);
  // 每頁都以條號開頭時，去掉數字後相同，也不可當成頁首刪掉
  const heads = pagesLinesToText(['一', '二', '三'].map((c, i) => [mk(`第${c}條 其他`, 60), mk(`內容${'甲乙丙'[i]}。`, 300)]));
  assert.equal(heads.text.split('\n').length, 6);
  assert.throws(() => pagesLinesToText([1, 2, 3].map(n => page(n, []))), /掃描圖片/);
});

test('wrapped references are joined back, real headings are not', () => {
  const mk = (text, y, right) => ({ text, y, h: 12, left: 50, right, yRatio: y / 1000 });
  const open = '(一)機關得依政府採購法施行細則及本契約所載各項規定，並參照';
  const run = second => pagesLinesToText([[mk(open, 300, 560), mk(second, 320, 300)]]).text.split('\n');
  for (const ref of ['第101條規定辦理。', '第101條之規定辦理。', '第5條至第8條辦理。', '第五條之一第2項辦理。', '第20條、第21條辦理。', '附件一所列項目辦理。']) {
    assert.deepEqual(run(ref), [open + ref]);
    assert.deepEqual(pagesLinesToText([[mk(open, 900, 560)], [mk(ref, 300, 300)]]).text, open + ref);
  }
  for (const head of ['第二條 規範及保密', '第二條 保密', '(二)規定如下。', '附件一 服務清單']) assert.deepEqual(run(head), [open, head]);
});
