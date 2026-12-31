// 網頁版文字型 PDF 抽文字（只在使用者加入 .pdf 時才動態載入 pdf.js；不影響 .docx 載入速度）。
// 預設優先載入本地 vendor/pdfjs/，不存在才從 jsDelivr 載入固定版本（見 README）。
const PDFJS_VER = '4.10.38';
const PDFJS_CDN = `https://cdn.jsdelivr.net/npm/pdfjs-dist@${PDFJS_VER}`;
const SCALE = 1.5;

const CJK = '\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}';
const CJK_START_RE = new RegExp(`^[${CJK}]`, 'u');
const CJK_END_RE = new RegExp(`[${CJK}]$`, 'u');

// 條號、項次、附件、核取方塊開頭：換行後不可誤併入前一段
const LABEL_START_RE = new RegExp(
  '^\\s*(?:[□■☐▢◻✓✔☑☒]\\s*)?(?:'
  + '第\\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\\d]+\\s*條|'
  + '[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾]+[、.]|'
  + '[（(][零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\\d]+[）)]|'
  + '\\d+(?:\\.\\d+)+\\.?\\s|'
  + '\\d{1,2}[.、](?!\\d)|'
  + '【\\d+】|'
  + '(?:附件|附錄|附表))'
);

// 引用的條號、附件剛好換行到行首（「…依採購法／第101條規定辦理」）是接續前一行，不是條名
const REF_CONT_RE = /^\s*(?:第\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+\s*條(?:\s*之\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+)?|(?:附件|附錄|附表)\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]*)\s*(?:第\s*[零一二三四五六七八九十百壹貳參肆伍陸柒捌玖拾\d]+\s*[項款目]|之?規定(?!事項)|所[定列稱載]|[及與或等至、，,。；;）)]|辦理|約定(?!事項)|但書)/;
/** 這一行是否另起一段；prevOpen 表示前一行寫滿且句子未完。 */
const isNewPara = (text, prevOpen) => LABEL_START_RE.test(text) && !(prevOpen && REF_CONT_RE.test(text));

// 台灣公文／政府契約常見獨立頁碼行
const PAGE_NUM_RE = /^(?:第\s*\d+\s*頁(?:\s*[,，/／]\s*共\s*\d+\s*頁)?|共\s*\d+\s*頁\s*[,，/／]?\s*第\s*\d+\s*頁|[-–—－]\s*\d+\s*[-–—－]|\d+\s*[/／]\s*\d+|page\s+\d+(?:\s+of\s+\d+)?|p\.?\s*\d+)$/i;
const PURE_NUM_RE = /^\d{1,4}$/;
const MAX_EDGE_LINES = 5;
const END_PUNCT_RE = /[。：:;；！？!?]$/;

/** CJK 友善串接：中文字相鄰不插空白，英文／數字詞間補一個空白。 */
export function joinText(a, b) {
  if (!a) return b || '';
  if (!b) return a;
  if (/\s$/.test(a) || /^\s/.test(b) || CJK_END_RE.test(a) || CJK_START_RE.test(b)) {
    return a + b;
  }
  return a + ' ' + b;
}

/** 判斷單行是否為獨立頁碼（純數字僅在頁面上下緣 12% 才視為頁碼）。 */
export function isPageNumberLine(text, yRatio = 0.5) {
  const t = String(text ?? '').trim();
  if (!t) return true;
  if (PAGE_NUM_RE.test(t)) return true;
  if ((yRatio <= 0.12 || yRatio >= 0.88) && PURE_NUM_RE.test(t)) return true;
  return false;
}

function headerFooterKey(text) {
  if (LABEL_START_RE.test(text)) return ''; // 條號、項次開頭的是條文，不算頁首頁尾
  return String(text ?? '').normalize('NFKC').replace(/[\s\d零一二三四五六七八九十百]+/g, '').trim();
}

/**
 * 將單頁具視覺座標的文字項目（x, y 向下遞增, w, h, str）聚合成由上而下的視覺行。
 * 只略過落在頁面外的文字；頁首頁尾留給跨頁重複偵測處理，避免漏掉窄邊界 PDF 的條文。
 */
export function itemsToPageLines(rawItems, pageWidth, pageHeight) {
  const items = rawItems
    .filter(it => it.str && it.str.trim())
    .filter(it => {
      const cy = it.y - (it.h || 12) / 2;
      return cy >= 0 && cy <= pageHeight;
    });
  if (!items.length) return [];

  items.sort((a, b) => (Math.abs(a.y - b.y) > Math.min(a.h, b.h) / 2 ? a.y - b.y : a.x - b.x));
  const lines = [];
  for (const it of items) {
    const prev = lines.at(-1);
    if (prev && Math.abs(prev.y - it.y) <= Math.min(prev.h, it.h) / 2) {
      // 有些 PDF 把「18」存成兩個字，緊鄰時不可補空白，否則會認不出頁碼
      const gap = it.x - prev.right > prev.h * 0.15 || prev.spaced || /^\s/.test(it.str);
      prev.text = gap ? joinText(prev.text, it.str.trim()) : prev.text + it.str.trim();
      prev.spaced = /\s$/.test(it.str);
      prev.right = Math.max(prev.right, it.x + it.w);
      prev.left = Math.min(prev.left, it.x);
    } else {
      lines.push({
        text: it.str.trim(),
        y: it.y,
        h: it.h || 12,
        left: it.x,
        right: it.x + it.w,
        spaced: /\s$/.test(it.str),
        yRatio: pageHeight > 0 ? it.y / pageHeight : 0.5,
      });
    }
  }
  return lines;
}

/**
 * 從多頁視覺行組出契約純文字：
 * 1. 偵測並移除 ≥3 頁重複出現的頂部頁首／底部頁尾（可多行）與獨立頁碼行；
 * 2. 依右緣寬度與行距合併頁內與跨頁自動換行（不跨越條號／項次開頭）；
 * 3. 回報有文字頁數與讀不到文字（疑似掃描）的頁數，並在原位置留下提醒。
 */
export function pagesLinesToText(pagesLines) {
  const totalPages = pagesLines.length;
  const textPages = pagesLines.filter(ls => ls.length > 0).length;
  if (!textPages) {
    throw new Error('讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）');
  }

  // 跨頁重複頁首／頁尾偵測：可能有好幾行，由外往內一次移一行，每頁上下緣最多各移一個頁碼
  const repMin = Math.max(3, Math.ceil(textPages * 0.5));
  const work = pagesLines.map(ls => ls.slice());
  const numbered = new Set();
  for (let pass = 0; pass < MAX_EDGE_LINES; pass++) {
    let changed = false;
    for (const edge of [0, -1]) {
      const inEdge = l => l && (edge ? l.yRatio >= 0.8 : l.yRatio <= 0.2);
      const drop = ls => { edge ? ls.pop() : ls.shift(); changed = true; };
      const counts = new Map();
      work.forEach((ls, n) => {
        const l = ls.at(edge);
        if (inEdge(l) && !numbered.has(`${n},${edge}`) && isPageNumberLine(l.text, l.yRatio)) {
          drop(ls);
          numbered.add(`${n},${edge}`);
        }
        const k = inEdge(ls.at(edge)) && headerFooterKey(ls.at(edge).text);
        if (k) counts.set(k, (counts.get(k) || 0) + 1);
      });
      for (const ls of work) {
        if (inEdge(ls.at(edge)) && counts.get(headerFooterKey(ls.at(edge).text)) >= repMin) drop(ls);
      }
    }
    if (!changed) break;
  }
  const cleanedPages = work.map(ls => ls.filter(l => !isPageNumberLine(l.text, l.yRatio)));
  const emptyPages = cleanedPages.filter(ls => !ls.length).length;
  if (emptyPages === totalPages) {
    throw new Error('讀不到文字（這份 PDF 可能是掃描圖片，目前只支援文字型 PDF）');
  }

  const paras = [];
  let prevPageEndedOpen = false;

  for (const [n, lines] of cleanedPages.entries()) {
    if (!lines.length) {
      prevPageEndedOpen = false;
      if (!n || cleanedPages[n - 1].length) { // 連續讀不到的頁合成一則提醒
        const next = cleanedPages.findIndex((ls, k) => k > n && ls.length), end = next < 0 ? totalPages : next;
        paras.push(`【PDF讀取提醒】第${end > n + 1 ? `${n + 1}–${end}` : end}頁讀不到文字（可能是掃描頁或空白頁），沒有列入比對。`);
      }
      continue;
    }
    let maxRight = 0;
    for (const l of lines) if (l.right > maxRight) maxRight = l.right;

    let prev = null;
    for (let idx = 0; idx < lines.length; idx++) {
      const l = lines[idx];
      if (idx === 0) {
        if (prevPageEndedOpen && paras.length && !isNewPara(l.text, true)) {
          paras[paras.length - 1] = joinText(paras.at(-1), l.text);
        } else {
          paras.push(l.text);
        }
      } else {
        const nearRight = prev.right >= maxRight - prev.h * 2.2;
        const smallGap = (l.y - prev.y) < prev.h * 2.4;
        const prevOpen = !END_PUNCT_RE.test(prev.text);
        if (!isNewPara(l.text, prevOpen && nearRight) && smallGap && nearRight && (prevOpen || prev.right >= maxRight - prev.h * 1.2)) {
          paras[paras.length - 1] = joinText(paras.at(-1), l.text);
        } else {
          paras.push(l.text);
        }
      }
      prev = l;
    }
    prevPageEndedOpen = Boolean(prev && prev.right >= maxRight - prev.h * 2.2 && !END_PUNCT_RE.test(prev.text));
  }

  const text = paras.join('\n').trim();
  return { text, totalPages, textPages: totalPages - emptyPages, emptyPages };
}

let pdfjsPromise;
async function loadPdfjs() {
  if (pdfjsPromise) return pdfjsPromise;
  pdfjsPromise = (async () => {
    let pdfjs, base;
    try {
      [pdfjs, globalThis.pdfjsWorker] = await Promise.all([
        import('./vendor/pdfjs/pdf.min.mjs'),
        import('./vendor/pdfjs/pdf.worker.min.mjs'),
      ]);
      base = new URL('./vendor/pdfjs/', import.meta.url).href;
    } catch {
      [pdfjs, globalThis.pdfjsWorker] = await Promise.all([
        import(`${PDFJS_CDN}/build/pdf.min.mjs`),
        import(`${PDFJS_CDN}/build/pdf.worker.min.mjs`),
      ]);
      base = `${PDFJS_CDN}/`;
    }
    return { pdfjs, cMapUrl: `${base}cmaps/` };
  })().catch(e => {
    pdfjsPromise = null;
    throw new Error('PDF 讀取程式載入失敗，請確認 vendor/pdfjs 檔案完整，或網路可連到 cdn.jsdelivr.net 後重試。');
  });
  return pdfjsPromise;
}

/**
 * 讀取瀏覽器端文字型 PDF 二進位內容 → `{ text, totalPages, textPages, emptyPages }`。
 */
export async function extractPdfText(arrayBuffer) {
  const { pdfjs, cMapUrl } = await loadPdfjs();
  let doc;
  try {
    const task = pdfjs.getDocument({
      data: new Uint8Array(arrayBuffer),
      cMapUrl,
      cMapPacked: true,
      useSystemFonts: true,
      verbosity: 0,
    });
    doc = await task.promise;
  } catch (e) {
    if (e?.name === 'PasswordException') {
      throw new Error('這份 PDF 有密碼保護，請先解除密碼後再加入');
    }
    throw new Error('檔案損壞、有密碼，或不是真正的 .pdf');
  }

  try {
    const pagesLines = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      try {
        const vp = page.getViewport({ scale: SCALE });
        const content = await page.getTextContent();
        const items = content.items
          .filter(it => it.str && it.str.trim())
          .map(it => {
            const tx = pdfjs.Util.transform(vp.transform, it.transform);
            return {
              str: it.str,
              x: tx[4],
              y: tx[5],
              h: Math.hypot(tx[2], tx[3]) || 12,
              w: it.width * SCALE,
            };
          });
        pagesLines.push(itemsToPageLines(items, vp.width, vp.height));
      } finally {
        page.cleanup?.();
      }
    }
    return pagesLinesToText(pagesLines);
  } finally {
    await doc.destroy().catch(() => {});
  }
}
