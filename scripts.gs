/**
 * Google Slides：補中英空格 + 依字元類型套用字體
 * 中文：Noto Sans TC；英數：Inter
 */

/** 綁定在簡報中使用：重新整理後會出現選單 */
function onOpen() {
  SlidesApp.getUi()
    .createMenu('一鍵排版')
    .addItem('中英字體調整+半形空白', 'fixSlidesSpacingAndFonts')
    .addToUi();
}

/** 容器綁定：一鍵處理目前這份簡報（補空格 + 套用字體） */
function fixSlidesSpacingAndFonts() {
  processAllTextRanges_(tr => {
    addCjkLatinSpaces_(tr);
    applyFontsToTextRange_(tr, 'Noto Sans TC', 'Inter');
  });
  try { 
    SlidesApp.getUi().alert('完成：已補中英空格並套用字體。'); 
  } catch (e) {
    console.log('無法顯示 UI 訊息：' + e);
  }
}

/** 核心處理（無 UI） */
function runOnPresentation_(pres) {
  pres.getSlides().forEach(slide => {
    slide.getPageElements().forEach(el => handlePageElement_(el, tr => {
      addCjkLatinSpaces_(tr);
      applyFontsToTextRange_(tr, 'Noto Sans TC', 'Inter');
    }));
  });
}

/** 走訪簡報中所有可編輯的文字（文字方塊、表格儲存格、群組內文字） */
function processAllTextRanges_(fn) {
  const pres = SlidesApp.getActivePresentation();
  pres.getSlides().forEach(slide => {
    slide.getPageElements().forEach(el => handlePageElement_(el, fn));
  });
}

function handlePageElement_(el, fn) {
  const pe = SlidesApp.PageElementType;
  const type = el.getPageElementType();
  if (type === pe.SHAPE) {
    const tr = el.asShape().getText();
    if (tr) fn(tr);
  } else if (type === pe.TABLE) {
    const table = el.asTable();
    for (let r = 0; r < table.getNumRows(); r++) {
      for (let c = 0; c < table.getNumColumns(); c++) {
        const tr = table.getCell(r, c).getText();
        if (tr) fn(tr);
      }
    }
  } else if (type === pe.GROUP) {
    el.asGroup().getChildren().forEach(child => handlePageElement_(child, fn));
  }
}

/** 
 * 在 CJK 與英數之間補半形空格（只在「沒有空格」時插入，不做壓縮）
 * 改為從後往前插入，避免索引偏移問題
 */
function addCjkLatinSpaces_(tr) {
  const original = tr.asString();
  if (!original) return;

  // 從後往前插入，避免索引偏移問題
  for (let i = original.length - 2; i >= 0; i--) {
    const a = original[i];
    const b = original[i + 1];
    if (needsSpaceBetween_(a, b)) {
      tr.insertText(i + 1, ' ');
    }
  }
}

/** 
 * 將 CJK 區段設為 cjkFont，英數區段設為 latinFont（保留其他符號原樣）
 * 加入詳細的錯誤記錄
 */
function applyFontsToTextRange_(tr, cjkFont, latinFont) {
  const s = tr.asString();
  if (!s) return;

  let i = 0;
  while (i < s.length) {
    const kind = charKind_(s[i]);
    let j = i + 1;
    while (j < s.length && charKind_(s[j]) === kind) j++;

    try {
      if (kind === 'CJK') {
        console.log(`設定 CJK 字體：索引 ${i}-${j-1}，文字="${s.substring(i, j)}"`);
        tr.getRange(i, j).getTextStyle().setFontFamily(cjkFont);
      } else if (kind === 'LATIN') {
        console.log(`設定 LATIN 字體：索引 ${i}-${j-1}，文字="${s.substring(i, j)}"`);
        tr.getRange(i, j).getTextStyle().setFontFamily(latinFont);
      }
    } catch (e) {
      console.error(`無法設定字體：${e.message}，索引 ${i}-${j-1}，文字="${s.substring(i, j)}"`);
    }
    i = j;
  }
}

/** 是否需要在 a 與 b 之間插入空格（CJK↔LATIN 或 LATIN↔CJK；換行不插） */
function needsSpaceBetween_(a, b) {
  if (a === '\r' || a === '\n' || b === '\r' || b === '\n') return false;
  const ka = charKind_(a);
  const kb = charKind_(b);
  return (ka === 'CJK' && kb === 'LATIN') || (ka === 'LATIN' && kb === 'CJK');
}

/** 
 * 字元分類：CJK / LATIN / OTHER
 * 擴充支援日文假名和更多 CJK 字元範圍
 */
function charKind_(ch) {
  const cp = ch.codePointAt(0);
  
  // CJK 字元（含日文假名）
  const isCJK =
    (cp >= 0x3040 && cp <= 0x309F) ||  // 平假名
    (cp >= 0x30A0 && cp <= 0x30FF) ||  // 片假名
    (cp >= 0x3400 && cp <= 0x4DBF) ||  // CJK 擴展 A
    (cp >= 0x4E00 && cp <= 0x9FFF) ||  // 基本漢字
    (cp >= 0xF900 && cp <= 0xFAFF) ||  // 相容表意
    (cp >= 0x20000 && cp <= 0x2A6DF);  // CJK 擴展 B
  if (isCJK) return 'CJK';

  // 英數字（含阿拉伯數字）
  const isLatin =
    (cp >= 0x0030 && cp <= 0x0039) ||  // 0-9
    (cp >= 0x0041 && cp <= 0x005A) ||  // A-Z
    (cp >= 0x0061 && cp <= 0x007A);    // a-z
  if (isLatin) return 'LATIN';

  return 'OTHER';
}