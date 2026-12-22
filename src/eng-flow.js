/**
 * 英文作文自動換行與跨頁流轉引擎（第 3 頁 20 行 → 第 4 頁 22 行）
 * 使用隱藏 DOM 量測鏡像，確保斷行結果與瀏覽器實際顯示完全一致，
 * 並供列印時輸出獨立的向量紅線行（避免 <textarea> 在列印預覽中斷線、錯位或裁字）。
 */

export const ENG_P3_MAX_LINES = 20;
export const ENG_P4_MAX_LINES = 22;
// 官方 A3 英文答題卷單欄內文寬度：.eng-frame (511px) - 左右 padding (12px * 2) = 487px
export const ENG_A3_CONTENT_WIDTH = 487;

let measureEl = null;

function ensureMeasureEl() {
  if (measureEl && document.body.contains(measureEl)) return measureEl;
  const el = document.createElement('div');
  el.setAttribute('aria-hidden', 'true');
  el.style.position = 'fixed';
  el.style.left = '-99999px';
  el.style.top = '0';
  el.style.visibility = 'hidden';
  el.style.pointerEvents = 'none';
  el.style.whiteSpace = 'pre-wrap';
  el.style.wordWrap = 'break-word';
  el.style.overflowWrap = 'break-word';
  el.style.boxSizing = 'border-box';
  el.style.margin = '0';
  el.style.border = 'none';
  document.body.appendChild(el);
  measureEl = el;
  return el;
}

function syncMeasureStyle(ta, fixedContentWidth = null) {
  const cs = window.getComputedStyle(ta);
  const el = ensureMeasureEl();
  // 與 textarea 內文寬度完全一致（扣除左右 padding 與可能存在的垂直捲軸寬度）
  const padL = parseFloat(cs.paddingLeft) || 0;
  const padR = parseFloat(cs.paddingRight) || 0;
  const contentWidth = fixedContentWidth
    ? fixedContentWidth
    : Math.max(100, ta.clientWidth - padL - padR);

  el.style.width = `${contentWidth}px`;
  el.style.padding = '0';
  el.style.fontFamily = cs.fontFamily;
  el.style.fontSize = fixedContentWidth ? getDesktopEngFontSize() : cs.fontSize;
  el.style.fontWeight = cs.fontWeight;
  el.style.fontStyle = cs.fontStyle;
  el.style.letterSpacing = cs.letterSpacing;
  el.style.lineHeight = cs.lineHeight;
  el.style.tabSize = cs.tabSize || '4';
  return el;
}

function getDesktopEngFontSize() {
  const font = document.body?.dataset?.font;
  if (font === 'kai') return '18px';
  if (font === 'serif') return '15.8px';
  if (font === 'sans') return '15.2px';
  return '16.5px';
}

/**
 * 將一段文字依照 textarea 的實際寬度與字體切分成瀏覽器顯示的每一行。
 * 回傳 [{ text: string, start: number, end: number }]
 * 其中 start / end 為對應原始字串的 UTF-16 索引。
 */
export function wrapTextToVisualLines(text, ta, fixedContentWidth = null) {
  if (!text) return [];
  const el = syncMeasureStyle(ta, fixedContentWidth);

  // 逐段處理（保留硬換行 \n 與空白行）
  const paragraphs = text.split('\n');
  const visualLines = [];
  let offset = 0;

  for (let p = 0; p < paragraphs.length; p++) {
    const para = paragraphs[p];

    if (para.length === 0) {
      visualLines.push({ text: '', start: offset, end: offset });
      offset += 1; // \n
      continue;
    }

    el.textContent = para;
    const textNode = el.firstChild;
    if (!textNode) {
      visualLines.push({ text: '', start: offset, end: offset });
      offset += para.length + 1;
      continue;
    }

    const range = document.createRange();
    let lineStart = 0;
    let prevTop = null;

    // 為了效能與正確性，偵測每個字元（或空白後邊界）所在的 clientRect top
    // 英文段落通常在 500–2500 字元以內，單次量測 < 1.5ms
    for (let i = 0; i < para.length; i++) {
      range.setStart(textNode, i);
      range.setEnd(textNode, i + 1);
      const rects = range.getClientRects();
      if (!rects || rects.length === 0) continue;
      const top = Math.round(rects[0].top);

      if (prevTop === null) {
        prevTop = top;
      } else if (top > prevTop + 4) {
        // 偵測到軟換行：注意若 i 停在空白字元，將其歸於行尾
        const lineText = para.slice(lineStart, i);
        visualLines.push({
          text: lineText,
          start: offset + lineStart,
          end: offset + i,
        });
        lineStart = i;
        prevTop = top;
      }
    }

    // 收尾此段最後一行
    visualLines.push({
      text: para.slice(lineStart),
      start: offset + lineStart,
      end: offset + para.length,
    });

    offset += para.length + 1; // +1 for \n
  }

  el.textContent = '';
  return visualLines;
}

/**
 * 檢查第 3 頁文字是否超出 20 行；若有超出，回傳分割點索引 splitIndex。
 * 不超出則回傳 null。
 */
export function findP3OverflowSplit(p3Text, taP3, maxLines = ENG_P3_MAX_LINES, fixedContentWidth = null) {
  const lines = wrapTextToVisualLines(p3Text, taP3, fixedContentWidth);
  if (lines.length <= maxLines) return null;

  // 若剛好只是尾端有一個空行且總行數 = maxLines + 1，於換行處切開
  const splitLine = lines[maxLines];
  let splitIndex = splitLine.start;

  // 避免把換行符號前的硬換行留在 p4 開頭造成多餘空行：
  // 若 p3Text[splitIndex - 1] === '\n'，保留原換行意圖（p3 移除尾端 \n，p4 從下一段開始）
  const headRaw = p3Text.slice(0, splitIndex);
  const tail = p3Text.slice(splitIndex);

  const brokeAtHardNewline = headRaw.endsWith('\n');
  const head = brokeAtHardNewline ? headRaw.slice(0, -1) : headRaw;

  return {
    splitIndex,
    head,
    tail,
    brokeAtHardNewline,
  };
}

/**
 * 建立供列印用的雙頁視覺行資料（自動將第 3 頁超出 20 行的內容順移至第 4 頁，保證不裁字）。
 */
export function buildEnglishPrintPages(p3Text, p4Text, taP3, taP4, fixedContentWidth = null) {
  const lines3 = wrapTextToVisualLines(p3Text, taP3, fixedContentWidth);
  const p3Lines = lines3.slice(0, ENG_P3_MAX_LINES).map((l) => l.text);
  const overflowFromP3 = lines3.slice(ENG_P3_MAX_LINES).map((l) => l.text);

  // 若第 3 頁尾端剛好是軟換行溢出的文字，接續到第 4 頁前方；否則直接獨立接第 4 頁
  const p4LinesRaw = wrapTextToVisualLines(p4Text, taP4, fixedContentWidth).map((l) => l.text);
  const combinedP4 = [...overflowFromP3, ...p4LinesRaw];

  const p4Lines = combinedP4.slice(0, ENG_P4_MAX_LINES);
  const overflowCount = Math.max(0, combinedP4.length - ENG_P4_MAX_LINES);

  return {
    p3Lines,
    p4Lines,
    totalVisualLines: lines3.length + p4LinesRaw.length,
    overflowCount,
  };
}
