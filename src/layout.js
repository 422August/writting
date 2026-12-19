/**
 * 學測國寫答題卷 — 排版與游標引擎
 * 官方規格：每面 38 行（由右至左 1..38）× 每行 22 格 = 836 格
 */

export const COLS = 38;
export const ROWS = 22;
export const MAX_CELLS = COLS * ROWS; // 836

// 標點避頭集合（不應出現在行首的標點符號）
export const NO_LINE_START_PUNCT = new Set([
  '，', '。', '、', '；', '：', '！', '？',
  '」', '』', '）', '】', '》', '〉', '”', '’',
  ',', '.', '!', '?', ';', ':', ')', ']', '}',
  '—', '…', '～', '·', '‧', '．', '﹐', '﹒',
]);

// 需要使用直排呈現的標點（搭配 writing-mode: vertical-rl 與 OpenType vert）
// 對於部分字體缺乏完整 vert 表的字元，提供明確的 Unicode 直排替代字元
export const VERTICAL_PUNCT_MAP = {
  '（': '︵',
  '）': '︶',
  '「': '﹁',
  '」': '﹂',
  '『': '﹃',
  '』': '﹄',
  '【': '︻',
  '】': '︼',
  '《': '︽',
  '》': '︾',
  '〈': '︿',
  '〉': '﹀',
  '—': '︱',
  '–': '︲',
  '―': '︱',
  '…': '︙',
  '(': '︵',
  ')': '︶',
  '[': '﹇',
  ']': '﹈',
  '{': '︷',
  '}': '︸',
  '～': '︴',
  '~': '︴',
  '：': '︓',
  '；': '︔',
};

// 需要靠右上角對齊的標點（台灣教育部標準直書點號）
export const TOP_RIGHT_PUNCT = new Set([
  '，', '。', '、', '．', '﹐', '﹒',
]);

// 靠上偏右的驚嘆號與問號（直立顯示）
export const UPRIGHT_PUNCT = new Set([
  '！', '？', '!', '?', '・', '‧', '·',
]);

// 需要靠右下的冒號與分號
export const COLON_PUNCT = new Set([
  '：', '；', '︓', '︔', ':', ';',
]);

// 半形字元判斷（英文字母、數字、常見半形符號）
export function isHalfWidth(ch) {
  if (!ch) return false;
  const code = ch.codePointAt(0);
  return code >= 0x21 && code <= 0x7e;
}

// 判斷是否為計入「純字數」的字元（排除空白與換行）
export function isCountableChar(ch) {
  return ch !== '\n' && ch !== '\r' && ch !== ' ' && ch !== '\u3000' && ch !== '\t';
}

// 判斷是否為標點（可用於「不含標點純文字數」統計）
export function isPunctuation(ch) {
  return /[\p{P}\p{S}]/u.test(ch);
}

/**
 * 取得字元在直排格內的渲染資訊
 */
export function getGlyphMeta(ch) {
  if (ch === '\u3000' || ch === ' ' || ch === '\t') {
    return { display: '', kind: 'space' };
  }
  if (VERTICAL_PUNCT_MAP[ch]) {
    const mapped = VERTICAL_PUNCT_MAP[ch];
    let kind = 'punct-vertical';
    if (COLON_PUNCT.has(ch)) kind = 'punct-colon';
    else if (ch === '—' || ch === '―' || ch === '–') kind = 'punct-dash';
    return { display: mapped, kind };
  }
  if (TOP_RIGHT_PUNCT.has(ch)) {
    return { display: ch, kind: 'punct-corner' };
  }
  if (UPRIGHT_PUNCT.has(ch)) {
    return { display: ch, kind: 'punct-upright' };
  }
  if (isHalfWidth(ch)) {
    return { display: ch, kind: 'ascii' };
  }
  return { display: ch, kind: 'cjk' };
}

/**
 * 將文字（含可選的組字中文字）排版至 38 × 22 的稿紙格子中。
 *
 * @param {string} text - 已確認文字
 * @param {object} options
 * @param {boolean} [options.kinshoku=false] - 是否啟用標點避頭（行末擠格）
 * @param {number} [options.cols=COLS]
 * @param {number} [options.rows=ROWS]
 * @param {object|null} [composition] - 組字狀態 { start, end, data }
 */
export function layoutText(text, options = {}, composition = null) {
  const cols = options.cols ?? COLS;
  const rows = options.rows ?? ROWS;
  const kinshoku = Boolean(options.kinshoku);
  const maxCells = cols * rows;

  // 建立包含組字字串的渲染序列，每一筆記錄其對應的原始來源狀態
  const tokens = [];
  if (composition && composition.data && composition.data.length > 0) {
    const start = Math.max(0, Math.min(composition.start, text.length));
    const end = Math.max(start, Math.min(composition.end, text.length));

    for (let i = 0; i < start; i++) {
      tokens.push({ ch: text[i], srcIndex: i, srcEnd: i + 1, composing: false });
    }
    for (let i = 0; i < composition.data.length; i++) {
      tokens.push({ ch: composition.data[i], srcIndex: start, srcEnd: start, composing: true, compOffset: i });
    }
    for (let i = end; i < text.length; i++) {
      tokens.push({ ch: text[i], srcIndex: i, srcEnd: i + 1, composing: false });
    }
  } else {
    for (let i = 0; i < text.length; i++) {
      tokens.push({ ch: text[i], srcIndex: i, srcEnd: i + 1, composing: false });
    }
  }

  // cellsMap key: `${col},${row}` -> { col, row, glyphs: [...] }
  const cells = [];
  const cellGrid = new Map();
  // 每個原始文字索引 position (0..text.length) 對應的游標位置 { col, row, overflow }
  const caretPositions = new Array(text.length + 1);
  // 紀錄每行最後一個有字符的索引與 row，供左右方向鍵與點擊空白處使用
  const colMeta = []; // colMeta[col] = { startIndex, endIndex, lastRow, isEmptyLine }

  const ensureCol = (c) => {
    if (!colMeta[c]) {
      colMeta[c] = { startIndex: null, endIndex: null, lastRow: -1, hasNewline: false };
    }
    return colMeta[c];
  };

  let col = 0;
  let row = 0;
  let lastPlacedCell = null;
  let overflowCount = 0;

  ensureCol(0).startIndex = 0;

  // 正規化 CRLF（遇到 \r 直接略過並對齊位置）
  for (let t = 0; t < tokens.length; t++) {
    const tok = tokens[t];
    const ch = tok.ch;

    // 紀錄原始索引開始時的游標位置
    if (!tok.composing && caretPositions[tok.srcIndex] === undefined) {
      caretPositions[tok.srcIndex] = {
        col,
        row,
        overflow: col >= cols,
      };
    }

    if (ch === '\r') {
      continue;
    }

    if (ch === '\n') {
      const meta = ensureCol(col);
      meta.hasNewline = true;
      meta.endIndex = tok.composing ? meta.endIndex : tok.srcIndex;
      col += 1;
      row = 0;
      lastPlacedCell = null;
      const nextMeta = ensureCol(col);
      if (!tok.composing && nextMeta.startIndex === null) {
        nextMeta.startIndex = tok.srcEnd;
      }
      continue;
    }

    // 標點避頭：若正要換到新行第 0 格，且為不可置於行首的標點，則擠入上一格右下／角隅
    if (
      kinshoku &&
      row === 0 &&
      col > 0 &&
      NO_LINE_START_PUNCT.has(ch) &&
      lastPlacedCell &&
      lastPlacedCell.row === rows - 1 &&
      !lastPlacedCell.hanging
    ) {
      lastPlacedCell.hanging = {
        ch,
        ...getGlyphMeta(ch),
        srcIndex: tok.srcIndex,
        srcEnd: tok.srcEnd,
        composing: tok.composing,
      };
      if (!tok.composing) {
        colMeta[lastPlacedCell.col].endIndex = tok.srcEnd;
      }
      continue;
    }

    // 建立一般格子
    const cell = {
      col,
      row,
      ch,
      ...getGlyphMeta(ch),
      srcIndex: tok.srcIndex,
      srcEnd: tok.srcEnd,
      composing: tok.composing,
      hanging: null,
      overflow: col >= cols,
    };

    if (col >= cols) {
      overflowCount += 1;
    } else {
      cells.push(cell);
      cellGrid.set(`${col},${row}`, cell);
    }

    const meta = ensureCol(col);
    if (!tok.composing && meta.startIndex === null) {
      meta.startIndex = tok.srcIndex;
    }
    meta.lastRow = row;
    if (!tok.composing) {
      meta.endIndex = tok.srcEnd;
    }

    lastPlacedCell = cell;
    row += 1;

    if (row >= rows) {
      col += 1;
      row = 0;
      const nextMeta = ensureCol(col);
      if (!tok.composing && nextMeta.startIndex === null) {
        nextMeta.startIndex = tok.srcEnd;
      }
    }
  }

  // 結尾游標位置 (text.length)
  caretPositions[text.length] = {
    col,
    row,
    overflow: col >= cols,
  };

  // 若有組字中字串，算出視覺上的組字結尾游標
  const compEndPos = composition && composition.data
    ? { col, row, overflow: col >= cols }
    : null;

  // 確保結尾欄位的 meta 完整
  const tailMeta = ensureCol(col);
  if (tailMeta.startIndex === null) tailMeta.startIndex = text.length;
  if (tailMeta.endIndex === null) tailMeta.endIndex = text.length;

  // 填補任何可能的未定義位置（例如 CRLF）
  for (let i = 0; i <= text.length; i++) {
    if (!caretPositions[i]) {
      caretPositions[i] = i > 0 ? { ...caretPositions[i - 1] } : { col: 0, row: 0, overflow: false };
    }
  }

  // 計算字數統計
  let totalCount = 0;     // 含標點（不含空白、換行）
  let hanCount = 0;       // 不含標點與空白
  let rawCellsUsed = 0;   // 已佔格數（以最終行與格推估）

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (isCountableChar(ch)) {
      totalCount += 1;
      if (!isPunctuation(ch)) {
        hanCount += 1;
      }
    }
  }

  if (text.length === 0) {
    rawCellsUsed = 0;
  } else {
    rawCellsUsed = col * rows + row;
  }

  // 使用中的總行數
  const usedCols = text.length === 0 ? 0 : Math.min(cols, (row === 0 && col > 0 && text.endsWith('\n')) ? col : col + 1);
  const actualCols = text.length === 0 ? 0 : ((row === 0 && col > 0 && text.endsWith('\n')) ? col : col + 1);

  return {
    cells,
    cellGrid,
    caretPositions,
    compEndPos,
    colMeta,
    overflowCount,
    totalCount,
    hanCount,
    rawCellsUsed: Math.min(rawCellsUsed, maxCells),
    absoluteCellsUsed: rawCellsUsed,
    usedCols,
    actualCols,
    maxCells,
  };
}

/**
 * 將點擊／拖曳的 (col, row) 對應回原始文字索引
 */
export function indexFromCell(col, row, text, layout) {
  const safeCol = Math.max(0, Math.min(COLS - 1, col));
  const safeRow = Math.max(0, Math.min(ROWS - 1, row));

  // 1. 直接命中已有字元的格子
  const cell = layout.cellGrid.get(`${safeCol},${safeRow}`);
  if (cell && !cell.composing) {
    return cell.srcIndex;
  }

  // 2. 命中某行中空白尾端（例如換行後的空位）
  const meta = layout.colMeta[safeCol];
  if (meta && meta.endIndex !== null) {
    if (safeRow > meta.lastRow) {
      return meta.endIndex;
    }
  }

  // 3. 若點在已寫文字的左方空白區，跳到全文結尾
  if (safeCol >= layout.actualCols) {
    return text.length;
  }

  // 4. 退而求其次找同欄或最近欄位結尾
  for (let c = safeCol; c >= 0; c--) {
    if (layout.colMeta[c] && layout.colMeta[c].endIndex !== null) {
      return layout.colMeta[c].endIndex;
    }
  }
  return 0;
}

/**
 * 依據直排書寫習慣計算方向鍵移動後的索引
 * direction: 'down' | 'up' | 'left' | 'right' | 'home' | 'end'
 */
export function moveVerticalIndex(text, currentIndex, direction, layout) {
  const pos = layout.caretPositions[currentIndex] || { col: 0, row: 0 };

  if (direction === 'down') {
    return Math.min(text.length, currentIndex + 1);
  }
  if (direction === 'up') {
    return Math.max(0, currentIndex - 1);
  }
  if (direction === 'left') {
    // 直排中往左移 = 下一行 (col + 1)，保持盡量相同 row
    const targetCol = pos.col + 1;
    if (targetCol >= layout.colMeta.length) return text.length;
    const cell = layout.cellGrid.get(`${targetCol},${pos.row}`);
    if (cell) return cell.srcIndex;
    const meta = layout.colMeta[targetCol];
    if (meta && meta.endIndex !== null) return meta.endIndex;
    return text.length;
  }
  if (direction === 'right') {
    // 直排中往右移 = 上一行 (col - 1)，保持盡量相同 row
    const targetCol = pos.col - 1;
    if (targetCol < 0) return 0;
    const cell = layout.cellGrid.get(`${targetCol},${pos.row}`);
    if (cell) return cell.srcIndex;
    const meta = layout.colMeta[targetCol];
    if (meta && meta.endIndex !== null) return meta.endIndex;
    return 0;
  }
  if (direction === 'home') {
    // 回到目前行首
    const meta = layout.colMeta[pos.col];
    if (meta && meta.startIndex !== null) return meta.startIndex;
    return 0;
  }
  if (direction === 'end') {
    // 移到目前行尾
    const meta = layout.colMeta[pos.col];
    if (meta && meta.endIndex !== null) return meta.endIndex;
    return text.length;
  }
  return currentIndex;
}
