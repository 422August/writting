import {
  COLS,
  ROWS,
  MAX_CELLS,
  layoutText,
  indexFromCell,
  moveVerticalIndex,
} from './layout.js';
import { SAMPLE_FRONT, SAMPLE_BACK, SAMPLE_ENG_P3, SAMPLE_ENG_P4 } from './samples.js';
import {
  ENG_P3_MAX_LINES,
  ENG_P4_MAX_LINES,
  ENG_A3_CONTENT_WIDTH,
  findP3OverflowSplit,
  buildEnglishPrintPages,
} from './eng-flow.js';

const STORAGE_KEY = 'gsat_writing_sheet_v1';
const EXAM_SECONDS_ZH = 90 * 60;  // 學測國寫考試時間 90 分鐘
const EXAM_SECONDS_EN = 100 * 60; // 學測英文考試時間 100 分鐘
const ENG_INDENT = '    ';        // 英文段落縮排 4 個空白

const QUICK_PUNCT = [
  '，', '。', '、', '；', '：', '？',
  '！', '「', '」', '『', '』', '（',
  '）', '《', '》', '〈', '〉', '【',
  '】', '——', '……', '～', '‧', '\u3000',
];

const SHEET_W = 1190;
const SHEET_H = 842;
const GRID_W = 1048;
const GRID_H = 623;
const CELL_W = GRID_W / COLS;
const CELL_H = GRID_H / ROWS;

// ============================================================================
// 狀態
// ============================================================================
const defaultState = {
  mode: 'zh', // 'zh' | 'en'
  activeSheet: 'front',
  activeEngPage: 'p3',
  sheets: {
    front: '',
    back: '',
  },
  english: {
    p3: '',
    p4: '',
  },
  year: '114',
  signature: '',
  candidateNo: '10040114',
  candidateName: '練習考生',
  prefs: {
    font: 'kai',
    ink: 'black',
    kinshoku: true,
    autoIndent: false,
    showGuides: false,
    showEngGuides: true,
    spellcheck: false,
    zoomMode: 'fit', // 'fit' | 'manual'
    manualZoom: 1,
  },
};

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return structuredClone(defaultState);
    const parsed = JSON.parse(raw);
    return {
      ...structuredClone(defaultState),
      ...parsed,
      mode: parsed?.mode === 'en' ? 'en' : 'zh',
      activeEngPage: parsed?.activeEngPage === 'p4' ? 'p4' : 'p3',
      sheets: {
        front: typeof parsed?.sheets?.front === 'string' ? parsed.sheets.front : '',
        back: typeof parsed?.sheets?.back === 'string' ? parsed.sheets.back : '',
      },
      english: {
        p3: typeof parsed?.english?.p3 === 'string' ? parsed.english.p3 : '',
        p4: typeof parsed?.english?.p4 === 'string' ? parsed.english.p4 : '',
      },
      prefs: {
        ...defaultState.prefs,
        ...(parsed?.prefs || {}),
      },
    };
  } catch {
    return structuredClone(defaultState);
  }
}

const state = loadState();
const layouts = { front: null, back: null };

let isComposing = false;
let compositionData = '';
let compositionRange = { start: 0, end: 0 };
let isDragging = false;
let dragAnchorIndex = 0;
let touchTap = null;
let mobileView = 'edit'; // 'edit' | 'sheet'（僅手機 ≤768px 國寫模式生效）
let mobileComposing = false;
let saveTimer = null;
let toastTimer = null;

function isMobileLayout() {
  return window.matchMedia('(max-width: 768px)').matches;
}

function isCoarsePointer() {
  return window.matchMedia('(pointer: coarse)').matches;
}

// 計時器狀態
function examSecondsForMode(mode = state.mode) {
  return mode === 'en' ? EXAM_SECONDS_EN : EXAM_SECONDS_ZH;
}

let remainingSec = examSecondsForMode();
let timerRunning = false;
let timerInterval = null;

// ============================================================================
// DOM 快取
// ============================================================================
const imeInput = document.getElementById('ime-input');
const deskScroller = document.getElementById('desk-scroller');
const tabFront = document.getElementById('tab-front');
const tabBack = document.getElementById('tab-back');
const countFront = document.getElementById('count-front');
const countBack = document.getElementById('count-back');
const stageFront = document.getElementById('stage-front');
const stageBack = document.getElementById('stage-back');

// 英文模式 DOM
const stageEng = document.getElementById('stage-eng');
const tabEngP3 = document.getElementById('tab-eng-p3');
const tabEngP4 = document.getElementById('tab-eng-p4');
const countEngP3 = document.getElementById('count-eng-p3');
const countEngP4 = document.getElementById('count-eng-p4');
const engInputP3 = document.getElementById('eng-input-p3');
const engInputP4 = document.getElementById('eng-input-p4');
const engPrintP3 = document.getElementById('eng-print-p3');
const engPrintP4 = document.getElementById('eng-print-p4');
const engOverflowP3 = document.getElementById('eng-overflow-p3');
const engOverflowP4 = document.getElementById('eng-overflow-p4');
const btnEngIndent = document.getElementById('btn-eng-indent');
const btnSpellcheck = document.getElementById('btn-spellcheck');
const btnEngGuides = document.getElementById('btn-eng-guides');

const statCells = document.getElementById('stat-cells');
const statChars = document.getElementById('stat-chars');
const statCursor = document.getElementById('stat-cursor');
const statWarn = document.getElementById('stat-warn');
const saveIndicator = document.getElementById('save-indicator');

const btnIndent = document.getElementById('btn-indent');
const btnNewline = document.getElementById('btn-newline');
const btnPunct = document.getElementById('btn-punct');
const punctPopover = document.getElementById('punct-popover');
const punctGrid = document.getElementById('punct-grid');
const btnKinshoku = document.getElementById('btn-kinshoku');
const btnAutoIndent = document.getElementById('btn-auto-indent');
const btnGuides = document.getElementById('btn-guides');
const btnPrint = document.getElementById('btn-print');
const btnMore = document.getElementById('btn-more');
const morePopover = document.getElementById('more-popover');
const selectYear = document.getElementById('select-year');

const btnTimerToggle = document.getElementById('btn-timer-toggle');
const btnTimerReset = document.getElementById('btn-timer-reset');
const timerPill = document.getElementById('timer-pill');
const timerDisplay = document.getElementById('timer-display');
const iconTimerPlay = document.getElementById('icon-timer-play');
const iconTimerPause = document.getElementById('icon-timer-pause');

const btnZoomOut = document.getElementById('btn-zoom-out');
const btnZoomIn = document.getElementById('btn-zoom-in');
const btnZoomFit = document.getElementById('btn-zoom-fit');

const sigField = document.getElementById('sig-field');
const sigValue = document.getElementById('sig-value');
const barcodeBox = document.getElementById('barcode-box');
const candidateNoEl = document.getElementById('candidate-no');
const candidateNameEl = document.getElementById('candidate-name');

const metaDialog = document.getElementById('meta-dialog');
const metaDialogTitle = document.getElementById('meta-dialog-title');
const metaDialogForm = document.getElementById('meta-dialog-form');
const metaDialogCancel = document.getElementById('meta-dialog-cancel');
const fieldSigWrap = document.getElementById('field-sig-wrap');
const fieldNoWrap = document.getElementById('field-no-wrap');
const fieldNameWrap = document.getElementById('field-name-wrap');
const inputSignature = document.getElementById('input-signature');
const inputCandNo = document.getElementById('input-cand-no');
const inputCandName = document.getElementById('input-cand-name');

const toastEl = document.getElementById('toast');

// 手機版專用 DOM
const mobileZhInput = document.getElementById('mobile-zh-input');
const mobilePaperTitle = document.getElementById('mobile-paper-title');
const mobilePaperCap = document.getElementById('mobile-paper-cap');
const mobileCapFill = document.getElementById('mobile-cap-fill');
const mobileZhOverflow = document.getElementById('mobile-zh-overflow');
const btnMobilePreviewSheet = document.getElementById('btn-mobile-preview-sheet');

const mBtnIndent = document.getElementById('m-btn-indent');
const mBtnNewline = document.getElementById('m-btn-newline');
const mBtnPunct = document.getElementById('m-btn-punct');
const mBtnEngIndent = document.getElementById('m-btn-eng-indent');
const mBtnEngNewline = document.getElementById('m-btn-eng-newline');
const mBtnSpellcheck = document.getElementById('m-btn-spellcheck');
const mBtnEngGuides = document.getElementById('m-btn-eng-guides');
const mBtnHideKb = document.getElementById('m-btn-hide-kb');

const sheetBackdrop = document.getElementById('sheet-backdrop');
const punctCloseBtn = document.getElementById('punct-close-btn');
const mobileSettingsSheet = document.getElementById('mobile-settings-sheet');
const msheetCloseBtn = document.getElementById('msheet-close-btn');

const mSetKinshoku = document.getElementById('m-set-kinshoku');
const mSetAutoIndent = document.getElementById('m-set-auto-indent');
const mSetGuides = document.getElementById('m-set-guides');
const mSetEngGuides = document.getElementById('m-set-eng-guides');
const mSetSpellcheck = document.getElementById('m-set-spellcheck');
const mSelectYear = document.getElementById('m-select-year');

const mActSig = document.getElementById('m-act-sig');
const mActBarcode = document.getElementById('m-act-barcode');
const mActLoadSample = document.getElementById('m-act-load-sample');
const mActCopy = document.getElementById('m-act-copy');
const mActExportTxt = document.getElementById('m-act-export-txt');
const mActPrint = document.getElementById('m-act-print');
const mActClear = document.getElementById('m-act-clear');

function sheetEls(side) {
  return {
    stage: side === 'front' ? stageFront : stageBack,
    viewport: document.querySelector(`[data-grid-viewport="${side}"]`),
    selectionLayer: document.querySelector(`[data-selection-layer="${side}"]`),
    glyphLayer: document.querySelector(`[data-glyph-layer="${side}"]`),
    caretEl: document.querySelector(`[data-caret="${side}"]`),
    overflowBadge: document.querySelector(`[data-overflow-badge="${side}"]`),
    guideLayer: document.querySelector(`[data-guide-layer="${side}"]`),
  };
}

// ============================================================================
// 初始化固定版面（欄號 1..38、行號 5/10/15/20、參考線、標點盤）
// ============================================================================
function buildStaticRulers() {
  for (const side of ['front', 'back']) {
    const colContainers = document.querySelectorAll(`[data-col-nums="${side}"]`);
    colContainers.forEach((container) => {
      const frag = document.createDocumentFragment();
      for (let c = 1; c <= COLS; c++) {
        const el = document.createElement('span');
        el.className = 'col-num';
        el.textContent = String(c);
        frag.appendChild(el);
      }
      container.replaceChildren(frag);
    });

    const rowContainers = document.querySelectorAll(`[data-row-nums="${side}"]`);
    rowContainers.forEach((container) => {
      const frag = document.createDocumentFragment();
      for (const r of [5, 10, 15, 20]) {
        const el = document.createElement('span');
        el.className = 'row-num';
        el.style.top = `${(r - 1) * CELL_H}px`;
        el.textContent = String(r);
        frag.appendChild(el);
      }
      container.replaceChildren(frag);
    });
  }

  // 第一大題參考線：第 4 行（問題一常見 80 字 / 4 行）與第 23 行（續寫 19 行上限）
  const frontGuide = document.querySelector('[data-guide-layer="front"]');
  const markers = [
    { afterCol: 4, label: '問題(一) 4行' },
    { afterCol: 23, label: '問題(二) +19行' },
  ];
  markers.forEach((m) => {
    const line = document.createElement('div');
    line.className = 'guide-marker';
    // 由右算起 afterCol 行的左邊緣
    line.style.right = `${m.afterCol * CELL_W}px`;
    const tag = document.createElement('span');
    tag.className = 'guide-tag';
    tag.textContent = m.label;
    line.appendChild(tag);
    frontGuide.appendChild(line);
  });

  // 英文作文左側行號與紅線橫格圖層（第 3 頁：1–20、第 4 頁：21–42）
  const p3Nums = document.querySelector('[data-eng-linenums="p3"]');
  const p3Rules = document.querySelector('[data-eng-rules="p3"]');
  if (p3Nums) {
    const f3 = document.createDocumentFragment();
    for (let i = 1; i <= 20; i++) {
      const el = document.createElement('span');
      el.className = 'eng-line-num';
      el.textContent = String(i);
      f3.appendChild(el);
    }
    p3Nums.replaceChildren(f3);
  }
  if (p3Rules) {
    const r3 = document.createDocumentFragment();
    for (let i = 1; i <= 20; i++) {
      const row = document.createElement('div');
      row.className = 'eng-rule-row';
      r3.appendChild(row);
    }
    p3Rules.replaceChildren(r3);
  }
  const p4Nums = document.querySelector('[data-eng-linenums="p4"]');
  const p4Rules = document.querySelector('[data-eng-rules="p4"]');
  if (p4Nums) {
    const f4 = document.createDocumentFragment();
    for (let i = 21; i <= 42; i++) {
      const el = document.createElement('span');
      el.className = 'eng-line-num';
      el.textContent = String(i);
      f4.appendChild(el);
    }
    p4Nums.replaceChildren(f4);
  }
  if (p4Rules) {
    const r4 = document.createDocumentFragment();
    for (let i = 21; i <= 42; i++) {
      const row = document.createElement('div');
      row.className = 'eng-rule-row';
      r4.appendChild(row);
    }
    p4Rules.replaceChildren(r4);
  }

  // 全形標點符號盤
  const pFrag = document.createDocumentFragment();
  QUICK_PUNCT.forEach((sym) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'punct-key';
    btn.textContent = sym === '\u3000' ? '□' : sym;
    btn.title = sym === '\u3000' ? '全形空白（一格）' : `插入「${sym}」`;
    btn.addEventListener('pointerdown', (e) => {
      e.preventDefault(); // 保持編輯器焦點與選取範圍
    });
    btn.addEventListener('click', () => {
      insertTextAtCaret(sym);
      closeAllPopovers();
    });
    pFrag.appendChild(btn);
  });
  punctGrid.replaceChildren(pFrag);
}

// ============================================================================
// 儲存與偏好設定
// ============================================================================
function scheduleSave() {
  saveIndicator.textContent = '儲存中…';
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      saveIndicator.textContent = '已自動儲存';
    } catch {
      saveIndicator.textContent = '本機儲存已滿';
    }
  }, 240);
}

function showToast(msg, duration = 2000) {
  toastEl.textContent = msg;
  toastEl.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    toastEl.hidden = true;
  }, duration);
}

function applyPrefs() {
  document.body.dataset.mode = state.mode;
  document.body.dataset.font = state.prefs.font;
  document.body.dataset.ink = state.prefs.ink;
  document.body.classList.toggle('show-guides', state.prefs.showGuides);
  document.body.classList.toggle('show-eng-guides', state.prefs.showEngGuides);
  document.title =
    state.mode === 'en'
      ? '學測英文作文答題卷 — 線上橫式作文紙與 A3 列印'
      : '學測國寫與英文答題卷 — 線上直式作文稿紙與 A3 列印';

  document.querySelectorAll('[data-mode-opt]').forEach((el) => {
    const active = el.dataset.modeOpt === state.mode;
    el.classList.toggle('is-active', active);
    el.setAttribute('aria-pressed', String(active));
  });

  btnKinshoku.setAttribute('aria-pressed', String(state.prefs.kinshoku));
  btnAutoIndent.setAttribute('aria-pressed', String(state.prefs.autoIndent));
  btnGuides.setAttribute('aria-pressed', String(state.prefs.showGuides));
  btnEngGuides.setAttribute('aria-pressed', String(state.prefs.showEngGuides));
  btnSpellcheck.setAttribute('aria-pressed', String(state.prefs.spellcheck));
  engInputP3.spellcheck = state.prefs.spellcheck;
  engInputP4.spellcheck = state.prefs.spellcheck;

  // 同步手機版快捷列與設定抽屜狀態
  mSetKinshoku?.setAttribute('aria-pressed', String(state.prefs.kinshoku));
  mSetAutoIndent?.setAttribute('aria-pressed', String(state.prefs.autoIndent));
  mSetGuides?.setAttribute('aria-pressed', String(state.prefs.showGuides));
  mSetEngGuides?.setAttribute('aria-pressed', String(state.prefs.showEngGuides));
  mSetSpellcheck?.setAttribute('aria-pressed', String(state.prefs.spellcheck));
  mBtnEngGuides?.setAttribute('aria-pressed', String(state.prefs.showEngGuides));
  mBtnSpellcheck?.setAttribute('aria-pressed', String(state.prefs.spellcheck));

  document.querySelectorAll('[data-font-opt]').forEach((el) => {
    el.classList.toggle('is-active', el.dataset.fontOpt === state.prefs.font);
  });
  document.querySelectorAll('[data-ink-opt]').forEach((el) => {
    el.classList.toggle('is-active', el.dataset.inkOpt === state.prefs.ink);
  });

  // 年份與考生資訊
  document.querySelectorAll('[data-year-badge]').forEach((el) => {
    el.textContent = state.year;
  });
  selectYear.value = state.year;
  if (mSelectYear) mSelectYear.value = state.year;

  sigValue.textContent = state.signature;
  sigField.classList.toggle('has-signature', Boolean(state.signature.trim()));
  candidateNoEl.textContent = state.candidateNo || '10040114';
  candidateNameEl.textContent = state.candidateName || '練習考生';
  document.body.dataset.mobileView = mobileView;
  document.body.dataset.engPage = state.activeEngPage;
}

// ============================================================================
// 縮放計算（自動適應視窗寬度，支援手動微調）
// ============================================================================
function getEffectiveScale() {
  if (isMobileLayout() && state.mode === 'en') {
    return 1; // 手機英文作文為原生全寬單頁，不做 transform 縮放
  }
  if (state.prefs.zoomMode === 'manual') {
    return state.prefs.manualZoom;
  }
  const mobile = isMobileLayout();
  const availW = Math.max(240, deskScroller.clientWidth - (mobile ? 20 : 48));
  const availH = Math.max(220, deskScroller.clientHeight - (mobile ? 24 : 44));
  const fitW = availW / SHEET_W;
  const fitH = availH / SHEET_H;
  if (state.prefs.zoomMode === 'overview') {
    return Math.max(0.25, Math.min(1, Number(fitW.toFixed(3))));
  }
  // 窄螢幕上以可閱讀字級為主（約 0.62x 以上）；桌機則盡量完整塞進畫面
  let scale = Math.min(fitW, fitH);
  if (mobile) {
    scale = Math.max(0.62, fitW);
  } else if (deskScroller.clientWidth < 760) {
    scale = Math.max(0.55, fitW);
  }
  return Math.max(0.25, Math.min(1.5, Number(scale.toFixed(3))));
}

function updateZoom() {
  const scale = getEffectiveScale();
  document.documentElement.style.setProperty('--sheet-scale', String(scale));
  btnZoomFit.textContent =
    isMobileLayout() && state.prefs.zoomMode === 'overview'
      ? '整頁'
      : `${Math.round(scale * 100)}%`;
  btnZoomFit.title =
    state.prefs.zoomMode === 'fit'
      ? isMobileLayout()
        ? '目前為舒適閱讀比例，點擊切換整頁總覽'
        : '目前為適應視窗，點擊切換為 100%'
      : state.prefs.zoomMode === 'overview'
        ? '目前為整頁總覽，點擊切換為 100%'
        : '目前為手動縮放，點擊恢復適應視窗';
  positionImeInput();
}

function scrollToStartEdge() {
  if (isMobileLayout() && state.mode === 'en') {
    deskScroller.scrollTop = 0;
    deskScroller.scrollLeft = 0;
    return;
  }
  if (deskScroller.scrollWidth <= deskScroller.clientWidth + 4) return;
  // 國寫直式由右至左寫，預設捲到最右側（第 1 行）；英文由左至右寫，預設捲到最左側（第 3 頁）
  if (state.mode === 'en') {
    deskScroller.scrollLeft = state.activeEngPage === 'p4' ? deskScroller.scrollWidth : 0;
  } else {
    deskScroller.scrollLeft = deskScroller.scrollWidth;
  }
}

// ============================================================================
// 英文作文統計與渲染
// ============================================================================
function countEnglishWords(text) {
  if (!text || !text.trim()) return 0;
  // 將破折號與斜線視為字詞分隔（例如 alone—it 計為 2 字）
  const normalized = text.replace(/[—–]+/g, ' ');
  const tokens = normalized.match(/[A-Za-z0-9]+(?:['’.-][A-Za-z0-9]+)*/g);
  return tokens ? tokens.length : 0;
}

function countEnglishParagraphs(p3, p4) {
  const combined = [p3, p4].filter((s) => s.trim()).join('\n');
  if (!combined) return 0;
  return combined
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean).length;
}

function getActiveEngTextarea() {
  return state.activeEngPage === 'p4' ? engInputP4 : engInputP3;
}

function setEngActivePage(page, shouldFocus = false) {
  state.activeEngPage = page === 'p4' ? 'p4' : 'p3';
  document.body.dataset.engPage = state.activeEngPage;
  tabEngP3.classList.toggle('is-active', state.activeEngPage === 'p3');
  tabEngP3.setAttribute('aria-selected', String(state.activeEngPage === 'p3'));
  tabEngP4.classList.toggle('is-active', state.activeEngPage === 'p4');
  tabEngP4.setAttribute('aria-selected', String(state.activeEngPage === 'p4'));
  if (shouldFocus && !(isMobileLayout() && isCoarsePointer())) {
    const ta = getActiveEngTextarea();
    ta.focus({ preventScroll: true });
    scrollToStartEdge();
  } else if (shouldFocus) {
    scrollToStartEdge();
  }
  updateStatusBar();
}

function getEngMeasureWidth(forceA3 = false) {
  return forceA3 || isMobileLayout() ? ENG_A3_CONTENT_WIDTH : null;
}

function renderEnglishPrintLayer(forceA3 = false) {
  if (!engPrintP3 || !engPrintP4) return;
  const fixedW = getEngMeasureWidth(forceA3);
  const { p3Lines, p4Lines, overflowCount } = buildEnglishPrintPages(
    state.english.p3,
    state.english.p4,
    engInputP3,
    engInputP4,
    fixedW
  );

  const f3 = document.createDocumentFragment();
  for (let i = 0; i < ENG_P3_MAX_LINES; i++) {
    const row = document.createElement('div');
    row.className = 'eng-print-row';
    row.textContent = p3Lines[i] ?? '';
    f3.appendChild(row);
  }
  engPrintP3.replaceChildren(f3);

  const f4 = document.createDocumentFragment();
  for (let i = 0; i < ENG_P4_MAX_LINES; i++) {
    const row = document.createElement('div');
    row.className = 'eng-print-row';
    row.textContent = p4Lines[i] ?? '';
    f4.appendChild(row);
  }
  engPrintP4.replaceChildren(f4);

  return { p3Lines, p4Lines, overflowCount };
}

let isRebalancingEng = false;

/**
 * 當左頁（第 3 頁）超過 20 行時，自動將溢出的文字順移至右頁（第 4 頁）開頭，
 * 若游標原本位於溢出區段內，同步將焦點與游標帶往第 4 頁。
 */
function rebalanceEnglishP3ToP4(moveFocusIfInTail = true, forceA3 = false) {
  if (isRebalancingEng || state.mode !== 'en') return false;
  // 手機單頁輸入模式下不於打字時自動強制跳頁，改於提示按鈕／列印時依真實 A3 寬度順移
  if (isMobileLayout() && !forceA3 && moveFocusIfInTail) return false;
  const p3 = engInputP3.value;
  if (!p3) return false;

  const split = findP3OverflowSplit(p3, engInputP3, ENG_P3_MAX_LINES, getEngMeasureWidth(forceA3));
  if (!split) return false;

  isRebalancingEng = true;
  try {
    const wasFocusedP3 = document.activeElement === engInputP3;
    const caretStart = engInputP3.selectionStart ?? p3.length;
    const caretEnd = engInputP3.selectionEnd ?? caretStart;
    const inTail = caretStart >= split.splitIndex;

    const existingP4 = engInputP4.value;
    // 若 p3 與 p4 原本皆有內容，視情況以空白或換行銜接，避免單字黏在一起
    let joiner = '';
    if (existingP4) {
      if (split.brokeAtHardNewline || split.tail.endsWith('\n') || existingP4.startsWith('\n')) {
        joiner = split.tail.endsWith('\n') || existingP4.startsWith('\n') ? '' : '\n';
      } else if (split.tail && !/\s$/.test(split.tail) && !/^\s/.test(existingP4)) {
        joiner = ' ';
      }
    }

    const nextP3 = split.head;
    const nextP4 = existingP4 ? `${split.tail}${joiner}${existingP4}` : split.tail;

    state.english.p3 = nextP3;
    state.english.p4 = nextP4;
    engInputP3.value = nextP3;
    engInputP4.value = nextP4;

    if (wasFocusedP3 && moveFocusIfInTail) {
      if (inTail) {
        const newPos = Math.max(0, caretStart - split.splitIndex);
        const newEnd = Math.max(newPos, caretEnd - split.splitIndex);
        setEngActivePage('p4', true);
        engInputP4.setSelectionRange(newPos, newEnd);
        showToast('第 3 頁已寫滿，自動接續第 4 頁', 1800);
      } else {
        engInputP3.setSelectionRange(caretStart, caretEnd);
      }
    }
    return true;
  } finally {
    isRebalancingEng = false;
  }
}

function updateEnglishUI() {
  const w3 = countEnglishWords(state.english.p3);
  const w4 = countEnglishWords(state.english.p4);
  const totalWords = w3 + w4;
  const paragraphs = countEnglishParagraphs(state.english.p3, state.english.p4);

  countEngP3.textContent = String(w3);
  countEngP4.textContent = String(w4);

  const printInfo = state.mode === 'en' ? renderEnglishPrintLayer() : null;
  const p3Overflow = Boolean(
    findP3OverflowSplit(state.english.p3, engInputP3, ENG_P3_MAX_LINES, getEngMeasureWidth())
  );
  const p4Full =
    Boolean(printInfo && printInfo.overflowCount > 0) ||
    (!isMobileLayout() && engInputP4.scrollHeight > engInputP4.clientHeight + 8);
  engOverflowP3.hidden = !p3Overflow;
  engOverflowP4.hidden = !p4Full;

  if (state.mode === 'en') {
    const activeLabel = state.activeEngPage === 'p3' ? '第 3 頁' : '第 4 頁';
    statCells.innerHTML = `英文 <strong>${totalWords}</strong> 單字`;
    statChars.innerHTML = `段落 <strong>${paragraphs}</strong><span class="stat-sub">（建議明確分段）</span>`;
    statCursor.innerHTML = `目前 <strong>${activeLabel}</strong>`;

    if (totalWords === 0) {
      statWarn.hidden = true;
      statWarn.className = 'status-warn';
    } else if (totalWords < 120) {
      statWarn.hidden = false;
      statWarn.className = 'status-warn';
      statWarn.textContent = `距 120 字標準尚差 ${120 - totalWords} 字`;
    } else if (paragraphs < 2) {
      statWarn.hidden = false;
      statWarn.className = 'status-warn';
      statWarn.textContent = '尚未分段（扣 1 分提醒）';
    } else if (p4Full) {
      statWarn.hidden = false;
      statWarn.className = 'status-warn';
      statWarn.textContent = '已超出第 4 頁行數';
    } else {
      statWarn.hidden = false;
      statWarn.className = 'status-ok';
      statWarn.textContent = '已達 120 字標準';
    }
  }
}

// ============================================================================
// 渲染邏輯
// ============================================================================
function renderSheet(side) {
  const text = state.sheets[side];
  const isActive = side === state.activeSheet;
  const comp =
    isActive && isComposing && compositionData
      ? { start: compositionRange.start, end: compositionRange.end, data: compositionData }
      : null;

  const layout = layoutText(text, { kinshoku: state.prefs.kinshoku }, comp);
  layouts[side] = layout;

  const els = sheetEls(side);
  els.viewport.classList.toggle('has-content', text.length > 0 || Boolean(comp));

  // 1. 渲染文字格
  const gFrag = document.createDocumentFragment();
  for (let i = 0; i < layout.cells.length; i++) {
    const cell = layout.cells[i];
    const div = document.createElement('div');
    div.className = cell.composing ? 'glyph-cell is-composing' : 'glyph-cell';
    div.style.right = `${cell.col * CELL_W}px`;
    div.style.top = `${cell.row * CELL_H}px`;

    if (cell.display) {
      const span = document.createElement('span');
      span.className = `glyph-char kind-${cell.kind}`;
      span.textContent = cell.display;
      div.appendChild(span);
    }

    if (cell.hanging && cell.hanging.display) {
      const hang = document.createElement('span');
      hang.className = 'glyph-hanging';
      hang.textContent = cell.hanging.display;
      div.appendChild(hang);
    }

    gFrag.appendChild(div);
  }
  els.glyphLayer.replaceChildren(gFrag);

  // 2. 超出 836 格提示
  if (layout.overflowCount > 0) {
    els.overflowBadge.hidden = false;
    els.overflowBadge.textContent = `已超出本頁 836 格上限（超出 ${layout.overflowCount} 字）`;
  } else {
    els.overflowBadge.hidden = true;
  }

  // 3. 更新分頁字數徽章
  if (side === 'front') {
    countFront.textContent = String(layout.totalCount);
  } else {
    countBack.textContent = String(layout.totalCount);
  }

  if (isActive) {
    renderSelectionAndCaret();
    updateStatusBar();
  }
}

function isMobileZhEdit() {
  return isMobileLayout() && state.mode === 'zh' && mobileView === 'edit';
}

function updateMobileZhMeta(layout) {
  if (!mobilePaperTitle || !mobilePaperCap || !mobileCapFill || !mobileZhOverflow) return;
  const side = state.activeSheet;
  mobilePaperTitle.textContent = side === 'front' ? '正面 · 第一大題作答區' : '背面 · 第二大題作答區';
  const used = layout.rawCellsUsed;
  const pct = Math.min(100, (used / MAX_CELLS) * 100);
  mobileCapFill.style.width = `${pct.toFixed(1)}%`;
  mobileCapFill.classList.toggle('is-warn', used >= Math.round(MAX_CELLS * 0.85) && layout.overflowCount === 0);
  mobileCapFill.classList.toggle('is-over', layout.overflowCount > 0);
  mobilePaperCap.classList.toggle('is-over', layout.overflowCount > 0);

  const curCol = Math.min(COLS, layout.actualCols || 1);
  mobilePaperCap.textContent =
    layout.overflowCount > 0
      ? `超出 ${layout.overflowCount} 字（上限 836 格）`
      : `${used} / ${MAX_CELLS} 格 · 第 ${curCol} 行`;

  if (layout.overflowCount > 0) {
    mobileZhOverflow.hidden = false;
    mobileZhOverflow.textContent = `已超出本頁 836 格上限（超出 ${layout.overflowCount} 字），建議切換「稿紙」確認行數。`;
  } else {
    mobileZhOverflow.hidden = true;
  }
}

function syncMobileZhInput(forceCursorToEnd = false) {
  if (!mobileZhInput || mobileComposing) return;
  const text = state.sheets[state.activeSheet];
  if (mobileZhInput.value !== text) {
    mobileZhInput.value = text;
    if (forceCursorToEnd) {
      const end = text.length;
      mobileZhInput.setSelectionRange(end, end);
    }
  }
}

function setMobileView(view, shouldFocus = false) {
  mobileView = view === 'sheet' ? 'sheet' : 'edit';
  document.body.dataset.mobileView = mobileView;
  document.querySelectorAll('[data-mobile-view-opt]').forEach((btn) => {
    const active = btn.dataset.mobileViewOpt === mobileView;
    btn.classList.toggle('is-active', active);
    btn.setAttribute('aria-pressed', String(active));
  });

  if (mobileView === 'edit') {
    syncMobileZhInput(false);
    if (shouldFocus && state.mode === 'zh') {
      mobileZhInput?.focus({ preventScroll: true });
    }
  } else {
    imeInput.value = state.sheets[state.activeSheet];
    const len = imeInput.value.length;
    imeInput.setSelectionRange(len, len);
    updateZoom();
    renderSheet(state.activeSheet);
    requestAnimationFrame(() => {
      scrollToStartEdge();
    });
  }
}

function scrollToCaretInDesk(col, row) {
  if (state.mode !== 'zh' || isMobileZhEdit()) return;
  if (document.activeElement !== imeInput) return;
  const els = sheetEls(state.activeSheet);
  if (!els.viewport || !deskScroller) return;
  const vpRect = els.viewport.getBoundingClientRect();
  const scRect = deskScroller.getBoundingClientRect();
  if (vpRect.width === 0 || vpRect.height === 0) return;

  const scaleX = vpRect.width / GRID_W;
  const scaleY = vpRect.height / GRID_H;
  const caretLeft = vpRect.right - (col + 1) * CELL_W * scaleX;
  const caretRight = vpRect.right - col * CELL_W * scaleX;
  const caretTop = vpRect.top + row * CELL_H * scaleY;
  const caretBottom = caretTop + CELL_H * scaleY;
  const pad = 28;

  if (caretLeft < scRect.left + pad) {
    deskScroller.scrollLeft -= scRect.left + pad - caretLeft;
  } else if (caretRight > scRect.right - pad) {
    deskScroller.scrollLeft += caretRight - (scRect.right - pad);
  }
  if (caretTop < scRect.top + pad) {
    deskScroller.scrollTop -= scRect.top + pad - caretTop;
  } else if (caretBottom > scRect.bottom - pad) {
    deskScroller.scrollTop += caretBottom - (scRect.bottom - pad);
  }
}

function renderSelectionAndCaret() {
  const side = state.activeSheet;
  const layout = layouts[side];
  if (!layout) return;

  const els = sheetEls(side);
  const start = imeInput.selectionStart ?? 0;
  const end = imeInput.selectionEnd ?? start;
  const selStart = Math.min(start, end);
  const selEnd = Math.max(start, end);

  // 選取高亮矩形
  const sFrag = document.createDocumentFragment();
  if (!isComposing && selEnd > selStart) {
    const colSpans = new Map();
    for (let i = 0; i < layout.cells.length; i++) {
      const cell = layout.cells[i];
      if (!cell.composing && cell.srcIndex >= selStart && cell.srcIndex < selEnd) {
        if (!colSpans.has(cell.col)) {
          colSpans.set(cell.col, { minRow: cell.row, maxRow: cell.row });
        } else {
          const span = colSpans.get(cell.col);
          span.minRow = Math.min(span.minRow, cell.row);
          span.maxRow = Math.max(span.maxRow, cell.row);
        }
      }
    }
    colSpans.forEach((span, col) => {
      const rect = document.createElement('div');
      rect.className = 'sel-rect';
      rect.style.right = `${col * CELL_W}px`;
      rect.style.top = `${span.minRow * CELL_H}px`;
      rect.style.width = `${CELL_W}px`;
      rect.style.height = `${(span.maxRow - span.minRow + 1) * CELL_H}px`;
      sFrag.appendChild(rect);
    });
  }
  els.selectionLayer.replaceChildren(sFrag);

  // 游標定位（優先顯示組字結尾位置）
  const activePos =
    isComposing && layout.compEndPos
      ? layout.compEndPos
      : layout.caretPositions[Math.min(end, layout.caretPositions.length - 1)] || { col: 0, row: 0, overflow: false };

  const clampedCol = Math.min(COLS - 1, Math.max(0, activePos.col));
  const clampedRow = Math.min(ROWS - 1, Math.max(0, activePos.row));

  els.caretEl.style.right = `${clampedCol * CELL_W + 3}px`;
  els.caretEl.style.top = `${clampedRow * CELL_H + (activePos.overflow ? CELL_H - 3 : 2)}px`;
  els.caretEl.style.opacity = document.activeElement === imeInput ? '' : '0';

  positionImeInput(clampedCol, clampedRow);
  scrollToCaretInDesk(clampedCol, clampedRow);
}

function positionImeInput(forcedCol, forcedRow) {
  const side = state.activeSheet;
  const layout = layouts[side];
  const els = sheetEls(side);
  if (!layout || !els.viewport) return;

  let col = forcedCol;
  let row = forcedRow;
  if (col === undefined || row === undefined) {
    const end = imeInput.selectionEnd ?? 0;
    const pos =
      isComposing && layout.compEndPos
        ? layout.compEndPos
        : layout.caretPositions[Math.min(end, layout.caretPositions.length - 1)] || { col: 0, row: 0 };
    col = Math.min(COLS - 1, Math.max(0, pos.col));
    row = Math.min(ROWS - 1, Math.max(0, pos.row));
  }

  const rect = els.viewport.getBoundingClientRect();
  if (rect.width === 0 || rect.height === 0) return;

  const scaleX = rect.width / GRID_W;
  const scaleY = rect.height / GRID_H;
  const cellRightOffset = (col + 1) * CELL_W;
  const left = rect.right - cellRightOffset * scaleX;
  const top = rect.top + row * CELL_H * scaleY;

  imeInput.style.left = `${Math.round(Math.max(0, Math.min(window.innerWidth - 30, left)))}px`;
  imeInput.style.top = `${Math.round(Math.max(0, Math.min(window.innerHeight - 30, top)))}px`;
  imeInput.style.width = `${Math.max(20, Math.round(CELL_W * scaleX))}px`;
  imeInput.style.height = `${Math.max(20, Math.round(CELL_H * scaleY))}px`;
}

function updateStatusBar() {
  if (state.mode === 'en') {
    updateEnglishUI();
    return;
  }
  const side = state.activeSheet;
  const layout = layouts[side];
  if (!layout) return;

  const posIdx = Math.min(imeInput.selectionEnd ?? 0, layout.caretPositions.length - 1);
  const pos = layout.caretPositions[posIdx] || { col: 0, row: 0 };

  statWarn.className = 'status-warn';
  statCells.innerHTML = `已用 <strong>${layout.rawCellsUsed}</strong> / ${MAX_CELLS} 格`;
  statChars.innerHTML = `字數 <strong>${layout.totalCount}</strong><span class="stat-sub">（不含標點 ${layout.hanCount}）</span>`;
  statCursor.innerHTML = `第 <strong>${Math.min(COLS, pos.col + 1)}</strong> 行 · 第 <strong>${pos.row + 1}</strong> 格`;

  if (layout.overflowCount > 0) {
    statWarn.hidden = false;
    statWarn.textContent = `超出 ${layout.overflowCount} 字`;
  } else if (side === 'front' && state.prefs.showGuides && layout.actualCols > 23) {
    statWarn.hidden = false;
    statWarn.textContent = `已超過 23 行`;
  } else {
    statWarn.hidden = true;
  }

  updateMobileZhMeta(layout);
}

// ============================================================================
// 考科模式切換（國寫 / 英文）
// ============================================================================
function switchMode(mode) {
  const next = mode === 'en' ? 'en' : 'zh';
  const prev = state.mode;
  state.mode = next;

  applyPrefs();

  if (next === 'en') {
    stageFront.classList.remove('is-active');
    stageBack.classList.remove('is-active');
    stageEng.classList.add('is-active');
    engInputP3.value = state.english.p3;
    engInputP4.value = state.english.p4;
    setEngActivePage(state.activeEngPage, false);
    updateZoom();
    requestAnimationFrame(() => {
      // 載入舊草稿時，若第 3 頁原本超出 20 行，自動順移至第 4 頁（手機不於切換時強跳）
      rebalanceEnglishP3ToP4(false);
      updateEnglishUI();
      scrollToStartEdge();
      if (!(isMobileLayout() && isCoarsePointer())) {
        getActiveEngTextarea().focus({ preventScroll: true });
      }
    });
  } else {
    stageEng.classList.remove('is-active');
    switchSheet(state.activeSheet, false);
    updateZoom();
    requestAnimationFrame(scrollToStartEdge);
  }

  // 若計時器尚未啟動且仍在原科目滿格時間，貼心切換為新科目官方考試時間
  if (!timerRunning && remainingSec === examSecondsForMode(prev)) {
    remainingSec = examSecondsForMode(next);
    renderTimer();
  }
  timerPill.title = next === 'en' ? '學測英文考試時間 100 分鐘' : '學測國寫考試時間 90 分鐘';

  scheduleSave();
}

// ============================================================================
// 正面／背面切換
// ============================================================================
function switchSheet(side, allowFocus = true) {
  if (side !== 'front' && side !== 'back') return;
  if (isComposing) {
    isComposing = false;
    compositionData = '';
  }

  state.activeSheet = side;

  tabFront.classList.toggle('is-active', side === 'front');
  tabFront.setAttribute('aria-selected', String(side === 'front'));
  tabBack.classList.toggle('is-active', side === 'back');
  tabBack.setAttribute('aria-selected', String(side === 'back'));

  stageFront.classList.toggle('is-active', side === 'front');
  stageBack.classList.toggle('is-active', side === 'back');

  // 同步隱藏 textarea 與手機撰寫區內容到目前頁
  imeInput.value = state.sheets[side];
  const end = imeInput.value.length;
  imeInput.setSelectionRange(end, end);
  syncMobileZhInput(true);

  renderSheet(side);
  scheduleSave();
  if (allowFocus && !(isMobileLayout() && isCoarsePointer())) {
    focusEditor();
  }
}

function focusEditor(force = false) {
  if (!metaDialog.hidden) return;
  if (!force && isMobileLayout() && isCoarsePointer()) return;
  if (state.mode === 'en') {
    getActiveEngTextarea().focus({ preventScroll: true });
    return;
  }
  if (isMobileZhEdit() && mobileZhInput) {
    mobileZhInput.focus({ preventScroll: true });
    return;
  }
  imeInput.focus({ preventScroll: true });
  sheetEls(state.activeSheet).viewport.classList.add('is-focused');
  renderSelectionAndCaret();
}

// ============================================================================
// 文字插入輔助（盡可能走 execCommand 以保留原生 Undo 堆疊）
// ============================================================================
function getActiveZhInput() {
  return isMobileZhEdit() && mobileZhInput ? mobileZhInput : imeInput;
}

function insertTextAtCaret(snippet) {
  const target = getActiveZhInput();
  target.focus({ preventScroll: true });
  const ok = typeof document.execCommand === 'function' && document.execCommand('insertText', false, snippet);
  if (!ok) {
    const start = target.selectionStart ?? target.value.length;
    const end = target.selectionEnd ?? start;
    target.setRangeText(snippet, start, end, 'end');
  }
  if (target === mobileZhInput) {
    syncFromMobileTextarea();
  } else {
    syncFromTextarea();
  }
}

function syncFromTextarea() {
  if (isComposing) return;
  const side = state.activeSheet;
  state.sheets[side] = imeInput.value;
  syncMobileZhInput(false);
  renderSheet(side);
  scheduleSave();
}

function syncFromMobileTextarea() {
  if (!mobileZhInput || mobileComposing) return;
  const side = state.activeSheet;
  const text = mobileZhInput.value;
  state.sheets[side] = text;
  if (imeInput.value !== text) {
    imeInput.value = text;
  }
  renderSheet(side);
  scheduleSave();
}

if (mobileZhInput) {
  mobileZhInput.addEventListener('compositionstart', () => {
    mobileComposing = true;
  });
  mobileZhInput.addEventListener('compositionend', () => {
    mobileComposing = false;
    queueMicrotask(syncFromMobileTextarea);
  });
  mobileZhInput.addEventListener('input', (e) => {
    if (e.isComposing || mobileComposing) return;
    syncFromMobileTextarea();
  });
  mobileZhInput.addEventListener('keydown', (e) => {
    if (e.isComposing || mobileComposing || e.keyCode === 229) return;
    if (e.key === 'Tab') {
      e.preventDefault();
      insertTextAtCaret('\u3000\u3000');
      return;
    }
    if (e.key === 'Enter' && state.prefs.autoIndent && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      insertTextAtCaret('\n\u3000\u3000');
    }
  });
}

// ============================================================================
// 編輯器事件：IME 組字、選字、方向鍵、換行、縮排
// ============================================================================
imeInput.addEventListener('focus', () => {
  sheetEls(state.activeSheet).viewport.classList.add('is-focused');
  renderSelectionAndCaret();
});

imeInput.addEventListener('blur', () => {
  sheetEls('front').viewport.classList.remove('is-focused');
  sheetEls('back').viewport.classList.remove('is-focused');
  renderSelectionAndCaret();
});

imeInput.addEventListener('compositionstart', () => {
  isComposing = true;
  compositionData = '';
  compositionRange = {
    start: imeInput.selectionStart ?? 0,
    end: imeInput.selectionEnd ?? 0,
  };
  renderSheet(state.activeSheet);
});

imeInput.addEventListener('compositionupdate', (e) => {
  isComposing = true;
  compositionData = e.data || '';
  renderSheet(state.activeSheet);
});

imeInput.addEventListener('compositionend', () => {
  isComposing = false;
  compositionData = '';
  // 等待 textarea.value 在本事件循環穩定後同步
  queueMicrotask(() => {
    syncFromTextarea();
  });
});

imeInput.addEventListener('input', (e) => {
  if (e.isComposing || isComposing) return;
  syncFromTextarea();
});

imeInput.addEventListener('keydown', (e) => {
  // 嚴格遵守 IME 組字期間不攔截任何按鍵（讓注音／倉頡／拼音選字框正常工作！）
  if (e.isComposing || isComposing || e.keyCode === 229) return;

  const side = state.activeSheet;
  const layout = layouts[side];
  const text = imeInput.value;

  // Tab：插入段首空兩格（兩個全形空白）
  if (e.key === 'Tab') {
    e.preventDefault();
    insertTextAtCaret('\u3000\u3000');
    return;
  }

  // Enter：若開啟「自動縮排」，換行後自動空兩格
  if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) {
    if (state.prefs.autoIndent && !e.shiftKey) {
      e.preventDefault();
      insertTextAtCaret('\n\u3000\u3000');
    }
    return;
  }

  // 符合直排直覺的方向鍵移動
  const arrowMap = {
    ArrowDown: 'down',
    ArrowUp: 'up',
    ArrowLeft: 'left',
    ArrowRight: 'right',
    Home: 'home',
    End: 'end',
  };
  const dir = arrowMap[e.key];
  if (dir && !e.ctrlKey && !e.metaKey && !e.altKey && layout) {
    e.preventDefault();
    const selStart = imeInput.selectionStart ?? 0;
    const selEnd = imeInput.selectionEnd ?? selStart;
    const selDir = imeInput.selectionDirection || 'forward';
    const focusIdx = selDir === 'backward' ? selStart : selEnd;
    const anchorIdx = selDir === 'backward' ? selEnd : selStart;

    let nextIdx;
    if (!e.shiftKey && selStart !== selEnd && (dir === 'up' || dir === 'right')) {
      nextIdx = selStart;
    } else if (!e.shiftKey && selStart !== selEnd && (dir === 'down' || dir === 'left')) {
      nextIdx = selEnd;
    } else {
      nextIdx = moveVerticalIndex(text, focusIdx, dir, layout);
    }

    if (e.shiftKey) {
      if (nextIdx < anchorIdx) {
        imeInput.setSelectionRange(nextIdx, anchorIdx, 'backward');
      } else {
        imeInput.setSelectionRange(anchorIdx, nextIdx, 'forward');
      }
    } else {
      imeInput.setSelectionRange(nextIdx, nextIdx);
    }
    renderSelectionAndCaret();
    updateStatusBar();
  }
});

// 監聽原生選取變化（滑鼠／鍵盤／Ctrl+A）
document.addEventListener('selectionchange', () => {
  if (document.activeElement === imeInput && !isComposing) {
    renderSelectionAndCaret();
    updateStatusBar();
  }
});

// ============================================================================
// 稿紙點擊與選取（滑鼠拖曳選取；觸控支援單指自由平移捲動、輕點定位游標）
// ============================================================================
function cellFromPointerEvent(e, viewport) {
  const rect = viewport.getBoundingClientRect();
  const scaleX = rect.width / GRID_W;
  const scaleY = rect.height / GRID_H;
  const distFromRight = (rect.right - e.clientX) / scaleX;
  const distFromTop = (e.clientY - rect.top) / scaleY;
  const col = Math.floor(distFromRight / CELL_W);
  const row = Math.floor(distFromTop / CELL_H);
  return {
    col: Math.max(0, Math.min(COLS - 1, col)),
    row: Math.max(0, Math.min(ROWS - 1, row)),
  };
}

for (const side of ['front', 'back']) {
  const vp = sheetEls(side).viewport;

  vp.addEventListener('pointerdown', (e) => {
    if (side !== state.activeSheet) return;
    if (e.pointerType === 'touch' || e.pointerType === 'pen') {
      // 保留瀏覽器原生觸控滑動平移，僅在輕點（移動距離 < 10px）時定位游標
      touchTap = {
        x: e.clientX,
        y: e.clientY,
        pointerId: e.pointerId,
        side,
        moved: false,
      };
      return;
    }
    if (e.button !== 0) return;
    e.preventDefault();
    closeAllPopovers();

    const layout = layouts[side];
    const { col, row } = cellFromPointerEvent(e, vp);
    const idx = indexFromCell(col, row, imeInput.value, layout);

    isDragging = true;
    dragAnchorIndex = idx;
    vp.setPointerCapture?.(e.pointerId);

    focusEditor(true);
    imeInput.setSelectionRange(idx, idx);
    renderSelectionAndCaret();
    updateStatusBar();
  });

  vp.addEventListener('pointermove', (e) => {
    if (touchTap && touchTap.pointerId === e.pointerId) {
      const dx = e.clientX - touchTap.x;
      const dy = e.clientY - touchTap.y;
      if (dx * dx + dy * dy > 100) {
        touchTap.moved = true;
      }
      return;
    }
    if (!isDragging || side !== state.activeSheet) return;
    const layout = layouts[side];
    const { col, row } = cellFromPointerEvent(e, vp);
    const idx = indexFromCell(col, row, imeInput.value, layout);

    if (idx < dragAnchorIndex) {
      imeInput.setSelectionRange(idx, dragAnchorIndex, 'backward');
    } else {
      imeInput.setSelectionRange(dragAnchorIndex, idx, 'forward');
    }
    renderSelectionAndCaret();
    updateStatusBar();
  });

  vp.addEventListener('pointerup', (e) => {
    if (touchTap && touchTap.pointerId === e.pointerId) {
      const tap = touchTap;
      touchTap = null;
      if (!tap.moved && tap.side === state.activeSheet) {
        closeAllPopovers();
        const layout = layouts[side];
        const { col, row } = cellFromPointerEvent(e, vp);
        const idx = indexFromCell(col, row, imeInput.value, layout);
        focusEditor(true);
        imeInput.setSelectionRange(idx, idx);
        renderSelectionAndCaret();
        updateStatusBar();
      }
      return;
    }
    if (!isDragging) return;
    isDragging = false;
    vp.releasePointerCapture?.(e.pointerId);
    focusEditor(true);
  });

  vp.addEventListener('pointercancel', (e) => {
    if (touchTap && touchTap.pointerId === e.pointerId) {
      touchTap = null;
    }
    isDragging = false;
  });

  vp.addEventListener('dblclick', () => {
    // 雙擊選取整段（兩個換行之間）
    const text = imeInput.value;
    const pos = imeInput.selectionStart ?? 0;
    const start = Math.max(0, text.lastIndexOf('\n', Math.max(0, pos - 1)) + 1);
    const nextNl = text.indexOf('\n', pos);
    const end = nextNl === -1 ? text.length : nextNl;
    imeInput.setSelectionRange(start, end);
    renderSelectionAndCaret();
    updateStatusBar();
  });
}

// ============================================================================
// 工具列互動
// ============================================================================
document.querySelectorAll('[data-mode-opt]').forEach((btn) => {
  btn.addEventListener('click', () => {
    closeAllPopovers();
    switchMode(btn.dataset.modeOpt);
  });
});

tabFront.addEventListener('click', () => switchSheet('front'));
tabBack.addEventListener('click', () => switchSheet('back'));
tabEngP3.addEventListener('click', () => setEngActivePage('p3', true));
tabEngP4.addEventListener('click', () => setEngActivePage('p4', true));

// 英文作文雙頁輸入與互動
function insertIntoEngTextarea(ta, snippet) {
  ta.focus({ preventScroll: true });
  const ok = typeof document.execCommand === 'function' && document.execCommand('insertText', false, snippet);
  if (!ok) {
    const start = ta.selectionStart ?? ta.value.length;
    const end = ta.selectionEnd ?? start;
    ta.setRangeText(snippet, start, end, 'end');
  }
  state.english[ta === engInputP4 ? 'p4' : 'p3'] = ta.value;
  if (ta === engInputP3) {
    rebalanceEnglishP3ToP4(true);
  }
  updateEnglishUI();
  scheduleSave();
}

for (const [pageKey, ta] of [['p3', engInputP3], ['p4', engInputP4]]) {
  ta.addEventListener('focus', () => {
    setEngActivePage(pageKey, false);
  });
  ta.addEventListener('input', (e) => {
    state.english[pageKey] = ta.value;
    if (pageKey === 'p3' && !e.isComposing) {
      rebalanceEnglishP3ToP4(true);
    }
    updateEnglishUI();
    scheduleSave();
  });
  ta.addEventListener('compositionend', () => {
    if (pageKey === 'p3') {
      queueMicrotask(() => {
        state.english.p3 = engInputP3.value;
        rebalanceEnglishP3ToP4(true);
        updateEnglishUI();
        scheduleSave();
      });
    }
  });
  ta.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Tab') {
      e.preventDefault();
      insertIntoEngTextarea(ta, ENG_INDENT);
      return;
    }
    if (e.key === 'Enter' && state.prefs.autoIndent && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      insertIntoEngTextarea(ta, `\n${ENG_INDENT}`);
      return;
    }
    // 在第 4 頁最開頭按 Backspace 或 ↑，平滑回到第 3 頁末尾
    if (
      pageKey === 'p4' &&
      (e.key === 'Backspace' || e.key === 'ArrowUp') &&
      ta.selectionStart === 0 &&
      ta.selectionEnd === 0
    ) {
      e.preventDefault();
      const end = engInputP3.value.length;
      setEngActivePage('p3', true);
      engInputP3.setSelectionRange(end, end);
      return;
    }
    // 在第 3 頁最底端按 ↓，若已接近滿行可直接移到第 4 頁
    if (
      pageKey === 'p3' &&
      e.key === 'ArrowDown' &&
      ta.selectionStart === ta.value.length &&
      engInputP4.value.length > 0
    ) {
      e.preventDefault();
      setEngActivePage('p4', true);
      engInputP4.setSelectionRange(0, 0);
    }
  });
}

engOverflowP3.addEventListener('click', () => {
  rebalanceEnglishP3ToP4(false, true);
  updateEnglishUI();
  scheduleSave();
  setEngActivePage('p4', true);
  engInputP4.setSelectionRange(0, 0);
  showToast('已自動將超出內容移至第 4 頁');
});

function toggleSpellcheck() {
  state.prefs.spellcheck = !state.prefs.spellcheck;
  applyPrefs();
  scheduleSave();
  showToast(state.prefs.spellcheck ? '已開啟英文拼字檢查' : '已關閉英文拼字檢查（考場模擬）');
  focusEditor();
}

function toggleEngGuides() {
  state.prefs.showEngGuides = !state.prefs.showEngGuides;
  applyPrefs();
  scheduleSave();
  focusEditor();
}

function toggleKinshoku() {
  state.prefs.kinshoku = !state.prefs.kinshoku;
  applyPrefs();
  renderSheet('front');
  renderSheet('back');
  scheduleSave();
  showToast(state.prefs.kinshoku ? '已開啟標點避頭（行末擠格）' : '已切換為嚴格一格一字');
  focusEditor();
}

function toggleAutoIndent() {
  state.prefs.autoIndent = !state.prefs.autoIndent;
  applyPrefs();
  scheduleSave();
  showToast(state.prefs.autoIndent ? '已開啟換行自動空兩格' : '已關閉換行自動空兩格');
  focusEditor();
}

function toggleGuides() {
  state.prefs.showGuides = !state.prefs.showGuides;
  applyPrefs();
  updateStatusBar();
  scheduleSave();
  if (state.prefs.showGuides && state.activeSheet === 'back') {
    showToast('行數參考線已顯示於正面（第一大題）');
  }
  focusEditor();
}

btnEngIndent.addEventListener('pointerdown', (e) => e.preventDefault());
btnEngIndent.addEventListener('click', () => {
  insertIntoEngTextarea(getActiveEngTextarea(), ENG_INDENT);
});

btnSpellcheck.addEventListener('click', toggleSpellcheck);
btnEngGuides.addEventListener('click', toggleEngGuides);

btnIndent.addEventListener('pointerdown', (e) => e.preventDefault());
btnIndent.addEventListener('click', () => insertTextAtCaret('\u3000\u3000'));

btnNewline.addEventListener('pointerdown', (e) => e.preventDefault());
btnNewline.addEventListener('click', () => {
  insertTextAtCaret(state.prefs.autoIndent ? '\n\u3000\u3000' : '\n');
});

btnKinshoku.addEventListener('click', toggleKinshoku);
btnAutoIndent.addEventListener('click', toggleAutoIndent);
btnGuides.addEventListener('click', toggleGuides);

// 手機檢視切換（撰寫 ↔ 稿紙）
document.querySelectorAll('[data-mobile-view-opt]').forEach((btn) => {
  btn.addEventListener('click', () => {
    closeAllPopovers();
    setMobileView(btn.dataset.mobileViewOpt, false);
  });
});
btnMobilePreviewSheet?.addEventListener('click', () => setMobileView('sheet', false));

// 手機快捷輸入工具列
mBtnIndent?.addEventListener('pointerdown', (e) => e.preventDefault());
mBtnIndent?.addEventListener('click', () => insertTextAtCaret('\u3000\u3000'));

mBtnNewline?.addEventListener('pointerdown', (e) => e.preventDefault());
mBtnNewline?.addEventListener('click', () => {
  insertTextAtCaret(state.prefs.autoIndent ? '\n\u3000\u3000' : '\n');
});

document.querySelectorAll('[data-quick-punct]').forEach((btn) => {
  btn.addEventListener('pointerdown', (e) => e.preventDefault());
  btn.addEventListener('click', () => insertTextAtCaret(btn.dataset.quickPunct));
});

mBtnEngIndent?.addEventListener('pointerdown', (e) => e.preventDefault());
mBtnEngIndent?.addEventListener('click', () => {
  insertIntoEngTextarea(getActiveEngTextarea(), ENG_INDENT);
});

mBtnEngNewline?.addEventListener('pointerdown', (e) => e.preventDefault());
mBtnEngNewline?.addEventListener('click', () => {
  insertIntoEngTextarea(getActiveEngTextarea(), state.prefs.autoIndent ? `\n${ENG_INDENT}` : '\n');
});

mBtnSpellcheck?.addEventListener('click', toggleSpellcheck);
mBtnEngGuides?.addEventListener('click', toggleEngGuides);

mBtnHideKb?.addEventListener('click', () => {
  if (document.activeElement instanceof HTMLElement) {
    document.activeElement.blur();
  }
});

// 手機設定抽屜開關綁定
mSetKinshoku?.addEventListener('click', toggleKinshoku);
mSetAutoIndent?.addEventListener('click', toggleAutoIndent);
mSetGuides?.addEventListener('click', toggleGuides);
mSetEngGuides?.addEventListener('click', toggleEngGuides);
mSetSpellcheck?.addEventListener('click', toggleSpellcheck);

document.querySelectorAll('[data-font-opt]').forEach((btn) => {
  btn.addEventListener('click', () => {
    state.prefs.font = btn.dataset.fontOpt;
    applyPrefs();
    if (state.mode === 'en') {
      rebalanceEnglishP3ToP4(false);
      updateEnglishUI();
    }
    scheduleSave();
    focusEditor();
  });
});

document.querySelectorAll('[data-ink-opt]').forEach((btn) => {
  btn.addEventListener('click', () => {
    state.prefs.ink = btn.dataset.inkOpt;
    applyPrefs();
    scheduleSave();
    focusEditor();
  });
});

// Popover 與手機底部抽屜控制
function closeAllPopovers() {
  punctPopover.hidden = true;
  morePopover.hidden = true;
  if (mobileSettingsSheet) mobileSettingsSheet.hidden = true;
  if (sheetBackdrop) sheetBackdrop.hidden = true;
  btnPunct.setAttribute('aria-expanded', 'false');
  btnMore.setAttribute('aria-expanded', 'false');
  mBtnPunct?.setAttribute('aria-expanded', 'false');
}

function positionPunctPopover() {
  if (isMobileLayout()) {
    punctPopover.style.top = '';
    punctPopover.style.left = '';
    punctPopover.style.transform = '';
    return;
  }
  const rect = btnPunct.getBoundingClientRect();
  const popW = 268;
  const centerX = rect.left + rect.width / 2;
  const clampedLeft = Math.max(12 + popW / 2, Math.min(window.innerWidth - 12 - popW / 2, centerX));
  punctPopover.style.top = `${Math.round(rect.bottom + 7)}px`;
  punctPopover.style.left = `${Math.round(clampedLeft)}px`;
  punctPopover.style.transform = 'translateX(-50%)';
}

function togglePunctSheet(triggerBtn, e) {
  e.stopPropagation();
  const next = punctPopover.hidden;
  closeAllPopovers();
  if (next) {
    positionPunctPopover();
    punctPopover.hidden = false;
    triggerBtn.setAttribute('aria-expanded', 'true');
    if (isMobileLayout() && sheetBackdrop) {
      sheetBackdrop.hidden = false;
    }
  }
}

btnPunct.addEventListener('click', (e) => togglePunctSheet(btnPunct, e));
mBtnPunct?.addEventListener('pointerdown', (e) => e.preventDefault());
mBtnPunct?.addEventListener('click', (e) => togglePunctSheet(mBtnPunct, e));
punctCloseBtn?.addEventListener('click', closeAllPopovers);
msheetCloseBtn?.addEventListener('click', closeAllPopovers);
sheetBackdrop?.addEventListener('click', closeAllPopovers);

btnMore.addEventListener('click', (e) => {
  e.stopPropagation();
  if (isMobileLayout() && mobileSettingsSheet) {
    const next = mobileSettingsSheet.hidden;
    closeAllPopovers();
    if (next) {
      mobileSettingsSheet.hidden = false;
      if (sheetBackdrop) sheetBackdrop.hidden = false;
      btnMore.setAttribute('aria-expanded', 'true');
    }
    return;
  }
  const next = morePopover.hidden;
  closeAllPopovers();
  morePopover.hidden = !next;
  btnMore.setAttribute('aria-expanded', String(next));
});

document.addEventListener('click', (e) => {
  if (
    !e.target.closest('.popover-anchor') &&
    !e.target.closest('#punct-popover') &&
    !e.target.closest('#mobile-settings-sheet') &&
    !e.target.closest('#m-btn-punct')
  ) {
    closeAllPopovers();
  }
});

document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    if (!metaDialog.hidden) {
      closeMetaDialog();
      return;
    }
    closeAllPopovers();
  }
});

// 共用功能動作（桌機「…」與手機底部抽屜共用）
function handleLoadSample() {
  closeAllPopovers();
  if (state.mode === 'en') {
    const hasContent = state.english.p3.trim() || state.english.p4.trim();
    if (hasContent && !window.confirm('載入英文範例將覆蓋目前第 3、4 頁內容，確定繼續嗎？')) {
      return;
    }
    state.english.p3 = SAMPLE_ENG_P3;
    state.english.p4 = SAMPLE_ENG_P4;
    engInputP3.value = SAMPLE_ENG_P3;
    engInputP4.value = SAMPLE_ENG_P4;
    updateEnglishUI();
    scheduleSave();
    const total = countEnglishWords(SAMPLE_ENG_P3) + countEnglishWords(SAMPLE_ENG_P4);
    showToast(`已載入英文作文範例（${total} 單字）`);
    focusEditor();
    return;
  }
  const hasContent = state.sheets.front.trim() || state.sheets.back.trim();
  if (hasContent && !window.confirm('載入範例將覆蓋目前正反兩頁內容，確定繼續嗎？')) {
    return;
  }
  state.sheets.front = SAMPLE_FRONT;
  state.sheets.back = SAMPLE_BACK;
  imeInput.value = state.sheets[state.activeSheet];
  const end = imeInput.value.length;
  imeInput.setSelectionRange(end, end);
  syncMobileZhInput(true);
  renderSheet('front');
  renderSheet('back');
  scheduleSave();
  showToast('已載入第一、第二大題排版範例');
  focusEditor();
}

async function handleCopyText() {
  closeAllPopovers();
  const text =
    state.mode === 'en'
      ? [state.english.p3, state.english.p4].filter(Boolean).join('\n\n')
      : state.sheets[state.activeSheet];
  try {
    await navigator.clipboard.writeText(text);
    showToast(state.mode === 'en' ? '已複製英文作文全文' : '已複製本頁純文字');
  } catch {
    showToast('無法自動複製，請手動全選複製');
  }
}

function handleExportTxt() {
  closeAllPopovers();
  const isEn = state.mode === 'en';
  const content = isEn
    ? [
        `【${state.year} 學測英文作文草稿】`,
        '',
        '=== 第 3 頁 ===',
        state.english.p3,
        '',
        '=== 第 4 頁 ===',
        state.english.p4,
        '',
      ].join('\n')
    : [
        `【${state.year} 學測國寫草稿】`,
        '',
        '=== 正面：第一大題作答區 ===',
        state.sheets.front,
        '',
        '=== 背面：第二大題作答區 ===',
        state.sheets.back,
        '',
      ].join('\n');
  const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = isEn ? `學測英文作文草稿_${state.year}.txt` : `學測國寫草稿_${state.year}.txt`;
  a.click();
  URL.revokeObjectURL(url);
  showToast('已匯出 .txt 草稿');
}

function handleClearSheet() {
  closeAllPopovers();
  if (state.mode === 'en') {
    const p = state.activeEngPage;
    const pName = p === 'p3' ? '第 3 頁' : '第 4 頁';
    if (!state.english[p]) {
      showToast(`${pName}目前是空白的`);
      return;
    }
    if (!window.confirm(`確定要清空英文作文${pName}的所有內容嗎？`)) return;
    state.english[p] = '';
    getActiveEngTextarea().value = '';
    updateEnglishUI();
    scheduleSave();
    showToast(`已清空英文作文${pName}`);
    focusEditor();
    return;
  }
  const sideName = state.activeSheet === 'front' ? '正面（第一大題）' : '背面（第二大題）';
  if (!state.sheets[state.activeSheet]) {
    showToast(`${sideName}目前是空白的`);
    return;
  }
  if (!window.confirm(`確定要清空${sideName}的所有文字嗎？`)) return;
  state.sheets[state.activeSheet] = '';
  imeInput.value = '';
  syncMobileZhInput(true);
  renderSheet(state.activeSheet);
  scheduleSave();
  showToast(`已清空${sideName}`);
  focusEditor();
}

function handlePrint() {
  closeAllPopovers();
  if (state.mode === 'en') {
    rebalanceEnglishP3ToP4(false, true);
    renderEnglishPrintLayer(true);
  }
  window.print();
}

document.getElementById('act-load-sample').addEventListener('click', handleLoadSample);
document.getElementById('act-copy').addEventListener('click', handleCopyText);
document.getElementById('act-export-txt').addEventListener('click', handleExportTxt);
document.getElementById('act-clear').addEventListener('click', handleClearSheet);
btnPrint.addEventListener('click', handlePrint);

mActLoadSample?.addEventListener('click', handleLoadSample);
mActCopy?.addEventListener('click', handleCopyText);
mActExportTxt?.addEventListener('click', handleExportTxt);
mActClear?.addEventListener('click', handleClearSheet);
mActPrint?.addEventListener('click', handlePrint);

mActSig?.addEventListener('click', () => {
  closeAllPopovers();
  openMetaDialog('sig');
});
mActBarcode?.addEventListener('click', () => {
  closeAllPopovers();
  openMetaDialog('barcode');
});

function handleYearChange(val) {
  state.year = val;
  applyPrefs();
  scheduleSave();
}
selectYear.addEventListener('change', () => handleYearChange(selectYear.value));
mSelectYear?.addEventListener('change', () => handleYearChange(mSelectYear.value));

// 列印 A3 雙面 PDF（列印前強制重建英文向量紅線行，確保與 Ctrl+P 同步）
window.addEventListener('beforeprint', () => {
  if (state.mode === 'en') {
    rebalanceEnglishP3ToP4(false, true);
    renderEnglishPrintLayer(true);
  }
});

// 縮放控制
btnZoomOut.addEventListener('click', () => {
  const cur = getEffectiveScale();
  state.prefs.zoomMode = 'manual';
  const minZoom = isMobileLayout() ? 0.25 : 0.5;
  state.prefs.manualZoom = Math.max(minZoom, Number((cur - 0.1).toFixed(2)));
  updateZoom();
  scheduleSave();
});

btnZoomIn.addEventListener('click', () => {
  const cur = getEffectiveScale();
  state.prefs.zoomMode = 'manual';
  state.prefs.manualZoom = Math.min(1.6, Number((cur + 0.1).toFixed(2)));
  updateZoom();
  scheduleSave();
});

btnZoomFit.addEventListener('click', () => {
  if (isMobileLayout()) {
    if (state.prefs.zoomMode === 'fit') {
      state.prefs.zoomMode = 'overview';
    } else if (state.prefs.zoomMode === 'overview') {
      state.prefs.zoomMode = 'manual';
      state.prefs.manualZoom = 1;
    } else {
      state.prefs.zoomMode = 'fit';
    }
  } else {
    if (state.prefs.zoomMode === 'fit') {
      state.prefs.zoomMode = 'manual';
      state.prefs.manualZoom = 1;
    } else {
      state.prefs.zoomMode = 'fit';
    }
  }
  updateZoom();
  requestAnimationFrame(scrollToStartEdge);
  scheduleSave();
});

// ============================================================================
// 考生簽名與條碼編輯彈窗
// ============================================================================
let dialogMode = 'sig';

function openMetaDialog(mode) {
  dialogMode = mode;
  metaDialog.hidden = false;
  if (mode === 'sig') {
    metaDialogTitle.textContent = '考生簽名欄';
    fieldSigWrap.hidden = false;
    fieldNoWrap.hidden = true;
    fieldNameWrap.hidden = true;
    inputSignature.value = state.signature;
    inputSignature.focus();
  } else {
    metaDialogTitle.textContent = '模擬應試號碼與姓名';
    fieldSigWrap.hidden = true;
    fieldNoWrap.hidden = false;
    fieldNameWrap.hidden = false;
    inputCandNo.value = state.candidateNo;
    inputCandName.value = state.candidateName;
    inputCandNo.focus();
  }
}

function closeMetaDialog() {
  metaDialog.hidden = true;
  focusEditor();
}

sigField.addEventListener('click', () => openMetaDialog('sig'));
barcodeBox.addEventListener('click', () => openMetaDialog('barcode'));
metaDialogCancel.addEventListener('click', closeMetaDialog);
metaDialog.addEventListener('click', (e) => {
  if (e.target === metaDialog) closeMetaDialog();
});

metaDialogForm.addEventListener('submit', (e) => {
  e.preventDefault();
  if (dialogMode === 'sig') {
    state.signature = inputSignature.value.trim();
  } else {
    state.candidateNo = inputCandNo.value.trim() || '10040114';
    state.candidateName = inputCandName.value.trim() || '練習考生';
  }
  applyPrefs();
  scheduleSave();
  closeMetaDialog();
});

// ============================================================================
// 90 分鐘考試計時器
// ============================================================================
function renderTimer() {
  const m = Math.floor(remainingSec / 60);
  const s = remainingSec % 60;
  timerDisplay.textContent = `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
  timerPill.classList.toggle('is-running', timerRunning);
  timerPill.classList.toggle('is-urgent', remainingSec <= 10 * 60 && remainingSec > 0);
  iconTimerPlay.hidden = timerRunning;
  iconTimerPause.hidden = !timerRunning;
}

btnTimerToggle.addEventListener('click', () => {
  timerRunning = !timerRunning;
  if (timerRunning) {
    if (remainingSec <= 0) remainingSec = examSecondsForMode();
    timerInterval = setInterval(() => {
      remainingSec -= 1;
      if (remainingSec <= 0) {
        remainingSec = 0;
        timerRunning = false;
        clearInterval(timerInterval);
        const totalMin = state.mode === 'en' ? 100 : 90;
        showToast(`${totalMin} 分鐘作答時間結束！`, 4000);
      }
      renderTimer();
    }, 1000);
  } else {
    clearInterval(timerInterval);
  }
  renderTimer();
});

btnTimerReset.addEventListener('click', () => {
  timerRunning = false;
  clearInterval(timerInterval);
  remainingSec = examSecondsForMode();
  renderTimer();
  showToast(state.mode === 'en' ? '計時器已重設為 100:00' : '計時器已重設為 90:00');
});

// ============================================================================
// 手機虛擬鍵盤高度適配（visualViewport）
// ============================================================================
function setupVisualViewport() {
  const syncViewport = () => {
    const vv = window.visualViewport;
    if (!vv) {
      document.documentElement.style.setProperty('--app-h', '100dvh');
      document.body.classList.remove('is-keyboard-open');
      return;
    }
    const h = Math.round(vv.height);
    document.documentElement.style.setProperty('--app-h', `${h}px`);
    const keyboardOpen = isMobileLayout() && window.innerHeight - vv.height > 120;
    document.body.classList.toggle('is-keyboard-open', keyboardOpen);
    if (!punctPopover.hidden) {
      positionPunctPopover();
    }
    if (state.mode === 'zh' && !isMobileZhEdit()) {
      positionImeInput();
    }
  };

  if (window.visualViewport) {
    window.visualViewport.addEventListener('resize', syncViewport);
    window.visualViewport.addEventListener('scroll', syncViewport);
  }
  window.addEventListener('resize', () => {
    syncViewport();
    updateZoom();
    if (!punctPopover.hidden) {
      positionPunctPopover();
    }
    if (state.mode === 'en') {
      updateEnglishUI();
    }
  });
  syncViewport();
}

// ============================================================================
// 全域視窗事件與啟動
// ============================================================================
deskScroller.addEventListener('scroll', () => positionImeInput(), { passive: true });

buildStaticRulers();
engInputP3.value = state.english.p3;
engInputP4.value = state.english.p4;
renderSheet('front');
renderSheet('back');
switchMode(state.mode);
syncMobileZhInput(false);
renderTimer();
setupVisualViewport();
updateZoom();
requestAnimationFrame(scrollToStartEdge);
