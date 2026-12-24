import {
  SpreadsheetEngine,
  colToIndex,
  indexToCol,
  cellKey,
  parseKey,
  a1Ref,
  parseA1,
  isNumericString,
  normalizeArabic,
  shiftFormulaRefs,
  extractFormulaRefs,
  FUNCTION_CATALOG,
} from "./engine.js";
import {
  exportWorkbookXlsx,
  importWorkbookXlsx,
  exportSheetCsv,
  parseCsvText,
} from "./io.js";
import {
  buildCondCache,
  evaluateCondFormat,
  openCondFormatModal,
  openValidationModal,
  openAuditModal,
  openFindReplaceModal,
  sortSheetByColumn,
  openDedupeModal,
  openTextToColsModal,
  openPivotSummaryModal,
  openChartModal,
  openFunctionBrowserModal,
  openPrintModal,
  openTemplatesModal,
} from "./features.js";

const AUTOSAVE_KEY = "jadwalpro_autosave_v1";
const MAX_UNDO = 30;
const DEFAULT_ROWS = 120;
const DEFAULT_COLS = 26;
const DEFAULT_COL_W = 104;
const DEFAULT_ROW_H = 26;
const ROW_HEAD_W = 46;
const COL_HEAD_H = 26;

const engine = new SpreadsheetEngine();

function createEmptySheet(name = "ورقة 1") {
  return {
    name,
    rows: DEFAULT_ROWS,
    cols: DEFAULT_COLS,
    dir: "rtl",
    tabColor: null,
    raw: new Map(),
    styles: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    merges: [],
    hiddenRows: new Set(),
    freeze: { rows: 0, cols: 0 },
    filter: { enabled: false, row: 0, rules: new Map() },
    validations: new Map(),
    condRules: [],
    auditFlags: new Map(),
  };
}

const state = {
  docTitle: "مصنف جديد",
  activeSheetIndex: 0,
  showGridlines: true,
  zoom: 1,
  darkTheme: false,
  sheets: [createEmptySheet("ورقة 1")],
};

let active = { r: 0, c: 0 };
let anchor = { r: 0, c: 0 };
let isSelecting = false;
let isEditing = false;
let activeEditor = null;
let undoStack = [];
let redoStack = [];
let internalClip = null;
let painterStyle = null;
let suggestIndex = 0;
let currentSuggestions = [];
let autosaveTimer = null;
let activeModalClose = null;
let isFilling = false;
let fillOriginBounds = null;
let fillTargetBounds = null;
let resizeDrag = null;

/* ==================== DOM Refs ==================== */
const docTitleInput = document.getElementById("doc-title");
const table = document.getElementById("grid-table");
const gridWrap = document.getElementById("grid-wrap");
const fillHandle = document.getElementById("fill-handle");
const cellRefInput = document.getElementById("cell-ref");
const formulaInput = document.getElementById("formula-input");
const formulaSuggest = document.getElementById("formula-suggest");
const sheetTabsEl = document.getElementById("sheet-tabs");
const statusMsg = document.getElementById("status-msg");
const statusAutosave = document.getElementById("status-autosave");
const statusStats = document.getElementById("status-stats");
const zoomLabel = document.getElementById("zoom-label");
const fileImport = document.getElementById("file-import");
const dropdownMenu = document.getElementById("dropdown-menu");
const contextMenu = document.getElementById("context-menu");
const filterPopup = document.getElementById("filter-popup");
const modalOverlay = document.getElementById("modal-overlay");
const modalBox = document.getElementById("modal-box");
const modalTitle = document.getElementById("modal-title");
const modalBody = document.getElementById("modal-body");
const modalFoot = document.getElementById("modal-foot");
const toastWrap = document.getElementById("toast-wrap");

/* ==================== Helpers ==================== */
function getActiveSheet() {
  return state.sheets[state.activeSheetIndex] || state.sheets[0];
}

function getColW(sheet, c) {
  return sheet.colWidths.get(c) || DEFAULT_COL_W;
}

function getRowH(sheet, r) {
  return sheet.rowHeights.get(r) || DEFAULT_ROW_H;
}

function getRangeBounds() {
  return {
    r1: Math.min(anchor.r, active.r),
    r2: Math.max(anchor.r, active.r),
    c1: Math.min(anchor.c, active.c),
    c2: Math.max(anchor.c, active.c),
  };
}

function getMergeAt(sheet, r, c) {
  for (const m of sheet.merges) {
    if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m;
  }
  return null;
}

function isTypingInInput(el) {
  if (!el) return false;
  if (el === formulaInput) return true;
  if (el.classList?.contains("cell-editor")) return true;
  const tag = el.tagName?.toUpperCase();
  return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT";
}

function toast(message, isErr = false) {
  const el = document.createElement("div");
  el.className = `toast${isErr ? " err" : ""}`;
  el.textContent = message;
  toastWrap.appendChild(el);
  statusMsg.textContent = message;
  setTimeout(() => el.remove(), isErr ? 4200 : 2800);
}

function hideMenus() {
  dropdownMenu.classList.add("hidden");
  contextMenu.classList.add("hidden");
  filterPopup.classList.add("hidden");
}

function showMenuAt(menuEl, x, y, items) {
  hideMenus();
  menuEl.innerHTML = "";
  for (const item of items) {
    if (item.sep) {
      const sep = document.createElement("div");
      sep.className = "menu-sep";
      menuEl.appendChild(sep);
      continue;
    }
    const btn = document.createElement("button");
    btn.className = "menu-item";
    btn.type = "button";
    btn.innerHTML = `<span>${item.label}</span>${item.hint ? `<span style="color:var(--muted);font-size:11px;">${item.hint}</span>` : ""}`;
    btn.addEventListener("click", () => {
      hideMenus();
      item.onClick();
    });
    menuEl.appendChild(btn);
  }
  menuEl.classList.remove("hidden");
  const rect = menuEl.getBoundingClientRect();
  let left = Math.min(x, window.innerWidth - rect.width - 8);
  let top = Math.min(y, window.innerHeight - rect.height - 8);
  if (left < 8) left = 8;
  if (top < 8) top = 8;
  menuEl.style.left = `${left}px`;
  menuEl.style.top = `${top}px`;
}

function openMenuUnderButton(btnEl, items) {
  const rect = btnEl.getBoundingClientRect();
  showMenuAt(dropdownMenu, rect.left, rect.bottom + 4, items);
}

function openModal({ title, bodyHtml, buttons = [], wide = false, onMount = null, onClose = null }) {
  hideMenus();
  modalTitle.textContent = title;
  modalBody.innerHTML = bodyHtml;
  modalBox.classList.toggle("wide", wide);
  modalFoot.innerHTML = "";
  activeModalClose = onClose;

  for (const b of buttons) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `btn${b.primary ? " btn-primary" : ""}`;
    btn.textContent = b.label;
    btn.addEventListener("click", () => b.onClick(modalBox));
    modalFoot.appendChild(btn);
  }
  modalOverlay.classList.remove("hidden");
  if (onMount) onMount(modalBox);
}

function closeModal() {
  if (activeModalClose) {
    const fn = activeModalClose;
    activeModalClose = null;
    fn();
  }
  modalOverlay.classList.add("hidden");
}

document.getElementById("modal-close").addEventListener("click", closeModal);
modalOverlay.addEventListener("mousedown", (e) => {
  if (e.target === modalOverlay) closeModal();
});

/* ==================== Serialization (Undo & Autosave) ==================== */
function serializeState() {
  return JSON.stringify({
    docTitle: state.docTitle,
    activeSheetIndex: state.activeSheetIndex,
    showGridlines: state.showGridlines,
    darkTheme: state.darkTheme,
    zoom: state.zoom,
    sheets: state.sheets.map((sh) => ({
      name: sh.name,
      rows: sh.rows,
      cols: sh.cols,
      dir: sh.dir,
      tabColor: sh.tabColor,
      raw: Array.from(sh.raw.entries()),
      styles: Array.from(sh.styles.entries()),
      colWidths: Array.from(sh.colWidths.entries()),
      rowHeights: Array.from(sh.rowHeights.entries()),
      merges: sh.merges,
      hiddenRows: Array.from(sh.hiddenRows.values()),
      freeze: sh.freeze,
      filter: {
        enabled: sh.filter.enabled,
        row: sh.filter.row,
        rules: Array.from(sh.filter.rules.entries()).map(([c, s]) => [c, Array.from(s)]),
      },
      validations: Array.from(sh.validations.entries()),
      condRules: sh.condRules || [],
    })),
  });
}

function hydrateState(jsonStr) {
  const data = JSON.parse(jsonStr);
  state.docTitle = data.docTitle || "مصنف جديد";
  state.showGridlines = data.showGridlines !== false;
  state.darkTheme = Boolean(data.darkTheme);
  state.zoom = Math.max(0.6, Math.min(1.6, Number(data.zoom) || 1));
  state.sheets = (data.sheets || []).map((s) => ({
    name: s.name || "ورقة 1",
    rows: s.rows || DEFAULT_ROWS,
    cols: s.cols || DEFAULT_COLS,
    dir: s.dir === "ltr" ? "ltr" : "rtl",
    tabColor: s.tabColor || null,
    raw: new Map(s.raw || []),
    styles: new Map(s.styles || []),
    colWidths: new Map(s.colWidths || []),
    rowHeights: new Map(s.rowHeights || []),
    merges: s.merges || [],
    hiddenRows: new Set(s.hiddenRows || []),
    freeze: s.freeze || { rows: 0, cols: 0 },
    filter: {
      enabled: Boolean(s.filter?.enabled),
      row: s.filter?.row ?? 0,
      rules: new Map((s.filter?.rules || []).map(([c, arr]) => [c, new Set(arr)])),
    },
    validations: new Map(s.validations || []),
    condRules: s.condRules || [],
    auditFlags: new Map(),
  }));
  if (!state.sheets.length) state.sheets.push(createEmptySheet("ورقة 1"));
  state.activeSheetIndex = Math.min(data.activeSheetIndex || 0, state.sheets.length - 1);
  docTitleInput.value = state.docTitle;
  document.body.classList.toggle("theme-dark", state.darkTheme);
  applyZoom();
  engine.syncAllSheets(state.sheets);
}

function pushUndo() {
  try {
    undoStack.push(serializeState());
    if (undoStack.length > MAX_UNDO) undoStack.shift();
    redoStack = [];
  } catch {
    /* ignore */
  }
}

function undo() {
  if (!undoStack.length) {
    toast("لا توجد خطوات للتراجع عنها.");
    return;
  }
  redoStack.push(serializeState());
  const snap = undoStack.pop();
  hydrateState(snap);
  renderSheetTabs();
  rebuildGrid();
  scheduleAutosave();
  toast("تم التراجع.");
}

function redo() {
  if (!redoStack.length) {
    toast("لا توجد خطوات للإعادة.");
    return;
  }
  undoStack.push(serializeState());
  const snap = redoStack.pop();
  hydrateState(snap);
  renderSheetTabs();
  rebuildGrid();
  scheduleAutosave();
  toast("تمت الإعادة.");
}

function scheduleAutosave() {
  statusAutosave.textContent = "جاري الحفظ...";
  clearTimeout(autosaveTimer);
  autosaveTimer = setTimeout(() => {
    try {
      localStorage.setItem(AUTOSAVE_KEY, serializeState());
      statusAutosave.textContent = "تم الحفظ تلقائياً";
    } catch {
      statusAutosave.textContent = "تعذّر الحفظ التلقائي";
    }
  }, 900);
}

/* ==================== Grid Building & Rendering ==================== */
function rowPassesFilter(sheet, r) {
  if (!sheet.filter?.enabled) return true;
  if (r <= sheet.filter.row) return true;
  for (const [colIdx, allowedSet] of sheet.filter.rules.entries()) {
    if (!allowedSet || allowedSet.size === 0) return false;
    const disp = String(engine.getDisplay(sheet, r, colIdx).display ?? "");
    const key = disp === "" ? "(فارغ)" : disp;
    if (!allowedSet.has(key)) return false;
  }
  return true;
}

function applyDirection() {
  const sheet = getActiveSheet();
  document.documentElement.dir = sheet.dir;
  document.getElementById("btn-dir").textContent = sheet.dir === "rtl" ? "RTL" : "LTR";
}

function applyZoom() {
  table.style.zoom = String(state.zoom);
  zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;
  positionFillHandle();
}

function getCellEl(r, c) {
  return table.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
}

function rebuildGrid() {
  const sheet = getActiveSheet();
  applyDirection();
  table.classList.toggle("no-gridlines", !state.showGridlines);

  const mergeHead = new Map();
  const skip = new Set();
  for (const m of sheet.merges) {
    mergeHead.set(cellKey(m.r1, m.c1), m);
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r !== m.r1 || c !== m.c1) skip.add(cellKey(r, c));
      }
    }
  }

  const colOffsets = [];
  let cx = ROW_HEAD_W;
  for (let c = 0; c < sheet.cols; c++) {
    colOffsets.push(cx);
    cx += getColW(sheet, c);
  }

  const rowOffsets = [];
  let ry = COL_HEAD_H;
  for (let r = 0; r < sheet.rows; r++) {
    rowOffsets.push(ry);
    if (!sheet.hiddenRows.has(r) && rowPassesFilter(sheet, r)) {
      ry += getRowH(sheet, r);
    }
  }

  const freezeRows = Math.min(sheet.freeze?.rows || 0, sheet.rows);
  const freezeCols = Math.min(sheet.freeze?.cols || 0, sheet.cols);

  const frag = document.createDocumentFragment();
  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");

  const corner = document.createElement("th");
  corner.className = "corner";
  corner.title = "تحديد الكل";
  headRow.appendChild(corner);

  for (let c = 0; c < sheet.cols; c++) {
    const th = document.createElement("th");
    const w = getColW(sheet, c);
    th.style.width = `${w}px`;
    th.style.minWidth = `${w}px`;
    th.textContent = indexToCol(c);
    th.dataset.col = String(c);
    if (c < freezeCols) {
      th.style.position = "sticky";
      th.style.insetInlineStart = `${colOffsets[c]}px`;
      th.style.zIndex = "14";
    }
    const resizer = document.createElement("div");
    resizer.className = "col-resizer";
    resizer.dataset.col = String(c);
    th.appendChild(resizer);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  frag.appendChild(thead);

  const tbody = document.createElement("tbody");
  for (let r = 0; r < sheet.rows; r++) {
    if (sheet.hiddenRows.has(r) || !rowPassesFilter(sheet, r)) continue;
    const tr = document.createElement("tr");
    const h = getRowH(sheet, r);
    tr.style.height = `${h}px`;

    const rh = document.createElement("th");
    rh.className = "row-head";
    rh.style.height = `${h}px`;
    rh.textContent = String(r + 1);
    rh.dataset.row = String(r);
    if (r < freezeRows) {
      rh.style.position = "sticky";
      rh.style.top = `${rowOffsets[r]}px`;
      rh.style.zIndex = "13";
    }
    const rr = document.createElement("div");
    rr.className = "row-resizer";
    rr.dataset.row = String(r);
    rh.appendChild(rr);
    tr.appendChild(rh);

    for (let c = 0; c < sheet.cols; c++) {
      const k = cellKey(r, c);
      if (skip.has(k)) continue;
      const td = document.createElement("td");
      td.dataset.r = String(r);
      td.dataset.c = String(c);
      const m = mergeHead.get(k);
      if (m) {
        if (m.r2 > m.r1) td.rowSpan = m.r2 - m.r1 + 1;
        if (m.c2 > m.c1) td.colSpan = m.c2 - m.c1 + 1;
      }

      const isFR = r < freezeRows;
      const isFC = c < freezeCols;
      if (isFR && isFC) {
        td.classList.add("frozen-corner");
        td.style.top = `${rowOffsets[r]}px`;
        td.style.insetInlineStart = `${colOffsets[c]}px`;
      } else if (isFR) {
        td.classList.add("frozen-row");
        td.style.top = `${rowOffsets[r]}px`;
      } else if (isFC) {
        td.classList.add("frozen-col");
        td.style.insetInlineStart = `${colOffsets[c]}px`;
      }

      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  frag.appendChild(tbody);

  table.innerHTML = "";
  table.appendChild(frag);
  renderValues();
  renderSelection();
}

function applyBorderCss(td, borders) {
  td.style.borderTop = "";
  td.style.borderBottom = "";
  td.style.borderLeft = "";
  td.style.borderRight = "";
  if (!borders) return;
  const toCss = (s) => {
    if (!s) return "";
    const w = s.style === "medium" ? "2px" : s.style === "thick" ? "3px" : "1px";
    const t = s.style === "dashed" ? "dashed" : s.style === "dotted" ? "dotted" : "solid";
    return `${w} ${t} ${s.color || "#333333"}`;
  };
  if (borders.top) td.style.borderTop = toCss(borders.top);
  if (borders.bottom) td.style.borderBottom = toCss(borders.bottom);
  if (borders.left) td.style.borderLeft = toCss(borders.left);
  if (borders.right) td.style.borderRight = toCss(borders.right);
}

function renderValues() {
  const sheet = getActiveSheet();
  const condCache = buildCondCache(sheet, engine);
  const cells = table.querySelectorAll("td[data-r]");

  for (const td of cells) {
    if (td.classList.contains("editing")) continue;
    const r = Number(td.dataset.r);
    const c = Number(td.dataset.c);
    const k = cellKey(r, c);
    const st = sheet.styles.get(k);
    const res = engine.getDisplay(sheet, r, c);
    const cf = evaluateCondFormat(sheet, r, c, res.isError ? "" : res.value, condCache);

    td.style.fontFamily = st?.fontFamily || "";
    td.style.fontSize = st?.fontSize ? `${st.fontSize}px` : "";
    td.style.fontWeight = cf?.bold ? "700" : st?.bold ? "700" : "";
    td.style.fontStyle = st?.italic ? "italic" : "";
    td.style.textDecoration = st?.underline ? "underline" : "";
    td.style.color = cf?.color || st?.color || "";
    td.style.background = cf?.bg || st?.bg || "";
    td.style.textAlign = st?.align || "";
    td.style.verticalAlign = st?.valign || "";
    td.classList.toggle("wrap", Boolean(st?.wrap));
    td.classList.toggle("error-cell", Boolean(res.isError));
    applyBorderCss(td, st?.borders);

    const auditNote = sheet.auditFlags?.get(k);
    td.classList.toggle("audit-flag", Boolean(auditNote));
    td.title = auditNote || (res.isError ? `خطأ في المعادلة: ${res.raw}` : "");

    const textStr = res.display ?? "";
    const needsWrapper = Boolean(cf?.dataBar) || Boolean(st?.rotation) || (sheet.filter?.enabled && r === sheet.filter.row);

    if (!needsWrapper) {
      td.textContent = textStr;
    } else {
      td.innerHTML = "";
      if (cf?.dataBar) {
        const bar = document.createElement("div");
        bar.className = "data-bar-bg";
        bar.style.width = `${cf.dataBar.pct}%`;
        bar.style.background = cf.dataBar.color;
        td.appendChild(bar);
      }
      const span = document.createElement("span");
      span.className = "cell-text";
      if (st?.rotation === 45) span.classList.add("rot-45");
      else if (st?.rotation === 90) span.classList.add("rot-90");
      span.textContent = textStr;
      td.appendChild(span);

      if (sheet.filter?.enabled && r === sheet.filter.row) {
        const fb = document.createElement("button");
        fb.type = "button";
        fb.className = `filter-btn${sheet.filter.rules.has(c) ? " filtered" : ""}`;
        fb.textContent = "▾";
        fb.title = "تصفية العمود";
        fb.addEventListener("mousedown", (e) => {
          e.stopPropagation();
          openFilterPopup(c, fb);
        });
        td.appendChild(fb);
      }
    }
  }
  updateStats();
  positionFillHandle();
}

function renderSelection() {
  const sheet = getActiveSheet();
  table.querySelectorAll(".active, .in-range, .active-head, .cell-dropdown-btn").forEach((el) => {
    if (el.classList.contains("cell-dropdown-btn")) el.remove();
    else el.classList.remove("active", "in-range", "active-head");
  });

  const { r1, r2, c1, c2 } = getRangeBounds();
  for (let r = r1; r <= r2; r++) {
    const rh = table.querySelector(`th.row-head[data-row="${r}"]`);
    if (rh) rh.classList.add("active-head");
    for (let c = c1; c <= c2; c++) {
      const td = getCellEl(r, c);
      if (td) td.classList.add("in-range");
    }
  }
  for (let c = c1; c <= c2; c++) {
    const ch = table.querySelector(`thead th[data-col="${c}"]`);
    if (ch) ch.classList.add("active-head");
  }

  const m = getMergeAt(sheet, active.r, active.c);
  const headR = m ? m.r1 : active.r;
  const headC = m ? m.c1 : active.c;
  const activeTd = getCellEl(headR, headC);
  if (activeTd) {
    activeTd.classList.add("active");
    activeTd.scrollIntoView({ block: "nearest", inline: "nearest" });

    const rule = sheet.validations.get(cellKey(headR, headC));
    if (rule?.type === "list" && rule.values?.length) {
      const dBtn = document.createElement("button");
      dBtn.type = "button";
      dBtn.className = "cell-dropdown-btn";
      dBtn.textContent = "▾";
      dBtn.addEventListener("mousedown", (e) => {
        e.stopPropagation();
        const rect = dBtn.getBoundingClientRect();
        showMenuAt(
          dropdownMenu,
          rect.left - 120,
          rect.bottom + 2,
          rule.values.map((val) => ({
            label: val,
            onClick: () => {
              commitCellWithUndo(headR, headC, val);
              renderValues();
              renderSelection();
            },
          }))
        );
      });
      activeTd.appendChild(dBtn);
    }
  }

  cellRefInput.value = r1 === r2 && c1 === c2 ? a1Ref(headR, headC) : `${a1Ref(r1, c1)}:${a1Ref(r2, c2)}`;
  formulaInput.value = sheet.raw.get(cellKey(headR, headC)) ?? "";

  syncToolbarFromCell(sheet, headR, headC);
  highlightFormulaRefs(formulaInput.value);
  updateStats();
  positionFillHandle();
}

function positionFillHandle() {
  if (isEditing) {
    fillHandle.style.display = "none";
    return;
  }
  const b = getRangeBounds();
  const sheet = getActiveSheet();
  const cornerTd = getCellEl(b.r2, b.c2) || getCellEl(active.r, active.c);
  if (!cornerTd) {
    fillHandle.style.display = "none";
    return;
  }
  const cr = cornerTd.getBoundingClientRect();
  const wr = gridWrap.getBoundingClientRect();
  if (cr.bottom < wr.top + COL_HEAD_H || cr.top > wr.bottom || cr.right < wr.left || cr.left > wr.right) {
    fillHandle.style.display = "none";
    return;
  }
  fillHandle.style.position = "fixed";
  fillHandle.style.display = "block";
  const x = sheet.dir === "rtl" ? cr.left - 4 : cr.right - 4;
  fillHandle.style.left = `${x}px`;
  fillHandle.style.top = `${cr.bottom - 4}px`;
}

function highlightFormulaRefs(formula) {
  table.querySelectorAll(".ref-hl-0, .ref-hl-1, .ref-hl-2, .ref-hl-3").forEach((el) => {
    el.classList.remove("ref-hl-0", "ref-hl-1", "ref-hl-2", "ref-hl-3");
  });
  if (typeof formula !== "string" || !formula.startsWith("=")) return;
  const refs = extractFormulaRefs(formula);
  refs.forEach((rg, idx) => {
    const cls = `ref-hl-${idx % 4}`;
    for (let r = rg.r1; r <= rg.r2; r++) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        const td = getCellEl(r, c);
        if (td) td.classList.add(cls);
      }
    }
  });
}

function syncToolbarFromCell(sheet, r, c) {
  const st = sheet.styles.get(cellKey(r, c)) || {};
  document.getElementById("fmt-font").value = st.fontFamily || "Segoe UI";
  document.getElementById("fmt-size").value = String(st.fontSize || 13);
  document.getElementById("btn-bold").classList.toggle("is-on", Boolean(st.bold));
  document.getElementById("btn-italic").classList.toggle("is-on", Boolean(st.italic));
  document.getElementById("btn-underline").classList.toggle("is-on", Boolean(st.underline));
  document.getElementById("btn-wrap").classList.toggle("is-on", Boolean(st.wrap));
  document.getElementById("fmt-num").value = st.numFmt || "General";
  document.getElementById("btn-format-painter").classList.toggle("is-on", Boolean(painterStyle));
  document.getElementById("btn-filter").classList.toggle("is-on", Boolean(sheet.filter?.enabled));
}

function updateStats() {
  const sheet = getActiveSheet();
  const b = getRangeBounds();
  if (b.r1 === b.r2 && b.c1 === b.c2) {
    statusStats.textContent = "";
    return;
  }
  const nums = [];
  let count = 0;
  for (let r = b.r1; r <= b.r2; r++) {
    for (let c = b.c1; c <= b.c2; c++) {
      const ev = engine.getEvaluated(sheet, r, c);
      if (ev.value !== "" && ev.value !== null && ev.value !== undefined) count++;
      if (!ev.isError && typeof ev.value === "number" && Number.isFinite(ev.value)) nums.push(ev.value);
    }
  }
  const parts = [`<span>العدد: <b>${count}</b></span>`];
  if (nums.length) {
    const sum = nums.reduce((a, x) => a + x, 0);
    const avg = sum / nums.length;
    parts.push(`<span>المجموع: <b>${Math.round(sum * 1e6) / 1e6}</b></span>`);
    parts.push(`<span>المتوسط: <b>${Math.round(avg * 1e6) / 1e6}</b></span>`);
    parts.push(`<span>أدنى: <b>${Math.min(...nums)}</b></span>`);
    parts.push(`<span>أعلى: <b>${Math.max(...nums)}</b></span>`);
  }
  statusStats.innerHTML = parts.join("");
}

/* ==================== Sheet Tabs ==================== */
function renderSheetTabs() {
  sheetTabsEl.innerHTML = "";
  state.sheets.forEach((sh, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `sheet-tab${idx === state.activeSheetIndex ? " active" : ""}`;
    btn.textContent = sh.name;
    if (sh.tabColor) btn.style.borderBottomColor = sh.tabColor;
    btn.addEventListener("click", () => switchSheet(idx));
    btn.addEventListener("dblclick", () => renameSheetPrompt(idx));
    btn.addEventListener("contextmenu", (e) => {
      e.preventDefault();
      showMenuAt(contextMenu, e.clientX, e.clientY, [
        { label: "إعادة تسمية", onClick: () => renameSheetPrompt(idx) },
        { label: "تكرار الشيت", onClick: () => duplicateSheet(idx) },
        { label: "تغيير اتجاه (RTL/LTR)", onClick: () => toggleSheetDir(idx) },
        {
          label: "تلوين التبويب (أخضر)",
          onClick: () => {
            state.sheets[idx].tabColor = "#107c55";
            renderSheetTabs();
            scheduleAutosave();
          },
        },
        {
          label: "تلوين التبويب (أزرق)",
          onClick: () => {
            state.sheets[idx].tabColor = "#2563eb";
            renderSheetTabs();
            scheduleAutosave();
          },
        },
        {
          label: "تلوين التبويب (برتقالي)",
          onClick: () => {
            state.sheets[idx].tabColor = "#d97706";
            renderSheetTabs();
            scheduleAutosave();
          },
        },
        { sep: true },
        { label: "حذف الشيت", onClick: () => deleteSheet(idx) },
      ]);
    });
    sheetTabsEl.appendChild(btn);
  });
}

function switchSheet(idx) {
  if (idx < 0 || idx >= state.sheets.length) return;
  if (isEditing && activeEditor) activeEditor.blur();
  state.activeSheetIndex = idx;
  active = { r: 0, c: 0 };
  anchor = { r: 0, c: 0 };
  renderSheetTabs();
  rebuildGrid();
  scheduleAutosave();
}

function uniqueSheetName(base) {
  let clean = String(base || "ورقة").replace(/[\\/*?:\[\]]/g, "_").trim().slice(0, 28) || "ورقة";
  const taken = new Set(state.sheets.map((s) => s.name.toLowerCase()));
  if (!taken.has(clean.toLowerCase())) return clean;
  let i = 2;
  while (taken.has(`${clean} ${i}`.toLowerCase())) i++;
  return `${clean} ${i}`;
}

function addSheet() {
  pushUndo();
  const sh = createEmptySheet(uniqueSheetName(`ورقة ${state.sheets.length + 1}`));
  state.sheets.push(sh);
  engine.addSheet(sh.name);
  switchSheet(state.sheets.length - 1);
  toast(`تم إنشاء "${sh.name}".`);
}

function renameSheetPrompt(idx) {
  const sh = state.sheets[idx];
  openModal({
    title: "إعادة تسمية الشيت",
    bodyHtml: `<label class="field"><span>الاسم الجديد</span><input id="rn-name" type="text" value="${sh.name.replace(/"/g, "&quot;")}" /></label>`,
    buttons: [
      { label: "إلغاء", onClick: closeModal },
      {
        label: "حفظ",
        primary: true,
        onClick: (root) => {
          const next = root.querySelector("#rn-name").value.replace(/[\\/*?:\[\]]/g, "_").trim();
          if (!next) return;
          if (state.sheets.some((s, i) => i !== idx && s.name.toLowerCase() === next.toLowerCase())) {
            toast("يوجد شيت آخر بنفس الاسم.", true);
            return;
          }
          pushUndo();
          const old = sh.name;
          sh.name = next;
          engine.renameSheet(old, next);
          renderSheetTabs();
          scheduleAutosave();
          closeModal();
        },
      },
    ],
    onMount: (root) => setTimeout(() => root.querySelector("#rn-name")?.focus(), 40),
  });
}

function duplicateSheet(idx) {
  pushUndo();
  const src = state.sheets[idx];
  const copy = createEmptySheet(uniqueSheetName(`${src.name} نسخة`));
  copy.rows = src.rows;
  copy.cols = src.cols;
  copy.dir = src.dir;
  copy.tabColor = src.tabColor;
  copy.raw = new Map(src.raw);
  copy.styles = new Map(JSON.parse(JSON.stringify(Array.from(src.styles.entries()))));
  copy.colWidths = new Map(src.colWidths);
  copy.rowHeights = new Map(src.rowHeights);
  copy.merges = JSON.parse(JSON.stringify(src.merges));
  copy.freeze = { ...src.freeze };
  copy.validations = new Map(src.validations);
  copy.condRules = JSON.parse(JSON.stringify(src.condRules || []));
  state.sheets.splice(idx + 1, 0, copy);
  engine.syncAllSheets(state.sheets);
  switchSheet(idx + 1);
  toast(`تم نسخ "${src.name}".`);
}

function deleteSheet(idx) {
  if (state.sheets.length <= 1) {
    toast("يجب أن يبقى شيت واحد على الأقل.");
    return;
  }
  pushUndo();
  const [removed] = state.sheets.splice(idx, 1);
  engine.removeSheet(removed.name);
  state.activeSheetIndex = Math.min(state.activeSheetIndex, state.sheets.length - 1);
  renderSheetTabs();
  rebuildGrid();
  scheduleAutosave();
  toast(`تم حذف "${removed.name}".`);
}

function toggleSheetDir(idx) {
  const sh = state.sheets[idx];
  sh.dir = sh.dir === "rtl" ? "ltr" : "rtl";
  if (idx === state.activeSheetIndex) rebuildGrid();
  scheduleAutosave();
}

/* ==================== Cell Commit & Validation ==================== */
function validateInputForCell(sheet, r, c, value) {
  if (value === "" || (typeof value === "string" && value.startsWith("="))) return true;
  const rule = sheet.validations.get(cellKey(r, c));
  if (!rule) return true;
  if (rule.type === "number") {
    const n = Number(String(value).trim());
    if (!Number.isFinite(n)) {
      toast("هذه الخلية تقبل أرقاماً فقط.", true);
      return false;
    }
    if (rule.op === "between" && (n < Math.min(rule.min, rule.max) || n > Math.max(rule.min, rule.max))) {
      toast(`القيمة يجب أن تكون بين ${rule.min} و ${rule.max}.`, true);
      return false;
    }
    if (rule.op === "greaterThan" && n <= rule.min) {
      toast(`القيمة يجب أن تكون أكبر من ${rule.min}.`, true);
      return false;
    }
    if (rule.op === "lessThan" && n >= rule.min) {
      toast(`القيمة يجب أن تكون أقل من ${rule.min}.`, true);
      return false;
    }
  }
  return true;
}

function commitCellWithUndo(r, c, value, pushHistory = true) {
  const sheet = getActiveSheet();
  const k = cellKey(r, c);
  const prev = sheet.raw.get(k) ?? "";
  if (prev === value) return false;
  if (!validateInputForCell(sheet, r, c, value)) return false;

  if (pushHistory) pushUndo();
  if (value === "") sheet.raw.delete(k);
  else sheet.raw.set(k, value);
  engine.setCell(sheet, r, c, value);
  if (sheet.auditFlags?.has(k)) sheet.auditFlags.delete(k);
  scheduleAutosave();
  return true;
}

/* ==================== Editing & Autocomplete ==================== */
function updateFormulaSuggestions(text, targetEl) {
  if (typeof text !== "string" || !text.startsWith("=")) {
    formulaSuggest.classList.add("hidden");
    return;
  }
  const cursor = targetEl.selectionStart ?? text.length;
  const before = text.slice(0, cursor);
  const m = before.match(/([A-Za-z][A-Za-z0-9_]*)$/);
  if (!m) {
    formulaSuggest.classList.add("hidden");
    return;
  }
  const prefix = m[1].toUpperCase();
  const prevChar = before[before.length - prefix.length - 1] || "=";
  if (!/[=(+\-*/,:;\s<>]/.test(prevChar)) {
    formulaSuggest.classList.add("hidden");
    return;
  }
  const matches = FUNCTION_CATALOG.filter((f) => f.name.startsWith(prefix)).slice(0, 8);
  if (!matches.length) {
    formulaSuggest.classList.add("hidden");
    return;
  }
  currentSuggestions = matches;
  suggestIndex = 0;
  formulaSuggest.innerHTML = matches
    .map(
      (f, i) =>
        `<div class="suggest-item${i === 0 ? " active" : ""}" data-si="${i}">
          <b>${f.name}</b>
          <span>${f.desc}</span>
        </div>`
    )
    .join("");
  formulaSuggest.classList.remove("hidden");

  formulaSuggest.querySelectorAll(".suggest-item").forEach((el) => {
    el.addEventListener("mousedown", (e) => {
      e.preventDefault();
      pickSuggestion(Number(el.dataset.si));
    });
  });
}

function pickSuggestion(idx) {
  const item = currentSuggestions[idx];
  if (!item) return;
  const cursor = formulaInput.selectionStart ?? formulaInput.value.length;
  const before = formulaInput.value.slice(0, cursor).replace(/([A-Za-z][A-Za-z0-9_]*)$/, `${item.name}(`);
  const after = formulaInput.value.slice(cursor);
  formulaInput.value = before + after;
  formulaInput.setSelectionRange(before.length, before.length);
  formulaSuggest.classList.add("hidden");
  formulaInput.focus();
}

function toggleAbsoluteRefAtCursor(inputEl) {
  const pos = inputEl.selectionStart ?? inputEl.value.length;
  const val = inputEl.value;
  const re = /\$?[A-Za-z]{1,3}\$?\d{1,7}/g;
  let m;
  while ((m = re.exec(val)) !== null) {
    if (pos >= m.index && pos <= m.index + m[0].length) {
      const tok = m[0];
      const parts = tok.match(/^(\$?)([A-Za-z]+)(\$?)(\d+)$/);
      if (!parts) return;
      let next;
      if (!parts[1] && !parts[3]) next = `$${parts[2]}$${parts[4]}`;
      else if (parts[1] && parts[3]) next = `${parts[2]}$${parts[4]}`;
      else if (!parts[1] && parts[3]) next = `$${parts[2]}${parts[4]}`;
      else next = `${parts[2]}${parts[4]}`;
      inputEl.value = val.slice(0, m.index) + next + val.slice(m.index + tok.length);
      inputEl.setSelectionRange(m.index, m.index + next.length);
      return;
    }
  }
}

function startEdit(initialChar = null) {
  if (isEditing) return;
  const sheet = getActiveSheet();
  const m = getMergeAt(sheet, active.r, active.c);
  const r = m ? m.r1 : active.r;
  const c = m ? m.c1 : active.c;
  const td = getCellEl(r, c);
  if (!td) return;

  isEditing = true;
  fillHandle.style.display = "none";
  const oldVal = sheet.raw.get(cellKey(r, c)) ?? "";

  td.classList.add("editing");
  td.textContent = "";
  const input = document.createElement("input");
  input.className = "cell-editor";
  input.value = initialChar !== null ? initialChar : oldVal;
  td.appendChild(input);
  input.focus();
  activeEditor = input;
  if (initialChar !== null) {
    input.setSelectionRange(input.value.length, input.value.length);
  }
  highlightFormulaRefs(input.value);

  const finish = (save, move = null) => {
    if (!isEditing) return;
    isEditing = false;
    activeEditor = null;
    td.classList.remove("editing");
    const nextVal = input.value;
    td.innerHTML = "";

    if (save) commitCellWithUndo(r, c, nextVal);
    renderValues();

    if (move === "down" && active.r < sheet.rows - 1) active = { r: r + (m ? m.r2 - m.r1 + 1 : 1), c };
    else if (move === "up" && active.r > 0) active = { r: r - 1, c };
    else if (move === "next") {
      const step = sheet.dir === "rtl" ? -1 : 1;
      const nc = c + step;
      if (nc >= 0 && nc < sheet.cols) active = { r, c: nc };
    }
    anchor = { ...active };
    renderSelection();
  };

  input.addEventListener("input", () => {
    formulaInput.value = input.value;
    highlightFormulaRefs(input.value);
  });

  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter") {
      e.preventDefault();
      finish(true, e.shiftKey ? "up" : "down");
    } else if (e.key === "Tab") {
      e.preventDefault();
      finish(true, "next");
    } else if (e.key === "Escape") {
      e.preventDefault();
      finish(false);
    } else if (e.key === "F4") {
      e.preventDefault();
      toggleAbsoluteRefAtCursor(input);
    }
  });

  input.addEventListener("blur", () => finish(true));
}

/* ==================== Formatting Actions ==================== */
function mutateSelectionStyle(mutator) {
  const sheet = getActiveSheet();
  const b = getRangeBounds();
  pushUndo();
  for (let r = b.r1; r <= b.r2; r++) {
    for (let c = b.c1; c <= b.c2; c++) {
      const k = cellKey(r, c);
      const cur = sheet.styles.get(k) ? JSON.parse(JSON.stringify(sheet.styles.get(k))) : {};
      mutator(cur, r, c, b);
      if (Object.keys(cur).length) sheet.styles.set(k, cur);
      else sheet.styles.delete(k);
    }
  }
  engine.syncAllSheets(state.sheets);
  renderValues();
  renderSelection();
  scheduleAutosave();
}

function toggleBoolStyle(prop) {
  const sheet = getActiveSheet();
  const firstSt = sheet.styles.get(cellKey(active.r, active.c));
  const nextVal = !firstSt?.[prop];
  mutateSelectionStyle((st) => {
    if (nextVal) st[prop] = true;
    else delete st[prop];
  });
}

function adjustDecimals(delta) {
  mutateSelectionStyle((st) => {
    let cur = st.numFmt || "General";
    if (cur === "General" || cur === "@") cur = "0";
    const useComma = cur.includes(",");
    const isPct = cur.includes("%");
    const match = cur.match(/0\.(0+)/);
    const curDec = match ? match[1].length : 0;
    const nextDec = Math.max(0, Math.min(6, curDec + delta));
    const zeros = nextDec > 0 ? `.${"0".repeat(nextDec)}` : "";
    if (isPct) st.numFmt = `0${zeros}%`;
    else if (useComma) st.numFmt = `#,##0${zeros}`;
    else st.numFmt = `0${zeros}`;
  });
}

function applyBordersPreset(preset) {
  const solid = { style: "thin", color: "#334155" };
  const thick = { style: "medium", color: "#1e293b" };
  mutateSelectionStyle((st, r, c, b) => {
    if (preset === "clear") {
      delete st.borders;
      return;
    }
    st.borders = st.borders || {};
    if (preset === "all") {
      st.borders = { top: solid, bottom: solid, left: solid, right: solid };
    } else if (preset === "outer") {
      if (r === b.r1) st.borders.top = thick;
      if (r === b.r2) st.borders.bottom = thick;
      if (c === b.c1) st.borders.left = thick;
      if (c === b.c2) st.borders.right = thick;
    } else if (preset === "bottom") {
      st.borders.bottom = thick;
    } else if (preset === "top-bottom") {
      st.borders.top = solid;
      st.borders.bottom = thick;
    }
  });
}

function toggleMerge() {
  const sheet = getActiveSheet();
  const b = getRangeBounds();
  pushUndo();

  const existingIdx = sheet.merges.findIndex(
    (m) => m.r1 <= b.r2 && m.r2 >= b.r1 && m.c1 <= b.c2 && m.c2 >= b.c1
  );
  if (existingIdx !== -1) {
    sheet.merges = sheet.merges.filter(
      (m) => !(m.r1 <= b.r2 && m.r2 >= b.r1 && m.c1 <= b.c2 && m.c2 >= b.c1)
    );
    rebuildGrid();
    scheduleAutosave();
    toast("تم إلغاء دمج الخلايا.");
    return;
  }

  if (b.r1 === b.r2 && b.c1 === b.c2) {
    toast("حدد خليتين أو أكثر للدمج.");
    return;
  }

  sheet.merges.push({ r1: b.r1, r2: b.r2, c1: b.c1, c2: b.c2 });

  const headKey = cellKey(b.r1, b.c1);
  const st = sheet.styles.get(headKey) || {};
  st.align = "center";
  st.valign = "middle";
  sheet.styles.set(headKey, st);

  for (let r = b.r1; r <= b.r2; r++) {
    for (let c = b.c1; c <= b.c2; c++) {
      if (r !== b.r1 || c !== b.c1) {
        sheet.raw.delete(cellKey(r, c));
        engine.setCell(sheet, r, c, "");
      }
    }
  }
  active = { r: b.r1, c: b.c1 };
  anchor = { r: b.r1, c: b.c1 };
  rebuildGrid();
  scheduleAutosave();
  toast("تم دمج وتوسيط الخلايا.");
}

/* ==================== Clipboard & Paste Special ==================== */
function captureClip(isCut = false) {
  const sheet = getActiveSheet();
  const b = getRangeBounds();
  const rows = [];
  const tsvLines = [];
  for (let r = b.r1; r <= b.r2; r++) {
    const rowCells = [];
    const tsvCols = [];
    for (let c = b.c1; c <= b.c2; c++) {
      const k = cellKey(r, c);
      const raw = sheet.raw.get(k) ?? "";
      const disp = engine.getDisplay(sheet, r, c).display ?? "";
      rowCells.push({
        raw,
        disp,
        style: sheet.styles.get(k) ? JSON.parse(JSON.stringify(sheet.styles.get(k))) : null,
      });
      tsvCols.push(disp);
    }
    rows.push(rowCells);
    tsvLines.push(tsvCols.join("\t"));
  }
  internalClip = { r0: b.r1, c0: b.c1, rows, isCut, srcSheetIdx: state.activeSheetIndex };
  navigator.clipboard?.writeText(tsvLines.join("\r\n")).catch(() => {});
  toast(isCut ? "تم القص." : "تم النسخ.");
}

async function applyPaste(mode = "all") {
  const sheet = getActiveSheet();
  if (internalClip && mode !== "external") {
    pushUndo();
    const { rows, r0, c0, isCut, srcSheetIdx } = internalClip;
    const tr = active.r;
    const tc = active.c;
    const srcSheet = state.sheets[srcSheetIdx];

    for (let i = 0; i < rows.length; i++) {
      for (let j = 0; j < rows[i].length; j++) {
        const destR = mode === "transpose" ? tr + j : tr + i;
        const destC = mode === "transpose" ? tc + i : tc + j;
        while (destR >= sheet.rows) sheet.rows += 20;
        while (destC >= sheet.cols) sheet.cols += 5;

        const item = rows[i][j];
        const dk = cellKey(destR, destC);

        if (mode === "values") {
          if (item.disp === "") sheet.raw.delete(dk);
          else sheet.raw.set(dk, item.disp);
        } else if (mode === "formats") {
          if (item.style) sheet.styles.set(dk, JSON.parse(JSON.stringify(item.style)));
          else sheet.styles.delete(dk);
        } else {
          let nextVal = item.raw;
          if (typeof nextVal === "string" && nextVal.startsWith("=") && !isCut && mode !== "transpose") {
            nextVal = shiftFormulaRefs(nextVal, destR - (r0 + i), destC - (c0 + j));
          }
          if (nextVal === "") sheet.raw.delete(dk);
          else sheet.raw.set(dk, nextVal);
          if (item.style) sheet.styles.set(dk, JSON.parse(JSON.stringify(item.style)));
          else sheet.styles.delete(dk);
        }
      }
    }

    if (isCut && srcSheet) {
      for (let i = 0; i < rows.length; i++) {
        for (let j = 0; j < rows[i].length; j++) {
          const sk = cellKey(r0 + i, c0 + j);
          if (srcSheetIdx === state.activeSheetIndex && r0 + i >= tr && r0 + i < tr + rows.length && c0 + j >= tc && c0 + j < tc + rows[0].length) {
            continue;
          }
          srcSheet.raw.delete(sk);
        }
      }
      internalClip = null;
    }

    engine.syncAllSheets(state.sheets);
    rebuildGrid();
    scheduleAutosave();
    return;
  }

  try {
    const text = await navigator.clipboard.readText();
    if (!text) return;
    pushUndo();
    const lines = text.replace(/\r\n/g, "\n").split("\n");
    lines.forEach((line, i) => {
      if (i === lines.length - 1 && line === "") return;
      const cols = line.split("\t");
      cols.forEach((val, j) => {
        const destR = active.r + i;
        const destC = active.c + j;
        while (destR >= sheet.rows) sheet.rows += 20;
        while (destC >= sheet.cols) sheet.cols += 5;
        const k = cellKey(destR, destC);
        if (val === "") sheet.raw.delete(k);
        else sheet.raw.set(k, val);
      });
    });
    engine.syncAllSheets(state.sheets);
    rebuildGrid();
    scheduleAutosave();
  } catch {
    toast("استخدم Ctrl+V للصق من الحافظة.");
  }
}

/* ==================== Structural Row/Col Ops ==================== */
function shiftMapRows(map, startRow, delta) {
  const next = new Map();
  for (const [k, v] of map.entries()) {
    const { r, c } = parseKey(k);
    if (delta < 0 && r >= startRow && r < startRow - delta) continue;
    next.set(cellKey(r >= startRow ? r + delta : r, c), v);
  }
  return next;
}

function shiftMapCols(map, startCol, delta) {
  const next = new Map();
  for (const [k, v] of map.entries()) {
    const { r, c } = parseKey(k);
    if (delta < 0 && c >= startCol && c < startCol - delta) continue;
    next.set(cellKey(r, c >= startCol ? c + delta : c), v);
  }
  return next;
}

function insertRow(atRow = active.r) {
  const sheet = getActiveSheet();
  pushUndo();
  sheet.raw = shiftMapRows(sheet.raw, atRow, 1);
  sheet.styles = shiftMapRows(sheet.styles, atRow, 1);
  sheet.validations = shiftMapRows(sheet.validations, atRow, 1);
  sheet.rows += 1;
  engine.syncAllSheets(state.sheets);
  rebuildGrid();
  scheduleAutosave();
  toast(`تم إدراج صف جديد عند الصف ${atRow + 1}.`);
}

function deleteRow(atRow = active.r) {
  const sheet = getActiveSheet();
  if (sheet.rows <= 2) return;
  pushUndo();
  sheet.raw = shiftMapRows(sheet.raw, atRow, -1);
  sheet.styles = shiftMapRows(sheet.styles, atRow, -1);
  sheet.validations = shiftMapRows(sheet.validations, atRow, -1);
  sheet.rows -= 1;
  active.r = Math.min(active.r, sheet.rows - 1);
  anchor.r = active.r;
  engine.syncAllSheets(state.sheets);
  rebuildGrid();
  scheduleAutosave();
  toast(`تم حذف الصف ${atRow + 1}.`);
}

function insertCol(atCol = active.c) {
  const sheet = getActiveSheet();
  pushUndo();
  sheet.raw = shiftMapCols(sheet.raw, atCol, 1);
  sheet.styles = shiftMapCols(sheet.styles, atCol, 1);
  sheet.validations = shiftMapCols(sheet.validations, atCol, 1);
  sheet.cols += 1;
  engine.syncAllSheets(state.sheets);
  rebuildGrid();
  scheduleAutosave();
  toast(`تم إدراج عمود جديد عند ${indexToCol(atCol)}.`);
}

function deleteCol(atCol = active.c) {
  const sheet = getActiveSheet();
  if (sheet.cols <= 2) return;
  pushUndo();
  sheet.raw = shiftMapCols(sheet.raw, atCol, -1);
  sheet.styles = shiftMapCols(sheet.styles, atCol, -1);
  sheet.validations = shiftMapCols(sheet.validations, atCol, -1);
  sheet.cols -= 1;
  active.c = Math.min(active.c, sheet.cols - 1);
  anchor.c = active.c;
  engine.syncAllSheets(state.sheets);
  rebuildGrid();
  scheduleAutosave();
  toast(`تم حذف العمود ${indexToCol(atCol)}.`);
}

function autoFitColumn(c) {
  const sheet = getActiveSheet();
  let maxLen = 4;
  for (let r = 0; r < sheet.rows; r++) {
    const d = engine.getDisplay(sheet, r, c).display ?? "";
    if (d.length > maxLen) maxLen = d.length;
  }
  const px = Math.max(64, Math.min(360, maxLen * 8.5 + 22));
  sheet.colWidths.set(c, Math.round(px));
  rebuildGrid();
  scheduleAutosave();
}

/* ==================== AutoFill ==================== */
function executeAutoFill(src, dst) {
  const sheet = getActiveSheet();
  const isDown = dst.r2 > src.r2;
  const isUp = dst.r1 < src.r1;
  const isRight = dst.c2 > src.c2;
  const isLeft = dst.c1 < src.c1;
  if (!isDown && !isUp && !isRight && !isLeft) return;

  pushUndo();
  const srcH = src.r2 - src.r1 + 1;
  const srcW = src.c2 - src.c1 + 1;

  for (let r = dst.r1; r <= dst.r2; r++) {
    for (let c = dst.c1; c <= dst.c2; c++) {
      if (r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2) continue;
      let sr = src.r1 + (((r - src.r1) % srcH) + srcH) % srcH;
      let sc = src.c1 + (((c - src.c1) % srcW) + srcW) % srcW;
      const srcKey = cellKey(sr, sc);
      const srcRaw = sheet.raw.get(srcKey) ?? "";
      const srcSt = sheet.styles.get(srcKey);
      let out = srcRaw;

      if (typeof srcRaw === "string" && srcRaw.startsWith("=")) {
        out = shiftFormulaRefs(srcRaw, r - sr, c - sc);
      } else if (srcH >= 2 && (isDown || isUp)) {
        const a = sheet.raw.get(cellKey(src.r1, sc));
        const b = sheet.raw.get(cellKey(src.r1 + 1, sc));
        if (isNumericString(a) && isNumericString(b)) {
          const diff = Number(b) - Number(a);
          const steps = r - src.r1;
          out = String(Math.round((Number(a) + diff * steps) * 1e8) / 1e8);
        }
      } else if (srcW >= 2 && (isRight || isLeft)) {
        const a = sheet.raw.get(cellKey(sr, src.c1));
        const b = sheet.raw.get(cellKey(sr, src.c1 + 1));
        if (isNumericString(a) && isNumericString(b)) {
          const diff = Number(b) - Number(a);
          const steps = c - src.c1;
          out = String(Math.round((Number(a) + diff * steps) * 1e8) / 1e8);
        }
      } else if (srcH === 1 && (isDown || isUp) && typeof srcRaw === "string") {
        const tm = srcRaw.match(/^(.*?)(\d+)$/);
        if (tm && !isNumericString(srcRaw)) {
          out = `${tm[1]}${Number(tm[2]) + (r - src.r1)}`;
        }
      }

      const dk = cellKey(r, c);
      if (out === "") sheet.raw.delete(dk);
      else sheet.raw.set(dk, out);
      if (srcSt) sheet.styles.set(dk, JSON.parse(JSON.stringify(srcSt)));
    }
  }

  engine.syncAllSheets(state.sheets);
  anchor = { r: dst.r1, c: dst.c1 };
  active = { r: dst.r2, c: dst.c2 };
  renderValues();
  renderSelection();
  scheduleAutosave();
  toast("تمت التعبئة التلقائية.");
}

/* ==================== Filter Popup ==================== */
function openFilterPopup(colIdx, anchorEl) {
  const sheet = getActiveSheet();
  const values = new Set();
  for (let r = sheet.filter.row + 1; r < sheet.rows; r++) {
    const raw = sheet.raw.get(cellKey(r, colIdx));
    if (raw === undefined || raw === "") {
      values.add("(فارغ)");
    } else {
      values.add(String(engine.getDisplay(sheet, r, colIdx).display ?? raw));
    }
  }
  const sortedVals = Array.from(values).sort((a, b) => a.localeCompare(b, "ar"));
  const activeSet = sheet.filter.rules.get(colIdx);

  filterPopup.innerHTML = `
    <div style="font-size:12px;font-weight:700;">تصفية العمود ${indexToCol(colIdx)}</div>
    <input id="fp-search" class="ctrl" type="text" placeholder="ابحث في القيم..." />
    <div class="field-row" style="gap:6px;">
      <button id="fp-all" class="btn btn-sm" type="button">تحديد الكل</button>
      <button id="fp-none" class="btn btn-sm" type="button">إلغاء الكل</button>
    </div>
    <div id="fp-list" class="filter-list"></div>
    <div class="field-row" style="justify-content:flex-end;">
      <button id="fp-cancel" class="btn btn-sm" type="button">إلغاء</button>
      <button id="fp-apply" class="btn btn-sm btn-primary" type="button">تطبيق</button>
    </div>
  `;

  const listEl = filterPopup.querySelector("#fp-list");
  const drawItems = (q = "") => {
    const nq = normalizeArabic(q);
    listEl.innerHTML = "";
    for (const v of sortedVals.slice(0, 150)) {
      if (nq && !normalizeArabic(v).includes(nq)) continue;
      const lbl = document.createElement("label");
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.value = v;
      cb.checked = activeSet ? activeSet.has(v) : true;
      lbl.appendChild(cb);
      lbl.appendChild(document.createTextNode(v));
      listEl.appendChild(lbl);
    }
  };
  drawItems();

  filterPopup.querySelector("#fp-search").addEventListener("input", (e) => drawItems(e.target.value));
  filterPopup.querySelector("#fp-all").addEventListener("click", () => {
    listEl.querySelectorAll("input[type=checkbox]").forEach((cb) => (cb.checked = true));
  });
  filterPopup.querySelector("#fp-none").addEventListener("click", () => {
    listEl.querySelectorAll("input[type=checkbox]").forEach((cb) => (cb.checked = false));
  });
  filterPopup.querySelector("#fp-cancel").addEventListener("click", hideMenus);
  filterPopup.querySelector("#fp-apply").addEventListener("click", () => {
    const checked = new Set();
    const allCbs = listEl.querySelectorAll("input[type=checkbox]");
    allCbs.forEach((cb) => {
      if (cb.checked) checked.add(cb.value);
    });
    if (checked.size === allCbs.length && !filterPopup.querySelector("#fp-search").value) {
      sheet.filter.rules.delete(colIdx);
    } else {
      sheet.filter.rules.set(colIdx, checked);
    }
    hideMenus();
    rebuildGrid();
    scheduleAutosave();
  });

  const rect = anchorEl.getBoundingClientRect();
  filterPopup.classList.remove("hidden");
  filterPopup.style.top = `${Math.min(rect.bottom + 4, window.innerHeight - 320)}px`;
  filterPopup.style.left = `${Math.max(8, Math.min(rect.left - 160, window.innerWidth - 235))}px`;
}

/* ==================== Context Object for features.js ==================== */
const featureCtx = {
  state,
  engine,
  getActiveSheet,
  getRangeBounds,
  pushUndo,
  renderValues,
  renderSelection,
  rebuildGrid,
  scheduleAutosave,
  openModal,
  closeModal,
  toast,
  goToCell: (r, c) => {
    active = { r, c };
    anchor = { r, c };
    renderSelection();
  },
  switchSheet,
  insertFormulaText: (txt) => {
    formulaInput.value = txt;
    formulaInput.focus();
  },
  addNewSheetWithData: (name, headers, rows) => {
    pushUndo();
    const sh = createEmptySheet(uniqueSheetName(name));
    headers.forEach((h, c) => {
      sh.raw.set(cellKey(0, c), String(h));
      sh.styles.set(cellKey(0, c), { bold: true, bg: "#e6f4ee", align: "center" });
    });
    rows.forEach((rowArr, idx) => {
      rowArr.forEach((v, c) => {
        sh.raw.set(cellKey(idx + 1, c), String(v ?? ""));
      });
    });
    sh.colWidths.set(0, 180);
    sh.colWidths.set(1, 140);
    state.sheets.push(sh);
    engine.syncAllSheets(state.sheets);
    switchSheet(state.sheets.length - 1);
  },
  applyTemplate: (tpl) => {
    pushUndo();
    const sh = createEmptySheet(uniqueSheetName(tpl.name));
    tpl.rows.forEach((rowArr, r) => {
      rowArr.forEach((val, c) => {
        if (val !== "") sh.raw.set(cellKey(r, c), val);
        const st = {};
        if (r === 0) {
          st.bold = true;
          st.bg = "#e6f4ee";
          st.align = "center";
          st.borders = {
            top: { style: "thin", color: "#86c5ac" },
            bottom: { style: "medium", color: "#107c55" },
            left: { style: "thin", color: "#86c5ac" },
            right: { style: "thin", color: "#86c5ac" },
          };
        } else {
          st.borders = {
            top: { style: "thin", color: "#d9dde3" },
            bottom: { style: "thin", color: "#d9dde3" },
            left: { style: "thin", color: "#d9dde3" },
            right: { style: "thin", color: "#d9dde3" },
          };
        }
        if (tpl.numFmtCols?.[c] && r > 0) st.numFmt = tpl.numFmtCols[c];
        if (Object.keys(st).length) sh.styles.set(cellKey(r, c), st);
      });
    });
    tpl.colWidths?.forEach((w, c) => sh.colWidths.set(c, w));
    sh.freeze = { rows: 1, cols: 0 };
    state.sheets.push(sh);
    engine.syncAllSheets(state.sheets);
    switchSheet(state.sheets.length - 1);
    toast(`تم إنشاء قالب "${tpl.name}".`);
  },
};

/* ==================== Event Wiring: Grid ==================== */
table.addEventListener("mousedown", (e) => {
  hideMenus();
  const colRes = e.target.closest(".col-resizer");
  if (colRes) {
    e.preventDefault();
    const c = Number(colRes.dataset.col);
    resizeDrag = { kind: "col", idx: c, startX: e.clientX, startSize: getColW(getActiveSheet(), c) };
    return;
  }
  const rowRes = e.target.closest(".row-resizer");
  if (rowRes) {
    e.preventDefault();
    const r = Number(rowRes.dataset.row);
    resizeDrag = { kind: "row", idx: r, startY: e.clientY, startSize: getRowH(getActiveSheet(), r) };
    return;
  }
  if (e.target.closest("th.corner")) {
    const sh = getActiveSheet();
    anchor = { r: 0, c: 0 };
    active = { r: Math.min(sh.rows - 1, 60), c: sh.cols - 1 };
    renderSelection();
    return;
  }
  const ch = e.target.closest("thead th[data-col]");
  if (ch) {
    const c = Number(ch.dataset.col);
    const sh = getActiveSheet();
    anchor = { r: 0, c };
    active = { r: sh.rows - 1, c };
    renderSelection();
    return;
  }
  const rh = e.target.closest("tbody th.row-head");
  if (rh) {
    const r = Number(rh.dataset.row);
    const sh = getActiveSheet();
    anchor = { r, c: 0 };
    active = { r, c: sh.cols - 1 };
    renderSelection();
    return;
  }

  const td = e.target.closest("td[data-r]");
  if (!td || e.button !== 0 || isEditing) return;
  const r = Number(td.dataset.r);
  const c = Number(td.dataset.c);

  if (painterStyle) {
    mutateSelectionStyle((st) => {
      Object.keys(st).forEach((k) => delete st[k]);
      Object.assign(st, JSON.parse(JSON.stringify(painterStyle)));
    });
    active = { r, c };
    anchor = { r, c };
    painterStyle = null;
    renderSelection();
    toast("تم تطبيق التنسيق.");
    return;
  }

  if (e.shiftKey) {
    active = { r, c };
  } else {
    active = { r, c };
    anchor = { r, c };
    isSelecting = true;
  }
  renderSelection();
});

table.addEventListener("dblclick", (e) => {
  const colRes = e.target.closest(".col-resizer");
  if (colRes) {
    autoFitColumn(Number(colRes.dataset.col));
    return;
  }
  const td = e.target.closest("td[data-r]");
  if (!td) return;
  active = { r: Number(td.dataset.r), c: Number(td.dataset.c) };
  anchor = { ...active };
  renderSelection();
  startEdit();
});

table.addEventListener("contextmenu", (e) => {
  const td = e.target.closest("td[data-r]");
  if (!td) return;
  e.preventDefault();
  const r = Number(td.dataset.r);
  const c = Number(td.dataset.c);
  const b = getRangeBounds();
  if (r < b.r1 || r > b.r2 || c < b.c1 || c > b.c2) {
    active = { r, c };
    anchor = { r, c };
    renderSelection();
  }
  showMenuAt(contextMenu, e.clientX, e.clientY, [
    { label: "قص", hint: "Ctrl+X", onClick: () => captureClip(true) },
    { label: "نسخ", hint: "Ctrl+C", onClick: () => captureClip(false) },
    { label: "لصق", hint: "Ctrl+V", onClick: () => applyPaste("all") },
    { label: "لصق قيم فقط", onClick: () => applyPaste("values") },
    { sep: true },
    { label: "إدراج صف أعلى", onClick: () => insertRow(r) },
    { label: "حذف الصف", onClick: () => deleteRow(r) },
    { label: "إدراج عمود", onClick: () => insertCol(c) },
    { label: "حذف العمود", onClick: () => deleteCol(c) },
    { sep: true },
    { label: "دمج / إلغاء الدمج", onClick: toggleMerge },
    { label: "مسح المحتوى", hint: "Del", onClick: clearSelectionContents },
  ]);
});

fillHandle.addEventListener("mousedown", (e) => {
  e.preventDefault();
  e.stopPropagation();
  isFilling = true;
  fillOriginBounds = getRangeBounds();
  fillTargetBounds = { ...fillOriginBounds };
});

window.addEventListener("mousemove", (e) => {
  if (resizeDrag) {
    const sh = getActiveSheet();
    if (resizeDrag.kind === "col") {
      const sign = sh.dir === "rtl" ? -1 : 1;
      const w = Math.max(40, resizeDrag.startSize + (e.clientX - resizeDrag.startX) * sign);
      sh.colWidths.set(resizeDrag.idx, Math.round(w));
      const th = table.querySelector(`thead th[data-col="${resizeDrag.idx}"]`);
      if (th) {
        th.style.width = `${Math.round(w)}px`;
        th.style.minWidth = `${Math.round(w)}px`;
      }
    } else {
      const h = Math.max(18, resizeDrag.startSize + (e.clientY - resizeDrag.startY));
      sh.rowHeights.set(resizeDrag.idx, Math.round(h));
      const rh = table.querySelector(`tbody th.row-head[data-row="${resizeDrag.idx}"]`);
      if (rh) {
        rh.style.height = `${Math.round(h)}px`;
        rh.parentElement.style.height = `${Math.round(h)}px`;
      }
    }
    positionFillHandle();
    return;
  }

  if (isFilling) {
    const el = document.elementFromPoint(e.clientX, e.clientY);
    const td = el?.closest?.("td[data-r]");
    if (td && fillOriginBounds) {
      const r = Number(td.dataset.r);
      const c = Number(td.dataset.c);
      fillTargetBounds = {
        r1: Math.min(fillOriginBounds.r1, r),
        r2: Math.max(fillOriginBounds.r2, r),
        c1: Math.min(fillOriginBounds.c1, c),
        c2: Math.max(fillOriginBounds.c2, c),
      };
      table.querySelectorAll(".in-range").forEach((x) => x.classList.remove("in-range"));
      for (let rr = fillTargetBounds.r1; rr <= fillTargetBounds.r2; rr++) {
        for (let cc = fillTargetBounds.c1; cc <= fillTargetBounds.c2; cc++) {
          const cell = getCellEl(rr, cc);
          if (cell) cell.classList.add("in-range");
        }
      }
    }
    return;
  }

  if (!isSelecting || isEditing) return;
  const el = document.elementFromPoint(e.clientX, e.clientY);
  const td = el?.closest?.("td[data-r]");
  if (!td) return;
  const r = Number(td.dataset.r);
  const c = Number(td.dataset.c);
  if (r !== active.r || c !== active.c) {
    active = { r, c };
    renderSelection();
  }
});

window.addEventListener("mouseup", () => {
  if (resizeDrag) {
    resizeDrag = null;
    rebuildGrid();
    scheduleAutosave();
  }
  if (isFilling) {
    isFilling = false;
    if (fillOriginBounds && fillTargetBounds) {
      executeAutoFill(fillOriginBounds, fillTargetBounds);
    }
    fillOriginBounds = null;
    fillTargetBounds = null;
  }
  isSelecting = false;
});

gridWrap.addEventListener("scroll", positionFillHandle);
window.addEventListener("resize", positionFillHandle);
document.addEventListener("mousedown", (e) => {
  if (!e.target.closest("#dropdown-menu, #context-menu, #filter-popup, .btn, .filter-btn, .cell-dropdown-btn")) {
    hideMenus();
  }
});

/* ==================== Formula Bar Events ==================== */
formulaInput.addEventListener("input", () => {
  highlightFormulaRefs(formulaInput.value);
  updateFormulaSuggestions(formulaInput.value, formulaInput);
});

formulaInput.addEventListener("keydown", (e) => {
  if (!formulaSuggest.classList.contains("hidden")) {
    if (e.key === "ArrowDown") {
      e.preventDefault();
      suggestIndex = (suggestIndex + 1) % currentSuggestions.length;
      formulaSuggest.querySelectorAll(".suggest-item").forEach((el, i) => el.classList.toggle("active", i === suggestIndex));
      return;
    }
    if (e.key === "ArrowUp") {
      e.preventDefault();
      suggestIndex = (suggestIndex - 1 + currentSuggestions.length) % currentSuggestions.length;
      formulaSuggest.querySelectorAll(".suggest-item").forEach((el, i) => el.classList.toggle("active", i === suggestIndex));
      return;
    }
    if (e.key === "Tab") {
      e.preventDefault();
      pickSuggestion(suggestIndex);
      return;
    }
    if (e.key === "Escape") {
      formulaSuggest.classList.add("hidden");
      return;
    }
  }

  if (e.key === "Enter") {
    e.preventDefault();
    formulaSuggest.classList.add("hidden");
    commitCellWithUndo(active.r, active.c, formulaInput.value);
    renderValues();
    if (active.r < getActiveSheet().rows - 1) active = { r: active.r + 1, c: active.c };
    anchor = { ...active };
    renderSelection();
    formulaInput.blur();
  } else if (e.key === "Escape") {
    formulaSuggest.classList.add("hidden");
    formulaInput.value = getActiveSheet().raw.get(cellKey(active.r, active.c)) ?? "";
    formulaInput.blur();
  } else if (e.key === "F4") {
    e.preventDefault();
    toggleAbsoluteRefAtCursor(formulaInput);
  }
});

cellRefInput.addEventListener("keydown", (e) => {
  if (e.key !== "Enter") return;
  const txt = cellRefInput.value.trim();
  const bang = txt.indexOf("!");
  if (bang !== -1) {
    const sName = txt.slice(0, bang).replace(/^'|'$/g, "");
    const idx = state.sheets.findIndex((s) => s.name.toLowerCase() === sName.toLowerCase());
    if (idx !== -1) switchSheet(idx);
  }
  const refPart = bang !== -1 ? txt.slice(bang + 1) : txt;
  const p = parseA1(refPart.split(":")[0]);
  if (p) {
    const sh = getActiveSheet();
    active = { r: Math.min(p.r, sh.rows - 1), c: Math.min(p.c, sh.cols - 1) };
    anchor = { ...active };
    renderSelection();
  }
  cellRefInput.blur();
});

/* ==================== Global Keyboard Shortcuts ==================== */
function clearSelectionContents() {
  const sh = getActiveSheet();
  const b = getRangeBounds();
  pushUndo();
  for (let r = b.r1; r <= b.r2; r++) {
    for (let c = b.c1; c <= b.c2; c++) {
      sh.raw.delete(cellKey(r, c));
      engine.setCell(sh, r, c, "");
    }
  }
  renderValues();
  renderSelection();
  scheduleAutosave();
}

document.addEventListener("keydown", (e) => {
  if (!modalOverlay.classList.contains("hidden")) {
    if (e.key === "Escape") closeModal();
    return;
  }
  if (isEditing || isTypingInInput(document.activeElement)) return;

  const ctrl = e.ctrlKey || e.metaKey;
  if (ctrl) {
    const k = e.key.toLowerCase();
    if (k === "z") {
      e.preventDefault();
      if (e.shiftKey) redo();
      else undo();
    } else if (k === "y") {
      e.preventDefault();
      redo();
    } else if (k === "s") {
      e.preventDefault();
      saveXlsx();
    } else if (k === "c") {
      e.preventDefault();
      captureClip(false);
    } else if (k === "x") {
      e.preventDefault();
      captureClip(true);
    } else if (k === "v") {
      e.preventDefault();
      applyPaste("all");
    } else if (k === "b") {
      e.preventDefault();
      toggleBoolStyle("bold");
    } else if (k === "i") {
      e.preventDefault();
      toggleBoolStyle("italic");
    } else if (k === "u") {
      e.preventDefault();
      toggleBoolStyle("underline");
    } else if (k === "f") {
      e.preventDefault();
      openFindReplaceModal(featureCtx, false);
    } else if (k === "h") {
      e.preventDefault();
      openFindReplaceModal(featureCtx, true);
    } else if (k === "a") {
      e.preventDefault();
      const sh = getActiveSheet();
      anchor = { r: 0, c: 0 };
      active = { r: Math.min(sh.rows - 1, 60), c: sh.cols - 1 };
      renderSelection();
    }
    return;
  }

  const sh = getActiveSheet();
  if (e.key === "ArrowDown" && active.r < sh.rows - 1) {
    e.preventDefault();
    active = { r: active.r + 1, c: active.c };
    if (!e.shiftKey) anchor = { ...active };
    renderSelection();
  } else if (e.key === "ArrowUp" && active.r > 0) {
    e.preventDefault();
    active = { r: active.r - 1, c: active.c };
    if (!e.shiftKey) anchor = { ...active };
    renderSelection();
  } else if (e.key === "ArrowLeft") {
    e.preventDefault();
    const nc = active.c + (sh.dir === "rtl" ? 1 : -1);
    if (nc >= 0 && nc < sh.cols) {
      active = { r: active.r, c: nc };
      if (!e.shiftKey) anchor = { ...active };
      renderSelection();
    }
  } else if (e.key === "ArrowRight") {
    e.preventDefault();
    const nc = active.c + (sh.dir === "rtl" ? -1 : 1);
    if (nc >= 0 && nc < sh.cols) {
      active = { r: active.r, c: nc };
      if (!e.shiftKey) anchor = { ...active };
      renderSelection();
    }
  } else if (e.key === "Tab") {
    e.preventDefault();
    const step = (sh.dir === "rtl" ? -1 : 1) * (e.shiftKey ? -1 : 1);
    const nc = active.c + step;
    if (nc >= 0 && nc < sh.cols) {
      active = { r: active.r, c: nc };
      anchor = { ...active };
      renderSelection();
    }
  } else if (e.key === "Enter" || e.key === "F2") {
    e.preventDefault();
    startEdit();
  } else if (e.key === "Delete" || e.key === "Backspace") {
    e.preventDefault();
    clearSelectionContents();
  } else if (e.key.length === 1 && !e.altKey) {
    e.preventDefault();
    startEdit(e.key);
  }
});

/* ==================== Ribbon & Toolbar Bindings ==================== */
document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
    document.querySelectorAll(".ribbon-panel").forEach((p) => p.classList.remove("active"));
    btn.classList.add("active");
    document.querySelector(`.ribbon-panel[data-panel="${btn.dataset.tab}"]`)?.classList.add("active");
  });
});

docTitleInput.addEventListener("change", () => {
  state.docTitle = docTitleInput.value.trim() || "مصنف جديد";
  scheduleAutosave();
});

document.getElementById("btn-undo").addEventListener("click", undo);
document.getElementById("btn-redo").addEventListener("click", redo);
document.getElementById("btn-theme").addEventListener("click", () => {
  state.darkTheme = !state.darkTheme;
  document.body.classList.toggle("theme-dark", state.darkTheme);
  scheduleAutosave();
});

document.getElementById("btn-copy").addEventListener("click", () => captureClip(false));
document.getElementById("btn-cut").addEventListener("click", () => captureClip(true));
document.getElementById("btn-paste").addEventListener("click", () => applyPaste("all"));
document.getElementById("btn-paste-special").addEventListener("click", (e) => {
  openMenuUnderButton(e.currentTarget, [
    { label: "لصق القيم فقط", onClick: () => applyPaste("values") },
    { label: "لصق التنسيق فقط", onClick: () => applyPaste("formats") },
    { label: "لصق مع تدوير الصفوف والأعمدة (Transpose)", onClick: () => applyPaste("transpose") },
  ]);
});
document.getElementById("btn-format-painter").addEventListener("click", () => {
  if (painterStyle) {
    painterStyle = null;
  } else {
    const st = getActiveSheet().styles.get(cellKey(active.r, active.c));
    painterStyle = st ? JSON.parse(JSON.stringify(st)) : {};
    toast("اضغط الآن على الخلية الهدف لتطبيق التنسيق.");
  }
  syncToolbarFromCell(getActiveSheet(), active.r, active.c);
});

document.getElementById("fmt-font").addEventListener("change", (e) => mutateSelectionStyle((st) => (st.fontFamily = e.target.value)));
document.getElementById("fmt-size").addEventListener("change", (e) => mutateSelectionStyle((st) => (st.fontSize = Number(e.target.value))));
document.getElementById("btn-bold").addEventListener("click", () => toggleBoolStyle("bold"));
document.getElementById("btn-italic").addEventListener("click", () => toggleBoolStyle("italic"));
document.getElementById("btn-underline").addEventListener("click", () => toggleBoolStyle("underline"));
document.getElementById("fmt-color").addEventListener("input", (e) => mutateSelectionStyle((st) => (st.color = e.target.value)));
document.getElementById("fmt-bg").addEventListener("input", (e) => mutateSelectionStyle((st) => (st.bg = e.target.value)));
document.getElementById("btn-borders").addEventListener("click", (e) => {
  openMenuUnderButton(e.currentTarget, [
    { label: "كافة الحدود", onClick: () => applyBordersPreset("all") },
    { label: "إطار خارجي سميك", onClick: () => applyBordersPreset("outer") },
    { label: "حد سفلي سميك", onClick: () => applyBordersPreset("bottom") },
    { label: "حد علوي وسفلي", onClick: () => applyBordersPreset("top-bottom") },
    { sep: true },
    { label: "إزالة الحدود", onClick: () => applyBordersPreset("clear") },
  ]);
});
document.getElementById("btn-clear-fmt").addEventListener("click", () => {
  const sh = getActiveSheet();
  const b = getRangeBounds();
  pushUndo();
  for (let r = b.r1; r <= b.r2; r++) {
    for (let c = b.c1; c <= b.c2; c++) sh.styles.delete(cellKey(r, c));
  }
  renderValues();
  renderSelection();
  scheduleAutosave();
});

document.getElementById("btn-align-right").addEventListener("click", () => mutateSelectionStyle((st) => (st.align = "right")));
document.getElementById("btn-align-center").addEventListener("click", () => mutateSelectionStyle((st) => (st.align = "center")));
document.getElementById("btn-align-left").addEventListener("click", () => mutateSelectionStyle((st) => (st.align = "left")));
document.getElementById("btn-wrap").addEventListener("click", () => toggleBoolStyle("wrap"));
document.getElementById("btn-rotate").addEventListener("click", (e) => {
  openMenuUnderButton(e.currentTarget, [
    { label: "عادي (0°)", onClick: () => mutateSelectionStyle((st) => delete st.rotation) },
    { label: "مائل (45°)", onClick: () => mutateSelectionStyle((st) => (st.rotation = 45)) },
    { label: "عمودي (90°)", onClick: () => mutateSelectionStyle((st) => (st.rotation = 90)) },
  ]);
});
document.getElementById("btn-merge").addEventListener("click", toggleMerge);

document.getElementById("fmt-num").addEventListener("change", (e) => mutateSelectionStyle((st) => (st.numFmt = e.target.value)));
document.getElementById("btn-dec-plus").addEventListener("click", () => adjustDecimals(1));
document.getElementById("btn-dec-minus").addEventListener("click", () => adjustDecimals(-1));

document.getElementById("btn-row-insert").addEventListener("click", () => insertRow(active.r));
document.getElementById("btn-row-del").addEventListener("click", () => deleteRow(active.r));
document.getElementById("btn-col-insert").addEventListener("click", () => insertCol(active.c));
document.getElementById("btn-col-del").addEventListener("click", () => deleteCol(active.c));
document.getElementById("btn-freeze").addEventListener("click", (e) => {
  const sh = getActiveSheet();
  openMenuUnderButton(e.currentTarget, [
    {
      label: "تجميد الصف الأول",
      onClick: () => {
        sh.freeze = { rows: 1, cols: 0 };
        rebuildGrid();
        scheduleAutosave();
      },
    },
    {
      label: "تجميد العمود الأول",
      onClick: () => {
        sh.freeze = { rows: 0, cols: 1 };
        rebuildGrid();
        scheduleAutosave();
      },
    },
    {
      label: "تجميد عند الخلية المحددة",
      onClick: () => {
        sh.freeze = { rows: active.r, cols: active.c };
        rebuildGrid();
        scheduleAutosave();
      },
    },
    { sep: true },
    {
      label: "إلغاء التجميد",
      onClick: () => {
        sh.freeze = { rows: 0, cols: 0 };
        rebuildGrid();
        scheduleAutosave();
      },
    },
  ]);
});
document.getElementById("btn-autofit").addEventListener("click", () => autoFitColumn(active.c));
document.getElementById("btn-dir").addEventListener("click", () => toggleSheetDir(state.activeSheetIndex));

/* Data tab */
document.getElementById("btn-sort-asc").addEventListener("click", () => sortSheetByColumn(featureCtx, active.c, true));
document.getElementById("btn-sort-desc").addEventListener("click", () => sortSheetByColumn(featureCtx, active.c, false));
document.getElementById("btn-filter").addEventListener("click", () => {
  const sh = getActiveSheet();
  if (sh.filter.enabled) {
    sh.filter = { enabled: false, row: 0, rules: new Map() };
  } else {
    sh.filter = { enabled: true, row: active.r, rules: new Map() };
    toast(`تم تفعيل التصفية على الصف ${active.r + 1}.`);
  }
  rebuildGrid();
  scheduleAutosave();
});
document.getElementById("btn-clear-filter").addEventListener("click", () => {
  const sh = getActiveSheet();
  sh.filter.rules.clear();
  rebuildGrid();
  scheduleAutosave();
  toast("تم إلغاء شروط التصفية.");
});
document.getElementById("btn-cond-fmt").addEventListener("click", () => openCondFormatModal(featureCtx));
document.getElementById("btn-validation").addEventListener("click", () => openValidationModal(featureCtx));
document.getElementById("btn-dedupe").addEventListener("click", () => openDedupeModal(featureCtx));
document.getElementById("btn-text-to-cols").addEventListener("click", () => openTextToColsModal(featureCtx));
document.getElementById("btn-find").addEventListener("click", () => openFindReplaceModal(featureCtx, false));
document.getElementById("btn-audit").addEventListener("click", () => openAuditModal(featureCtx));
document.getElementById("btn-audit-clear").addEventListener("click", () => {
  getActiveSheet().auditFlags = new Map();
  renderValues();
  toast("تمت إزالة تظليل التدقيق.");
});
document.getElementById("btn-pivot").addEventListener("click", () => openPivotSummaryModal(featureCtx));

/* Insert tab */
document.getElementById("btn-chart-bar").addEventListener("click", () => openChartModal("bar", featureCtx));
document.getElementById("btn-chart-hbar").addEventListener("click", () => openChartModal("hbar", featureCtx));
document.getElementById("btn-chart-line").addEventListener("click", () => openChartModal("line", featureCtx));
document.getElementById("btn-chart-pie").addEventListener("click", () => openChartModal("pie", featureCtx));

document.querySelectorAll(".quick-fn").forEach((btn) => {
  btn.addEventListener("click", () => {
    const fn = btn.dataset.fn;
    const b = getRangeBounds();
    if (b.r1 !== b.r2 || b.c1 !== b.c2) {
      formulaInput.value = `=${fn}(${a1Ref(b.r1, b.c1)}:${a1Ref(b.r2, b.c2)})`;
    } else if (fn === "IF") {
      formulaInput.value = '=IF(A1>=50, "ناجح", "راسب")';
    } else if (fn === "VLOOKUP") {
      formulaInput.value = "=VLOOKUP(A2, D1:F20, 2, FALSE)";
    } else {
      formulaInput.value = `=${fn}(`;
    }
    formulaInput.focus();
  });
});

document.getElementById("btn-fn-browser").addEventListener("click", () => openFunctionBrowserModal(featureCtx));
document.getElementById("btn-fx-picker").addEventListener("click", () => openFunctionBrowserModal(featureCtx));
document.getElementById("btn-add-rows").addEventListener("click", () => {
  const sh = getActiveSheet();
  sh.rows = Math.min(2000, sh.rows + 100);
  rebuildGrid();
  scheduleAutosave();
  toast(`أصبح عدد الصفوف ${sh.rows}.`);
});
document.getElementById("btn-add-cols").addEventListener("click", () => {
  const sh = getActiveSheet();
  sh.cols = Math.min(100, sh.cols + 5);
  rebuildGrid();
  scheduleAutosave();
  toast(`أصبح عدد الأعمدة ${sh.cols}.`);
});
document.getElementById("btn-templates").addEventListener("click", () => openTemplatesModal(featureCtx));

/* File & View tab */
async function saveXlsx() {
  try {
    await exportWorkbookXlsx(state, engine);
    toast("تم حفظ ملف Excel (.xlsx) بنجاح.");
  } catch (err) {
    toast(err?.message || "تعذّر تصدير ملف .xlsx", true);
  }
}

document.getElementById("btn-quick-save").addEventListener("click", saveXlsx);
document.getElementById("btn-save-xlsx").addEventListener("click", saveXlsx);
document.getElementById("btn-export-csv").addEventListener("click", () => {
  exportSheetCsv(getActiveSheet(), engine, state.docTitle);
  toast("تم تصدير ملف CSV.");
});
document.getElementById("btn-print").addEventListener("click", () => openPrintModal(featureCtx));
document.getElementById("btn-new").addEventListener("click", () => {
  pushUndo();
  state.docTitle = "مصنف جديد";
  docTitleInput.value = state.docTitle;
  state.sheets = [createEmptySheet("ورقة 1")];
  state.activeSheetIndex = 0;
  active = { r: 0, c: 0 };
  anchor = { r: 0, c: 0 };
  engine.syncAllSheets(state.sheets);
  renderSheetTabs();
  rebuildGrid();
  scheduleAutosave();
  toast("تم فتح مصنف جديد.");
});

document.getElementById("btn-open").addEventListener("click", () => fileImport.click());
fileImport.addEventListener("change", async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  try {
    pushUndo();
    const ext = file.name.split(".").pop()?.toLowerCase();
    if (ext === "xlsx") {
      const sheets = await importWorkbookXlsx(file, createEmptySheet);
      state.sheets = sheets;
      state.activeSheetIndex = 0;
      state.docTitle = file.name.replace(/\.xlsx$/i, "");
      docTitleInput.value = state.docTitle;
      engine.syncAllSheets(state.sheets);
      active = { r: 0, c: 0 };
      anchor = { r: 0, c: 0 };
      renderSheetTabs();
      rebuildGrid();
      scheduleAutosave();
      toast(`تم فتح: ${file.name}`);
    } else {
      const text = await file.text();
      const rows = parseCsvText(text);
      const sh = createEmptySheet(uniqueSheetName(file.name.replace(/\.csv$/i, "")));
      sh.rows = Math.max(DEFAULT_ROWS, rows.length + 20);
      const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
      sh.cols = Math.max(DEFAULT_COLS, maxCols + 4);
      rows.forEach((rowArr, r) => {
        rowArr.forEach((val, c) => {
          if (val !== "") sh.raw.set(cellKey(r, c), val);
        });
      });
      state.sheets.push(sh);
      engine.syncAllSheets(state.sheets);
      switchSheet(state.sheets.length - 1);
      toast(`تم استيراد: ${file.name}`);
    }
  } catch (err) {
    toast(err?.message || "تعذّر فتح الملف.", true);
  } finally {
    fileImport.value = "";
  }
});

document.getElementById("btn-hide-row").addEventListener("click", () => {
  const sh = getActiveSheet();
  const b = getRangeBounds();
  for (let r = b.r1; r <= b.r2; r++) sh.hiddenRows.add(r);
  rebuildGrid();
  scheduleAutosave();
  toast("تم إخفاء الصفوف المحددة.");
});
document.getElementById("btn-unhide-all").addEventListener("click", () => {
  getActiveSheet().hiddenRows.clear();
  rebuildGrid();
  scheduleAutosave();
  toast("تم إظهار جميع الصفوف.");
});
document.getElementById("btn-toggle-grid").addEventListener("click", () => {
  state.showGridlines = !state.showGridlines;
  table.classList.toggle("no-gridlines", !state.showGridlines);
  scheduleAutosave();
});
document.getElementById("btn-clear-sheet").addEventListener("click", () => {
  const sh = getActiveSheet();
  pushUndo();
  sh.raw.clear();
  sh.styles.clear();
  sh.merges = [];
  sh.validations.clear();
  sh.condRules = [];
  sh.auditFlags = new Map();
  engine.syncAllSheets(state.sheets);
  rebuildGrid();
  scheduleAutosave();
  toast("تم مسح محتوى الشيت.");
});
document.getElementById("btn-restore-autosave").addEventListener("click", () => {
  const saved = localStorage.getItem(AUTOSAVE_KEY);
  if (!saved) {
    toast("لا توجد نسخة حفظ تلقائي محفوظة بعد.");
    return;
  }
  hydrateState(saved);
  renderSheetTabs();
  rebuildGrid();
  toast("تمت استعادة آخر نسخة حفظ تلقائي.");
});

document.getElementById("btn-add-sheet").addEventListener("click", addSheet);
document.getElementById("btn-zoom-in").addEventListener("click", () => {
  state.zoom = Math.min(1.6, Math.round((state.zoom + 0.1) * 10) / 10);
  applyZoom();
});
document.getElementById("btn-zoom-out").addEventListener("click", () => {
  state.zoom = Math.max(0.6, Math.round((state.zoom - 0.1) * 10) / 10);
  applyZoom();
});

/* ==================== Bootstrap ==================== */
(function init() {
  const saved = localStorage.getItem(AUTOSAVE_KEY);
  if (saved) {
    try {
      hydrateState(saved);
      statusAutosave.textContent = "تمت الاستعادة تلقائياً";
    } catch {
      engine.syncAllSheets(state.sheets);
    }
  } else {
    engine.syncAllSheets(state.sheets);
  }
  renderSheetTabs();
  rebuildGrid();
})();
