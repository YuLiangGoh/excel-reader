import type { EditRequest, ToHost, ToWebview } from '../src/shared/messages';
import type { CellInput, CellRange, FileKind, SheetInfo, StylePatch, WholeLines } from '../src/shared/types';
import { unpackRows } from '../src/shared/packRows';
import { RowCache } from './cache';
import { Grid, type SheetView } from './grid';
import { address, colName, formatStat, parseAddress, parseTsv } from './util';

declare function acquireVsCodeApi(): {
  postMessage(msg: ToHost): void;
  getState(): { sheet?: number } | undefined;
  setState(s: { sheet?: number }): void;
};

const vscode = acquireVsCodeApi();
const post = (m: ToHost) => vscode.postMessage(m);
const edit = (e: EditRequest) => post({ type: 'edit', edit: e });

const h = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string) => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
};

// ---------------------------------------------------------------------------
// State

let sheets: SheetInfo[] = [];
let current = 0;
let kind: FileKind = 'xlsx';
let readOnly = false;
let dirty = false;
let initialized = false;

// ---------------------------------------------------------------------------
// Layout

const app = document.getElementById('app')!;
const banner = h('div', 'banner');
const toolbar = h('div', 'toolbar');
const addressBox = h('input', 'address');
const fx = h('span', 'fx', 'fx');
const formulaBar = h('input', 'formula');
const gridHost = h('div', 'grid-host');
const footer = h('div', 'footer');
const tabs = h('div', 'tabs');
const addSheetBtn = h('button', 'add-sheet', '+');
const status = h('div', 'status');

addressBox.spellcheck = false;
addressBox.title = 'Go to cell (e.g. B12)';
formulaBar.spellcheck = false;
addSheetBtn.title = 'Add sheet';
const formatGroup = h('div', 'format-group');
const viewGroup = h('div', 'format-group');
const zoomBox = h('div', 'zoom');
toolbar.append(addressBox, formatGroup, viewGroup, fx, formulaBar);
footer.append(tabs, addSheetBtn, status, zoomBox);
app.append(banner, toolbar, gridHost, footer);

const cache = new RowCache(
  (sheet, from, to, reqId) => post({ type: 'getRows', sheet, from, to, reqId }),
  () => {
    grid.schedule();
    updateToolbar();
    updateStatus();
  },
);

const grid = new Grid(gridHost, {
  cell: (r, c) => cache.cell(r, c),
  ensureRows: (from, to) => cache.ensure(from, to),
  readOnly: () => readOnly,
  onSelectionChange: () => {
    updateToolbar();
    updateStatus();
  },
  onCommit: (cells) => commitCells(cells),
  onEditTextChange: (text) => {
    if (document.activeElement !== formulaBar) formulaBar.value = text ?? grid.activeText();
  },
  onContextMenu: (e, area) => showCellMenu(e, area),
  onZoomGesture: (factor) => setZoom(currentView().zoom * factor),
  onResize: (axis, indices, px) => {
    // CSV can't store sizes: keep them in the view only.
    if (kind === 'csv' || readOnly) grid.setLocalSize(axis, indices, px);
    else edit({ op: 'resize', sheet: current, axis, indices, px });
  },
});
grid.keepEditingOnBlurTo = formulaBar;

function commitCells(cells: CellInput[], paste?: { clipId?: number; text: string; origin: { r: number; c: number } }) {
  if (readOnly || !cells.length) return;
  // Optimistic display until the host's refresh lands.
  for (const { r, c, input } of cells) {
    cache.put(r, c, input === '' ? null : { v: input, k: 's' });
  }
  grid.schedule();
  edit({ op: 'setCells', sheet: current, cells, paste });
}

// ---------------------------------------------------------------------------
// Sheets & tabs

// View-only settings per sheet name (zoom, freeze, hidden lines). Never saved to the file.
const views = new Map<string, SheetView>();

function currentView(): SheetView {
  const info = sheets[current];
  let v = views.get(info.name);
  if (!v) {
    v = { zoom: info.zoom, frozenRows: info.frozenRows, frozenCols: info.frozenCols, hiddenRows: new Set(), hiddenCols: new Set() };
    views.set(info.name, v);
  }
  return v;
}

/** Re-apply the current view (after a zoom/freeze/hide change). */
function refreshView() {
  grid.setSheet(sheets[current], true, currentView());
  updateZoomBox();
  updateViewButtons();
}

function showSheet(i: number, keepPosition = false) {
  current = Math.max(0, Math.min(sheets.length - 1, i));
  vscode.setState({ sheet: current });
  const info = sheets[current];
  if (!keepPosition) cache.reset(current, info.rowCount);
  else cache.invalidate(info.rowCount);
  grid.setSheet(info, keepPosition, currentView());
  updateZoomBox();
  updateViewButtons();
  renderTabs();
  updateToolbar();
  updateStatus();
}

function renderTabs() {
  tabs.replaceChildren(
    ...sheets.map((s, i) => {
      const t = h('button', 'tab' + (i === current ? ' on' : ''), s.name);
      t.title = s.name;
      t.addEventListener('click', () => {
        if (i !== current) showSheet(i);
        grid.focus();
      });
      t.addEventListener('dblclick', () => renameTab(t, i));
      t.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        showSheetMenu(e, t, i);
      });
      return t;
    }),
  );
  tabs.querySelector('.on')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  addSheetBtn.hidden = kind === 'csv' || readOnly;
}

const canManageSheets = () => kind !== 'csv' && !readOnly;

function renameTab(tab: HTMLElement, i: number) {
  if (!canManageSheets()) return;
  const input = h('input', 'tab-rename');
  input.value = sheets[i].name;
  input.maxLength = 31;
  tab.replaceChildren(input);
  input.focus();
  input.select();
  let done = false;
  const finish = (save: boolean) => {
    if (done) return;
    done = true;
    const name = input.value.trim();
    if (save && name && name !== sheets[i].name) {
      tab.textContent = name;
      edit({ op: 'renameSheet', sheet: i, name });
    } else renderTabs();
    grid.focus();
  };
  input.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Enter') finish(true);
    if (e.key === 'Escape') finish(false);
  });
  input.addEventListener('blur', () => finish(true));
  input.addEventListener('click', (e) => e.stopPropagation());
}

addSheetBtn.addEventListener('click', () => edit({ op: 'addSheet' }));

// ---------------------------------------------------------------------------
// Toolbar: address box + formula bar

function updateToolbar() {
  if (document.activeElement !== addressBox) {
    const { r1, c1, r2, c2 } = grid.sel;
    const a = address(grid.active.r, grid.active.c);
    addressBox.value = r1 === r2 && c1 === c2 ? a : `${address(r1, c1)}:${address(r2, c2)}`;
  }
  if (!grid.isEditing && document.activeElement !== formulaBar) formulaBar.value = grid.activeText();
  formulaBar.readOnly = readOnly;
}

addressBox.addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (e.key === 'Enter') {
    const [a, b] = addressBox.value.split(':').map(parseAddress);
    if (a) {
      grid.select(a.r, a.c, (b ?? a).r, (b ?? a).c);
      if (b) grid.select(b.r, b.c, a.r, a.c);
      grid.scrollIntoView(a.r, a.c);
    }
    grid.focus();
    updateToolbar();
  } else if (e.key === 'Escape') {
    grid.focus();
    updateToolbar();
  }
});
addressBox.addEventListener('focus', () => addressBox.select());
addressBox.addEventListener('blur', () => updateToolbar());

formulaBar.addEventListener('input', () => grid.setEditText(formulaBar.value));
formulaBar.addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (e.key === 'Enter') {
    e.preventDefault();
    if (grid.isEditing) grid.commit(1, 0);
    else grid.focus();
  } else if (e.key === 'Escape') {
    e.preventDefault();
    grid.cancelEdit();
    updateToolbar();
  } else if (e.key === 'Tab') {
    e.preventDefault();
    if (grid.isEditing) grid.commit(0, e.shiftKey ? -1 : 1);
  }
});
formulaBar.addEventListener('blur', (e) => {
  if (grid.isEditing && !grid.ownsElement(e.relatedTarget)) grid.commit();
});

// ---------------------------------------------------------------------------
// Formatting: fill (highlight) and text colour

const canFormat = () => kind !== 'csv' && !readOnly;

/**
 * Cells to format: the selection, clipped to the data area when whole
 * rows/columns are selected. Whole lines are also formatted as lines, so
 * their empty cells get the colour too (like Excel).
 */
function formatTarget(): { range: CellRange; whole?: WholeLines } {
  const info = sheets[current];
  const { r1, c1, r2, c2 } = grid.sel;
  const wholeCols = r1 === 0 && r2 >= grid.rows.count - 1;
  const wholeRows = c1 === 0 && c2 >= grid.cols.count - 1;
  const range = {
    r1,
    c1,
    r2: wholeCols ? Math.max(0, info.rowCount - 1) : r2,
    c2: wholeRows ? Math.max(0, info.colCount - 1) : c2,
  };
  if (wholeCols) return { range, whole: { cols: [c1, c2] } }; // includes "select all"
  if (wholeRows) return { range, whole: { rows: [r1, r2] } };
  return { range };
}

function applyStyle(patch: StylePatch) {
  if (!canFormat()) return;
  edit({ op: 'setStyle', sheet: current, ...formatTarget(), patch });
  grid.focus();
}

const PALETTE = [
  ['C00000', 'FF0000', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0'],
  ['FFC7CE', 'FCE4D6', 'FFF2CC', 'FFEB9C', 'E2EFDA', 'C6EFCE', 'DDEBF7', 'D9E1F2', 'EDEDED', 'D9D9D9'],
  ['FFFFFF', 'BFBFBF', '808080', '595959', '262626', '000000', '833C0C', '806000', '375623', '1F3864'],
];

const ICONS = {
  fill: `<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="M6.3 1.3a1 1 0 0 1 1.4 0l5 5a1 1 0 0 1 0 1.4L8 12.4a1 1 0 0 1-1.4 0l-5-5a1 1 0 0 1 0-1.4l3.6-3.6-1-1 .7-.7zm.7 1.4L3.2 6.5H11L7 2.7zM13.5 9s1.5 1.7 1.5 2.7a1.5 1.5 0 0 1-3 0c0-1 1.5-2.7 1.5-2.7z"/></svg>`,
  color: `<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="M7.2 1.5h1.6l4 10.5h-1.7l-1-2.8H5.9L4.9 12H3.2l4-10.5zm-.8 6.3h3.2L8 3.6 6.4 7.8z"/></svg>`,
};

// One persistent native picker: opening it blurs the window, which closes popups.
const picker = h('input', 'hidden-picker');
picker.type = 'color';
document.body.append(picker);
let onPick: ((hex: string) => void) | null = null;
picker.addEventListener('change', () => {
  onPick?.(picker.value.slice(1).toUpperCase());
  onPick = null;
});
function pickColor(initial: string, cb: (hex: string) => void) {
  picker.value = '#' + initial.toLowerCase();
  onPick = cb;
  picker.click();
}

function colorButton(prop: 'fill' | 'color', title: string, clearLabel: string, initial: string) {
  let last = initial;
  const wrap = h('div', 'split');
  const main = h('button', 'tool');
  const arrow = h('button', 'tool arrow', '▾');
  const swatch = h('span', 'swatch');
  main.innerHTML = ICONS[prop];
  main.append(swatch);
  main.title = title;
  arrow.title = `${title} options`;
  const setLast = (hex: string) => {
    last = hex;
    swatch.style.background = '#' + hex;
  };
  setLast(initial);
  main.addEventListener('click', () => applyStyle({ [prop]: last }));
  arrow.addEventListener('mousedown', (e) => e.preventDefault());
  arrow.addEventListener('click', () => {
    const pop = h('div', 'palette');
    const clear = h('button', 'palette-clear', clearLabel);
    clear.addEventListener('click', () => {
      closeMenu();
      applyStyle({ [prop]: null });
    });
    pop.append(clear);
    for (const row of PALETTE) {
      const line = h('div', 'palette-row');
      for (const hex of row) {
        const b = h('button', 'palette-swatch');
        b.style.background = '#' + hex;
        b.title = '#' + hex;
        b.addEventListener('click', () => {
          closeMenu();
          setLast(hex);
          applyStyle({ [prop]: hex });
        });
        line.append(b);
      }
      pop.append(line);
    }
    const more = h('button', 'palette-more', 'More colours…');
    more.addEventListener('click', () => {
      closeMenu();
      pickColor(last, (hex) => {
        setLast(hex);
        applyStyle({ [prop]: hex });
      });
    });
    pop.append(more);
    const r = wrap.getBoundingClientRect();
    openPopup(pop, r.left, r.bottom + 2);
  });
  wrap.append(main, arrow);
  return { el: wrap, buttons: [main, arrow] };
}

const fillBtn = colorButton('fill', 'Fill colour (highlight)', 'No fill', 'FFFF00');
const textBtn = colorButton('color', 'Text colour', 'Automatic', 'FF0000');
formatGroup.append(fillBtn.el, textBtn.el);

function updateFormatButtons() {
  const ok = canFormat();
  for (const b of [...fillBtn.buttons, ...textBtn.buttons]) {
    b.disabled = !ok;
  }
  formatGroup.title = kind === 'csv' ? "CSV files can't store colours" : readOnly ? 'Read-only' : '';
}

// ---------------------------------------------------------------------------
// Status bar: Count / Sum / Average of the selection

const MAX_STAT_CELLS = 200_000;

function updateStatus() {
  const { r1, c1, r2, c2 } = grid.sel;
  const info = sheets[current];
  if (!info) return;
  const lastR = Math.min(r2, info.rowCount - 1);
  const lastC = Math.min(c2, info.colCount - 1);
  const parts: string[] = [];
  if (r1 !== r2 || c1 !== c2) {
    let count = 0;
    let nums = 0;
    let sum = 0;
    let partial = false;
    if ((lastR - r1 + 1) * (lastC - c1 + 1) > MAX_STAT_CELLS) partial = true;
    else {
      for (let r = r1; r <= lastR; r++) {
        if (!cache.isLoaded(r)) {
          partial = true;
          continue;
        }
        for (let c = c1; c <= lastC; c++) {
          const d = cache.cell(r, c);
          if (!d || d.v === '') continue;
          count++;
          if (d.n !== undefined && !d.pending) {
            nums++;
            sum += d.n;
          }
        }
      }
    }
    if (!partial) {
      if (nums) parts.push(`Average: ${formatStat(sum / nums)}`);
      parts.push(`Count: ${count}`);
      if (nums) parts.push(`Sum: ${formatStat(sum)}`);
    }
  }
  if (readOnly) parts.unshift('Read-only');
  status.textContent = parts.join('   ');
}

// ---------------------------------------------------------------------------
// Context menus

interface MenuItem {
  label?: string;
  action?: () => void;
  disabled?: boolean;
}
const SEP: MenuItem = {};
let menuEl: HTMLElement | null = null;

function closeMenu() {
  menuEl?.remove();
  menuEl = null;
}

/** Show a floating element (menu or palette), kept inside the window. */
function openPopup(m: HTMLElement, x: number, y: number) {
  closeMenu();
  document.body.append(m);
  const r = m.getBoundingClientRect();
  m.style.left = `${Math.max(4, Math.min(x, window.innerWidth - r.width - 4))}px`;
  m.style.top = `${Math.max(4, Math.min(y, window.innerHeight - r.height - 4))}px`;
  menuEl = m;
}

function showMenu(x: number, y: number, items: MenuItem[]) {
  const m = h('div', 'menu');
  for (const it of items) {
    if (!it.label) {
      m.append(h('div', 'sep'));
      continue;
    }
    const b = h('button', 'item', it.label);
    b.disabled = !!it.disabled;
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => {
      closeMenu();
      it.action?.();
      grid.focus();
    });
    m.append(b);
  }
  openPopup(m, x, y);
}

// Capture phase: close the old menu before a right-click opens a new one.
window.addEventListener(
  'mousedown',
  (e) => {
    if (menuEl && !menuEl.contains(e.target as Node)) closeMenu();
  },
  true,
);
window.addEventListener('blur', closeMenu);

function showCellMenu(e: MouseEvent, area: 'cell' | 'row' | 'col') {
  const { r1, c1, r2, c2 } = grid.sel;
  const info = sheets[current];
  const allRows = r1 === 0 && r2 >= grid.rows.count - 1;
  const allCols = c1 === 0 && c2 >= grid.cols.count - 1;
  const nr = r2 - r1 + 1;
  const nc = c2 - c1 + 1;
  const plural = (n: number, w: string) => (n === 1 ? `1 ${w}` : `${n} ${w}s`);
  const ro = readOnly;
  const rowOps = area !== 'col' && !allRows;
  const colOps = area !== 'row' && !allCols;
  const items: MenuItem[] = [
    { label: 'Copy', action: copyFromMenu },
    { label: 'Clear Contents', action: () => grid.clearSelection(), disabled: ro },
    { label: 'Highlight', action: () => applyStyle({ fill: 'FFFF00' }), disabled: !canFormat() },
    { label: 'Clear Highlight', action: () => applyStyle({ fill: null }), disabled: !canFormat() },
    SEP,
  ];
  if (rowOps) {
    items.push(
      { label: `Insert ${plural(nr, 'Row')} Above`, action: () => edit({ op: 'insertRows', sheet: current, at: r1, count: nr }), disabled: ro },
      { label: `Insert ${plural(nr, 'Row')} Below`, action: () => edit({ op: 'insertRows', sheet: current, at: r2 + 1, count: nr }), disabled: ro },
      {
        label: `Delete ${plural(nr, 'Row')}`,
        action: () => edit({ op: 'deleteRows', sheet: current, at: r1, count: Math.min(nr, Math.max(1, info.rowCount - r1)) }),
        disabled: ro || r1 >= info.rowCount,
      },
    );
  }
  if (rowOps && colOps) items.push(SEP);
  if (colOps) {
    items.push(
      { label: `Insert ${plural(nc, 'Column')} Left`, action: () => edit({ op: 'insertCols', sheet: current, at: c1, count: nc }), disabled: ro },
      { label: `Insert ${plural(nc, 'Column')} Right`, action: () => edit({ op: 'insertCols', sheet: current, at: c2 + 1, count: nc }), disabled: ro },
      {
        label: `Delete ${plural(nc, 'Column')}`,
        action: () => edit({ op: 'deleteCols', sheet: current, at: c1, count: Math.min(nc, Math.max(1, info.colCount - c1)) }),
        disabled: ro || c1 >= info.colCount,
      },
    );
  }
  const v = currentView();
  const hiddenInSel =
    [...v.hiddenRows].some((r) => r >= r1 && r <= r2) || [...v.hiddenCols].some((c) => c >= c1 && c <= c2);
  const anyHidden = v.hiddenRows.size + v.hiddenCols.size > 0;
  items.push(SEP);
  if (area !== 'col' && !allRows) items.push({ label: `Hide ${plural(nr, 'Row')}`, action: () => hideLines('row', r1, r2) });
  if (area !== 'row' && !allCols) items.push({ label: `Hide ${plural(nc, 'Column')}`, action: () => hideLines('col', c1, c2) });
  if (hiddenInSel) items.push({ label: 'Unhide', action: () => unhideLines(r1, c1, r2, c2) });
  if (anyHidden) items.push({ label: 'Show All Hidden Rows & Columns', action: showAllHidden });
  showMenu(e.clientX, e.clientY, items);
}

// ---------------------------------------------------------------------------
// View: hide/unhide, freeze, zoom, paper (view-only, never saved)

function hideLines(axis: 'row' | 'col', a: number, b: number) {
  const set = axis === 'row' ? currentView().hiddenRows : currentView().hiddenCols;
  for (let i = a; i <= b; i++) set.add(i);
  refreshView();
}

function unhideLines(r1: number, c1: number, r2: number, c2: number) {
  const v = currentView();
  for (const r of [...v.hiddenRows]) if (r >= r1 && r <= r2) v.hiddenRows.delete(r);
  for (const c of [...v.hiddenCols]) if (c >= c1 && c <= c2) v.hiddenCols.delete(c);
  refreshView();
}

function showAllHidden() {
  const v = currentView();
  v.hiddenRows.clear();
  v.hiddenCols.clear();
  refreshView();
}

const range = (a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_, k) => a + k);

function freeze(rows: number, cols: number) {
  const v = currentView();
  v.frozenRows = rows;
  v.frozenCols = cols;
  refreshView();
}

/** Collapse/expand the locked rows above the last frozen row (titles etc.). */
function toggleLockedRows() {
  const v = currentView();
  const lines = range(0, v.frozenRows - 2);
  const collapsed = lines.length > 0 && lines.every((r) => v.hiddenRows.has(r));
  for (const r of lines) collapsed ? v.hiddenRows.delete(r) : v.hiddenRows.add(r);
  refreshView();
}

/** Collapse/expand locked columns: keep the widest one (usually the name/task column). */
function toggleLockedCols() {
  const v = currentView();
  const info = sheets[current];
  const cols = range(0, v.frozenCols - 1);
  const width = (c: number) => info.colWidths[c] ?? info.defaultColWidth;
  const keep = cols.reduce((best, c) => (width(c) > width(best) ? c : best), cols[0] ?? 0);
  const lines = cols.filter((c) => c !== keep);
  const collapsed = lines.length > 0 && lines.every((c) => v.hiddenCols.has(c));
  for (const c of lines) collapsed ? v.hiddenCols.delete(c) : v.hiddenCols.add(c);
  refreshView();
}

function resetView() {
  views.delete(sheets[current].name);
  refreshView();
}

const freezeBtn = h('button', 'tool text-tool', 'Freeze ▾');
freezeBtn.title = 'Freeze panes, and collapse or expand the locked area (view only, not saved)';
freezeBtn.addEventListener('mousedown', (e) => e.preventDefault());
freezeBtn.addEventListener('click', () => {
  const v = currentView();
  const info = sheets[current];
  const { r, c } = grid.active;
  const lockedRows = range(0, v.frozenRows - 2);
  const rowsCollapsed = lockedRows.length > 0 && lockedRows.every((x) => v.hiddenRows.has(x));
  const colsCollapsed = v.frozenCols > 1 && range(0, v.frozenCols - 1).filter((x) => v.hiddenCols.has(x)).length === v.frozenCols - 1;
  const label = (rows: number, cols: number) =>
    [rows && `${rows} row${rows > 1 ? 's' : ''}`, cols && `${cols} column${cols > 1 ? 's' : ''}`].filter(Boolean).join(', ') || 'nothing';
  const b = freezeBtn.getBoundingClientRect();
  // Follow the selection: whole rows → freeze those rows, whole columns → those columns.
  const sel = grid.sel;
  const wholeRows = sel.c1 === 0 && sel.c2 >= grid.cols.count - 1 && !(sel.r1 === 0 && sel.r2 >= grid.rows.count - 1);
  const wholeCols = sel.r1 === 0 && sel.r2 >= grid.rows.count - 1 && !(sel.c1 === 0 && sel.c2 >= grid.cols.count - 1);
  const first: MenuItem = wholeRows
    ? { label: `Freeze Rows 1–${sel.r2 + 1}`, action: () => freeze(sel.r2 + 1, v.frozenCols) }
    : wholeCols
      ? { label: `Freeze Columns A–${colName(sel.c2)}`, action: () => freeze(v.frozenRows, sel.c2 + 1) }
      : { label: `Freeze Above & Left of ${address(r, c)}`, action: () => freeze(r, c), disabled: r === 0 && c === 0 };
  const items: MenuItem[] = [
    first,
    { label: 'Freeze Top Row', action: () => freeze(1, 0) },
    { label: 'Freeze First Column', action: () => freeze(0, 1) },
    { label: 'Unfreeze', action: () => freeze(0, 0), disabled: !v.frozenRows && !v.frozenCols },
    SEP,
    {
      label: rowsCollapsed ? `Expand Locked Rows (1–${v.frozenRows - 1})` : `Collapse Locked Rows (1–${v.frozenRows - 1})`,
      action: toggleLockedRows,
      disabled: v.frozenRows < 2,
    },
    {
      label: colsCollapsed ? 'Expand Locked Columns' : 'Collapse Locked Columns',
      action: toggleLockedCols,
      disabled: v.frozenCols < 2,
    },
    SEP,
    { label: `Reset View (file: ${label(info.frozenRows, info.frozenCols)} frozen, ${Math.round(info.zoom * 100)}%)`, action: resetView },
  ];
  showMenu(b.left, b.bottom + 2, items);
});

const paperBtn = h('button', 'tool');
paperBtn.innerHTML = `<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="M4 1h5.6L13 4.4V15H4V1zm1 1v12h7V5H9V2H5zm5 .4V4h1.6L10 2.4zM6 7h5v1H6V7zm0 2h5v1H6V9zm0 2h4v1H6v-1z"/></svg>`;
let paper = false;
paperBtn.addEventListener('click', () => {
  setPaper(!paper);
  post({ type: 'setPaper', on: paper });
  grid.focus();
});

const saveBtn = h('button', 'tool text-tool save-btn');
saveBtn.innerHTML = `<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="M13.35 1H2a1 1 0 0 0-1 1v12a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V3.65L13.35 1zM14 14H2V2h2v4h7V2h1.94L14 3.06V14zM5 2h5v3H5V2zm-1 7h8v4H4V9zm1 1v2h6v-2H5z"/></svg><span>Save</span>`;
saveBtn.addEventListener('click', () => triggerSave());
viewGroup.append(freezeBtn, paperBtn, saveBtn);

function triggerSave() {
  if (readOnly) return;
  const wasEditing = grid.isEditing;
  if (wasEditing) grid.commit();
  if (dirty || wasEditing) post({ type: 'save' });
  grid.focus();
}

function updateSaveButton() {
  saveBtn.disabled = readOnly || !dirty;
  saveBtn.classList.toggle('dirty', dirty && !readOnly);
  saveBtn.title = readOnly ? 'Read-only' : dirty ? 'Save changes (Ctrl/Cmd+S)' : 'No unsaved changes';
}

function setPaper(on: boolean) {
  paper = on;
  document.body.classList.toggle('paper', on);
  paperBtn.classList.toggle('pressed', on);
  paperBtn.title = on ? 'Paper mode on: sheet shown on white like Excel (click to follow the theme)' : 'Paper mode: show the sheet on white like Excel';
  grid.schedule(); // colours are painted on a canvas
}

function updateViewButtons() {
  const v = currentView();
  freezeBtn.classList.toggle('pressed', v.frozenRows > 0 || v.frozenCols > 0);
}

// Zoom: footer control, Ctrl/Cmd + mouse wheel or trackpad pinch.
const ZOOM_STEPS = [0.25, 0.33, 0.5, 0.6, 0.7, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
const zoomOut = h('button', 'tool', '−');
const zoomLabel = h('button', 'tool zoom-label', '100%');
const zoomIn = h('button', 'tool', '+');
zoomOut.title = 'Zoom out';
zoomIn.title = 'Zoom in (or Ctrl/Cmd + scroll, or pinch)';
zoomLabel.title = 'Reset to 100%';
zoomBox.append(zoomOut, zoomLabel, zoomIn);
for (const b of [zoomOut, zoomLabel, zoomIn]) b.addEventListener('mousedown', (e) => e.preventDefault());
const stepZoom = (dir: 1 | -1) => {
  const z = currentView().zoom;
  const next = dir > 0 ? ZOOM_STEPS.find((s) => s > z + 0.001) : [...ZOOM_STEPS].reverse().find((s) => s < z - 0.001);
  setZoom(next ?? z);
};
zoomOut.addEventListener('click', () => stepZoom(-1));
zoomIn.addEventListener('click', () => stepZoom(1));
zoomLabel.addEventListener('click', () => setZoom(1));

function setZoom(z: number) {
  const v = currentView();
  const next = Math.round(Math.min(4, Math.max(0.25, z)) * 100) / 100;
  if (next === v.zoom) return;
  v.zoom = next;
  refreshView();
}

function updateZoomBox() {
  zoomLabel.textContent = `${Math.round(currentView().zoom * 100)}%`;
}

function showSheetMenu(e: MouseEvent, tab: HTMLElement, i: number) {
  const ok = canManageSheets();
  showMenu(e.clientX, e.clientY, [
    { label: 'Rename', action: () => renameTab(tab, i), disabled: !ok },
    { label: 'Delete', action: () => edit({ op: 'deleteSheet', sheet: i }), disabled: !ok || sheets.length <= 1 },
    SEP,
    { label: 'Insert Sheet', action: () => edit({ op: 'addSheet' }), disabled: !ok },
  ]);
}

// ---------------------------------------------------------------------------
// Clipboard

const gridFocused = () => gridHost.contains(document.activeElement) && !grid.isEditing;

/** Copy ids, so a paste can be matched to Excel Reader's own copy and bring its formatting. */
let clipSeq = Date.now() % 1_000_000;
/** Above this many cells, copy text only (built by the host). */
const MAX_HTML_COPY_CELLS = 50_000;

function copyBounds() {
  const info = sheets[current];
  const { r1, c1 } = grid.sel;
  const r2 = Math.min(grid.sel.r2, Math.max(r1, info.rowCount - 1));
  const c2 = Math.min(grid.sel.c2, Math.max(c1, info.colCount - 1));
  return { r1, c1, r2, c2 };
}

/**
 * Copies the selection. Inside a copy event it writes plain text plus an HTML
 * table with colours and fonts (so Excel, Sheets and Docs keep the formatting);
 * the host keeps the full formatting for pasting back into Excel Reader.
 */
function copySelection(e?: ClipboardEvent) {
  const { r1, c1, r2, c2 } = copyBounds();
  const clipId = ++clipSeq;
  let written = false;
  if (e?.clipboardData && (r2 - r1 + 1) * (c2 - c1 + 1) <= MAX_HTML_COPY_CELLS) {
    const built = buildClipboard(r1, c1, r2, c2, clipId);
    if (built) {
      e.clipboardData.setData('text/plain', built.text);
      e.clipboardData.setData('text/html', built.html);
      written = true;
    }
  }
  post({ type: 'copyRange', sheet: current, r1, c1, r2, c2, clipId, writeText: !written });
}

const escHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const tsvField = (s: string) => (/[\t\n\r"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);

/** Text and HTML for a range from loaded rows, or null if some rows aren't loaded yet. */
function buildClipboard(r1: number, c1: number, r2: number, c2: number, clipId: number) {
  for (let r = r1; r <= r2; r++) if (!cache.isLoaded(r)) return null;
  const lines: string[] = [];
  const rows: string[] = [];
  for (let r = r1; r <= r2; r++) {
    const texts: string[] = [];
    const tds: string[] = [];
    for (let c = c1; c <= c2; c++) {
      const d = cache.cell(r, c);
      const v = d?.v ?? '';
      texts.push(tsvField(v));
      const s = d?.s ?? sheets[current].rowStyles[r] ?? sheets[current].colStyles[c];
      const css: string[] = [];
      if (s?.bg) css.push(`background:${s.bg}`);
      if (s?.color) css.push(`color:${s.color}`);
      if (s?.b) css.push('font-weight:bold');
      if (s?.i) css.push('font-style:italic');
      if (s?.u || s?.st) css.push(`text-decoration:${[s.u && 'underline', s.st && 'line-through'].filter(Boolean).join(' ')}`);
      if (s?.align) css.push(`text-align:${s.align}`);
      if (s?.size) css.push(`font-size:${s.size}pt`);
      const sides = ['top', 'right', 'bottom', 'left'];
      s?.bd?.forEach((b, i) => b && css.push(`border-${sides[i]}:${b.replace(/var\(--cell-fg\)/, '#000000')}`));
      tds.push(`<td${css.length ? ` style="${css.join(';')}"` : ''}>${escHtml(v)}</td>`);
    }
    lines.push(texts.join('\t'));
    rows.push(`<tr>${tds.join('')}</tr>`);
  }
  const html = `<table data-excel-reader-clip="${clipId}" style="border-collapse:collapse">${rows.join('')}</table>`;
  return { text: lines.join('\n'), html };
}

document.addEventListener('copy', (e) => {
  if (!gridFocused() && !menuCopy) return;
  e.preventDefault();
  copySelection(e);
});

/** Set while the context menu's Copy runs execCommand('copy'), so the copy event is ours. */
let menuCopy = false;
function copyFromMenu() {
  menuCopy = true;
  try {
    if (!document.execCommand('copy')) copySelection();
  } catch {
    copySelection();
  } finally {
    menuCopy = false;
  }
}

document.addEventListener('cut', (e) => {
  if (!gridFocused()) return;
  e.preventDefault();
  copySelection(e);
  grid.clearSelection();
});

document.addEventListener('paste', (e) => {
  if (!gridFocused() || readOnly) return;
  e.preventDefault();
  const text = e.clipboardData?.getData('text/plain') ?? '';
  if (!text) return;
  // Our own copy carries an id in its HTML; the host then pastes the formatting too.
  const clipId = Number(/data-excel-reader-clip="(\d+)"/.exec(e.clipboardData?.getData('text/html') ?? '')?.[1]) || undefined;
  const data = parseTsv(text.replace(/\r?\n$/, ''));
  const { r1, c1, r2, c2 } = grid.sel;
  const cells: CellInput[] = [];
  if (data.length === 1 && data[0].length === 1 && (r1 !== r2 || c1 !== c2)) {
    // Single value into a range: fill it (bounded to the data area + 1000 rows).
    const lastR = Math.min(r2, sheets[current].rowCount + 1000);
    for (let r = r1; r <= lastR; r++) for (let c = c1; c <= c2; c++) cells.push({ r, c, input: data[0][0] });
  } else {
    data.forEach((row, i) => row.forEach((input, j) => cells.push({ r: r1 + i, c: c1 + j, input })));
    const maxCols = Math.max(...data.map((r) => r.length));
    grid.select(r1, c1, r1 + data.length - 1, c1 + maxCols - 1);
  }
  commitCells(cells, { clipId, text, origin: { r: r1, c: c1 } });
});

// ---------------------------------------------------------------------------
// Find (Ctrl/Cmd+F)

const findBox = h('div', 'find');
const findInput = h('input', 'find-input');
const findCount = h('span', 'find-count');
const findPrev = h('button', 'find-btn', '↑');
const findNext = h('button', 'find-btn', '↓');
const findClose = h('button', 'find-btn', '×');
findInput.placeholder = 'Find';
findPrev.title = 'Previous match (Shift+Enter)';
findNext.title = 'Next match (Enter)';
findClose.title = 'Close (Escape)';
findBox.append(findInput, findCount, findPrev, findNext, findClose);
findBox.hidden = true;
gridHost.append(findBox);

let findReq = 0;
function runFind(backwards: boolean) {
  const query = findInput.value;
  if (!query) {
    findCount.textContent = '';
    return;
  }
  post({ type: 'find', sheet: current, query, r: grid.active.r, c: grid.active.c, backwards, reqId: ++findReq });
}

function openFind() {
  findBox.hidden = false;
  findInput.focus();
  findInput.select();
}
function closeFind() {
  findBox.hidden = true;
  grid.focus();
}

findInput.addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (e.key === 'Enter') runFind(e.shiftKey);
  else if (e.key === 'Escape') closeFind();
});
findInput.addEventListener('input', () => (findCount.textContent = ''));
findPrev.addEventListener('click', () => runFind(true));
findNext.addEventListener('click', () => runFind(false));
findClose.addEventListener('click', closeFind);

window.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  const key = e.key.toLowerCase();
  const inInput = e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement;
  if (mod && key === 's') {
    e.preventDefault();
    triggerSave();
  } else if (mod && key === 'z' && !inInput && !grid.isEditing) {
    e.preventDefault();
    post({ type: e.shiftKey ? 'redo' : 'undo' });
  } else if (mod && key === 'y' && !inInput && !grid.isEditing) {
    e.preventDefault();
    post({ type: 'redo' });
  } else if (mod && key === 'f') {
    e.preventDefault();
    openFind();
  } else if (e.key === 'Escape') {
    closeMenu();
    if (!findBox.hidden && !grid.isEditing) closeFind();
  } else if (mod && e.key === 'PageDown') {
    e.preventDefault();
    if (current < sheets.length - 1) showSheet(current + 1);
  } else if (mod && e.key === 'PageUp') {
    e.preventDefault();
    if (current > 0) showSheet(current - 1);
  }
});

// ---------------------------------------------------------------------------
// Banner

function showBanner(messages: string[]) {
  banner.replaceChildren();
  banner.hidden = messages.length === 0;
  for (const msg of messages) {
    const row = h('div', 'banner-row');
    const text = h('span', '', msg);
    const close = h('button', 'banner-close', '×');
    close.title = 'Dismiss';
    close.addEventListener('click', () => {
      row.remove();
      if (!banner.childElementCount) banner.hidden = true;
    });
    row.append(text, close);
    banner.append(row);
  }
}

// ---------------------------------------------------------------------------
// Messages from the extension host

window.addEventListener('message', (event: MessageEvent<ToWebview>) => {
  const msg = event.data;
  switch (msg.type) {
    case 'init': {
      sheets = msg.sheets;
      kind = msg.kind;
      readOnly = msg.readOnly;
      dirty = !!msg.dirty;
      document.body.classList.toggle('no-gridlines', !msg.gridlines);
      setPaper(msg.paper);
      grid.setScale(msg.scale ?? 1);
      const warnings = [...msg.warnings];
      if (readOnly) warnings.unshift('This file is read-only.');
      showBanner(warnings);
      updateFormatButtons();
      updateSaveButton();
      const saved = initialized ? current : vscode.getState()?.sheet ?? 0;
      initialized = true;
      showSheet(Math.min(saved, sheets.length - 1));
      grid.focus();
      break;
    }
    case 'rows':
      cache.onRows(msg.sheet, msg.reqId, unpackRows(msg.rows));
      break;
    case 'settings':
      document.body.classList.toggle('no-gridlines', !msg.gridlines);
      setPaper(msg.paper);
      grid.setScale(msg.scale ?? 1);
      grid.schedule();
      break;
    case 'refresh': {
      const prevName = sheets[current]?.name;
      sheets = msg.sheets;
      if (msg.dirty !== undefined) {
        dirty = msg.dirty;
        updateSaveButton();
      }
      const target = msg.focus?.sheet ?? current;
      const same = target === current && sheets[current]?.name === prevName;
      // Renames keep the grid position; other sheet switches start fresh.
      showSheet(target, same || target === current);
      if (msg.focus?.r !== undefined || msg.focus?.c !== undefined) {
        grid.scrollIntoView(msg.focus.r ?? grid.active.r, msg.focus.c ?? grid.active.c);
      }
      break;
    }
    case 'found':
      if (msg.reqId !== findReq) break;
      if (!msg.match) {
        findCount.textContent = 'No results';
        break;
      }
      findCount.textContent = `${msg.total} match${msg.total === 1 ? '' : 'es'}`;
      grid.select(msg.match.r, msg.match.c, msg.match.r, msg.match.c);
      grid.scrollIntoView(msg.match.r, msg.match.c);
      break;
    case 'error':
      showBanner([msg.message]);
      break;
  }
});

post({ type: 'ready' });
