import type { EditRequest, ToHost, ToWebview } from '../src/shared/messages';
import type { CellInput, CellRange, FileKind, SheetInfo, StylePatch, WholeLines } from '../src/shared/types';
import { RowCache } from './cache';
import { Grid } from './grid';
import { address, formatStat, parseAddress, parseTsv } from './util';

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
toolbar.append(addressBox, formatGroup, fx, formulaBar);
footer.append(tabs, addSheetBtn, status);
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
  onResize: (axis, indices, px) => {
    // CSV can't store sizes: keep them in the view only.
    if (kind === 'csv' || readOnly) grid.setLocalSize(axis, indices, px);
    else edit({ op: 'resize', sheet: current, axis, indices, px });
  },
});
grid.keepEditingOnBlurTo = formulaBar;

function commitCells(cells: CellInput[]) {
  if (readOnly || !cells.length) return;
  // Optimistic display until the host's refresh lands.
  for (const { r, c, input } of cells) {
    cache.put(r, c, input === '' ? null : { v: input, k: 's' });
  }
  grid.schedule();
  edit({ op: 'setCells', sheet: current, cells });
}

// ---------------------------------------------------------------------------
// Sheets & tabs

function showSheet(i: number, keepPosition = false) {
  current = Math.max(0, Math.min(sheets.length - 1, i));
  vscode.setState({ sheet: current });
  const info = sheets[current];
  if (!keepPosition) cache.reset(current, info.rowCount);
  else cache.invalidate(info.rowCount);
  grid.setSheet(info, keepPosition);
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
    { label: 'Copy', action: copySelection },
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
  showMenu(e.clientX, e.clientY, items);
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

function copySelection() {
  const info = sheets[current];
  const { r1, c1 } = grid.sel;
  const r2 = Math.min(grid.sel.r2, Math.max(r1, info.rowCount - 1));
  const c2 = Math.min(grid.sel.c2, Math.max(c1, info.colCount - 1));
  post({ type: 'copyRange', sheet: current, r1, c1, r2, c2 });
}

document.addEventListener('copy', (e) => {
  if (!gridFocused()) return;
  e.preventDefault();
  copySelection();
});

document.addEventListener('cut', (e) => {
  if (!gridFocused()) return;
  e.preventDefault();
  copySelection();
  grid.clearSelection();
});

document.addEventListener('paste', (e) => {
  if (!gridFocused() || readOnly) return;
  e.preventDefault();
  const text = e.clipboardData?.getData('text/plain') ?? '';
  if (!text) return;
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
  commitCells(cells);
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
  if (mod && e.key.toLowerCase() === 'f') {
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
      document.body.classList.toggle('no-gridlines', !msg.gridlines);
      const warnings = [...msg.warnings];
      if (readOnly) warnings.unshift('This file is read-only.');
      showBanner(warnings);
      updateFormatButtons();
      const saved = initialized ? current : vscode.getState()?.sheet ?? 0;
      initialized = true;
      showSheet(Math.min(saved, sheets.length - 1));
      grid.focus();
      break;
    }
    case 'rows':
      cache.onRows(msg.sheet, msg.reqId, msg.rows);
      break;
    case 'refresh': {
      const prevName = sheets[current]?.name;
      sheets = msg.sheets;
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
