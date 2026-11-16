import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type { CellData, CellInput, CellRange, CellStyle, Merge, ResizeAxis, RowData, SheetInfo, StylePatch, WholeLines } from '../shared/types';
import { colName, type CopiedCells, type PasteSource, type SheetModel, snapshotUndo, type Undoable, UserError } from './SheetModel';
import {
  charWidthToPx,
  dateToSerial,
  dateToInput,
  formatDate,
  formatNumber,
  isDateFormat,
  parseInput,
  parseThemeColors,
  pointsToPx,
  toCellStyle,
} from './format';
import { injectMacros, readMacroParts, type MacroParts } from './xlsmMacros';
import { injectFormControls, readFormControls, type SheetControls } from './formControls';
import { ConditionalFormats, type XCondFormat } from './conditional';
import { evaluate, FormulaError, FormulaUnsupported, type Node, nowSerial, parseFormula, type Scalar, todaySerial } from './formula';

const DEFAULT_COL_PX = 64;
const DEFAULT_ROW_PX = 20;
const MAX_STYLE_CELLS = 500_000;
const MAX_STYLE_LINES = 20_000;
const MAX_COLS = 16_384;

/** Parts ExcelJS cannot round-trip; their presence triggers a warning banner. */
const LOSSY_PARTS: [RegExp, string][] = [
  [/^xl\/charts\//, 'charts'],
  [/^xl\/pivotTables\//, 'pivot tables'],
  [/^xl\/slicers\//, 'slicers'],
  [/^xl\/timelines\//, 'timelines'],
  [/^xl\/threadedComments\//, 'threaded comments'],
  [/^xl\/externalLinks\//, 'external links'],
  [/^xl\/activeX\//, 'ActiveX controls'],
];

// Loose view of ExcelJS internals we rely on.
type AnyWs = ExcelJS.Worksheet & {
  _merges: Record<string, { model: { top: number; left: number; bottom: number; right: number } }>;
  _rows: (ExcelJS.Row | undefined)[];
  id: number;
  mergeCellsWithoutStyle(range: string): void;
  model: { merges: string[]; [k: string]: unknown };
};
type AnyWb = ExcelJS.Workbook & { _worksheets: (ExcelJS.Worksheet | undefined)[] };

type Rect = { top: number; left: number; bottom: number; right: number };

export class XlsxModel implements SheetModel {
  readonly warnings: string[] = [];
  /** Compiled conditional formatting, keyed by the sheet's rule list. */
  private readonly cfCache = new WeakMap<object, ConditionalFormats>();
  /** VBA codeName per worksheet, so renamed sheets keep their module. */
  private readonly codeNames = new Map<ExcelJS.Worksheet, string>();
  /** Form controls per worksheet, put back on save (ExcelJS drops them). */
  private readonly controls = new Map<ExcelJS.Worksheet, SheetControls>();

  private constructor(
    private readonly wb: ExcelJS.Workbook,
    private readonly macros: MacroParts | undefined,
    /** The workbook's theme colours, for `theme="n"` references. */
    private readonly theme: string[],
  ) {}

  static async load(data: Uint8Array, isMacroFile: boolean): Promise<XlsxModel> {
    const zip = await JSZip.loadAsync(data);
    const wb = new ExcelJS.Workbook();
    // ExcelJS' typings want a Node Buffer; a Uint8Array works at runtime.
    await wb.xlsx.load(data as unknown as ArrayBuffer);
    if (wb.worksheets.length === 0) wb.addWorksheet('Sheet1');

    const macros = isMacroFile ? await readMacroParts(zip) : undefined;
    const theme = parseThemeColors(await zip.file('xl/theme/theme1.xml')?.async('string'));
    const model = new XlsxModel(wb, macros, theme);
    for (const ws of wb.worksheets) {
      const code = macros?.sheetCodeNames.get(ws.name);
      if (code) model.codeNames.set(ws, code);
    }
    const controls = await readFormControls(zip);
    for (const ws of wb.worksheets) {
      const c = controls.sheets.get(ws.name);
      if (c) model.controls.set(ws, c);
    }

    const lost = new Set<string>(controls.lost);
    zip.forEach((path) => {
      for (const [re, label] of LOSSY_PARTS) if (re.test(path)) lost.add(label);
    });
    if (lost.size) {
      model.warnings.push(
        `This workbook contains ${[...lost].join(', ')}, which Excel Reader cannot preserve. Saving will remove them.`,
      );
    }
    if (isMacroFile && !macros) {
      model.warnings.push('No VBA project was found in this macro-enabled workbook.');
    }
    for (const ws of wb.worksheets) normalizeSharedFormulas(ws);
    return model;
  }

  // -------------------------------------------------------------------------
  // Reading

  private ws(sheet: number): AnyWs {
    const ws = this.wb.worksheets[sheet];
    if (!ws) throw new UserError(`Sheet ${sheet + 1} does not exist.`);
    return ws as AnyWs;
  }

  sheets(): SheetInfo[] {
    return this.wb.worksheets.map((w) => {
      const ws = w as AnyWs;
      const colWidths: Record<number, number> = {};
      const defaultColWidth = ws.properties.defaultColWidth
        ? charWidthToPx(ws.properties.defaultColWidth)
        : DEFAULT_COL_PX;
      const defaultRowHeight = ws.properties.defaultRowHeight
        ? pointsToPx(ws.properties.defaultRowHeight)
        : DEFAULT_ROW_PX;
      const cols = (ws as unknown as { _columns?: ExcelJS.Column[] })._columns ?? [];
      const colStyles: Record<number, CellStyle> = {};
      const rowStyles: Record<number, CellStyle> = {};
      cols.forEach((col, i) => {
        if (!col) return;
        if (col.hidden) colWidths[i] = 0;
        else if (col.width) colWidths[i] = charWidthToPx(col.width);
        const s = toCellStyle(col.style as Parameters<typeof toCellStyle>[0], this.theme);
        if (s) colStyles[i] = s;
      });
      const rowHeights: Record<number, number> = {};
      let hasFormulas = false;
      ws.eachRow({ includeEmpty: true }, (row, n) => {
        if (row.hidden) rowHeights[n - 1] = 0;
        else if (row.height) rowHeights[n - 1] = pointsToPx(row.height);
        const s = toCellStyle((row as unknown as { style?: Parameters<typeof toCellStyle>[0] }).style, this.theme);
        if (s) rowStyles[n - 1] = s;
        if (!hasFormulas) {
          row.eachCell((cell) => {
            if (cell.type === ExcelJS.ValueType.Formula) hasFormulas = true;
          });
        }
      });
      const view = ws.views?.[0] as
        | { state?: string; xSplit?: number; ySplit?: number; zoomScale?: number; showGridLines?: boolean }
        | undefined;
      const frozen = view?.state === 'frozen';
      return {
        name: ws.name,
        rowCount: ws.rowCount,
        colCount: Math.max(ws.columnCount, cols.length),
        colWidths,
        rowHeights,
        defaultColWidth,
        defaultRowHeight,
        frozenRows: frozen ? view?.ySplit ?? 0 : 0,
        frozenCols: frozen ? view?.xSplit ?? 0 : 0,
        merges: Object.values(ws._merges).map(({ model: m }) => [m.top - 1, m.left - 1, m.bottom - 1, m.right - 1] as Merge),
        hasFormulas,
        colStyles,
        rowStyles,
        zoom: Math.min(4, Math.max(0.1, (view?.zoomScale ?? 100) / 100)),
        gridlines: view?.showGridLines !== false,
      };
    });
  }

  getRows(sheet: number, from: number, to: number): RowData[] {
    const ws = this.ws(sheet);
    const out: RowData[] = [];
    const last = Math.min(to, ws.rowCount);
    for (let r = from; r < last; r++) {
      const row = ws.findRow(r + 1);
      const cells: (CellData | null)[] = [];
      // Not row.eachCell(): it skips cells without a value, which hides styled empty cells.
      const rowCells = (row as unknown as { _cells?: (ExcelJS.Cell | undefined)[] } | undefined)?._cells ?? [];
      rowCells.forEach((cell, i) => {
        if (!cell || cell.type === ExcelJS.ValueType.Merge) return;
        const d = cellData(cell, this.theme, (f) => this.calcFormula(ws, f));
        if (d) cells[i] = d;
      });
      this.applyConditional(ws, r, cells);
      for (let i = 0; i < cells.length; i++) if (cells[i] === undefined) cells[i] = null;
      out.push({ r, cells });
    }
    return out;
  }

  private conditional(ws: AnyWs): ConditionalFormats | null {
    const list = (ws as unknown as { conditionalFormattings?: XCondFormat[] }).conditionalFormattings;
    if (!list?.length) return null;
    let cf = this.cfCache.get(list);
    if (!cf) this.cfCache.set(list, (cf = new ConditionalFormats(list, this.theme)));
    return cf;
  }

  /** Overlay conditional-formatting results onto a row's cells. */
  private applyConditional(ws: AnyWs, r: number, cells: (CellData | null)[]) {
    const cf = this.conditional(ws);
    if (!cf?.size) return;
    const get = (rr: number, cc: number): Scalar => this.valueAt(ws, rr, cc);
    for (const [c, st] of cf.rowStyles(r, 0, MAX_COLS - 1, get)) {
      const cell = cells[c] ?? { v: '', k: 's' as const };
      const merged = { ...cell.s, ...st };
      // A conditional fill replaces the cell's own fill, pattern included.
      if (st.bg && !st.pat) {
        delete merged.pat;
        delete merged.pfg;
      }
      // A conditional fill without a font colour keeps text dark, as on paper.
      if (st.bg && !st.color && !cell.s?.bg) merged.color = '#000000';
      cells[c] = { ...cell, s: merged };
    }
  }

  // -------------------------------------------------------------------------
  // Formulas without a saved result (typed here, or saved by a tool that does not
  // calculate) are worked out with the small evaluator, for display only. The file
  // still asks Excel to recalculate everything when it is opened.

  private readonly parsed = new Map<string, Node | null>();

  /** A cell's value; formulas with no saved result are evaluated. */
  private valueAt(ws: AnyWs, r: number, c: number, seen = new Set<string>(), strict = false): Scalar {
    const cell = ws.findRow(r + 1)?.findCell(c + 1);
    if (!cell) return null;
    if (cell.type === ExcelJS.ValueType.Formula && (cell.value as ExcelJS.CellFormulaValue).result === undefined) {
      const v = this.calcFormula(ws, cell.formula ?? '', seen);
      // Inside a formula, an input we can't work out makes the whole result unknown.
      if (v === undefined && strict) throw new FormulaUnsupported('depends on an uncalculated formula');
      return v ?? null;
    }
    return scalarOf(cell);
  }

  /** Result of a formula (without "="), or undefined when it can't be evaluated here. */
  private calcFormula(ws: AnyWs, formula: string, seen = new Set<string>()): Scalar | undefined {
    if (seen.has(formula) || seen.size > 50) return undefined; // circular or too deep
    let node = this.parsed.get(formula);
    if (node === undefined) {
      try {
        node = parseFormula(formula);
      } catch {
        node = null;
      }
      this.parsed.set(formula, node);
    }
    if (!node) return undefined;
    const next = new Set(seen).add(formula);
    try {
      return evaluate(node, { get: (r, c) => this.valueAt(ws, r, c, next, true), dr: 0, dc: 0, today: todaySerial(), now: nowSerial() });
    } catch {
      return undefined; // FormulaUnsupported (e.g. VLOOKUP, other sheets) or a bug: show the formula instead
    }
  }

  getText(sheet: number, r: number, c: number): string {
    const ws = this.ws(sheet);
    const cell = ws.findRow(r + 1)?.findCell(c + 1);
    return (cell && cellData(cell, this.theme, (f) => this.calcFormula(ws, f))?.v) ?? '';
  }

  // -------------------------------------------------------------------------
  // Cell edits

  copyCells(sheet: number, r1: number, c1: number, r2: number, c2: number): CopiedCells | undefined {
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_STYLE_CELLS) return undefined;
    const ws = this.ws(sheet);
    const cells: CopiedCells['cells'] = [];
    for (let r = r1; r <= r2; r++) {
      const row: CopiedCells['cells'][number] = [];
      for (let c = c1; c <= c2; c++) {
        const cell = ws.findRow(r + 1)?.findCell(c + 1);
        let value: unknown = cell?.value ?? null;
        // Formulas paste as their result: references aren't shifted.
        if (value && typeof value === 'object' && ('formula' in value || 'sharedFormula' in value)) {
          value = (value as { result?: unknown }).result ?? null;
          if (value === null) {
            const v = this.calcFormula(ws, cell!.formula ?? '');
            value = v instanceof FormulaError ? { error: v.code } : v ?? null;
          }
        }
        if (cell?.type === ExcelJS.ValueType.Merge) value = null;
        // Empty unformatted cells paste as plain, clearing the target's formatting (as in Excel).
        row.push({ value: structuredClone(value), style: structuredClone(cell?.style ?? {}) });
      }
      cells.push(row);
    }
    return { rows: r2 - r1 + 1, cols: c2 - c1 + 1, cells };
  }

  setCells(sheet: number, inputs: CellInput[], paste?: PasteSource): Undoable {
    const ws = this.ws(sheet);
    // Cells are looked up by address on undo/redo: a structural edit's undo
    // replaces the sheet's Cell objects, so references taken now would go stale.
    type Snap = { value: ExcelJS.CellValue; style: Partial<ExcelJS.Style> };
    const snap = (): Snap[] =>
      inputs.map(({ r, c }) => {
        const cell = ws.getCell(r + 1, c + 1);
        return { value: cell.value, style: cell.style };
      });
    const restore = (s: Snap[]) => {
      for (let i = s.length - 1; i >= 0; i--) {
        const cell = ws.getCell(inputs[i].r + 1, inputs[i].c + 1);
        cell.value = s[i].value;
        cell.style = s[i].style;
      }
    };
    return snapshotUndo(snap, restore, () => {
      for (const { r, c, input } of inputs) {
        const cell = ws.getCell(r + 1, c + 1);
        if (!paste) {
          this.applyInput(cell, input);
          continue;
        }
        const { copied, origin } = paste;
        const mod = (n: number, m: number) => ((n % m) + m) % m;
        const src = copied.cells[mod(r - origin.r, copied.rows)][mod(c - origin.c, copied.cols)];
        cell.value = structuredClone(src.value) as ExcelJS.CellValue;
        cell.style = structuredClone(src.style) as Partial<ExcelJS.Style>;
      }
    });
  }

  private applyInput(cell: ExcelJS.Cell, input: string) {
    const p = parseInput(input);
    const numFmt = cell.numFmt;
    const withFmt = (fmt: string) => {
      cell.style = { ...cell.style, numFmt: fmt };
    };
    switch (p.kind) {
      case 'empty':
        cell.value = null;
        break;
      case 'formula':
        cell.value = { formula: p.formula } as ExcelJS.CellFormulaValue;
        this.wb.calcProperties.fullCalcOnLoad = true;
        break;
      case 'number':
        cell.value = p.value;
        if (p.percent && !numFmt?.includes('%')) withFmt(Number.isInteger(p.value * 100) ? '0%' : '0.00%');
        break;
      case 'boolean':
        cell.value = p.value;
        break;
      case 'date':
        cell.value = p.value;
        if (!isDateFormat(numFmt)) withFmt(p.hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd');
        break;
      case 'string':
        cell.value = p.value;
        break;
    }
  }

  // -------------------------------------------------------------------------
  // Formatting

  setStyle(sheet: number, range: CellRange, patch: StylePatch, whole?: WholeLines): Undoable {
    const ws = this.ws(sheet);
    const { r1, c1, r2, c2 } = range;
    const lineCount = (whole?.cols ? whole.cols[1] - whole.cols[0] + 1 : 0) + (whole?.rows ? whole.rows[1] - whole.rows[0] + 1 : 0);
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_STYLE_CELLS || lineCount > MAX_STYLE_LINES) {
      throw new UserError('Selection is too large to format. Select fewer cells.');
    }
    // Whole columns/rows carry their own style, so empty cells (and cells added
    // later) pick it up, exactly as in Excel. Assign new objects rather than using
    // ExcelJS' column.fill setters, which mutate style objects shared between cells.
    // Targets are re-resolved on every undo/redo (see setCells).
    type Styled = { style: Partial<ExcelJS.Style> };
    const targets = (): Styled[] => {
      const out: Styled[] = [];
      if (whole?.cols) for (let c = whole.cols[0]; c <= whole.cols[1]; c++) out.push(ws.getColumn(c + 1) as unknown as Styled);
      if (whole?.rows) for (let r = whole.rows[0]; r <= whole.rows[1]; r++) out.push(ws.getRow(r + 1) as unknown as Styled);
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(ws.getCell(r + 1, c + 1));
      return out;
    };
    type Snap = Partial<ExcelJS.Style>[];
    const snap = (): Snap => targets().map((t) => t.style);
    const restore = (s: Snap) => targets().forEach((t, i) => (t.style = s[i]));
    return snapshotUndo(snap, restore, () => {
      for (const t of targets()) t.style = applyPatch(t.style ?? {}, patch);
    });
  }

  resize(sheet: number, axis: ResizeAxis, indices: number[], px: number | null): Undoable {
    const ws = this.ws(sheet);
    const items = () => indices.map((i) => (axis === 'col' ? ws.getColumn(i + 1) : ws.getRow(i + 1)));
    const value = px === null ? undefined : axis === 'col' ? Math.max(0, (px - 5) / 7) : (px * 3) / 4;
    const get = (it: ExcelJS.Column | ExcelJS.Row) =>
      axis === 'col' ? (it as ExcelJS.Column).width : (it as ExcelJS.Row).height;
    const set = (it: ExcelJS.Column | ExcelJS.Row, v: number | undefined) => {
      if (axis === 'col') (it as ExcelJS.Column).width = v as number;
      else (it as ExcelJS.Row).height = v as number;
    };
    const before = items().map(get);
    items().forEach((it) => set(it, value));
    return {
      undo: () => items().forEach((it, k) => set(it, before[k])),
      redo: () => items().forEach((it) => set(it, value)),
    };
  }

  // -------------------------------------------------------------------------
  // Structural edits — undo via whole-sheet snapshots, which is simple and exact.

  private sheetSnapshot(ws: AnyWs) {
    // Deep copy: ws.model shares live cell-model objects that later edits and saves mutate.
    return () => ({ model: structuredClone(ws.model), merges: Object.values(ws._merges).map((m) => ({ ...m.model })) });
  }

  private sheetRestore(ws: AnyWs) {
    return (s: { model: AnyWs['model']; merges: Rect[] }) => {
      ws._merges = {};
      ws.model = structuredClone(s.model);
      for (const m of s.merges) ws.mergeCellsWithoutStyle(rectToRange(m));
    };
  }

  /** Runs `fn` with merges detached, then re-applies them through `map`. */
  private withMerges(ws: AnyWs, map: (m: Rect) => Rect | null, fn: () => void) {
    const merges = Object.values(ws._merges).map((m) => ({ ...m.model }));
    for (const m of merges) ws.unMergeCells(m.top, m.left, m.bottom, m.right);
    fn();
    for (const m of merges) {
      const n = map(m);
      if (n && n.bottom >= n.top && n.right >= n.left && (n.bottom > n.top || n.right > n.left)) {
        ws.mergeCellsWithoutStyle(rectToRange(n));
      }
    }
  }

  private structural(sheet: number, map: (m: Rect) => Rect | null, fn: (ws: AnyWs) => void): Undoable {
    const ws = this.ws(sheet);
    return snapshotUndo(this.sheetSnapshot(ws), this.sheetRestore(ws), () => this.withMerges(ws, map, () => fn(ws)));
  }

  insertRows(sheet: number, at: number, count: number): Undoable {
    const A = at + 1;
    return this.structural(
      sheet,
      (m) => ({ ...m, top: shiftIns(m.top, A, count), bottom: m.bottom >= A ? m.bottom + count : m.bottom }),
      (ws) => ws.spliceRows(A, 0, ...Array.from({ length: count }, () => [])),
    );
  }

  deleteRows(sheet: number, at: number, count: number): Undoable {
    const A = at + 1;
    return this.structural(
      sheet,
      (m) => ({ ...m, top: shiftDelStart(m.top, A, count), bottom: shiftDelEnd(m.bottom, A, count) }),
      (ws) => ws.spliceRows(A, count),
    );
  }

  insertCols(sheet: number, at: number, count: number): Undoable {
    const A = at + 1;
    return this.structural(
      sheet,
      (m) => ({ ...m, left: shiftIns(m.left, A, count), right: m.right >= A ? m.right + count : m.right }),
      (ws) => ws.spliceColumns(A, 0, ...Array.from({ length: count }, () => [])),
    );
  }

  deleteCols(sheet: number, at: number, count: number): Undoable {
    const A = at + 1;
    return this.structural(
      sheet,
      (m) => ({ ...m, left: shiftDelStart(m.left, A, count), right: shiftDelEnd(m.right, A, count) }),
      (ws) => ws.spliceColumns(A, count),
    );
  }

  // -------------------------------------------------------------------------
  // Sheets

  addSheet(): Undoable {
    const names = new Set(this.wb.worksheets.map((w) => w.name.toLowerCase()));
    let n = this.wb.worksheets.length + 1;
    while (names.has(`sheet${n}`)) n++;
    const ws = this.wb.addWorksheet(`Sheet${n}`) as AnyWs;
    const wb = this.wb as AnyWb;
    return {
      undo: () => this.wb.removeWorksheet(ws.id),
      redo: () => {
        wb._worksheets[ws.id] = ws;
      },
    };
  }

  renameSheet(sheet: number, name: string): Undoable {
    const ws = this.ws(sheet);
    const clean = validateSheetName(
      name,
      this.wb.worksheets.filter((w) => w !== ws).map((w) => w.name),
    );
    const before = ws.name;
    ws.name = clean;
    return { undo: () => (ws.name = before), redo: () => (ws.name = clean) };
  }

  deleteSheet(sheet: number): Undoable {
    if (this.wb.worksheets.length <= 1) throw new UserError('A workbook must contain at least one sheet.');
    const ws = this.ws(sheet);
    const wb = this.wb as AnyWb;
    this.wb.removeWorksheet(ws.id);
    return {
      undo: () => {
        wb._worksheets[ws.id] = ws;
      },
      redo: () => this.wb.removeWorksheet(ws.id),
    };
  }

  // -------------------------------------------------------------------------

  async serialize(): Promise<Uint8Array> {
    this.clearStaleStyleIds();
    let buf: Uint8Array = new Uint8Array(await this.wb.xlsx.writeBuffer());
    const controls = new Map<string, SheetControls>();
    for (const ws of this.wb.worksheets) {
      const c = this.controls.get(ws);
      if (c) controls.set(ws.name, c);
    }
    if (controls.size) buf = await injectFormControls(buf, controls);
    if (!this.macros) return buf;
    const names = new Map<string, string>();
    for (const ws of this.wb.worksheets) {
      const code = this.codeNames.get(ws);
      if (code) names.set(ws.name, code);
    }
    return injectMacros(buf, this.macros, names);
  }

  /**
   * ExcelJS caches each cell's style number (s="n") on the cell's model while
   * saving, and only overwrites it when the new style is non-default. A cell
   * whose style went back to default would keep its old number, which points at
   * an unrelated style once the style table is rebuilt. Clear them so every save
   * computes fresh numbers from cell.style.
   */
  private clearStaleStyleIds() {
    for (const ws of this.wb.worksheets as AnyWs[]) {
      for (const row of ws._rows) {
        for (const cell of (row as unknown as { _cells?: unknown[] } | undefined)?._cells ?? []) {
          const model = (cell as unknown as { _value?: { model?: { styleId?: number } } })?._value?.model;
          if (model) delete model.styleId;
        }
      }
    }
  }

  /** Exposed for tests. */
  get workbook(): ExcelJS.Workbook {
    return this.wb;
  }
}

// ---------------------------------------------------------------------------
// Helpers

/** New style object with the patch applied; never mutates shared style parts. */
function applyPatch(style: Partial<ExcelJS.Style>, patch: StylePatch): Partial<ExcelJS.Style> {
  const s: Partial<ExcelJS.Style> = { ...style };
  if (patch.fill !== undefined) {
    if (patch.fill === null) delete s.fill;
    else s.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + patch.fill.toUpperCase() } };
  }
  if (patch.color !== undefined) {
    const font = { ...(s.font ?? {}) };
    if (patch.color === null) delete font.color;
    else font.color = { argb: 'FF' + patch.color.toUpperCase() };
    s.font = font;
  }
  return s;
}

function rectToRange(m: Rect): string {
  return `${colName(m.left - 1)}${m.top}:${colName(m.right - 1)}${m.bottom}`;
}

const shiftIns = (x: number, A: number, n: number) => (x >= A ? x + n : x);
/** New start index of a span after deleting [A, A+n-1]. */
const shiftDelStart = (x: number, A: number, n: number) => (x < A ? x : x >= A + n ? x - n : A);
/** New end index of a span after deleting [A, A+n-1]. */
const shiftDelEnd = (x: number, A: number, n: number) => (x < A ? x : x >= A + n ? x - n : A - 1);

const INVALID_SHEET_CHARS = /[\\/?*[\]:]/;

export function validateSheetName(raw: string, others: string[]): string {
  const name = raw.trim();
  if (!name) throw new UserError('Sheet name cannot be empty.');
  if (name.length > 31) throw new UserError('Sheet name must be 31 characters or fewer.');
  if (INVALID_SHEET_CHARS.test(name)) throw new UserError('Sheet name cannot contain \\ / ? * [ ] :');
  if (name.startsWith("'") || name.endsWith("'")) throw new UserError('Sheet name cannot start or end with an apostrophe.');
  if (others.some((o) => o.toLowerCase() === name.toLowerCase())) {
    throw new UserError(`A sheet named "${name}" already exists.`);
  }
  return name;
}

/** Turn shared formulas into plain ones so individual cells can be edited safely. */
function normalizeSharedFormulas(ws: ExcelJS.Worksheet) {
  const pending: [ExcelJS.Cell, ExcelJS.CellFormulaValue][] = [];
  ws.eachRow((row) =>
    row.eachCell((cell) => {
      if (cell.type !== ExcelJS.ValueType.Formula) return;
      const v = cell.value as ExcelJS.CellFormulaValue & { sharedFormula?: string; shareType?: string };
      if (v.sharedFormula || v.shareType === 'shared') {
        pending.push([cell, { formula: cell.formula, result: v.result } as ExcelJS.CellFormulaValue]);
      }
    }),
  );
  for (const [cell, value] of pending) cell.value = value;
}

/** A cell's value as a formula scalar (dates → serial numbers). */
function scalarOf(cell: ExcelJS.Cell | undefined): Scalar {
  if (!cell) return null;
  let v: unknown = cell.value;
  if (v && typeof v === 'object' && 'formula' in v) v = (v as ExcelJS.CellFormulaValue).result;
  if (v && typeof v === 'object' && 'sharedFormula' in v) v = (v as { result?: unknown }).result;
  if (v == null) return null;
  if (typeof v === 'number' || typeof v === 'boolean' || typeof v === 'string') return v;
  if (v instanceof Date) return dateToSerial(v);
  if (typeof v === 'object') {
    if ('error' in v) return new FormulaError(String((v as ExcelJS.CellErrorValue).error));
    if ('richText' in v) return richTextToString(v);
    if ('hyperlink' in v) return richTextToString((v as ExcelJS.CellHyperlinkValue).text);
  }
  return String(v);
}

function richTextToString(v: unknown): string {
  if (typeof v === 'string') return v;
  if (v && typeof v === 'object' && 'richText' in v) {
    return (v as ExcelJS.CellRichTextValue).richText.map((t) => t.text).join('');
  }
  return v == null ? '' : String(v);
}

/** Display text + kind for a raw value (or formula result). */
function display(value: unknown, numFmt: string | undefined): Pick<CellData, 'v' | 'k' | 'n'> & { e?: string } {
  if (value == null) return { v: '', k: 's' };
  if (typeof value === 'number') {
    const v = formatNumber(value, numFmt);
    return { v, k: 'n', e: String(value), n: value };
  }
  if (typeof value === 'boolean') return { v: value ? 'TRUE' : 'FALSE', k: 'b' };
  if (value instanceof Date) return { v: formatDate(value, numFmt), k: 'd', e: dateToInput(value) };
  if (typeof value === 'string') return { v: value, k: 's' };
  if (typeof value === 'object') {
    if ('error' in value) return { v: String((value as ExcelJS.CellErrorValue).error), k: 'e' };
    if ('richText' in value) return { v: richTextToString(value), k: 's' };
    if ('hyperlink' in value) return { v: richTextToString((value as ExcelJS.CellHyperlinkValue).text), k: 's' };
  }
  return { v: String(value), k: 's' };
}

function cellData(cell: ExcelJS.Cell, theme: string[], calc?: (formula: string) => Scalar | undefined): CellData | null {
  const s = toCellStyle(cell.style as Parameters<typeof toCellStyle>[0], theme);
  const value = cell.value;
  if (value == null) return s ? { v: '', k: 's', s } : null;

  let out: CellData;
  if (cell.type === ExcelJS.ValueType.Formula) {
    const fv = value as ExcelJS.CellFormulaValue;
    const formula = '=' + (cell.formula ?? fv.formula);
    const computed = fv.result === undefined ? calc?.(cell.formula ?? fv.formula ?? '') : undefined;
    if (fv.result === undefined && computed === undefined) {
      out = { v: formula, k: 's', f: true, pending: true };
    } else if (fv.result === undefined) {
      const d = computed instanceof FormulaError ? { v: computed.code, k: 'e' as const } : display(computed, cell.numFmt);
      out = { v: d.v, k: d.k, f: true, e: formula };
      if ('n' in d && d.n !== undefined) out.n = d.n;
    } else {
      const d = display(fv.result, cell.numFmt);
      out = { v: d.v, k: d.k, f: true, e: formula };
      if (d.n !== undefined) out.n = d.n;
    }
  } else {
    const d = display(value, cell.numFmt);
    out = { v: d.v, k: d.k };
    if (d.n !== undefined) out.n = d.n;
    if (d.e !== undefined && d.e !== d.v) out.e = d.e;
    if (d.k === 's' && d.v.startsWith('=')) out.e = "'" + d.v;
  }
  if (s) out.s = s;
  return out;
}
