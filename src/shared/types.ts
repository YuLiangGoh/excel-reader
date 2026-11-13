/** Shared between the extension host and the webview. All row/col indices are 0-based. */

export interface CellStyle {
  b?: true; // bold
  i?: true; // italic
  u?: true; // underline
  st?: true; // strikethrough
  color?: string; // CSS colour for text
  bg?: string; // CSS colour for fill
  align?: 'left' | 'center' | 'right' | 'justify';
  valign?: 'top' | 'middle' | 'bottom';
  wrap?: true;
  size?: number; // font size in pt
  pat?: string; // Excel fill pattern (e.g. "darkTrellis"); drawn in `pfg` over `bg`
  pfg?: string; // pattern colour
  bd?: [top: string | null, right: string | null, bottom: string | null, left: string | null]; // CSS border shorthands
}

export type CellKind = 'n' | 's' | 'b' | 'd' | 'e';

export interface CellData {
  /** Display text, formatted as Excel would show it. */
  v: string;
  /** Text shown in the formula bar / editor, when it differs from `v`. */
  e?: string;
  /** Value kind; drives default alignment. */
  k: CellKind;
  /** Underlying number (incl. formula results), for status-bar stats. */
  n?: number;
  /** True when the cell holds a formula. */
  f?: true;
  /** Formula entered in VS Code that has no cached result yet. */
  pending?: true;
  s?: CellStyle;
}

export interface RowData {
  r: number;
  cells: (CellData | null)[];
}

export type Merge = [r1: number, c1: number, r2: number, c2: number];

export interface SheetInfo {
  name: string;
  rowCount: number;
  colCount: number;
  /** Column widths in px; sparse — missing entries use defaultColWidth. */
  colWidths: Record<number, number>;
  /** Row heights in px; sparse — missing entries use defaultRowHeight. */
  rowHeights: Record<number, number>;
  defaultColWidth: number;
  defaultRowHeight: number;
  frozenRows: number;
  frozenCols: number;
  merges: Merge[];
  hasFormulas: boolean;
  /** Zoom saved in the file (1 = 100%). */
  zoom: number;
  /** False when the file hides gridlines. */
  gridlines: boolean;
  /** Whole-column / whole-row formatting, shown on empty cells. Sparse. */
  colStyles: Record<number, CellStyle>;
  rowStyles: Record<number, CellStyle>;
}

export interface CellInput {
  r: number;
  c: number;
  /** Raw user input: "=SUM(A1:A3)", "42", "hello", "" to clear. */
  input: string;
}

/** Formatting change; hex colours are "RRGGBB", null clears, undefined leaves unchanged. */
export interface StylePatch {
  fill?: string | null;
  color?: string | null;
}

export interface CellRange {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Whole rows/columns selected: also format them as rows/columns, like Excel. */
export interface WholeLines {
  rows?: [number, number];
  cols?: [number, number];
}

export type ResizeAxis = 'row' | 'col';

export type FileKind = 'xlsx' | 'xlsm' | 'csv';
