import type { CellInput, CellRange, ResizeAxis, RowData, SheetInfo, StylePatch, WholeLines } from '../shared/types';

export interface Undoable {
  undo(): void;
  redo(): void;
}

/** Thrown for user-facing validation errors (bad sheet name, etc.). */
export class UserError extends Error {}

/**
 * Format-independent spreadsheet model. Every mutating method performs the
 * change immediately and returns an Undoable that can reverse / replay it.
 */
export interface SheetModel {
  readonly warnings: string[];
  sheets(): SheetInfo[];
  getRows(sheet: number, from: number, to: number): RowData[];
  /** Plain-text value of a cell, for copy. */
  getText(sheet: number, r: number, c: number): string;
  /**
   * Sets cells from typed input. With `paste`, cells take the copied values and
   * full formatting instead, tiled from `paste.origin` (formats that can carry it).
   */
  setCells(sheet: number, cells: CellInput[], paste?: PasteSource): Undoable;
  /** Values and formatting of a range, for a later formatted paste. Undefined if unsupported. */
  copyCells?(sheet: number, r1: number, c1: number, r2: number, c2: number): CopiedCells | undefined;
  insertRows(sheet: number, at: number, count: number): Undoable;
  deleteRows(sheet: number, at: number, count: number): Undoable;
  insertCols(sheet: number, at: number, count: number): Undoable;
  deleteCols(sheet: number, at: number, count: number): Undoable;
  setStyle(sheet: number, range: CellRange, patch: StylePatch, whole?: WholeLines): Undoable;
  /** Set row heights / column widths in px; null resets to the default. */
  resize(sheet: number, axis: ResizeAxis, indices: number[], px: number | null): Undoable;
  addSheet(): Undoable;
  renameSheet(sheet: number, name: string): Undoable;
  deleteSheet(sheet: number): Undoable;
  serialize(): Promise<Uint8Array>;
}

/** A copied block: per cell, the raw value and full style (model-specific, opaque). */
export interface CopiedCells {
  rows: number;
  cols: number;
  cells: { value: unknown; style: unknown }[][];
}

export interface PasteSource {
  copied: CopiedCells;
  /** Target cell that receives the copied block's top-left. */
  origin: { r: number; c: number };
}

/** Build an Undoable from before/after snapshots of some state. */
export function snapshotUndo<T>(snap: () => T, restore: (s: T) => void, mutate: () => void): Undoable {
  const before = snap();
  mutate();
  const after = snap();
  return { undo: () => restore(before), redo: () => restore(after) };
}

export function colName(c: number): string {
  let s = '';
  c += 1;
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}
