import type { PackedRows } from './packRows';
import type { CellInput, CellRange, FileKind, ResizeAxis, RowData, SheetInfo, StylePatch, WholeLines } from './types';

export type EditRequest =
  | {
      op: 'setCells';
      sheet: number;
      cells: CellInput[];
      /** A paste from Excel Reader's own copy: brings the copied formatting along. */
      paste?: { clipId?: number; text: string; origin: { r: number; c: number } };
    }
  | { op: 'insertRows'; sheet: number; at: number; count: number }
  | { op: 'deleteRows'; sheet: number; at: number; count: number }
  | { op: 'insertCols'; sheet: number; at: number; count: number }
  | { op: 'deleteCols'; sheet: number; at: number; count: number }
  | { op: 'setStyle'; sheet: number; range: CellRange; patch: StylePatch; whole?: WholeLines }
  | { op: 'resize'; sheet: number; axis: ResizeAxis; indices: number[]; px: number | null }
  | { op: 'addSheet' }
  | { op: 'renameSheet'; sheet: number; name: string }
  | { op: 'deleteSheet'; sheet: number };

export type ToHost =
  | { type: 'ready' }
  | { type: 'getRows'; sheet: number; from: number; to: number; reqId: number }
  | { type: 'edit'; edit: EditRequest }
  | {
      type: 'copyRange';
      sheet: number;
      r1: number;
      c1: number;
      r2: number;
      c2: number;
      /** Id the webview put in the clipboard's HTML, to recognise the paste. */
      clipId: number;
      /** Also write the text to the clipboard (when the webview couldn't). */
      writeText: boolean;
    }
  | { type: 'setPaper'; on: boolean }
  | { type: 'save' }
  | { type: 'undo' }
  | { type: 'redo' }
  | { type: 'find'; sheet: number; query: string; r: number; c: number; backwards: boolean; reqId: number };

export type ToWebview =
  | {
      type: 'init';
      fileName: string;
      kind: FileKind;
      sheets: SheetInfo[];
      readOnly: boolean;
      dirty?: boolean;
      warnings: string[];
      gridlines: boolean;
      paper: boolean;
      /** Size multiplier: 0.75 to match Excel for Mac, 1 for Windows sizing. */
      scale?: number;
    }
  | { type: 'settings'; gridlines: boolean; paper: boolean; scale?: number }
  | { type: 'rows'; sheet: number; reqId: number; rows: PackedRows }
  /** Model changed (edit/undo/redo/revert/save): drop cached rows and refetch. */
  | { type: 'refresh'; sheets: SheetInfo[]; dirty?: boolean; focus?: { sheet: number; r?: number; c?: number } }
  | { type: 'found'; reqId: number; match: { r: number; c: number } | null; total: number }
  | { type: 'error'; message: string };
