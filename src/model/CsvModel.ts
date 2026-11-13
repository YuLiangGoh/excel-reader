import Papa from 'papaparse';
import type { CellData, CellInput, RowData, SheetInfo } from '../shared/types';
import { type SheetModel, snapshotUndo, type Undoable, UserError } from './SheetModel';

const NUMERIC = /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$|^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/;

/** CSV/TSV as a single sheet of strings. Cell text is stored and saved verbatim. */
export class CsvModel implements SheetModel {
  readonly warnings: string[] = [];
  private rows: string[][];

  private constructor(
    rows: string[][],
    private readonly name: string,
    private readonly delimiter: string,
    private readonly newline: string,
    private readonly bom: boolean,
    private readonly trailingNewline: boolean,
  ) {
    this.rows = rows;
  }

  static load(data: Uint8Array, fileName: string): CsvModel {
    let text = new TextDecoder('utf-8').decode(data);
    const bom = text.charCodeAt(0) === 0xfeff;
    if (bom) text = text.slice(1);

    const isTsv = /\.tsv$/i.test(fileName);
    const result = Papa.parse<string[]>(text, {
      delimiter: isTsv ? '\t' : '', // '' = auto-detect
      skipEmptyLines: false,
    });
    const rows = result.data;
    const newline = result.meta.linebreak || (text.includes('\r\n') ? '\r\n' : '\n');
    const trailingNewline = /\r?\n$/.test(text);
    // A trailing newline produces one extra empty row.
    if (trailingNewline && rows.length && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === '') {
      rows.pop();
    }
    const base = fileName.replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '') || 'Sheet1';
    const model = new CsvModel(rows, base.slice(0, 31), result.meta.delimiter || ',', newline, bom, trailingNewline);
    const fatal = result.errors.filter((e) => e.type === 'Quotes');
    if (fatal.length) {
      model.warnings.push(`Parsing problem near row ${fatal[0].row! + 1}: ${fatal[0].message}. Check the file before saving.`);
    }
    return model;
  }

  sheets(): SheetInfo[] {
    let colCount = 0;
    for (const r of this.rows) if (r.length > colCount) colCount = r.length;
    return [
      {
        name: this.name,
        rowCount: this.rows.length,
        colCount,
        colWidths: {},
        rowHeights: {},
        defaultColWidth: 100,
        defaultRowHeight: 22,
        frozenRows: 0,
        frozenCols: 0,
        merges: [],
        hasFormulas: false,
        colStyles: {},
        rowStyles: {},
        zoom: 1,
        gridlines: true,
      },
    ];
  }

  getRows(_sheet: number, from: number, to: number): RowData[] {
    const out: RowData[] = [];
    for (let r = from; r < Math.min(to, this.rows.length); r++) {
      out.push({
        r,
        cells: this.rows[r].map((v): CellData | null => {
          if (v === '') return null;
          return NUMERIC.test(v.trim()) ? { v, k: 'n', n: Number(v.trim().replace(/,/g, '')) } : { v, k: 's' };
        }),
      });
    }
    return out;
  }

  getText(_sheet: number, r: number, c: number): string {
    return this.rows[r]?.[c] ?? '';
  }

  private snap = () => this.rows.map((r) => r.slice());
  private restore = (s: string[][]) => {
    this.rows = s.map((r) => r.slice());
  };
  private mutate(fn: () => void): Undoable {
    return snapshotUndo(this.snap, this.restore, fn);
  }

  setCells(_sheet: number, cells: CellInput[]): Undoable {
    // Snapshot only the touched rows so undo stays cheap on large files.
    const touched = new Map<number, string[] | undefined>();
    for (const { r } of cells) if (!touched.has(r)) touched.set(r, this.rows[r]?.slice());
    const lenBefore = this.rows.length;
    const apply = () => {
      for (const { r, c, input } of cells) {
        while (this.rows.length <= r) this.rows.push([]);
        const row = this.rows[r];
        while (row.length <= c) row.push('');
        row[c] = input;
      }
    };
    apply();
    return {
      undo: () => {
        for (const [r, row] of touched) if (row) this.rows[r] = row.slice();
        this.rows.length = lenBefore;
      },
      redo: apply,
    };
  }

  insertRows(_sheet: number, at: number, count: number): Undoable {
    return this.mutate(() => {
      while (this.rows.length < at) this.rows.push([]);
      this.rows.splice(at, 0, ...Array.from({ length: count }, () => []));
    });
  }

  deleteRows(_sheet: number, at: number, count: number): Undoable {
    return this.mutate(() => {
      this.rows.splice(at, count);
    });
  }

  insertCols(_sheet: number, at: number, count: number): Undoable {
    return this.mutate(() => {
      for (const row of this.rows) if (row.length > at) row.splice(at, 0, ...Array<string>(count).fill(''));
    });
  }

  deleteCols(_sheet: number, at: number, count: number): Undoable {
    return this.mutate(() => {
      for (const row of this.rows) row.splice(at, count);
    });
  }

  setStyle(): Undoable {
    throw new UserError("CSV files can't store colours. Save as .xlsx to keep formatting.");
  }
  resize(): Undoable {
    throw new UserError("CSV files can't store row heights or column widths.");
  }

  addSheet(): Undoable {
    throw new UserError('CSV files can only contain one sheet.');
  }
  renameSheet(): Undoable {
    throw new UserError('CSV sheets take their name from the file name.');
  }
  deleteSheet(): Undoable {
    throw new UserError('CSV files can only contain one sheet.');
  }

  async serialize(): Promise<Uint8Array> {
    let text = Papa.unparse(this.rows, { delimiter: this.delimiter, newline: this.newline, quotes: false });
    if (this.trailingNewline && this.rows.length) text += this.newline;
    if (this.bom) text = '﻿' + text;
    return new TextEncoder().encode(text);
  }
}
