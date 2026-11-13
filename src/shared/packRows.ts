import type { CellData, CellStyle, RowData } from './types';

/**
 * Rows on the wire: each distinct style is sent once and cells refer to it by
 * index. A formatted sheet has thousands of cells but only dozens of styles, so
 * this cuts messages several-fold and lets cells share style objects.
 */
export interface PackedRows {
  styles: CellStyle[];
  rows: { r: number; cells: (Omit<CellData, 's'> & { s?: number } | null)[] }[];
}

export function packRows(rows: RowData[]): PackedRows {
  const styles: CellStyle[] = [];
  const index = new Map<string, number>();
  const ref = (s: CellStyle) => {
    const k = JSON.stringify(s);
    let i = index.get(k);
    if (i === undefined) {
      i = styles.push(s) - 1;
      index.set(k, i);
    }
    return i;
  };
  return {
    styles,
    rows: rows.map(({ r, cells }) => ({
      r,
      cells: cells.map((c) => (c ? (c.s ? { ...c, s: ref(c.s) } : (c as Omit<CellData, 's'>)) : null)),
    })),
  };
}

export function unpackRows({ styles, rows }: PackedRows): RowData[] {
  return rows.map(({ r, cells }) => ({
    r,
    cells: cells.map((c) => (c ? (c.s !== undefined ? { ...c, s: styles[c.s] } : (c as CellData)) : null)),
  }));
}
