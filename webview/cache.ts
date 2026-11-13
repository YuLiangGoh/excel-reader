import type { CellData, RowData } from '../src/shared/types';

const BLOCK = 100;
const MAX_BLOCKS = 300;

interface Block {
  rows: Map<number, RowData>;
  /** False until the first response arrives. */
  loaded: boolean;
  stale: boolean;
  reqId?: number;
}

/**
 * Caches row windows fetched from the extension host. Stale blocks (after an
 * edit) keep serving their old data until the refetch lands, so the grid
 * never flashes empty.
 */
export class RowCache {
  private blocks = new Map<number, Block>();
  private requests = new Map<number, { sheet: number; block: number }>();
  private nextReq = 1;
  sheet = 0;
  rowCount = 0;

  constructor(
    private readonly request: (sheet: number, from: number, to: number, reqId: number) => void,
    private readonly onLoaded: () => void,
  ) {}

  reset(sheet: number, rowCount: number) {
    this.sheet = sheet;
    this.rowCount = rowCount;
    this.blocks.clear();
  }

  invalidate(rowCount: number) {
    this.rowCount = rowCount;
    for (const b of this.blocks.values()) {
      b.stale = true;
      b.reqId = undefined;
    }
  }

  /** undefined = not loaded yet; null = known empty. */
  cell(r: number, c: number): CellData | null | undefined {
    if (r >= this.rowCount) return null;
    const b = this.blocks.get(Math.floor(r / BLOCK));
    if (!b?.loaded) return undefined;
    return b.rows.get(r)?.cells[c] ?? null;
  }

  isLoaded(r: number): boolean {
    return r >= this.rowCount || !!this.blocks.get(Math.floor(r / BLOCK))?.loaded;
  }

  /** Optimistically set a cell before the host confirms. */
  put(r: number, c: number, cell: CellData | null) {
    const b = this.blocks.get(Math.floor(r / BLOCK));
    if (!b?.loaded) return;
    let row = b.rows.get(r);
    if (!row) b.rows.set(r, (row = { r, cells: [] }));
    row.cells[c] = cell;
  }

  ensure(from: number, to: number) {
    const last = Math.min(to, this.rowCount);
    if (from >= last) return;
    const b0 = Math.floor(from / BLOCK);
    const b1 = Math.floor((last - 1) / BLOCK);
    for (let i = b0; i <= b1; i++) {
      const b = this.blocks.get(i);
      if (b && (!b.stale || b.reqId !== undefined)) continue;
      const reqId = this.nextReq++;
      this.requests.set(reqId, { sheet: this.sheet, block: i });
      if (b) b.reqId = reqId;
      else this.blocks.set(i, { rows: new Map(), loaded: false, stale: true, reqId });
      this.request(this.sheet, i * BLOCK, (i + 1) * BLOCK, reqId);
    }
    this.evict(b0, b1);
  }

  onRows(sheet: number, reqId: number, rows: RowData[]) {
    const req = this.requests.get(reqId);
    this.requests.delete(reqId);
    if (!req || sheet !== this.sheet) return;
    const b = this.blocks.get(req.block);
    if (!b || b.reqId !== reqId) return;
    b.rows = new Map(rows.map((row) => [row.r, row]));
    b.loaded = true;
    b.stale = false;
    b.reqId = undefined;
    this.onLoaded();
  }

  private evict(b0: number, b1: number) {
    if (this.blocks.size <= MAX_BLOCKS) return;
    for (const key of this.blocks.keys()) {
      if (key < b0 - 20 || key > b1 + 20) this.blocks.delete(key);
    }
  }
}
