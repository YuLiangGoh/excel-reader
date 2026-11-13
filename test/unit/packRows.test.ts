import { describe, expect, it } from 'vitest';
import { packRows, unpackRows } from '../../src/shared/packRows';
import type { RowData } from '../../src/shared/types';

describe('packRows', () => {
  it('sends each style once and round-trips', () => {
    const bold = { b: true as const };
    const rows: RowData[] = [
      { r: 0, cells: [{ v: 'a', k: 's', s: bold }, null, { v: '1', k: 'n', n: 1, s: { b: true } }] },
      { r: 1, cells: [{ v: 'b', k: 's' }, { v: '', k: 's', s: { bg: '#FF0000' } }] },
    ];
    const packed = packRows(rows);
    expect(packed.styles).toEqual([{ b: true }, { bg: '#FF0000' }]);
    expect(packed.rows[0].cells[2]?.s).toBe(0);
    const back = unpackRows(packed);
    expect(back).toEqual(rows);
    expect(back[0].cells[0]?.s).toBe(back[0].cells[2]?.s); // shared object
  });
});
