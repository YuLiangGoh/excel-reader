import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { CsvModel } from '../../src/model/CsvModel';

const fixture = (n: string) => new Uint8Array(readFileSync(new URL(`../fixtures/${n}`, import.meta.url)));
const text = async (m: CsvModel) => new TextDecoder().decode(await m.serialize());

describe('CsvModel', () => {
  it('round-trips unchanged files, only dropping unnecessary quotes', async () => {
    const tsv = fixture('data.tsv');
    expect(await CsvModel.load(tsv, 'data.tsv').serialize()).toEqual(tsv);
    const csv = new TextDecoder().decode(fixture('people.csv'));
    expect(await text(CsvModel.load(fixture('people.csv'), 'people.csv'))).toBe(csv.replace('"New York"', 'New York'));
  });

  it('parses quoted fields and detects numbers', () => {
    const m = CsvModel.load(fixture('people.csv'), 'people.csv');
    const rows = m.getRows(0, 0, 10);
    expect(rows).toHaveLength(4);
    expect(rows[1].cells[3]?.v).toBe('Likes "quotes", commas');
    expect(rows[3].cells[3]?.v).toBe('multi\r\nline');
    expect(rows[1].cells[1]).toMatchObject({ v: '30', k: 'n' });
    expect(m.sheets()[0]).toMatchObject({ name: 'people', rowCount: 4, colCount: 4 });
  });

  it('edits, inserts and deletes with undo, keeping CRLF and delimiter', async () => {
    const m = CsvModel.load(fixture('people.csv'), 'people.csv');
    const original = await text(m);
    const e = m.setCells(0, [{ r: 2, c: 3, input: 'new, note' }, { r: 6, c: 1, input: 'x' }]);
    expect(await text(m)).toContain('Bob,25,Paris,"new, note"\r\n');
    expect(m.sheets()[0].rowCount).toBe(7);
    e.undo();
    expect(await text(m)).toBe(original);
    m.insertCols(0, 1, 1);
    expect(m.getRows(0, 0, 1)[0].cells.map((c) => c?.v ?? '')).toEqual(['name', '', 'age', 'city', 'notes']);
    const d = m.deleteRows(0, 0, 1);
    expect(m.getRows(0, 0, 1)[0].cells[0]?.v).toBe('Alice');
    d.undo();
    expect(m.getRows(0, 0, 1)[0].cells[0]?.v).toBe('name');
  });

  it('rejects formatting that CSV cannot store', () => {
    const m = CsvModel.load(fixture('people.csv'), 'people.csv');
    expect(() => m.setStyle()).toThrow(/colours/);
    expect(() => m.resize()).toThrow();
  });

  it('uses tabs for tsv', async () => {
    const m = CsvModel.load(fixture('data.tsv'), 'data.tsv');
    m.setCells(0, [{ r: 1, c: 1, input: '4,5' }]);
    expect(await text(m)).toBe('id\tvalue\n1\t4,5\n2\t-7\n');
  });
});
