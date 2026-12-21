import { readFileSync } from 'node:fs';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { XlsxModel } from '../../src/model/XlsxModel';

const fixture = (n: string) => new Uint8Array(readFileSync(new URL(`../fixtures/${n}`, import.meta.url)));
const reload = async (buf: Uint8Array) => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf as unknown as ArrayBuffer);
  return wb;
};

describe('XlsxModel reading', () => {
  it('lists sheets with layout info', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const [sales, notes, big] = m.sheets();
    expect([sales.name, notes.name, big.name]).toEqual(['Sales', 'Notes', 'Big']);
    expect(sales.frozenRows).toBe(1);
    expect(sales.frozenCols).toBe(1);
    expect(sales.merges).toContainEqual([8, 0, 8, 2]);
    expect(sales.colWidths[0]).toBe(18 * 7 + 5);
    expect(sales.rowHeights[11]).toBe(40);
    expect(sales.hasFormulas).toBe(true);
    expect(big.rowCount).toBe(5000);
  });

  it('formats values like Excel', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const rows = m.getRows(0, 0, 12);
    const at = (r: number, c: number) => rows[r].cells[c];
    expect(at(0, 0)).toMatchObject({ v: 'Region', s: { b: true, bg: '#4472C4', color: '#FFFFFF', align: 'center' } });
    expect(at(1, 2)).toMatchObject({ v: '$9.50', k: 'n', e: '9.5' });
    expect(at(1, 3)).toMatchObject({ v: '$1,140.00', f: true, e: '=B2*C2' });
    expect(at(1, 4)).toMatchObject({ v: '15 Jan 2026', k: 'd', e: '2026-01-15' });
    expect(at(1, 5)?.v).toMatch(/%$/);
    expect(at(9, 0)?.v).toBe('Rich text');
    expect(at(10, 0)?.v).toBe('Link');
    expect(at(10, 1)).toMatchObject({ v: 'TRUE', k: 'b' });
    expect(at(10, 2)).toMatchObject({ v: '#DIV/0!', k: 'e' });
    expect(at(8, 1)).toBeFalsy(); // merged slave
  });
});

describe('XlsxModel editing', () => {
  it('edits values and formulas, keeps styles, and undoes', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const u = m.setCells(0, [
      { r: 1, c: 1, input: '150' },
      { r: 1, c: 3, input: '=B2*C2*2' },
      { r: 0, c: 0, input: 'Area' },
      { r: 13, c: 0, input: '2026-05-01' },
      { r: 13, c: 1, input: '12.5%' },
    ]);
    let rows = m.getRows(0, 0, 14);
    expect(rows[1].cells[1]?.v).toBe('150');
    expect(rows[1].cells[3]).toMatchObject({ v: '$2,850.00', e: '=B2*C2*2' }); // no saved result: calculated here
    expect(rows[0].cells[0]).toMatchObject({ v: 'Area', s: { b: true, bg: '#4472C4' } });
    expect(rows[13].cells[0]).toMatchObject({ v: '2026-05-01', k: 'd' });
    expect(rows[13].cells[1]?.v).toBe('12.50%');

    const out = await m.serialize();
    const wbXml = await (await JSZip.loadAsync(out)).file('xl/workbook.xml')!.async('string');
    expect(wbXml).toMatch(/<calcPr[^>]*fullCalcOnLoad="1"/);
    const wb = await reload(out);
    const ws = wb.getWorksheet('Sales')!;
    expect(ws.getCell('B2').value).toBe(150);
    expect((ws.getCell('D2').value as ExcelJS.CellFormulaValue).formula).toBe('B2*C2*2');
    expect(ws.getCell('A1').font?.bold).toBe(true);
    expect(ws.getCell('C3').numFmt).toBe('"$"#,##0.00');

    u.undo();
    rows = m.getRows(0, 0, 14);
    expect(rows[1].cells[1]?.v).toBe('120');
    expect(rows[0].cells[0]?.v).toBe('Region');
    u.redo();
    expect(m.getRows(0, 1, 2)[0].cells[1]?.v).toBe('150');
  });

  it('inserts and deletes rows/cols, shifting merges, with undo', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const ins = m.insertRows(0, 2, 2);
    expect(m.getRows(0, 4, 5)[0].cells[0]?.v).toBe('South');
    expect(m.sheets()[0].merges).toContainEqual([10, 0, 10, 2]);
    expect(m.getRows(0, 2, 3)[0].cells.filter(Boolean)).toHaveLength(0);
    ins.undo();
    expect(m.getRows(0, 2, 3)[0].cells[0]?.v).toBe('South');
    expect(m.sheets()[0].merges).toEqual([[8, 0, 8, 2]]);

    const delC = m.deleteCols(0, 1, 1); // remove Units; merge A9:C9 → A9:B9
    expect(m.getRows(0, 0, 1)[0].cells[1]?.v).toBe('Price');
    expect(m.sheets()[0].merges).toEqual([[8, 0, 8, 1]]);
    expect(m.sheets()[0].colWidths[1]).toBe(12 * 7 + 5);
    delC.undo();
    expect(m.getRows(0, 0, 1)[0].cells[1]?.v).toBe('Units');

    m.insertCols(0, 0, 1);
    expect(m.getRows(0, 0, 1)[0].cells[1]?.v).toBe('Region');
    m.deleteRows(0, 0, 1);
    const wb = await reload(await m.serialize());
    expect(wb.getWorksheet('Sales')!.getCell('B1').value).toBe('North');
  });

  it('adds, renames and deletes sheets with undo', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const add = m.addSheet();
    expect(m.sheets().map((s) => s.name)).toEqual(['Sales', 'Notes', 'Big', 'Sheet4']);
    expect(() => m.renameSheet(3, 'notes')).toThrow(/already exists/);
    expect(() => m.renameSheet(3, 'a/b')).toThrow();
    m.renameSheet(3, 'Summary');
    const del = m.deleteSheet(1);
    expect(m.sheets().map((s) => s.name)).toEqual(['Sales', 'Big', 'Summary']);
    del.undo();
    expect(m.sheets().map((s) => s.name)).toEqual(['Sales', 'Notes', 'Big', 'Summary']);
    add.undo();
    expect(m.sheets().map((s) => s.name)).toEqual(['Sales', 'Notes', 'Big']);
    add.redo();
    const wb = await reload(await m.serialize());
    expect(wb.worksheets.map((w) => w.name)).toEqual(['Sales', 'Notes', 'Big', 'Summary']);
  });
});

describe('XlsxModel formatting', () => {
  it('sets fill and text colour without touching other styles, with undo', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const u = m.setStyle(0, { r1: 0, c1: 0, r2: 1, c2: 1 }, { fill: 'ffff00' });
    let rows = m.getRows(0, 0, 2);
    expect(rows[0].cells[0]?.s).toMatchObject({ bg: '#FFFF00', b: true, align: 'center' });
    expect(rows[1].cells[1]?.s).toMatchObject({ bg: '#FFFF00', color: '#000000' });
    expect(m.getRows(0, 2, 3)[0].cells[1]?.s?.bg).toBeUndefined(); // B3 untouched, no shared-style leak

    m.setStyle(0, { r1: 1, c1: 0, r2: 1, c2: 0 }, { color: 'FF0000' });
    expect(m.getRows(0, 1, 2)[0].cells[0]?.s?.color).toBe('#FF0000');

    const wb = await reload(await m.serialize());
    const ws = wb.getWorksheet('Sales')!;
    expect((ws.getCell('B2').fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FFFFFF00');
    expect(ws.getCell('C2').numFmt).toBe('"$"#,##0.00');

    u.undo();
    rows = m.getRows(0, 0, 2);
    expect(rows[0].cells[0]?.s?.bg).toBe('#4472C4');
    expect(rows[1].cells[1]?.s?.bg).toBeUndefined();

    m.setStyle(0, { r1: 0, c1: 0, r2: 0, c2: 0 }, { fill: null });
    expect(m.getRows(0, 0, 1)[0].cells[0]?.s?.bg).toBeUndefined();
  });

  it('fills empty cells in a range', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    m.setStyle(0, { r1: 5, c1: 0, r2: 5, c2: 7 }, { fill: '00B0F0' }); // row 6 is empty
    const row = m.getRows(0, 5, 6)[0];
    for (let c = 0; c <= 7; c++) expect(row.cells[c]).toMatchObject({ v: '', s: { bg: '#00B0F0' } });
  });

  it('fills whole columns, including empty cells beyond the data, with undo', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const u = m.setStyle(0, { r1: 0, c1: 7, r2: 11, c2: 7 }, { fill: 'FFFF00' }, { cols: [7, 7] }); // column H
    expect(m.sheets()[0].colStyles[7]).toMatchObject({ bg: '#FFFF00' });
    expect(m.getRows(0, 3, 4)[0].cells[7]?.s?.bg).toBe('#FFFF00');
    const ws = (await reload(await m.serialize())).getWorksheet('Sales')!;
    expect((ws.getColumn(8).fill as ExcelJS.FillPattern)?.fgColor?.argb).toBe('FFFFFF00');
    expect((ws.getCell('H500').fill as ExcelJS.FillPattern)?.fgColor?.argb).toBe('FFFFFF00'); // new cells inherit it
    expect(ws.getColumn(1).fill).toBeUndefined();
    u.undo();
    expect(m.sheets()[0].colStyles[7]).toBeUndefined();
    expect(m.getRows(0, 3, 4)[0].cells[7]?.s?.bg).toBeUndefined();
  });

  it('fills whole rows', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    m.setStyle(0, { r1: 7, c1: 0, r2: 7, c2: 5 }, { fill: 'C6EFCE' }, { rows: [7, 7] });
    expect(m.sheets()[0].rowStyles[7]).toMatchObject({ bg: '#C6EFCE' });
    expect(m.sheets()[0].rowStyles[6]?.bg).toBeUndefined(); // row 7 keeps only its bold style
  });

  it('resizes rows and columns, saves them, and undoes', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const r = m.resize(0, 'row', [2, 3], 40);
    const c = m.resize(0, 'col', [1], 120);
    expect(m.sheets()[0].rowHeights[2]).toBe(40);
    expect(m.sheets()[0].rowHeights[3]).toBe(40);
    expect(m.sheets()[0].colWidths[1]).toBe(120);
    const ws = (await reload(await m.serialize())).getWorksheet('Sales')!;
    expect(ws.getRow(3).height).toBe(30);
    expect(ws.getColumn(2).width).toBeCloseTo(115 / 7);
    r.undo();
    c.undo();
    expect(m.sheets()[0].rowHeights[2]).toBeUndefined();
    expect(m.sheets()[0].colWidths[1]).toBe(10 * 7 + 5);
    m.resize(0, 'row', [11], null); // back to default
    expect(m.sheets()[0].rowHeights[11]).toBeUndefined();
  });
});

describe('conditional formatting', () => {
  it('draws Gantt bars from expression rules, honouring priority', async () => {
    const m = await XlsxModel.load(fixture('timeline.xlsx'), false);
    const info = m.sheets()[0];
    expect(info).toMatchObject({ frozenRows: 6, frozenCols: 7, zoom: 0.7, gridlines: false });
    const rows = m.getRows(0, 0, 17);
    const I = 8; // column I = day 0 (Mon 2 Nov 2026)
    const bar = (r: number, day: number) => rows[r].cells[I + day]?.s?.bg;
    // "Requirements Workshop" (row 8): days 1..4
    expect(bar(7, 0)).not.toBe('#4472C4');
    expect([1, 2, 3, 4].map((d) => bar(7, d))).toEqual(Array(4).fill('#4472C4'));
    expect(bar(7, 5)).not.toBe('#4472C4');
    // "User Acceptance Test" (row 16, PIC = Client): orange rule has higher priority than blue
    expect(bar(15, 45)).toBe('#ED7D31');
    // Bars on empty cells still render, with dark text
    expect(rows[7].cells[I + 2]).toMatchObject({ v: '', s: { bg: '#4472C4', color: '#000000' } });
  });

  it('evaluates containsText rules via their formula when ExcelJS omits the text attribute', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('C4').value = 'Completed - 7';
    ws.getCell('C5').value = 'WIP - 12';
    ws.getCell('C6').value = 'Not Started - 16';
    ws.getCell('C7').value = 'Other';
    ws.addConditionalFormatting({
      ref: 'C4:C10',
      rules: [
        {
          type: 'containsText',
          operator: 'containsText',
          priority: 1,
          text: 'Completed',
          style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } }, font: { color: { argb: 'FF006100' } } },
        },
        {
          type: 'containsText',
          operator: 'containsText',
          priority: 2,
          text: 'WIP',
          style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFEB9C' } }, font: { color: { argb: 'FF9C5700' } } },
        },
        {
          type: 'containsText',
          operator: 'containsText',
          priority: 3,
          text: 'Not Started',
          style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } }, font: { color: { argb: 'FF9C0006' } } },
        },
      ],
    });
    const m = await XlsxModel.load(new Uint8Array(await wb.xlsx.writeBuffer()), false);
    const rows = m.getRows(0, 3, 7);
    expect(rows[0].cells[2]?.s).toMatchObject({ bg: '#C6EFCE', color: '#006100' });
    expect(rows[1].cells[2]?.s).toMatchObject({ bg: '#FFEB9C', color: '#9C5700' });
    expect(rows[2].cells[2]?.s).toMatchObject({ bg: '#FFC7CE', color: '#9C0006' });
    expect(rows[3].cells[2]?.s?.bg).toBeUndefined();
  });
});

describe('xlsm macros', () => {
  it('preserves vbaProject.bin and codeNames across edits and renames', async () => {
    const src = fixture('macros.xlsm');
    const original = await (await JSZip.loadAsync(src)).file('xl/vbaProject.bin')!.async('uint8array');
    const m = await XlsxModel.load(src, true);
    m.setCells(0, [{ r: 1, c: 1, input: '999' }]);
    m.renameSheet(0, 'Renamed');
    const out = await JSZip.loadAsync(await m.serialize());
    expect(await out.file('xl/vbaProject.bin')!.async('uint8array')).toEqual(original);
    expect(await out.file('[Content_Types].xml')!.async('string')).toContain('macroEnabled.main+xml');
    expect(await out.file('xl/_rels/workbook.xml.rels')!.async('string')).toContain('vbaProject.bin');
    expect(await out.file('xl/workbook.xml')!.async('string')).toMatch(/codeName="ThisWorkbook"/);
    expect(await out.file('xl/worksheets/sheet1.xml')!.async('string')).toMatch(/<sheetPr[^>]*codeName="Sheet1"/);
    const wb = await reload(await m.serialize());
    expect(wb.getWorksheet('Renamed')!.getCell('B2').value).toBe(999);
  });
});

describe('form controls', () => {
  /** Per sheet name: sheet XML, its rels, and its legacy VML drawing. */
  const parts = async (buf: Uint8Array) => {
    const zip = await JSZip.loadAsync(buf);
    const wbXml = await zip.file('xl/workbook.xml')!.async('string');
    const wbRels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
    const out = new Map<string, { xml: string; rels: string; vml: string }>();
    for (const [, name, rid] of wbXml.matchAll(/<sheet\b[^>]*name="([^"]*)"[^>]*r:id="([^"]*)"/g)) {
      const target = new RegExp(`Id="${rid}"[^>]*Target="([^"]*)"`).exec(wbRels)![1];
      const path = `xl/${target.replace(/^\/?xl\//, '')}`;
      const xml = await zip.file(path)!.async('string');
      const rels = (await zip.file(path.replace(/([^/]+)$/, '_rels/$1.rels'))?.async('string')) ?? '';
      const vmlRid = /<legacyDrawing r:id="([^"]*)"/.exec(xml)?.[1];
      const vmlTarget = vmlRid && new RegExp(`Id="${vmlRid}"[^>]*Target="\\.\\./([^"]*)"`).exec(rels)?.[1];
      const vml = (vmlTarget && (await zip.file(`xl/${vmlTarget}`)?.async('string'))) || '';
      out.set(name, { xml, rels, vml });
    }
    return { zip, sheets: out };
  };
  const shapeIds = (vml: string) => [...vml.matchAll(/<v:shape\s[^>]*\bid="_x0000_s(\d+)"/g)].map((m) => m[1]);

  it('does not warn about notes alone', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').note = 'a note';
    const m = await XlsxModel.load(new Uint8Array(await wb.xlsx.writeBuffer()), false);
    expect(m.warnings).toEqual([]);
  });

  it('does not warn about form controls it keeps', async () => {
    const m = await XlsxModel.load(fixture('controls.xlsx'), false);
    expect(m.warnings).toEqual([]);
  });

  it('keeps controls and notes across edits and renames', async () => {
    const m = await XlsxModel.load(fixture('controls.xlsx'), false);
    m.setCells(0, [{ r: 1, c: 1, input: 'TRUE' }]);
    m.renameSheet(0, 'Checklist');
    const out = await m.serialize();
    const { zip, sheets } = await parts(out);
    const s = sheets.get('Checklist')!;

    const ctrlRids = [...s.xml.matchAll(/<control\b[^>]*r:id="([^"]*)"/g)].map((x) => x[1]);
    expect(ctrlRids).toHaveLength(2);
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    for (const rid of ctrlRids) {
      const target = new RegExp(`Id="${rid}"[^>]*ctrlProp"[^>]*Target="\\.\\./([^"]*)"|Id="${rid}"[^>]*Target="\\.\\./([^"]*)"`).exec(s.rels)!;
      const part = `xl/${target[1] ?? target[2]}`;
      expect(zip.file(part)).not.toBeNull();
      expect(ct).toContain(`PartName="/${part}" ContentType="application/vnd.ms-excel.controlproperties+xml"`);
    }
    expect(await zip.file(/ctrlProps\//)[0].async('string')).toContain('fmlaLink="$B$2"');

    // Every control's shape is in the sheet's VML, next to the note, with unique ids.
    const ids = shapeIds(s.vml);
    expect(new Set(ids).size).toBe(ids.length);
    for (const [, id] of s.xml.matchAll(/<control\b[^>]*shapeId="(\d+)"/g)) expect(ids).toContain(id);
    expect(s.vml).toContain('ObjectType="Note"');
    expect(s.vml).toContain('ObjectType="Checkbox"');
    expect(s.vml).toContain('id="_x0000_t201"');

    // Schema order: legacyDrawing, then controls, before anything that must follow.
    expect(s.xml.indexOf('<legacyDrawing')).toBeLessThan(s.xml.indexOf('<controls>'));
    expect(s.xml).toMatch(/<worksheet\b[^>]*xmlns:xdr=/);
    expect(s.xml).toMatch(/<worksheet\b[^>]*xmlns:x14=/);
    expect(sheets.get('Notes')!.xml).not.toContain('<controls');

    const wb = await reload(out);
    expect(wb.getWorksheet('Checklist')!.getCell('B2').value).toBe(true);
    expect(wb.getWorksheet('Checklist')!.getCell('A1').note).toBeTruthy();
    expect(wb.getWorksheet('Notes')!.getCell('A1').note).toBeTruthy();
  });

  it('adds its own VML when the sheet has no notes left', async () => {
    // The fixture without the note on Form!A1: controls alone in the VML.
    const zip = await JSZip.loadAsync(fixture('controls.xlsx'));
    const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels';
    zip.file(relsPath, (await zip.file(relsPath)!.async('string')).replace(/<Relationship\b[^>]*relationships\/comments"[^>]*\/>/, ''));
    zip.remove('xl/comments1.xml');
    const m = await XlsxModel.load(await zip.generateAsync({ type: 'uint8array' }), false);
    const { sheets } = await parts(await m.serialize());
    const s = sheets.get('Form')!;
    expect(s.vml).not.toContain('ObjectType="Note"');
    expect(shapeIds(s.vml)).toEqual(['1026', '1027']);
    expect(s.xml.match(/<legacyDrawing\b/g)).toHaveLength(1);
  });

  it('is stable across repeated saves', async () => {
    const once = await (await XlsxModel.load(fixture('controls.xlsx'), false)).serialize();
    const twice = await (await XlsxModel.load(once, false)).serialize();
    const a = (await parts(once)).sheets.get('Form')!;
    const b = (await parts(twice)).sheets.get('Form')!;
    expect(b.xml.match(/<control\b/g)).toHaveLength(2);
    expect(b.rels.match(/ctrlProp"/g)).toHaveLength(2);
    expect(shapeIds(b.vml)).toEqual(shapeIds(a.vml));
    expect((await JSZip.loadAsync(twice)).file(/ctrlProps\//)).toHaveLength(2);
  });

  it('drops the controls of a deleted sheet', async () => {
    const m = await XlsxModel.load(fixture('controls.xlsx'), false);
    m.deleteSheet(0);
    const zip = await JSZip.loadAsync(await m.serialize());
    expect(zip.file(/ctrlProps\//)).toHaveLength(0);
  });

  it('keeps controls and macros together', async () => {
    const zip = await JSZip.loadAsync(fixture('controls.xlsx'));
    zip.file('xl/vbaProject.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3]));
    const m = await XlsxModel.load(await zip.generateAsync({ type: 'uint8array' }), true);
    const out = await JSZip.loadAsync(await m.serialize());
    expect(out.file('xl/vbaProject.bin')).not.toBeNull();
    expect(out.file(/ctrlProps\//)).toHaveLength(2);
    expect(await out.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<controls>');
  });

  it('warns about ActiveX controls', async () => {
    const zip = await JSZip.loadAsync(fixture('controls.xlsx'));
    zip.file('xl/activeX/activeX1.xml', '<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX"/>');
    const m = await XlsxModel.load(await zip.generateAsync({ type: 'uint8array' }), false);
    expect(m.warnings.join(' ')).toContain('ActiveX controls');
    expect(m.warnings.join(' ')).not.toContain('form controls');
  });
});

describe('formatting survives undo and repeated saves', () => {
  const cellStyles = (m: XlsxModel) => m.getRows(0, 0, 6).map((r) => r.cells.slice(0, 4).map((c) => c?.s ?? null));

  for (const [file, xlsm] of [['styled.xlsx', false], ['macros.xlsm', true]] as const) {
    it(`fill → save → undo → save keeps cells plain (${file})`, async () => {
      const m = await XlsxModel.load(fixture(file), xlsm);
      const before = cellStyles(m);
      const fill = m.setStyle(0, { r1: 1, c1: 0, r2: 1, c2: 0 }, { fill: 'FF0000' });
      await m.serialize();
      fill.undo();
      const after = await XlsxModel.load(await m.serialize(), xlsm);
      expect(cellStyles(after)).toEqual(before);
    });
  }

  it('undoing edits made before a structural undo still restores the sheet', async () => {
    const m = await XlsxModel.load(fixture('macros.xlsm'), true);
    const before = cellStyles(m);
    const valueBefore = m.getText(0, 2, 1);
    const fill = m.setStyle(0, { r1: 0, c1: 0, r2: 0, c2: 0 }, { fill: 'FF0000' });
    const edit = m.setCells(0, [{ r: 2, c: 1, input: '999' }]);
    const del = m.deleteCols(0, 0, 1);
    del.undo();
    edit.undo();
    fill.undo();
    expect(m.getText(0, 2, 1)).toBe(valueBefore);
    expect(cellStyles(m)).toEqual(before);
    const saved = await XlsxModel.load(await m.serialize(), true);
    expect(cellStyles(saved)).toEqual(before);
  });
});

describe('theme colours, borders and pattern fills', () => {
  it("uses the file's own theme and Excel's tint maths", async () => {
    const m = await XlsxModel.load(fixture('timeline.xlsx'), false);
    const [row6] = m.getRows(0, 5, 6);
    // theme 3 ("dark 2") is navy in this file's theme, not Office 2013's slate grey.
    expect(row6.cells[2]?.s?.bg).toBe('#1F497D');
  });

  it('reads borders and patterned fills', async () => {
    const m = await XlsxModel.load(fixture('timeline.xlsx'), false);
    const [row7] = m.getRows(0, 6, 7);
    const timeline = row7.cells.slice(8, 22);
    // White with tint -0.15 is #D9D9D9.
    expect(timeline[0]?.s?.bd).toEqual(['2px solid #D9D9D9', '1px solid #D9D9D9', '2px solid #D9D9D9', '1px solid #D9D9D9']);
    const weekend = timeline.find((c) => c?.s?.pat);
    expect(weekend?.s).toMatchObject({ pat: 'darkTrellis', pfg: '#000000', bg: '#FFFFFF' });
    expect(timeline.filter((c) => c?.s?.pat)).toHaveLength(4); // two weekends in 14 days
  });
});

describe('formulas without a saved result', () => {
  it('are calculated for display, including chains, and fall back to the formula text', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    m.setCells(2, [
      { r: 0, c: 0, input: '2' },
      { r: 1, c: 0, input: '3' },
      { r: 2, c: 0, input: '=SUM(A1:A2)' },
      { r: 3, c: 0, input: '=A3*10' },
      { r: 4, c: 0, input: '=VLOOKUP(1,A1:A2,1)' },
      { r: 5, c: 0, input: '=A6+1' },
    ]);
    const col = m.getRows(2, 0, 6).map((r) => r.cells[0]);
    expect(col[2]).toMatchObject({ v: '5', n: 5, e: '=SUM(A1:A2)' });
    expect(col[2]?.pending).toBeUndefined();
    expect(col[3]).toMatchObject({ v: '50', n: 50 });
    expect(col[4]).toMatchObject({ v: '=VLOOKUP(1,A1:A2,1)', pending: true }); // unsupported function
    expect(col[5]).toMatchObject({ pending: true }); // circular
    expect(m.getText(2, 2, 0)).toBe('5');
  });
});

describe('copy and paste with formatting', () => {
  it('pastes values and full styles, tiled over a larger target, and undoes', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const copied = m.copyCells(0, 0, 0, 1, 2)!; // A1:C2: blue header row + data row
    expect(copied).toMatchObject({ rows: 2, cols: 3 });
    const before = m.getRows(0, 13, 17).map((r) => r.cells.slice(0, 3));
    const targets = [];
    for (let r = 13; r <= 16; r++) for (let c = 0; c <= 2; c++) targets.push({ r, c, input: '' });
    const u = m.setCells(0, targets, { copied, origin: { r: 13, c: 0 } });
    const rows = m.getRows(0, 13, 17);
    expect(rows[0].cells[0]).toMatchObject({ v: 'Region', s: { bg: '#4472C4', b: true, color: '#FFFFFF' } });
    expect(rows[1].cells[2]).toMatchObject({ v: '$9.50', n: 9.5 }); // value and currency format
    expect(rows[2].cells[1]).toMatchObject({ v: 'Units', s: { bg: '#4472C4' } }); // tiled
    u.undo();
    expect(before).toEqual([]); // rows didn't exist
    const after = m.getRows(0, 13, 17).flatMap((r) => r.cells.slice(0, 3));
    expect(after.every((c) => !c || (!c.v && !c.s))).toBe(true); // back to empty and unformatted
    // Survives a save.
    u.redo();
    const saved = await XlsxModel.load(await m.serialize(), false);
    expect(saved.getRows(0, 13, 14)[0].cells[0]).toMatchObject({ v: 'Region', s: { bg: '#4472C4' } });
  });

  it('pastes a formula as its result', async () => {
    const m = await XlsxModel.load(fixture('styled.xlsx'), false);
    const copied = m.copyCells(0, 1, 3, 1, 3)!; // D2 = B2*C2
    m.setCells(0, [{ r: 20, c: 3, input: '' }], { copied, origin: { r: 20, c: 3 } });
    expect(m.getRows(0, 20, 21)[0].cells[3]).toMatchObject({ v: '$1,140.00', n: 1140 });
    expect(m.getRows(0, 20, 21)[0].cells[3]?.f).toBeUndefined();
  });
});
