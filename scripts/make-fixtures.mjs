// Generates test/fixtures/*. Run: node scripts/make-fixtures.mjs
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';

const dir = process.env.FIXTURES_DIR ? new URL('file://' + process.env.FIXTURES_DIR.replace(/\/?$/, '/')) : new URL('../test/fixtures/', import.meta.url);
mkdirSync(dir, { recursive: true });

async function styled() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sales', { views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
  ws.columns = [
    { header: 'Region', key: 'region', width: 18 },
    { header: 'Units', key: 'units', width: 10 },
    { header: 'Price', key: 'price', width: 12, style: { numFmt: '"$"#,##0.00' } },
    { header: 'Revenue', key: 'rev', width: 14, style: { numFmt: '"$"#,##0.00' } },
    { header: 'Date', key: 'date', width: 14, style: { numFmt: 'dd mmm yyyy' } },
    { header: 'Share', key: 'share', width: 10, style: { numFmt: '0.0%' } },
  ];
  const data = [
    ['North', 120, 9.5, new Date(Date.UTC(2026, 0, 15))],
    ['South', 80, 12.25, new Date(Date.UTC(2026, 1, 1))],
    ['East', 200, 7.75, new Date(Date.UTC(2026, 2, 10))],
    ['West', 45, 20, new Date(Date.UTC(2026, 3, 22))],
  ];
  data.forEach(([region, units, price, date], i) => {
    const r = i + 2;
    ws.addRow({ region, units, price, date });
    ws.getCell(`D${r}`).value = { formula: `B${r}*C${r}`, result: units * price };
    ws.getCell(`F${r}`).value = { formula: `D${r}/D$7`, result: (units * price) / data.reduce((a, d) => a + d[1] * d[2], 0) };
  });
  ws.getCell('A7').value = 'Total';
  ws.getCell('B7').value = { formula: 'SUM(B2:B5)', result: data.reduce((a, d) => a + d[1], 0) };
  ws.getCell('D7').value = { formula: 'SUM(D2:D5)', result: data.reduce((a, d) => a + d[1] * d[2], 0) };
  const header = ws.getRow(1);
  header.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  header.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
  header.alignment = { horizontal: 'center' };
  ws.getRow(7).font = { bold: true };
  ws.getCell('A9').value = 'Merged note spanning three columns';
  ws.mergeCells('A9:C9');
  ws.getCell('A9').alignment = { horizontal: 'center' };
  ws.getCell('A9').fill = { type: 'pattern', pattern: 'solid', fgColor: { theme: 7, tint: 0.6 } };
  ws.getCell('A10').value = { richText: [{ text: 'Rich ', font: { bold: true } }, { text: 'text' }] };
  ws.getCell('A11').value = { text: 'Link', hyperlink: 'https://example.com' };
  ws.getCell('B11').value = true;
  ws.getCell('C11').value = { error: '#DIV/0!' };
  ws.getRow(12).height = 30;

  const ws2 = wb.addWorksheet('Notes');
  ws2.getCell('A1').value = 'Second sheet';
  ws2.getCell('B2').value = 3.14159;

  // A large-ish sheet for scroll testing.
  const ws3 = wb.addWorksheet('Big');
  for (let r = 1; r <= 5000; r++) ws3.addRow([r, `Item ${r}`, Math.round(Math.sin(r) * 10000) / 100, r % 3 === 0]);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Gantt-style project timeline (synthetic data) mirroring real-world planning sheets:
// big frozen header block, 70% zoom, no gridlines, bars drawn by conditional formatting.
async function timeline() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Timeline', {
    views: [{ state: 'frozen', xSplit: 7, ySplit: 6, zoomScale: 70, zoomScaleNormal: 70, showGridLines: false }],
  });
  const DAYS = 90;
  const FIRST_DAY_COL = 9; // column I
  const start = new Date(Date.UTC(2026, 10, 2)); // Mon 2 Nov 2026
  const day = (n) => new Date(start.getTime() + n * 86400000);
  ws.columns = [
    { width: 4 }, { width: 5 }, { width: 50 }, { width: 16 }, { width: 9 }, { width: 9 }, { width: 7 }, { width: 3 },
    ...Array.from({ length: DAYS }, () => ({ width: 3.5 })),
  ];
  const white = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
  const lastCol = FIRST_DAY_COL + DAYS - 1;

  ws.getCell('C1').value = 'Project: Warehouse App Rollout';
  ws.getCell('C1').font = { size: 26, bold: true, color: { argb: 'FF595959' } };
  ws.getRow(1).height = 45;
  ws.getCell('C3').value = 'Project Start:';
  ws.getCell('D3').value = start;
  ws.getCell('D3').numFmt = 'ddd, m/d/yyyy';
  ws.getCell('C4').value = 'Display After #Week:';
  ws.getCell('D4').value = 1;
  // Helper notes, white on white in Excel.
  for (const [ref, text] of [['A3', 'Enter start date in cell D3.'], ['A6', 'Timeline begins in cell I7.']]) {
    ws.getCell(ref).value = text;
    ws.getCell(ref).font = { color: { argb: 'FFFFFFFF' }, size: 8 };
  }
  // Week labels (row 3), week numbers (row 4), dates (row 5), weekday letters (row 6).
  const headFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } };
  for (let i = 0; i < DAYS; i++) {
    const col = FIRST_DAY_COL + i;
    const d = day(i);
    if (i % 7 === 0) {
      ws.getCell(3, col).value = d;
      ws.getCell(3, col).numFmt = 'mmm d, yyyy';
      ws.getCell(4, col).value = 45 + i / 7;
      ws.mergeCells(3, col, 3, Math.min(col + 6, lastCol));
      ws.mergeCells(4, col, 4, Math.min(col + 6, lastCol));
    }
    for (const r of [3, 4]) ws.getCell(r, col).fill = headFill;
    const c5 = ws.getCell(5, col);
    c5.value = i === 0 ? { formula: 'D3', result: d } : { formula: `${colName(col - 1)}5+1`, result: d };
    c5.numFmt = 'd';
    c5.alignment = { horizontal: 'center' };
    const c6 = ws.getCell(6, col);
    c6.value = 'SMTWTFS'[d.getUTCDay()];
    c6.alignment = { horizontal: 'center' };
  }
  const header = ['', 'S/N', 'TASK', 'PIC', 'START', 'END', 'DAYS'];
  header.forEach((h, i) => (ws.getCell(6, i + 1).value = h || null));
  for (let c = 2; c <= lastCol; c++) {
    const cell = ws.getCell(6, c);
    // Theme colour "dark 2": navy in this file's theme, slate-grey in Office's newer default.
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { theme: 3 } };
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  }
  ws.getRow(6).height = 30;

  const tasks = [
    [1, 'Project Kickoff', 'Team', 0, 0],
    [null, 'Requirements Workshop', 'Alex Tan', 1, 4],
    [2, 'Development', null, null, null],
    [null, 'Inventory Module', 'Priya Nair', 7, 18],
    [null, 'Barcode Scanning', 'Priya Nair', 14, 25],
    [null, 'Reporting Dashboard', 'Marco Lim', 21, 34],
    [null, 'User Roles & Permissions', 'Marco Lim', 11, 16],
    [3, 'Testing', null, null, null],
    [null, 'System Integration Test', 'QA Team', 35, 44],
    [null, 'User Acceptance Test', 'Client', 45, 55],
    [4, 'Go-Live', 'Team', 60, 62],
  ];
  tasks.forEach(([sn, name, pic, s, e], i) => {
    const r = 7 + i;
    const row = ws.getRow(r);
    row.height = 24;
    ws.getCell(r, 2).value = sn;
    ws.getCell(r, 3).value = name;
    ws.getCell(r, 4).value = pic;
    if (s !== null) {
      ws.getCell(r, 5).value = day(s);
      ws.getCell(r, 6).value = day(e);
      ws.getCell(r, 7).value = { formula: `NETWORKDAYS(E${r},F${r})`, result: e - s + 1 };
      for (const c of [5, 6]) ws.getCell(r, c).numFmt = 'd-mmm';
    } else {
      for (let c = 3; c <= 7; c++) ws.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE4D6' } };
    }
    for (const c of [2, 6]) if (s !== null || c === 2) ws.getCell(r, c).fill = white; // white columns, like the real sheet
    for (const c of [2, 4, 5, 6, 7]) ws.getCell(r, c).alignment = { horizontal: 'center' };
  });
  const lastTask = 6 + tasks.length;
  // Weekends: hatched pattern fill (automatic black over white) down the timeline.
  // Every timeline cell gets light grey borders, as the real sheet does with gridlines off.
  const grey = { theme: 0, tint: -0.1498764000366222 };
  for (let i = 0; i < DAYS; i++) {
    const weekend = [0, 6].includes(day(i).getUTCDay());
    for (let r = 7; r <= lastTask; r++) {
      const cell = ws.getCell(r, FIRST_DAY_COL + i);
      if (weekend) cell.fill = { type: 'pattern', pattern: 'darkTrellis', bgColor: { theme: 0 } };
      cell.border = { left: { style: 'thin', color: grey }, right: { style: 'thin', color: grey }, top: { style: 'medium', color: grey }, bottom: { style: 'medium', color: grey } };
    }
  }
  const area = `I7:${colName(lastCol)}${lastTask}`;
  ws.addConditionalFormatting({
    ref: area,
    rules: [
      { type: 'expression', priority: 1, formulae: ['AND(TODAY()>=I$5,TODAY()<I$5+1)'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } },
      { type: 'expression', priority: 2, formulae: ['AND($E7<=I$5,$F7>=I$5,$D7="Client")'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFED7D31' } } } },
      { type: 'expression', priority: 3, formulae: ['AND($E7<=I$5,$F7>=I$5)'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF4472C4' } } } },
    ],
  });
  ws.addConditionalFormatting({
    ref: `I5:${colName(lastCol)}6`,
    rules: [{ type: 'expression', priority: 4, formulae: ['I$5=TODAY()'], style: { font: { bold: true, color: { argb: 'FFC00000' } } } }],
  });
  ws.autoFilter = `D6:G${lastTask}`;

  const ws2 = wb.addWorksheet('Holidays');
  ws2.addRow(['Date', 'Holiday']);
  ws2.addRow([new Date(Date.UTC(2026, 11, 25)), 'Christmas Day']);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

function colName(c) {
  let s = '';
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

writeFileSync(new URL('timeline.xlsx', dir), await timeline());

const styledBuf = await styled();
writeFileSync(new URL('styled.xlsx', dir), styledBuf);

// Fake macro workbook: real structure, dummy VBA bytes (enough to test round-tripping).
{
  const zip = await JSZip.loadAsync(styledBuf);
  zip.file('xl/vbaProject.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3, 4, 5, 6, 7, 8]));
  let ct = await zip.file('[Content_Types].xml').async('string');
  ct = ct
    .replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    .replace(/<Types\b[^>]*>/, (m) => `${m}<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>`);
  zip.file('[Content_Types].xml', ct);
  let rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  rels = rels.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>');
  zip.file('xl/_rels/workbook.xml.rels', rels);
  let wbXml = await zip.file('xl/workbook.xml').async('string');
  wbXml = wbXml.replace(/<workbookPr\b/, '<workbookPr codeName="ThisWorkbook"');
  zip.file('xl/workbook.xml', wbXml);
  let s1 = await zip.file('xl/worksheets/sheet1.xml').async('string');
  s1 = s1.replace(/<sheetPr\b/, '<sheetPr codeName="Sheet1"');
  if (!s1.includes('codeName')) s1 = s1.replace(/<worksheet\b[^>]*>/, (m) => `${m}<sheetPr codeName="Sheet1"/>`);
  zip.file('xl/worksheets/sheet1.xml', s1);
  writeFileSync(new URL('macros.xlsm', dir), await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

// Form controls, laid out the way Excel writes them: a checkbox linked to B2
// and a button on "Form", sharing the VML drawing with a note on A1. "Notes"
// has only a note. ExcelJS can't write controls, so they're patched in.
{
  const wb = new ExcelJS.Workbook();
  const form = wb.addWorksheet('Form');
  form.getCell('A1').value = 'Task';
  form.getCell('A1').note = 'Tick the box when done';
  form.getCell('A2').value = 'Done?';
  form.getCell('B2').value = false;
  const notes = wb.addWorksheet('Notes');
  notes.getCell('A1').value = 'Hello';
  notes.getCell('A1').note = 'Just a note';
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());

  const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  zip.file('xl/ctrlProps/ctrlProp1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<formControlPr xmlns="${X14}" objectType="CheckBox" fmlaLink="$B$2" lockText="1" noThreeD="1"/>`);
  zip.file('xl/ctrlProps/ctrlProp2.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<formControlPr xmlns="${X14}" objectType="Button" lockText="1"/>`);
  let ct = await zip.file('[Content_Types].xml').async('string');
  for (const n of [1, 2]) ct = ct.replace('</Types>', `<Override PartName="/xl/ctrlProps/ctrlProp${n}.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/></Types>`);
  zip.file('[Content_Types].xml', ct);

  const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels';
  let rels = await zip.file(relsPath).async('string');
  rels = rels.replace(
    '</Relationships>',
    [1, 2].map((n) => `<Relationship Id="rId${90 + n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp${n}.xml"/>`).join('') + '</Relationships>',
  );
  zip.file(relsPath, rels);

  const vmlRid = /<legacyDrawing r:id="([^"]*)"/.exec(await zip.file('xl/worksheets/sheet1.xml').async('string'))[1];
  const vmlName = new RegExp(`Id="${vmlRid}"[^>]*Target="../drawings/([^"]*)"`).exec(rels)[1];
  const vml = await zip.file(`xl/drawings/${vmlName}`).async('string');
  const shape = (id, type, anchor, extra) =>
    `<v:shape id="_x0000_s${id}" type="#_x0000_t201" style="position:absolute;margin-left:120pt;margin-top:15pt;width:60pt;height:15pt;z-index:${id - 1024}" filled="f" stroked="f" o:insetmode="auto">` +
    `<v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left"><font face="Calibri" size="220" color="#000000">${type === 'Checkbox' ? 'Done' : 'Run'}</font></div></v:textbox>` +
    `<x:ClientData ObjectType="${type}"><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine><x:TextVAlign>Center</x:TextVAlign>${extra}</x:ClientData></v:shape>`;
  const t201 = '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>';
  zip.file(
    `xl/drawings/${vmlName}`,
    vml.replace(
      '</xml>',
      t201 + shape(1026, 'Checkbox', '1, 0, 1, 0, 2, 0, 2, 0', '<x:FmlaLink>$B$2</x:FmlaLink><x:NoThreeD/>') + shape(1027, 'Button', '1, 0, 3, 0, 2, 0, 4, 0', '<x:FmlaMacro>[0]!Run</x:FmlaMacro>') + '</xml>',
    ),
  );

  const control = (id, rid, name, r1, r2) =>
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14">` +
    `<control shapeId="${id}" r:id="${rid}" name="${name}"><controlPr defaultSize="0" autoFill="0" autoLine="0" autoPict="0"><anchor moveWithCells="1">` +
    `<from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></from>` +
    `<to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></to>` +
    `</anchor></controlPr></control></mc:Choice></mc:AlternateContent>`;
  let s1 = await zip.file('xl/worksheets/sheet1.xml').async('string');
  s1 = s1.replace(/<worksheet\b[^>]*/, (m) => `${m} xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:x14="${X14}"`);
  s1 = s1.replace(
    '</worksheet>',
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls>` +
      control(1026, 'rId91', 'Check Box 1', 0, 1) + control(1027, 'rId92', 'Button 2', 2, 3) +
      `</controls></mc:Choice></mc:AlternateContent></worksheet>`,
  );
  zip.file('xl/worksheets/sheet1.xml', s1);
  writeFileSync(new URL('controls.xlsx', dir), await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

writeFileSync(
  new URL('people.csv', dir),
  'name,age,city,notes\r\nAlice,30,London,"Likes ""quotes"", commas"\r\nBob,25,Paris,\r\nCarol,41,"New York","multi\r\nline"\r\n',
);
writeFileSync(new URL('data.tsv', dir), 'id\tvalue\n1\t3.5\n2\t-7\n');
{
  let big = 'id,name,score,flag\n';
  for (let i = 1; i <= 100000; i++) big += `${i},row ${i},${(i * 37) % 1000},${i % 2 === 0}\n`;
  writeFileSync(new URL('big.csv', dir), big);
}
console.log('fixtures written');
