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
