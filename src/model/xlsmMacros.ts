import JSZip from 'jszip';

/**
 * ExcelJS drops the VBA project when it writes a workbook. We keep the raw
 * macro parts from the original file and splice them back into ExcelJS'
 * output, along with the content-type, relationship and codeName entries
 * that Excel needs to link them up.
 */
export interface MacroParts {
  /** Raw files to copy back verbatim: xl/vbaProject.bin, signatures, their rels. */
  files: Map<string, Uint8Array>;
  /** <Override> entries for those parts from the original [Content_Types].xml. */
  overrides: string[];
  workbookCodeName?: string;
  /** Sheet name → VBA codeName, from the original file. */
  sheetCodeNames: Map<string, string>;
}

const VBA_REL_TYPE = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const MACRO_MAIN_CT = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLSX_MAIN_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const VBA_CT = 'application/vnd.ms-office.vbaProject';

const isMacroPart = (p: string) => /^xl\/vbaProject[^/]*\.bin$/i.test(p) || /^xl\/_rels\/vbaProject[^/]*\.bin\.rels$/i.test(p);

export async function readMacroParts(zip: JSZip): Promise<MacroParts | undefined> {
  if (!zip.file('xl/vbaProject.bin')) return undefined;

  const files = new Map<string, Uint8Array>();
  for (const path of Object.keys(zip.files)) {
    if (isMacroPart(path)) files.set(path, await zip.file(path)!.async('uint8array'));
  }

  const ct = (await zip.file('[Content_Types].xml')?.async('string')) ?? '';
  const overrides = [...ct.matchAll(/<Override\b[^>]*PartName="\/xl\/vbaProject[^"]*"[^>]*\/>/g)].map((m) => m[0]);

  const workbookXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const workbookCodeName = /<workbookPr\b[^>]*\bcodeName="([^"]*)"/.exec(workbookXml)?.[1];

  const sheetCodeNames = new Map<string, string>();
  for (const [name, path] of await sheetPaths(zip)) {
    const xml = await zip.file(path)?.async('string');
    const code = xml && /<sheetPr\b[^>]*\bcodeName="([^"]*)"/.exec(xml)?.[1];
    if (code) sheetCodeNames.set(name, code);
  }
  return { files, overrides, workbookCodeName, sheetCodeNames };
}

/** `sheetCodeNames` maps the *current* sheet names to their VBA codeNames. */
export async function injectMacros(
  data: Uint8Array,
  parts: MacroParts,
  sheetCodeNames: Map<string, string>,
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);

  for (const [path, bytes] of parts.files) zip.file(path, bytes);

  // [Content_Types].xml: macro-enabled main part, .bin default, signature overrides.
  let ct = (await zip.file('[Content_Types].xml')!.async('string')).replace(XLSX_MAIN_CT, MACRO_MAIN_CT);
  if (!/<Default\b[^>]*Extension="bin"/i.test(ct)) {
    ct = ct.replace(/<Types\b[^>]*>/, (m) => `${m}<Default Extension="bin" ContentType="${VBA_CT}"/>`);
  }
  for (const o of parts.overrides) {
    const part = /PartName="([^"]*)"/.exec(o)![1];
    if (!ct.includes(`PartName="${part}"`)) ct = ct.replace('</Types>', `${o}</Types>`);
  }
  zip.file('[Content_Types].xml', ct);

  // Workbook relationship to the VBA project.
  const relsPath = 'xl/_rels/workbook.xml.rels';
  let rels = await zip.file(relsPath)!.async('string');
  if (!rels.includes(VBA_REL_TYPE)) {
    rels = rels.replace(
      '</Relationships>',
      `<Relationship Id="rIdVbaProject1" Type="${VBA_REL_TYPE}" Target="vbaProject.bin"/></Relationships>`,
    );
    zip.file(relsPath, rels);
  }

  // codeName attributes tie VBA modules to the workbook and its sheets.
  if (parts.workbookCodeName) {
    let wbXml = await zip.file('xl/workbook.xml')!.async('string');
    wbXml = setCodeName(wbXml, 'workbookPr', parts.workbookCodeName, /<workbook\b[^>]*>/);
    zip.file('xl/workbook.xml', wbXml);
  }
  for (const [name, path] of await sheetPaths(zip)) {
    const code = sheetCodeNames.get(name);
    if (!code) continue;
    const xml = await zip.file(path)!.async('string');
    zip.file(path, setCodeName(xml, 'sheetPr', code, /<worksheet\b[^>]*>/));
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Adds codeName="…" to <tag>, creating the element right after `parent` if missing. */
function setCodeName(xml: string, tag: string, code: string, parent: RegExp): string {
  const attr = `codeName="${escapeAttr(code)}"`;
  const re = new RegExp(`<${tag}\\b([^>]*?)(/?)>`);
  const m = re.exec(xml);
  if (m) {
    if (/\bcodeName=/.test(m[1])) return xml;
    return xml.replace(re, `<${tag} ${attr}${m[1]}${m[2]}>`);
  }
  return xml.replace(parent, (p) => `${p}<${tag} ${attr}/>`);
}

/** Sheet name → zip path of its worksheet XML. */
async function sheetPaths(zip: JSZip): Promise<[string, string][]> {
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? '';
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const id = attrOf(m[1], 'Id');
    const target = attrOf(m[1], 'Target');
    if (id && target) targets.set(id, target.startsWith('/') ? target.slice(1) : `xl/${target}`);
  }
  const out: [string, string][] = [];
  for (const m of wbXml.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const name = attrOf(m[1], 'name');
    const rid = attrOf(m[1], 'r:id');
    const path = rid && targets.get(rid);
    if (name && path) out.push([unescapeXml(name), path]);
  }
  return out;
}

function attrOf(attrs: string, name: string): string | undefined {
  return new RegExp(`(?:^|\\s)${name.replace(':', '\\:')}="([^"]*)"`).exec(attrs)?.[1];
}

const unescapeXml = (s: string) =>
  s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const escapeAttr = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
