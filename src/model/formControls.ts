import JSZip from 'jszip';
import { rels, relsPath, sheetPaths, topLevel } from './zipXml';

/**
 * ExcelJS drops form controls (checkboxes, buttons, dropdowns…) when it writes
 * a workbook. A control lives in three places, all per sheet:
 *  - a <controls> block in the sheet XML (position, link to its properties),
 *  - an xl/ctrlProps/ctrlPropN.xml part (type, linked cell, list range…),
 *  - a <v:shape> in the sheet's legacy VML drawing, the same file that holds
 *    the shapes for cell notes.
 * We keep those pieces from the original file and splice them back into
 * ExcelJS' output, merging the shapes into the VML ExcelJS writes for notes.
 * Excel 2010+ also writes a DrawingML copy of each control; Excel rebuilds it
 * from the parts above, so it is not kept.
 */
export interface SheetControls {
  /** The top-level <controls> element, or the mc:AlternateContent wrapping it. */
  block?: string;
  /** ctrlProp parts by the r:id the block used for them. */
  props: Map<string, Uint8Array>;
  /** Non-note VML shapes: the controls themselves. */
  shapes: string[];
  /** <v:shapetype> definitions from the original VML. */
  shapetypes: string[];
  /** Opening <xml …> tag and <o:shapelayout> of the original VML. */
  vmlOpen: string;
  shapeLayout: string;
  /** xmlns:… declarations on the original <worksheet>, for the block's prefixes. */
  namespaces: string[];
}

export interface FormControls {
  /** Sheet name (as loaded) → its controls. */
  sheets: Map<string, SheetControls>;
  /** Labels of content found but not kept, for the warning banner. */
  lost: Set<string>;
}

const CTRL_PROP_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp';
const VML_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
const CTRL_PROP_CT = 'application/vnd.ms-excel.controlproperties+xml';
const VML_CT = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const EMPTY_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

const SHAPE_RE = /<v:shape\s[^>]*?(?:\/>|>[\s\S]*?<\/v:shape>)/g;
const SHAPETYPE_RE = /<v:shapetype\b[^>]*?(?:\/>|>[\s\S]*?<\/v:shapetype>)/g;
const isNote = (shape: string) => /ObjectType="Note"/.test(shape);
const shapeNum = (shape: string) => Number(/\bid="_x0000_s(\d+)"/.exec(shape)?.[1] ?? NaN);

export async function readFormControls(zip: JSZip): Promise<FormControls> {
  const sheets = new Map<string, SheetControls>();
  const lost = new Set<string>();

  for (const [name, path] of await sheetPaths(zip)) {
    const xml = await zip.file(path)?.async('string');
    if (!xml) continue;
    const sheetRels = await rels(zip, path);
    const { children } = topLevel(xml);
    const text = (e: { start: number; end: number }) => xml.slice(e.start, e.end);

    if (children.some((e) => e.name === 'legacyDrawingHF')) lost.add('header and footer pictures');

    const blockEl = children.find(
      (e) => e.name === 'controls' || (e.name === 'mc:AlternateContent' && /<controls\b/.test(text(e))),
    );
    const block = blockEl && text(blockEl);

    const vmlRid = children.filter((e) => e.name === 'legacyDrawing').map((e) => /r:id="([^"]*)"/.exec(text(e))?.[1])[0];
    const vmlPath = vmlRid && sheetRels.get(vmlRid)?.path;
    const vml = (vmlPath && (await zip.file(vmlPath)?.async('string'))) || '';
    const shapes = [...vml.matchAll(SHAPE_RE)].map((m) => m[0]).filter((s) => !isNote(s));
    if (!block && !shapes.length) continue;

    // Every control must point at a ctrlProp part. ActiveX controls point at
    // other parts we don't keep; rather than half-keep the sheet, drop it all.
    const props = new Map<string, Uint8Array>();
    let supported = true;
    for (const m of (block ?? '').matchAll(/\br:id="([^"]*)"/g)) {
      const rel = sheetRels.get(m[1]);
      const bytes = rel?.type === CTRL_PROP_REL ? await zip.file(rel.path)?.async('uint8array') : undefined;
      if (bytes) props.set(m[1], bytes);
      else supported = false;
    }
    if (!supported) {
      lost.add('form controls');
      continue;
    }

    const root = /<worksheet\b[^>]*>/.exec(xml)?.[0] ?? '';
    sheets.set(name, {
      block,
      props,
      shapes,
      shapetypes: [...vml.matchAll(SHAPETYPE_RE)].map((m) => m[0]),
      vmlOpen: /<xml\b[^>]*>/.exec(vml)?.[0] ?? '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">',
      shapeLayout: /<o:shapelayout\b[\s\S]*?<\/o:shapelayout>/.exec(vml)?.[0] ?? '',
      namespaces: [...root.matchAll(/\sxmlns:[\w.-]+="[^"]*"/g)].map((m) => m[0].trim()),
    });
  }
  return { sheets, lost };
}

/** `sheets` maps the *current* sheet names to the controls captured on load. */
export async function injectFormControls(data: Uint8Array, sheets: Map<string, SheetControls>): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  let ct = await zip.file('[Content_Types].xml')!.async('string');
  let propN = 0;
  let vmlN = 0;

  for (const [name, path] of await sheetPaths(zip)) {
    const c = sheets.get(name);
    if (!c) continue;
    let xml = await zip.file(path)!.async('string');
    const relsFile = relsPath(path);
    let relsXml = (await zip.file(relsFile)?.async('string')) ?? EMPTY_RELS;
    const addRel = (type: string, target: string) => {
      let i = 1;
      while (relsXml.includes(`Id="rIdCtrl${i}"`)) i++;
      const id = `rIdCtrl${i}`;
      relsXml = relsXml.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);
      return id;
    };

    // Control properties, under fresh names.
    const ridMap = new Map<string, string>();
    for (const [oldRid, bytes] of c.props) {
      do propN++;
      while (zip.file(`xl/ctrlProps/ctrlProp${propN}.xml`));
      const part = `xl/ctrlProps/ctrlProp${propN}.xml`;
      zip.file(part, bytes);
      ct = ct.replace('</Types>', `<Override PartName="/${part}" ContentType="${CTRL_PROP_CT}"/></Types>`);
      ridMap.set(oldRid, addRel(CTRL_PROP_REL, `../ctrlProps/ctrlProp${propN}.xml`));
    }

    // Control shapes: merged into the notes VML ExcelJS wrote, or a new VML.
    const idMap = new Map<number, number>();
    if (c.shapes.length) {
      const legacy = /<legacyDrawing\b[^>]*r:id="([^"]*)"[^>]*\/>/.exec(xml);
      const vmlPath = legacy && (await rels(zip, path)).get(legacy[1])?.path;
      const existing = vmlPath && (await zip.file(vmlPath)?.async('string'));
      if (vmlPath && existing) {
        let next = Math.max(1024, ...[...existing.matchAll(SHAPE_RE)].map((m) => shapeNum(m[0])).filter((n) => n >= 0)) + 1;
        const shapes = c.shapes.map((s) => {
          const id = next++;
          idMap.set(shapeNum(s), id);
          return s.replace(/_x0000_s\d+\b/g, `_x0000_s${id}`);
        });
        const types = c.shapetypes.filter((t) => {
          const id = /\bid="([^"]*)"/.exec(t)?.[1];
          return !id || !existing.includes(`id="${id}"`);
        });
        const at = existing.lastIndexOf('</xml>');
        zip.file(vmlPath, existing.slice(0, at) + types.join('') + shapes.join('') + existing.slice(at));
      } else {
        do vmlN++;
        while (zip.file(`xl/drawings/vmlDrawingCtrl${vmlN}.vml`));
        zip.file(
          `xl/drawings/vmlDrawingCtrl${vmlN}.vml`,
          c.vmlOpen + c.shapeLayout + c.shapetypes.join('') + c.shapes.join('') + '</xml>',
        );
        if (!/<Default\b[^>]*Extension="vml"/i.test(ct)) {
          ct = ct.replace(/<Types\b[^>]*>/, (m) => `${m}<Default Extension="vml" ContentType="${VML_CT}"/>`);
        }
        const rid = addRel(VML_REL, `../drawings/vmlDrawingCtrl${vmlN}.vml`);
        xml = xml.replace(/<\/worksheet>\s*$/, `<legacyDrawing r:id="${rid}"/></worksheet>`);
      }
    }

    if (c.block) {
      const block = c.block
        .replace(/\br:id="([^"]*)"/g, (m, rid: string) => `r:id="${ridMap.get(rid) ?? rid}"`)
        .replace(/\bshapeId="(\d+)"/g, (m, id: string) => `shapeId="${idMap.get(Number(id)) ?? id}"`);
      xml = placeControls(xml, block);
      xml = xml.replace(/<worksheet\b[^>]*>/, (root) => {
        const missing = c.namespaces.filter((ns) => !root.includes(ns.split('=')[0] + '='));
        return missing.length ? root.replace(/\s*(\/?)>$/, ` ${missing.join(' ')}$1>`) : root;
      });
    }

    zip.file(path, xml);
    zip.file(relsFile, relsXml);
  }

  zip.file('[Content_Types].xml', ct);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Puts <legacyDrawing> and the controls block where the schema wants them.
 * ExcelJS writes <legacyDrawing> last, but <controls> must follow it and
 * precede <tableParts> and <extLst>.
 */
function placeControls(xml: string, block: string): string {
  const before = (names: string[]) => {
    const { children, rootClose } = topLevel(xml);
    return children.find((e) => names.includes(e.name))?.start ?? rootClose;
  };
  const legacy = topLevel(xml).children.find((e) => e.name === 'legacyDrawing');
  if (legacy) {
    const tag = xml.slice(legacy.start, legacy.end);
    xml = xml.slice(0, legacy.start) + xml.slice(legacy.end);
    const at = before(['legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'mc:AlternateContent', 'webPublishItems', 'tableParts', 'extLst']);
    xml = xml.slice(0, at) + tag + xml.slice(at);
  }
  const at = before(['webPublishItems', 'tableParts', 'extLst']);
  return xml.slice(0, at) + block + xml.slice(at);
}
