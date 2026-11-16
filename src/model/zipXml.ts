import type JSZip from 'jszip';

// Small string-level helpers for patching OOXML parts inside a zip, shared by
// the modules that put back what ExcelJS drops (macros, form controls).

/** Sheet name → zip path of its worksheet XML. */
export async function sheetPaths(zip: JSZip): Promise<[string, string][]> {
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const targets = await rels(zip, 'xl/workbook.xml');
  const out: [string, string][] = [];
  for (const m of wbXml.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const name = attrOf(m[1], 'name');
    const rid = attrOf(m[1], 'r:id');
    const path = rid && targets.get(rid)?.path;
    if (name && path) out.push([unescapeXml(name), path]);
  }
  return out;
}

/** The .rels file that belongs to a part. */
export function relsPath(part: string): string {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

/** A part's relationships: Id → type and resolved zip path. */
export async function rels(zip: JSZip, part: string): Promise<Map<string, { type: string; path: string }>> {
  const xml = (await zip.file(relsPath(part))?.async('string')) ?? '';
  const out = new Map<string, { type: string; path: string }>();
  for (const m of xml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const id = attrOf(m[1], 'Id');
    const target = attrOf(m[1], 'Target');
    if (id && target && attrOf(m[1], 'TargetMode') !== 'External') {
      out.set(id, { type: attrOf(m[1], 'Type') ?? '', path: resolvePath(part, target) });
    }
  }
  return out;
}

/** Resolves a relationship target against the part that owns it. */
export function resolvePath(part: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out = part.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') out.pop();
    else if (seg !== '.') out.push(seg);
  }
  return out.join('/');
}

export function attrOf(attrs: string, name: string): string | undefined {
  return new RegExp(`(?:^|\\s)${name.replace(':', '\\:')}="([^"]*)"`).exec(attrs)?.[1];
}

export interface TopElement {
  name: string;
  start: number;
  end: number;
}

/** Direct children of the document's root element, with their offsets. */
export function topLevel(xml: string): { children: TopElement[]; rootClose: number } {
  const children: TopElement[] = [];
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>|<(\/?)([A-Za-z_][\w.:-]*)\b[^>]*?(\/?)>/g;
  let depth = 0;
  let open: TopElement | undefined;
  let rootClose = xml.length;
  for (let m; (m = re.exec(xml)); ) {
    if (!m[2]) continue;
    const [tag, close, name, self] = m;
    if (close) {
      depth--;
      if (depth === 1 && open) {
        open.end = m.index + tag.length;
        children.push(open);
        open = undefined;
      } else if (depth === 0) rootClose = m.index;
    } else if (self) {
      if (depth === 1) children.push({ name, start: m.index, end: m.index + tag.length });
    } else {
      if (depth === 1) open = { name, start: m.index, end: -1 };
      depth++;
    }
  }
  return { children, rootClose };
}

export const unescapeXml = (s: string) =>
  s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
