// Dev harness: serves the real webview bundle in a browser, with the real models
// behind a tiny HTTP "extension host". Run: npm run dev  →  http://localhost:5317/?file=styled.xlsx
import { createServer } from 'node:http';
import { readFileSync } from 'node:fs';
import { join, extname } from 'node:path';
import { CsvModel } from '../src/model/CsvModel';
import { XlsxModel } from '../src/model/XlsxModel';
import type { CopiedCells, SheetModel, Undoable } from '../src/model/SheetModel';

let clip: { id: number; copied: CopiedCells } | undefined;
import type { ToHost, ToWebview } from '../src/shared/messages';
import { packRows } from '../src/shared/packRows';

const root = join(__dirname, '..', '..');
const fixtures = join(root, 'test', 'fixtures');
const docs = new Map<string, { model: SheetModel; undo: Undoable[]; redo: Undoable[] }>();

async function open(file: string) {
  let d = docs.get(file);
  if (!d) {
    const data = new Uint8Array(readFileSync(join(fixtures, file)));
    const model = /\.(csv|tsv)$/.test(file) ? CsvModel.load(data, file) : await XlsxModel.load(data, file.endsWith('.xlsm'));
    docs.set(file, (d = { model, undo: [], redo: [] }));
  }
  return d;
}

async function handle(file: string, msg: ToHost | { type: 'undo' | 'redo' }): Promise<ToWebview[]> {
  const d = await open(file);
  const m = d.model;
  const refresh = (): ToWebview => ({ type: 'refresh', sheets: m.sheets() });
  try {
    switch (msg.type) {
      case 'ready':
        return [{ type: 'init', fileName: file, kind: file.endsWith('.xlsm') ? 'xlsm' : /\.(csv|tsv)$/.test(file) ? 'csv' : 'xlsx', sheets: m.sheets(), readOnly: false, warnings: m.warnings, gridlines: true, paper: false, scale: Number(process.env.SCALE ?? 1) }];
      case 'getRows':
        return [{ type: 'rows', sheet: msg.sheet, reqId: msg.reqId, rows: packRows(m.getRows(msg.sheet, msg.from, Math.min(msg.to, msg.from + 2000))) }];
      case 'find': {
        const q = msg.query.toLowerCase();
        const matches: { r: number; c: number }[] = [];
        for (const row of m.getRows(msg.sheet, 0, m.sheets()[msg.sheet].rowCount))
          row.cells.forEach((cell, c) => { if (cell && (cell.v.toLowerCase().includes(q) || cell.e?.toLowerCase().includes(q))) matches.push({ r: row.r, c }); });
        const after = (x: { r: number; c: number }) => x.r > msg.r || (x.r === msg.r && x.c > msg.c);
        const before = (x: { r: number; c: number }) => x.r < msg.r || (x.r === msg.r && x.c < msg.c);
        const match = !matches.length ? null : msg.backwards ? [...matches].reverse().find(before) ?? matches.at(-1)! : matches.find(after) ?? matches[0];
        return [{ type: 'found', reqId: msg.reqId, match, total: matches.length }];
      }
      case 'copyRange': {
        const copied = m.copyCells?.(msg.sheet, msg.r1, msg.c1, msg.r2, msg.c2);
        clip = copied ? { id: msg.clipId, copied } : undefined;
        return [];
      }
      case 'setPaper':
        return [{ type: 'settings', gridlines: true, paper: msg.on }];
      case 'undo': { const u = d.undo.pop(); if (u) { u.undo(); d.redo.push(u); } return [refresh()]; }
      case 'redo': { const u = d.redo.pop(); if (u) { u.redo(); d.undo.push(u); } return [refresh()]; }
      case 'edit': {
        const e = msg.edit;
        let u: Undoable;
        let focus: { sheet: number } | undefined;
        switch (e.op) {
          case 'setCells': {
            const paste = e.paste && clip && e.paste.clipId === clip.id ? { copied: clip.copied, origin: e.paste.origin } : undefined;
            u = m.setCells(e.sheet, e.cells, paste);
            break;
          }
          case 'insertRows': u = m.insertRows(e.sheet, e.at, e.count); break;
          case 'deleteRows': u = m.deleteRows(e.sheet, e.at, e.count); break;
          case 'insertCols': u = m.insertCols(e.sheet, e.at, e.count); break;
          case 'deleteCols': u = m.deleteCols(e.sheet, e.at, e.count); break;
          case 'setStyle': u = m.setStyle(e.sheet, e.range, e.patch, e.whole); break;
          case 'resize': u = m.resize(e.sheet, e.axis, e.indices, e.px); break;
          case 'addSheet': u = m.addSheet(); focus = { sheet: m.sheets().length - 1 }; break;
          case 'renameSheet': u = m.renameSheet(e.sheet, e.name); break;
          case 'deleteSheet': u = m.deleteSheet(e.sheet); focus = { sheet: Math.max(0, e.sheet - 1) }; break;
        }
        d.undo.push(u); d.redo = [];
        return [{ type: 'refresh', sheets: m.sheets(), focus }];
      }
    }
  } catch (err) {
    return [{ type: 'error', message: String((err as Error).message) }, refresh()];
  }
  return [];
}

const THEME = `--vscode-editor-background:#1f1f1f;--vscode-editor-foreground:#cccccc;--vscode-descriptionForeground:#9d9d9d;
--vscode-editorGroupHeader-tabsBackground:#181818;--vscode-editorLineNumber-foreground:#6e7681;--vscode-editorLineNumber-activeForeground:#cccccc;
--vscode-focusBorder:#0078d4;--vscode-panel-border:#2b2b2b;--vscode-input-background:#313131;--vscode-input-foreground:#cccccc;--vscode-input-border:#3c3c3c;
--vscode-errorForeground:#f85149;--vscode-font-family:-apple-system,BlinkMacSystemFont,sans-serif;--vscode-editor-font-family:Menlo,monospace;
--vscode-menu-background:#1f1f1f;--vscode-menu-foreground:#cccccc;--vscode-menu-border:#454545;--vscode-menu-selectionBackground:#0078d4;--vscode-menu-selectionForeground:#fff;
--vscode-editorWidget-background:#202020;--vscode-toolbar-hoverBackground:#5a5d5e50;--vscode-widget-shadow:#0000005c;--vscode-foreground:#cccccc;`;
const LIGHT = `--vscode-editor-background:#ffffff;--vscode-editor-foreground:#3b3b3b;--vscode-descriptionForeground:#717171;
--vscode-editorGroupHeader-tabsBackground:#f8f8f8;--vscode-editorLineNumber-foreground:#6e7681;--vscode-editorLineNumber-activeForeground:#171184;
--vscode-focusBorder:#005fb8;--vscode-panel-border:#e5e5e5;--vscode-input-background:#ffffff;--vscode-input-foreground:#3b3b3b;--vscode-input-border:#cecece;
--vscode-errorForeground:#f85149;--vscode-font-family:-apple-system,BlinkMacSystemFont,sans-serif;--vscode-editor-font-family:Menlo,monospace;
--vscode-menu-background:#ffffff;--vscode-menu-foreground:#3b3b3b;--vscode-menu-border:#cecece;--vscode-menu-selectionBackground:#005fb8;--vscode-menu-selectionForeground:#fff;
--vscode-editorWidget-background:#f8f8f8;--vscode-toolbar-hoverBackground:#b8b8b850;--vscode-widget-shadow:#00000029;--vscode-foreground:#3b3b3b;`;

const page = (file: string, light: boolean) => `<!DOCTYPE html><html><head><meta charset="utf-8">
<style>:root{${light ? LIGHT : THEME}}</style><link rel="stylesheet" href="/media/styles.css"></head>
<body><div id="app"></div><script>
const FILE=${JSON.stringify(file)};
window.acquireVsCodeApi=()=>({setState(){},getState(){},postMessage:(m)=>send(m)});
async function send(m){const r=await fetch('/msg?file='+encodeURIComponent(FILE),{method:'POST',body:JSON.stringify(m)});
for(const out of await r.json()) window.postMessage(out,'*');}
// VS Code routes Cmd/Ctrl+Z to the custom editor; emulate that here.
window.addEventListener('keydown',e=>{if((e.metaKey||e.ctrlKey)&&e.key.toLowerCase()==='z'&&!(e.target instanceof HTMLInputElement||e.target instanceof HTMLTextAreaElement)){e.preventDefault();send({type:e.shiftKey?'redo':'undo'});}});
</script><script src="/dist/webview.js"></script></body></html>`;

createServer(async (req, res) => {
  const url = new URL(req.url!, 'http://x');
  if (url.pathname === '/msg') {
    let body = '';
    for await (const chunk of req) body += chunk;
    const out = await handle(url.searchParams.get('file')!, JSON.parse(body));
    res.writeHead(200, { 'content-type': 'application/json' }).end(JSON.stringify(out));
  } else if (url.pathname === '/') {
    res.writeHead(200, { 'content-type': 'text/html' }).end(page(url.searchParams.get('file') ?? 'styled.xlsx', url.searchParams.has('light')));
  } else {
    try {
      const data = readFileSync(join(root, url.pathname));
      res.writeHead(200, { 'content-type': extname(url.pathname) === '.css' ? 'text/css' : 'text/javascript' }).end(data);
    } catch { res.writeHead(404).end(); }
  }
}).listen(5317, () => console.log('dev harness on http://localhost:5317/?file=styled.xlsx'));
