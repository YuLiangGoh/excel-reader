import * as vscode from 'vscode';
import { type CopiedCells, UserError } from '../model/SheetModel';
import type { EditRequest, ToHost, ToWebview } from '../shared/messages';
import { packRows } from '../shared/packRows';
import { SpreadsheetDocument } from './SpreadsheetDocument';

const MAX_ROWS_PER_REQUEST = 2000;

function displaySettings() {
  const cfg = vscode.workspace.getConfiguration('excelReader');
  const sizing = cfg.get<string>('sizing', 'matchExcel');
  // Excel for Mac draws 1pt as 1px; Windows Excel (and the file's own sizes) use 4/3 px.
  const mac = sizing === 'mac' || (sizing === 'matchExcel' && process.platform === 'darwin');
  return { gridlines: cfg.get('showGridlines', true), paper: cfg.get('paperMode', true), scale: mac ? 0.75 : 1 };
}
const MAX_COPY_CELLS = 1_000_000;

export class SpreadsheetEditorProvider implements vscode.CustomReadonlyEditorProvider<SpreadsheetDocument> {
  static readonly xlsxViewType = 'excelReader.spreadsheet';
  static readonly csvViewType = 'excelReader.csv';

  static register(context: vscode.ExtensionContext): vscode.Disposable {
    const provider = new SpreadsheetEditorProvider(context);
    const options = { webviewOptions: { retainContextWhenHidden: true }, supportsMultipleEditorsPerDocument: false };
    return vscode.Disposable.from(
      vscode.window.registerCustomEditorProvider(SpreadsheetEditorProvider.xlsxViewType, provider, options),
      vscode.window.registerCustomEditorProvider(SpreadsheetEditorProvider.csvViewType, provider, options),
      vscode.commands.registerCommand('excelReader.save', (uri?: vscode.Uri) => provider.saveDocument(uri)),
    );
  }

  private readonly docs = new Map<string, SpreadsheetDocument>();
  private activeDoc: SpreadsheetDocument | undefined;

  /**
   * The last range copied in any Excel Reader editor, with its values and
   * formatting, so pasting it (into any workbook) brings the formatting along.
   */
  private clip: { id: number; text: string; copied: CopiedCells } | undefined;

  /** Warn once per session that structural edits don't rewrite formulas. */
  private warnedFormulaShift = false;

  constructor(private readonly context: vscode.ExtensionContext) {}

  async openCustomDocument(uri: vscode.Uri): Promise<SpreadsheetDocument> {
    await this.confirmLargeFile(uri);
    const doc = await SpreadsheetDocument.create(uri);
    const key = uri.toString();
    this.docs.set(key, doc);
    doc.onDidDispose(() => {
      if (this.docs.get(key) === doc) this.docs.delete(key);
      if (this.activeDoc === doc) {
        this.activeDoc = undefined;
        void vscode.commands.executeCommand('setContext', 'excelReader.dirty', false);
      }
    });
    return doc;
  }

  private async confirmLargeFile(uri: vscode.Uri) {
    const limitMb = vscode.workspace.getConfiguration('excelReader').get<number>('maxFileSizeMB', 50);
    const { size } = await vscode.workspace.fs.stat(uri);
    if (limitMb > 0 && size > limitMb * 1024 * 1024) {
      const open = 'Open Anyway';
      const choice = await vscode.window.showWarningMessage(
        `This file is ${(size / 1024 / 1024).toFixed(0)} MB. Opening it may be slow and use a lot of memory.`,
        { modal: true },
        open,
      );
      if (choice !== open) throw new Error('Opening cancelled: file is larger than excelReader.maxFileSizeMB.');
    }
  }

  async resolveCustomEditor(document: SpreadsheetDocument, panel: vscode.WebviewPanel): Promise<void> {
    const webview = panel.webview;
    webview.options = {
      enableScripts: true,
      localResourceRoots: [
        vscode.Uri.joinPath(this.context.extensionUri, 'dist'),
        vscode.Uri.joinPath(this.context.extensionUri, 'media'),
      ],
    };
    webview.html = this.html(webview);

    const post = (msg: ToWebview) => webview.postMessage(msg);
    const readOnly = vscode.workspace.fs.isWritableFileSystem(document.uri.scheme) === false;

    const sendInit = () =>
      post({
        type: 'init',
        fileName: document.uri.path.split('/').pop() ?? '',
        kind: document.kind,
        sheets: document.model.sheets(),
        readOnly,
        dirty: document.isDirty,
        warnings: document.model.warnings,
        ...displaySettings(),
      });

    const syncActive = () => {
      if (panel.active) {
        this.activeDoc = document;
        void vscode.commands.executeCommand('setContext', 'excelReader.dirty', document.isDirty);
      }
    };
    syncActive();

    const disposables: vscode.Disposable[] = [
      panel.onDidChangeViewState(syncActive),
      document.onDidChangeModel((change) => {
        post({ type: 'refresh', sheets: document.model.sheets(), dirty: document.isDirty, ...change });
        if (this.activeDoc === document) {
          void vscode.commands.executeCommand('setContext', 'excelReader.dirty', document.isDirty);
        }
      }),
      webview.onDidReceiveMessage((msg: ToHost) => this.onMessage(document, msg, post, sendInit)),
      vscode.workspace.onDidChangeConfiguration((e) => {
        if (e.affectsConfiguration('excelReader')) post({ type: 'settings', ...displaySettings() });
      }),
    ];
    panel.onDidDispose(() => {
      disposables.forEach((d) => d.dispose());
      if (this.activeDoc === document) {
        this.activeDoc = undefined;
        void vscode.commands.executeCommand('setContext', 'excelReader.dirty', false);
      }
    });
  }

  async saveDocument(uri?: vscode.Uri): Promise<void> {
    const doc = (uri ? this.docs.get(uri.toString()) : undefined) ?? this.activeDoc;
    if (!doc) return;
    if (vscode.workspace.fs.isWritableFileSystem(doc.uri.scheme) === false) {
      vscode.window.showWarningMessage('This file is read-only and cannot be saved.');
      return;
    }
    try {
      await doc.save();
      const name = doc.uri.path.split('/').pop() ?? 'spreadsheet';
      vscode.window.setStatusBarMessage(`Saved ${name}`, 2500);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      vscode.window.showErrorMessage(`Excel Reader: failed to save — ${message}`);
    }
  }

  private async onMessage(
    doc: SpreadsheetDocument,
    msg: ToHost,
    post: (m: ToWebview) => Thenable<boolean>,
    sendInit: () => void,
  ) {
    try {
      switch (msg.type) {
        case 'ready':
          sendInit();
          break;
        case 'setPaper':
          await vscode.workspace
            .getConfiguration('excelReader')
            .update('paperMode', msg.on, vscode.ConfigurationTarget.Global);
          break;
        case 'save':
          await this.saveDocument(doc.uri);
          break;
        case 'undo':
          doc.undo();
          break;
        case 'redo':
          doc.redo();
          break;
        case 'getRows': {
          const to = Math.min(msg.to, msg.from + MAX_ROWS_PER_REQUEST);
          post({ type: 'rows', sheet: msg.sheet, reqId: msg.reqId, rows: packRows(doc.model.getRows(msg.sheet, msg.from, to)) });
          break;
        }
        case 'copyRange': {
          const { sheet, r1, c1, r2, c2 } = msg;
          if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_COPY_CELLS) {
            vscode.window.showWarningMessage('Selection is too large to copy.');
            break;
          }
          const lines: string[] = [];
          for (let r = r1; r <= r2; r++) {
            const cells: string[] = [];
            for (let c = c1; c <= c2; c++) cells.push(tsvField(doc.model.getText(sheet, r, c)));
            lines.push(cells.join('\t'));
          }
          const text = lines.join('\n');
          const copied = doc.model.copyCells?.(sheet, r1, c1, r2, c2);
          this.clip = copied ? { id: msg.clipId, text, copied } : undefined;
          if (msg.writeText) await vscode.env.clipboard.writeText(text);
          break;
        }
        case 'find': {
          const { match, total } = findInSheet(doc, msg.sheet, msg.query, msg.r, msg.c, msg.backwards);
          post({ type: 'found', reqId: msg.reqId, match, total });
          break;
        }
        case 'edit':
          if (await this.confirmEdit(doc, msg.edit)) doc.applyEdit(msg.edit, this.pasteSource(msg.edit));
          else post({ type: 'refresh', sheets: doc.model.sheets() });
          break;
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      if (err instanceof UserError) vscode.window.showWarningMessage(message);
      else vscode.window.showErrorMessage(`Excel Reader: ${message}`);
      // Resync the UI (e.g. undo an optimistic tab rename).
      post({ type: 'refresh', sheets: doc.model.sheets() });
    }
  }

  /** The copied formatting for a paste of Excel Reader's own copy, if it matches the clipboard. */
  private pasteSource(edit: EditRequest) {
    if (edit.op !== 'setCells' || !edit.paste || !this.clip) return undefined;
    const norm = (t: string) => t.replace(/\r\n/g, '\n').replace(/\n$/, '');
    const { clipId, text, origin } = edit.paste;
    if (clipId !== this.clip.id && norm(text) !== norm(this.clip.text)) return undefined;
    return { copied: this.clip.copied, origin };
  }

  private async confirmEdit(doc: SpreadsheetDocument, edit: EditRequest): Promise<boolean> {
    if (edit.op === 'deleteSheet') {
      const name = doc.model.sheets()[edit.sheet]?.name;
      const choice = await vscode.window.showWarningMessage(
        `Delete sheet "${name}"?`,
        { modal: true, detail: 'You can undo this with Ctrl+Z / Cmd+Z until the editor is closed.' },
        'Delete',
      );
      return choice === 'Delete';
    }
    const structural = ['insertRows', 'deleteRows', 'insertCols', 'deleteCols'].includes(edit.op);
    if (structural && !this.warnedFormulaShift && 'sheet' in edit && doc.model.sheets()[edit.sheet]?.hasFormulas) {
      this.warnedFormulaShift = true;
      vscode.window.showInformationMessage(
        'Excel Reader does not rewrite formula references when rows or columns move. Check formulas that point across the change.',
      );
    }
    return true;
  }

  private html(webview: vscode.Webview): string {
    const asset = (...p: string[]) => webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, ...p));
    const nonce = [...crypto.getRandomValues(new Uint8Array(16))].map((b) => b.toString(16).padStart(2, '0')).join('');
    return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src ${webview.cspSource} 'unsafe-inline'; font-src ${webview.cspSource}; script-src 'nonce-${nonce}';">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <link rel="stylesheet" href="${asset('media', 'styles.css')}">
  <title>Excel Reader</title>
</head>
<body>
  <div id="app"></div>
  <script nonce="${nonce}" src="${asset('dist', 'webview.js')}"></script>
</body>
</html>`;
  }
}

const MAX_MATCHES = 100_000;

/** Case-insensitive search of display text and formulas, row-major, wrapping. */
function findInSheet(doc: SpreadsheetDocument, sheet: number, query: string, r: number, c: number, backwards: boolean) {
  const q = query.toLowerCase();
  const rowCount = doc.model.sheets()[sheet]?.rowCount ?? 0;
  const matches: { r: number; c: number }[] = [];
  if (q) {
    for (let from = 0; from < rowCount && matches.length < MAX_MATCHES; from += MAX_ROWS_PER_REQUEST) {
      for (const row of doc.model.getRows(sheet, from, from + MAX_ROWS_PER_REQUEST)) {
        row.cells.forEach((cell, col) => {
          if (cell && (cell.v.toLowerCase().includes(q) || cell.e?.toLowerCase().includes(q))) {
            matches.push({ r: row.r, c: col });
          }
        });
      }
    }
  }
  if (!matches.length) return { match: null, total: 0 };
  const after = (m: { r: number; c: number }) => m.r > r || (m.r === r && m.c > c);
  const before = (m: { r: number; c: number }) => m.r < r || (m.r === r && m.c < c);
  const match = backwards
    ? [...matches].reverse().find(before) ?? matches[matches.length - 1]
    : matches.find(after) ?? matches[0];
  return { match, total: matches.length };
}

function tsvField(s: string): string {
  return /[\t\n\r"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}
