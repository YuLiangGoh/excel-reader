import * as vscode from 'vscode';
import { CsvModel } from '../model/CsvModel';
import type { PasteSource, SheetModel, Undoable } from '../model/SheetModel';
import { XlsxModel } from '../model/XlsxModel';
import type { EditRequest } from '../shared/messages';
import type { FileKind } from '../shared/types';

export interface ModelChange {
  /** Sheet/cell the UI should focus after the change (e.g. after undo). */
  focus?: { sheet: number; r?: number; c?: number };
}

export function fileKind(uri: vscode.Uri): FileKind {
  const ext = uri.path.toLowerCase().split('.').pop();
  if (ext === 'xlsm') return 'xlsm';
  if (ext === 'csv' || ext === 'tsv') return 'csv';
  return 'xlsx';
}

async function loadModel(data: Uint8Array, uri: vscode.Uri): Promise<SheetModel> {
  const kind = fileKind(uri);
  if (kind === 'csv') return CsvModel.load(data, uri.path);
  return XlsxModel.load(data, kind === 'xlsm');
}

export class SpreadsheetDocument implements vscode.CustomDocument {
  static async create(uri: vscode.Uri, backupId: string | undefined): Promise<SpreadsheetDocument> {
    const source = backupId ? vscode.Uri.parse(backupId) : uri;
    const data = await vscode.workspace.fs.readFile(source);
    const doc = new SpreadsheetDocument(uri, await loadModel(data, uri));
    // A restored backup has unsaved changes relative to the file on disk.
    if (backupId) doc.pendingEdits = 1;
    return doc;
  }

  readonly kind: FileKind;
  /** Net number of edits since the last save/revert (undo decrements). */
  private pendingEdits = 0;
  private ignoreWatcherUntil = 0;

  private readonly _onDidChange = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<SpreadsheetDocument>>();
  /** Fired to VS Code so it can track dirty state and undo/redo. */
  readonly onDidChange = this._onDidChange.event;

  private readonly _onDidChangeModel = new vscode.EventEmitter<ModelChange>();
  /** Fired to webviews so they refresh. */
  readonly onDidChangeModel = this._onDidChangeModel.event;

  private readonly _onDidDispose = new vscode.EventEmitter<void>();
  readonly onDidDispose = this._onDidDispose.event;

  private readonly watcher: vscode.FileSystemWatcher | undefined;

  private constructor(
    readonly uri: vscode.Uri,
    private _model: SheetModel,
  ) {
    this.kind = fileKind(uri);
    if (uri.scheme === 'file') {
      const folder = vscode.Uri.joinPath(uri, '..');
      const name = uri.path.split('/').pop()!;
      this.watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(folder, name));
      this.watcher.onDidChange(() => this.onDiskChange());
    }
  }

  get model(): SheetModel {
    return this._model;
  }

  get isDirty(): boolean {
    return this.pendingEdits !== 0;
  }

  dispose(): void {
    this.watcher?.dispose();
    this._onDidDispose.fire();
    this._onDidChange.dispose();
    this._onDidChangeModel.dispose();
    this._onDidDispose.dispose();
  }

  /** Applies an edit; throws UserError for invalid requests. */
  applyEdit(edit: EditRequest, paste?: PasteSource): void {
    const m = this._model;
    let undoable: Undoable;
    let label: string;
    let focus: ModelChange['focus'];
    switch (edit.op) {
      case 'setCells':
        undoable = m.setCells(edit.sheet, edit.cells, paste);
        label = paste ? 'Paste' : edit.cells.length === 1 ? 'Edit cell' : `Edit ${edit.cells.length} cells`;
        focus = { sheet: edit.sheet, r: edit.cells[0]?.r, c: edit.cells[0]?.c };
        break;
      case 'insertRows':
        undoable = m.insertRows(edit.sheet, edit.at, edit.count);
        label = 'Insert rows';
        focus = { sheet: edit.sheet, r: edit.at };
        break;
      case 'deleteRows':
        undoable = m.deleteRows(edit.sheet, edit.at, edit.count);
        label = 'Delete rows';
        focus = { sheet: edit.sheet, r: edit.at };
        break;
      case 'insertCols':
        undoable = m.insertCols(edit.sheet, edit.at, edit.count);
        label = 'Insert columns';
        focus = { sheet: edit.sheet, c: edit.at };
        break;
      case 'deleteCols':
        undoable = m.deleteCols(edit.sheet, edit.at, edit.count);
        label = 'Delete columns';
        focus = { sheet: edit.sheet, c: edit.at };
        break;
      case 'setStyle':
        undoable = m.setStyle(edit.sheet, edit.range, edit.patch, edit.whole);
        label = edit.patch.fill !== undefined ? 'Fill colour' : 'Text colour';
        focus = { sheet: edit.sheet };
        break;
      case 'resize':
        undoable = m.resize(edit.sheet, edit.axis, edit.indices, edit.px);
        label = edit.axis === 'col' ? 'Resize column' : 'Resize row';
        focus = { sheet: edit.sheet };
        break;
      case 'addSheet':
        undoable = m.addSheet();
        label = 'Add sheet';
        focus = { sheet: m.sheets().length - 1 };
        break;
      case 'renameSheet':
        undoable = m.renameSheet(edit.sheet, edit.name);
        label = 'Rename sheet';
        focus = { sheet: edit.sheet };
        break;
      case 'deleteSheet':
        undoable = m.deleteSheet(edit.sheet);
        label = 'Delete sheet';
        focus = { sheet: Math.max(0, edit.sheet - 1) };
        break;
    }
    this.pendingEdits++;
    this._onDidChange.fire({
      document: this,
      label,
      undo: () => {
        undoable.undo();
        this.pendingEdits--;
        this._onDidChangeModel.fire({ focus });
      },
      redo: () => {
        undoable.redo();
        this.pendingEdits++;
        this._onDidChangeModel.fire({ focus });
      },
    });
    this._onDidChangeModel.fire({ focus });
  }

  async save(cancellation?: vscode.CancellationToken): Promise<void> {
    await this.saveAs(this.uri, cancellation);
    this.pendingEdits = 0;
  }

  async saveAs(target: vscode.Uri, cancellation?: vscode.CancellationToken): Promise<void> {
    const data = await this._model.serialize();
    if (cancellation?.isCancellationRequested) return;
    if (target.toString() === this.uri.toString()) this.ignoreWatcherUntil = Date.now() + 2000;
    await vscode.workspace.fs.writeFile(target, data);
  }

  async revert(): Promise<void> {
    const data = await vscode.workspace.fs.readFile(this.uri);
    this._model = await loadModel(data, this.uri);
    this.pendingEdits = 0;
    this._onDidChangeModel.fire({});
  }

  async backup(destination: vscode.Uri, cancellation: vscode.CancellationToken): Promise<vscode.CustomDocumentBackup> {
    await this.saveAs(destination, cancellation);
    return {
      id: destination.toString(),
      delete: async () => {
        try {
          await vscode.workspace.fs.delete(destination);
        } catch {
          /* already gone */
        }
      },
    };
  }

  /** Reload when the file changes on disk and we have no unsaved edits. */
  private async onDiskChange() {
    if (Date.now() < this.ignoreWatcherUntil || this.isDirty) return;
    try {
      await this.revert();
    } catch {
      /* file may be mid-write; the next change event will retry */
    }
  }
}
