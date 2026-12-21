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
  static async create(uri: vscode.Uri): Promise<SpreadsheetDocument> {
    const data = await vscode.workspace.fs.readFile(uri);
    return new SpreadsheetDocument(uri, await loadModel(data, uri));
  }

  readonly kind: FileKind;
  private undoStack: { undoable: Undoable; focus?: ModelChange['focus'] }[] = [];
  private redoStack: { undoable: Undoable; focus?: ModelChange['focus'] }[] = [];
  /** Index in undoStack matching the last saved/loaded disk state (-1 if diverged). */
  private savedIndex = 0;
  private ignoreWatcherUntil = 0;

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
    return this.undoStack.length !== this.savedIndex;
  }

  dispose(): void {
    this.watcher?.dispose();
    this._onDidDispose.fire();
    this._onDidChangeModel.dispose();
    this._onDidDispose.dispose();
  }

  /** Applies an edit; throws UserError for invalid requests. */
  applyEdit(edit: EditRequest, paste?: PasteSource): void {
    const m = this._model;
    let undoable: Undoable;
    let focus: ModelChange['focus'];
    switch (edit.op) {
      case 'setCells':
        undoable = m.setCells(edit.sheet, edit.cells, paste);
        focus = { sheet: edit.sheet, r: edit.cells[0]?.r, c: edit.cells[0]?.c };
        break;
      case 'insertRows':
        undoable = m.insertRows(edit.sheet, edit.at, edit.count);
        focus = { sheet: edit.sheet, r: edit.at };
        break;
      case 'deleteRows':
        undoable = m.deleteRows(edit.sheet, edit.at, edit.count);
        focus = { sheet: edit.sheet, r: edit.at };
        break;
      case 'insertCols':
        undoable = m.insertCols(edit.sheet, edit.at, edit.count);
        focus = { sheet: edit.sheet, c: edit.at };
        break;
      case 'deleteCols':
        undoable = m.deleteCols(edit.sheet, edit.at, edit.count);
        focus = { sheet: edit.sheet, c: edit.at };
        break;
      case 'setStyle':
        undoable = m.setStyle(edit.sheet, edit.range, edit.patch, edit.whole);
        focus = { sheet: edit.sheet };
        break;
      case 'resize':
        undoable = m.resize(edit.sheet, edit.axis, edit.indices, edit.px);
        focus = { sheet: edit.sheet };
        break;
      case 'addSheet':
        undoable = m.addSheet();
        focus = { sheet: m.sheets().length - 1 };
        break;
      case 'renameSheet':
        undoable = m.renameSheet(edit.sheet, edit.name);
        focus = { sheet: edit.sheet };
        break;
      case 'deleteSheet':
        undoable = m.deleteSheet(edit.sheet);
        focus = { sheet: Math.max(0, edit.sheet - 1) };
        break;
    }
    if (this.undoStack.length < this.savedIndex) this.savedIndex = -1;
    this.undoStack.push({ undoable, focus });
    this.redoStack = [];
    this._onDidChangeModel.fire({ focus });
  }

  undo(): boolean {
    const entry = this.undoStack.pop();
    if (!entry) return false;
    entry.undoable.undo();
    this.redoStack.push(entry);
    this._onDidChangeModel.fire({ focus: entry.focus });
    return true;
  }

  redo(): boolean {
    const entry = this.redoStack.pop();
    if (!entry) return false;
    entry.undoable.redo();
    this.undoStack.push(entry);
    this._onDidChangeModel.fire({ focus: entry.focus });
    return true;
  }

  async save(cancellation?: vscode.CancellationToken): Promise<void> {
    await this.saveAs(this.uri, cancellation);
    this.savedIndex = this.undoStack.length;
    this._onDidChangeModel.fire({});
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
    this.undoStack = [];
    this.redoStack = [];
    this.savedIndex = 0;
    this._onDidChangeModel.fire({});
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
