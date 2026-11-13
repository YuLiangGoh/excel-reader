import * as vscode from 'vscode';
import { SpreadsheetEditorProvider } from './editor/SpreadsheetEditorProvider';

export function activate(context: vscode.ExtensionContext) {
  context.subscriptions.push(
    SpreadsheetEditorProvider.register(context),

    vscode.commands.registerCommand('excelReader.openAsSpreadsheet', (uri?: vscode.Uri) => {
      const target = uri ?? activeUri();
      if (!target) return;
      const viewType = /\.(csv|tsv)$/i.test(target.path)
        ? SpreadsheetEditorProvider.csvViewType
        : SpreadsheetEditorProvider.xlsxViewType;
      return vscode.commands.executeCommand('vscode.openWith', target, viewType);
    }),

    vscode.commands.registerCommand('excelReader.openAsText', (uri?: vscode.Uri) => {
      const target = uri ?? activeUri();
      if (target) return vscode.commands.executeCommand('vscode.openWith', target, 'default');
    }),
  );
}

function activeUri(): vscode.Uri | undefined {
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  if (input instanceof vscode.TabInputText || input instanceof vscode.TabInputCustom) return input.uri;
  return undefined;
}

export function deactivate() {}
