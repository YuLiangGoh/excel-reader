// Runs inside VS Code. Minimal runner: no mocha needed.
import * as assert from 'node:assert';
import * as vscode from 'vscode';

const wait = (ms: number) => new Promise((r) => setTimeout(r, ms));

async function activeCustomTab(): Promise<vscode.TabInputCustom | undefined> {
  for (let i = 0; i < 50; i++) {
    const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
    if (input instanceof vscode.TabInputCustom) return input;
    await wait(100);
  }
  return undefined;
}

export async function run(): Promise<void> {
  const ws = vscode.workspace.workspaceFolders![0].uri;
  const results: string[] = [];
  const check = async (name: string, fn: () => Promise<void>) => {
    await fn();
    results.push(`✓ ${name}`);
  };

  await check('xlsx opens in the spreadsheet editor by default', async () => {
    await vscode.commands.executeCommand('vscode.open', vscode.Uri.joinPath(ws, 'styled.xlsx'));
    const tab = await activeCustomTab();
    assert.strictEqual(tab?.viewType, 'excelReader.spreadsheet');
  });

  await check('xlsm opens in the spreadsheet editor', async () => {
    await vscode.commands.executeCommand('vscode.open', vscode.Uri.joinPath(ws, 'macros.xlsm'));
    assert.strictEqual((await activeCustomTab())?.viewType, 'excelReader.spreadsheet');
  });

  await check('csv and tsv open in the grid by default, and can switch to text and back', async () => {
    for (const name of ['people.csv', 'data.tsv']) {
      const uri = vscode.Uri.joinPath(ws, name);
      await vscode.commands.executeCommand('vscode.open', uri);
      assert.strictEqual((await activeCustomTab())?.viewType, 'excelReader.csv', name);
      await vscode.commands.executeCommand('excelReader.openAsText', uri);
      await wait(500);
      assert.ok(vscode.window.tabGroups.activeTabGroup.activeTab?.input instanceof vscode.TabInputText, name);
      await vscode.commands.executeCommand('excelReader.openAsSpreadsheet', uri);
      assert.strictEqual((await activeCustomTab())?.viewType, 'excelReader.csv', name);
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    }
  });

  await check('revert on a clean document succeeds', async () => {
    await vscode.commands.executeCommand('vscode.open', vscode.Uri.joinPath(ws, 'styled.xlsx'));
    await activeCustomTab();
    await vscode.commands.executeCommand('workbench.action.files.revert');
  });

  console.log(results.join('\n'));
}
