// Launches VS Code with the extension and runs suite.ts inside it.
import { join } from 'node:path';
import { existsSync, mkdtempSync, cpSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { runTests } from '@vscode/test-electron';

async function main() {
  // Set when this is launched from a VS Code terminal; it would make Code start as plain Node.
  delete process.env.ELECTRON_RUN_AS_NODE;
  const root = join(__dirname, '..', '..', '..');
  const workspace = mkdtempSync(join(tmpdir(), 'excel-reader-e2e-'));
  for (const f of ['styled.xlsx', 'macros.xlsm', 'people.csv', 'data.tsv']) cpSync(join(root, 'test/fixtures', f), join(workspace, f));
  const local = '/Applications/Visual Studio Code.app/Contents/MacOS/Code';
  await runTests({
    vscodeExecutablePath: process.env.VSCODE_PATH ?? (existsSync(local) ? local : undefined),
    extensionDevelopmentPath: root,
    extensionTestsPath: join(__dirname, 'suite.js'),
    launchArgs: [workspace, '--disable-extensions', '--user-data-dir', mkdtempSync(join(tmpdir(), 'excel-reader-ud-'))],
  });
}
main().catch((e) => {
  console.error(e);
  process.exit(1);
});
