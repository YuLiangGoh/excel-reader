// Prepares the user-data folder the F5 Extension Development Host runs in
// (.vscode-test/dev-user-data, see .vscode/launch.json). Its own folder keeps
// it from restoring windows saved by earlier sessions, which opened a second
// window next to test/fixtures. Settings you change in that window are kept;
// only missing keys are filled in.
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';

const dir = new URL('../.vscode-test/dev-user-data/User/', import.meta.url);
const file = new URL('settings.json', dir);
mkdirSync(dir, { recursive: true });

let settings = {};
try {
  settings = JSON.parse(readFileSync(file, 'utf8'));
} catch {
  /* first run, or hand-edited with comments: start fresh */
}
const defaults = {
  'window.restoreWindows': 'none',
  'security.workspace.trust.enabled': false,
  'workbench.startupEditor': 'none',
  'debug.javascript.enableNetworkView': false,
};
writeFileSync(file, JSON.stringify({ ...defaults, ...settings }, null, 2) + '\n');
