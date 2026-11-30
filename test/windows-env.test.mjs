import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import test from 'node:test';
import { windowsPowerShellEnv } from '../src/windows-powershell.mjs';
import { windowsPython, windowsPythonCandidates } from '../src/windows-python.mjs';

const root = new URL('../', import.meta.url);
const read = file => readFileSync(new URL(file, root), 'utf8');

test('Windows PowerShell never inherits a PowerShell 7 PSModulePath', () => {
  assert.deepEqual(windowsPowerShellEnv({ PATH: 'x', PSModulePath: 'C:\\pwsh\\Modules', psmodulepath: 'y' }), { PATH: 'x' });
  // Every batch file that starts Windows PowerShell clears the variable first.
  const batches = readdirSync(root).filter(name => name.endsWith('.cmd') && /powershell\.exe/i.test(read(name)));
  assert.ok(batches.length >= 4);
  assert.deepEqual(batches.filter(name => !read(name).includes('set "PSModulePath="')), [],
    'Add set "PSModulePath=" before powershell.exe in these batch files');
  // Node starts Windows PowerShell only through src/windows-powershell.mjs.
  const direct = readdirSync(new URL('src/', root)).filter(name => name.endsWith('.mjs') && name !== 'windows-powershell.mjs'
    && /WindowsPowerShell/.test(read(`src/${name}`)));
  assert.deepEqual(direct, [], 'Use windowsPowerShell and windowsPowerShellEnv() from src/windows-powershell.mjs');
});

const fakePythons = versions => command => {
  if (!(command in versions)) throw new Error('ENOENT');
  if (versions[command] === 'store') throw new Error('Python was not found; run without arguments to install from the Microsoft Store');
  return `${versions[command]}\n`;
};

test('Windows Python discovery skips the Microsoft Store alias and old versions', () => {
  const env = { LOCALAPPDATA: 'C:\\Users\\u\\AppData\\Local' };
  assert.equal(windowsPython({ env, run: fakePythons({ python: 'store', py: '3.12' }), cache: false }), 'py');
  const installed = 'C:\\Users\\u\\AppData\\Local\\Programs\\Python\\Python311\\python.exe';
  assert.ok(windowsPythonCandidates(env).includes(installed));
  assert.equal(windowsPython({ env, run: fakePythons({ python: 'store', python3: '3.8', [installed]: '3.11' }), cache: false }), installed);
  assert.equal(windowsPython({ env, run: fakePythons({ python: 'store' }), cache: false }), null);
  assert.deepEqual(windowsPythonCandidates({ OUTLOOK_MAC_PYTHON: 'D:\\py\\python.exe' }), ['D:\\py\\python.exe']);
});
