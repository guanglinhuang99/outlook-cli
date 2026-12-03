import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const cli = fileURLToPath(new URL('../bin/outlook.mjs', import.meta.url));
const macOnly = [['conversation'], ['delta-bundle'], ['task-bundle'], ['knowledge', 'status'], ['semantic', 'status']];

test('help marks every macOS cache workflow command as macOS only', () => {
  const help = spawnSync(process.execPath, [cli, 'help'], { encoding: 'utf8' }).stdout;
  for (const [command] of macOnly) {
    const line = help.split('\n').find(text => text.includes(`outlook-local ${command}`) || text.includes(`| ${command}`));
    assert.match(line ?? '', /macOS only/, `help line for ${command} must say "macOS only"`);
  }
});

test('macOS cache workflow commands refuse other platforms with a clear next step', { skip: process.platform === 'darwin' }, () => {
  for (const args of macOnly) {
    const run = spawnSync(process.execPath, [cli, ...args], { encoding: 'utf8' });
    assert.equal(run.status, 1, args.join(' '));
    const { error } = JSON.parse(run.stderr);
    assert.equal(error.code, 'UNSUPPORTED_PLATFORM', `${args.join(' ')} must fail with UNSUPPORTED_PLATFORM, got ${error.code}`);
    assert.match(error.message, /only available on macOS/);
    assert.match(error.message, /context-bundle/);
  }
});
