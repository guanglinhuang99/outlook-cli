import assert from 'node:assert/strict';
import test from 'node:test';
import { macPython, macPythonCandidates } from '../src/mac-python.mjs';

const fakePythons = versions => (command) => {
  if (!(command in versions)) throw new Error('ENOENT');
  return `${versions[command]}\n`;
};

test('macOS Python discovery skips the system 3.9 and finds Homebrew Python outside PATH', () => {
  const run = fakePythons({ python3: '3.9', '/opt/homebrew/bin/python3.12': '3.12' });
  assert.equal(macPython({ env: {}, run, cache: false }), '/opt/homebrew/bin/python3.12');
});

test('a Python 3.11+ on PATH wins and OUTLOOK_MAC_PYTHON is used as given', () => {
  assert.equal(macPython({ env: {}, run: fakePythons({ python3: '3.13' }), cache: false }), 'python3');
  assert.deepEqual(macPythonCandidates({ OUTLOOK_MAC_PYTHON: '/custom/python' }), ['/custom/python']);
  assert.equal(macPython({ env: { OUTLOOK_MAC_PYTHON: '/custom/python' }, run: fakePythons({}), cache: false }), '/custom/python');
});

test('without any Python 3.11+ the worker still starts so it can report the version error', () => {
  assert.equal(macPython({ env: {}, run: fakePythons({ python3: '3.9' }), cache: false }), 'python3');
});
