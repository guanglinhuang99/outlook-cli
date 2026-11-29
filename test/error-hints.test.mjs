import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { catalogCodes, errorBody, nextStep, withNextSteps } from '../src/error-hints.mjs';
import { createMcp } from '../src/mcp.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const sources = ['src', 'bin', 'macos', 'powershell'].flatMap(directory => readdirSync(path.join(root, directory))
  .filter(name => /\.(mjs|py|ps1|swift)$/.test(name) && !name.startsWith('test_'))
  .map(name => path.join(directory, name)));

// Every way the code base attaches a code to an error or a per-item failure.
const patterns = [
  /\b(?:fail|localError|attachmentError|calendarError|failure|MailError|failWorker\([^,]+,)\s*\(?\s*['"]([A-Z][A-Z0-9_]+)['"]/g,
  /\bcode:\s*['"]([A-Z][A-Z0-9_]+)['"]/g,
  /"code":\s*"([A-Z][A-Z0-9_]+)"/g,
  /errorWithCode\([^;]*?,\s*'([A-Z][A-Z0-9_]+)'/g,
  /throw ['"]([A-Z][A-Z0-9_]+): /g,
  /\bcode = '([A-Z][A-Z0-9_]+)'/g,
  /getattr\(error, "code", ['"]?([A-Z][A-Z0-9_]+)/g,
  /\?\? '([A-Z][A-Z0-9_]+)'/g,
];

function sourceCodes() {
  const found = new Map();
  for (const file of sources) {
    const text = readFileSync(path.join(root, file), 'utf8');
    for (const pattern of patterns) {
      for (const match of text.matchAll(pattern)) if (!found.has(match[1])) found.set(match[1], file);
    }
  }
  return found;
}

test('every error code in the source has a next step in src/error-hints.json', () => {
  const found = sourceCodes();
  assert.ok(found.size > 100, `the code scan found only ${found.size} codes; update the patterns in this test`);
  const known = new Set(catalogCodes());
  const missing = [...found].filter(([code]) => !known.has(code)).map(([code, file]) => `${code} (${file})`);
  assert.deepEqual(missing, [], 'Add a next step for these codes to src/error-hints.json');
});

test('errors carry a next step and unknown codes get the default advice', () => {
  assert.deepEqual(errorBody(Object.assign(new Error('Reader queue is full; retry later'), { code: 'BUSY' })),
    { code: 'BUSY', message: 'Reader queue is full; retry later', next_step: nextStep('BUSY') });
  assert.match(nextStep('BUSY'), /Wait/);
  assert.equal(errorBody(new Error('boom'), 'CLI_ERROR').code, 'CLI_ERROR');
  assert.match(nextStep('NOT_A_REAL_CODE'), /Retry once/);
});

test('per-item errors get one next step per code', () => {
  const result = withNextSteps({ items: [], errors: [{ id: 'a', code: 'TEXT_BUDGET_EXHAUSTED' }, { id: 'b', code: 'TEXT_BUDGET_EXHAUSTED' }] });
  assert.deepEqual(Object.keys(result.next_steps), ['TEXT_BUDGET_EXHAUSTED']);
  assert.deepEqual(withNextSteps({ items: [], errors: [] }), { items: [], errors: [] });
});

test('MCP tool failures include the next step', async () => {
  const server = createMcp(async () => { throw Object.assign(new Error('Outlook is closed'), { code: 'OUTLOOK_UNAVAILABLE' }); }, { platform: 'win32' });
  const tool = server._registeredTools?.outlook_health ?? Object.values(server.server?._registeredTools ?? {})[0];
  assert.ok(tool, 'registered tool not found');
  const reply = await (tool.handler ?? tool.callback)({});
  const body = JSON.parse(reply.content[0].text);
  assert.equal(body.error.code, 'OUTLOOK_UNAVAILABLE');
  assert.equal(body.error.next_step, nextStep('OUTLOOK_UNAVAILABLE'));
});
