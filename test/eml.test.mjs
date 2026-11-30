import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { exportEml } from '../src/attachment-workflows.mjs';
import { buildEml, encodeWord, formatAddress } from '../src/eml.mjs';

const id = 'fixture-message-id';
const state = { port: 17379, token: 'fixture', pid: 1, startedAt: 'before', protected_mail_roots: [] };
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const python = ['python3', 'python'].find(command => spawnSync(command, ['-c', 'import email'], { stdio: 'ignore' }).status === 0);

// Parse with Python's standard email package, an independent MIME reader.
function parse(file) {
  const script = `
import email, email.policy, hashlib, json, sys
m = email.message_from_bytes(open(sys.argv[1], 'rb').read(), policy=email.policy.default)
plain = m.get_body(('plain',)); html = m.get_body(('html',))
print(json.dumps({'subject': m['subject'], 'from': str(m['from']), 'to': str(m['to']), 'cc': str(m['cc']),
  'date': m['date'], 'message_id': m['message-id'], 'defects': len(m.defects),
  'text': plain.get_content() if plain else None, 'html': html.get_content() if html else None,
  'attachments': [{'filename': a.get_filename(), 'type': a.get_content_type(),
    'sha256': hashlib.sha256(a.get_content()).hexdigest()} for a in m.iter_attachments()]}, ensure_ascii=False))`;
  // -X utf8: Windows consoles default to a legacy code page for Python's output.
  const result = spawnSync(python, ['-I', '-X', 'utf8', '-c', script, file], { encoding: 'utf8' });
  assert.equal(result.status, 0, result.stderr);
  return JSON.parse(result.stdout);
}

function fakeService({ body, html, attachments, recipients, subject = '季度预算 Q4' }) {
  const calls = [];
  return { calls, platform: 'linux', readState: () => state, call: async (method, input, options) => {
    assert.equal(options.state, state);
    calls.push({ method, input });
    const context = { backend: 'com', data_scope: 'live' };
    if (method === 'read') {
      const source = input.format === 'html' ? html : body;
      const text = source?.slice(input.body_offset, input.body_offset + input.max_chars) ?? null;
      const end = input.body_offset + (text?.length ?? 0);
      const page = { ...context, id, subject, sender: { name: '王五', smtp_address: 'wang@example.invalid' },
        received_at: '2026-10-22T01:00:00.000Z', to: '张三', cc: '',
        ...(input.headers ? { sent_at: '2026-10-22T00:59:00.000Z', internet_message_id: '<abc@example.invalid>', recipients } : {}),
        body: { format: input.format, text, available: source !== null, offset: input.body_offset,
          next_offset: source !== null && end < source.length ? end : null, source_truncated: false } };
      // Like the service's compact view, a null next_offset is left out unless detail is full.
      if (input.detail !== 'full' && page.body.next_offset === null) delete page.body.next_offset;
      return page;
    }
    if (method === 'attachments') {
      return { ...context, attachments: attachments.map((item, i) => ({ index: i + 1, filename: item.filename,
        size_bytes: item.data.length, type: 1, mime: item.mime })) };
    }
    assert.equal(method, 'read_attachment');
    const item = attachments[input.index - 1];
    const end = Math.min(input.byte_offset + input.chunk_bytes, item.data.length);
    return { ...context, filename: item.filename, offset: input.byte_offset, chunk_size: end - input.byte_offset,
      encoding: 'base64', size_bytes: item.data.length, next_offset: end < item.data.length ? end : null,
      sha256: digest(item.data), data: item.data.subarray(input.byte_offset, end).toString('base64') };
  } };
}

test('header words and addresses are encoded for any mail client', () => {
  assert.equal(encodeWord('Plain subject'), 'Plain subject');
  assert.match(encodeWord('预算'), /^=\?UTF-8\?B\?[A-Za-z0-9+/=]+\?=$/);
  assert.ok(encodeWord('很长的中文标题'.repeat(10)).split('\r\n ').every(word => word.length <= 75));
  assert.equal(formatAddress({ name: 'Smith, John', address: 'john@example.invalid' }), '"Smith, John" <john@example.invalid>');
  assert.equal(formatAddress({ name: 'Display Only' }), 'Display Only:;');
  assert.equal(formatAddress({ address: 'bad\r\nBcc: x@example.invalid' }), null);
  assert.ok(!buildEml({ subject: 'a\r\nBcc: injected@example.invalid', text: 'x' }).toString().includes('\r\nBcc:'));
  const long = buildEml({ subject: 'Alert '.repeat(250), sender: { name: 'N'.repeat(120), address: 'n@example.invalid' }, text: 'x' }).toString();
  assert.ok(long.split('\r\n').every(line => line.length <= 998), 'a header line is over the RFC 5322 limit');
});

test('save-eml writes a complete message that a standard MIME parser reads back', { skip: python ? false : 'Python unavailable' }, async t => {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'outlook-eml-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const pdf = Buffer.alloc(1024 * 1024 + 5, 9);
  const body = '正文第一段\n' + 'x'.repeat(250000) + '\n结尾';
  const service = fakeService({ body, html: '<p>正文</p>',
    attachments: [{ filename: '报告.pdf', mime: 'application/pdf', data: pdf }, { filename: 'notes.txt', data: Buffer.from('hi') }],
    recipients: [{ role: 'to', name: '张三', smtp_address: 'zhang@example.invalid' }, { role: 'cc', name: 'Li, Si', address: 'li@example.invalid' }] });
  const result = await exportEml({ id, out_dir: directory }, service);
  assert.equal(result.complete, true, JSON.stringify(result.errors));
  assert.equal(path.basename(result.path), '季度预算 Q4.eml');
  assert.equal(result.html_body, true);
  assert.equal((await readFile(result.path)).length, result.size_bytes);
  const parsed = parse(result.path);
  assert.equal(parsed.defects, 0);
  assert.equal(parsed.subject, '季度预算 Q4');
  assert.equal(parsed.from, '王五 <wang@example.invalid>');
  assert.equal(parsed.to, '张三 <zhang@example.invalid>');
  assert.equal(parsed.cc, '"Li, Si" <li@example.invalid>');
  assert.equal(parsed.message_id, '<abc@example.invalid>');
  assert.match(parsed.date, /22 Oct 2026 00:59:00 \+0000/);
  assert.equal(parsed.text.replace(/\r\n/g, '\n'), body);
  assert.equal(parsed.html.trim(), '<p>正文</p>');
  assert.deepEqual(parsed.attachments, [
    { filename: '报告.pdf', type: 'application/pdf', sha256: digest(pdf) },
    { filename: 'notes.txt', type: 'application/octet-stream', sha256: digest(Buffer.from('hi')) }
  ]);
  // Headers were requested once; the long body was read in pages.
  const reads = service.calls.filter(call => call.method === 'read');
  assert.equal(reads.filter(call => call.input.headers).length, 1, 'headers are requested once');
  assert.ok(reads.filter(call => call.input.format === 'text').length >= 2);
});

test('a missing body or attachment still saves the file and reports what is missing', async t => {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'outlook-eml-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const service = fakeService({ body: null, html: null, attachments: [{ filename: 'a.bin', data: Buffer.from('x') }], recipients: undefined });
  const original = service.call;
  service.call = async (method, input, options) => {
    if (method === 'read_attachment') throw Object.assign(new Error('not cached'), { code: 'ATTACHMENT_NOT_CACHED' });
    return original(method, input, options);
  };
  const result = await exportEml({ id, out_dir: directory }, service);
  assert.equal(result.complete, false);
  assert.deepEqual(result.errors.map(error => error.code), ['BODY_INCOMPLETE', 'ATTACHMENT_NOT_CACHED']);
  const text = (await readFile(result.path, 'utf8'));
  assert.match(text, /^To: =\?UTF-8\?B\?[^?]+\?=:;/m, 'display-only recipients are kept as names');
});

test('the .eml name keeps the whole subject and its extension', async t => {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'outlook-eml-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const names = [];
  for (const subject of ['Q3/Q4 budget review', 'see folder a\\', '...', '']) {
    const result = await exportEml({ id, out_dir: directory }, fakeService({ body: 'x', html: null, attachments: [], subject }));
    names.push(path.basename(result.path));
  }
  assert.deepEqual(names, ['Q3_Q4 budget review.eml', 'see folder a_.eml', 'message.eml', 'message-2.eml']);
});
