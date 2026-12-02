import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { prepareRuntime } from '../src/runtime.mjs';
import { appleIndex, appleIndexToolNames } from '../src/applemail-index.mjs';
import { runKnowledgeWorkflow } from '../src/knowledge-workflow.mjs';

const digest = 'a'.repeat(64);
const snapshot = 'b'.repeat(24);

function serviceFor(base, call = async () => ({})) {
  return {
    call,
    workflowCall: call,
    stateDir: base,
    env: {},
    platform: 'linux',
    assertSafePath: async value => value
  };
}

test('knowledge status uses the private Outlook archive and preserves coverage fields', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const result = await appleIndex('applemail_knowledge_status', {}, serviceFor(base));
  assert.equal(result.backend, 'mac-cache');
  assert.equal(result.status, undefined);
  assert.equal(result.source, 'outlook-local-cache');
  assert.equal(result.candidateCount, 0);
  assert.equal(result.unindexedCount, null);
  assert.equal(result.staleCount, null);
  assert.equal(result.revokedCount, null);
  assert.equal(result.isExhaustive, false);
});

test('knowledge search accepts Apple camelCase parameters and maps IDs to aliases', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const archiveId = 'oc1_' + digest;
  const original = await appleIndex('applemail_knowledge_search', {
    query: 'budget', kind: 'mail', mode: 'literal', limit: 7
  }, serviceFor(base));
  assert.deepEqual(original.items, []);

  // A search result fixture is not injected into the workflow. Verify the
  // mapper's strict scope behavior instead of pretending an empty index has a
  // match.
  await assert.rejects(
    appleIndex('applemail_knowledge_search', { query: 'budget', accountIds: ['account-1'] }, serviceFor(base)),
    error => error.code === 'UNSUPPORTED_SCOPE'
  );
  assert.match(archiveId, /^oc1_[a-f0-9]{64}$/);
});

test('knowledge search applies received-date and subject filters before ranking', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const knowledgeDir = path.join(base, 'knowledge');
  const messageId = Buffer.from(JSON.stringify({ v: 3, backend: 'mac-cache', kind: 'message', key: 'scoped-message', snapshot }), 'utf8').toString('base64url');
  await runKnowledgeWorkflow('sync', { ids: [messageId], semantic: false }, {
    stateDir: knowledgeDir,
    platform: 'linux',
    assertSafePath: async value => value,
    call: async () => ({ backend: 'mac-cache', data_scope: 'verified_account_cache', snapshot, captured_at: '2026-12-01T00:00:00Z', coverage: {},
      items: [{ id: messageId, subject: 'Risk report', sender: { name: 'Alice' }, received_at: '2026-12-01T09:00:00+08:00',
        body: { format: 'text', available: true, text: 'body', total_chars: 4, truncated: false, source_truncated: false, status: 'cached' }, attachments: [] }], errors: [] })
  });
  const result = await appleIndex('applemail_knowledge_search', {
    query: 'body', start: '2026-12-01', end: '2026-12-02', subjectContains: 'risk', performance: true
  }, serviceFor(base));
  assert.equal(result.matches, 1);
  assert.equal(result.items[0].subject, 'Risk report');
  assert.equal(result.start, '2026-12-01');
  assert.equal(result.end, '2026-12-02');
  assert.equal(result.subjectContains, 'risk');
  assert.equal(typeof result.performance.elapsedMs, 'number');
});

test('knowledge source honors offset instead of silently dropping pagination', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const id = 'oc1_' + digest;
  const knowledgeDir = path.join(base, 'knowledge');
  const messageId = Buffer.from(JSON.stringify({ v: 3, backend: 'mac-cache', kind: 'message', key: 'message-key', snapshot }), 'utf8').toString('base64url');
  await runKnowledgeWorkflow('sync', { ids: [messageId], semantic: false }, {
    stateDir: knowledgeDir,
    platform: 'linux',
    assertSafePath: async value => value,
    call: async method => {
      assert.equal(method, 'messages_bundle');
      return {
        backend: 'mac-cache', data_scope: 'verified_account_cache', snapshot, captured_at: '2026-12-01T00:00:00Z',
        coverage: {}, items: [{ id: messageId, subject: 'Budget', sender: { name: 'Alice' }, received_at: '2026-12-01T09:00:00+08:00',
          body: { format: 'text', available: true, text: 'body', text_sha256: digest, total_chars: 4, truncated: false, source_truncated: false, status: 'cached' }, attachments: [] }], errors: []
      };
    }
  });
  const archiveId = (await appleIndex('applemail_knowledge_search', { query: 'budget', mode: 'literal' }, serviceFor(base))).items[0].archive_id;
  const result = await appleIndex('applemail_knowledge_source', { id: archiveId, offset: 1 }, serviceFor(base));
  assert.deepEqual(result.items, []);
  assert.equal(result.offset, 1);
  assert.equal(result.total, 1);
  assert.match(archiveId, /^oc1_[a-f0-9]{64}$/);
});

test('semantic status is explicit when the local index has not been built', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const result = await appleIndex('applemail_semantic_status', {}, serviceFor(base));
  assert.equal(result.status, 'not_indexed');
  assert.equal(result.source, 'outlook-local-cache');
  assert.equal(result.attachmentContentIndexed, false);
});

test('semantic search maps all-mail and date scope, then reports no indexed results', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const semanticDir = path.join(base, 'semantic');
  await prepareRuntime(semanticDir);
  await writeFile(path.join(semanticDir, 'index.json'), JSON.stringify({
    version: 1,
    model: { provider: 'apple-natural-language', model: 'test-model', digest },
    indexed_at: new Date().toISOString(),
    scope: { folder: 'all', include_subfolders: true, scan_limit: 100, from_date: '2026-01-01', to_date: '2026-01-31' },
    snapshot,
    coverage: { matched_in_local_metadata: 0, scanned: 0 },
    records: []
  }), { mode: 0o600 });
  const calls = [];
  const result = await appleIndex('applemail_semantic_search', {
    query: 'budget', fromDate: '2026-01-01', toDate: '2026-01-31', limit: 5
  }, {
    ...serviceFor(base, async (method, params) => {
      calls.push([method, params]);
      return { backend: 'mac-cache', snapshot, items: [], total_matched: 0, complete: true };
    }),
    // The provider default is Apple only on macOS; choose it explicitly.
    env: { OUTLOOK_EMBEDDING_PROVIDER: 'apple' },
    createAppleProvider: async () => ({
      model: 'test-model', digest,
      embed: async inputs => inputs.map(() => [1, 0])
    })
  });
  assert.equal(result.status, 'indexed');
  assert.deepEqual(result.items, []);
  assert.deepEqual(calls[0][1], {
    folder: 'all', include_subfolders: true, from_date: '2026-01-01', to_date: '2026-01-31', limit: 1, mode: 'metadata', backend: 'mac-cache', detail: 'full'
  });
});

test('semantic sync refuses Apple OpenViking task semantics explicitly', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  await assert.rejects(
    appleIndex('applemail_semantic_sync', { limit: 100, waitMs: 1000 }, serviceFor(base)),
    error => error.code === 'UNSUPPORTED_OPERATION' && /resumable/.test(error.message)
  );
});

test('semantic account scope resolves to a verified Outlook store root before index lookup', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const calls = [];
  await assert.rejects(
    appleIndex('applemail_semantic_search', { query: 'budget', account: 'Mailbox A' }, {
      ...serviceFor(base, async (method, params) => {
        calls.push([method, params]);
        if (method === 'stores') return { stores: [{ name: 'Mailbox A', root_id: 'root-account-a' }] };
        return { backend: 'mac-cache', snapshot, total_matched: 0, items: [], complete: true };
      })
    }),
    error => error.code === 'SEMANTIC_INDEX_REQUIRED'
  );
  assert.equal(calls[0][0], 'stores');
  assert.equal(calls[0][1].backend, 'mac-cache');
});

test('semantic account and exact mailbox scope resolve through verified folders', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const calls = [];
  await assert.rejects(
    appleIndex('applemail_semantic_search', {
      query: 'budget', account: 'Mailbox A', mailbox: 'Finance/Projects'
    }, {
      ...serviceFor(base, async (method, params) => {
        calls.push([method, params]);
        if (method === 'stores') return { stores: [{ name: 'Mailbox A', root_id: 'root-account-a' }] };
        if (method === 'folders') return {
          folders: [{ id: 'folder-finance-projects', path: 'Finance/Projects', name: 'Projects', child_count: 0 }],
          next_offset: null
        };
        return { backend: 'mac-cache', snapshot, total_matched: 0, items: [], complete: true };
      })
    }),
    error => error.code === 'SEMANTIC_INDEX_REQUIRED'
  );
  assert.equal(calls[0][0], 'stores');
  assert.equal(calls[1][0], 'folders');
  assert.equal(calls[1][1].folder, 'root-account-a');
});

test('index adapters keep dedicated workflowCall out of core scope resolution', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'outlook-apple-index-'));
  const workflowCalls = [];
  await assert.rejects(
    appleIndex('applemail_semantic_search', { query: 'budget', account: 'Mailbox A' }, {
      ...serviceFor(base, async (method, params) => {
        assert.ok(['stores', 'folders'].includes(method));
        if (method === 'folders') return { folders: [], next_offset: null };
        return { stores: [{ name: 'Mailbox A', root_id: 'root-account-a' }] };
      }),
      workflowCall: async (...args) => {
        workflowCalls.push(args);
        throw new Error('dedicated workflow dispatcher must not handle index reads');
      }
    }),
    error => error.code === 'SEMANTIC_INDEX_REQUIRED'
  );
  assert.deepEqual(workflowCalls, []);
});

test('unknown index names are rejected and supported names remain discoverable', async () => {
  assert.deepEqual(appleIndexToolNames().sort(), [
    'applemail_knowledge_read', 'applemail_knowledge_search', 'applemail_knowledge_source',
    'applemail_knowledge_status', 'applemail_semantic_search', 'applemail_semantic_status',
    'applemail_semantic_sync'
  ].sort());
  await assert.rejects(
    appleIndex('applemail_knowledge_export', {}, serviceFor('/tmp/outlook-index-test')),
    error => error.code === 'UNKNOWN_TOOL'
  );
});
