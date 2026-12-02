import assert from 'node:assert/strict';
import test from 'node:test';
import { appleContext, appleContextItem, appleContextResult, appleList, appleSearch } from '../src/applemail-context.mjs';

test('Apple Mail context arguments map to the Outlook bundle without losing filters', async () => {
  let request;
  const result = await appleContext({
    query: '预算',
    searchField: 'summary',
    date: '2026-11-28',
    sender: 'alice@example.com',
    hasAttachments: true,
    inboxOnly: false,
    mode: 'metadata',
    limit: 3,
    cursor: 'opaque-cursor'
  }, {
    platform: 'darwin',
    call: async (method, params) => {
      request = { method, params };
      return {
        mode: 'metadata',
        snapshot: 'snap',
        items: [{
          id: 'message-id',
          subject: '预算',
          sender: { name: 'Alice', address: 'alice@example.com' },
          received_at: '2026-11-28T09:00:00+08:00',
          preview: '预算摘要',
          folder_id: 'folder-id',
          folder_path: 'Inbox/项目'
        }],
        total_matched: 1,
        next_cursor: null,
        complete: true
      };
    }
  });

  assert.equal(request.method, 'context_bundle');
  assert.deepEqual(request.params, {
    folder: 'all',
    cursor: 'opaque-cursor',
    query: '预算',
    field: 'preview',
    from_date: '2026-11-28',
    to_date: '2026-11-28',
    person: 'alice@example.com',
    person_role: 'sender',
    has_cached_attachments: true,
    mode: 'metadata',
    limit: 3,
    include_subfolders: true,
    text_budget_chars: 8000,
    max_chars: 500
  });
  assert.equal(result.nextCursor, null);
  assert.equal(result.sourceCount, 1);
  assert.equal(result.items[0].receivedAt, '2026-11-28T09:00:00+08:00');
  assert.equal(result.items[0].preview, '预算摘要');
});

test('Apple context result preserves explicit cache evidence and camelCase aliases', () => {
  const output = appleContextResult({
    items: [{ id: 'id', body: { text: '正文', available: true }, attachment_count: 2 }],
    total_matched: 4,
    body_text_chars: 2,
    body_complete: false,
    next_cursor: 'next',
    complete: false
  }, { mode: 'context', contextBudgetChars: 1000 }, { folder: 'inbox' });
  assert.equal(output.sourceCount, 4);
  assert.equal(output.contextChars, 2);
  assert.equal(output.nextCursor, 'next');
  assert.equal(output.bodyExpanded, true);
  assert.equal(output.items[0].newContent, '正文');
  assert.equal(output.items[0].attachmentCount, 2);
  assert.equal(output.body_complete, false);
});

test('invalid Apple context callers fail before invoking the Outlook backend', async () => {
  let invoked = false;
  await assert.rejects(() => appleContext({ account: 'work' }, {
    call: async () => { invoked = true; }
  }), /account was not found/);
  assert.equal(invoked, true, 'account resolution may inspect the verified stores before rejecting an unknown account');
  assert.throws(() => appleContextItem([]), /context item must be an object/);
});

test('Apple defaults keep read and attachment false filters as no-op and use context mode', async () => {
  let request;
  const output = await appleContext({ unread: false, hasAttachments: false, includeNewContent: false }, {
    call: async (method, params) => {
      request = { method, params };
      return { items: [{ id: 'id', body: { text: 'private body' } }], complete: true, mode: params.mode };
    }
  });
  assert.equal(request.method, 'context_bundle');
  assert.equal(request.params.mode, 'context');
  assert.equal('unread' in request.params, false);
  assert.equal('has_cached_attachments' in request.params, false);
  assert.equal(output.items[0].newContent, undefined);
});

test('account and nested mailbox resolve through verified Outlook stores and folders', async () => {
  const calls = [];
  const root = 'root-folder-id-1234567890';
  const inbox = 'inbox-folder-id-1234567890';
  const nested = 'nested-folder-id-1234567890';
  const output = await appleContext({ account: 'work', mailbox: 'Inbox/Projects', mode: 'metadata' }, {
    call: async (method, params) => {
      calls.push({ method, params });
      if (method === 'stores') return { stores: [{ name: 'Work', root_id: root }] };
      if (method === 'folders' && params.folder === root) {
        return { folders: [{ id: inbox, name: 'Inbox', path: 'Inbox', is_inbox: true }], next_offset: null };
      }
      if (method === 'folders' && params.folder === inbox) {
        return { folders: [{ id: nested, name: 'Projects', path: 'Inbox/Projects' }], next_offset: null };
      }
      if (method === 'folders' && params.folder === nested) return { folders: [], next_offset: null };
      if (method === 'context_bundle') return { items: [], complete: true, mode: params.mode };
      throw new Error(`unexpected call ${method} ${JSON.stringify(params)}`);
    }
  });
  const contextCall = calls.find(call => call.method === 'context_bundle');
  assert.equal(contextCall.params.folder, nested);
  assert.equal(contextCall.params.mode, 'metadata');
  assert.equal(contextCall.params.include_subfolders, false);
  assert.equal(output.appliedFilters.account, 'work');
});

test('account-only scope resolves its inbox while preserving descendant scope', async () => {
  const root = 'root-folder-id-1234567890';
  const inbox = 'inbox-folder-id-1234567890';
  let request;
  await (await import('../src/applemail-context.mjs')).appleContext({ account: 'Work' }, {
    call: async (method, params) => {
      if (method === 'stores') return { stores: [{ name: 'Work', root_id: root }] };
      if (method === 'folders' && params.folder === root) return { folders: [{ id: inbox, name: 'Inbox', path: 'Inbox', is_inbox: true }], next_offset: null };
      if (method === 'folders' && params.folder === inbox) return { folders: [], next_offset: null };
      request = { method, params };
      return { items: [], complete: true, mode: params.mode };
    }
  });
  assert.equal(request.method, 'context_bundle');
  assert.equal(request.params.folder, inbox);
  assert.equal(request.params.include_subfolders, true);
});

test('search returns Apple legacy array unless paged is requested', async () => {
  const call = async () => ({ items: [{ id: 'id' }], complete: true });
  assert.deepEqual(await appleSearch({ query: '预算' }, { call }), [{ id: 'id' }]);
  const paged = await appleSearch({ query: '预算', paged: true }, { call });
  assert.equal(paged.items.length, 1);
  assert.equal(paged.complete, true);
});

test('subject and query filters combine by scanning one stable metadata cursor', async () => {
  const seen = [];
  const rows = [
    { id: '1', subject: '预算通知', preview: '其他' },
    { id: '2', subject: '合同通知', preview: '预算审批' },
    { id: '3', subject: '预算确认', preview: '预算审批' }
  ];
  const output = await appleContext({
    query: '预算', subject: '确认', searchField: 'summary', mode: 'metadata', limit: 2
  }, { platform: 'darwin', call: async (method, params) => {
    seen.push({ method, params });
    if (method !== 'context_bundle') throw new Error('unexpected method');
    const offset = params.cursor ? Number(Buffer.from(params.cursor, 'base64url').toString('utf8')) : 0;
    const items = rows.slice(offset, offset + params.limit);
    return { items, complete: offset + items.length === rows.length, next_cursor: offset + items.length < rows.length ? Buffer.from(String(offset + items.length)).toString('base64url') : null, mode: params.mode };
  }});
  assert.deepEqual(output.items.map(item => item.id), ['3']);
  assert.equal(seen.every(call => call.params.field === 'preview'), true);
  assert.equal(seen.every(call => call.params.mode === 'metadata'), true);
  assert.deepEqual(seen.filter(call => call.method === 'context_bundle').map(call => call.params.cursor), [undefined, Buffer.from('2').toString('base64url')]);
});

test('combined context returns the first page with matches instead of consuming later pages to fill limit', async () => {
  const calls = [];
  const result = await appleContext({ query: '预算', subject: '确认', searchField: 'summary', mode: 'metadata', limit: 3 }, {
    platform: 'darwin',
    call: async (method, params) => {
      calls.push(params);
      return {
        items: [{ id: '1', subject: '预算确认', preview: '预算' }, { id: '2', subject: '预算确认', preview: '预算' }, { id: '3', subject: '预算确认', preview: '预算' }],
        complete: false,
        next_cursor: 'next',
        mode: params.mode
      };
    }
  });
  assert.deepEqual(result.items.map(item => item.id), ['1', '2', '3']);
  assert.equal(calls.length, 1);
  assert.equal(result.nextCursor?.startsWith('apple-merge-v1.'), true);
});

test('context limits above Outlook context page size continue at 25 instead of rejecting', async () => {
  let request;
  const result = await appleContext({ limit: 26, contextBudgetChars: 100000, perMessageChars: 3000 }, {
    call: async (method, params) => {
      request = { method, params };
      return { items: Array.from({ length: params.limit }, (_, index) => ({ id: String(index) })), complete: false, next_cursor: 'next', mode: params.mode };
    }
  });
  assert.equal(request.params.limit, 25);
  assert.equal(result.items.length, 25);
  assert.equal(result.nextCursor, 'next');
});

test('combined context keeps the requested large page size bound across cursors', async () => {
  const rows = Array.from({ length: 30 }, (_, index) => ({ id: String(index), subject: '匹配', preview: '预算' }));
  const calls = [];
  const call = async (method, params) => {
    calls.push({ method, params });
    const offset = params.cursor ? Number(Buffer.from(params.cursor.slice('workflow-v1|context_bundle||v1.'.length), 'base64url').toString('utf8').split(':').at(-1)) || 0 : 0;
    const items = rows.slice(offset, offset + params.limit);
    return { items, complete: offset + items.length >= rows.length, next_cursor: offset + items.length < rows.length ? `workflow-v1|context_bundle||v1.fake:${offset + items.length}` : null, mode: params.mode };
  };
  const first = await appleContext({ query: '预算', subject: '匹配', limit: 26, mode: 'metadata', contextBudgetChars: 100000, perMessageChars: 3000 }, { call });
  assert.equal(first.items.length, 26);
  assert.ok(first.nextCursor);
  await appleContext({ query: '预算', subject: '匹配', limit: 26, mode: 'metadata', contextBudgetChars: 100000, perMessageChars: 3000, cursor: first.nextCursor }, { call });
  await assert.rejects(() => appleContext({ query: '预算', subject: '其他', limit: 26, mode: 'metadata', contextBudgetChars: 100000, perMessageChars: 3000, cursor: first.nextCursor }, { call }), /subject does not match/);
  const contextCalls = calls.filter(item => item.method === 'context_bundle');
  assert.equal(contextCalls.every(item => item.params.limit === 26 || item.params.limit === 25), true);
  assert.equal(contextCalls.at(-1).params.limit, 26);
});

test('account-scoped opaque mailbox IDs are checked against the selected store', async () => {
  const root = 'root-folder-id-12345678901234567890';
  const foreign = 'foreign-folder-id-12345678901234567890';
  await assert.rejects(() => appleContext({
    account: 'Work', mailbox: foreign, mode: 'metadata'
  }, {
    call: async (method, params) => {
      if (method === 'stores') return { stores: [{ name: 'Work', root_id: root }] };
      if (method === 'folders' && params.folder === root) return { folders: [], next_offset: null };
      throw new Error(`unexpected ${method}`);
    }
  }), /does not belong to account/);
});

test('Apple list and search default to all folders while context defaults to Inbox', async () => {
  const calls = [];
  const call = async (method, params) => {
    calls.push({ method, params });
    return { items: [], complete: true, mode: params.mode };
  };
  await appleList({}, { call });
  await appleSearch({ query: '预算' }, { call });
  await appleContext({}, { call });
  assert.equal(calls[0].params.folder, 'all');
  assert.equal(calls[1].params.folder, 'all');
  assert.equal(calls[2].params.folder, 'inbox');
});

test('context budgets are measured on serialized compact items without changing list/search previews', async () => {
  const long = '正文'.repeat(1000);
  const call = async (method, params) => ({
    mode: params.mode,
    complete: true,
    items: Array.from({ length: params.limit ?? 10 }, (_, index) => ({
      id: `message-${index}`,
      subject: `主题${index}`,
      preview: long,
      received_at: '2026-11-28T09:00:00+08:00',
      sender: { name: 'Alice', address: 'alice@example.com' }
    }))
  });
  const context = await appleContext({ mode: 'metadata', limit: 10, contextBudgetChars: 1000, perMessageChars: 250 }, { call });
  assert.ok(context.items.length < 10);
  assert.ok(context.items.every(item => JSON.stringify(item).length <= 250));
  assert.equal(context.contextChars, JSON.stringify(context.items).length);
  assert.ok(context.contextChars <= 1000);
  const list = await appleList({ limit: 1 }, { call });
  assert.equal(list.items[0].preview, long);
  assert.equal('contextChars' in list, false);
});

test('context rejects a per-message budget that cannot hold the message ID', async () => {
  await assert.rejects(() => appleContext({ mode: 'metadata', perMessageChars: 250, contextBudgetChars: 1000 }, {
    call: async () => ({ items: [{ id: 'x'.repeat(500) }], complete: true, mode: 'metadata' })
  }), /too small for the message ID/);
});
