import assert from 'node:assert/strict';
import test from 'node:test';
import {
  appleMailMessageBundle,
  appleMailReadToolNames,
  callAppleMailReadTool,
  normalizeAppleMessage
} from '../src/applemail-read.mjs';

function message(id = 'msg_opaque') {
  return {
    id,
    internet_message_id: '<message@example.test>',
    subject: 'Subject',
    sender: { name: 'Alice', address: 'alice@example.test' },
    received_at: '2026-12-01T09:00:00+08:00',
    to: 'Bob <bob@example.test>; Carol <carol@example.test>',
    cc: '',
    body: { text: 'body', available: true },
    attachments: [{ index: 1, filename: 'report.txt', size_bytes: 12 }]
  };
}

test('read compatibility preserves opaque IDs and exposes Apple Mail camelCase fields', async () => {
  const calls = [];
  const result = await callAppleMailReadTool('applemail_read', { id: 'msg_opaque' }, {
    call: async (method, params) => {
      calls.push([method, params]);
      return message();
    }
  });
  assert.equal(calls[0][0], 'read');
  assert.deepEqual(calls[0][1], {
    id: 'msg_opaque', format: 'text', body_offset: 0, max_chars: 20000, headers: true
  });
  assert.equal(result.id, 'msg_opaque');
  assert.equal(result.stableId, 'msg_opaque');
  assert.equal(result.receivedAt, '2026-12-01T09:00:00+08:00');
  assert.deepEqual(result.to, ['Bob <bob@example.test>', 'Carol <carol@example.test>']);
  assert.equal(result.bodyText, 'body');
  assert.equal(result.attachments[0].attachmentId, '1');
  assert.equal(result.messageId, '<message@example.test>');
});

test('accounts and folders map verified Outlook stores without dropping pagination', async () => {
  const calls = [];
  const stores = { backend: 'mac-cache', data_scope: 'verified_account_cache', stores: [
    { name: 'Mailbox A', root_id: 'root-a', readable: true },
    { name: 'Mailbox B', root_id: 'root-b', readable: true }
  ] };
  const result = await callAppleMailReadTool('applemail_folders', {}, {
    call: async (method, params) => {
      calls.push([method, params]);
      if (method === 'stores') return stores;
      if (params.folder === 'root-a' && params.offset === 0) return {
        folders: [{ id: 'folder-a', name: 'Inbox A' }], next_offset: 1
      };
      if (params.folder === 'root-a' && params.offset === 1) return { folders: [{ id: 'folder-a2', path: 'Archive A' }], next_offset: null };
      return { folders: [{ id: 'folder-b', path: 'Inbox B' }], next_offset: null };
    }
  });
  assert.equal(calls.filter(([method]) => method === 'stores').length, 1);
  assert.equal(calls.filter(([method]) => method === 'folders').length, 3);
  assert.deepEqual(result.map(item => item.path), ['Inbox A', 'Archive A', 'Inbox B']);
  assert.equal(result[0].account, 'Mailbox A');
  const accounts = await callAppleMailReadTool('applemail_accounts', {}, {
    call: async method => method === 'stores' ? stores : null
  });
  assert.deepEqual(accounts.map(item => item.name), ['Mailbox A', 'Mailbox B']);
});

test('messages bundle translates shared text budget and reads requested attachment text', async () => {
  const coreCalls = [];
  const workflowCalls = [];
  const result = await callAppleMailReadTool('applemail_messages_bundle', {
    ids: ['msg_opaque'], bodyMaxChars: 500, textBudgetChars: 1000,
    attachmentRequests: [{ id: 'msg_opaque', attachmentId: '1' }], attachmentTextMaxChars: 300
  }, {
    call: async (method, params) => {
      coreCalls.push([method, params]);
      return { items: [message()], count: 1, text_budget_chars: 1000 };
    },
    workflowCall: async (method, params) => {
      workflowCalls.push([method, params]);
      return { available: true, text: 'attachment text', truncated: false };
    }
  });
  assert.deepEqual(coreCalls[0], ['messages_bundle', { ids: ['msg_opaque'], max_chars: 500, text_budget_chars: 1000 }]);
  assert.deepEqual(workflowCalls[0], ['attachment_text', { id: 'msg_opaque', index: 1, max_chars: 300 }]);
  assert.equal(result.items[0].bodyText, 'body');
  assert.equal(result.attachmentTexts[0].attachmentId, '1');
  assert.equal(result.attachmentTexts[0].available, true);
});

test('message bundle can compose a conversation workflow and keeps bounded body output', async () => {
  const calls = [];
  const result = await appleMailMessageBundle(async (method, params) => {
    calls.push([method, params]);
    return { items: [message()], count: 1 };
  }, { id: 'msg_opaque', bodyMaxChars: 700, includeConversation: true }, async (method, params) => {
    calls.push([method, params]);
    return { items: [message('msg_related')], complete: true };
  });
  assert.deepEqual(calls.map(([method]) => method), ['messages_bundle', 'conversation']);
  assert.equal(result.message.id, 'msg_opaque');
  assert.equal(result.conversation.items[0].id, 'msg_related');
  assert.equal(result.attachmentCount, 1);
});

test('attachment text rejects non-index attachment IDs instead of guessing', async () => {
  await assert.rejects(
    callAppleMailReadTool('applemail_attachment_text', { id: 'msg_opaque', attachmentId: 'opaque-id' }, {
      call: async () => ({})
    }),
    error => error.code === 'INVALID_ARGUMENT' && /1-based/.test(error.message)
  );
});

test('unsupported names and malformed IDs fail explicitly', async () => {
  assert.equal(appleMailReadToolNames().includes('applemail_read'), true);
  await assert.rejects(
    callAppleMailReadTool('applemail_current', {}, { call: async () => ({}) }),
    error => error.code === 'UNKNOWN_TOOL'
  );
  assert.deepEqual(normalizeAppleMessage(null), null);
});
