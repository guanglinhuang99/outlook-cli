// Compatibility calls for the read-only Apple Mail MCP surface.
//
// The Outlook backend keeps its own opaque message and folder IDs. This module
// translates the Apple Mail camelCase arguments to Outlook RPC arguments and
// keeps those IDs unchanged in returned objects so a result can be passed to a
// later read or attachment call. It deliberately does not emulate Mail.app
// writes or invent values that the Outlook cache cannot verify.

import { createHash } from 'node:crypto';
import catalog from './applemail-compat-schema.json' with { type: 'json' };

const supported = new Set(['status', 'doctor', 'accounts', 'folders', 'read', 'message_bundle',
  'messages_bundle', 'attachments', 'attachment_text', 'conversation']);
export const appleMailReadTools = catalog.filter(({ name }) => supported.has(name.slice('applemail_'.length)));
const MAX_BODY_CHARS = 100000;
const MAX_LIMIT = 100;

const readNames = new Set(appleMailReadTools.map(tool => tool.name));

function compatibilityError(message, code = 'UNSUPPORTED_OPERATION') {
  throw Object.assign(new Error(message), { code });
}

function requireCall(call) {
  if (typeof call !== 'function') throw new TypeError('An Outlook RPC call function is required.');
  return call;
}

function asString(value, name) {
  if (typeof value !== 'string' || !value.trim()) compatibilityError(`${name} is required.`, 'INVALID_ARGUMENT');
  return value;
}

function asBodyLimit(value, fallback = 12000) {
  if (value === undefined) return fallback;
  if (!Number.isInteger(value) || value < 1 || value > MAX_BODY_CHARS) compatibilityError('bodyMaxChars must be an integer from 1 to 100000.', 'INVALID_ARGUMENT');
  return value;
}

function recipientList(value) {
  if (Array.isArray(value)) return value;
  if (typeof value !== 'string' || !value.trim()) return [];
  return value.split(';').map(item => item.trim()).filter(Boolean);
}

function normalizeAttachment(item, position = 0) {
  if (!item || typeof item !== 'object') return item;
  const index = Number.isInteger(item.index) ? item.index : position + 1;
  return {
    ...item,
    index, bytes: item.size_bytes ?? null,
    // Apple Mail calls this field attachmentId. Keep the numeric index because
    // Outlook's cache has no independent attachment identifier.
    id: item.id ?? String(index),
    attachmentId: item.attachmentId ?? item.id ?? String(index)
  };
}

export function normalizeAppleMessage(message) {
  if (!message || typeof message !== 'object') return message;
  const body = message.body && typeof message.body === 'object' ? message.body : null;
  const bodyText = message.bodyText ?? body?.text ?? null;
  const attachments = Array.isArray(message.attachments)
    ? message.attachments.map(normalizeAttachment)
    : message.attachments;
  const id = message.id == null ? message.stableId : String(message.id);
  const receivedAt = message.receivedAt ?? message.received_at ?? null;
  const result = {
    ...message,
    mailbox: message.folder_path ?? message.folder ?? null,
    summaryText: message.preview ?? '',
    hasAttachments: message.attachment_count > 0 || attachments?.length > 0 ? true
      : message.attachments_complete === true ? false : null,
    ...(id == null ? {} : { id, stableId: message.stableId ?? id }),
    ...(receivedAt == null ? {} : { receivedAt, received_at: message.received_at ?? receivedAt }),
    ...(bodyText == null ? {} : { bodyText }),
    ...(message.messageId == null && message.internet_message_id != null ? { messageId: message.internet_message_id } : {}),
    ...(message.references == null && Array.isArray(message.related_internet_message_ids)
      ? { references: message.related_internet_message_ids }
      : {}),
    ...(message.to !== undefined ? { to: recipientList(message.to) } : {}),
    ...(message.cc !== undefined ? { cc: recipientList(message.cc) } : {}),
    ...(attachments === undefined ? {} : { attachments })
  };
  return result;
}

function normalizeMessageBundle(result) {
  if (!result || typeof result !== 'object') return result;
  return {
    ...result,
    ...(Array.isArray(result.items) ? { items: result.items.map(normalizeAppleMessage) } : {}),
    ...(Array.isArray(result.attachmentTexts)
      ? { attachmentTexts: result.attachmentTexts.map(item => ({
        ...item,
        ...(item.attachmentId == null && item.index != null ? { attachmentId: String(item.index) } : {})
      })) }
      : {})
  };
}

function normalizeFolder(folder, account) {
  if (!folder || typeof folder !== 'object') return folder;
  return {
    ...folder,
    ...(folder.path == null && folder.name != null ? { path: folder.name } : {}),
    ...(folder.account == null && account != null ? { account } : {})
  };
}

function statusResult(health) {
  const stores = Number.isInteger(health?.store_count) ? health.store_count :
    Array.isArray(health?.stores) ? health.stores.length : undefined;
  return {
    ...(health && typeof health === 'object' ? health : {}),
    app: 'Outlook',
    readOnly: true,
    source: 'outlook-local-cache',
    ...(stores === undefined ? {} : { accountCount: stores })
  };
}

async function storesAsAccounts(call) {
  const result = await call('stores', {});
  const stores = Array.isArray(result?.stores) ? result.stores : [];
  return stores.map(store => ({
    name: store.name ?? null,
    enabled: store.readable !== false,
    rootId: store.root_id ?? null,
    root_id: store.root_id ?? null,
    readable: store.readable ?? null,
    backend: result.backend ?? null,
    data_scope: result.data_scope ?? null
  }));
}

async function listFolders(call, args = {}) {
  const account = args.account;
  if (account !== undefined && typeof account !== 'string') compatibilityError('account must be a string.', 'INVALID_ARGUMENT');
  const storesResult = await call('stores', {});
  const stores = Array.isArray(storesResult?.stores) ? storesResult.stores : [];
  const selected = account
    ? stores.filter(store => String(store.name ?? '').toLocaleLowerCase().includes(account.toLocaleLowerCase()))
    : stores;
  if (account && !selected.length) compatibilityError(`No Outlook store matches account: ${account}`, 'FOLDER_NOT_FOUND');
  const folders = [];
  for (const store of selected) {
    const parents = [store.root_id];
    const visited = new Set();
    for (const parent of parents) {
      if (visited.has(parent)) continue;
      visited.add(parent);
      let offset = 0;
      do {
        const page = await call('folders', { folder: parent, offset, limit: MAX_LIMIT });
        for (const row of page.folders) {
          folders.push(normalizeFolder(row, store.name));
          if (row.child_count > 0) parents.push(row.id);
        }
        if (page.next_offset != null && !(page.next_offset > offset)) throw new Error('Outlook folder pagination stalled');
        offset = page.next_offset;
      } while (offset != null);
    }
  }
  return folders;
}

function bundleItem(row, args) {
  const item = normalizeAppleMessage(row);
  const { body, bodyText, ...metadata } = item;
  const text = bodyText ?? '';
  const cutoff = text.search(/^\s*(?:From: |发件人[:：]|On .+ wrote:|[-]{2,}\s*Original Message|_{5,}|(?:Best |Warm )?Regards[,.]?\s*$|此致\s*$)/im);
  const clean = cutoff >= 0 ? text.slice(0, cutoff).trim() || text : text.trim();
  const duplicateGroupId = createHash('sha256').update(item.messageId || item.id).digest('hex').slice(0, 24);
  const base = { ...metadata, duplicateGroupId };
  if (args.level === 'summary') return base;
  const value = args.bodyMode === 'raw' ? text : clean;
  return { ...base, bodyMode: args.bodyMode ?? 'clean', bodyText: body?.available === false ? null : value,
    bodyTruncated: Boolean(body?.truncated || body?.source_truncated), bodyOriginalChars: body?.total_chars ?? null,
    bodyStatus: body?.status ?? null, newContent: '', newContentSameAsBody: clean === value };
}

async function messageBundle(call, workflowCall, args = {}) {
  const id = asString(args.id, 'id');
  const bodyMaxChars = asBodyLimit(args.bodyMaxChars);
  const result = await call('messages_bundle', { ids: [id], max_chars: bodyMaxChars });
  const item = result.items?.[0] ? bundleItem(result.items[0], args) : null;
  if (!item) compatibilityError(result.errors?.[0]?.code || 'Message unavailable', 'MESSAGE_UNAVAILABLE');
  if (args.includeAttachmentText && args.level !== 'summary') {
    for (const attachment of item.attachments ?? []) {
      try {
        attachment.extractedText = await attachmentText(workflowCall ?? call, {
          id, attachmentId: attachment.attachmentId, maxChars: args.attachmentTextMaxChars
        });
      } catch (error) {
        attachment.extractedText = { available: false, reason: error.message };
      }
    }
  }
  let conversation = null;
  if (args.includeConversation === true) {
    const run = workflowCall ?? call;
    const thread = await run('conversation', { id, folder: 'all', limit: 100, subject_fallback: true, include_body: false });
    conversation = normalizeMessageBundle(thread);
  }
  return {
    message: item,
    conversation,
    attachmentCount: item?.attachment_count ?? item?.attachments?.length ?? 0
  };
}

// Exported separately so the Apple-compatible bundle profile can compose this
// operation with its today/folder/task wrappers without routing through MCP.
export function appleMailMessageBundle(call, args = {}, workflowCall) {
  requireCall(call);
  return messageBundle(call, workflowCall, args);
}

async function messagesBundle(call, workflowCall, args = {}) {
  if (!Array.isArray(args.ids) || args.ids.length < 1 || args.ids.length > 50) {
    compatibilityError('ids must contain 1–50 message IDs.', 'INVALID_ARGUMENT');
  }
  const ids = [...new Set(args.ids)];
  const textBudgetChars = args.textBudgetChars ?? 32000;
  const requests = new Map();
  for (const request of args.attachmentRequests ?? []) {
    if (!ids.includes(request.id) || !/^[1-9]\d*$/.test(request.attachmentId)) {
      compatibilityError('Select an attachment belonging to a requested message.', 'INVALID_ARGUMENT');
    }
    requests.set(request.id + ':' + request.attachmentId, request);
  }
  const share = Math.floor(textBudgetChars / (ids.length + requests.size));
  const maxChars = Math.min(share, asBodyLimit(args.bodyMaxChars, 8000));
  const items = [], errors = [], attachmentTexts = [];
  for (let offset = 0; offset < ids.length; offset += 25) {
    const batch = await call('messages_bundle', {
      ids: ids.slice(offset, offset + 25), max_chars: maxChars, text_budget_chars: textBudgetChars
    });
    items.push(...batch.items.map(row => bundleItem(row, args)));
    errors.push(...(batch.errors ?? []));
  }
  for (const request of requests.values()) {
    try {
      const value = await (workflowCall ?? call)('attachment_text', { id: request.id, index: Number(request.attachmentId),
        max_chars: Math.min(share, asBodyLimit(args.attachmentTextMaxChars)) });
      attachmentTexts.push({ ...value, ...request });
    } catch (error) {
      attachmentTexts.push({ ...request, available: false, reason: error.message });
    }
  }
  return { items, count: items.length, requestedCount: args.ids.length, errors, attachmentTexts, textBudgetChars };
}

export function appleMailMessagesBundle(call, args = {}, workflowCall) {
  requireCall(call);
  return messagesBundle(call, workflowCall, args);
}

async function attachmentText(call, args = {}) {
  const id = asString(args.id, 'id');
  const attachmentId = asString(args.attachmentId, 'attachmentId');
  if (!/^\d+$/.test(attachmentId)) compatibilityError('attachmentId must be the 1-based Outlook attachment index.', 'INVALID_ARGUMENT');
  const maxChars = asBodyLimit(args.maxChars, 12000);
  return call('attachment_text', { id, index: Number(attachmentId), max_chars: maxChars });
}

export function isAppleMailReadTool(name) {
  return readNames.has(String(name).trim().replaceAll('-', '_'));
}

export function appleMailReadToolNames() {
  return appleMailReadTools.map(tool => tool.name);
}

/**
 * Execute a read-only Apple Mail-compatible call against Outlook.
 * `workflowCall` is optional and should be supplied by MCP adapters for
 * conversation and attachment-text workflows. It has the same signature as
 * `call` and may point at the in-process workflow runner.
 */
export async function callAppleMailReadTool(name, args = {}, { call, workflowCall } = {}) {
  requireCall(call);
  const tool = String(name ?? '').trim().replaceAll('-', '_');
  if (!isAppleMailReadTool(tool)) compatibilityError(`Unknown Apple Mail-compatible read tool: ${name}`, 'UNKNOWN_TOOL');
  switch (tool) {
    case 'applemail_status': {
      return statusResult(await call('health', {}));
    }
    case 'applemail_doctor': {
      const health = await call('health', {});
      return { ...statusResult(health), doctor: { backend: health?.backend ?? null, connected: health?.connected ?? false, readOnly: true } };
    }
    case 'applemail_accounts':
      return storesAsAccounts(call);
    case 'applemail_folders':
      return listFolders(call, args);
    case 'applemail_read': {
      const id = asString(args.id, 'id');
      const result = await call('read', {
        id,
        format: args.format ?? 'text',
        body_offset: args.bodyOffset ?? 0,
        max_chars: args.maxChars ?? 20000,
        headers: args.headers ?? true
      });
      return normalizeAppleMessage(result);
    }
    case 'applemail_message_bundle':
      return messageBundle(call, workflowCall, args);
    case 'applemail_messages_bundle':
      return messagesBundle(call, workflowCall, args);
    case 'applemail_attachments': {
      const id = asString(args.id, 'id');
      const result = await call('attachments', { id });
      return result.attachments.map(normalizeAttachment);
    }
    case 'applemail_attachment_text':
      return attachmentText(workflowCall ?? call, args);
    case 'applemail_conversation': {
      const id = asString(args.id, 'id');
      const run = workflowCall ?? call;
      const result = await run('conversation', { id, folder: 'all', limit: 100, subject_fallback: true, include_body: false });
      return normalizeMessageBundle(result);
    }
    default:
      throw new Error(`Unhandled Apple Mail-compatible tool: ${tool}`);
  }
}
