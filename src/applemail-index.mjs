// Apple Mail knowledge/semantic retrieval compatibility over Outlook's local
// cache-derived indexes. The Outlook workflows remain the source of truth for
// integrity, private state and snapshot checks.

import path from 'node:path';
import { runtimeDir } from './runtime.mjs';
import { runKnowledgeWorkflow } from './knowledge-workflow.mjs';
import { runSemanticWorkflow } from './semantic-workflow.mjs';
import { withFullDetail } from './tools.mjs';
import { resolveAppleScope } from './applemail-context.mjs';

const KNOWLEDGE_NAMES = new Set([
  'applemail_knowledge_search', 'applemail_knowledge_status',
  'applemail_knowledge_read', 'applemail_knowledge_source'
]);
const SEMANTIC_NAMES = new Set([
  'applemail_semantic_search', 'applemail_semantic_status', 'applemail_semantic_sync'
]);
const ALL_NAMES = new Set([...KNOWLEDGE_NAMES, ...SEMANTIC_NAMES]);

function fail(code, message) {
  throw Object.assign(new Error(message), { code });
}

function object(value) {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value));
}

function checkObject(value) {
  if (!object(value)) fail('INVALID_ARGUMENT', 'Arguments must be a JSON object');
}

function keys(value, allowed) {
  checkObject(value);
  for (const key of Object.keys(value)) {
    if (!allowed.includes(key)) fail('INVALID_ARGUMENT', `Unsupported Apple Mail index argument: ${key}`);
  }
}

function rejectAccountScope(value) {
  if (value === undefined) return;
  if (!Array.isArray(value) || value.some(item => typeof item !== 'string' || !item.trim())) {
    fail('INVALID_ARGUMENT', 'accountIds must be an array of non-empty strings');
  }
  if (value.length) {
    fail('UNSUPPORTED_SCOPE', 'Outlook local indexes do not expose Apple Mail account IDs. Use Outlook folder IDs or omit accountIds.');
  }
}

function rejectProductScope(value) {
  if (value === undefined || value === '') return;
  if (typeof value !== 'string') fail('INVALID_ARGUMENT', 'productId must be a string');
  fail('UNSUPPORTED_SCOPE', 'Outlook local indexes do not carry Apple Mail product IDs. Omit productId or filter returned evidence locally.');
}

function archiveItem(item) {
  if (!item || typeof item !== 'object') return item;
  const id = item.archive_id ?? item.id;
  return {
    ...item,
    ...(id == null ? {} : { archive_id: id }),
    ...(item.kind === 'attachment'
      ? { file_item_id: item.file_item_id ?? id }
      : { mail_id: item.mail_id ?? id })
  };
}

function archiveResult(result) {
  if (!result || typeof result !== 'object') return result;
  return {
    ...result,
    ...(Array.isArray(result.items) ? { items: result.items.map(archiveItem) } : {}),
    ...(Array.isArray(result.evidence) ? { evidence: result.evidence.map(archiveItem) } : {})
  };
}

function knowledgeOptions(name, args) {
  if (name === 'applemail_knowledge_search') {
    keys(args, ['query', 'kind', 'mode', 'limit', 'accountIds', 'start', 'end', 'subjectContains', 'productId', 'performance']);
    rejectAccountScope(args.accountIds);
    rejectProductScope(args.productId);
    if (typeof args.query !== 'string' || !args.query.trim()) fail('INVALID_ARGUMENT', 'query is required');
    return {
      query: args.query,
      kind: args.kind ?? 'mail',
      mode: args.mode ?? 'hybrid',
      limit: args.limit ?? 10,
      ...(args.start === undefined ? {} : { start: args.start }),
      ...(args.end === undefined ? {} : { end: args.end }),
      ...(args.subjectContains === undefined ? {} : { subjectContains: args.subjectContains }),
      ...(args.performance === undefined ? {} : { performance: args.performance })
    };
  }
  if (name === 'applemail_knowledge_status') {
    keys(args, ['accountIds', 'start', 'end', 'subjectContains', 'productId', 'performance']);
    rejectAccountScope(args.accountIds);
    rejectProductScope(args.productId);
    return {
      ...(args.start === undefined ? {} : { start: args.start }),
      ...(args.end === undefined ? {} : { end: args.end }),
      ...(args.subjectContains === undefined ? {} : { subjectContains: args.subjectContains }),
      ...(args.performance === undefined ? {} : { performance: args.performance })
    };
  }
  if (name === 'applemail_knowledge_read') {
    keys(args, ['id', 'accountIds', 'performance']);
    rejectAccountScope(args.accountIds);
    if (typeof args.id !== 'string' || !args.id.trim()) fail('INVALID_ARGUMENT', 'id is required');
    if (args.performance !== undefined && typeof args.performance !== 'boolean') fail('INVALID_ARGUMENT', 'performance must be boolean');
    return { archive_id: args.id };
  }
  if (name === 'applemail_knowledge_source') {
    keys(args, ['id', 'accountIds', 'limit', 'offset', 'performance']);
    rejectAccountScope(args.accountIds);
    if (typeof args.id !== 'string' || !args.id.trim()) fail('INVALID_ARGUMENT', 'id is required');
    if (args.limit !== undefined && (!Number.isInteger(args.limit) || args.limit < 1 || args.limit > 50)) {
      fail('INVALID_ARGUMENT', 'limit must be between 1 and 50');
    }
    if (args.offset !== undefined && (!Number.isInteger(args.offset) || args.offset < 0)) {
      fail('INVALID_ARGUMENT', 'offset must be a non-negative integer');
    }
    if (args.performance !== undefined && typeof args.performance !== 'boolean') fail('INVALID_ARGUMENT', 'performance must be boolean');
    return { archive_id: args.id };
  }
  return null;
}

function knowledgeStatus(result) {
  const count = Number.isSafeInteger(result?.count) ? result.count : 0;
  return {
    ...result,
    source: 'outlook-local-cache',
    candidateCount: count,
    indexedCount: count,
    unindexedCount: null,
    staleCount: null,
    revokedCount: null,
    isExhaustive: false
  };
}

function semanticStatus(result) {
  return {
    ...result,
    source: 'outlook-local-cache',
    isExhaustive: false,
    attachmentContentIndexed: false
  };
}

function normalizeSemanticItems(result) {
  if (!result || typeof result !== 'object' || !Array.isArray(result.items)) return result;
  return {
    ...result,
    items: result.items.map(item => ({
      ...item,
      ...(item?.id == null ? {} : { stableId: item.stableId ?? item.id }),
      source: item?.source ?? 'outlook-local-cache'
    }))
  };
}

async function semanticOptions(name, args, call) {
  if (name === 'applemail_semantic_status') {
    keys(args, []);
    return {};
  }
  if (name === 'applemail_semantic_search') {
    keys(args, ['query', 'account', 'mailbox', 'fromDate', 'toDate', 'limit', 'performance']);
    if (typeof args.query !== 'string' || !args.query.trim()) fail('INVALID_ARGUMENT', 'query is required');
    if (args.account !== undefined && typeof args.account !== 'string') fail('INVALID_ARGUMENT', 'account must be a string');
    if (args.mailbox !== undefined && typeof args.mailbox !== 'string') fail('INVALID_ARGUMENT', 'mailbox must be a string');
    if (args.performance !== undefined && typeof args.performance !== 'boolean') fail('INVALID_ARGUMENT', 'performance must be boolean');
    let folder = 'all';
    if (args.account?.trim() || args.mailbox?.trim()) {
      const resolved = await resolveAppleScope({
        ...(args.account?.trim() ? { account: args.account.trim() } : {}),
        ...(args.mailbox?.trim() ? { mailbox: args.mailbox.trim() } : {}),
        // Semantic account scope means the whole verified store, not its
        // Inbox. With a mailbox present this also validates ownership.
        inboxOnly: false
      }, call);
      folder = resolved.mailbox ?? folder;
    }
    return {
      query: args.query,
      folder,
      include_subfolders: true,
      ...(args.fromDate === undefined ? {} : { from_date: args.fromDate }),
      ...(args.toDate === undefined ? {} : { to_date: args.toDate }),
      ...(args.limit === undefined ? {} : { limit: args.limit })
    };
  }
  return null;
}

function workflowService(service) {
  checkObject(service);
  if (typeof service.call !== 'function') fail('INVALID_ARGUMENT', 'service.call is required');
  // Knowledge and semantic workflows call the CLI's core mail operations
  // (context_bundle/messages_bundle/stores).  The profile's workflowCall is
  // reserved for dedicated client-side workflows such as conversation and
  // delta_bundle; routing index reads through it could accidentally dispatch a
  // workflow or use the read-parity state pin instead of the CLI service root.
  const call = (method, params = {}, options) => service.call(method, withFullDetail(method, {
    ...params,
    ...(params.backend === undefined ? { backend: 'mac-cache' } : {})
  }), options);
  const coreCall = (method, params = {}, options) => service.call(method, withFullDetail(method, {
    ...params,
    ...(params.backend === undefined ? { backend: 'mac-cache' } : {})
  }), options);
  const stateDir = service.stateDir ?? runtimeDir;
  const knowledgeStateDir = service.knowledgeStateDir ?? path.join(stateDir, 'knowledge');
  const semanticStateDir = service.semanticStateDir ?? path.join(stateDir, 'semantic');
  return { call, coreCall, knowledgeStateDir, semanticStateDir, service };
}

async function knowledgeCall(name, args, context) {
  const params = knowledgeOptions(name, args);
  const action = name.slice('applemail_knowledge_'.length);
  const started = performance.now();
  const result = await runKnowledgeWorkflow(action, params, {
    stateDir: context.knowledgeStateDir,
    call: context.call,
    readState: context.service.readState,
    assertSafePath: context.service.assertSafePath,
    platform: context.service.platform ?? process.platform,
    env: context.service.env ?? process.env
  });
  const withPerformance = value => ({ ...value,
    retrievalBackend: 'outlook-local-archive', idNamespace: 'outlook-local-archive',
    ...(args.performance ? { performance: { elapsedMs: +(performance.now() - started).toFixed(3) } } : {}) });
  if (action === 'status') return withPerformance(knowledgeStatus(result));
  if (action === 'read') {
    const content = result.content;
    const complete = content.available && !content.truncated;
    const item = { ...result.metadata, kind: result.kind, mail_id: result.archive_id,
      body: content.available ? { full: content.text, truncated: content.truncated, total_chars: content.total_chars ?? null } : null,
      body_completeness: complete ? 'complete' : content.available ? 'partial' : 'unknown',
      source: result.source };
    return withPerformance({ kind: result.kind, item, items: [item], total: 1, next_offset: null,
      coverage: { scope_basis: 'outlook_local_archive', coverage_complete: complete }, is_exhaustive: complete });
  }
  if (action === 'source') {
    const limit = args.limit ?? 10;
    const offset = args.offset ?? 0;
    const item = archiveItem(result);
    return withPerformance({
      ...item,
      items: offset === 0 ? [item] : [],
      count: offset === 0 ? 1 : 0,
      total: 1,
      limit,
      offset,
      complete: offset !== 0 || limit >= 1
    });
  }
  return withPerformance({ ...archiveResult(result), total: result.matches, limit: params.limit, offset: 0,
    is_exhaustive: false, coverage: { scope_basis: 'outlook_local_archive', source_enumeration_complete: false,
      candidate_count: result.matches, returned_count: result.items.length, truncated: result.matches > result.items.length } });
}

async function semanticCall(name, args, context) {
  if (name === 'applemail_semantic_sync') {
    keys(args, ['limit', 'waitMs', 'retryUnavailable']);
    // The Outlook workflow creates a bounded local index synchronously. It has
    // no OpenViking task ID or resumable batch state, so pretending that the
    // Apple Mail sync contract is equivalent would hide coverage gaps.
    fail('UNSUPPORTED_OPERATION', 'Outlook semantic sync is bounded by an explicit folder/scope and has no resumable Apple Mail task ID. Use the Outlook semantic sync workflow with folder and scan_limit.');
  }
  const params = await semanticOptions(name, args, context.coreCall);
  const action = name.slice('applemail_semantic_'.length);
  const started = performance.now();
  const result = await runSemanticWorkflow(action, params, {
    call: context.call,
    stateDir: context.semanticStateDir,
    env: context.service.env ?? process.env,
    createAppleProvider: context.service.createAppleProvider,
    fetchImpl: context.service.fetchImpl
  });
  const output = action === 'status' ? semanticStatus(result) : normalizeSemanticItems(semanticStatus(result));
  return args.performance === true
    ? { ...output, performance: { elapsedMs: +(performance.now() - started).toFixed(3) } }
    : output;
}

/** Execute one Apple Mail knowledge or semantic retrieval tool over Outlook. */
export async function appleIndex(name, args = {}, service = {}) {
  const normalized = String(name ?? '').trim().replaceAll('-', '_');
  if (!ALL_NAMES.has(normalized)) fail('UNKNOWN_TOOL', `Unknown Apple Mail index tool: ${name}`);
  checkObject(args);
  const context = workflowService(service);
  if (KNOWLEDGE_NAMES.has(normalized)) return knowledgeCall(normalized, args, context);
  return semanticCall(normalized, args, context);
}

export function appleIndexToolNames() {
  return [...ALL_NAMES];
}
