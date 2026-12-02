function invalid(message) {
  throw Object.assign(new Error(message), { code: 'INVALID_ARGUMENT' });
}

function object(value, label) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) invalid(`${label} must be an object.`);
  return value;
}

function firstDefined(...values) {
  return values.find(value => value !== undefined && value !== null);
}

function parseAppleContextArguments(input, platform = process.platform, { budget = true } = {}) {
  const value = object(input, 'context arguments');
  const allowed = new Set([
    'query', 'subject', 'searchField', 'date', 'fromDate', 'toDate', 'sender',
    'hasAttachments', 'cursor', 'inboxOnly', 'mode', 'mailbox', 'account',
    'limit', 'unread', 'contextBudgetChars', 'perMessageChars', 'includeNewContent',
    'preset', 'performance', 'paged', 'includeSubfolders'
  ]);
  for (const key of Object.keys(value)) if (!allowed.has(key)) invalid(`Unknown context argument: ${key}`);
  for (const key of ['query', 'subject', 'sender', 'cursor', 'mailbox', 'account', 'preset']) {
    if (value[key] !== undefined && (typeof value[key] !== 'string' || value[key].length > 2048 || value[key].includes('\0'))) {
      invalid(`${key} must be a string of at most 2048 characters.`);
    }
  }
  for (const key of ['performance', 'includeNewContent']) {
    if (value[key] !== undefined && typeof value[key] !== 'boolean') invalid(`${key} must be a boolean.`);
  }
  if (value.includeSubfolders !== undefined && typeof value.includeSubfolders !== 'boolean') invalid('includeSubfolders must be a boolean.');
  if (value.account !== undefined) invalid('account is not supported by the Outlook cache profile. Use stores and folders to select an Outlook folder.');
  if (value.preset !== undefined) invalid('preset is not supported by the Outlook cache profile. Pass the filters directly.');
  if (value.date !== undefined && (value.fromDate !== undefined || value.toDate !== undefined)) invalid('date cannot be combined with fromDate or toDate.');
  if (value.mode !== undefined && !['metadata', 'context'].includes(value.mode)) invalid('mode must be metadata or context.');
  if (value.searchField !== undefined && !['all', 'subject', 'sender', 'summary'].includes(value.searchField)) invalid('searchField must be all, subject, sender or summary.');
  if (value.inboxOnly !== undefined && typeof value.inboxOnly !== 'boolean') invalid('inboxOnly must be a boolean.');
  if (value.hasAttachments !== undefined && typeof value.hasAttachments !== 'boolean') invalid('hasAttachments must be a boolean.');
  if (value.unread !== undefined && typeof value.unread !== 'boolean') invalid('unread must be a boolean.');
  if (value.limit !== undefined && (!Number.isInteger(value.limit) || value.limit < 1 || value.limit > 100)) invalid('limit must be an integer from 1 to 100.');
  if (value.contextBudgetChars !== undefined && (!Number.isInteger(value.contextBudgetChars) || value.contextBudgetChars < 1000 || value.contextBudgetChars > 100000)) invalid('contextBudgetChars must be an integer from 1000 to 100000.');
  if (value.perMessageChars !== undefined && (!Number.isInteger(value.perMessageChars) || value.perMessageChars < 250 || value.perMessageChars > 4000)) invalid('perMessageChars must be an integer from 250 to 4000.');
  if (value.date !== undefined && !/^\d{4}-\d{2}-\d{2}$/.test(value.date)) invalid('date must be YYYY-MM-DD.');
  if (value.fromDate !== undefined && !/^\d{4}-\d{2}-\d{2}$/.test(value.fromDate)) invalid('fromDate must be YYYY-MM-DD.');
  if (value.toDate !== undefined && !/^\d{4}-\d{2}-\d{2}$/.test(value.toDate)) invalid('toDate must be YYYY-MM-DD.');
  if (value.fromDate && value.toDate && value.fromDate > value.toDate) invalid('fromDate must not be later than toDate.');
  if (platform === 'win32' && value.searchField === 'summary') invalid('searchField=summary is not supported by the Windows Outlook backend.');

  let folder;
  if (value.mailbox !== undefined) {
    if (typeof value.mailbox !== 'string' || !value.mailbox.trim()) invalid('mailbox must be an Outlook folder alias or folder ID.');
    const alias = value.mailbox.trim().toLocaleLowerCase();
    if (['inbox', 'sent', 'all', 'drafts', 'deleted', 'junk', 'outbox'].includes(alias)) folder = alias;
    else if (/^[A-Za-z0-9_-]{8,16000}$/.test(value.mailbox)) folder = value.mailbox;
    else invalid('mailbox must be an Outlook folder alias or folder ID. Arbitrary Apple Mail mailbox paths are not supported.');
  }
  if (value.inboxOnly !== undefined) {
    const expected = value.inboxOnly ? 'inbox' : 'all';
    // Apple Mail permits inboxOnly alongside an explicit Inbox mailbox. For a
    // different mailbox the mailbox itself is the narrower scope, so retain it
    // and let the backend apply that exact folder selection.
    if (folder === undefined || folder === expected) folder ??= expected;
  }
  folder ??= 'inbox';
  const query = value.subject ?? value.query;
  const field = value.subject !== undefined
    ? 'subject'
    : value.searchField === 'summary' ? 'preview' : value.searchField;
  const fromDate = value.date ?? value.fromDate;
  const toDate = value.date ?? value.toDate;
  const includeSubfolders = value.includeSubfolders ?? (value.mailbox === undefined || String(value.mailbox).toLocaleLowerCase() === 'all');
  const mode = value.mode ?? 'context';
  const contextBudgetChars = value.contextBudgetChars ?? 8000;
  const perMessageChars = value.perMessageChars ?? 500;
  const budgetPageLimit = Math.max(1, Math.floor(Math.max(0, contextBudgetChars - 2) / (perMessageChars + 1)));
  const requestedLimit = value.limit ?? (mode === 'context' ? 25 : 100);
  const backendLimit = budget
    ? Math.min(requestedLimit, mode === 'context' ? 25 : 100, budgetPageLimit)
    : (value.limit === undefined ? undefined : mode === 'context' ? Math.min(value.limit, 25) : value.limit);
  return {
    ...(folder === undefined ? {} : { folder }),
    ...(value.cursor === undefined ? {} : { cursor: value.cursor }),
    ...(query === undefined ? {} : { query }),
    ...(field === undefined ? {} : { field }),
    ...(fromDate === undefined ? {} : { from_date: fromDate }),
    ...(toDate === undefined ? {} : { to_date: toDate }),
    ...(value.sender === undefined ? {} : { person: value.sender, person_role: 'sender' }),
    ...(value.hasAttachments === true ? { has_cached_attachments: true } : {}),
    mode,
    ...(backendLimit === undefined ? {} : { limit: backendLimit }),
    ...(value.unread === true ? { unread: true } : {}),
    include_subfolders: includeSubfolders,
    ...(budget ? { text_budget_chars: contextBudgetChars, max_chars: perMessageChars } : {}),
  };
}

function sender(value) {
  if (value == null) return value;
  if (typeof value === 'object' && !Array.isArray(value)) {
    return {
      name: value.name ?? null,
      address: value.address ?? value.smtp_address ?? null
    };
  }
  return value;
}

/**
 * Convert one Outlook cache item to the field names used by Apple Mail's
 * context_bundle. The source item is retained so cache evidence and warning
 * fields stay inspectable by callers that need them.
 */
export function appleContextItem(value = {}, { includeNewContent = true } = {}) {
  const item = object(value, 'context item');
  const result = { ...item };
  const receivedAt = firstDefined(item.received_at, item.receivedAt);
  const sentAt = firstDefined(item.sent_at, item.sentAt);
  const summaryText = firstDefined(item.summaryText, item.preview, item.body_snippet);

  if (item.sender !== undefined) result.sender = sender(item.sender);
  if (receivedAt !== undefined) result.receivedAt = receivedAt;
  if (sentAt !== undefined) result.sentAt = sentAt;
  if (summaryText !== undefined) result.summaryText = summaryText;
  if (item.folder_id !== undefined || item.folder_path !== undefined) {
    result.folder = {
      ...(item.folder_id === undefined ? {} : { id: item.folder_id }),
      ...(item.folder_path === undefined ? {} : { path: item.folder_path })
    };
  }
  if (item.attachment_count !== undefined && result.attachments === undefined) {
    result.attachmentCount = item.attachment_count;
  }
  if (includeNewContent && item.body && result.newContent === undefined && typeof item.body.text === 'string') {
    result.newContent = item.body.text;
  }
  if (!includeNewContent) delete result.newContent;
  return result;
}

function serializedLength(value) {
  return JSON.stringify(value).length;
}

function addIfPresent(target, key, value) {
  if (value !== undefined && value !== null) target[key] = value;
}

function contextItemShape(item, mode, includeNewContent) {
  const source = appleContextItem(item, { includeNewContent });
  const result = {};
  addIfPresent(result, 'id', source.id);
  addIfPresent(result, 'stableId', source.stableId);
  addIfPresent(result, 'subject', source.subject);
  addIfPresent(result, 'sender', source.sender);
  addIfPresent(result, 'receivedAt', source.receivedAt);
  addIfPresent(result, 'unread', source.unread);
  if (mode === 'metadata') {
    addIfPresent(result, 'preview', source.preview ?? source.summaryText);
    addIfPresent(result, 'matchedFields', source.matchedFields ?? source.matched_fields);
  } else {
    addIfPresent(result, 'summaryText', source.summaryText ?? source.preview);
    addIfPresent(result, 'actionItems', source.actionItems ?? source.action_items);
    addIfPresent(result, 'riskSignals', source.riskSignals ?? source.risk_signals);
    if (includeNewContent) addIfPresent(result, 'newContent', source.newContent);
  }
  if (source.attachments !== undefined) {
    result.attachments = source.attachments.map(attachment => ({
      ...(attachment?.filename === undefined ? {} : { filename: attachment.filename }),
      ...(attachment?.index === undefined ? {} : { index: attachment.index }),
      ...(attachment?.size_bytes === undefined ? {} : { size_bytes: attachment.size_bytes })
    }));
  } else if (source.attachmentCount !== undefined) {
    result.attachmentCount = source.attachmentCount;
  } else if (source.attachment_count !== undefined) {
    result.attachmentCount = source.attachment_count;
  }
  if (source.attachment_count > 0 || (Array.isArray(source.attachments) && source.attachments.length > 0)) {
    result.hasAttachments = true;
  }
  return result;
}

function trimLargestString(target) {
  const locations = [
    ['newContent'], ['summaryText'], ['preview'], ['subject'], ['receivedAt'],
    ['sender', 'name'], ['sender', 'address']
  ];
  let selected = null;
  for (const location of locations) {
    let value = target;
    for (const key of location) value = value?.[key];
    if (typeof value === 'string' && value.length > (selected?.value?.length ?? 0)) selected = { location, value };
  }
  if (!selected || !selected.value.length) return false;
  let value = target;
  for (const key of selected.location.slice(0, -1)) value = value[key];
  const key = selected.location.at(-1);
  value[key] = selected.value.slice(0, Math.max(0, Math.floor(selected.value.length * 0.7)));
  return true;
}

function removeOptionalField(target) {
  for (const key of ['newContent', 'attachments', 'actionItems', 'riskSignals', 'matchedFields', 'hasAttachments', 'attachmentCount', 'preview', 'summaryText', 'sender', 'unread', 'receivedAt', 'subject', 'stableId']) {
    if (Object.hasOwn(target, key)) {
      delete target[key];
      return true;
    }
  }
  return false;
}

function budgetContextItem(item, mode, perMessageChars, includeNewContent) {
  const result = contextItemShape(item, mode, includeNewContent);
  const minimal = { ...(result.id === undefined ? {} : { id: result.id }) };
  if (serializedLength(minimal) > perMessageChars) {
    invalid(`perMessageChars=${perMessageChars} is too small for the message ID.`);
  }
  let truncated = false;
  while (serializedLength(result) > perMessageChars) {
    if (trimLargestString(result) || removeOptionalField(result)) truncated = true;
    else break;
  }
  if (serializedLength(result) > perMessageChars) {
    return minimal;
  }
  if (truncated && serializedLength({ ...result, contextTruncated: true }) <= perMessageChars) result.contextTruncated = true;
  return result;
}

function budgetContextResult(result, input = {}) {
  const mode = result.mode ?? input.mode ?? 'context';
  const contextBudgetChars = input.contextBudgetChars ?? 8000;
  const perMessageChars = input.perMessageChars ?? 500;
  const includeNewContent = input.includeNewContent !== false;
  const items = Array.isArray(result.items)
    ? result.items.map(item => budgetContextItem(item, mode, perMessageChars, includeNewContent))
    : [];
  if (serializedLength(items) > contextBudgetChars) {
    invalid(`contextBudgetChars=${contextBudgetChars} is too small for the selected message page.`);
  }
  return {
    ...result,
    items,
    contextBudgetChars,
    perMessageChars,
    contextChars: serializedLength(items),
  };
}

function appliedFilters(input, mapped) {
  const hasMailbox = input.mailbox !== undefined;
  const inboxOnly = input.inboxOnly !== undefined ? input.inboxOnly : !hasMailbox;
  return {
    account: input.account ?? '',
    mailbox: input.mailbox ?? '',
    unread: input.unread ?? false,
    date: input.date ?? '',
    fromDate: input.fromDate ?? '',
    toDate: input.toDate ?? '',
    sender: input.sender ?? '',
    hasAttachments: input.hasAttachments ?? false,
    query: input.query ?? '',
    subject: input.subject ?? '',
    searchField: input.searchField ?? 'all',
    inboxOnly,
    ...(mapped.folder === undefined ? {} : { outlookFolder: mapped.folder })
  };
}

function text(value) {
  return typeof value === 'string' ? value.trim() : '';
}

async function allFolders(call, rootId) {
  const found = [];
  const queue = [{ id: rootId, depth: 0 }];
  const seen = new Set();
  while (queue.length) {
    const current = queue.shift();
    if (!current?.id || seen.has(current.id) || current.depth > 32 || seen.size > 5000) continue;
    seen.add(current.id);
    let offset = 0;
    while (true) {
      const page = await call('folders', { folder: current.id, offset, limit: 200 });
      const rows = Array.isArray(page?.folders) ? page.folders : [];
      for (const row of rows) {
        if (!row?.id || seen.has(row.id)) continue;
        found.push(row);
        queue.push({ id: row.id, depth: current.depth + 1 });
      }
      if (!page?.next_offset || rows.length === 0) break;
      offset = page.next_offset;
    }
  }
  return found;
}

async function storeRoots(call) {
  const result = await call('stores', {});
  return Array.isArray(result?.stores) ? result.stores.filter(store => store?.root_id) : [];
}

function chooseStore(stores, account) {
  const wanted = text(account).toLocaleLowerCase();
  if (!wanted) return null;
  const exact = stores.filter(store => [store.root_id, store.name].some(value => text(value).toLocaleLowerCase() === wanted));
  if (exact.length === 1) return exact[0];
  if (exact.length > 1) invalid(`account is ambiguous. Select one of: ${exact.map(store => store.name || store.root_id).join(', ')}`);
  const partial = stores.filter(store => text(store.name).toLocaleLowerCase().includes(wanted));
  if (partial.length === 1) return partial[0];
  if (partial.length > 1) invalid(`account is ambiguous. Select one of: ${partial.map(store => store.name || store.root_id).join(', ')}`);
  invalid(`account was not found in the verified Outlook stores: ${stores.map(store => store.name || store.root_id).join(', ') || '(none)'}`);
}

function specialFolder(rows, kind) {
  const flag = `is_${kind}`;
  const matches = rows.filter(row => row?.[flag] === true || String(row?.folder_type || '').toLocaleLowerCase().startsWith(kind));
  if (matches.length === 1) return matches[0];
  if (matches.length > 1) invalid(`${kind} mailbox is ambiguous. Use the exact mailbox ID returned by folders.`);
  invalid(`${kind} mailbox is unavailable in the verified Outlook cache.`);
}

function folderMatch(rows, mailbox) {
  const wanted = text(mailbox).toLocaleLowerCase();
  const normalized = value => text(value).replaceAll('\\', '/').replace(/^\/+|\/+$/g, '').toLocaleLowerCase();
  const exact = rows.filter(row => normalized(row.path) === normalized(mailbox));
  if (exact.length === 1) return exact[0];
  if (exact.length > 1) invalid(`mailbox is ambiguous. Select one of: ${exact.map(row => row.path || row.id).join(', ')}`);
  const basename = rows.filter(row => normalized(row.path).split('/').at(-1) === wanted || text(row.name).toLocaleLowerCase() === wanted);
  if (basename.length === 1) return basename[0];
  if (basename.length > 1) invalid(`mailbox is ambiguous. Select one of: ${basename.map(row => row.path || row.id).join(', ')}`);
  const suffix = rows.filter(row => normalized(row.path).endsWith(`/${wanted}`));
  if (suffix.length === 1) return suffix[0];
  if (suffix.length > 1) invalid(`mailbox is ambiguous. Select one of: ${suffix.map(row => row.path || row.id).join(', ')}`);
  invalid(`mailbox was not found in the verified Outlook folders: ${mailbox}`);
}

function combinedCursor(value) {
  if (!value) return { subject: undefined, query: undefined };
  if (typeof value !== 'string' || !value.startsWith('apple-merge-v1.')) invalid('Invalid combined context cursor.');
  try {
    const decoded = JSON.parse(Buffer.from(value.slice('apple-merge-v1.'.length), 'base64url').toString('utf8'));
    if (!decoded || (decoded.subject !== null && typeof decoded.subject !== 'string') ||
        (decoded.query !== null && typeof decoded.query !== 'string') ||
        (decoded.filterSubject !== null && typeof decoded.filterSubject !== 'string') ||
        (decoded.filterQuery !== null && typeof decoded.filterQuery !== 'string') ||
        (decoded.field !== null && typeof decoded.field !== 'string') ||
        (decoded.limit !== null && (!Number.isInteger(decoded.limit) || decoded.limit < 1 || decoded.limit > 100))) throw new Error();
    return {
      subject: decoded.subject ?? undefined,
      query: decoded.query ?? undefined,
      limit: decoded.limit ?? undefined,
      filterSubject: decoded.filterSubject ?? undefined,
      filterQuery: decoded.filterQuery ?? undefined,
      field: decoded.field ?? undefined
    };
  } catch {
    invalid('Invalid combined context cursor.');
  }
}

function encodeCombinedCursor(subject, query, limit, filters = {}) {
  if (!subject && !query) return null;
  return `apple-merge-v1.${Buffer.from(JSON.stringify({
    subject: subject ?? null,
    query: query ?? null,
    limit: limit ?? null,
    filterSubject: filters.subject ?? null,
    filterQuery: filters.query ?? null,
    field: filters.field ?? null
  })).toString('base64url')}`;
}

async function combinedSubjectAndQuery(input, context) {
  const { call, platform = process.platform } = context;
  const cursors = input.cursor?.startsWith?.('apple-merge-v1.')
    ? combinedCursor(input.cursor)
    : { subject: undefined, query: input.cursor, limit: undefined };
  const requestedMode = input.mode ?? 'context';
  const requestedLimit = input.limit ?? cursors.limit ?? (requestedMode === 'context' ? 25 : 100);
  if (input.limit !== undefined && cursors.limit !== undefined && input.limit !== cursors.limit) {
    invalid('limit does not match the combined context cursor. Reuse the original filters.');
  }
  if (cursors.filterSubject !== undefined && cursors.filterSubject !== input.subject) {
    invalid('subject does not match the combined context cursor. Reuse the original filters.');
  }
  if (cursors.filterQuery !== undefined && cursors.filterQuery !== input.query) {
    invalid('query does not match the combined context cursor. Reuse the original filters.');
  }
  if (cursors.field !== undefined && cursors.field !== (input.searchField ?? 'all')) {
    invalid('searchField does not match the combined context cursor. Reuse the original filters.');
  }
  const limit = requestedMode === 'context' ? Math.min(requestedLimit, 25) : requestedLimit;
  const metadataLimit = limit;
  const subjectNeedle = text(input.subject).toLocaleLowerCase();
  const base = { ...input, mode: 'metadata', limit: metadataLimit, subject: undefined };
  let cursor = cursors.query;
  let baseResult;
  let matches = [];
  do {
    baseResult = await appleContext({ ...base, cursor }, context);
    matches = baseResult.items.filter(item => String(item.subject ?? '').toLocaleLowerCase().includes(subjectNeedle));
    cursor = baseResult.nextCursor;
  } while (matches.length === 0 && cursor);
  const pageItems = matches;
  const output = {
    ...baseResult,
    mode: requestedMode,
    bodyExpanded: requestedMode !== 'metadata',
    items: pageItems,
    count: pageItems.length,
    appliedFilters: appliedFilters(input, { folder: baseResult.appliedFilters?.outlookFolder }),
    nextCursor: encodeCombinedCursor(null, cursor, requestedLimit, {
      subject: input.subject,
      query: input.query,
      field: input.searchField ?? 'all'
    }),
    hasMore: Boolean(cursor),
    ...(baseResult.complete === undefined ? {} : { complete: Boolean(baseResult.complete && !cursor) }),
    paginationConsistency: 'local-cache'
  };
  if (requestedMode !== 'context' || !pageItems.length) return budgetContextResult(output, input);
  const bodyResult = await call('messages_bundle', {
    ids: pageItems.map(item => item.id),
    max_chars: input.perMessageChars ?? 4000,
    text_budget_chars: input.contextBudgetChars ?? 60000
  });
  const bodies = new Map((bodyResult?.items ?? []).map(item => [item.id, item]));
  return budgetContextResult({
    ...output,
    items: pageItems.map(item => appleContextItem({ ...item, ...(bodies.get(item.id) ?? {}) }, {
      includeNewContent: input.includeNewContent !== false
    }))
  }, input);
}

async function resolveAppleScope(input, call) {
  const value = object(input, 'context arguments');
  const scope = { ...value };
  const stores = (value.account !== undefined || (value.mailbox !== undefined && !/^(inbox|sent|all|drafts|deleted|junk|outbox)$/i.test(text(value.mailbox))))
    ? await storeRoots(call) : [];
  const store = value.account !== undefined ? chooseStore(stores, value.account) : null;
  const roots = store ? [store] : stores;
  const mailbox = text(value.mailbox);
  const alias = mailbox.toLocaleLowerCase();
  const isOpaqueFolderId = /^[A-Za-z0-9_-]{32,16000}$/.test(mailbox);
  const root = store?.root_id;
  const implicitAccountInbox = Boolean(root && !mailbox && value.inboxOnly !== false);

  if (root && (!mailbox || alias === 'inbox' || alias === 'sent' || alias === 'drafts' || alias === 'deleted' || alias === 'junk' || alias === 'outbox' || alias === 'all')) {
    const rows = await allFolders(call, root);
    if ((!mailbox && value.inboxOnly !== false) || (mailbox && value.inboxOnly !== false && alias === 'inbox')) {
      scope.mailbox = specialFolder(rows, 'inbox').id;
    } else if ((!mailbox && value.inboxOnly === false) || alias === 'all') {
      scope.mailbox = root;
    } else if (['sent', 'drafts', 'deleted', 'junk', 'outbox'].includes(alias)) {
      scope.mailbox = specialFolder(rows, alias).id;
    }
  } else if (mailbox && !['inbox', 'sent', 'all', 'drafts', 'deleted', 'junk', 'outbox'].includes(alias) && !isOpaqueFolderId) {
    const rows = [];
    for (const candidate of roots) rows.push(...await allFolders(call, candidate.root_id));
    scope.mailbox = folderMatch(rows, mailbox).id;
  } else if (root && isOpaqueFolderId && mailbox !== root) {
    const rows = await allFolders(call, root);
    if (!rows.some(row => row.id === mailbox)) {
      invalid(`mailbox ${mailbox} does not belong to account ${value.account}.`);
    }
  } else if (!root && value.account !== undefined) {
    invalid('account was resolved without a usable Outlook store root.');
  }
  if (implicitAccountInbox) scope.includeSubfolders = true;
  delete scope.account;
  return scope;
}

/**
 * Adapt an Outlook context_bundle response to Apple Mail's camelCase result.
 * Snake_case fields are intentionally retained because they carry cache
 * completeness evidence that Apple Mail does not expose under another name.
 */
export function appleContextResult(value = {}, input = {}, mapped = {}) {
  const result = object(value, 'context result');
  const items = Array.isArray(result.items)
    ? result.items.map(item => appleContextItem(item, { includeNewContent: input.includeNewContent !== false }))
    : [];
  const mode = result.mode ?? input.mode ?? 'context';
  const nextCursor = result.nextCursor ?? result.next_cursor ?? null;
  const count = firstDefined(result.count, items.length);
  const sourceCount = firstDefined(result.sourceCount, result.total_matched);
  const contextChars = firstDefined(result.contextChars, result.body_text_chars);
  const bodyExpanded = result.bodyExpanded ?? mode !== 'metadata';
  const contextBudgetChars = firstDefined(result.contextBudgetChars, input.contextBudgetChars, result.text_budget_chars);
  const omittedByBudget = firstDefined(result.omittedByBudget, result.omitted_by_budget);
  const duplicateStubs = firstDefined(result.duplicateStubs, result.duplicate_stubs);
  const missingCount = firstDefined(result.missingCount, result.missing_count);
  const complete = result.complete === undefined ? undefined : Boolean(result.complete);

  return {
    ...result,
    items,
    mode,
    bodyExpanded,
    searchCoverage: result.searchCoverage ?? 'subject-sender-index-summary',
    appliedFilters: result.appliedFilters ?? appliedFilters(input, mapped),
    count,
    ...(sourceCount === undefined ? {} : { sourceCount }),
    ...(contextBudgetChars === undefined ? {} : { contextBudgetChars }),
    ...(contextChars === undefined ? {} : { contextChars }),
    ...(omittedByBudget === undefined ? {} : { omittedByBudget }),
    ...(duplicateStubs === undefined ? {} : { duplicateStubs }),
    ...(missingCount === undefined ? {} : { missingCount }),
    ...(complete === undefined ? {} : { complete }),
    nextCursor,
    hasMore: Boolean(nextCursor),
    paginationConsistency: 'local-cache'
  };
}

/**
 * Execute the Outlook context workflow with Apple Mail's argument contract.
 * The caller supplies the existing Outlook RPC function, keeping this adapter
 * independent of transport and suitable for stdio and Streamable HTTP MCP.
 */
export async function appleContext(args = {}, { call, platform = process.platform } = {}) {
  if (typeof call !== 'function') invalid('appleContext requires a call function.');
  const input = object(args, 'context arguments');
  if (input.query !== undefined && input.subject !== undefined) {
    return combinedSubjectAndQuery(input, { call, platform });
  }
  const scope = await resolveAppleScope(input, call);
  const mapped = parseAppleContextArguments(scope, platform, { budget: true });
  const value = await call('context_bundle', mapped);
  return budgetContextResult(appleContextResult(value, input, mapped), input);
}

/** Metadata list with the original Apple Mail list result shape. */
export async function appleList(args = {}, context = {}) {
  const input = object(args, 'list arguments');
  const { call, platform = process.platform } = context;
  if (typeof call !== 'function') invalid('appleList requires a call function.');
  const scope = await resolveAppleScope({ ...input, mode: 'metadata', inboxOnly: input.inboxOnly ?? false }, call);
  const mapped = parseAppleContextArguments(scope, platform, { budget: false });
  return appleContextResult(await call('context_bundle', mapped), input, mapped);
}

/**
 * Search uses the legacy Apple Mail array result unless `paged=true` or a
 * cursor was supplied. `args` may be the query string for callers that use
 * the older positional helper.
 */
export async function appleSearch(args = {}, context = {}) {
  const input = typeof args === 'string' ? { query: args } : object(args, 'search arguments');
  if (!text(input.query)) invalid('search query is required.');
  const result = await appleList({ ...input, inboxOnly: input.inboxOnly ?? false }, context);
  return input.paged || input.cursor ? result : result.items;
}

export { parseAppleContextArguments, resolveAppleScope };
