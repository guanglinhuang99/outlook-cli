const WINDOW = 50;
const SEARCH_MS = 30000;
// A later window starts only with enough time left for its reads and final guard check.
const NEXT_WINDOW_MS = 10000;

function mergeStats(total, part) {
  if (!total) return part;
  const merged = { ...part };
  for (const [key, value] of Object.entries(total)) {
    if (typeof value === 'number' && typeof part[key] === 'number') merged[key] = value + part[key];
    else if (typeof value === 'boolean' && typeof part[key] === 'boolean') merged[key] = key === 'complete' ? value && part[key] : value || part[key];
  }
  return merged;
}

// One body-search call keeps scanning windows of 50 candidates until it has `limit`
// results, reaches `scan_limit`, the folder ends, or the 30 s budget runs low. This is
// the same as the caller following next_offset itself, without the empty pages.
export async function searchWindowsFulltext(bridge, params, index, options = {}) {
  if (!String(params.query ?? '').trim()) return bridge.call('search', { ...params, search_body: false });
  const deadline = Date.now() + SEARCH_MS;
  const limit = params.limit ?? 25;
  const scanLimit = params.scan_limit ?? 500;
  const messages = [];
  let offset = params.offset ?? 0;
  let applied = 0;
  let result;
  while (true) {
    let page;
    try {
      page = await searchWindow(bridge, {
        ...params, offset, limit: limit - messages.length, scan_limit: Math.min(WINDOW, scanLimit - applied)
      }, index, options, deadline);
    } catch (error) {
      // A later window that fails keeps what earlier windows found; the caller resumes
      // at its start and meets the error there if it persists.
      if (!result) throw error;
      result = { ...result, next_offset: offset, complete: false };
      break;
    }
    // A later window that must be retried is dropped; the caller resumes at its start.
    if (page.retry_required && result) {
      result = { ...result, next_offset: offset, complete: false };
      break;
    }
    messages.push(...page.messages);
    applied += page.scan_limit_applied;
    result = result ? {
      ...page, scanned: (result.scanned ?? 0) + (page.scanned ?? 0),
      body_search_incomplete: result.body_search_incomplete || page.body_search_incomplete,
      person_search_incomplete: result.person_search_incomplete || page.person_search_incomplete,
      ...(result.warnings || page.warnings ? { warnings: [...(result.warnings ?? []), ...(page.warnings ?? [])]
        .filter((item, i, all) => all.findIndex(other => other?.code === item?.code) === i) } : {}),
      fulltext: mergeStats(result.fulltext, page.fulltext)
    } : page;
    if (page.retry_required || page.next_offset === null || page.next_offset <= offset || messages.length >= limit || applied >= scanLimit
        || deadline - Date.now() < NEXT_WINDOW_MS) break;
    offset = page.next_offset;
  }
  return { ...result, messages, scan_limit_applied: applied };
}

// Shared orchestration; each adapter supplies fresh, filtered metadata before
// the private index is consulted. Mailbox offsets are live, not snapshots.
async function searchWindow(bridge, params, index, { inlineColdRead = false, directScan = false, deferredIndex = false }, searchDeadline) {
  const deadline = Math.min(Date.now() + SEARCH_MS, searchDeadline);
  // Leave five seconds for the final source guard check even when building
  // the index consumes its entire allowance.
  const indexDeadline = deadline - 5000;
  const remaining = () => Math.max(1, deadline - Date.now());
  // A new COM cache starts with a memory-only scan. On the next query,
  // private cache preparation overlaps the fresh candidate scan; no body is
  // persisted before preparation succeeds. All preparation stays timed.
  const directBudget = directScan ? index.directReadBudget() : inlineColdRead && deferredIndex ? await index.beginDirectRead?.() : null;
  const deferredReady = inlineColdRead && !directBudget && deferredIndex ? index.prepareDeferredCache?.() : null;
  const cold = inlineColdRead && !directBudget && !deferredReady && index.beginColdRead ? await index.beginColdRead() : null;
  const coldBudget = directBudget ?? cold?.budget ?? (inlineColdRead && !index.beginColdRead ? await index.prepareColdRead?.() : null);
  const [page] = await Promise.all([bridge.call('fulltext_candidates', {
    ...params, limit: WINDOW, scan_limit: params.scan_limit, defer_metadata: true,
    ...(coldBudget ? { inline_body_budget: { ...coldBudget, budget_ms: Math.max(1, indexDeadline - Date.now() - 100) } } : {}),
    ...(directBudget ? { direct_scan: true, ...(directScan ? { direct_match_query: String(params.query).toLowerCase() } : {}) } : {})
  }, { timeoutMs: Math.max(1, indexDeadline - Date.now()) }), deferredReady ?? cold?.ready]);
  const candidates = page.messages.map(item => ({
    id: item.id, signature: item._fulltext_signature ?? null, guard: item._fulltext_guard ?? null
  }));
  let inlineBodies;
  if (coldBudget && page.inline_bodies !== undefined) {
    const ids = new Set(candidates.map(item => item.id));
    if (!Array.isArray(page.inline_bodies) || page.inline_bodies.length !== candidates.length
        || page.inline_bodies.some(item => !item || !ids.delete(item.id))) {
      throw Object.assign(new Error('Invalid inline body batch; retry the search'), { code: 'FULLTEXT_SOURCE_CHANGED' });
    }
    inlineBodies = new Map(page.inline_bodies.map(item => [item.id, item]));
  }
  if (directBudget && !inlineBodies) {
    throw Object.assign(new Error('Direct scan body batch is unavailable; retry the search'), { code: 'FULLTEXT_SOURCE_CHANGED' });
  }
  const direct = Boolean(directBudget);
  if (direct) {
    const proof = page.validation?.candidates;
    if (!Array.isArray(proof) || proof.length !== candidates.length || candidates.some((c, i) =>
      proof[i]?.id !== c.id || (proof[i]?.signature ?? null) !== c.signature || (proof[i]?.guard ?? null) !== c.guard)) {
      throw Object.assign(new Error('Direct scan has no matching source proof; retry the search'), { code: 'FULLTEXT_SOURCE_CHANGED' });
    }
  }
  const staged = direct ? new Map() : index.takeDeferredBodies?.(candidates) ?? new Map();
  let stagedReused = 0;
  const evaluated = direct ? index.evaluateDirect(candidates, inlineBodies, { query: params.query ?? '', deadline: indexDeadline, retainBodies: !directScan }) : await index.evaluate(candidates, {
    query: params.query ?? '', deadline: indexDeadline,
    loadBodies: inlineBodies ? async missing => missing.map(item => inlineBodies.get(item.id))
      : page.fulltext_capabilities?.batch_read ? async (missing, timeoutMs, maxBytes, maxBodyBytes) => {
      const toRead = missing.filter(item => !staged.has(item.id));
      stagedReused += missing.length - toRead.length;
      const result = toRead.length ? await bridge.call('fulltext_read_batch', {
        folder: page.folder_id ?? params.folder, candidates: toRead,
        budget_ms: Math.max(1, Math.min(30000, timeoutMs - 100)),
        max_bytes: Math.min(maxBytes, 128 * 1024 * 1024), max_body_bytes: Math.min(maxBodyBytes, 128 * 1024 * 1024)
      }, { timeoutMs: Math.min(timeoutMs, remaining()) }) : { bodies: [] };
      return [...missing.filter(item => staged.has(item.id)).map(item => staged.get(item.id)), ...result.bodies];
    } : undefined,
    loadBody: (candidate, timeoutMs) => {
      if (staged.has(candidate.id)) { stagedReused++; return staged.get(candidate.id); }
      return bridge.call('fulltext_read', {
      id: candidate.id, folder: page.folder_id ?? params.folder,
      signature: candidate.signature, guard: candidate.guard, validation: page.validation
      }, { timeoutMs: Math.min(timeoutMs, remaining()) });
    }
  });
  if (!direct && stagedReused) evaluated.fulltext.staged_reused = stagedReused;
  const query = String(params.query ?? '').toLowerCase();
  const matches = [];
  let next = page.next_offset;
  for (const item of page.messages) {
    const metadataMatch = !query || [item.subject, item.sender?.name, item.sender?.address, item.sender?.smtp_address]
      .some(value => String(value ?? '').toLowerCase().includes(query));
    if (!metadataMatch && !evaluated.hits.has(item.id)) continue;
    const { _fulltext_signature, _fulltext_offset, _fulltext_guard, ...metadata } = item;
    if (evaluated.hits.has(item.id)) metadata.body_snippet = evaluated.hits.get(item.id);
    matches.push(metadata);
    if (matches.length >= (params.limit ?? 25)) {
      // Remaining candidates may also match. Resume after this actual item,
      // not after the entire indexed window.
      if (item !== page.messages.at(-1)) next = _fulltext_offset;
      break;
    }
  }
  // Validate every candidate, including non-hits, against its original guard.
  // COM can fill expensive attachment counts only for actual results here.
  if (page.validation) {
    const deferred = page.fulltext_capabilities?.deferred_metadata;
    const validated = await bridge.call('fulltext_validate', {
      folder: page.folder_id ?? params.folder, validation: page.validation,
      ...(deferred ? { metadata_ids: matches.map(item => item.id) } : {})
    }, { timeoutMs: remaining() });
    if (direct && validated.valid !== true) {
      throw Object.assign(new Error('Direct scan source validation failed; retry the search'), { code: 'FULLTEXT_SOURCE_CHANGED' });
    }
    if (deferred) {
      const metadata = new Map((validated.metadata ?? []).map(item => [item.id, item]));
      for (const item of matches) {
        const count = metadata.get(item.id)?.attachment_count;
        if (!Number.isSafeInteger(count) || count < 0) {
          throw Object.assign(new Error('Validated result metadata is unavailable; retry the search'), { code: 'FULLTEXT_SOURCE_CHANGED' });
        }
        item.attachment_count = count;
      }
    }
  }
  if (direct && !directScan) index.stageValidatedBodies(evaluated.accepted);
  const retry = evaluated.retry_required;
  const { validation, folder_id, fulltext_capabilities, inline_bodies, ...publicPage } = page;
  return {
    ...publicPage, messages: matches, scan_limit_applied: params.scan_limit,
    next_offset: retry ? (params.offset ?? 0) : next,
    complete: !retry && next === null,
    body_search_incomplete: evaluated.body_search_incomplete,
    retry_required: retry, fulltext: evaluated.fulltext,
    date_basis: 'received_at'
  };
}
