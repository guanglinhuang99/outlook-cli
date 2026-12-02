import { z } from 'zod';

// Keep the three-entry-point shape of the live Apple Mail search profile so an
// existing agent can switch transports without learning Outlook's protocol.
export const APPLEMAIL_PROFILE_TOOLS = Object.freeze([
  'applemail_context_bundle',
  'applemail_tool_search',
  'applemail_tool_call'
]);

const anyObject = z.record(z.string(), z.unknown());

// This mirrors the live Apple Mail context_bundle contract.  The adapter
// remains responsible for semantic validation and Outlook field mapping.
export const appleMailContextSchema = z.strictObject({
  query: z.string().optional(),
  subject: z.string().optional(),
  searchField: z.enum(['all', 'subject', 'sender', 'summary']).optional(),
  date: z.string().optional(),
  fromDate: z.string().optional(),
  toDate: z.string().optional(),
  sender: z.string().optional(),
  hasAttachments: z.boolean().optional(),
  cursor: z.string().optional(),
  inboxOnly: z.boolean().optional(),
  performance: z.boolean().optional(),
  mode: z.enum(['metadata', 'context']).optional(),
  preset: z.string().optional(),
  account: z.string().optional(),
  mailbox: z.string().optional(),
  limit: z.number().int().min(1).max(100).optional(),
  unread: z.boolean().optional(),
  contextBudgetChars: z.number().int().min(1000).max(100000).optional(),
  perMessageChars: z.number().int().min(250).max(4000).optional(),
  includeNewContent: z.boolean().optional()
});

export const appleMailToolSearchSchema = z.strictObject({
  query: z.string().optional(),
  tool: z.string().optional(),
  includeSchema: z.boolean().default(false),
  limit: z.number().int().min(1).max(10).default(6)
}).refine(value => value.query !== undefined || value.tool !== undefined, {
  message: 'tool search query is required.'
});

export const appleMailToolCallSchema = z.strictObject({
  tool: z.string().min(1),
  arguments: anyObject.default({})
});

function invalid(message) {
  throw Object.assign(new Error(message), { code: 'INVALID_ARGUMENT' });
}

function canonicalToolName(value) {
  if (typeof value !== 'string' || !value.trim()) invalid('tool is required.');
  const name = value.trim().replaceAll('-', '_');
  return name.startsWith('applemail_') ? name : `applemail_${name}`;
}

function jsonSchema(schema) {
  if (!schema) return { type: 'object', properties: {}, additionalProperties: false };
  return schema?._zod ? z.toJSONSchema(schema) : schema;
}

function entryFor(entries, name) {
  const canonical = canonicalToolName(name);
  const entry = entries.find(candidate => candidate.name === canonical);
  if (!entry) invalid(`Unknown MCP tool: ${name}`);
  return { name: canonical, description: String(entry.description ?? ''), inputSchema: jsonSchema(entry.inputSchema) };
}

function validateArguments(entry, value) {
  const schema = z.fromJSONSchema(jsonSchema(entry.inputSchema));
  const parsed = schema.safeParse(value);
  if (!parsed.success) {
    const message = parsed.error.issues.map(issue => `${issue.path.join('.') || 'arguments'}: ${issue.message}`).join('; ');
    invalid(message);
  }
  return parsed.data;
}

/** Search a catalog supplied by Outlook's Apple Mail compatibility adapters. */
export function searchAppleMailToolCatalog(query, entries, limit = 6, { includeSchema = false } = {}) {
  const normalized = String(query ?? '').trim().toLocaleLowerCase().replaceAll('-', '_');
  if (!normalized) invalid('tool search query is required.');
  const records = entries.map(entry => ({
    name: canonicalToolName(entry.name),
    description: String(entry.description ?? ''),
    ...(includeSchema ? { inputSchema: jsonSchema(entry.inputSchema) } : {})
  }));
  const exactName = canonicalToolName(normalized);
  const exact = records.find(entry => entry.name.toLocaleLowerCase() === exactName);
  if (exact) {
    // The live Apple Mail server returns the complete schema for an exact
    // query even when includeSchema was omitted.
    const source = entries.find(entry => canonicalToolName(entry.name) === exact.name);
    return [{ ...exact, inputSchema: jsonSchema(source?.inputSchema) }];
  }
  const terms = normalized.split(/\s+/).filter(Boolean);
  const max = Math.max(1, Math.min(Number(limit) || 6, 10));
  return records.map(tool => {
    const name = tool.name.toLocaleLowerCase();
    const description = tool.description.toLocaleLowerCase();
    let score = 0;
    for (const term of terms) {
      if (name === term || name === `applemail_${term}`) score += 20;
      if (name.includes(term)) score += 8;
      if (description.includes(term)) score += 3;
    }
    return { tool, score };
  }).filter(row => row.score > 0)
    .sort((left, right) => right.score - left.score || left.tool.name.localeCompare(right.tool.name))
    .slice(0, max)
    .map(row => row.tool);
}

export function appleMailProfileToolNames() {
  return [...APPLEMAIL_PROFILE_TOOLS];
}

export function appleMailReply(value, withNextSteps = value => value) {
  const data = withNextSteps(value);
  return { content: [{ type: 'text', text: JSON.stringify(data) }], structuredContent: data };
}

export function appleMailFailure(error, errorBody = defaultErrorBody) {
  return {
    isError: true,
    content: [{ type: 'text', text: JSON.stringify({ error: errorBody(error, 'OUTLOOK_ERROR') }) }]
  };
}

function defaultErrorBody(error, fallback) {
  return { code: error?.code ?? fallback, message: error?.message ?? String(error) };
}

/**
 * Register the live Apple Mail search-profile tools on an McpServer.
 *
 * The adapters own Outlook-to-Apple argument/result translation. `context` is
 * `{description, inputSchema, call}` and `catalog` is either an array of
 * `{name, description, inputSchema}` records or a function returning one.
 * `callTool` receives a canonical `applemail_*` name and its argument object.
 */
export function registerAppleMailProfile(server, {
  context,
  catalog = [],
  callTool,
  annotations,
  reply = appleMailReply,
  failure = appleMailFailure
} = {}) {
  if (!context || typeof context.call !== 'function') {
    throw new TypeError('Apple Mail context adapter must provide call.');
  }
  if (typeof callTool !== 'function') throw new TypeError('Apple Mail tool adapter must provide callTool.');
  const entries = () => {
    const value = typeof catalog === 'function' ? catalog() : catalog;
    if (!Array.isArray(value)) throw new TypeError('Apple Mail tool catalog must be an array.');
    return value;
  };
  const describe = context.description ?? 'Find mail by query, dates and folder. Compatible with Apple Mail context_bundle.';

  server.registerTool('applemail_context_bundle', {
    description: describe,
    inputSchema: context.inputSchema ?? appleMailContextSchema,
    ...(annotations ? { annotations } : {})
  }, async args => {
    try { return reply(await context.call(args)); }
    catch (error) { return failure(error); }
  });

  server.registerTool('applemail_tool_search', {
    description: 'Discover mail and read-only calendar/schedule capabilities. Exact names return one full schema immediately. Broad searches return compact matches.',
    inputSchema: appleMailToolSearchSchema,
    ...(annotations ? { annotations } : {})
  }, async args => {
    try {
      const value = appleMailToolSearchSchema.parse(args);
      const records = entries();
      if (value.tool !== undefined) return reply({ matches: [entryFor(records, value.tool)] });
      return reply({ matches: searchAppleMailToolCatalog(value.query, records, value.limit, { includeSchema: value.includeSchema }) });
    } catch (error) { return failure(error); }
  });

  server.registerTool('applemail_tool_call', {
    description: 'Execute one read-only mail capability discovered with applemail_tool_search.',
    inputSchema: appleMailToolCallSchema,
    ...(annotations ? { annotations } : {})
  }, async args => {
    try {
      const value = appleMailToolCallSchema.parse(args);
      const tool = canonicalToolName(value.tool);
      if (tool === 'applemail_tool_search' || tool === 'applemail_tool_call') invalid('meta tools cannot be invoked through applemail_tool_call.');
      const validated = validateArguments(entryFor(entries(), tool), value.arguments);
      return reply(await callTool(tool, validated));
    } catch (error) { return failure(error); }
  });

  return server;
}

export { canonicalToolName };
