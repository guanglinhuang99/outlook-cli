import test from 'node:test';
import assert from 'node:assert/strict';
import { z } from 'zod';
import { Client, InMemoryTransport } from '@modelcontextprotocol/client';
import {
  appleMailProfileToolNames,
  registerAppleMailProfile,
  searchAppleMailToolCatalog
} from '../src/mcp-applemail-profile.mjs';
import { McpServer } from '@modelcontextprotocol/server';
import { createMcp, toolNamesForPlatform } from '../src/mcp.mjs';
import { runtimeDir } from '../src/runtime.mjs';

const annotations = { readOnlyHint: true, destructiveHint: false, openWorldHint: false };
const contextSchema = z.strictObject({ query: z.string().optional() });
const catalog = [
  { name: 'applemail_read', description: 'Read one message.', inputSchema: z.strictObject({ id: z.string() }) },
  { name: 'applemail_status', description: 'Check status.', inputSchema: z.strictObject({}) }
];

test('Apple Mail profile keeps the three live search-profile names', () => {
  assert.deepEqual(appleMailProfileToolNames(), [
    'applemail_context_bundle', 'applemail_tool_search', 'applemail_tool_call'
  ]);
  assert.equal(searchAppleMailToolCatalog('read', catalog)[0].name, 'applemail_read');
  assert.deepEqual(searchAppleMailToolCatalog('applemail_read', catalog, 6, { includeSchema: true })[0].inputSchema.required, ['id']);
});

test('Apple Mail profile discovers and dispatches through the injected adapters', async t => {
  const server = new McpServer({ name: 'profile-test', version: '1.0.0' });
  const calls = [];
  registerAppleMailProfile(server, {
    context: { inputSchema: contextSchema, call: async args => ({ context: args }) },
    catalog,
    callTool: async (name, args) => { calls.push({ name, args }); return { ok: true }; },
    annotations
  });
  const client = new Client({ name: 'profile-client', version: '1.0.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await server.connect(serverTransport);
  await client.connect(clientTransport);
  t.after(async () => { await client.close(); await server.close(); });
  const list = await client.listTools();
  assert.deepEqual(list.tools.map(tool => tool.name), [
    'applemail_context_bundle', 'applemail_tool_search', 'applemail_tool_call'
  ]);
  const search = await client.callTool({ name: 'applemail_tool_search', arguments: { tool: 'read' } });
  assert.equal(search.structuredContent.matches[0].name, 'applemail_read');
  const exactQuery = await client.callTool({ name: 'applemail_tool_search', arguments: { query: 'read' } });
  assert.deepEqual(exactQuery.structuredContent.matches[0].inputSchema.required, ['id']);
  const call = await client.callTool({ name: 'applemail_tool_call', arguments: { tool: 'read', arguments: { id: 'id-1' } } });
  assert.deepEqual(call.structuredContent, { ok: true });
  assert.deepEqual(calls, [{ name: 'applemail_read', args: { id: 'id-1' } }]);
  const blocked = await client.callTool({ name: 'applemail_tool_call', arguments: { tool: 'tool_search' } });
  assert.equal(blocked.isError, true);
});

test('createMcp search profile uses live Apple names and preserves array results', async t => {
  const call = async (method) => {
    assert.equal(method, 'context_bundle');
    return { items: [{ id: 'message-1', subject: '预算' }], complete: true, next_cursor: null, mode: 'metadata' };
  };
  const server = createMcp(call, { platform: 'darwin', profile: 'search', workflows: { call } });
  const client = new Client({ name: 'profile-sdk-client', version: '1.0.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await server.connect(serverTransport);
  await client.connect(clientTransport);
  t.after(async () => { await client.close(); await server.close(); });
  assert.deepEqual((await client.listTools()).tools.map(tool => tool.name), [
    'applemail_context_bundle', 'applemail_tool_search', 'applemail_tool_call'
  ]);
  const found = await client.callTool({ name: 'applemail_tool_search', arguments: { tool: 'applemail_read' } });
  assert.equal(found.structuredContent.matches[0].name, 'applemail_read');
  const exact = await client.callTool({ name: 'applemail_tool_search', arguments: { tool: 'applemail_knowledge_search' } });
  assert.deepEqual(exact.structuredContent.matches[0].inputSchema.required, ['query']);
  const badArgs = await client.callTool({ name: 'applemail_tool_call', arguments: {
    tool: 'applemail_read', arguments: {}
  } });
  assert.equal(badArgs.isError, true);
  const result = await client.callTool({ name: 'applemail_tool_call', arguments: {
    tool: 'applemail_search', arguments: { query: '预算', paged: false }
  } });
  assert.equal(result.isError, undefined, JSON.stringify(result.content));
  // The SDK normalizes a top-level structured array to { result: [...] },
  // while the wire content remains the original JSON array.
  const wire = JSON.parse(result.content[0].text);
  assert.ok(Array.isArray(wire), `expected wire array, got ${JSON.stringify(wire)}`);
  assert.ok(Array.isArray(result.structuredContent.result));
  assert.equal(result.structuredContent.result[0].id, 'message-1');
});

test('Apple index adapters receive the service root instead of read-parity state', async t => {
  let indexStateDir;
  const call = async method => method === 'context_bundle' ? { items: [], complete: true } : {};
  const server = createMcp(call, {
    platform: 'darwin',
    profile: 'search',
    appleExtra: async (name, args, service) => {
      indexStateDir = service.stateDir;
      return { name, args };
    },
    workflows: { call }
  });
  const client = new Client({ name: 'state-dir-client', version: '1.0.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await server.connect(serverTransport);
  await client.connect(clientTransport);
  t.after(async () => { await client.close(); await server.close(); });
  const result = await client.callTool({ name: 'applemail_tool_call', arguments: {
    tool: 'applemail_knowledge_status', arguments: {}
  } });
  assert.equal(result.isError, undefined, JSON.stringify(result.content));
  assert.equal(indexStateDir, runtimeDir);
  assert.doesNotMatch(indexStateDir, /read-parity/);
});

test('the Apple Mail compatible profile is refused outside macOS', () => {
  const call = async () => ({});
  for (const platform of ['win32', 'linux']) {
    assert.throws(() => createMcp(call, { platform, profile: 'search', workflows: { call } }), { code: 'UNSUPPORTED_PLATFORM' });
    assert.deepEqual(toolNamesForPlatform(platform, 'search'), []);
  }
  assert.deepEqual(toolNamesForPlatform('darwin', 'search'), ['applemail_context_bundle', 'applemail_tool_search', 'applemail_tool_call']);
});
