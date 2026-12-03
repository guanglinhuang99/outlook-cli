import test from 'node:test';
import assert from 'node:assert/strict';
import net from 'node:net';
import { mkdtemp, writeFile, readFile, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { Client, StreamableHTTPClientTransport } from '@modelcontextprotocol/client';
import { isTailnetAddress, tailscaleAddress, loadRemoteToken, startRemote } from '../src/remote.mjs';
import { startService } from '../src/service.mjs';
import { toolNamesForPlatform } from '../src/mcp.mjs';

async function freePort() {
  const reservation = net.createServer();
  await new Promise(resolve => reservation.listen(0, '127.0.0.1', resolve));
  const { port } = reservation.address();
  await new Promise(resolve => reservation.close(resolve));
  return port;
}

test('only the Tailscale address range counts as tailnet', () => {
  for (const address of ['100.64.0.1', '100.91.69.46', '100.127.255.255', '::ffff:100.100.1.1']) assert.equal(isTailnetAddress(address), true, address);
  for (const address of ['100.63.255.255', '100.128.0.1', '10.0.0.5', '192.168.1.2', '127.0.0.1', '0.0.0.0', '100.64.0', 'fd7a:115c:a1e0::1', '', undefined]) {
    assert.equal(isTailnetAddress(address), false, String(address));
  }
});

test('the listener address is the Tailscale interface, never a LAN or loopback address', () => {
  const lan = { family: 'IPv4', internal: false, address: '192.168.1.20' };
  const loopback = { family: 'IPv4', internal: true, address: '127.0.0.1' };
  assert.equal(tailscaleAddress({ Ethernet: [lan], Loopback: [loopback] }), null);
  assert.equal(tailscaleAddress({ Ethernet: [lan], Tailscale: [{ family: 'IPv6', internal: false, address: 'fd7a::1' }, { family: 'IPv4', internal: false, address: '100.91.69.46' }] }), '100.91.69.46');
  assert.equal(tailscaleAddress({ 'Other VPN': [{ family: 'IPv4', internal: false, address: '100.70.0.2' }], Tailscale: [{ family: 'IPv4', internal: false, address: '100.91.69.46' }] }), '100.91.69.46');
});

test('the remote token is created once, kept, and a damaged file is reported', async t => {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'outlook-remote-token-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const target = path.join(directory, 'remote-token.json');
  const first = await loadRemoteToken(target);
  assert.match(first, /^[a-f0-9]{64}$/);
  assert.equal(await loadRemoteToken(target), first);
  assert.equal(JSON.parse(await readFile(target, 'utf8')).token, first);
  await writeFile(target, '{"token":"short"}');
  await assert.rejects(loadRemoteToken(target), { code: 'REMOTE_TOKEN_INVALID' });
});

test('without a Tailscale address the listener waits and never binds elsewhere', async t => {
  let address = '192.168.1.20';
  const remote = startRemote({ port: await freePort(), token: 'a'.repeat(64), handle: () => {}, onReject: () => {}, findAddress: () => address, retryMs: 20 });
  t.after(() => remote.close());
  await delay(60);
  assert.deepEqual(remote.status(), { enabled: true, port: remote.status().port, address: null, listening: false, error: 'TAILSCALE_NOT_CONNECTED' });
  address = null;
  await delay(60);
  assert.equal(remote.status().listening, false);
});

test('remote MCP serves the same tools and refuses wrong tokens, browsers, other paths and non-tailnet peers', async t => {
  const calls = [];
  const bridge = { queue: [], call: async method => { calls.push(method); return { connected: true }; }, close() {} };
  const remoteToken = 'b'.repeat(64);
  const remotePort = await freePort();
  let peerAllowed = true;
  const service = await startService({ bridge, persist: false, listenPort: await freePort(), remotePort, remoteToken,
    // Tests cannot own a Tailscale address; loopback stands in for it here only.
    remoteOptions: { findAddress: () => '127.0.0.1', allowAddress: () => true, allowPeer: () => peerAllowed } });
  t.after(() => service.close());
  for (let i = 0; i < 50 && !service.remote.status().listening; i++) await delay(10);
  assert.equal(service.remote.status().listening, true);
  const url = `http://127.0.0.1:${remotePort}/mcp`;
  const headers = { Authorization: `Bearer ${remoteToken}` };

  const client = new Client({ name: 'remote-test', version: '1.0.0' });
  t.after(() => client.close());
  await client.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers } }));
  assert.deepEqual((await client.listTools()).tools.map(tool => tool.name).sort(), toolNamesForPlatform().sort());
  assert.equal((await client.callTool({ name: 'outlook_health', arguments: {} })).structuredContent.connected, true);

  const init = { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-03-26', capabilities: {}, clientInfo: { name: 'x', version: '1' } } };
  const post = (target, extra) => fetch(target, { method: 'POST', headers: { 'Content-Type': 'application/json', Accept: 'application/json, text/event-stream', ...extra }, body: JSON.stringify(init) });
  const refused = async (response, status, code) => {
    assert.equal(response.status, status);
    assert.equal((await response.json()).error.code, code);
  };
  await refused(await post(url, {}), 403, 'REMOTE_FORBIDDEN');
  await refused(await post(url, { Authorization: `Bearer ${'c'.repeat(64)}` }), 403, 'REMOTE_FORBIDDEN');
  await refused(await post(url, { ...headers, Origin: 'https://example.invalid' }), 403, 'REMOTE_FORBIDDEN');
  await refused(await post(url, { Authorization: `Bearer ${service.token}` }), 403, 'REMOTE_FORBIDDEN');
  await refused(await post(`http://127.0.0.1:${remotePort}/rpc`, headers), 404, 'NOT_FOUND');
  await refused(await fetch(`http://127.0.0.1:${remotePort}/status`, { headers }), 404, 'NOT_FOUND');
  peerAllowed = false;
  await refused(await post(url, headers), 403, 'REMOTE_FORBIDDEN');
  assert.deepEqual(calls, ['health']);
});

test('remote access stays off unless a remote port is configured', async t => {
  const bridge = { queue: [], call: async () => ({}), close() {} };
  const port = await freePort();
  const service = await startService({ bridge, persist: false, listenPort: port });
  t.after(() => service.close());
  assert.equal(service.remote, null);
  const status = await (await fetch(`http://127.0.0.1:${port}/status`, { headers: { Authorization: `Bearer ${service.token}` } })).json();
  assert.deepEqual(status.remote, { enabled: false });
});
