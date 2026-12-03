// MCP access for other machines on the user's Tailscale network.
// The listener binds only to this computer's Tailscale IPv4 address and serves only /mcp.
import http from 'node:http';
import os from 'node:os';
import { randomBytes, timingSafeEqual } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { publishState } from './runtime.mjs';

// Tailscale assigns IPv4 addresses from the shared address space 100.64.0.0/10.
export function isTailnetAddress(address) {
  const ip = String(address ?? '').replace(/^::ffff:/i, '');
  const parts = ip.split('.');
  if (parts.length !== 4 || parts.some(part => !/^\d{1,3}$/.test(part) || Number(part) > 255)) return false;
  return Number(parts[0]) === 100 && (Number(parts[1]) & 0xc0) === 64;
}

export function tailscaleAddress(interfaces = os.networkInterfaces()) {
  const candidates = Object.entries(interfaces).flatMap(([name, entries]) => (entries ?? [])
    .filter(entry => entry.family === 'IPv4' && !entry.internal && isTailnetAddress(entry.address))
    .map(entry => ({ name, address: entry.address })));
  return (candidates.find(item => /tailscale/i.test(item.name)) ?? candidates[0])?.address ?? null;
}

// One token per installation: created on first remote start, kept across restarts and reinstalls.
export async function loadRemoteToken(target) {
  try {
    const { token } = JSON.parse(await readFile(target, 'utf8'));
    if (typeof token === 'string' && /^[a-f0-9]{64}$/.test(token)) return token;
    throw new Error('invalid');
  } catch (error) {
    if (error?.code !== 'ENOENT') {
      throw Object.assign(new Error(`Remote access token file is damaged: ${target}. Delete it and restart the service to create a new token.`), { code: 'REMOTE_TOKEN_INVALID' });
    }
  }
  const token = randomBytes(32).toString('hex');
  await publishState({ token }, target);
  return token;
}

export function authenticateRemote(req, token, allowPeer = isTailnetAddress) {
  // Agents do not send Origin; a browser page on the tailnet must not reach mail.
  if (req.headers.origin !== undefined) return false;
  if (!allowPeer(req.socket.remoteAddress)) return false;
  const actual = Buffer.from(req.headers.authorization ?? '');
  const expected = Buffer.from(`Bearer ${token}`);
  return actual.length === expected.length && timingSafeEqual(actual, expected);
}

// Starts at sign-in can run before Tailscale connects, so keep looking for the address.
export function startRemote({ port, token, handle, findAddress = tailscaleAddress, allowAddress = isTailnetAddress, allowPeer = isTailnetAddress, retryMs = 30000, onReject }) {
  const sockets = new Set();
  const state = { enabled: true, port, address: null, listening: false, error: 'TAILSCALE_NOT_CONNECTED' };
  let server = null;
  let timer = null;
  let closed = false;
  const attempt = () => {
    timer = null;
    if (closed) return;
    const address = findAddress();
    if (!address || !allowAddress(address)) {
      state.error = 'TAILSCALE_NOT_CONNECTED';
      timer = setTimeout(attempt, retryMs);
      return;
    }
    server = http.createServer((req, res) => {
      if (!authenticateRemote(req, token, allowPeer)) return onReject(res, 403, 'REMOTE_FORBIDDEN', 'Remote access needs a Tailscale peer and the remote bearer token');
      if (req.url !== '/mcp') return onReject(res, 404, 'NOT_FOUND', 'Remote access serves only /mcp');
      return handle(req, res);
    });
    server.requestTimeout = 15000;
    server.headersTimeout = 10000;
    server.on('connection', socket => { sockets.add(socket); socket.once('close', () => sockets.delete(socket)); });
    server.once('error', error => {
      Object.assign(state, { address, listening: false, error: error.code === 'EADDRINUSE' ? 'REMOTE_PORT_IN_USE' : 'REMOTE_LISTEN_FAILED' });
      server = null;
      if (!closed) timer = setTimeout(attempt, retryMs);
    });
    server.listen(port, address, () => Object.assign(state, { address, listening: true, error: null }));
  };
  attempt();
  return {
    status: () => ({ ...state }),
    close() {
      closed = true;
      if (timer) clearTimeout(timer);
      server?.close();
      for (const socket of sockets) socket.destroy();
    }
  };
}
