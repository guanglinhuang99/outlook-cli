#!/usr/bin/env node
import { spawn } from 'node:child_process';
import { constants } from 'node:fs';
import { open, stat, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs } from 'node:util';
import { setTimeout as delay } from 'node:timers/promises';
import { openRuntimeLog, prepareRuntime, runtimeDir, root, statePath, readState, request, call, port, remoteTokenPath } from '../src/runtime.mjs';
import { assertSafeMacPath } from '../src/mac-paths.mjs';
import { validateCall, definitions, isBundleWorkflow, withFullDetail } from '../src/tools.mjs';
import { nodeVersionError } from '../src/node-version.mjs';
import { errorBody, withNextSteps } from '../src/error-hints.mjs';

// Agents read piped output, where indentation only costs tokens; terminals stay readable.
const print = value => process.stdout.write(JSON.stringify(withNextSteps(value), null, process.stdout.isTTY ? 2 : 0) + '\n');
const inputLimit = 4 * 1024 * 1024 + 32768;
const oversizedInput = () => new Error(`Workflow JSON exceeds ${inputLimit} bytes`);

async function readWorkflowInput(file) {
  const chunks = [];
  let size = 0;
  const handle = file === '-' ? null : await open(file, constants.O_RDONLY | (constants.O_NONBLOCK ?? 0));
  try {
    if (handle) {
      const info = await handle.stat();
      if (!info.isFile()) throw new Error('--json-file requires a regular file or -');
      if (info.size > inputLimit) throw oversizedInput();
    }
    const input = handle ? handle.createReadStream({ autoClose: false }) : process.stdin;
    for await (const chunk of input) {
      size += chunk.length;
      if (size > inputLimit) throw oversizedInput();
      chunks.push(chunk);
    }
    return Buffer.concat(chunks).toString('utf8');
  } finally {
    if (handle) await handle.close();
  }
}

async function workflowArguments(args) {
  const { values } = parseArgs({ args, options: { json: { type: 'string' }, 'json-file': { type: 'string' } },
    strict: true, allowPositionals: false });
  if (values.json !== undefined && values['json-file'] !== undefined) {
    throw new Error('--json and --json-file are mutually exclusive');
  }
  const source = values['json-file'] !== undefined ? await readWorkflowInput(values['json-file']) : (values.json ?? '{}');
  if (Buffer.byteLength(source) > inputLimit) throw oversizedInput();
  let params;
  try { params = JSON.parse(source); }
  catch { throw Object.assign(new Error('--json/--json-file must be a valid JSON object'), { code: 'INVALID_ARGUMENT' }); }
  if (!params || typeof params !== 'object' || Array.isArray(params)) {
    throw Object.assign(new Error('--json/--json-file must be a valid JSON object'), { code: 'INVALID_ARGUMENT' });
  }
  return params;
}

async function attachmentCommand(command, args) {
  const options = { id: { type: 'string' }, backend: { type: 'string' } };
  if (command === 'download-all' || command === 'save-eml') options['out-dir'] = { type: 'string' };
  else {
    options.index = { type: 'string' };
    options['max-chars'] = { type: 'string' };
  }
  const { values } = parseArgs({ args, options, strict: true, allowPositionals: false });
  const { id, backend } = validateCall('attachments', { id: values.id, backend: values.backend });
  const workflows = await import('../src/attachment-workflows.mjs');
  const service = { call: callFull, readState: readStateStarting };
  if (command === 'download-all') {
    if (!values['out-dir']) throw new Error('download-all requires --out-dir');
    return workflows.downloadAllAttachments({ id, backend, out_dir: values['out-dir'] }, service);
  }
  if (command === 'save-eml') {
    if (!values['out-dir']) throw new Error('save-eml requires --out-dir');
    return workflows.exportEml({ id, backend, out_dir: values['out-dir'] }, service);
  }
  const { index } = validateCall('read_attachment', { id, backend, index: Number(values.index) });
  const maximum = values['max-chars'] === undefined ? {} : { max_chars: Number(values['max-chars']) };
  return workflows.readAttachmentText({ id, backend, index, ...maximum }, service);
}

function sameDownloadState(left, right) {
  const leftRoots = left.protected_mail_roots;
  const rightRoots = right.protected_mail_roots;
  return left.port === right.port
    && left.token === right.token
    && ((leftRoots === undefined && rightRoots === undefined)
      || (Array.isArray(leftRoots) && Array.isArray(rightRoots)
        && leftRoots.length === rightRoots.length
        && leftRoots.every((root, index) => root === rightRoots[index])));
}

function downloadStateChanged() {
  return Object.assign(new Error('Service state changed during download; refusing to write attachment'), {
    code: 'SERVICE_RESTART_REQUIRED'
  });
}

const help = `Outlook CLI — read-only local Outlook mail for agents

  outlook-local start | stop | restart | status | health
  outlook-local clipboard start|stop|status  Windows Outlook copy-to-MSG bridge
  outlook-local stores
  outlook-local folders [--folder inbox|<folder-id>] [--limit 25] [--offset 0]
  outlook-local messages [--folder inbox] [--limit 25] [--unread true]
  outlook-local today [--folder inbox|sent] [--limit 25] [--date YYYY-MM-DD]
  outlook-local search [--query text] [--person name-or-email] [--person-role any|sender|to|cc]
                       [--search-body true] [--com-body-mode auto|direct|indexed] [--scan-limit 500]
  outlook-local read --id <message-id> [--max-chars 20000] [--body-offset 0] [--headers true]
  outlook-local context-bundle [--folder inbox|sent|all|<id>] [--from-date YYYY-MM-DD] [--to-date YYYY-MM-DD]
                               [--query text] [--unread true] [--mode metadata|context] [--cursor <cursor>]
  outlook-local today-bundle [--folder inbox|sent|all|<id>] [--date YYYY-MM-DD] [--mode context|metadata]
  outlook-local messages-bundle --id <message-id> [--id <message-id>] [--max-chars 12000]
  outlook-local attachments --id <message-id>
  outlook-local download --id <message-id> --index 1 --out <file>
  outlook-local download-all --id <message-id> --out-dir <directory>
  outlook-local save-eml --id <message-id> --out-dir <directory>   Save the message as a .eml file
  outlook-local attachment-text --id <message-id> --index 1 [--max-chars N]
  outlook-local conversation | delta-bundle | task-bundle [--json '<JSON object>' | --json-file <file|->]   macOS only
  outlook-local knowledge status|sync|search|read|source|export|bundle [--json '<JSON object>' | --json-file <file|->]   macOS only
  outlook-local calendar status|calendars|agenda|authorize [--json '<JSON object>' | --json-file <file|->]
                 macOS EventKit; classic Outlook COM on Windows
  outlook-local semantic sync|search|status [--json '<JSON object>' | --json-file <file|->]   macOS only
  outlook-local mcp [--profile full|search] [--require-running]   MCP stdio adapter (search: macOS only)
  outlook-local mcp-config       Print MCP stdio configuration (no secrets)
  outlook-local remote-config    Print the MCP settings another Tailscale machine uses (contains the access token)
  outlook-local rpc <operation> --json '<JSON object>'
  outlook-local serve            Run service in foreground

Messages/search: --after/--before ISO time with timezone, --offset,
--limit, --scan-limit. Search covers one folder per call; follow next_offset.
Mail list, search, read, attachment and bundle commands accept --backend
auto|com|local|mac-cache (default auto). The macOS-only workflow commands read
the macOS cache and take their options as JSON.
auto uses Windows COM/local OST/PST or the macOS HxStore cache by platform.
Windows auto/com may start classic Outlook on demand (OUTLOOK_AUTO_START=0 disables it).
local never starts Outlook. auto reports explicit warnings when falling back to cached mail.
Startup timeouts do not auto-fallback; check Outlook prompts or explicitly select local.
Both platforms filter by received_at; macOS uses verified LastDeliveryTime.
On macOS, Python 3.11+ is required. Unread filters use verified local state.
macOS reads every verified mailbox and archive folder; Deleted and Junk only
when selected. If Outlook is closed it is opened in the background
(OUTLOOK_AUTO_START=0 disables it). --format html returns the cached HTML.
The context-bundle, today-bundle and messages-bundle commands support Windows and macOS. By default, folder queries include descendants;
use --include-subfolders false to query the selected roots or folder only.
Metadata mode allows 100 results per page. Context mode reads bodies
with --max-chars and --text-budget-chars and allows 25 results per page.
Local reads contain cached data only; COM and local IDs are different.
Semantic search uses a local embedding provider and the macOS cache workflows.
On Windows, use search, context-bundle and messages-bundle instead of the macOS-only commands.
Use --json-file - to pass workflow JSON through stdin.
Use stores -> root_id -> folders to discover other folders.
Mail lists, search, read and bundles are compact; add --detail full for diagnostic fields.
All output is JSON, except help. Errors go to stderr with nonzero exit status.
`;

async function start() {
  await prepareRuntime();
  try { return { ...(await request('/status', undefined, { timeoutMs: 1500 })), already_running: true }; } catch { }
  const logPath = path.join(runtimeDir, 'service.log');
  const log = await openRuntimeLog(logPath);
  const logStart = (await stat(logPath)).size;
  const child = spawn(process.execPath, [fileURLToPath(import.meta.url), 'serve'], {
    cwd: root, detached: true, windowsHide: true, stdio: ['ignore', log.fd, log.fd], env: process.env
  });
  let spawnError;
  child.on('error', error => { spawnError = error; });
  child.unref();
  await log.close();
  for (let i = 0; i < 60; i++) {
    if (spawnError) throw spawnError;
    await delay(250);
    try { return await request('/status', undefined, { timeoutMs: 800 }); } catch { }
    if (child.exitCode !== null) break;
  }
  if (await portWasTaken(logPath, logStart)) {
    // Another start may have won the port a moment earlier; give it a chance to answer.
    for (let i = 0; i < 8; i++) {
      try { return await request('/status', undefined, { timeoutMs: 800 }); } catch { }
      await delay(250);
    }
    throw Object.assign(new Error(`Port ${port} on 127.0.0.1 is already used by another program, so the service cannot start.`), { code: 'PORT_IN_USE' });
  }
  throw new Error(`Service did not start. Check ${logPath}`);
}

async function portWasTaken(logPath, offset) {
  try {
    const handle = await open(logPath, 'r');
    try {
      const { size } = await handle.stat();
      const length = Math.min(size - offset, 65536);
      if (length <= 0) return false;
      const buffer = Buffer.alloc(length);
      await handle.read(buffer, 0, length, size - length);
      return buffer.toString('utf8').includes('EADDRINUSE');
    } finally { await handle.close(); }
  } catch { return false; }
}

// After a reboot or logout the service is gone; mail commands and the MCP adapter start
// it on demand. One start runs at a time, and pinned-state calls never restart silently.
let starting;
function ensureStarted() {
  starting ??= start().finally(() => { starting = undefined; });
  return starting;
}

async function callStarting(method, params, options) {
  try { return await call(method, params, options); }
  catch (error) {
    if (error.code !== 'SERVICE_NOT_RUNNING' || options?.state) throw error;
    await ensureStarted();
    return call(method, params, options);
  }
}

// Client-side workflows read fields the compact view omits.
const callFull = (method, params, options) => callStarting(method, withFullDetail(method, params), options);

async function readStateStarting(options) {
  try { return await readState(options); }
  catch (error) {
    if (error.code !== 'SERVICE_NOT_RUNNING') throw error;
    await ensureStarted();
    return readState(options);
  }
}

async function stop() {
  const result = await request('/shutdown', {});
  for (let i = 0; i < 40; i++) {
    await delay(100);
    try { await request('/status', undefined, { timeoutMs: 500 }); }
    catch { return result; }
  }
  throw new Error('Service did not stop within the deadline');
}

// Workflows built on the macOS Outlook cache; test/cli-platform.test.mjs keeps them refused elsewhere.
const macCacheCommands = ['conversation', 'delta-bundle', 'task-bundle', 'knowledge', 'semantic'];

async function main() {
  const [command = 'help', ...args] = process.argv.slice(2);
  if (['help', '--help', '-h'].includes(command)) { process.stdout.write(help); return; }
  const unsupportedNode = nodeVersionError();
  if (unsupportedNode) throw unsupportedNode;
  if (command === 'clipboard') {
    if (args.length !== 1) throw new Error('Usage: outlook-local clipboard start|stop|status');
    const { clipboardCommand } = await import('../src/clipboard.mjs');
    return print(await clipboardCommand(args[0]));
  }
  if (command === 'start') return print(await start());
  if (command === 'stop') return print(await stop());
  if (command === 'restart') {
    // A service that is not running (or left a stale state file) only needs a start.
    try { await stop(); } catch (error) { if (!['SERVICE_NOT_RUNNING', 'SERVICE_UNAVAILABLE'].includes(error.code)) throw error; }
    return print(await start());
  }
  if (command === 'status') return print(await request('/status'));
  if (command === 'download-all' || command === 'save-eml' || command === 'attachment-text') return print(await attachmentCommand(command, args));
  if (macCacheCommands.includes(command) && process.platform !== 'darwin') {
    throw Object.assign(new Error(`outlook-local ${command} reads the macOS Outlook cache and is only available on macOS. On Windows, use search, context-bundle or messages-bundle.`), { code: 'UNSUPPORTED_PLATFORM' });
  }
  if (['conversation', 'delta-bundle', 'task-bundle'].includes(command)) {
    const { runReadParity } = await import('../src/read-parity.mjs');
    return print(await runReadParity(command, await workflowArguments(args), { call: callFull, stateDir: path.join(runtimeDir, 'read-parity') }));
  }
  if (command === 'knowledge' || command === 'calendar') {
    const [action, ...options] = args;
    const actions = command === 'knowledge'
      ? ['status', 'sync', 'search', 'read', 'source', 'export', 'bundle']
      : ['status', 'calendars', 'agenda', 'authorize'];
    if (!action || action === 'help' || action === '--help') return print({ actions });
    const params = await workflowArguments(options);
    const stateDir = path.join(runtimeDir, command);
    if (command === 'calendar') {
      const { runCalendarWorkflow } = await import('../src/calendar-workflow.mjs');
      return print(await runCalendarWorkflow(action, params));
    }
    const { readAttachmentText } = await import('../src/attachment-workflows.mjs');
    const { runKnowledgeWorkflow } = await import('../src/knowledge-workflow.mjs');
    return print(await runKnowledgeWorkflow(action, params, { call: callFull, stateDir, readAttachmentText }));
  }
  if (command === 'semantic') {
    const [action, ...options] = args;
    const { runSemanticWorkflow } = await import('../src/semantic-workflow.mjs');
    if (!action || action === 'help' || action === '--help') return print({ actions: ['status', 'sync', 'search'] });
    return print(await runSemanticWorkflow(action, await workflowArguments(options), {
      call: callFull, stateDir: path.join(runtimeDir, 'semantic')
    }));
  }
  if (command === 'remote-config') {
    const { remote } = await request('/status');
    if (!remote?.enabled) throw Object.assign(new Error('Remote access is off. Re-run the installer with -RemotePort <port> to turn it on.'), { code: 'REMOTE_DISABLED' });
    if (!remote.listening) throw Object.assign(new Error(`Remote access is not listening yet (${remote.error}). Connect this computer to Tailscale; the service retries every 30 seconds.`), { code: 'REMOTE_UNAVAILABLE' });
    const { loadRemoteToken } = await import('../src/remote.mjs');
    return print({ mcpServers: { 'outlook-remote': { type: 'http', url: `http://${remote.address}:${remote.port}/mcp`,
      headers: { Authorization: `Bearer ${await loadRemoteToken(remoteTokenPath)}` } } } });
  }
  if (command === 'mcp-config') {
    // The MCP client may start the service itself, so carry the settings it was started with.
    // Carry every Outlook CLI setting the caller set, so a cold MCP start uses the same
    // port, profile and paths as this shell (test/runtime.test.mjs checks the port).
    const carried = Object.fromEntries(Object.entries(process.env)
      .filter(([name, value]) => name.startsWith('OUTLOOK_') && name !== 'OUTLOOK_LOCAL_STATE_DIR' && value));
    return print({ mcpServers: { 'outlook-local': { command: process.execPath, args: [fileURLToPath(import.meta.url), 'mcp'], env: { OUTLOOK_LOCAL_STATE_DIR: runtimeDir, ...carried } } } });
  }
  if (command === 'serve') {
    // A login job can arrive while an already authenticated CLI reader is
    // serving agents. Let it finish before taking ownership of the port.
    if (process.env.OUTLOOK_WAIT_FOR_READER === '1') {
      while (await request('/status', undefined, { timeoutMs: 1500 }).then(() => true, () => false)) {
        await delay(2000);
      }
    }
    const { startService } = await import('../src/service.mjs');
    const service = await startService();
    const close = () => { void service.close(); };
    process.once('SIGINT', close);
    process.once('SIGTERM', close);
    process.stderr.write(`Outlook local service ready; pid=${process.pid}\n`);
    return;
  }
  if (command === 'mcp') {
    const { values } = parseArgs({ args, options: {
      profile: { type: 'string', default: 'full' }, 'require-running': { type: 'boolean', default: false }
    } });
    const { profile } = values;
    if (!['full', 'search'].includes(profile)) throw new Error('--profile must be full or search');
    const { createMcp } = await import('../src/mcp.mjs');
    const { StdioServerTransport } = await import('@modelcontextprotocol/server/stdio');
    const rpc = values['require-running'] ? call : callStarting;
    const server = createMcp(rpc, { profile, workflows: {
      call: (name, params, options) => rpc(name, withFullDetail(name, params), options),
      readState: values['require-running'] ? readState : readStateStarting, stateDir: path.join(runtimeDir, 'read-parity')
    } });
    await server.connect(new StdioServerTransport());
    process.stdin.once('end', () => { void server.close(); });
    return;
  }
  const alias = command.replaceAll('-', '_');
  const commandOperation = isBundleWorkflow(alias) ? alias : command;
  const operation = command === 'download' ? 'read_attachment' : command === 'rpc' ? args.shift() : commandOperation;
  if (!Object.hasOwn(definitions, operation)) throw new Error(`Unknown command: ${command}`);
  if (isBundleWorkflow(operation) && !['darwin', 'win32'].includes(process.platform)) {
    throw Object.assign(new Error('Bundles are supported on Windows and macOS'), { code: 'UNSUPPORTED_PLATFORM' });
  }
  const parsed = parseArgs({ args, options: Object.fromEntries([
    'backend', 'folder', 'limit', 'offset', 'unread', 'after', 'before', 'date', 'scan-limit', 'query', 'person', 'person-role', 'search-body', 'com-body-mode', 'id', 'format', 'body-offset', 'max-chars', 'index', 'max-bytes', 'byte-offset', 'chunk-bytes', 'out', 'json',
    'mode', 'from-date', 'to-date', 'cursor', 'field', 'include-subfolders', 'has-cached-attachments', 'text-budget-chars', 'detail', 'headers'
  ].map(key => [key, { type: 'string', multiple: key === 'id' && operation === 'messages_bundle' }])), strict: true, allowPositionals: false });
  const values = { ...parsed.values };
  const outputPath = values.out;
  delete values.out;
  let params;
  if (values.json !== undefined) {
    if (Object.keys(values).length !== 1) throw new Error('--json cannot be combined with operation flags');
    try { params = JSON.parse(values.json); }
    catch { throw Object.assign(new Error('--json must be a valid JSON object'), { code: 'INVALID_ARGUMENT' }); }
    if (!params || typeof params !== 'object' || Array.isArray(params)) {
      throw Object.assign(new Error('--json must be a valid JSON object'), { code: 'INVALID_ARGUMENT' });
    }
  } else {
    params = {};
    for (const [key, value] of Object.entries(values)) {
      const name = key.replaceAll('-', '_');
      if (name === 'id' && operation === 'messages_bundle') params.ids = value;
      else if (['unread', 'search_body', 'include_subfolders', 'has_cached_attachments', 'headers'].includes(name)) {
        if (!['true', 'false'].includes(value)) throw new Error(`--${key} requires true or false`);
        params[name] = value === 'true';
      } else if (['limit', 'offset', 'scan_limit', 'body_offset', 'max_chars', 'index', 'max_bytes', 'byte_offset', 'chunk_bytes', 'text_budget_chars'].includes(name)) params[name] = Number(value);
      else params[name] = value;
    }
  }
  validateCall(operation, params);
  if (command === 'download' && !outputPath) throw new Error('download requires --out');
  if (command !== 'download' && outputPath) throw new Error('--out is only supported for download');
  if (command === 'download') {
    if (params.byte_offset) throw new Error('download saves a complete attachment; byte-offset must be zero');
    const destination = path.resolve(outputPath);
    const initialState = await readStateStarting({ requireMacProtectedRoots: process.platform === 'darwin' });
    let writeDestination = destination;
    if (process.platform === 'darwin') {
      writeDestination = await assertSafeMacPath(destination, { protectedRoots: initialState.protected_mail_roots });
    }
    const requestOptions = { state: initialState };
    const result = await call(operation, { ...params, chunk_bytes: 1048576 }, requestOptions);
    const chunks = [Buffer.from(result.data, 'base64')];
    let next = result.next_offset;
    while (next !== null) {
      const part = await call(operation, { ...params, chunk_bytes: 1048576, byte_offset: next }, requestOptions);
      if (part.sha256 !== result.sha256 || part.size_bytes !== result.size_bytes || part.offset !== next || (part.next_offset !== null && part.next_offset <= next)) throw new Error('Attachment changed during download');
      chunks.push(Buffer.from(part.data, 'base64'));
      next = part.next_offset;
    }
    const bytes = Buffer.concat(chunks);
    const sha256 = createHash('sha256').update(bytes).digest('hex');
    if (sha256 !== result.sha256 || bytes.length !== result.size_bytes) throw new Error('Attachment integrity verification failed');
    const currentState = await readState({ requireMacProtectedRoots: process.platform === 'darwin' });
    if (!sameDownloadState(initialState, currentState)) throw downloadStateChanged();
    if (process.platform === 'darwin') {
      const initialDestination = await assertSafeMacPath(destination, { protectedRoots: initialState.protected_mail_roots });
      if (initialDestination !== writeDestination) throw downloadStateChanged();
      const currentDestination = await assertSafeMacPath(destination, { protectedRoots: currentState.protected_mail_roots });
      if (currentDestination !== writeDestination) throw downloadStateChanged();
    }
    await writeFile(writeDestination, bytes, { flag: 'wx', mode: 0o600 });
    return print({ path: writeDestination, size_bytes: bytes.length, sha256,
      backend: result.backend, data_scope: result.data_scope,
      outlook_connection: result.outlook_connection, outlook_auto_start: result.outlook_auto_start,
      fallback_reason: result.fallback_reason, fallback_message: result.fallback_message,
      warnings: result.warnings });
  }
  print(await callStarting(operation, params));
}

main().catch(error => { process.stderr.write(JSON.stringify({ error: errorBody(error, 'CLI_ERROR') }) + '\n'); process.exitCode = 1; });
