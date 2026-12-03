import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { toolNamesForPlatform } from '../src/mcp.mjs';

const guide = readFileSync(new URL('../scripts/mcp-setup.txt', import.meta.url), 'utf8');
const install = readFileSync(new URL('../install.ps1', import.meta.url), 'utf8');

test('the Windows MCP setup guide names every Windows tool and the installed port', () => {
  const tools = toolNamesForPlatform('win32');
  const missing = tools.filter(name => !new RegExp(`\\b${name}\\b`).test(guide));
  assert.deepEqual(missing, [], 'List these tools in scripts/mcp-setup.txt');
  assert.match(guide, new RegExp(`${tools.length} 个工具`), `Say ${tools.length} tools in scripts/mcp-setup.txt`);
  assert.match(guide, /OUTLOOK_LOCAL_PORT=__PORT__/, 'Manual stdio setup must carry the port, or a non-default install talks to 17379');
  assert.match(install, /\.Replace\('__PORT__', \[string\]\$Port\)/, 'install.ps1 must fill __PORT__ in MCP-SETUP.txt');
});

test('the installer refuses a busy port even with -NoStart', () => {
  const probe = install.indexOf('[Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, $Port)');
  assert.ok(probe > 0);
  const before = install.slice(install.lastIndexOf('\n', install.lastIndexOf('\n', probe) - 1), probe);
  assert.doesNotMatch(before, /if \(-not \$NoStart\)/, 'Do not skip the port check for -NoStart; a later start would fail on the busy port');
});

test('remote access settings reach every launcher and the manual MCP setup', () => {
  assert.match(guide, /OUTLOOK_REMOTE_PORT=__REMOTE_PORT__/, 'Manual stdio setup must carry the remote port, or a cold MCP start serves no remote access');
  assert.match(install, /\.Replace\('__REMOTE_PORT__', \[string\]\$RemotePort\)\)/, 'install.ps1 must fill __REMOTE_PORT__ in MCP-SETUP.txt');
  assert.match(install, /set "OUTLOOK_REMOTE_PORT=\$RemotePort"/, 'outlook.cmd must set OUTLOOK_REMOTE_PORT');
  assert.match(install, /\$env:OUTLOOK_REMOTE_PORT = '__REMOTE_PORT__'/, 'Start-Background.ps1 must set OUTLOOK_REMOTE_PORT');
  assert.match(install, /remote_port = \$RemotePort/, 'installation.json must keep the remote port for reinstalls');
});
