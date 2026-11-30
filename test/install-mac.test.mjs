import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { chmod, cp, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const repoUrl = 'https://github.com/guanglinhuang99/outlook-cli.git';
const skip = process.platform === 'win32' ? 'POSIX shell installer' : false;
const git = (cwd, ...args) => execFileSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.invalid', ...args],
  { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();

// A synthetic "GitHub" with an old commit (no src/mac-python.mjs) and the current tree on main.
async function fixture(t) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'install-mac-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const work = path.join(dir, 'work');
  const files = execFileSync('git', ['ls-files', '-co', '--exclude-standard'], { cwd: root, encoding: 'utf8' }).split('\n').filter(Boolean);
  for (const file of files) {
    try { await cp(path.join(root, file), path.join(work, file)); } catch (error) { if (error.code !== 'ENOENT') throw error; }
  }
  git(work, 'init', '-q', '-b', 'main');
  await rm(path.join(work, 'src/mac-python.mjs'));
  git(work, 'add', '-A'); git(work, 'commit', '-qm', 'old');
  const old = git(work, 'rev-parse', 'HEAD');
  await cp(path.join(root, 'src/mac-python.mjs'), path.join(work, 'src/mac-python.mjs'));
  git(work, 'add', '-A'); git(work, 'commit', '-qm', 'new');
  const latest = git(work, 'rev-parse', 'HEAD');
  const remote = path.join(dir, 'remote.git');
  git(dir, 'clone', '-q', '--bare', work, remote);
  const bin = path.join(dir, 'bin');
  await mkdir(bin);
  await writeFile(path.join(bin, 'uname'), '#!/bin/sh\necho Darwin\n');
  await chmod(path.join(bin, 'uname'), 0o755);
  const env = { ...process.env, PATH: `${bin}${path.delimiter}${process.env.PATH}`, HOME: path.join(dir, 'home'),
    GIT_CONFIG_COUNT: '1', GIT_CONFIG_KEY_0: `url.${remote}.insteadOf`, GIT_CONFIG_VALUE_0: repoUrl,
    GIT_CONFIG_NOSYSTEM: '1', GIT_AUTHOR_NAME: 't', GIT_AUTHOR_EMAIL: 't@example.invalid',
    GIT_COMMITTER_NAME: 't', GIT_COMMITTER_EMAIL: 't@example.invalid' };
  await mkdir(env.HOME);
  const checkout = async (name, commit) => {
    const target = path.join(dir, name);
    git(dir, 'clone', '-q', '-c', `url.${remote}.insteadOf=${repoUrl}`, repoUrl, target);
    if (commit !== latest) git(target, 'reset', '-q', '--hard', commit);
    return target;
  };
  const script = await readFile(path.join(root, 'install-mac.sh'), 'utf8');
  // The installer stops at the Python or Outlook check on this host; location choice happens first.
  const piped = (cwd, extra = {}) => spawnSync('sh', [], { cwd, input: script, env: { ...env, ...extra }, encoding: 'utf8', timeout: 120000 });
  return { dir, env, old, latest, checkout, piped };
}

test('curl | sh from an old checkout installs into OUTLOOK_CLI_DIR, not the current directory', { skip }, async t => {
  const f = await fixture(t);
  const stale = await f.checkout('stale', f.old);
  const target = path.join(f.dir, 'fresh');
  const run = f.piped(stale, { OUTLOOK_CLI_DIR: target });
  assert.doesNotMatch(run.stderr + run.stdout, /ERR_MODULE_NOT_FOUND|mac-python/);
  assert.match(run.stdout, new RegExp(`安装目录：${target}`));
  assert.equal(git(target, 'rev-parse', 'HEAD'), f.latest);
  assert.equal(git(stale, 'rev-parse', 'HEAD'), f.old, 'the old checkout must not change');
});

test('curl | sh updates a clean old install and keeps one with local changes untouched', { skip }, async t => {
  const f = await fixture(t);
  const clean = await f.checkout('clean', f.old);
  await writeFile(path.join(clean, 'mcp-config.local.json'), '{}');
  const updated = f.piped(f.dir, { OUTLOOK_CLI_DIR: clean });
  assert.match(updated.stdout, /更新 .* 到最新版本/);
  assert.equal(git(clean, 'rev-parse', 'HEAD'), f.latest, 'untracked local config must not block the update');

  const edited = await f.checkout('edited', f.old);
  await writeFile(path.join(edited, 'README.md'), 'my notes');
  const kept = f.piped(f.dir, { OUTLOOK_CLI_DIR: edited });
  assert.notEqual(kept.status, 0);
  assert.match(kept.stdout, /有本地改动，保留原样/);
  assert.match(kept.stderr, /旧版本/);
  assert.equal(git(edited, 'rev-parse', 'HEAD'), f.old);
  assert.equal(await readFile(path.join(edited, 'README.md'), 'utf8'), 'my notes');

  const current = await f.checkout('current', f.latest);
  await writeFile(path.join(current, 'README.md'), 'my notes');
  const used = f.piped(f.dir, { OUTLOOK_CLI_DIR: current });
  assert.match(used.stdout, /保留原样[\s\S]*安装目录：/);
  assert.equal(await readFile(path.join(current, 'README.md'), 'utf8'), 'my notes');
});

test('sh path/to/install-mac.sh uses that checkout wherever it is run from', { skip }, async t => {
  const f = await fixture(t);
  const source = await f.checkout('source', f.latest);
  const run = spawnSync('sh', [path.join(source, 'install-mac.sh')], { cwd: f.dir, env: { ...f.env, OUTLOOK_CLI_DIR: path.join(f.dir, 'unused') }, encoding: 'utf8', timeout: 120000 });
  assert.match(run.stdout, new RegExp(`安装目录：${source}`));
  assert.doesNotMatch(run.stdout, /下载 Outlook CLI/);
});

test('a downloaded copy of install-mac.sh outside a checkout installs into OUTLOOK_CLI_DIR', { skip }, async t => {
  const f = await fixture(t);
  const downloads = path.join(f.dir, 'Downloads');
  await mkdir(downloads);
  await cp(path.join(root, 'install-mac.sh'), path.join(downloads, 'install-mac.sh'));
  const target = path.join(f.dir, 'fresh');
  const run = spawnSync('sh', ['install-mac.sh'], { cwd: downloads, env: { ...f.env, OUTLOOK_CLI_DIR: target }, encoding: 'utf8', timeout: 120000 });
  assert.match(run.stdout, new RegExp(`安装目录：${target}`));
  assert.equal(git(target, 'rev-parse', 'HEAD'), f.latest);
});
