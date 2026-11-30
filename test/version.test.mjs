import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import test from 'node:test';
import { version } from '../src/version.mjs';

test('the release version is written only in package.json', () => {
  assert.equal(version, JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')).version);
  const sources = ['src', 'bin'].flatMap(directory => readdirSync(new URL(`../${directory}/`, import.meta.url))
    .filter(name => name.endsWith('.mjs')).map(name => new URL(`../${directory}/${name}`, import.meta.url)));
  const copies = sources.filter(file => readFileSync(file, 'utf8').includes(`'${version}'`));
  assert.deepEqual(copies.map(file => file.pathname.split('/').slice(-2).join('/')), [],
    'Import version from src/version.mjs instead of writing the version string');
});

test('files the Node code loads outside src and bin are packaged for Windows unless macOS-only', () => {
  const macOnly = new Set(['macos/calendar.swift', 'macos/common_worker.py', 'macos/embed.swift']);
  const packaged = ['bin', 'src', 'powershell', 'scripts', 'test', 'third-party', 'docs'];
  const install = readFileSync(new URL('../install.ps1', import.meta.url), 'utf8');
  const build = readFileSync(new URL('../scripts/build-installer.ps1', import.meta.url), 'utf8');
  const loaded = new Set(['src', 'bin'].flatMap(directory => readdirSync(new URL(`../${directory}/`, import.meta.url))
    .filter(name => name.endsWith('.mjs'))
    .flatMap(name => [...readFileSync(new URL(`../${directory}/${name}`, import.meta.url), 'utf8')
      .matchAll(/new URL\('\.\.\/([^']+)'/g)].map(match => match[1]))));
  const missing = [...loaded].filter(file => file !== 'package.json' && !macOnly.has(file)
    && !packaged.includes(file.split('/')[0])
    && !(install.includes(file.replaceAll('/', '\\')) && build.includes(file)));
  assert.deepEqual(missing, [], 'Add these files to install.ps1 and scripts/build-installer.ps1, or to the macOS-only list');
});
