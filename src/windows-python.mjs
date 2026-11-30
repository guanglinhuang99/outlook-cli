import { execFileSync } from 'node:child_process';
import path from 'node:path';
import { supported } from './mac-python.mjs';

// Word and Excel text extraction (macos/attachment_text.py) runs on Python 3.9+.
export const WINDOWS_PYTHON_MINIMUM = [3, 9];
const versions = ['14', '13', '12', '11', '10', '9'];

export function windowsPythonCandidates(env = process.env) {
  if (env.OUTLOOK_MAC_PYTHON) return [env.OUTLOOK_MAC_PYTHON];
  // The py launcher and python.org per-user installs are not always on PATH; a bare
  // "python" may be the Microsoft Store alias, which the version check rejects.
  const installs = [env.LOCALAPPDATA && path.win32.join(env.LOCALAPPDATA, 'Programs', 'Python'),
    env.ProgramFiles && env.ProgramFiles].filter(Boolean)
    .flatMap(root => versions.map(version => path.win32.join(root, `Python3${version}`, 'python.exe')));
  return ['py', 'python', 'python3', ...installs];
}

let cached;
// Returns the first usable Python, or null so callers can say what to install.
export function windowsPython({ env = process.env, run = execFileSync, cache = true } = {}) {
  if (cache && cached) return cached;
  const found = windowsPythonCandidates(env).find(command => supported(command, run, WINDOWS_PYTHON_MINIMUM)) ?? null;
  if (cache && found) cached = found;
  return found;
}
