import { execFileSync } from 'node:child_process';

// macOS ships Python 3.9 as /usr/bin/python3, and agent clients often start MCP servers
// with a minimal PATH, so look for a new enough Python in the usual install locations.
export const MAC_PYTHON_MINIMUM = [3, 11];
const versions = ['3.14', '3.13', '3.12', '3.11'];
const directories = ['/opt/homebrew/bin', '/usr/local/bin',
  ...versions.map(version => `/Library/Frameworks/Python.framework/Versions/${version}/bin`)];

export function macPythonCandidates(env = process.env) {
  if (env.OUTLOOK_MAC_PYTHON) return [env.OUTLOOK_MAC_PYTHON];
  const names = [...versions.map(version => `python${version}`), 'python3'];
  return [...names, ...directories.flatMap(directory => names.map(name => `${directory}/${name}`))];
}

// A command counts only if it runs and reports a new enough version. The Microsoft Store
// "python" alias on Windows prints an install hint instead, so it never counts.
export function supported(command, run, minimum = MAC_PYTHON_MINIMUM) {
  try {
    const output = run(command, ['-I', '-c', 'import sys; print("%d.%d" % sys.version_info[:2])'],
      { encoding: 'utf8', timeout: 5000, stdio: ['ignore', 'pipe', 'ignore'], windowsHide: true });
    const [major, minor] = output.trim().split('.').map(Number);
    return major > minimum[0] || (major === minimum[0] && minor >= minimum[1]);
  } catch { return false; }
}

let cached;
// Returns the first Python 3.11+ found. When none is found, returns OUTLOOK_MAC_PYTHON or
// python3 so the worker's own version check reports PYTHON_VERSION_UNSUPPORTED with next steps.
export function macPython({ env = process.env, run = execFileSync, cache = true } = {}) {
  if (cache && cached) return cached;
  const found = macPythonCandidates(env).find(command => supported(command, run));
  const result = found ?? env.OUTLOOK_MAC_PYTHON ?? 'python3';
  if (cache && found) cached = result;
  return result;
}
