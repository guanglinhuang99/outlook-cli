import path from 'node:path';

export const windowsPowerShell = path.join(process.env.SystemRoot ?? 'C:\\Windows', 'System32/WindowsPowerShell/v1.0/powershell.exe');

// PowerShell 7 puts its own module folders in PSModulePath. Windows PowerShell 5.1 started
// with that value cannot load built-in commands such as ConvertFrom-Json or Get-FileHash;
// without the variable it uses its default folders.
export function windowsPowerShellEnv(env = process.env) {
  return Object.fromEntries(Object.entries(env).filter(([name]) => name.toLowerCase() !== 'psmodulepath'));
}
