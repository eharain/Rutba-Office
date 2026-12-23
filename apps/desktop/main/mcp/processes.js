// Which program holds a process number, and when it started. The system gives a
// number again once its program has ended, so a number alone never says that
// the AI tools process that wrote a connection is the one still running
// (access.js): the start time has to match too, and before anything is ended
// the command has to be the AI tools' own.
//
// Node answers this for its own process only; for another it is asked of the
// system: CIM on Windows, /proc on Linux, ps elsewhere.

import fs from 'node:fs';
import path from 'node:path';
import { execFile } from 'node:child_process';

const run = (file, args, env) => new Promise((resolve, reject) => {
  execFile(file, args, { windowsHide: true, timeout: 15_000, maxBuffer: 4 * 1024 * 1024, encoding: 'utf8', env }, (err, stdout) => (err ? reject(err) : resolve(stdout)));
});

async function onWindows(pids) {
  const shell = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  const filter = pids.map((p) => `ProcessId=${p}`).join(' OR ');
  const script = [
    "$ErrorActionPreference = 'Stop'",
    '[Console]::OutputEncoding = [Text.Encoding]::UTF8',
    `Get-CimInstance Win32_Process -Filter '${filter}' | ForEach-Object { @{ pid = $_.ProcessId; started = ([DateTimeOffset]$_.CreationDate).ToUnixTimeMilliseconds(); command = [string]$_.CommandLine } | ConvertTo-Json -Compress }`,
  ].join('; ');
  const out = await run(shell, ['-NoProfile', '-NonInteractive', '-Command', script]);
  return out.split(/\r?\n/).filter((line) => line.startsWith('{')).map((line) => JSON.parse(line));
}

// /proc keeps a start as clock ticks since the computer started; Linux counts them in hundredths of a second.
function onLinux(pids) {
  const booted = Number(/^btime (\d+)$/m.exec(fs.readFileSync('/proc/stat', 'utf8'))?.[1]) * 1000;
  const out = [];
  for (const pid of pids) {
    try {
      const stat = fs.readFileSync(`/proc/${pid}/stat`, 'utf8');
      // The fields after the name in brackets, the third first: the start is the twenty-second.
      const ticks = Number(stat.slice(stat.lastIndexOf(')') + 2).split(' ')[19]);
      out.push({ pid, started: booted + ticks * 10, command: fs.readFileSync(`/proc/${pid}/cmdline`, 'utf8').split('\0').join(' ').trim() });
    } catch {
      /* ended since */
    }
  }
  return out;
}

async function withPs(pids) {
  let out = '';
  try {
    out = await run('/bin/ps', ['-o', 'pid=,lstart=,command=', '-p', pids.join(',')], { ...process.env, LC_ALL: 'C' });
  } catch (err) {
    if (err.code !== 1) throw err; // 1: none of them is running
  }
  return out.split('\n').map((line) => /^\s*(\d+)\s+(\w{3} \w{3}\s+\d+ \d\d:\d\d:\d\d \d{4})\s+(.*)$/.exec(line)).filter(Boolean)
    .map((m) => ({ pid: Number(m[1]), started: Date.parse(m[2]), command: m[3] }));
}

/**
 * The running programs among `pids`: a Map of number to { started, command },
 * started in milliseconds. Throws when the system could not be asked, which is
 * not the same as none of them running.
 */
export async function describeProcesses(pids) {
  const asked = [...new Set(pids.map(Number))].filter((p) => Number.isInteger(p) && p > 0);
  if (!asked.length) return new Map();
  const found = process.platform === 'win32' ? await onWindows(asked) : process.platform === 'linux' ? onLinux(asked) : await withPs(asked);
  return new Map(found.map((p) => [Number(p.pid), { started: Number(p.started), command: String(p.command || '') }]));
}

/** Whether a command is the AI tools' own: the launcher beside an installed copy, or mcp/node.js run from the source. */
export const isToolsCommand = (command) => /rutba-office-mcp\.cjs|[\\/]mcp[\\/]node\.js/i.test(String(command || ''));
