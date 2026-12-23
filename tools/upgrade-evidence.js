// What an upgrade test leaves behind when it fails, so the cause can be read
// from the run itself (B124: the race-close job of 1 Dec 2026 failed once,
// and all it kept was a line on what was wrong, not on why).
//
// tools/upgrade-test.js runs on a computer that is thrown away. This keeps
// every line it said with its time, each copy it started with the end of what
// that copy printed and the code it ended with, and, while an installer
// races a copy that is closing, each Rutba Office process as it came and went.
// The lines go into the verdict of every run, so a failed one can be laid
// beside a passed one; the rest is written to a folder beside the verdict
// when the test fails, with the profile's own logs.

import fs from 'node:fs';
import path from 'node:path';
import { spawn } from 'node:child_process';

/** How much of what a copy printed is kept: its end. */
const KEEP = 64 * 1024;

const clock = (at) => new Date(at).toISOString().slice(11, 23);

/** The folder a failed run's evidence goes to: beside the verdict, by its name. */
export const evidenceFolder = (out) => `${out.replace(/\.json$/i, '')}-left`;

export function createEvidence({ now = Date.now, print = console.log } = {}) {
  const lines = [];
  const programs = [];
  const note = (text) => lines.push(`${clock(now())} ${text}`);
  return {
    lines,
    /** A line kept and not printed. */
    note,
    say(text) {
      print(`[upgrade] ${text}`);
      note(text);
    },
    /** A copy the test started: the end of what it prints, and when it ended and with what. */
    program(child, exe, argv) {
      const p = { pid: child.pid ?? null, exe, args: argv, started: clock(now()), ended: null, code: null, printed: '' };
      programs.push(p);
      const take = (chunk) => { p.printed = (p.printed + chunk).slice(-KEEP); };
      child.stdout?.on('data', take);
      child.stderr?.on('data', take);
      const gone = (code) => {
        p.ended = clock(now());
        p.code = code;
        note(`process ${p.pid} (${path.basename(exe)}) ended with ${code}`);
      };
      child.on('exit', (code, signal) => gone(code ?? signal));
      child.on('error', (err) => gone(String(err?.message || err)));
      note(`process ${p.pid} started: ${path.basename(exe)} ${argv.join(' ')}`);
    },
    /** The folder written: the lines, what each copy printed, the facts given, and the profile's own logs. */
    write(folder, { facts = null, profile = null } = {}) {
      fs.rmSync(folder, { recursive: true, force: true });
      fs.mkdirSync(folder, { recursive: true });
      fs.writeFileSync(path.join(folder, 'log.txt'), `${lines.join('\n')}\n`);
      programs.forEach((p, i) => {
        const { printed, ...about } = p;
        fs.writeFileSync(path.join(folder, `program-${i + 1}.txt`), `${JSON.stringify(about, null, 2)}\n\n${printed}`);
      });
      if (facts) fs.writeFileSync(path.join(folder, 'facts.json'), JSON.stringify(facts, null, 2));
      const logs = profile && path.join(profile, 'logs');
      if (logs && fs.existsSync(logs)) fs.cpSync(logs, path.join(folder, 'profile-logs'), { recursive: true });
    },
  };
}

/**
 * Each Rutba Office program, installer and uninstaller as it comes and goes,
 * looked at twice a second by one hidden PowerShell and handed to `note` as a
 * line. It changes nothing, and ends with this process if it is not stopped.
 * Answers { ready, stop }; `ready` when the first look is done, or it could not be.
 */
export function watchPrograms(note, { start = spawn } = {}) {
  const script = [
    "$ErrorActionPreference = 'SilentlyContinue'",
    '$seen = @{}',
    '$first = $true',
    `while (Get-Process -Id ${process.pid}) {`,
    '  $now = @{}',
    // Its own clock: a line can reach this process late, while it waits on a program of its own.
    "  $at = [DateTime]::UtcNow.ToString('HH:mm:ss.fff')",
    `  foreach ($p in Get-CimInstance Win32_Process -Filter "Name LIKE '%Rutba%' OR Name LIKE 'Un[_]%' OR Name LIKE '%uninstall%'") { $now["$($p.ProcessId) $($p.CreationDate.Ticks)"] = $p }`,
    "  foreach ($k in @($now.Keys)) { if (-not $seen.ContainsKey($k)) { $p = $now[$k]; [Console]::Out.WriteLine('at ' + $at + ' running: ' + $p.ProcessId + ' (parent ' + $p.ParentProcessId + ') ' + $(if ($p.CommandLine) { $p.CommandLine } else { $p.Name })) } }",
    "  foreach ($k in @($seen.Keys)) { if (-not $now.ContainsKey($k)) { [Console]::Out.WriteLine('at ' + $at + ' gone: ' + $seen[$k].ProcessId + ' ' + $seen[$k].Name) } }",
    '  $seen = $now',
    "  if ($first) { $first = $false; [Console]::Out.WriteLine('looked') }",
    '  Start-Sleep -Milliseconds 500',
    '}',
  ].join('\n');
  const helper = start('powershell', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')], { stdio: ['ignore', 'pipe', 'ignore'], windowsHide: true });
  let rest = '';
  let looked;
  const ready = new Promise((resolve) => { looked = resolve; });
  helper.stdout.setEncoding('utf8');
  helper.stdout.on('data', (chunk) => {
    const parts = (rest + chunk).split(/\r?\n/);
    rest = parts.pop();
    for (const line of parts) if (line === 'looked') looked(true); else if (line) note(line);
  });
  helper.on('error', (err) => { note(`the programs could not be watched: ${err.message}`); looked(false); });
  helper.on('exit', () => looked(false));
  return { ready, stop: () => { helper.kill(); } };
}
