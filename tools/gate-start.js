// What the gate asks of the computer before it starts, and keeps for its
// length: mains power, enough free memory, and that Windows does not sleep.
//
// During a 2.29.0 gate the computer went into standby on its battery for 17
// minutes and a lane was lost (B126); 2.27.0 checks failed only beside others
// while memory was short (B16). Both are now said at the start, where they
// cost a minute, and not after hours. Nothing of the computer is changed: no
// Windows setting, and no program is closed.

import { spawn } from 'node:child_process';

/** Free memory each lane is counted at (poolByMemory in gate.js), and what is left beside the lanes for Windows and the rest. */
export const LANE_GB = 1.5;
export const SPARE_GB = 1;

/** The free memory a run needs at its start, in GB: its lanes and the spare. A run with no window check and no engine test needs none said. */
export function memoryNeeded({ lanes, heavy = true }) {
  return heavy ? lanes * LANE_GB + SPARE_GB : 0;
}

/**
 * Why the gate will not start on this computer as it is now, or null.
 * `battery` is whether it runs on its battery, `freeGb` the memory free now,
 * `needGb` what the run needs (memoryNeeded), `lanes` how many side by side.
 */
export function startRefusal({ battery, freeGb, needGb, lanes }) {
  if (battery) return 'The gate will not start: this computer is on its battery. Plug it in and start the gate again. On the battery Windows holds the processors back and may put the computer to sleep, which fails checks that are right.';
  if (freeGb < needGb) {
    const fewer = Math.floor((freeGb - SPARE_GB) / LANE_GB);
    return `The gate will not start: ${freeGb.toFixed(1)} GB of memory is free, and it needs ${needGb.toFixed(1)} GB (${LANE_GB} GB for each of ${lanes} ${lanes === 1 ? 'lane' : 'lanes'} side by side, and ${SPARE_GB} GB to spare). With less, checks that are right fail. Close programs that are not needed and start it again${fewer >= 1 ? `, or run fewer lanes with --jobs ${fewer}` : ''}. The gate closes nothing itself.`;
  }
  return null;
}

// The call a program makes so that Windows does not sleep while it works: the
// system and the display kept on (a computer with modern standby sleeps when
// its display goes off), until the thread that asked ends. Asked twice: the
// second answer is what the first one set, so "held" is said only when it is.
const HOLD = `
$ErrorActionPreference = 'Stop'
$k = Add-Type -PassThru -Namespace RutbaGate -Name Awake -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint flags);'
$want = [uint32]2147483651
[void]$k::SetThreadExecutionState($want)
$is = $k::SetThreadExecutionState($want)
if ($is -ne $want) { [Console]::Out.WriteLine("not held $is"); exit 1 }
[Console]::Out.WriteLine('held')
[void][Console]::In.ReadToEnd()
`;

/** The helper that holds the computer awake: it ends when its input closes, so also when the gate ends in whatever way. */
export const holdAwake = () => spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(HOLD, 'utf16le').toString('base64')], { stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true });

/**
 * Keep the computer awake until `stop()`: resolves once Windows has taken the
 * request, { held, why, stop, pid }. A helper that ends before it is stopped
 * is started again and `say` hears of it, five times at most.
 */
export async function keepAwake({ platform = process.platform, start = holdAwake, say = () => {}, waitMs = 120_000, againMs = 1000 } = {}) {
  if (platform !== 'win32') return { held: true, why: null, stop() {}, pid: () => null };
  let child = null;
  let stopped = false;
  let restarts = 0;
  const begin = () => new Promise((resolve) => {
    let out = '';
    let err = '';
    let answered = false;
    const answer = (held, why) => { if (!answered) { answered = true; clearTimeout(timer); resolve({ held, why }); } };
    const me = start();
    child = me;
    const timer = setTimeout(() => { answer(false, `no answer in ${Math.round(waitMs / 1000)} s`); me.kill(); }, waitMs);
    me.stdout.on('data', (d) => { out += d; if (/^held\s*$/m.test(out)) answer(true, null); });
    me.stderr?.on('data', (d) => { err = (err + d).slice(-400); });
    me.stdin?.on?.('error', () => {});
    me.on('error', (e) => answer(false, e.message));
    me.on('exit', (code) => {
      if (!answered) { answer(false, (err || out).trim() || `it ended with code ${code}`); return; }
      if (stopped || child !== me) return;
      if (restarts >= 5) { say('  this computer is no longer held awake: the helper that does it keeps ending. Windows may put it to sleep.'); return; }
      restarts += 1;
      say('  the helper that holds this computer awake ended; it is started again');
      setTimeout(async () => {
        if (stopped) return;
        const r = await begin();
        if (!r.held && !stopped) say(`  this computer is no longer held awake (${r.why}). Windows may put it to sleep.`);
      }, againMs).unref?.();
    });
    // The gate ends when its work does, not when the helper would.
    me.unref?.();
    me.stdout.unref?.();
    me.stderr?.unref?.();
    me.stdin?.unref?.();
  });
  const first = await begin();
  const stop = () => { stopped = true; try { child?.stdin?.end(); } catch { /* ended */ } };
  if (!first.held) stop();
  return { ...first, stop, pid: () => child?.pid ?? null };
}
