// Launch Electron with the application checks enabled.
//
// In a profile of its own. A verification run that shares the developer's
// profile inherits every account imported while working on the thing being
// verified, and then passes — or fails — for reasons that have nothing to do
// with the code. The directory is fresh each run and removed afterwards, so
// what the checks see is exactly what the fixtures put there.

import { spawn, execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import electron from 'electron';
import { GATE_PACKS_ENV, GATE_SPEECH_PACKS, installGatePacks, speechWanted, speechReleaseKeys } from '../main/gate-packs.js';
import { runContract } from '../main/addons-wiring.js';
import { outputEnded, runVerdict, totalReader } from './run-verdict.js';

const app = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
// With a space in its path, as a Windows user folder such as C:\Users\Sam Khan
// gives: a window's address writes a space as "+", and the 2.25.0 Locker,
// reading the address as text, took the copy of an open document from under it.
const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-verify with a space-'));

// The language packs, with RUTBA_GATE_PACKS naming the release folder of
// signed packs (main/gate-packs.js): added to this run's own add-ons folder
// through the add-ons service, as Add from file adds one, before Electron
// starts, so the run loads them as any start does. A pack refused stops the
// run here, saying why, rather than five checks failing late in English.
const addonsEnv = {};
if (process.env[GATE_PACKS_ENV]) {
  const addonsDir = path.join(profile, 'addons');
  const office = JSON.parse(fs.readFileSync(path.join(app, 'package.json'), 'utf8')).version;
  try {
    const added = await installGatePacks({ release: process.env[GATE_PACKS_ENV], addonsDir, office });
    console.log(`     [packs] ${added.join(', ')} added from ${process.env[GATE_PACKS_ENV]}`);
    // A run with a part that speaks with a real voice (verify-real-voice.js) is given the speech packs too.
    // The engine's code is checked with the release pack key, as a start checks it (main.js packKeys).
    if (speechWanted()) {
      const releaseKeys = speechReleaseKeys({ appDir: app });
      const spoken = await installGatePacks({ release: process.env[GATE_PACKS_ENV], addonsDir, office, ids: GATE_SPEECH_PACKS, contract: runContract({ office, releaseKeys }) });
      console.log(`     [packs] ${spoken.join(', ')} added for the checks that speak with a real voice`);
    }
  } catch (err) {
    console.log(`     [packs] ${err?.message || err}`);
    fs.rmSync(profile, { recursive: true, force: true });
    process.exit(2);
  }
  addonsEnv.RUTBA_ADDONS_DIR = addonsDir;
}

// At the scale of a 100% display, whatever the machine's own: a run on a
// laptop's 125% panel measured a 1 px rule as 0.8 px, laid arranged windows
// a pixel over each other, and missed what it clicked — checks of the code
// failing on the monitor it happened to be plugged into.
const child = spawn(electron, [app, `--user-data-dir=${profile}`], {
  stdio: ['inherit', 'pipe', 'inherit'],
  env: { ...process.env, ...addonsEnv, RUTBA_OFFICE_VERIFY_APPS: '1', RUTBA_WINDOW_DISPLAY: process.env.RUTBA_WINDOW_DISPLAY ?? 'offscreen', RUTBA_SMOKE_SEED: '1', RUTBA_SCREEN_SCALE: process.env.RUTBA_SCREEN_SCALE ?? '1', RUTBA_FAKE_MEDIA: '1' },
});

// The run's own verdict is the code its main process ends on, and it says so
// on its last line. Read it on the way through, with the total it printed:
// a run that ended with 0 and no total did not finish (run-verdict.js).
const totals = totalReader();
let verdict = null;
let tail = '';
child.stdout.on('data', (chunk) => {
  process.stdout.write(chunk);
  totals.read(chunk.toString());
  tail = (tail + chunk.toString()).slice(-2000);
  const m = /\[exit\] the process ended with (\d+)/.exec(tail);
  if (m) verdict = Number(m[1]);
});

/**
 * Every process still holding this run's profile. On a machine busy with
 * other work Electron's teardown can overrun, end on a code of its own
 * (7014 was seen) and leave its renderers running with nothing to close them;
 * they are stopped here, by the profile only this run used.
 */
function stopLeftovers() {
  if (process.platform !== 'win32') return 0;
  try {
    const out = execFileSync('powershell.exe', [
      '-NoProfile', '-Command',
      `$p = @(Get-CimInstance Win32_Process -Filter "Name='electron.exe'" | Where-Object { $_.CommandLine -like '*${profile.replace(/'/g, "''")}*' }); $p | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }; $p.Count`,
    ], { encoding: 'utf8', timeout: 30000 });
    return Number(out.trim()) || 0;
  } catch {
    return 0;
  }
}

child.on('exit', async (code, signal) => {
  let result = code ?? 1;
  if (code !== 0) console.log(`     [exit] Electron ended with code ${code}${signal ? `, signal ${signal}` : ''}`);
  // A code the run never chose, after the run had already said its verdict:
  // the teardown's, not the checks'. The verdict is what the gate reads.
  if (verdict !== null && code !== verdict && code !== 0 && code !== 1) {
    console.log(`     [exit] the checks' own verdict was ${verdict}; Electron's teardown ended on ${code} after it — the verdict stands`);
    result = verdict;
  }
  const stopped = stopLeftovers();
  if (stopped) console.log(`     [exit] stopped ${stopped} Electron process(es) the run left behind`);
  await outputEnded(child.stdout);
  const judged = runVerdict({ code: result, total: totals.total(), gate: Boolean(process.env.RUTBA_VERIFY_PARTS) });
  if (judged.said) console.log(`     [exit] ${judged.said}`);
  result = judged.code;
  try {
    fs.rmSync(profile, { recursive: true, force: true });
  } catch {
    // Held a moment longer by a process just stopped; the temp folder is the system's to clear.
  }
  process.exit(result);
});
