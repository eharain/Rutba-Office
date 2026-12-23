// What the gate asks of the computer before it starts, and that it holds it
// awake (tools/gate-start.js; B126 and B16).
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { EventEmitter } from 'node:events';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { PassThrough } from 'node:stream';
import { pathToFileURL } from 'node:url';
import { keepAwake, memoryNeeded, startRefusal } from '../tools/gate-start.js';

const ROOT = path.join(import.meta.dirname, '..');
const COMPUTER = pathToFileURL(path.join(ROOT, 'tests', 'fixtures', 'gate-computer.mjs')).href;

/** The gate run as a person runs it, on the computer named, and ended at its first pass (fixtures/gate-computer.mjs). */
const start = (t, args, env) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-gate-start-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const r = spawnSync(process.execPath, ['--import', COMPUTER, path.join(ROOT, 'tools', 'gate.js'), ...args], { cwd: ROOT, encoding: 'utf8', env: { ...process.env, RUTBA_GATE_DIR: dir, GATE_TEST_STOP: '1', ...env }, timeout: 180000 });
  return { code: r.status, out: `${r.stdout}${r.stderr}`, left: fs.readdirSync(dir) };
};

test('on the battery the gate does not start, whatever it was asked for', { timeout: 200000 }, (t) => {
  const r = start(t, ['fuzz:smime'], { GATE_TEST_BATTERY: '1', GATE_TEST_FREE_GB: '12' });
  assert.equal(r.code, 1, r.out);
  assert.match(r.out, /will not start: this computer is on its battery\. Plug it in/);
  assert.doesNotMatch(r.out, /THE GATE STARTED/);
  assert.ok(!r.left.includes('running') && !r.left.includes('state.json'), 'no lock and no state is left');
});

test('with too little memory the gate does not start: it says what is free, what it needs and what to do', { timeout: 200000 }, (t) => {
  const r = start(t, ['test'], { GATE_TEST_BATTERY: '2', GATE_TEST_FREE_GB: '2.3' });
  assert.equal(r.code, 1, r.out);
  assert.match(r.out, /will not start: 2\.3 GB of memory is free, and it needs 2\.5 GB/);
  assert.match(r.out, /The gate closes nothing itself\./);
  assert.doesNotMatch(r.out, /THE GATE STARTED/);
});

test('on the mains with memory for its lanes the gate starts, and says the computer is held awake', { timeout: 200000 }, (t) => {
  const r = start(t, ['test'], { GATE_TEST_BATTERY: '2', GATE_TEST_FREE_GB: '2.6' });
  assert.equal(r.code, 77, r.out);
  assert.match(r.out, /2\.6 GB of memory free; 2\.5 GB needed for 1 lane\./);
  if (process.platform === 'win32') assert.match(r.out, /held awake until the gate ends; no Windows setting is changed[\s\S]*THE GATE STARTED/);
});

test('the memory needed is the lanes and the spare, and fewer lanes are offered only when they would fit', () => {
  assert.equal(memoryNeeded({ lanes: 3 }), 5.5);
  assert.equal(memoryNeeded({ lanes: 1 }), 2.5);
  assert.equal(memoryNeeded({ lanes: 3, heavy: false }), 0);
  const ask = (freeGb) => startRefusal({ battery: false, freeGb, needGb: 5.5, lanes: 3 });
  assert.match(ask(5), /5\.0 GB of memory is free, and it needs 5\.5 GB \(1\.5 GB for each of 3 lanes side by side, and 1 GB to spare\).*--jobs 2/);
  assert.match(ask(2.6), /--jobs 1\b/);
  assert.doesNotMatch(ask(2.3), /--jobs/);
  assert.equal(ask(5.5), null);
});

/** A stand-in for the helper process. */
const helper = (said) => {
  const p = new EventEmitter();
  Object.assign(p, { stdin: new PassThrough(), stdout: new PassThrough(), stderr: new PassThrough(), pid: 1, kill() { p.emit('exit', 1); } });
  p.stdin.on('finish', () => p.emit('exit', 0));
  if (said) setImmediate(() => p.stdout.write(`${said}\n`));
  return p;
};

test('a helper that ends early is started again and said; once stopped it is not', async (t) => {
  // The gate has work of its own to stay for; keepAwake holds nothing open, so here the test does.
  const work = setInterval(() => {}, 1000);
  t.after(() => clearInterval(work));
  const made = [];
  const heard = [];
  const again = new Promise((resolve) => { made.onSecond = resolve; });
  const awake = await keepAwake({ platform: 'win32', againMs: 1, say: (l) => heard.push(l), start: () => { const p = helper('held'); made.push(p); if (made.length === 2) made.onSecond(); return p; } });
  assert.equal(awake.held, true);
  made[0].emit('exit', 1);
  await again;
  assert.match(heard.join('\n'), /ended; it is started again/);
  awake.stop();
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(made.length, 2);
});

test('Windows refusing, or a helper that never answers, is not taken for held', async () => {
  const no = await keepAwake({ platform: 'win32', start: () => { const p = helper('not held 0'); setTimeout(() => p.emit('exit', 1), 20); return p; } });
  assert.deepEqual([no.held, no.why], [false, 'not held 0']);
  const silent = await keepAwake({ platform: 'win32', waitMs: 10, start: () => helper(null) });
  assert.equal(silent.held, false);
});

test('Windows itself takes the request, and the helper ends when it is stopped', { skip: process.platform !== 'win32' && 'Windows only', timeout: 200000 }, async () => {
  const awake = await keepAwake();
  assert.equal(awake.held, true, awake.why);
  const pid = awake.pid();
  const alive = () => { try { process.kill(pid, 0); return true; } catch { return false; } };
  assert.equal(alive(), true);
  awake.stop();
  while (alive()) await new Promise((r) => setTimeout(r, 50));
});
