/**
 * What a failed upgrade run leaves for the next reader (tools/upgrade-evidence.js, B124): the tool itself is run
 * with Node's own program under a release's name in place of each release, so it starts, prints and ends, and
 * nothing is installed, fetched or opened.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { spawn } from 'node:child_process';
import { createEvidence, evidenceFolder, watchPrograms } from '../tools/upgrade-evidence.js';

const root = path.resolve(import.meta.dirname, '..');
const onWindows = { skip: process.platform !== 'win32' && 'the upgrade test runs on Windows' };
const tmp = (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-evidence-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true, maxRetries: 20, retryDelay: 250 }));
  return dir;
};
const runTool = (args) => new Promise((resolve) => {
  const child = spawn(process.execPath, [path.join(root, 'tools', 'upgrade-test.js'), ...args], { cwd: root, windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
  let said = '';
  child.stdout.on('data', (c) => { said += c; });
  child.stderr.on('data', (c) => { said += c; });
  child.on('exit', (code) => resolve({ code, said }));
});

test('a run that stops before its judgement says so in its verdict, and leaves what the copy printed', onWindows, async (t) => {
  const dir = tmp(t);
  const from = path.join(dir, 'Rutba-Office-1.0.0-portable.exe');
  const to = path.join(dir, 'Rutba-Office-1.1.0-portable.exe');
  fs.copyFileSync(process.execPath, from);
  fs.writeFileSync(to, 'never started: the older one ends first');
  const out = path.join(dir, 'verdict.json');
  // An earlier run's folder is not this one's.
  fs.mkdirSync(evidenceFolder(out));
  fs.writeFileSync(path.join(evidenceFolder(out), 'old.txt'), 'an earlier run');

  const { code, said } = await runTool(['--from', from, '--to', to, '--no-feed', '--out', out]);
  assert.equal(code, 2, said);
  const verdict = JSON.parse(fs.readFileSync(out, 'utf8'));
  assert.equal(verdict.ok, false, 'a run that stopped has proved nothing');
  assert.match(verdict.failures.join('\n'), /1\.0\.0 did not record itself .*it exited with \d+/);
  assert.ok(verdict.log.some((l) => /^\d\d:\d\d:\d\d\.\d{3} starting 1\.0\.0/.test(l)), 'its lines, with their times');

  const left = evidenceFolder(out);
  assert.deepEqual(fs.readdirSync(left).sort(), ['log.txt', 'program-1.txt']);
  assert.match(fs.readFileSync(path.join(left, 'log.txt'), 'utf8'), /process \d+ \(Rutba-Office-1\.0\.0-portable\.exe\) ended with \d+/);
  assert.match(fs.readFileSync(path.join(left, 'program-1.txt'), 'utf8'), /bad option/, 'what the copy printed as it ended');
});

test('a run that cannot begin leaves a verdict that says why', onWindows, async (t) => {
  const dir = tmp(t);
  const to = path.join(dir, 'Rutba-Office-1.1.0-portable.exe');
  const nameless = path.join(dir, 'older.exe');
  for (const f of [to, nameless]) fs.writeFileSync(f, 'never started');
  const out = path.join(dir, 'verdict.json');
  const { code } = await runTool(['--from', nameless, '--to', to, '--out', out]);
  assert.equal(code, 2);
  const verdict = JSON.parse(fs.readFileSync(out, 'utf8'));
  assert.equal(verdict.ok, false);
  assert.match(verdict.failures[0], /cannot tell the version of/);
});

test('the evidence keeps the end of what each copy printed, its code, and the logs of its profile', (t) => {
  const dir = tmp(t);
  const profile = path.join(dir, 'profile');
  fs.mkdirSync(path.join(profile, 'logs'), { recursive: true });
  fs.writeFileSync(path.join(profile, 'logs', 'main.log'), 'a line of its own');
  const printed = [];
  const evidence = createEvidence({ now: () => Date.UTC(2026, 11, 1, 6, 7, 8, 9), print: (l) => printed.push(l) });
  const child = Object.assign(new EventEmitter(), { pid: 42, stdout: new EventEmitter(), stderr: new EventEmitter() });
  evidence.say('starting');
  evidence.program(child, path.join(dir, 'Rutba Office.exe'), ['--app=home']);
  child.stdout.emit('data', 'x'.repeat(200 * 1024));
  child.stderr.emit('data', 'the last words');
  child.emit('exit', 3, null);
  assert.deepEqual(printed, ['[upgrade] starting'], 'what is only noted is not printed');
  const folder = path.join(dir, 'left');
  evidence.write(folder, { profile, facts: { entries: [] } });
  const text = fs.readFileSync(path.join(folder, 'program-1.txt'), 'utf8');
  assert.match(text, /the last words$/);
  assert.ok(text.length < 70 * 1024, 'the end, not all of it');
  assert.match(text, /"code": 3/);
  assert.equal(fs.readFileSync(path.join(folder, 'log.txt'), 'utf8').split('\n')[0], '06:07:08.009 starting');
  assert.equal(fs.readFileSync(path.join(folder, 'profile-logs', 'main.log'), 'utf8'), 'a line of its own');
  assert.deepEqual(JSON.parse(fs.readFileSync(path.join(folder, 'facts.json'), 'utf8')), { entries: [] });
});

test('while an installer races a copy, each program is noted as it comes and as it goes', onWindows, async (t) => {
  const dir = tmp(t);
  const exe = path.join(dir, 'Rutba-Office-0.0.0-evidence.exe');
  fs.copyFileSync(process.execPath, exe);
  const notes = [];
  const watch = watchPrograms((l) => notes.push(l));
  t.after(() => watch.stop());
  assert.equal(await watch.ready, true, notes.join('\n'));
  const child = spawn(exe, ['-e', 'setTimeout(() => {}, 3600000)'], { stdio: 'ignore', windowsHide: true });
  t.after(() => child.kill());
  // Each wait ends when the line is there; the test's own end is only for a watch that never says it.
  const noted = async (what) => {
    for (const end = Date.now() + 5 * 60_000; !notes.some((l) => what.test(l)); await new Promise((r) => setTimeout(r, 100))) {
      if (Date.now() > end) throw new Error(`${what} was not noted`);
    }
  };
  await noted(new RegExp(`^at \\d\\d:\\d\\d:\\d\\d\\.\\d{3} running: ${child.pid} \\(parent ${process.pid}\\) .*0\\.0\\.0-evidence`));
  child.kill();
  await noted(new RegExp(`gone: ${child.pid} Rutba-Office-0\\.0\\.0-evidence\\.exe`));
});
