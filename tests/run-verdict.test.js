// A run of the window checks passes only on a total it printed (B173).
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import fs from 'node:fs';
import path from 'node:path';
import { PassThrough } from 'node:stream';
import { outputEnded, runVerdict, totalReader } from '../apps/desktop/build/run-verdict.js';

const ROOT = path.join(import.meta.dirname, '..');
const read = (...pieces) => { const r = totalReader(); for (const p of pieces) r.read(p); return r.total(); };

test('a run that quit under the checks with code 0 and printed no total is failed, and says why', () => {
  // The end of the Talk run of 23 Dec 2026, which ended with 0 after its first block of two.
  const total = read('ok   notifications: Decline stops the ring\n', '     [closed] the word window (#1) at 23:40:16 \u2014 not by the checks\n     [before-quit] the application is quitting under the checks\n     [exit] the process ended with 0\n');
  assert.equal(total, null);
  const v = runVerdict({ code: 0, total });
  assert.equal(v.code, 1);
  assert.match(v.said, /ended before its total/);
  assert.equal(runVerdict({ code: 0, total, gate: true }).code, 1, 'in a lane of the gate too');
});

test('the total is read however the output is cut, and only from a line of its own', () => {
  assert.deepEqual(read('ok   a\n\n89/8', '9 application che', 'cks passed\r\n     [exit] the process ended with 0\n'), { passed: 89, of: 89 });
  assert.deepEqual(read('4/4 application checks passed'), { passed: 4, of: 4 }, 'a last line with no end');
  assert.equal(read('ok   the log says "4/4 application checks passed"\n'), null);
});

test('a total with a failure or with no check at all is no pass; the gate judges its own empty lanes', () => {
  assert.equal(runVerdict({ code: 0, total: { passed: 88, of: 89 } }).code, 1);
  assert.match(runVerdict({ code: 0, total: { passed: 0, of: 0 } }).said, /no check ran/);
  assert.equal(runVerdict({ code: 0, total: { passed: 0, of: 0 }, gate: true }).code, 0);
  assert.deepEqual(runVerdict({ code: 0, total: { passed: 89, of: 89 } }), { code: 0, said: null });
});

test('a run that failed keeps its own code', () => {
  assert.equal(runVerdict({ code: 1, total: { passed: 88, of: 89 } }).code, 1);
  assert.equal(runVerdict({ code: 7014, total: null }).code, 7014);
});

test('both runners end on the verdict, and a run of named blocks holds a window open', () => {
  for (const f of ['verify-apps-run.js', 'verify-packs-run.js']) {
    const text = fs.readFileSync(path.join(ROOT, 'apps/desktop/build', f), 'utf8');
    assert.match(text, /runVerdict\(\{/, f);
    assert.match(text, /totals\.read\(chunk/, f);
  }
  const checks = fs.readFileSync(path.join(ROOT, 'apps/desktop/main/verify-apps.js'), 'utf8');
  assert.match(checks, /if \(only\.length \|\| appsOnly\.length \|\| partIds\.length \|\| skipIds\.length \|\| lane === 'machine'\) \{\s*const \{ BrowserWindow \}/);
});

test('the rest of the output is waited for once the process has ended, and a pipe still held does not hold the run', async () => {
  const ended = spawn(process.execPath, ['-e', 'process.stdout.write("x".repeat(300000) + "\\n4/4 application checks passed\\n")'], { stdio: ['ignore', 'pipe', 'ignore'] });
  const totals = totalReader();
  ended.stdout.on('data', (c) => totals.read(c.toString()));
  await once(ended, 'exit');
  await outputEnded(ended.stdout);
  assert.deepEqual(totals.total(), { passed: 4, of: 4 });
  const held = new PassThrough();
  await outputEnded(held, 20);
});
