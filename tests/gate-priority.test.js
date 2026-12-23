// The gate runs above normal priority, itself and what it starts, so other
// work beside it does not starve its windows and timed checks (the owner,
// 13 Nov 2026: "you should learn to co exisit"). Its own processes only; no
// setting of the computer is changed, and one already higher is left alone.
import test from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { raiseOwn, raiseTrees, run, priorityNote, gateSection, listProcessesAsync, treeOf } from '../tools/gate.js';

const P = os.constants.priority;
// Not raised yet: below above-normal (a lower priority is a higher number). Windows starts a process at normal,
// or below normal when the one that started it runs so, as every step does on GitHub's Windows runner: the
// candidate run of 16 Nov 2026 read 10 there where these tests asked for 0, and the release runs them too.
const notRaised = (priority) => priority > P.PRIORITY_ABOVE_NORMAL;

// A process (and what it starts) that is the test's own and not the gate's: started by a launcher that
// ends at once, so its parent is gone. The gate running these tests walks its own tree every 10 s and
// raises what is new, and in the recorded run of 16 Nov 2026 it raised the tree below before the test
// had looked ("normal until raised"). Answers it as the gate keeps a child: { pid, startedAt }.
// Detached, or Windows ends it with the launcher (Node keeps its children in a job that closes with it); a
// console program started with no console of its own is given a window host (conhost.exe), which is the
// console's and is left out by name below. The launcher has no pipes (one would pass down to the tree and
// hold the wait open): it writes the id to a file.
async function startOutsideGate(file, args, { verbatim = false } = {}) {
  const options = { stdio: 'ignore', detached: true, windowsHide: true, windowsVerbatimArguments: verbatim };
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-priority-'));
  const idFile = path.join(dir, 'pid');
  const launcher = `const c = require('child_process').spawn(${JSON.stringify(file)}, ${JSON.stringify(args)}, ${JSON.stringify(options)}); c.unref(); require('fs').writeFileSync(${JSON.stringify(idFile)}, String(c.pid));`;
  execFileSync(process.execPath, ['-e', launcher], { stdio: 'ignore', windowsHide: true });
  const pid = Number(fs.readFileSync(idFile, 'utf8'));
  fs.rmSync(dir, { recursive: true, force: true });
  for (const end = Date.now() + LONG; Date.now() < end; await new Promise((r) => setTimeout(r, 500))) {
    const made = (await listProcessesAsync()).find((p) => p.pid === pid);
    if (made) return { pid, startedAt: made.created };
  }
  endTree(pid);
  throw new Error(`process ${pid} not seen in ten minutes`);
}
// Ends a wait that hangs. What each wait is for ends it as soon as it is there: one listing alone can take half
// a minute on a full computer, and answer nothing (B174).
const LONG = 10 * 60_000;
// What a test starts lives longer than every wait in it together; each is ended when its test is.
const LIVES = 60 * 60_000;
/** The program each id runs, lower case, as Windows names it. */
const namesOf = (ids) => new Map(execFileSync('powershell', ['-NoProfile', '-NonInteractive', '-Command', `Get-CimInstance Win32_Process -Filter "${ids.map((id) => `ProcessId=${id}`).join(' OR ')}" | ForEach-Object { "{0} {1}" -f $_.ProcessId, $_.Name }`], { encoding: 'utf8', windowsHide: true })
  .split(/\r?\n/).filter((l) => l.trim()).map((l) => { const [id, ...name] = l.trim().split(' '); return [Number(id), name.join(' ').toLowerCase()]; }));
const endTree = (pid) => { try { execFileSync('taskkill', ['/pid', String(pid), '/T', '/F'], { stdio: 'ignore' }); } catch { /* ended already */ } };

test('each process below above-normal is raised to it; one already as high or higher is left as it is', () => {
  const now = new Map([[1, P.PRIORITY_NORMAL], [2, P.PRIORITY_BELOW_NORMAL], [3, P.PRIORITY_ABOVE_NORMAL], [4, P.PRIORITY_HIGH]]);
  const set = [];
  const n = raiseOwn([1, 2, 3, 4], { get: (pid) => now.get(pid), set: (pid) => set.push(pid) });
  assert.equal(n, 2);
  assert.deepEqual(set, [1, 2]);
});

test('a process that has ended, or is not ours to raise, is passed over and the rest are raised', () => {
  const set = [];
  const n = raiseOwn([1, 2, 3], {
    get: (pid) => { if (pid === 1) throw new Error('no such process'); return P.PRIORITY_NORMAL; },
    set: (pid) => { if (pid === 2) throw new Error('access denied'); set.push(pid); },
  });
  assert.equal(n, 1);
  assert.deepEqual(set, [3]);
});

test('on this computer a process the gate started is raised for real', { skip: process.platform !== 'win32' && 'raising a priority needs the right to on Linux; the gate raises on Windows' }, async () => {
  const child = await startOutsideGate(process.execPath, ['-e', `setTimeout(() => {}, ${LIVES})`]);
  try {
    assert.ok(notRaised(os.getPriority(child.pid)), 'not raised until the gate raises it');
    assert.equal(raiseOwn([child.pid]), 1);
    assert.equal(os.getPriority(child.pid), P.PRIORITY_ABOVE_NORMAL);
    assert.equal(raiseOwn([child.pid]), 0, 'raised once');
  } finally {
    endTree(child.pid);
  }
});

test('what the gate\'s child starts is raised too: an Electron window three down, through cmd.exe, as npm starts it', { skip: process.platform !== 'win32' && 'the gate walks trees on Windows' }, async () => {
  // cmd.exe starts node, which starts node: the gate raises its child, and the walk raises the rest.
  // /s and the outer quotes: cmd.exe takes the line as it is, quotes and all.
  const inner = `require('child_process').spawn(process.execPath, ['-e', 'setTimeout(() => {}, ${LIVES})'], { stdio: 'ignore' }); setTimeout(() => {}, ${LIVES})`;
  const child = await startOutsideGate('cmd.exe', ['/d', '/s', '/c', `""${process.execPath}" -e "${inner}""`], { verbatim: true });
  try {
    // The gate's own listing, taken once it has answered. On a busy computer one listing can pass its 30 s and
    // answer nothing (the gate then walks again ten seconds later), and the old processes here held only 30 s,
    // so a slow listing could also see them gone: either gave the 0 raised in the unit run of 14 Nov 2026 05:12
    // (36 s). A listing that answered also keeps "not walked again" from passing on an empty one.
    let last = [];
    const listed = async () => {
      for (const end = Date.now() + LONG; Date.now() < end; await new Promise((r) => setTimeout(r, 1000))) {
        const procs = await listProcessesAsync();
        if (procs.length) { last = procs; return procs; }
      }
      throw new Error('no listing of the processes in ten minutes');
    };
    // Until the grandchild has started and the listing shows all three, with a long outer limit: beside the
    // rest of the suite a fixed ten seconds ran out before it did (D-2026-11-13-20: wait on the signal).
    let tree = [];
    let names = new Map();
    const until = Date.now() + LONG;
    while (tree.length < 3 && Date.now() < until) {
      await new Promise((r) => setTimeout(r, 250));
      // Walked, not raised: what the tree holds now, the console's window host left out.
      let walked = [];
      await raiseTrees([child], { list: listed, raise: (ids) => { walked = ids; return 0; } });
      names = walked.length ? namesOf(walked) : new Map();
      tree = walked.filter((id) => names.get(id) !== 'conhost.exe');
    }
    assert.equal(tree.length, 3, `cmd.exe, node and its node: ${tree.map((id) => names.get(id)).join(', ')}`);
    assert.deepEqual(tree.map((id) => names.get(id)), ['cmd.exe', 'node.exe', 'node.exe']);
    assert.ok(tree.every((id) => notRaised(os.getPriority(id))), 'none raised until the gate raises them');
    const skip = new Set();
    let raisedNow = [];
    const raised = await raiseTrees([child], { skip, list: listed, raise: (ids) => { raisedNow = ids; return raiseOwn(ids); } });
    assert.ok(tree.every((id) => raisedNow.includes(id)), 'the walk reached all three');
    assert.equal(raised, raisedNow.length, 'and raised each it reached');
    assert.ok(tree.every((id) => os.getPriority(id) === P.PRIORITY_ABOVE_NORMAL), 'each of them above normal');
    assert.equal(await raiseTrees([child], { skip, list: listed }), 0, 'those walked once are not walked again');
    // And not for want of seeing them: the listing that walk read holds all three.
    assert.deepEqual(treeOf(child.pid, child.startedAt, last).filter((id) => names.get(id) !== 'conhost.exe').sort(), [...tree].sort(), 'the second walk saw the three');
  } finally {
    // The whole tree ended, as the gate ends its own.
    endTree(child.pid);
  }
});

test('an id Windows gave to a new process of the gate\'s is walked as new, not passed over as the one before it', async () => {
  // The gate's child 1 started 5 at 2000; that 5 ended, and a later child of 1 was given the id 5 at 9000.
  const first = [{ pid: 1, ppid: 0, created: 1000 }, { pid: 5, ppid: 1, created: 2000 }];
  const later = [{ pid: 1, ppid: 0, created: 1000 }, { pid: 5, ppid: 1, created: 9000 }];
  const child = { pid: 1, startedAt: 1000 };
  const skip = new Set();
  const asked = [];
  const raise = (ids) => { asked.push(ids); return ids.length; };
  assert.equal(await raiseTrees([child], { skip, list: async () => first, raise }), 2);
  assert.equal(await raiseTrees([child], { skip, list: async () => first, raise }), 0, 'the same two are not walked again');
  assert.equal(await raiseTrees([child], { skip, list: async () => later, raise }), 1);
  assert.deepEqual(asked.at(-1), [5]);
});

test('the record says the gate\'s processes ran above normal priority, as it says --no-settle, and nothing when they did not', () => {
  const counts = { 'verify:apps': { passed: 10, of: 10 } };
  const at = { version: '9.9.9', date: '2026-11-13', platform: 'win32', arch: 'x64' };
  assert.equal(priorityNote(null), '');
  assert.equal(priorityNote(['normal']), '');
  assert.doesNotMatch(gateSection(counts, { ...at, priority: ['normal'] }), /priority/);
  const raised = gateSection(counts, { ...at, priority: ['raised'] }).replace(/\s+/g, ' ');
  assert.match(raised, /The gate raised its own processes on this computer to above normal priority \(those that lived past its ten-second walk\), beside whatever else the computer was doing; every budget and limit is as before\./);
  const mixed = gateSection(counts, { ...at, priority: ['normal', 'raised'] }).replace(/\s+/g, ' ');
  assert.match(mixed, /For part of the run \(a resumed one\), the gate raised its own processes/);
});

test('the gate\'s run, imported by a test, raises nothing: only the gate run as a command does', async () => {
  const before = os.getPriority();
  const out = await run(process.execPath, ['-e', 'console.log(require("os").getPriority())'], {}, { shell: false, whole: true });
  assert.equal(out.code, 0);
  assert.ok(notRaised(Number(out.tail.trim())), `the process it ran was not raised: ${out.tail.trim()}`);
  assert.equal(os.getPriority(), before);
});
