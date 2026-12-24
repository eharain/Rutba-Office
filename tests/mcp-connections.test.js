// Who is connected to the AI tools (mcp/access.js, mcp/remote.js): an entry
// counts only while the very process that made it runs, the network's quiet
// sessions leave the list, and Disconnect stops the AI tools' own process and
// nothing else. Real processes are started and stopped here, all this test's.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { CONNECTIONS_FILE, writeConnection, readConnections, endConnection, sameProcess, connectionKeeper, connectionList } from '../apps/desktop/main/mcp/access.js';
import { describeProcesses, isToolsCommand } from '../apps/desktop/main/mcp/processes.js';
import { createChannelServer, createChannelClient } from '../apps/desktop/main/mcp/channel.js';
import { createRemote, SESSION_QUIET, SESSION_REPLACED, SESSION_IDLE } from '../apps/desktop/main/mcp/remote.js';
import { createAnswers } from '../apps/desktop/renderer/ai-tools-answers.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const access = pathToFileURL(path.join(root, 'apps/desktop/main/mcp/access.js')).href;
const temp = () => fs.mkdtempSync(path.join(os.tmpdir(), 'ai-conn-'));
const file = (dir) => JSON.parse(fs.readFileSync(path.join(dir, CONNECTIONS_FILE), 'utf8'));
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
// How long a test waits for something that must come: the thing itself ends the wait, and this only ends a test
// that hangs. On a full computer a process alone can take longer than 20 s to start and be seen (B174).
const LONG = 5 * 60_000;
const until = async (fn, what, ms = LONG) => {
  const end = Date.now() + ms;
  for (;;) {
    const got = await fn();
    if (got) return got;
    if (Date.now() > end) assert.fail(`waited for ${what}`);
    await wait(50);
  }
};

/**
 * What `fn` answers once Windows has said. The program gives Windows 15 s to say which program holds a number,
 * and a full computer can pass that: the program then changes nothing, says so, and asks again another time.
 * So these tests ask again too. Only for want of an answer: any other error, and any answer, is the test's.
 */
const answered = async (fn) => {
  for (const end = Date.now() + LONG; ; await wait(250)) {
    try {
      return await fn();
    } catch (err) {
      const unanswered = err?.killed === true || /could not check which program/.test(String(err?.message));
      if (!unanswered || Date.now() > end) throw err;
    }
  }
};

/** A process of this test's, running the script at `at`, that says when it started. */
async function program(t, at) {
  fs.mkdirSync(path.dirname(at), { recursive: true });
  fs.writeFileSync(at, 'process.stdout.write(`${Math.round(Date.now() - process.uptime() * 1000)}\\n`);\nsetInterval(() => {}, 1000);\n');
  const child = spawn(process.execPath, [at], { stdio: ['ignore', 'pipe', 'inherit'] });
  const gone = new Promise((r) => child.once('exit', r));
  t.after(() => { child.kill('SIGKILL'); });
  const started = Number(await new Promise((r) => child.stdout.once('data', r)));
  return { pid: child.pid, started, child, gone };
}

const entry = (p, extra = {}) => ({ client: 'Test app', where: 'this computer', since: new Date().toISOString(), last: null, started: p.started, ...extra });

test('an entry counts only while the very process that made it runs', async (t) => {
  const dir = temp();
  const p = await program(t, path.join(dir, 'other.js'));
  const found = (await answered(() => describeProcesses([p.pid]))).get(p.pid);
  assert.ok(sameProcess(p, found), `the system's start ${found?.started} is the process's own ${p.started}`);
  assert.match(found.command, /other\.js/);

  writeConnection(dir, p.pid, entry(p));
  assert.equal((await readConnections(dir)).length, 1);

  // Stopped by force: its own exit handler never runs.
  p.child.kill('SIGKILL');
  await p.gone;
  assert.deepEqual(await readConnections(dir), []);
  assert.deepEqual(file(dir), {}, 'and it is taken out of the file');
});

test('a number used again does not bring an old entry back', async (t) => {
  const dir = temp();
  const p = await program(t, path.join(dir, 'other.js'));
  // Left by a process that had this number an hour before the one that has it now.
  writeConnection(dir, p.pid, entry(p, { started: p.started - 60 * 60_000 }));
  // Kept while Windows has not answered (the test on that is below), and gone once it has.
  await until(async () => (await readConnections(dir)).length === 0, 'the old entry to go');
  assert.deepEqual(file(dir), {});
  assert.doesNotThrow(() => process.kill(p.pid, 0), 'it went for its start time: the number is still in use');
});

test('a file from 2.29, with no start times, is stale', async () => {
  const dir = temp();
  // This test's own number, running: before, that alone counted.
  fs.writeFileSync(path.join(dir, CONNECTIONS_FILE), JSON.stringify({
    [process.pid]: { pid: process.pid, client: 'An old entry', where: 'this computer', since: '2026-01-01T00:00:00.000Z', last: null },
    999999: { pid: 999999, client: 'Another', where: 'this computer', since: '2026-01-01T00:00:00.000Z', last: null },
  }, null, 2));
  assert.deepEqual(await readConnections(dir), []);
  assert.deepEqual(file(dir), {});
});

test('when the system cannot be asked nothing is taken for gone, and a checked entry is not asked about again at once', async () => {
  const dir = temp();
  writeConnection(dir, 4242, entry({ started: 1_000_000 }));
  const failing = async () => { throw new Error('no'); };
  assert.equal((await readConnections(dir, { isAlive: () => true, describe: failing })).length, 1);
  assert.equal(Object.keys(file(dir)).length, 1);
  let asked = 0;
  const describe = async () => { asked++; return new Map([[4242, { started: 1_000_000, command: 'x' }]]); };
  const seen = new Map();
  for (let i = 0; i < 3; i++) assert.equal((await readConnections(dir, { isAlive: () => true, describe, seen })).length, 1);
  assert.equal(asked, 1);
  assert.deepEqual(await readConnections(dir, { isAlive: () => false, describe, seen }), [], 'a process that has ended goes at once all the same');
});

test('processes writing at once lose no entry and leave a whole file', async () => {
  const dir = temp();
  const go = path.join(dir, 'go');
  const writer = path.join(dir, 'writer.mjs');
  fs.writeFileSync(writer, `
    import fs from 'node:fs';
    import { writeConnection } from ${JSON.stringify(access)};
    while (!fs.existsSync(${JSON.stringify(go)})) await new Promise((r) => setTimeout(r, 5));
    for (let i = 0; i < 25; i++) writeConnection(${JSON.stringify(dir)}, process.pid, { client: 'w', started: 1, lastTool: String(i) });
  `);
  const writers = Array.from({ length: 6 }, () => spawn(process.execPath, [writer], { stdio: ['ignore', 'ignore', 'inherit'] }));
  const gone = writers.map((w) => new Promise((r) => w.once('exit', r)));
  await wait(500);
  fs.writeFileSync(go, '');
  assert.deepEqual(await Promise.all(gone), writers.map(() => 0));
  const all = file(dir);
  assert.deepEqual(Object.keys(all).map(Number).sort(), writers.map((w) => w.pid).sort());
  assert.ok(Object.values(all).every((e) => e.lastTool === '24'), 'every one has its own last word');
  assert.deepEqual(fs.readdirSync(dir).filter((n) => /\.(lock|tmp)$/.test(n)), []);
});

test('Rutba Office does not stand still while another process is writing the list: its own changes follow, in order', async () => {
  const dir = temp();
  writeConnection(dir, 11, entry({ started: 1 }));
  const lock = path.join(dir, `${CONNECTIONS_FILE}.lock`);
  fs.writeFileSync(lock, 'another');
  const keeper = connectionKeeper(dir);
  const one = {};
  const began = performance.now();
  keeper.said({ pid: 21, entry: entry({ started: 2 }, { client: 'First word' }) }, one);
  keeper.said({ pid: 21, entry: entry({ started: 2 }, { client: 'Last word' }) }, one);
  const list = readConnections(dir, { isAlive: () => false, held: keeper.held });
  const took = performance.now() - began;
  assert.ok(took < 1000, `back at once (${Math.round(took)} ms), not after the three seconds a turn is waited for`);
  assert.deepEqual(Object.keys(file(dir)), ['11'], 'nothing written while the other has the file');
  fs.rmSync(lock);
  await list;
  assert.deepEqual(Object.entries(file(dir)).map(([pid, e]) => [pid, e.client]), [['21', 'Last word']], 'both written, and the ended one gone');
  keeper.closed(one, false);
  assert.deepEqual(file(dir), {}, 'with nobody in the way, written at once');
  assert.deepEqual(fs.readdirSync(dir).filter((n) => /\.(lock|tmp)$/.test(n)), []);
});

test('the channel closing ends the entry at once, and twenty coming and going leave one', async (t) => {
  const dir = temp();
  const keeper = connectionKeeper(dir);
  const channel = createChannelServer({ folder: dir, onClose: (c, stopping) => keeper.closed(c, stopping), handle: async (method, params, client) => { keeper.said(params, client); return null; } });
  await channel.start();
  t.after(() => channel.stop());
  for (let n = 1; n <= 20; n++) {
    const client = createChannelClient({ folder: dir, timeoutMs: 5000 });
    await client.request('connection', { pid: 500_000 + n, entry: entry({ started: n }, { client: `App ${n}` }) });
    if (n < 20) client.close();
    else t.after(() => client.close());
  }
  await until(() => Object.keys(file(dir)).length === 1, 'the closed ones to go');
  assert.equal(file(dir)[500_020].client, 'App 20');
  assert.ok(keeper.held(500_020));
  // Held: listed with no question to the system.
  assert.equal((await readConnections(dir, { held: keeper.held, describe: async () => assert.fail('asked') })).length, 1);
  // Rutba Office closing its channel says nothing about who is running.
  await channel.stop();
  await wait(50);
  assert.equal(Object.keys(file(dir)).length, 1);
});

/** The AI tools' own process, as an AI app starts it, on a profile folder of the test's. */
function tools(t, dir) {
  const child = spawn(process.execPath, [path.join(root, 'apps/desktop/main/mcp/node.js')], { env: { ...process.env, RUTBA_OFFICE_PROFILE: dir }, stdio: ['pipe', 'pipe', 'pipe'] });
  const gone = new Promise((r) => child.once('exit', r));
  t.after(() => { child.kill('SIGKILL'); });
  let err = '';
  child.stderr.on('data', (d) => { err += d; });
  child.stdout.resume();
  child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'Real app', version: '1.0' } } })}\n`);
  return { child, gone, said: () => err };
}

test('the tools’ own process: listed by its start time, gone when stopped by force, and stopped by Disconnect', async (t) => {
  const dir = temp();
  const listed = () => readConnections(dir);

  const first = tools(t, dir);
  await until(async () => (await listed()).some((c) => c.client === 'Real app'), `the entry (${first.said()})`);
  first.child.kill('SIGKILL');
  await first.gone;
  assert.deepEqual(await listed(), []);

  const second = tools(t, dir);
  const [c] = await until(async () => { const l = await listed(); return l.length ? l : null; }, `the entry (${second.said()})`);
  assert.equal(c.pid, second.child.pid);
  assert.ok(isToolsCommand((await answered(() => describeProcesses([c.pid]))).get(c.pid).command));
  assert.equal(await answered(() => endConnection(dir, c.pid)), true);
  await second.gone;
  assert.deepEqual(await listed(), []);
});

test('the tools’ process with Rutba Office open: its entry ends the moment it is stopped by force', async (t) => {
  const dir = temp();
  const keeper = connectionKeeper(dir);
  const channel = createChannelServer({
    folder: dir,
    onClose: (c, stopping) => keeper.closed(c, stopping),
    handle: async (method, params, client) => {
      if (method === 'connection') keeper.said(params, client);
      return method === 'settings' ? {} : null;
    },
  });
  await channel.start();
  t.after(() => channel.stop());
  const one = tools(t, dir);
  await until(() => keeper.held(one.child.pid), `the channel (${one.said()})`);
  assert.equal(file(dir)[one.child.pid].client, 'Real app');
  assert.ok(file(dir)[one.child.pid].started > 0);
  one.child.kill('SIGKILL');
  await until(() => !(one.child.pid in file(dir)), 'the entry to go');
});

test('Disconnect stops nothing but the AI tools’ own process, and only the one that made the entry', async (t) => {
  const dir = temp();
  const other = await program(t, path.join(dir, 'other.js'));
  writeConnection(dir, other.pid, entry(other));
  assert.equal(await answered(() => endConnection(dir, other.pid)), false, 'another program is left running');
  assert.doesNotThrow(() => process.kill(other.pid, 0));
  assert.deepEqual(file(dir), {});

  // The tools' own command, holding the number of an entry made before it started.
  const later = await program(t, path.join(dir, 'mcp', 'node.js'));
  writeConnection(dir, later.pid, entry(later, { started: later.started - 60 * 60_000 }));
  assert.equal(await answered(() => endConnection(dir, later.pid)), false);
  assert.doesNotThrow(() => process.kill(later.pid, 0));

  // The system cannot say: nothing is stopped, and the person is told.
  writeConnection(dir, later.pid, entry(later));
  await assert.rejects(endConnection(dir, later.pid, { describe: async () => { throw new Error('no'); } }), /nothing was stopped/);
  assert.equal(Object.keys(file(dir)).length, 1);

  // Never its own process, and never a number that is not on the list.
  const killed = [];
  writeConnection(dir, process.pid, entry({ started: 1 }));
  assert.equal(await endConnection(dir, process.pid, { kill: (p) => killed.push(p) }), false);
  assert.equal(await endConnection(dir, other.pid, { kill: (p) => killed.push(p) }), false);
  assert.deepEqual(killed, []);

  assert.equal(await answered(() => endConnection(dir, later.pid)), true);
  await later.gone;
});

/** A network listener with its clock in the test's hands. */
async function network(t) {
  let clock = 1_800_000_000_000;
  const on = new Map();
  const remote = createRemote({
    tools: { list: () => [{ name: 'ping_tool', description: 'x', inputSchema: { type: 'object' } }], call: async () => ({ content: [] }) },
    version: '1', instructions: '', allowed: () => ({ open: true }), key: () => 'k',
    onSession: (id, e) => (e ? on.set(id, e) : on.delete(id)),
    now: () => clock,
  });
  const { port } = await remote.start(0);
  t.after(() => remote.stop());
  const post = async (body, session) => {
    const res = await fetch(`http://127.0.0.1:${port}/mcp`, { method: 'POST', headers: { authorization: 'Bearer k', 'content-type': 'application/json', ...(session ? { 'mcp-session-id': session } : {}) }, body: JSON.stringify(body) });
    await res.arrayBuffer();
    return { status: res.status, session: res.headers.get('mcp-session-id') };
  };
  const join = async (name = 'Net app') => (await post({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name, version: '1' } } })).session;
  const call = (session) => post({ jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'ping_tool', arguments: {} } }, session);
  const ping = (session) => post({ jsonrpc: '2.0', id: 3, method: 'ping' }, session);
  return { remote, on, post, join, call, ping, pass: (ms) => { clock += ms; remote.sweep(); } };
}

test('over the network twenty reconnects leave one entry, and two copies at work both stay', async (t) => {
  const net = await network(t);
  let last = null;
  for (let i = 0; i < 20; i++) { last = await net.join(); net.pass(1000); }
  assert.equal(net.remote.sessions().length, 1);
  assert.equal(net.on.size, 1);
  assert.equal(net.remote.sessions()[0].id, last);

  // A second copy of the same app while the first is at work.
  await net.call(last);
  const second = await net.join();
  await net.call(second);
  assert.equal(net.remote.sessions().length, 2);
  // Another app from the same address replaces nothing.
  await net.join('Other app');
  assert.equal(net.remote.sessions().length, 3);
});

test('over the network a quiet session leaves the list, comes back when it speaks, and is forgotten after an hour', async (t) => {
  const net = await network(t);
  const one = await net.join();
  net.pass(SESSION_QUIET - 1000);
  assert.equal(net.remote.sessions().length, 1);
  net.pass(2000);
  assert.equal(net.remote.sessions().length, 0);
  assert.equal(net.on.size, 0);
  // Still the app's session: it speaks, and is listed again.
  assert.equal((await net.call(one)).status, 200);
  assert.equal(net.remote.sessions().length, 1);

  // One the same app has come after goes sooner.
  const two = await net.join();
  assert.equal(net.remote.sessions().length, 2, 'the first was at work just now');
  await net.ping(two);
  net.pass(SESSION_REPLACED + 1000);
  assert.deepEqual(net.remote.sessions().map((s) => s.id), [two]);
  assert.equal((await net.ping(one)).status, 200, 'and it still works');
  assert.equal(net.remote.sessions().length, 2);

  net.pass(SESSION_IDLE + 1000);
  assert.equal((await net.call(one)).status, 404);
  assert.equal((await net.call(two)).status, 404);
});

test('over the network Disconnect ends the session: its id is not known after', async (t) => {
  const net = await network(t);
  const one = await net.join();
  const two = await net.join('Other app');
  assert.equal(net.remote.end(one), true);
  assert.deepEqual(net.remote.sessions().map((s) => s.id), [two]);
  assert.equal((await net.call(one)).status, 404);
  assert.equal((await net.call(two)).status, 200);
  assert.ok(await net.join(), 'the app may connect again');
});

test('over the network Clear all ends a session that is off the list too', async (t) => {
  const net = await network(t);
  const quiet = await net.join();
  net.pass(SESSION_QUIET + 1000);
  const shown = await net.join('Other app');
  assert.deepEqual(net.remote.sessions().map((s) => s.id), [shown]);
  net.remote.endAll();
  assert.equal(net.remote.sessions().length, 0);
  assert.equal(net.on.size, 0);
  assert.equal((await net.call(quiet)).status, 404, 'the quiet one does not come back');
  assert.equal((await net.call(shown)).status, 404);
});

test('the list is answered at once while the system is slow to say, and an ended entry does not come back with a late answer', async () => {
  const dir = temp();
  const made = { started: 1_800_000_000_000 };
  writeConnection(dir, 11, entry(made));
  writeConnection(dir, 12, entry(made));
  const asked = [];
  const list = connectionList(dir, { isAlive: () => true, describe: () => new Promise((resolve) => asked.push(resolve)) });
  const answer = () => asked.shift()(new Map([[11, made], [12, made]]));
  const pids = (l) => l.map((c) => c.pid).sort();

  // The system has not answered: at once still does, with what was last read.
  assert.deepEqual(await list.atOnce(), []);
  const first = list.read();
  answer();
  assert.deepEqual(pids(await first), [11, 12]);
  // Both checked just now, so nothing has to be asked.
  assert.deepEqual(pids(await list.atOnce()), [11, 12]);
  assert.equal(asked.length, 0);

  // A reading begun before one was ended answers after it: the ended one stays off.
  writeConnection(dir, 13, entry(made));
  const late = list.read();
  writeConnection(dir, 11, null);
  list.drop([11]);
  asked.shift()(new Map([[13, made]]));
  await late;
  assert.deepEqual(pids(await list.atOnce()), [12, 13]);
});

test('while the system is slow to say, the list answered at once leaves out an app whose process has gone', async () => {
  const dir = temp();
  const made = { started: 1_800_000_000_000 };
  writeConnection(dir, 21, entry(made));
  writeConnection(dir, 22, entry(made));
  const asked = [];
  const running = new Set([21, 22]);
  let clock = 1_800_000_100_000;
  const list = connectionList(dir, { isAlive: (pid) => running.has(pid), describe: () => new Promise((resolve) => asked.push(resolve)), now: () => clock });
  const pids = (l) => l.map((c) => c.pid).sort();

  const first = list.read();
  asked.shift()(new Map([[21, made], [22, made]]));
  assert.deepEqual(pids(await first), [21, 22]);

  // Long enough after that the system is asked again, and this time it takes its time.
  clock += 60 * 60 * 1000;
  assert.deepEqual(pids(await list.atOnce()), [21, 22]);
  assert.equal(asked.length, 1, 'the system is being asked');

  // One of the two ends before the system has answered: it is off the list at once, and the other stays.
  running.delete(21);
  assert.deepEqual(pids(await list.atOnce()), [22]);
  assert.deepEqual(pids(await list.atOnce()), [22]);
  assert.equal(asked.length, 1, 'and the system is not asked a second time meanwhile');

  // The late answer still names it, as it was when asked. It does not come back.
  asked.shift()(new Map([[21, made], [22, made]]));
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(pids(await list.atOnce()), [22]);
  assert.deepEqual(pids(await list.read()), [22]);
});

test('an answer asked for before a press, or before it was answered, is not shown', async () => {
  const answers = createAnswers();
  const held = () => { let done; const got = new Promise((r) => { done = r; }); return { fn: () => got, done }; };

  const before = held();
  const early = answers.ask(before.fn);
  const off = held();
  const pressed = answers.press(off.fn);
  const during = held();
  const meanwhile = answers.ask(during.fn);
  off.done('off');
  assert.equal(await pressed, 'off');
  before.done('always, as it was');
  during.done('the app just disconnected');
  assert.equal(await early, null);
  assert.equal(await meanwhile, null);
  assert.equal(await answers.ask(async () => 'now'), 'now');

  // Of two presses the later one is shown, whichever answers last.
  const one = held();
  const two = held();
  const first = answers.press(one.fn);
  const second = answers.press(two.fn);
  two.done('second');
  one.done('first');
  assert.equal(await second, 'second');
  assert.equal(await first, null);
});
