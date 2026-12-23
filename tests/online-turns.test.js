// The order a window's calls are done in, and what one asked twice gets.
import test from 'node:test';
import assert from 'node:assert/strict';
import { Turns, turnOf } from '../packages/office-online/src/turns.js';
import { Line } from '../packages/office-online/browser/line.js';
import { pack } from '../packages/office-online/src/wire.js';

const code = (c) => (err) => err.code === c;

/** Once it is so, however long this computer takes over it; and an end to the waiting when it never is. */
const until = async (what, said) => {
  const end = Date.now() + 20_000;
  while (!what()) {
    if (Date.now() > end) assert.fail(`it did not happen: ${said}`);
    await new Promise((r) => { setTimeout(r, 5); });
  }
};

test('calls that arrive out of order are begun in order, and a long one holds nobody up', async () => {
  const turns = new Turns();
  const begun = [];
  let finish;
  const slow = new Promise((resolve) => { finish = resolve; });
  const third = turns.take(3, async () => { begun.push(3); return 'c'; });
  const second = turns.take(2, async () => { begun.push(2); return 'b'; });
  await new Promise((r) => setImmediate(r));
  assert.deepEqual(begun, []);
  const first = turns.take(1, async () => { begun.push(1); await slow; return 'a'; });
  assert.deepEqual([await second, await third], ['b', 'c']);
  assert.deepEqual(begun, [1, 2, 3]);
  finish();
  assert.equal(await first, 'a');
});

test('a call asked again gets the answer it had, a refusal as well, and is done once', async () => {
  const turns = new Turns();
  let times = 0;
  const run = async () => { times += 1; return `answer ${times}`; };
  const [one, two] = await Promise.all([turns.take(1, run), turns.take(1, run)]);
  assert.deepEqual([one, two, await turns.take(1, run), times], ['answer 1', 'answer 1', 'answer 1', 1]);
  await assert.rejects(turns.take(2, () => { throw new Error('no such format'); }), /no such format/);
  await assert.rejects(turns.take(2, run), /no such format/);
  assert.equal(await turns.take(3, run), 'answer 2');
  turns.heard(3);
  assert.equal(turns.done.size, 0);
  assert.throws(() => turns.answerTo(3), code('conflict'));
});

test('a call whose turn never comes is let go, and may be asked again', async () => {
  const turns = new Turns({ waitMs: 20 });
  await assert.rejects(turns.take(2, async () => 'b'), code('early'));
  assert.equal(await turns.take(1, async () => 'a'), 'a');
  assert.equal(await turns.take(2, async () => 'b'), 'b');
});

test('the header a page numbers its calls with', () => {
  const at = (v) => turnOf({ headers: { 'x-office-turn': v } });
  assert.deepEqual(at(undefined), { turn: null, heard: 0 });
  assert.deepEqual(at('12 heard 9'), { turn: 12, heard: 9 });
  for (const bad of ['', '0 heard 0', '-1 heard 0', '1', '1 heard x', '1e9 heard 1']) assert.throws(() => at(bad), code('bad-request'));
});

test('each answer names the calls that were finished before it, a refusal as well', async () => {
  const turns = new Turns();
  let finish;
  const slow = new Promise((resolve) => { finish = resolve; });
  const first = turns.take(1, () => slow);
  await turns.take(2, async () => 'b');
  await assert.rejects(turns.take(3, () => { throw new Error('no'); }));
  finish('a');
  await first;
  assert.deepEqual([turns.after(2), turns.after(3), turns.after(1)], [[], [2], [2, 3]]);
  turns.heard(3);
  await turns.take(4, async () => 'd');
  assert.deepEqual(turns.after(4), []);
  assert.equal(turns.before.size, 1);
});

test('the page hands answers on in the order the work was finished, whichever comes first', async (t) => {
  const waiting = [];
  t.mock.method(globalThis, 'fetch', (at, { headers }) => new Promise((resolve) => { waiting.push({ turn: parseInt(headers['X-Office-Turn'], 10), resolve }); }));
  const line = new Line({ id: 'w', limits: { call: 1e6 }, said() {}, state() {} });
  const got = [];
  const calls = ['a', 'b', 'c', 'd', 'e'].map((name) => line.call('doc', name, {}).then((v) => got.push(v), (err) => got.push(err.code)));
  const say = (turn, after, answer) => waiting.find((w) => w.turn === turn).resolve(answer
    ? new Response(pack(answer), { headers: { 'x-office-after': after } })
    : Response.json({ error: { code: 'forbidden', message: 'No.' } }, { status: 403, headers: { 'x-office-after': after } }));
  // The third was finished after the second and the first; the fourth, a refusal, after the second only.
  say(3, '2 4 1', 'third');
  say(4, '2');
  // The fifth comes after those two and waits for nobody: once it is handed on, the page has read them and held them back.
  say(5, '', 'fifth');
  await until(() => got.length, 'an answer is handed on');
  assert.deepEqual([got, line.heard], [['fifth'], 0]);
  say(2, '', 'second');
  await until(() => got.length >= 3, 'the second is handed on, and the refusal that waited for it');
  assert.deepEqual(got, ['fifth', 'second', 'forbidden']);
  say(1, '2 4', 'first');
  await Promise.all(calls);
  assert.deepEqual([got, line.heard], [['fifth', 'second', 'forbidden', 'first', 'third'], 5]);
  await until(() => line.out.size === 0, 'nothing is waited for any more');
});

test('after a dropped line the calls are sent again in their order, and new ones wait behind them', async (t) => {
  const page = new EventTarget();
  const before = globalThis.window;
  globalThis.window = page;
  t.after(() => { globalThis.window = before; });
  let down = true;
  let sent = [];
  t.mock.method(globalThis, 'fetch', async (at, { headers }) => {
    sent.push(parseInt(headers['X-Office-Turn'], 10));
    if (down) throw new TypeError('no line');
    return new Response(pack('done'));
  });
  const line = new Line({ id: 'w', limits: { call: 1e6 }, said() {}, state() {} });
  // The first is tried a second time after the others were asked, and rests again.
  const calls = [line.call('doc', 'apply', {})];
  await until(() => line.resting.has(1), 'the first rests');
  calls.push(line.call('doc', 'apply', {}), line.call('doc', 'apply', {}));
  assert.deepEqual(sent, [1]);
  await until(() => sent.filter((turn) => turn === 1).length === 2 && line.resting.has(1), 'the first is tried again, and rests');
  down = false;
  sent = [];
  page.dispatchEvent(new Event('online'));
  assert.deepEqual(await Promise.all(calls), ['done', 'done', 'done']);
  assert.deepEqual([sent, line.heard, line.resting.size], [[1, 2, 3], 3, 0]);
});

test('calls that rest end when the window is gone', async (t) => {
  const before = globalThis.window;
  globalThis.window = new EventTarget();
  t.after(() => { globalThis.window = before; });
  let asked = 0;
  t.mock.method(globalThis, 'fetch', async () => {
    if ((asked += 1) === 1) throw new TypeError('no line');
    return Response.json({ error: { code: 'window-gone', message: 'Closed.' } }, { status: 410 });
  });
  const line = new Line({ id: 'w', limits: { call: 1e6 }, said() {}, state() {} });
  const calls = [1, 2, 3].map(() => line.call('doc', 'apply', {}));
  const ends = await Promise.allSettled(calls);
  assert.deepEqual(ends.map((e) => e.reason?.code), ['window-gone', 'window-gone', 'window-gone']);
});
