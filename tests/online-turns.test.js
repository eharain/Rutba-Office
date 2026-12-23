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

test('nothing waits for a call the page has given up, and it is not done if it comes after all', async () => {
  const turns = new Turns();
  const done = [];
  const take = (turn) => turns.take(turn, async () => { done.push(turn); return turn; });
  // The third and the fifth wait here when the page says that it has given up the second and the third.
  const [third, fifth] = [take(3), take(5)];
  const turnedAway = assert.rejects(third, code('conflict'));
  await take(1);
  turns.heard(1, [2, 3]);
  await turnedAway;
  await assert.rejects(take(2), code('conflict'));
  assert.deepEqual([await take(4), await fifth, done], [4, 5, [1, 4, 5]]);
  // Said again of one that was done, it changes nothing.
  turns.heard(1, [4]);
  assert.equal(await take(4), 4);
  assert.deepEqual([done, turns.missing.size, turns.early.size], [[1, 4, 5], 0, 0]);
});

test('the header a page numbers its calls with', () => {
  const at = (v) => turnOf({ headers: { 'x-office-turn': v } });
  assert.deepEqual(at(undefined), { turn: null, heard: 0, without: [] });
  assert.deepEqual(at('12 heard 9'), { turn: 12, heard: 9, without: [] });
  assert.deepEqual(at('12 heard 7 without 9 11'), { turn: 12, heard: 7, without: [9, 11] });
  for (const bad of ['', '0 heard 0', '-1 heard 0', '1', '1 heard x', '1e9 heard 1', '3 heard 1 without', '3 heard 1 without 2 x', '3 heard 1 without  2']) assert.throws(() => at(bad), code('bad-request'));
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

/**
 * A page and a server's own row of turns, with a network between them. `drops(turn, nth)` says which sending of a call
 * is lost on its way, and `refuses(turn, nth)` with what status something in between refuses it. `stuck` are pauses that never end
 * by themselves, so what goes on was let go by something else.
 */
function online(t, { drops = () => false, refuses = () => 0, run = (turn) => turn, stuck = [] }) {
  const page = new EventTarget();
  const before = globalThis.window;
  globalThis.window = page;
  t.after(() => { globalThis.window = before; });
  const real = globalThis.setTimeout;
  t.mock.method(globalThis, 'setTimeout', (fn, ms, ...more) => (stuck.includes(ms) ? 0 : real(fn, ms, ...more)));
  const turns = new Turns({ waitMs: 100 });
  const net = { page, sent: [], done: [], early: 0, states: [] };
  t.mock.method(globalThis, 'fetch', async (at, { headers }) => {
    const { turn, heard, without } = turnOf({ headers: { 'x-office-turn': headers['X-Office-Turn'] } });
    net.sent.push(turn);
    const nth = net.sent.filter((n) => n === turn).length;
    if (drops(turn, nth)) throw new TypeError('no line');
    const refused = refuses(turn, nth);
    if (refused) return new Response('<h1>Refused</h1>', { status: refused });
    turns.heard(heard, without);
    try {
      const answer = await turns.take(turn, async () => { net.done.push(turn); return run(turn); });
      return new Response(pack(answer), { headers: { 'x-office-after': turns.after(turn).join(' ') } });
    } catch (err) {
      net.early += 1;
      return Response.json({ error: { code: err.code, message: err.message } }, { status: 425 });
    }
  });
  net.line = new Line({ id: 'w', limits: { call: 1e6 }, said() {}, state: (now) => net.states.push(now) });
  net.call = () => net.line.call('doc', 'type', {});
  return net;
}

/** The answers to all of these, or a failure when they never come. */
const answers = async (calls) => {
  let all = null;
  Promise.all(calls).then((got) => { all = got; });
  await until(() => all, 'every call is answered');
  return all;
};

test('while the line is down one call tries it, so none waits at the server for one that did not get through', async (t) => {
  // The first is lost three times: twice without a network, and once more just as the network returns.
  const net = online(t, { drops: (turn, nth) => turn === 1 && nth <= 3, stuck: [1000, 2000, 5000] });
  const calls = [net.call()];
  await until(() => net.line.resting.has(1), 'the first rests');
  calls.push(net.call(), net.call(), net.call());
  await until(() => net.sent.length >= 2 && net.line.resting.has(1), 'the first is tried again, and rests');
  net.page.dispatchEvent(new Event('online'));
  assert.deepEqual(await answers(calls), [1, 2, 3, 4]);
  assert.deepEqual([net.sent, net.done, net.early, net.states], [[1, 1, 1, 1, 2, 3, 4], [1, 2, 3, 4], 0, ['lost', 'back']]);
});

test('a word from the server ends the pauses of the calls it waits for', async (t) => {
  // Four letters are under way when the first is lost. The others reach the server, which says that one is missing.
  const net = online(t, { drops: (turn, nth) => turn === 1 && nth === 1, stuck: [300, 1000, 2000, 5000] });
  assert.deepEqual(await answers([1, 2, 3, 4].map(() => net.call())), [1, 2, 3, 4]);
  assert.deepEqual([net.done, net.line.heard, net.line.resting.size, net.states], [[1, 2, 3, 4], 4, 0, ['lost', 'back']]);
});

test('a long call that tries the line holds the others up for a moment only', async (t) => {
  let second;
  const begun = new Promise((resolve) => { second = resolve; });
  const net = online(t, { drops: (turn, nth) => turn === 1 && nth === 1, run: async (turn) => { if (turn === 2) second(); else await begun; return turn; } });
  const first = net.call();
  await until(() => net.line.resting.has(1), 'the first rests');
  assert.deepEqual(await answers([first, net.call()]), [1, 2]);
  assert.deepEqual([net.sent, net.early], [[1, 1, 2], 0]);
});

test('a call refused on its way fails alone, and those after it are done in order and once', async (t) => {
  // The first is at work all the while, so the page cannot say that it has every answer up to the refused one.
  let finish;
  const slow = new Promise((resolve) => { finish = resolve; });
  const net = online(t, { refuses: (turn) => ({ 2: 413, 5: 403 })[turn], run: async (turn) => { if (turn === 1) await slow; return turn; } });
  const first = net.call();
  // These are under way together with the one that is refused.
  const [second, ...later] = [2, 3, 4].map(() => net.call());
  await assert.rejects(second, { code: 'too-large', message: 'That is more than the server takes at once.' });
  assert.deepEqual(await answers(later), [3, 4]);
  await assert.rejects(net.call(), { code: 'failed', message: 'The server did not answer as it should.' });
  assert.deepEqual(await answers([net.call(), net.call()]), [6, 7]);
  finish();
  assert.equal(await first, 1);
  assert.deepEqual([net.done, net.line.heard, net.sent.filter((turn) => turn === 2 || turn === 5), net.line.givenUp.size], [[1, 3, 4, 6, 7], 7, [2, 5], 0]);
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
