// The order a window's calls are done in, and what one asked twice gets.
import test from 'node:test';
import assert from 'node:assert/strict';
import { Turns, turnOf } from '../packages/office-online/src/turns.js';

const code = (c) => (err) => err.code === c;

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
