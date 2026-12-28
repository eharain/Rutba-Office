// A spoken line is made once and kept until its words, voice or speed change
// (S94), with a limit on how much is held, and the lines can be made before
// they are read.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { MadeLines, MOST_HELD } from '../apps/desktop/renderer/studio/made-lines.js';

const line = (text, more = {}) => ({ text, voice: 'hamid', speed: 1, language: 'ur', ...more });
const sound = (n = 100) => ({ samples: new Float32Array(n).fill(0.1), rate: 24000, seconds: n / 24000 });
function maker({ size = () => 100, most } = {}) {
  const made = [];
  const lines = new MadeLines({ most, make: async (l) => { made.push(`${l.voice} ${l.speed} ${l.text}`); return sound(size(l)); } });
  return { made, lines };
}

test('a line read again is not made again, until its words, voice or speed change', async () => {
  const { made, lines } = maker();
  const first = await lines.get(line('One'));
  assert.equal(await lines.get(line('One')), first);
  assert.equal(made.length, 1);
  await lines.get(line('One.'));
  await lines.get(line('One', { voice: 'zoya' }));
  await lines.get(line('One', { speed: 1.25 }));
  assert.deepEqual(made, ['hamid 1 One', 'hamid 1 One.', 'zoya 1 One', 'hamid 1.25 One']);
  // Changed back, the first is still there.
  await lines.get(line('One'));
  assert.equal(made.length, 4);
});

test('a line asked for while it is being made is made once', async () => {
  const { made, lines } = maker();
  const [a, b] = await Promise.all([lines.get(line('One')), lines.get(line('One'))]);
  assert.equal(a, b);
  assert.equal(made.length, 1);
});

test('a line that failed, or came with no sound, is made again when it is asked for', async () => {
  let n = 0;
  const lines = new MadeLines({ make: async () => { n += 1; if (n === 1) throw new Error('stopped'); return sound(n === 2 ? 0 : 100); } });
  await assert.rejects(lines.get(line('One')), /stopped/);
  assert.equal((await lines.get(line('One'))).samples.length, 0);
  assert.equal(lines.has(line('One')), false);
  assert.equal((await lines.get(line('One'))).samples.length, 100);
  assert.equal(lines.has(line('One')), true);
});

test('what is held has a limit: the lines not used for longest go first', async () => {
  const { made, lines } = maker({ most: 300 });
  for (const t of ['One', 'Two', 'Three']) await lines.get(line(t));
  await lines.get(line('One'));
  await lines.get(line('Four'));
  assert.equal(lines.held, 300);
  assert.deepEqual(['One', 'Two', 'Three', 'Four'].map((t) => lines.has(line(t))), [true, false, true, true]);
  assert.equal(made.length, 4);
  // A line longer than all the room is read, and pushes nothing out.
  const big = maker({ most: 300, size: (l) => (l.text === 'Long' ? 301 : 100) });
  await big.lines.get(line('One'));
  assert.equal((await big.lines.get(line('Long'))).samples.length, 301);
  assert.deepEqual([big.lines.has(line('One')), big.lines.has(line('Long')), big.lines.held], [true, false, 100]);
  assert.equal(MOST_HELD * 4 < 60e6, true);
});

test('the lines are made before they are read: each once, the reading then makes none', async () => {
  const { made, lines } = maker();
  const all = ['One', 'Two', 'One', 'Three'].map((t) => line(t));
  await lines.get(all[1]);
  const said = [];
  assert.equal(await lines.ahead(all, { onLine: (i) => said.push(i) }), 4);
  assert.deepEqual(said, [0, 3]);
  assert.equal(made.length, 3);
  for (const l of all) await lines.get(l);
  assert.equal(made.length, 3);
});

test('making ahead stops when it is told to, and before it would throw away its own first line', async () => {
  const { made, lines } = maker();
  let go = true;
  assert.equal(await lines.ahead(['One', 'Two', 'Three'].map((t) => line(t)), { alive: () => go, onLine: (i) => { if (i === 1) go = false; } }), 2);
  assert.equal(made.length, 2);
  const small = maker({ most: 200 });
  const all = ['One', 'Two', 'Three'].map((t) => line(t));
  assert.equal(await small.lines.ahead(all), 2);
  assert.equal(small.lines.has(all[0]), true);
});

test('reading the lines, hearing one, and reading again all take the kept line', () => {
  const run = fs.readFileSync(new URL('../apps/desktop/renderer/studio/spoken-run.js', import.meta.url), 'utf8');
  assert.equal(run.match(/makeLine\(/g).length, 1, 'only the store of made lines asks the voice');
  assert.match(run, /new MadeLines\(\{ make: \(line\) => makeLine\(shellRef\.current, line\) \}\)/);
});
