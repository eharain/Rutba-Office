// The live sound's time on the picture's clock (B195). The encoder counts
// samples and nothing else, so lost samples and a device's own speed must be
// put right from the track's stamps, or the sound leaves the picture for good.
import test from 'node:test';
import assert from 'node:assert/strict';
import { SoundClock } from '../apps/desktop/renderer/apps/broadcast/sound-clock.js';

/** The sound of `seconds` in pieces of 10 ms; answers how far each made piece's time is from when it was heard. */
function run({ seconds, rate = 1, lost = () => false, late = () => 3, uneven = 0 }) {
  const clock = new SoundClock();
  const START = 1641000; // the track's clock begins elsewhere
  const heardAt = []; // for each millisecond of samples taken in, when it was heard
  const out = [];
  let made = 0;
  let k = 0;
  for (let at = 0; at < seconds * 1000; at += 10 / rate) {
    k += 1;
    if (lost(at)) continue;
    clock.piece({ stamp: START + at + uneven * ((k * 7) % 3 - 1), length: 10, now: at + late(at) });
    for (let i = 0; i < 10; i += 1) heardAt.push(at + i / rate);
    while (made + 1024 / 48 <= heardAt.length) {
      out.push({ time: clock.time(START + (uneven ? uneven * ((1 * 7) % 3 - 1) : 0) + made), heard: heardAt[Math.floor(made)] });
      made += 1024 / 48;
    }
  }
  return { clock, out, off: out.map((x) => x.time - x.heard) };
}
const worst = (list) => list.reduce((n, x) => Math.max(n, Math.abs(x)), 0);
const rising = (out) => out.every((x, i) => i === 0 || x.time > out[i - 1].time);

test('a steady track: every piece at the time it was heard', () => {
  const r = run({ seconds: 60, uneven: 3 });
  assert.ok(worst(r.off) < 12, `${worst(r.off)} ms`);
  assert.equal(r.clock.lost, 0);
  assert.ok(rising(r.out));
});

test('a device that runs a thousandth fast or slow stays with the picture for two hours', () => {
  for (const rate of [1.001, 0.999]) {
    const r = run({ seconds: 7200, rate });
    assert.ok(worst(r.off) < 15, `${rate}: ${worst(r.off)} ms, where the count alone would be 7200 ms out`);
    assert.ok(rising(r.out));
  }
});

test('samples lost while the window was held up are a step forward, not a lasting delay', () => {
  const r = run({ seconds: 30, lost: (t) => t >= 10000 && t < 12900 });
  assert.ok(Math.abs(r.clock.lost - 2900) < 20, `${r.clock.lost}`);
  const after = r.out.map((x, i) => ({ ...x, off: r.off[i] })).filter((x) => x.heard > 13000);
  assert.ok(worst(after.map((x) => x.off)) < 15, `${worst(after.map((x) => x.off))} ms`);
  assert.ok(rising(r.out));
});

test('a busy computer that loses a little again and again does not add it up', () => {
  const r = run({ seconds: 60, lost: (t) => t % 200 > 120 });
  assert.ok(worst(r.off.slice(-100)) < 90, `${worst(r.off.slice(-100))} ms, where the count alone would be 24000 ms out`);
  assert.ok(rising(r.out));
});

test('pieces that waited while the window was busy going live are given the time they were heard, from the first', () => {
  const clock = new SoundClock();
  const START = 1641000;
  const taken = [];
  // Heard from 0 on; nothing read until 900 ms, then all that waited at once, then each as it comes.
  let now = 900;
  for (let at = 0; at < 3000; at += 10) {
    const waited = at + 10 > now ? at + 10 - now : 0;
    now = Math.max(now, at + 10) + 0.05;
    taken.push(...clock.begin({ stamp: START + at, length: 10, now }, waited));
    if (at < 880) assert.equal(taken.length, 0, 'held while they were already waiting');
  }
  assert.equal(taken.length, 300);
  assert.ok(taken.every((p, i) => p.stamp === START + i * 10), 'none left out, in order');
  for (const p of taken) clock.piece(p);
  const off = taken.map((p, i) => clock.time(START + i * 10) - i * 10);
  assert.ok(worst(off) < 15, `${worst(off)} ms`);
  assert.equal(clock.lost, 0);
});

test('on a computer so busy that the first pieces come late themselves, the ones after say when they were heard', () => {
  const clock = new SoundClock();
  const START = 1641000;
  const taken = [];
  // Each of the first 30 is waited for, and still comes 190 ms after it was heard.
  for (let at = 0; at < 3000; at += 10) taken.push(...clock.begin({ stamp: START + at, length: 10, now: at + (at < 300 ? 190 : 3) }, 10));
  for (const p of taken) clock.piece(p);
  const off = taken.map((p, i) => clock.time(START + i * 10) - i * 10);
  assert.equal(taken.length, 300);
  assert.ok(worst(off) < 15, `${worst(off)} ms`);
});

test('a window that is not busy holds half a second of the first pieces and no more; one never quiet holds a second at most', () => {
  const calm = new SoundClock();
  for (let i = 0; i < 49; i += 1) assert.equal(calm.begin({ stamp: i * 10, now: i * 10 + 3 }, 10).length, 0);
  assert.equal(calm.begin({ stamp: 490, now: 493 }, 10).length, 50);
  assert.equal(calm.begin({ stamp: 500, now: 503 }, 0).length, 1);
  const busy = new SoundClock();
  let n = 0;
  while (!busy.begin({ stamp: n * 10, now: 2000 }, 0).length) n += 1;
  assert.equal(n, 99);
});

test('a first piece read late does not leave the sound late', () => {
  const r = run({ seconds: 30, late: (t) => (t < 500 ? 503 - t : 3) });
  assert.ok(worst(r.off.slice(-100)) < 15, `${worst(r.off.slice(-100))} ms`);
});
