// Go Live's bitrate follows the upload: down a quarter when a destination
// drops frames or its queue fills, not below the floor; back up a tenth
// after a calm spell, not above the target.
import test from 'node:test';
import assert from 'node:assert/strict';
import { BitrateGovernor, SoundGovernor } from '../packages/stream/src/adapt.js';

test('live bitrate: steady when every destination keeps up', () => {
  const g = new BitrateGovernor({ target: 4500 });
  for (let t = 0; t < 60000; t += 2000) assert.equal(g.tick([{ dropped: 0, queued: 0.1 }, { dropped: 0, queued: 0 }], t), 4500);
  assert.equal(g.lowered, false);
});

test('live bitrate: down a quarter for a destination dropping frames or filling up, to the floor and no lower', () => {
  const g = new BitrateGovernor({ target: 4000 });
  assert.equal(g.tick([{ dropped: 3, queued: 0 }, { dropped: 0, queued: 0 }], 0), 3000);
  assert.equal(g.tick([{ dropped: 0, queued: 0.8 }], 2000), 2250);
  for (let t = 4000; t < 40000; t += 2000) g.tick([{ dropped: 5, queued: 1 }], t);
  assert.equal(g.kbps, 1000);
  assert.equal(g.lowered, true);
});

test('live bitrate: back up a tenth after ten calm seconds, step by step, to the target', () => {
  const g = new BitrateGovernor({ target: 3000, recoverMs: 10000 });
  g.tick([{ dropped: 1 }], 0);
  assert.equal(g.kbps, 2250);
  assert.equal(g.tick([{ dropped: 0 }], 4000), 2250);
  assert.equal(g.tick([{ dropped: 0 }], 10000), 2475);
  assert.equal(g.tick([{ dropped: 0 }], 12000), 2475);
  let t = 20000;
  while (g.kbps < 3000 && t < 200000) { g.tick([{ dropped: 0 }], t); t += 10000; }
  assert.equal(g.kbps, 3000);
  assert.equal(g.lowered, false);
});

// B195: a stall and a slow line are two things.
test('live bitrate: a line too slow is given what it carried at the first look, not a quarter at a time', () => {
  const g = new BitrateGovernor({ target: 6000 });
  assert.equal(g.tick([{ dropped: 0, queued: 0.4, stalls: 0, stalled: false, held: 0.9, carriedKbps: 3000 }], 2000), 3000 * 0.85 - 128);
});

test('live bitrate: short stalls that come again lower it each time, but not below half, and what waits after one lowers nothing', () => {
  const g = new BitrateGovernor({ target: 4500 });
  const stall = { dropped: 0, queued: 0.9, stalls: 1, stalled: true, held: 0.8, carriedKbps: 900 };
  assert.equal(g.tick([stall], 2000), 3375);
  assert.equal(g.tick([{ dropped: 0, queued: 0.9, stalls: 0, stalled: false, held: 0.1, carriedKbps: 5000 }], 4000), 3375, 'made up at the pace: the line is not what holds it');
  assert.equal(g.tick([stall], 8000), 2531);
  for (let t = 14000; t < 60000; t += 6000) g.tick([stall], t);
  assert.equal(g.kbps, 2250);
});

test('live bitrate: one long stall is one step down, however long it lasts', () => {
  const g = new BitrateGovernor({ target: 4500 });
  g.tick([{ dropped: 0, queued: 0.6, stalls: 1, stalled: true, held: 0.6, carriedKbps: 2000 }], 2000);
  for (let t = 4000; t < 12000; t += 2000) g.tick([{ dropped: 60, queued: 1, stalls: 0, stalled: true, held: 1, carriedKbps: 0 }], t);
  assert.equal(g.kbps, 3375);
});

// S73: a last step for a very poor line. `line` is a look at one that is too slow, and `well` one that keeps up.
const line = (carriedKbps) => ({ dropped: 4, queued: 0.9, stalls: 0, stalled: false, held: 0.9, carriedKbps });
const well = { dropped: 0, queued: 0, stalls: 0, stalled: false, held: 0, carriedKbps: 0 };

test('live bitrate: still behind at the floor for three looks, a lower floor and fewer pictures come together (S73)', () => {
  const g = new BitrateGovernor({ target: 4000, last: 500, fps: 30 });
  assert.equal(g.tick([line(800)], 0), 1000);
  assert.deepEqual([g.tick([line(800)], 2000), g.every, g.lowest], [1000, 1, false]);
  assert.deepEqual([g.tick([line(800)], 4000), g.every], [1000, 1]);
  assert.deepEqual([g.tick([line(800)], 6000), g.every], [Math.round(800 * 0.85 - 128), 2]);
  assert.deepEqual([g.tick([line(300)], 8000), g.every, g.lowest], [500, 2, true]);
  assert.equal(g.tick([line(100)], 10000), 500, 'and no lower');
});

test('live bitrate: one good look between, or a line that only stops, does not bring the last step (S73)', () => {
  const g = new BitrateGovernor({ target: 4000, last: 500 });
  for (let t = 0; t < 20000; t += 6000) { g.tick([line(800)], t); g.tick([line(800)], t + 2000); g.tick([well], t + 4000); }
  assert.deepEqual([g.kbps, g.every], [1000, 1]);
  for (let t = 20000; t < 60000; t += 2000) g.tick([{ dropped: 9, queued: 1, stalls: 1, stalled: true, held: 1, carriedKbps: 0 }], t);
  assert.deepEqual([g.kbps, g.every, g.trouble], [1000, 1, 'stall']);
});

test('live bitrate: out of the last step the rate comes up first, then all the pictures at that same rate, then the rest (S73)', () => {
  const g = new BitrateGovernor({ target: 4000, last: 500, recoverMs: 10000 });
  for (let t = 0; t < 12000; t += 2000) g.tick([line(300)], t);
  assert.deepEqual([g.kbps, g.every], [500, 2]);
  const steps = [];
  for (let t = 12000; g.kbps < 4000 && t < 600000; t += 2000) {
    const was = `${g.kbps}/${g.every}`;
    g.tick([well], t);
    if (`${g.kbps}/${g.every}` !== was) steps.push([g.kbps, g.every, t]);
  }
  const all = steps.findIndex(([, every]) => every === 1);
  assert.equal(steps[all][0], 1000);
  assert.equal(steps[all - 1][0], 1000, 'the same rate as the step before: nothing more is asked of the line');
  assert.ok(steps.slice(0, all).every(([kbps, every]) => kbps <= 1000 && every === 2));
  assert.ok(steps.every(([, , t], i) => !i || t - steps[i - 1][2] >= 10000), 'a calm while before each');
  assert.equal(g.kbps, 4000);
});

test('live bitrate: how many pictures are left out goes by the rate asked for, and 15 a second is not halved (S73)', () => {
  for (const [fps, every] of [[60, 4], [50, 3], [30, 2], [25, 2], [24, 2], [20, 1], [15, 1]]) {
    const g = new BitrateGovernor({ target: 4000, last: 500, fps });
    for (let t = 0; t < 20000; t += 2000) g.tick([line(300)], t);
    assert.equal(g.every, every, `${fps}`);
    if (every === 1) assert.deepEqual([g.kbps, g.lowest], [1000, true], 'no last step without fewer pictures');
  }
});

// S82: the sound, last down and first back.
test('live sound: goes down only when a picture is at its lowest and its line is still behind, a rate at a time (S82)', () => {
  const g = new BitrateGovernor({ target: 4000, last: 500 });
  const s = new SoundGovernor({ rates: [128, 96, 64] });
  const seen = [];
  for (let t = 0; t < 40000; t += 2000) { g.tick([line(300)], t, { soundKbps: s.kbps, hold: s.lowered }); s.tick([g], t); seen.push([g.kbps, s.kbps]); }
  assert.ok(seen.filter(([, sound]) => sound < 128).every(([kbps]) => kbps === 500), 'never before the picture is at its lowest');
  assert.deepEqual([...new Set(seen.map(([, sound]) => sound))], [128, 96, 64]);
  assert.equal(seen.filter(([, sound]) => sound === 96).length, 3, 'three looks at each');
});

test('live sound: is all the way back before the picture goes up at all (S82)', () => {
  const g = new BitrateGovernor({ target: 4000, last: 500 });
  const s = new SoundGovernor({ rates: [128, 96, 64] });
  const go = (look, t) => { g.tick([look], t, { soundKbps: s.kbps, hold: s.lowered }); s.tick([g], t); };
  for (let t = 0; t < 40000; t += 2000) go(line(300), t);
  assert.deepEqual([g.kbps, s.kbps], [500, 64]);
  const seen = [];
  for (let t = 40000; t < 90000; t += 2000) { go(well, t); seen.push([g.kbps, s.kbps]); }
  assert.ok(seen.filter(([kbps]) => kbps > 500).every(([, sound]) => sound === 128));
  assert.ok(seen.some(([, sound]) => sound === 96), 'a rate at a time');
  assert.ok(seen.at(-1)[0] > 500, 'and then the picture');
});

test('live sound: a second picture in trouble keeps it down, one line only stopping does not lower it, and one rate never moves (S82)', () => {
  const low = { lowest: true, trouble: 'line' };
  const good = { lowest: false, trouble: '' };
  const s = new SoundGovernor({ rates: [128, 96] });
  for (let t = 0; t < 6000; t += 2000) s.tick([good, low], t);
  assert.equal(s.kbps, 96);
  for (let t = 6000; t < 60000; t += 2000) s.tick([good, low], t);
  assert.equal(s.kbps, 96);
  const stops = new SoundGovernor({ rates: [128, 96] });
  for (let t = 0; t < 60000; t += 2000) stops.tick([{ lowest: true, trouble: 'stall' }], t);
  assert.equal(stops.kbps, 128);
  const one = new SoundGovernor({ rates: [128] });
  for (let t = 0; t < 60000; t += 2000) one.tick([low], t);
  assert.deepEqual([one.kbps, one.lowered], [128, false]);
});

test('live bitrate: pictures let go to make room for the sound after a stop lower nothing more, and are no calm either (S82)', () => {
  const g = new BitrateGovernor({ target: 4000, recoverMs: 10000 });
  g.tick([{ dropped: 5, queued: 0.9, stalls: 1, stalled: true, held: 1, behind: true, carriedKbps: 300 }], 2000);
  const after = g.kbps;
  assert.equal(after, 3000);
  const makingUp = { dropped: 20, queued: 0.9, stalls: 0, stalled: false, held: 0.2, behind: true, carriedKbps: 5000 };
  for (let t = 4000; t <= 20000; t += 2000) assert.equal(g.tick([makingUp], t), after, 'neither down nor up');
  assert.equal(g.tick([{ ...makingUp, behind: false }], 22000), 2250, 'let go with no stop behind it: the line is slow');
  g.tick([{ ...makingUp, held: 0.9, carriedKbps: 1500 }], 24000);
  assert.ok(g.kbps < 2250, 'held by the line itself: lowered, stop or no stop');
});
