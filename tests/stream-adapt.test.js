// Go Live's bitrate follows the upload: down a quarter when a destination
// drops frames or its queue fills, not below the floor; back up a tenth
// after a calm spell, not above the target.
import test from 'node:test';
import assert from 'node:assert/strict';
import { BitrateGovernor } from '../packages/stream/src/adapt.js';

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
