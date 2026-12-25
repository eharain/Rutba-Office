// The window or screen picked, looked up in the system's list
// (find-source.js): a list that leaves out an open window is asked for
// again, and a window in a call or a meeting is never given.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ASKS, PAUSE, findSource } from '../packages/office-shell/src/electron/find-source.js';

const PICKED = { id: 'window:9:0', name: 'Report' };
const OTHER = { id: 'window:7:0', name: 'Other' };

/** One lookup over the lists given in turn: what came of it, how often the list was made, and each wait. */
async function look(lists, { withheld, onWait = () => {} } = {}) {
  let asked = 0;
  const waits = [];
  const result = await findSource({
    id: PICKED.id,
    withheld,
    list: async () => {
      const next = lists[asked++];
      if (next instanceof Error) throw next;
      return typeof next === 'function' ? next() : next;
    },
    wait: async (ms) => { waits.push(ms); onWait(); },
  }).catch((err) => ({ threw: err.message }));
  return { ...result, asked, waits };
}

test('found the first time, the list is made once and nothing waits', async () => {
  assert.deepEqual(await look([[OTHER, PICKED]]), { source: PICKED, withheld: false, asked: 1, waits: [] });
});

test('left out of the first list or the first two, the window is found in the next', async () => {
  assert.deepEqual(await look([[OTHER], [OTHER, PICKED]]), { source: PICKED, withheld: false, asked: 2, waits: [PAUSE] });
  assert.deepEqual(await look([[], [OTHER], [PICKED]]), { source: PICKED, withheld: false, asked: 3, waits: [PAUSE, PAUSE] });
});

test('in none of three lists, it is not there, and no fourth is made', async () => {
  assert.equal(ASKS, 3);
  assert.deepEqual(await look([[OTHER], [], [OTHER], [PICKED]]), { source: null, withheld: false, asked: 3, waits: [PAUSE, PAUSE] });
});

test('a window that joins a call or a meeting during the wait is not given, and the list is not made again', async () => {
  let inCall = false;
  const held = (id) => { assert.equal(id, PICKED.id); return inCall; };
  assert.deepEqual(await look([[OTHER], [PICKED]], { withheld: held, onWait: () => { inCall = true; } }), { source: null, withheld: true, asked: 1, waits: [PAUSE] });
});

test('nor is one that joins while the list is made, the first time or a later one', async () => {
  let inCall = false;
  const joins = () => { inCall = true; return [PICKED]; };
  assert.deepEqual(await look([joins], { withheld: () => inCall }), { source: null, withheld: true, asked: 1, waits: [] });
  inCall = false;
  assert.deepEqual(await look([[OTHER], joins], { withheld: () => inCall }), { source: null, withheld: true, asked: 2, waits: [PAUSE] });
});

test('a list that cannot be made is passed on as it is, the first time or a later one', async () => {
  assert.deepEqual(await look([new Error('no list')]), { threw: 'no list', asked: 1, waits: [] });
  assert.deepEqual(await look([[OTHER], new Error('no list')]), { threw: 'no list', asked: 2, waits: [PAUSE] });
});

test('the wait is a short one, taken by itself when none is handed in', async () => {
  let asked = 0;
  const began = Date.now();
  const { source } = await findSource({ id: PICKED.id, list: async () => (asked++ ? [PICKED] : []) });
  assert.equal(source, PICKED);
  assert.ok(Date.now() - began >= PAUSE - 20);
  assert.ok(PAUSE * (ASKS - 1) <= 1000);
});

test('Insert → Screenshot and screen sharing both look the picked window up through it', () => {
  const read = (name) => fs.readFileSync(new URL(`../packages/office-shell/src/electron/${name}`, import.meta.url), 'utf8');
  const ipc = read('ipc.js');
  const grab = ipc.slice(ipc.indexOf('grab: async'), ipc.indexOf('return { bytes, width, height'));
  assert.ok(grab.includes('await findSource('));
  // Asked once more after the picture is made, just before it is handed over.
  assert.ok(grab.lastIndexOf('withheld.has(id)') > grab.indexOf('toPNG('));
  assert.ok(read('display-answer.js').includes('await findSource('));
});
