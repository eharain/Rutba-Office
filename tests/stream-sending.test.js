// For the first minute of each stream the window says it is being sent and to
// look at the platform (S81). A stream key says that the service takes the
// pictures, not that viewers see them.
import test from 'node:test';
import assert from 'node:assert/strict';
import { FIRST_MS, justSending } from '../packages/stream/src/sending.js';

const tile = (id, state, on = true) => ({ id, state, on });

test('a stream is new for its first minute going out, not while it connects', () => {
  const since = new Map();
  const look = (now, ...tiles) => justSending(since, { tiles, open: true, now });
  assert.deepEqual(look(0, tile('yt', 'on')), []);
  assert.deepEqual(look(5000, tile('yt', 'live')), ['yt']);
  assert.deepEqual(look(5000 + FIRST_MS - 1, tile('yt', 'live')), ['yt']);
  assert.deepEqual(look(5000 + FIRST_MS, tile('yt', 'live')), []);
});

test('a line that drops and comes back does not start its minute again, and nothing is said while it is down', () => {
  const since = new Map();
  const look = (now, state) => justSending(since, { tiles: [tile('yt', state)], open: true, now });
  look(0, 'live');
  assert.deepEqual(look(20000, 'retrying'), []);
  assert.deepEqual(look(30000, 'live'), ['yt']);
  assert.deepEqual(look(FIRST_MS, 'live'), []);
  look(FIRST_MS + 1, 'retrying');
  assert.deepEqual(look(FIRST_MS + 5000, 'live'), []);
});

test('each stream has its own minute, and one turned off and on again, or the next broadcast, begins a new one', () => {
  const since = new Map();
  const look = (now, tiles, open = true) => justSending(since, { tiles, open, now });
  look(0, [tile('yt', 'live'), tile('fb', 'off', false)]);
  assert.deepEqual(look(50000, [tile('yt', 'live'), tile('fb', 'live')]), ['yt', 'fb']);
  assert.deepEqual(look(70000, [tile('yt', 'live'), tile('fb', 'live')]), ['fb']);
  look(80000, [tile('yt', 'off', false), tile('fb', 'live')]);
  assert.deepEqual(look(90000, [tile('yt', 'live'), tile('fb', 'live')]), ['yt', 'fb']);
  assert.deepEqual(look(300000, [tile('yt', 'on')], false), [], 'a trial or no broadcast');
  assert.deepEqual(look(400000, [tile('yt', 'live')]), ['yt']);
});
