// The picture sent back to the guests of a Live Broadcast, beside the
// broadcast itself (apps/desktop/renderer/studio/guest-feed.js, Office 2.31):
// modest for as long as the broadcast is on air, whether or not it has been
// lowered yet, and free again after it. That the meeting keeps to it is in
// studio-guest-session.test.js and talk-line.test.js.

import test from 'node:test';
import assert from 'node:assert/strict';
import { ON_AIR, feedLimit } from '../apps/desktop/renderer/studio/guest-feed.js';

test('the picture to the guests has a limit from the moment a broadcast is on air, before it is short of room, and none when it is over', () => {
  assert.equal(feedLimit(undefined), null, 'nothing said yet');
  assert.equal(feedLimit({ live: false, kbps: 0, target: 0 }), null);
  assert.equal(feedLimit({ live: true, kbps: 4500, target: 4500 }), ON_AIR, 'at its full rate');
  assert.equal(feedLimit({ live: true, kbps: 1125, target: 4500 }), ON_AIR, 'lowered');
  assert.equal(feedLimit({ live: false, kbps: 4500, target: 4500 }), null, 'over');
});
