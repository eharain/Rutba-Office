// A zoomed picture in Pictures scrolls fully to every edge, turned or not
// (B88). The zoom factor was applied; what was lost was the part of a
// picture larger than the stage that stuck out above and to the left of a
// centred box, and the ends of a picture turned a quarter, whose box stayed
// unturned. zoom-layout.js holds the rule; the stage's CSS follows it.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { isQuarterTurn, placeOnStage, seenBounds, zoomedBox } from '../apps/desktop/renderer/zoom-layout.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const near = (a, b) => Math.abs(a - b) < 1e-6;

test('the box is the size of what is seen: the zoomed size, sides swapped for a quarter turn', () => {
  const natural = { w: 4000, h: 3000 };
  assert.deepEqual([zoomedBox(natural, 2, 0).width, zoomedBox(natural, 2, 0).height], [8000, 6000]);
  assert.deepEqual([zoomedBox(natural, 2, 90).width, zoomedBox(natural, 2, 90).height], [6000, 8000]);
  assert.deepEqual([zoomedBox(natural, 2, 180).width, zoomedBox(natural, 2, 180).height], [8000, 6000]);
  assert.deepEqual([zoomedBox(natural, 2, 270).width, zoomedBox(natural, 2, 270).height], [6000, 8000]);
  assert.equal(isQuarterTurn(-90), true);
  assert.equal(isQuarterTurn(360), false);
});

test('turned about its middle, the picture fills its box exactly: no part past what scrolls', () => {
  for (const natural of [{ w: 4000, h: 3000 }, { w: 800, h: 2400 }, { w: 1, h: 1 }]) {
    for (const zoom of [0.1, 1, 3.7, 12]) {
      for (const deg of [0, 90, 180, 270]) {
        const box = zoomedBox(natural, zoom, deg);
        const seen = seenBounds(box, deg);
        assert.ok(near(seen.left, 0) && near(seen.top, 0), `${natural.w}x${natural.h} at ${zoom} turned ${deg}: starts at the box's corner`);
        assert.ok(near(seen.right, box.width) && near(seen.bottom, box.height), `${natural.w}x${natural.h} at ${zoom} turned ${deg}: ends at the box's corner`);
      }
    }
  }
});

test('larger than the stage, the box starts at the start, so every edge is within the scroll', () => {
  const view = 900;
  const pad = 4;
  for (const size of [100, 892, 893, 2000, 48000]) {
    const { start, scroll } = placeOnStage(size, view, pad);
    assert.ok(start >= 0, 'nothing above or left of where scrolling starts');
    assert.ok(start + size <= scroll, 'the far edge is within the scroll');
    if (size <= view - 2 * pad) assert.ok(near(start, (view - size) / 2), 'centred while it fits');
    else assert.equal(start, pad, 'at the start when it does not');
  }
  // What the old centring did with a picture twice the stage: half of the overflow above the top.
  const size = 1800;
  const centred = (view - size) / 2;
  assert.ok(centred < 0, 'centred, it began above what scrolls');
});

test("the stage puts a zoomed picture in such a box, with auto margins and the picture turned inside it", () => {
  const src = fs.readFileSync(path.join(here, '..', 'apps', 'desktop', 'renderer', 'apps', 'pictures.js'), 'utf8');
  assert.match(src, /zoomedBox\(natural, zoom, rotation\)/);
  assert.match(src, /\.pv-zoom-box \{[^}]*position: relative;[^}]*margin: auto;/);
  assert.match(src, /\.pv-zoom-box > \.pv-image \{ position: absolute; \}/);
  assert.match(src, /className="pv-zoom-box" style=\{\{ width: `\$\{box\.width\}px`, height: `\$\{box\.height\}px` \}\}/);
});
