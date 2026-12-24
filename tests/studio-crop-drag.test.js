// A crop drawn over a source's box (apps/desktop/renderer/studio/crop-drag.js):
// a press beside the box, or a drag too small, leaves the choosing on (B216).

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { regionCrop } from '../packages/studio/src/recorder.js';
import { cropDrag } from '../apps/desktop/renderer/studio/crop-drag.js';

const BOX = { x: 0.2, y: 0.2, w: 0.5, h: 0.5 };
const point = (fx, fy) => ({ fx, fy });

/** One drag from `a` to `b`, with the crop measured as the window measures it. */
function drag(a, b, box = BOX) {
  const target = new EventTarget();
  const send = (type, p) => target.dispatchEvent(Object.assign(new Event(type), { p }));
  const seen = { drawn: [], crops: [], done: 0 };
  const began = cropDrag({
    box, from: a, at: (e) => e.p, target,
    draw: (d) => seen.drawn.push(d),
    crop: (p, q) => {
      const c = regionCrop({ x: p.fx - box.x, y: p.fy - box.y, w: q.fx - p.fx, h: q.fy - p.fy }, { width: box.w, height: box.h });
      if (c) seen.crops.push(c);
      return Boolean(c);
    },
    done: () => { seen.done += 1; },
  });
  send('pointermove', b);
  send('pointerup', b);
  send('pointerup', b); // nothing is left listening
  return { began, ...seen };
}

test('a crop drawn over the box is made, and the choosing is over', () => {
  const r = drag(point(0.3, 0.3), point(0.6, 0.5));
  assert.equal(r.began, true);
  assert.equal(r.crops.length, 1);
  assert.equal(r.done, 1);
  assert.equal(r.drawn.at(-1), null);
});

test('a press beside the box makes nothing and leaves the choosing on', () => {
  const r = drag(point(0.19, 0.3), point(0.6, 0.5));
  assert.deepEqual([r.began, r.crops.length, r.done, r.drawn.length], [false, 0, 0, 0]);
});

test('a drag too small to be meant leaves the choosing on, with its outline gone', () => {
  const r = drag(point(0.3, 0.3), point(0.302, 0.302));
  assert.deepEqual([r.began, r.crops.length, r.done], [true, 0, 0]);
  assert.equal(r.drawn.at(-1), null);
});

test('the whole box dragged over is meant, though there is nothing to cut', () => {
  const r = drag(point(0.2, 0.2), point(0.7, 0.7));
  assert.deepEqual([r.crops.length, r.done], [0, 1]);
});

test('the wide picture and the tall one both crop this way', () => {
  for (const f of ['window.js', 'tall-frame.js']) {
    const src = fs.readFileSync(new URL(`../apps/desktop/renderer/studio/${f}`, import.meta.url), 'utf8');
    assert.match(src, /cropDrag\(\{/, f);
  }
});
