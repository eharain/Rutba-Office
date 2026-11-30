/**
 * The Movement section and the diamonds on the timeline (B11 point 12).
 * The review found four things: the section said "3 points" and not when
 * they are; "Arrives" did not say what the list chooses; a diamond dragged
 * onto another took its place without a word; and a diamond could not be
 * reached from the keyboard. The section now lists each point's time, the
 * choice reads "How it gets here", a point dropped on another stops just
 * short of it, and each diamond takes the focus and answers its keys.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  emptyProject, addMedia, addMotionPoint, patchAtTime, moveMotionPoint, removeMotionPoint, motionTimes, clipById, MOTION_GAP, MOTION_SNAP,
} from '../packages/studio/src/project.js';
import KEYS from '../packages/office-ui/src/catalogues/keys.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');
const STILL = { url: 'D:/clips/still.png', name: 'still.png', kind: 'image', width: 640, height: 400 };

function moving() {
  const a = addMedia(emptyProject(), STILL);
  const id = a.ids[0];
  let doc = addMotionPoint(a.doc, id, 0);
  doc = patchAtTime(doc, id, 1, { zoom: 1.5 });
  doc = patchAtTime(doc, id, 2, { zoom: 2 });
  return { doc, id };
}

test('a diamond dragged onto another stops short of it and neither is lost', () => {
  const { doc, id } = moving();
  assert.deepEqual(motionTimes(clipById(doc, id)), [0, 1, 2]);
  const onto = moveMotionPoint(doc, id, 0, 1);
  assert.deepEqual(motionTimes(clipById(onto, id)), [1 - MOTION_GAP, 1, 2]);
  assert.ok(MOTION_GAP > MOTION_SNAP, 'far enough apart to be two points, and two diamonds');
  // Past it, it is moved as before.
  assert.deepEqual(motionTimes(clipById(moveMotionPoint(doc, id, 0, 1.5), id)), [1, 1.5, 2]);
});

test('the keys a diamond answers: a frame, a second, and Delete removes only the point', () => {
  const { doc, id } = moving();
  const frame = moveMotionPoint(doc, id, 1, 1 + 1 / 30);
  assert.deepEqual(motionTimes(clipById(frame, id)), [0, 1.033, 2]);
  // A frame towards a point already a gap away does not move it onto it.
  const near = moveMotionPoint(doc, id, 1, 2 - MOTION_GAP);
  assert.equal(moveMotionPoint(near, id, 2 - MOTION_GAP, 2 - MOTION_GAP + 1 / 30), near);
  const gone = removeMotionPoint(doc, id, 1);
  assert.deepEqual(motionTimes(clipById(gone, id)), [0, 2]);
  assert.ok(clipById(gone, id), 'the clip stays');

  const src = read('apps/desktop/renderer/apps/video/timeline.js');
  const diamond = src.slice(src.indexOf('className={`vd-key'), src.indexOf('onKeyDown={(e) => onPointKey'));
  assert.match(diamond, /role="button"/);
  assert.match(diamond, /tabIndex=\{0\}/);
  assert.match(diamond, /aria-label=\{t\('video\.timeline\.movement-point-time-enter'/);
  const keys = src.slice(src.indexOf('const keyMotion'), src.indexOf('/* ── dragging clips'));
  for (const k of ["'Enter'", "'ArrowLeft'", "'ArrowRight'", "'Delete'", "'Backspace'"]) assert.ok(keys.includes(k), k);
  assert.match(keys, /removeMotionPoint\(doc, clip\.id, at\)/, 'Delete removes the point');
  assert.doesNotMatch(keys, /removeClips/, 'and never the clip');
  assert.match(keys, /e\.preventDefault\(\);\s*e\.stopPropagation\(\);/, 'the suite\'s own Delete and space bar do not see the key');
  assert.match(keys, /locked/, 'a locked track is gone to, not changed');
  assert.match(read('apps/desktop/renderer/apps/video/css.js'), /\.vd-key:focus-visible/, 'the focus can be seen');
});

test('the Movement section lists each point\'s time and says how the clip gets to a point', () => {
  const src = read('apps/desktop/renderer/apps/video/inspector.js');
  const section = src.slice(src.indexOf('function MotionProps'), src.indexOf('vd-motion-clear'));
  assert.match(section, /vd-motion-times/);
  assert.match(section, /times\.map\(\(x, i\) =>/);
  assert.match(section, /timecode\(stored\.timing\.start \+ x\)/, 'each time as the timeline shows it');
  assert.match(section, /onSeek\(stored\.timing\.start \+ x\)/, 'a press goes to it');
  assert.match(section, /t\('video\.inspector\.how-gets'\)/);
  assert.doesNotMatch(section, /video\.inspector\.arrives/);
  assert.equal(KEYS['video.inspector.how-gets'], 'How it gets here');
});
