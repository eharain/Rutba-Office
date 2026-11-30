// The Video points of the screen review of 22 November (row 6 of step 3):
// plain animations for the kinds that lie over the whole picture, units on
// the number boxes, one name for a movement point, plain sample words and
// names in the library, and a sound taken off the list with Undo.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { animationsFor, ANIMATIONS } from '../packages/studio/src/project.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const VIDEO = 'apps/desktop/renderer/apps/video/';
const labels = JSON.parse(read('packages/office-ui/src/catalogues/labels.json')).labels;

test('a look, a progress bar, a dark band and an end card offer only none, fade and wipe', () => {
  const timing = { start: 0, end: 5 };
  for (const type of ['adjust', 'progress', 'gradient', 'outro']) {
    assert.deepEqual(animationsFor({ type, timing }), ['none', 'fade', 'wipe'], type);
  }
  // A clip that already wears another animation keeps it in its list.
  assert.ok(animationsFor({ type: 'adjust', timing, enter: ANIMATIONS.spin }).includes('spin'));
  // A title still has the full list.
  assert.ok(animationsFor({ type: 'text', timing }).length > 5);
  assert.ok(Object.keys(ANIMATIONS).length > 5);
});

test('the colour sliders say their values with a sign and a unit', () => {
  const src = read(`${VIDEO}inspector.js`);
  const body = src.match(/export function adjustValue\(key, x\) \{[\s\S]*?\n\}/)[0].replace('export ', '');
  const adjustValue = new Function(`${body}; return adjustValue;`)();
  assert.equal(adjustValue('exposure', 0.5), '+0.50 EV');
  assert.equal(adjustValue('exposure', -0.25), '-0.25 EV');
  assert.equal(adjustValue('contrast', 0.2), '+20%');
  assert.equal(adjustValue('saturation', -0.4), '-40%');
  assert.equal(adjustValue('warmth', 0), '0%');
  assert.match(src, /format=\{\(x\) => adjustValue\(key, x\)\}/);
});

test('the number boxes carry their units', () => {
  const src = read(`${VIDEO}inspector.js`);
  assert.match(src, /function Unit\(/);
  assert.match(src, /<Unit unit=\{t\('common\.seconds'\)\}/);
  assert.match(src, /<Unit unit="%"/);
  assert.match(src, /<Unit unit="°"/);
});

test('a movement point has one name everywhere', () => {
  const used = ['inspector.js', 'timeline.js', 'index.js'].map((f) => read(VIDEO + f)).join('\n');
  for (const gone of ['video.inspector.set-point', 'video.inspector.remove-this-point', 'video.inspector.next-point', 'video.inspector.previous-point', 'video.timeline.move-point-movement', 'video.picked-clip-held\'']) {
    assert.ok(!used.includes(`'${gone.replace(/'$/, '')}'`), gone);
  }
  for (const [key, label] of Object.entries(labels)) {
    if (!key.startsWith('video.')) continue;
    assert.doesNotMatch(label.english, /\bpoint of (its )?movement\b|\bset a point\b/i, key);
  }
  assert.equal(labels['video.inspector.next-movement-point'].english, 'Next movement point');
  assert.equal(labels['video.timeline.move-movement-point'].english, 'Move a movement point');
});

test('the library says plainly what it holds', () => {
  const lib = read(`${VIDEO}library.js`);
  assert.match(lib, /overlays: t\('video\.library\.over-whole-picture'\)/);
  assert.equal(labels['video.library.over-whole-picture'].english, 'Over the whole picture');
  assert.match(lib, /t\('video\.library\.first-item'\), t\('video\.library\.second-item'\), t\('video\.library\.third-item'\)/);
  // The QR code is added from Titles only, not twice.
  assert.match(lib, /filter\(\(k\) => k !== 'qr'/);
  const names = read(`${VIDEO}layer-names.js`);
  assert.match(names, /gradient: t\('video\.layer-names\.dark-band-bottom'\)/);
  assert.match(names, /outro: t\('video\.ribbon\.end-card'\)/);
  // A video file in the Sounds list says that only its sound is added.
  assert.match(lib, /VIDEO_ENDINGS\.includes\(endingOf\(/);
  assert.match(lib, /label=\{t\('common\.add'\)\}/);
});

test('a sound taken off the list can be put back with Undo', () => {
  const src = read(`${VIDEO}index.js`);
  const body = src.slice(src.indexOf('const audioRemove'), src.indexOf('const audioRemove') + 900);
  assert.match(body, /t\('video\.taken-off-sound', \{ name: entry\.name \}\)/);
  assert.match(body, /label: t\('common\.undo'\)/);
  assert.match(body, /\.\.\.now\.slice\(0, at\), entry, \.\.\.now\.slice\(at\)/);
});
