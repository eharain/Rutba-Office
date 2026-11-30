// A Word text box (or picture, or shape) dragged is dropped where the mouse
// button is released, not where the last mouse move left it (B78): a release
// can come at a point no move was heard at, after a quick flick or when the
// window was slow to hear the moves.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const here = path.dirname(fileURLToPath(import.meta.url));
const out = await esbuild.build({
  stdin: { contents: "export { followDrag } from './apps/desktop/renderer/apps/word/drawings.js';", resolveDir: path.join(here, '..'), loader: 'js' },
  bundle: true,
  format: 'esm',
  platform: 'node',
  write: false,
  logLevel: 'silent',
  loader: { '.js': 'jsx', '.css': 'empty' },
  jsx: 'automatic',
  external: ['react', 'react-dom', 'react/jsx-runtime'],
});
const bundled = path.join(here, '..', 'node_modules', `.word-drag-release-${process.pid}.mjs`);
fs.writeFileSync(bundled, out.outputFiles[0].text);
let followDrag;
try { ({ followDrag } = await import(`file://${bundled.replace(/\\/g, '/')}`)); } finally { fs.rmSync(bundled, { force: true }); }

const mouse = (type, clientX, clientY, extra = {}) => Object.assign(new Event(type), { clientX, clientY, shiftKey: false, ...extra });
const press = (x, y) => ({ button: 0, clientX: x, clientY: y, preventDefault() {}, stopPropagation() {} });

test('the drop is where the button is released, though the last move was short of it', () => {
  const target = new EventTarget();
  const steps = [];
  let dropped = null;
  followDrag(press(100, 100), { target, step: (t) => steps.push(t), done: (t) => { dropped = t; } });
  target.dispatchEvent(mouse('mousemove', 120, 110));
  target.dispatchEvent(mouse('mouseup', 180, 150));
  assert.deepEqual(dropped, { dx: 80, dy: 50, shift: false });
  assert.deepEqual(steps.at(-1), dropped, 'the box on the page is moved there too before the drop');
});

test('the travel is in page pixels at the zoom, and a release with no move at all still counts', () => {
  const target = new EventTarget();
  let dropped = null;
  followDrag(press(10, 10), { target, zoom: 2, done: (t) => { dropped = t; } });
  target.dispatchEvent(mouse('mouseup', 50, 30));
  assert.deepEqual(dropped, { dx: 20, dy: 10, shift: false });
});

test('released where the last move was: one drop, no extra step; after release nothing more is heard', () => {
  const target = new EventTarget();
  const steps = [];
  const drops = [];
  followDrag(press(0, 0), { target, step: (t) => steps.push(t), done: (t) => drops.push(t) });
  target.dispatchEvent(mouse('mousemove', 30, 40));
  target.dispatchEvent(mouse('mouseup', 30, 40));
  target.dispatchEvent(mouse('mousemove', 300, 400));
  target.dispatchEvent(mouse('mouseup', 300, 400));
  assert.equal(steps.length, 1);
  assert.deepEqual(drops, [{ dx: 30, dy: 40, shift: false }]);
});

test('only the main button drags; a release with no place keeps the last move', () => {
  const target = new EventTarget();
  let called = false;
  followDrag({ ...press(0, 0), button: 2 }, { target, done: () => { called = true; } });
  target.dispatchEvent(mouse('mouseup', 9, 9));
  assert.equal(called, false);
  let dropped = null;
  followDrag(press(0, 0), { target, done: (t) => { dropped = t; } });
  target.dispatchEvent(mouse('mousemove', 5, 6));
  target.dispatchEvent(new Event('mouseup'));
  assert.deepEqual(dropped, { dx: 5, dy: 6, shift: false });
});
