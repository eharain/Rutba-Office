// Go live over a window nobody has chosen (S69): the audience would get black,
// so Live Broadcast says so first and offers the choice. When it is asked about
// and when it is not, and the question itself, drawn without a window.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { addItem, applyScene, newSetupStack, updateItem } from '../packages/studio/src/stack.js';

const here = path.dirname(fileURLToPath(import.meta.url));

let loaded = null;
function screen() {
  loaded ||= (async () => {
    const out = await esbuild.build({
      entryPoints: [path.join(here, '../apps/desktop/renderer/studio/unset-window.js')],
      bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
      loader: { '.js': 'jsx', '.css': 'empty' }, jsx: 'automatic', external: ['react', 'react-dom', 'react/jsx-runtime'],
    });
    const file = path.join(here, '..', 'node_modules', `.studio-unset-window-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
}

const fresh = () => newSetupStack({ screen: { id: 'screen:1', name: 'Screen 1' }, hasCamera: true });
const up = (s, key) => applyScene(s, s.scenes.find((sc) => sc.key === key));
const windowOf = (s) => s.items.find((it) => it.kind === 'window');

test('a new setup with its A window scene up: the window is asked about', async () => {
  const { unsetWindow } = await screen();
  const s = up(fresh(), 'window');
  assert.equal(windowOf(s).on, true);
  assert.equal(unsetWindow(s)?.id, windowOf(s).id);
});

test('not asked about once a window is chosen, in another scene, or with no picture going out', async () => {
  const { unsetWindow } = await screen();
  const s = up(fresh(), 'window');
  assert.equal(unsetWindow(updateItem(s, windowOf(s).id, { ref: 'window:9:0', name: 'Orders' })), null);
  assert.equal(unsetWindow(up(fresh(), 'screen-camera')), null);
  assert.equal(unsetWindow({ ...s, video: 'off' }), null);
});

test('under a picture that fills the frame it is not seen, and is not asked about; beside a small one it is', async () => {
  const { unsetWindow } = await screen();
  const s = up(fresh(), 'window');
  const over = (box) => { const r = addItem(s, { kind: 'screen', ref: 'screen:1', name: 'Screen 1', on: true, shape: 'rect', box }); const it = r.stack.items.find((x) => x.id === r.id); return { ...r.stack, items: [{ ...it, box, on: true, shape: 'rect' }, ...r.stack.items.filter((x) => x.id !== r.id)] }; };
  assert.equal(unsetWindow(over({ x: 0, y: 0, w: 1, h: 1 })), null);
  assert.equal(unsetWindow(over({ x: 0.7, y: 0.7, w: 0.25, h: 0.25 }))?.id, windowOf(s).id);
});

test('the question names the scene, says viewers would see black, and offers the choice first and going live as it is', async () => {
  const { UnsetWindowAsk } = await screen();
  const html = renderToStaticMarkup(React.createElement(UnsetWindowAsk, { name: 'A window', onChoose() {}, onGo() {}, onClose() {} }));
  const text = html.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ');
  assert.match(text, /A window ?: No window is chosen for this scene\. Viewers would see black\./);
  assert.match(html, /lv-choose-window/);
  assert.match(html, /lv-go-anyway/);
  assert.match(text, /Choose a window/);
  assert.match(text, /Go live/);
});
