// The flip strip's pictures (S49): a show page that says how many pictures its
// item has can be stepped through them; an older page sees no change.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');

let loaded = null;
const stripParts = () => {
  loaded ||= (async () => {
    const out = await esbuild.build({
      entryPoints: [path.join(root, 'apps/desktop/renderer/studio/flip-strip.js')],
      bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
      loader: { '.js': 'jsx', '.css': 'empty' }, jsx: 'automatic', external: ['react', 'react-dom', 'react/jsx-runtime'],
    });
    const file = path.join(root, 'node_modules', `.flip-pictures-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
};
const PAGE = { status: 'ready', reported: true, index: 0, count: 3, title: 'Blue lawn kurta', picture: 0, pictures: null, loop: false };
const drawn = async (state) => {
  const { FlipStrip } = await stripParts();
  return renderToStaticMarkup(React.createElement(FlipStrip, { stack: { items: [{ id: 'w', on: true, kind: 'web', live: true, ref: 'https://shop.example' }] }, web: { stateOf: () => state, flip() {}, sound() {} } }));
};
const button = (html, which) => html.match(new RegExp(`<button[^>]*st-flip-pic-${which}[^>]*>`))?.[0];

test('a page that says its item has pictures gets a button for each way', async () => {
  const html = await drawn({ ...PAGE, picture: 1, pictures: 3 });
  assert.match(html, /Picture 2 of 3/);
  for (const [which, name] of [['prev', 'Previous picture'], ['next', 'Next picture']]) {
    assert.match(button(html, which), new RegExp(`aria-label="${name}"`));
    assert.doesNotMatch(button(html, which), /disabled/);
  }
});

test('with one picture, or none, there is nothing to step to', async () => {
  assert.match(button(await drawn({ ...PAGE, pictures: 1 }), 'next'), /disabled/);
  const none = await drawn({ ...PAGE, count: 0, pictures: 0 });
  assert.match(none, /No pictures/);
  assert.match(button(none, 'prev'), /disabled/);
});

test('an older page, one that reports nothing and one that does not answer have no such buttons', async () => {
  const { flipOffer } = await stripParts();
  for (const state of [PAGE, { ...PAGE, pictures: undefined }, { ...PAGE, reported: false, pictures: 3 }, { ...PAGE, status: 'unavailable', pictures: 3 }]) {
    assert.doesNotMatch(await drawn(state), /st-flip-pic/);
  }
  assert.equal(flipOffer(PAGE).canNext, true);
  assert.equal(flipOffer(PAGE).canPrevious, false);
});

test('the bridge passes on what a page says of its pictures, and that an older one says nothing', () => {
  const sent = [];
  let show = null;
  const electron = { contextBridge: { exposeInMainWorld: (_name, api) => { show = api; } }, ipcRenderer: { send: (_channel, s) => sent.push(s), on: () => {} } };
  vm.runInNewContext(fs.readFileSync(path.join(root, 'apps/desktop/main/web-source-preload.cjs'), 'utf8'), { require: () => electron, window: {} });
  show.state({ index: 1, count: 3, title: 'Red scarf', picture: 2, pictures: 4 });
  show.state({ index: 1, count: 3, title: 'Red scarf' });
  show.state({ index: 1, count: 3, title: 'Red scarf', picture: '1', pictures: '4' });
  assert.deepEqual(sent.map((s) => [s.index, s.picture, s.pictures]), [[1, 2, 4], [1, 0, null], [1, 0, null]]);
});
