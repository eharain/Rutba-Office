// The update notice waits while a window is on air or recording, and shows
// afterwards (S51). Drawn without a window.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');

let loaded = null;
const shellParts = () => {
  loaded ||= (async () => {
    const out = await esbuild.build({
      stdin: { contents: "export { UpdatePrompt } from './apps/desktop/renderer/shell.js';", resolveDir: root, loader: 'js' },
      bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
      loader: { '.js': 'jsx', '.css': 'empty', '.svg': 'dataurl', '.png': 'dataurl' }, jsx: 'automatic',
      external: ['react', 'react-dom', 'react/jsx-runtime'],
    });
    const file = path.join(root, 'node_modules', `.update-waits-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
};
const drawn = async (update, more = {}) => {
  const { UpdatePrompt } = await shellParts();
  return renderToStaticMarkup(React.createElement(UpdatePrompt, { shell: { update: {} }, update, away: null, insist: null, onAway: () => {}, ...more }));
};

test('an update found, coming down or ready shows no notice while a window is on air or recording', async () => {
  for (const state of ['available', 'downloading', 'ready']) {
    assert.match(await drawn({ state, available: '9.9.9', waits: false }), /9\.9\.9/, state);
    assert.equal(await drawn({ state, available: '9.9.9', waits: true }), '', state);
  }
});

test('nor does the card that says which version this is now', async () => {
  const update = { state: 'current', arrived: { from: '9.9.8', to: '9.9.9', seen: false } };
  assert.match(await drawn(update), /9\.9\.9/);
  assert.equal(await drawn({ ...update, waits: true }), '');
});

test('asked for from the status bar, it comes at once', async () => {
  assert.match(await drawn({ state: 'ready', available: '9.9.9', waits: true }, { insist: '9.9.9' }), /9\.9\.9/);
});
