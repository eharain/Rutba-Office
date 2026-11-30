// The Recorder's and Live Broadcast's usability points (row S18 of Office
// 2.29.0, the list of 22 Nov), drawn without a window where a point is on a
// screen, read from the source where it is a key or a wiring.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.join(here, '..');
const studio = (file) => fs.readFileSync(path.join(root, 'apps', 'desktop', 'renderer', 'studio', file), 'utf8');

/** The studio's panels bundled for node, React shared with this test. */
let loaded = null;
function screens() {
  loaded ||= (async () => {
    const out = await esbuild.build({
      stdin: {
        contents: [
          "export { PropertiesColumn } from './apps/desktop/renderer/studio/properties.js';",
          "export { noVoiceText } from './apps/desktop/renderer/spoken/voices.js';",
          "export { t } from '@rutba/office-ui';",
        ].join('\n'),
        resolveDir: root,
        loader: 'js',
      },
      bundle: true,
      format: 'esm',
      platform: 'node',
      write: false,
      logLevel: 'silent',
      loader: { '.js': 'jsx', '.css': 'empty' },
      jsx: 'automatic',
      external: ['react', 'react-dom', 'react/jsx-runtime'],
    });
    const file = path.join(root, 'node_modules', `.studio-usability-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
}

const textOf = (html) => html.replace(/<[^>]*>/g, ' ').replace(/&#x27;/g, "'").replace(/&amp;/g, '&').replace(/\s+/g, ' ');
const noop = () => {};
const ITEM = { id: 'w1', kind: 'window', ref: '', label: '', box: { x: 0, y: 0, w: 1, h: 1 }, shape: 'rect', keep: true, mirror: false, crop: null };
const S = (more = {}) => ({
  selItem: null, selSound: null, isLive: false, clipping: false, spoken: false,
  barAct: { clip: noop, whole: noop, mirror: noop, place: noop, shape: noop, text: noop, change: noop, sound: noop },
  changeFrame: noop, changeStack: noop, withBox: noop, withItem: noop, chooseSource: noop,
  media: { sizeOf: () => null }, devices: { cameras: [] },
  stack: { placeholder: '', placeholderText: '', music: '', auto: 'off', rotate: { every: 10 } },
  ...more,
});
const drawProps = async (s) => { const { PropertiesColumn } = await screens(); return renderToStaticMarkup(React.createElement(PropertiesColumn, { s })); };

test('point 10: one word for cropping, Crop, with Remove crop beside it, greyed until a crop is made', async () => {
  const bare = await drawProps(S({ selItem: ITEM }));
  const text = textOf(bare);
  assert.match(text, /\bCrop\b/);
  assert.match(text, /Remove crop/);
  assert.doesNotMatch(text, /Edit crop|Whole picture|\bClip\b/);
  const whole = bare.match(/<button[^>]*st-whole[^>]*>/)[0];
  assert.match(whole, /disabled/, 'Remove crop waits for a crop');
  const cropped = await drawProps(S({ selItem: { ...ITEM, crop: { x: 0.1, y: 0.1, w: 0.5, h: 0.5 } } }));
  assert.doesNotMatch(cropped.match(/<button[^>]*st-whole[^>]*>/)[0], /disabled/);
  // The box drawn over the frame while cropping says the same word.
  assert.match(studio('window.js'), /st-drawn[^\n]*t\('common\.crop'\)/);
});

test('point 11: the no-voice message says where a voice is added', async () => {
  const { noVoiceText } = await screens();
  assert.match(noVoiceText(), /^No voice has been added\. Add one in Voices and languages, on the menu\.$/);
  assert.match(studio('spoken-run.js'), /new Error\(noVoiceText\(\)\)/);
});

test('point 9: Left, Top, Width and Height show their unit, percent of the frame', async () => {
  const html = await drawProps(S({ selItem: ITEM }));
  for (const cls of ['st-box-x', 'st-box-y', 'st-box-w', 'st-box-h']) {
    const at = html.indexOf(cls);
    assert.ok(at > 0, cls);
    const after = html.slice(at, at + 400);
    assert.match(after, /class="st-unit"[^>]*>%<\/span>/, `${cls} has % beside it`);
  }
  assert.match(html, /aria-label="Width, in percent of the frame"/);
  assert.doesNotMatch(html, />(Left|Top|Width|Height) %</, "the label carries no unit of its own");
});
