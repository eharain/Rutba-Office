// What the screen of a call says about its line (Office 2.31, S87;
// CallView in renderer/apps/talk.js), drawn without a window: nothing while
// it is good, whose it is when it is poor, and a face in place of a picture
// the other side holds back.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

const here = path.dirname(fileURLToPath(import.meta.url));
class FakeStream {
  constructor(tracks = []) { this.tracks = [...tracks]; }
  getTracks() { return this.tracks; }
  getVideoTracks() { return this.tracks.filter((t) => t.kind === 'video'); }
  addTrack(t) { this.tracks.push(t); }
  removeTrack(t) { this.tracks = this.tracks.filter((x) => x !== t); }
}
globalThis.MediaStream ||= FakeStream;

let loaded = null;
function screen() {
  loaded ||= (async () => {
    const out = await esbuild.build({
      stdin: { contents: "export { CallView } from './apps/desktop/renderer/apps/talk.js';", resolveDir: path.join(here, '..'), loader: 'js' },
      bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
      loader: { '.js': 'jsx', '.css': 'empty' }, jsx: 'automatic', external: ['react', 'react-dom', 'react/jsx-runtime'],
    });
    const file = path.join(here, '..', 'node_modules', `.talk-call-screen-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
}

const draw = async (over = {}) => {
  const { CallView } = await screen();
  const call = { state: 'connected', peer: { id: 'u-ben', name: 'Ben Ortiz' }, remote: new FakeStream([{ kind: 'audio' }, { kind: 'video' }]), camera: null, screen: null, muted: false, code: '', startedAt: 0, theirsHeld: false, lineNow: () => '', ...over };
  return renderToStaticMarkup(React.createElement(CallView, { shell: {}, call, onShare: () => {} }));
};
const said = (html) => /<span class="tk-line"[^>]*>(.*?)<\/span><\/span>/.exec(html)?.[1].replace(/<[^>]*>/g, '').replace(/&#x27;/g, "'") ?? null;

test('a good line is not mentioned; a poor or lost one is, and whose it is', async () => {
  assert.equal(said(await draw()), null);
  const words = {};
  for (const line of ['again', 'held', 'mine', 'theirs']) {
    const html = await draw({ lineNow: () => line });
    assert.match(html, new RegExp(`role="status" data-line="${line}"`));
    words[line] = said(html);
  }
  assert.deepEqual(words, {
    again: 'The connection was lost. Joining again…',
    held: 'Your connection is poor. Only your voice is sent.',
    mine: 'Your connection is poor.',
    theirs: 'The connection to Ben Ortiz is poor.',
  });
});

test('a picture the other side holds back gives way to their face, and their voice goes on', async () => {
  assert.doesNotMatch(await draw(), /tk-remote-still/);
  const held = await draw({ theirsHeld: true });
  assert.match(held, /tk-remote-still/);
  assert.match(held, /tk-hidden/);
});
