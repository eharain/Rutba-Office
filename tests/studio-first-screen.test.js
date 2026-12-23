// The first screens of Recorder and Live Broadcast (S59, S47, S48, S67), drawn
// without a window where a point is on a screen, read from the source where it
// is a wiring.
//
// Live Broadcast's first stream: asked where to go live in the main space, one
// platform pressed, its key pasted, and it is on. A tall stream has a key of
// its own, and one without is quiet, not wrong. A computer that cannot make a
// live stream is told so when a stream is added, with what to do about it.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const studio = (file) => fs.readFileSync(path.join(root, 'apps', 'desktop', 'renderer', 'studio', file), 'utf8');

/** What is tested bundled for node, React shared with this test. */
let loaded = null;
function screens() {
  loaded ||= (async () => {
    const out = await esbuild.build({
      stdin: {
        contents: [
          "export { StreamForm, WhereToGo, nowReady } from './apps/desktop/renderer/apps/broadcast/live-dialog.js';",
          "export { whyNotLive } from './apps/desktop/renderer/apps/broadcast/live.js';",
          "export { LiveBar, LIVE_BAR_CSS } from './apps/desktop/renderer/studio/live-bar.js';",
          "export { LivePanel } from './apps/desktop/renderer/studio/live-panel.js';",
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
    const file = path.join(root, 'node_modules', `.studio-first-screen-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
}

const draw = (part, props) => renderToStaticMarkup(React.createElement(part, props));
const textOf = (html) => html.replace(/<[^>]*>/g, ' ').replace(/&#x27;/g, "'").replace(/&amp;/g, '&').replace(/\s+/g, ' ');
const PLATFORMS = { youtube: { name: 'YouTube', url: 'rtmp://a.rtmp.youtube.com/live2' }, twitch: { name: 'Twitch', url: 'rtmp://live.twitch.tv/app' } };

test('Live Broadcast with no stream asks where to go live, in the main space', async () => {
  const { LivePanel, WhereToGo } = await screens();
  const html = draw(LivePanel, { s: { whereTo: { platforms: PLATFORMS, pick() {}, later() {} }, liveBarHost: null, savedBand: null } });
  assert.match(textOf(html), /Where do you want to go live\?/);
  assert.equal(html.match(/class="lv-where-pt"/g).length, 10, 'every platform, each with its name');
  for (const m of html.matchAll(/<button[^>]*class="lv-where-pt"[^>]*>([\s\S]*?)<\/button>/g)) assert.match(m[1], /<\/span><span>[^<]+<\/span>/, 'none without words');
  assert.doesNotMatch(html, /st-scenes|st-dock/, 'the first screen does the one job');
  assert.match(textOf(html), /Set up the picture first/, 'and the picture is one press away');
  assert.match(textOf(draw(WhereToGo, { platforms: PLATFORMS, onPick() {}, onLater() {}, onTry() {} })), /Try it first/);
  // Asked only once the streams are read and there is none, not while live, not in the tools' own session.
  assert.match(studio('window.js'), /whereTo: isLive && !live && !whereLater && !setup\?\.tools && liveStreams\?\.count === 0/);
});

test('a platform chosen there leaves only its key to give', async () => {
  const { StreamForm } = await screens();
  const html = draw(StreamForm, { shell: {}, platforms: PLATFORMS, editing: null, first: 'twitch', focusKey: true });
  assert.match(textOf(html), /Go live on Twitch/);
  assert.doesNotMatch(html, /class="lv-pt/, 'the platforms are not asked again');
  assert.match(html, /class="[^"]*lv-keyfield/);
  assert.match(html, /class="[^"]*lv-save[^"]*"[^>]*>(?:<[^>]*>)*Save/);
});

test('a stream is on from the moment it has a key, one just changed is left as it is', async () => {
  const { nowReady } = await screens();
  const wide = { id: 'a', hasKey: true };
  const tall = { id: 'b', hasKey: false };
  assert.deepEqual(nowReady([], [wide, tall]), ['a'], 'one with no key cannot go out');
  assert.deepEqual(nowReady([wide, tall], [wide, { ...tall, hasKey: true }]), ['b'], 'given its key later');
  assert.deepEqual(nowReady([wide], [{ ...wide, name: 'New name' }]), []);
  const bar = studio('live-bar.js');
  assert.match(bar, /if \(session\.current \|\| phaseRef\.current !== 'off'\) return;\s*const fresh = ids\.filter/, 'nothing joins a broadcast that is open without being pressed');
  assert.match(studio('window.js'), /onReady=\{\(ids\) => liveControl\.current\?\.ready\(ids\)\}/, 'the same from My streams in the menu');
});

test('Both says that Tall needs a key of its own, and takes it there', async () => {
  const { StreamForm } = await screens();
  const src = fs.readFileSync(path.join(root, 'apps', 'desktop', 'renderer', 'apps', 'broadcast', 'live-dialog.js'), 'utf8');
  const wide = draw(StreamForm, { shell: {}, platforms: PLATFORMS, editing: null });
  assert.doesNotMatch(textOf(wide), /Stream key for the tall one/, 'one stream, one key');
  assert.match(src, /\{shape === 'both' \? \(\s*<label className="lv-field">/);
  assert.match(src, /key: tallKey\.trim\(\) \|\| undefined/);
});

test('a stream with no key is quiet, not wrong; Wide and Tall are named only with a tall stream', async () => {
  const { LIVE_BAR_CSS } = await screens();
  const bar = studio('live-bar.js');
  const tone = bar.match(/const tone = [^;]+;/)[0];
  assert.doesNotMatch(tone, /nokey/);
  assert.match(LIVE_BAR_CSS, /\.lv-tile\.quiet \{/);
  assert.match(bar, /named=\{model\.tall\.tiles\.length > 0\}/);
});

test('a computer that cannot go live is told why and what to do', async () => {
  const { whyNotLive } = await screens();
  const big = { width: 1920, height: 1080, fps: 60, kbps: 9000 };
  const yes = async () => ({ config: {} });
  const no = async () => null;
  assert.equal(await whyNotLive(big, { video: yes, audio: yes }), null);
  const less = await whyNotLive(big, { video: async (v) => (v.height <= 720 && v.fps <= 30 ? { config: {} } : null), audio: yes });
  assert.equal(less.smaller, true);
  assert.match(less.text, /1280 × 720 at 30/);
  const none = await whyNotLive(big, { video: no, audio: yes, windows: true });
  assert.equal(none.smaller, false);
  assert.match(none.text, /H\.264.*driver of its graphics card.*Media Feature Pack/);
  assert.doesNotMatch((await whyNotLive(big, { video: no, audio: yes, windows: false })).text, /Windows/);
  assert.match((await whyNotLive(big, { video: yes, audio: no, windows: true })).text, /AAC.*Media Feature Pack/);
  // Asked when a stream is added, never as the program opens.
  const bar = studio('live-bar.js');
  assert.equal(bar.match(/canStream\(\)/g).length, 1);
  assert.doesNotMatch(bar, /useEffect\([^;]*canStream/);
});
