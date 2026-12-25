// The first screens of Recorder and Live Broadcast (S59, S47, S48, S67), drawn
// without a window where a point is on a screen, read from the source where it
// is a wiring.
//
// Live Broadcast's first stream: asked where to go live in the main space, one
// platform pressed, its key pasted, and it is on. A tall stream has a key of
// its own, and one without is quiet, not wrong. A computer that cannot make a
// live stream is told so when a stream is added, with what to do about it.
//
// The first screen does the job and no more: one line of sound and camera
// under the picture, and the rest behind More, each with a line on what it is.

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
          "export { RecordPanel } from './apps/desktop/renderer/studio/record-panel.js';",
          "export { BottomBar } from './apps/desktop/renderer/studio/bottom-bar.js';",
          "export { MorePanel } from './apps/desktop/renderer/studio/more-panel.js';",
          "export { EndCard, nameToChange, renamedTo, trialLines } from './apps/desktop/renderer/studio/end-card.js';",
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
  const html = draw(LivePanel, { s: { whereTo: { WhereToGo, platforms: PLATFORMS, pick() {}, later() {} }, liveBarHost: null, savedBand: null } });
  assert.match(textOf(html), /Where do you want to go live\?/);
  assert.equal(html.match(/class="lv-where-pt"/g).length, 10, 'every platform, each with its name');
  for (const m of html.matchAll(/<button[^>]*class="lv-where-pt"[^>]*>([\s\S]*?)<\/button>/g)) assert.match(m[1], /<\/span><span>[^<]+<\/span>/, 'none without words');
  assert.doesNotMatch(html, /st-scenes|st-dock/, 'the first screen does the one job');
  assert.match(textOf(html), /Set up the picture first/, 'and the picture is one press away');
  assert.match(textOf(draw(WhereToGo, { platforms: PLATFORMS, onPick() {}, onLater() {}, onTry() {} })), /Try it first/);
  // Asked only once the streams are read and there is none, not while live, not in the tools' own session.
  assert.match(studio('window.js'), /whereTo: isLive && !running && !whereLater && !setup\?\.tools && liveStreams\?\.count === 0/);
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
  assert.match(bar, /if \(session\.current \|\| \(phaseRef\.current !== 'off' && !tryingRef\.current\)\) return;\s*const fresh = ids\.filter/, 'nothing joins a broadcast that is open without being pressed');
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
  // Asked when a stream is added and at Try it first, never as the program opens.
  const bar = studio('live-bar.js');
  assert.equal(bar.match(/canStream\(\)/g).length, 2);
  assert.match(bar, /const tryIt = useCallback\(async \(\) => \{[^}]*const can = await canStream\(\);/s);
  assert.doesNotMatch(bar, /useEffect\([^;]*canStream/);
});

/** What a panel is drawn from, as the window gives it (window.js). */
const SCENES = ['Screen', 'A window', 'Screen and camera', 'Camera'].map((name, i) => ({ key: `s${i}`, name })).concat({ key: 'sound-only', name: 'Sound only', soundOnly: true });
const studioState = (more = {}) => {
  const calls = [];
  return {
    calls,
    named: {
      sounds: [{ id: 'm', kind: 'mic', live: true, muted: false, ref: '' }, { id: 'c', kind: 'system', live: false }],
      items: [{ id: 'k', kind: 'camera', ref: '', name: '' }],
      cameraOff: false,
    },
    devices: { mics: [{ id: 'mic1', name: 'Desk microphone' }], cameras: [{ id: 'cam1', name: 'Front camera' }] },
    media: { soundState: () => 'live', web: null },
    act: { sound: (id, change) => calls.push([id, change]) },
    scenes: SCENES, cameraNote: () => null, sceneLost: () => [], unsetScene: () => false, sceneMenuItems: () => [], nextKey: 's0',
    stack: { follow: {}, rotate: { keys: [] } }, airStack: { items: [] }, canvases: {}, settings: { folder: 'D:\\Rec', isolated: false },
    phase: 'setup', recordLabel: 'Record', canRecord: true, spoken: { state: {}, typed: {}, ready: false, looking: false, changeTyped() {} }, recent: [], shell: {},
    ...more,
  };
};

test('Microphone, Computer sound and Camera are one line, each with its name and whether it is on', async () => {
  const { BottomBar } = await screens();
  const html = draw(BottomBar, { s: studioState() });
  const buttons = [...html.matchAll(/<button[^>]*class="([^"]*)"[^>]*>([\s\S]*?)<\/button>/g)].map((m) => [m[1], textOf(m[2]).trim()]);
  assert.deepEqual(buttons.map((b) => b[1]), ['Microphone: On', 'Desk microphone', 'Computer sound: Off', 'Camera: On', 'Front camera']);
  assert.equal(html.match(/st-mic/g).length, 2, 'the one button for the microphone, and the one to choose it');
  const off = draw(BottomBar, { s: studioState({ named: { sounds: [{ id: 'm', kind: 'mic', live: true, muted: true }], items: [], cameraOff: false } }) });
  assert.match(textOf(off), /Microphone: Off/);
  assert.doesNotMatch(textOf(off), /Computer sound|Camera/, 'none that the setup does not have');
  // Off, or stopped in Arrange: one press has it heard again.
  assert.match(studio('bottom-bar.js'), /s\.act\.sound\(mic\.id, soundTurned\(mic\)\)/);
});

test('the rest is behind More, each with its name and a line on what it does', async () => {
  const { MorePanel, RecordPanel } = await screens();
  const more = (s) => draw(MorePanel, { s: { ...studioState(), guests: { enabled: true, show() {} }, setups: { items: [], locked: false, saved: false, name: 'x' }, ...s }, onClose() {} });
  const names = (html) => [...html.matchAll(/class="st-more-text"><b[^>]*>([^<]+)<\/b><small>([^<]+)<\/small>/g)].map((m) => m[1]);
  assert.deepEqual(names(more({ isLive: false })), ['Take a picture', 'Text to speech', 'Teleprompter', 'Guests', 'Keep sources apart', 'Recordings', 'Saved setups', 'Settings', 'Keyboard keys']);
  assert.deepEqual(names(more({ isLive: true })), ['Take a picture', 'Text to speech', 'Guests', 'Keep a copy', 'Show control', 'Saved setups', 'Settings', 'Keyboard keys']);
  // Where to go live is asked first: only what can be used then.
  assert.deepEqual(names(more({ isLive: true, whereTo: {} })), ['Saved setups', 'Settings', 'Keyboard keys']);
  const first = draw(RecordPanel, { s: studioState() });
  assert.doesNotMatch(first, /st-shoot|st-typed|st-prompter-btn|st-apart|st-recordings|st-setup-btn/);
});

test("Recorder's first screen: what to record, the picture, the sound and camera line, Record; none without words", async () => {
  const { RecordPanel } = await screens();
  const html = draw(RecordPanel, { s: studioState() });
  const words = [...html.matchAll(/<button[^>]*>([\s\S]*?)<\/button>/g)].map((m) => textOf(m[1]).trim());
  for (const w of words) assert.match(w, /[A-Za-z]{3}/, 'a button without words');
  for (const name of ['Screen', 'A window', 'Screen and camera', 'Camera', 'Sound only']) assert.ok(words.some((w) => w.replace(/^\d /, '') === name), name);
  assert.equal(words.at(-1), 'Record');
  // With Arrange and More on the top line.
  const top = studio('window.js').match(/const top = \([\s\S]*?\n {2}\);/)[0];
  assert.match(top, /data-panel="setup"[^\n]*t\('common\.arrange'\)\}<\/button>|data-panel="setup"[^\n]*\}<\/button>/);
  assert.equal(top.match(/<button/g).length, 5, 'Undo, Redo and the way back show in Arrange alone');
  assert.ok(words.length + 2 <= 14, `${words.length + 2} controls`);
  const recording = draw(RecordPanel, { s: studioState({ phase: 'recording', recording: true, elapsed: 1000 }) });
  assert.match(textOf(recording), /Pause/);
  // The button's words are what a press does, so a pressed state beside them would say it twice (B217).
  for (const paused of [false, true]) {
    const pause = draw(RecordPanel, { s: studioState({ phase: 'recording', recording: true, paused, elapsed: 1000 }) }).match(/<button[^>]*st-pause[^>]*>/)[0];
    assert.doesNotMatch(pause, /aria-pressed/);
  }
  assert.match(textOf(draw(RecordPanel, { s: studioState({ phase: 'recording', recording: true, paused: true, elapsed: 1000 }) })), /Resume/);
  // Stop says Stop, and Microphone, Computer sound and Camera say On or Off (B243).
  assert.doesNotMatch(recording.match(/<button[^>]*st-record[^>]*>/)[0], /aria-pressed/);
  const { BottomBar } = await screens();
  for (const muted of [false, true]) {
    const sounds = [{ id: 'm', kind: 'mic', live: true, muted }, { id: 'c', kind: 'system', live: true, muted }];
    const bar = draw(BottomBar, { s: studioState({ named: { sounds, items: [{ id: 'k', kind: 'camera' }], cameraOff: muted } }) });
    assert.equal(textOf(bar).match(muted ? /: Off/g : /: On/g).length, 3);
    assert.doesNotMatch(bar, /aria-pressed/);
  }
  // Everywhere else in the two apps: a pressed button's name is the same pressed or not.
  for (const file of fs.readdirSync(path.join(root, 'apps/desktop/renderer/studio')).filter((f) => f.endsWith('.js'))) {
    for (const [button] of studio(file).matchAll(/<(?:button|Button|Row)\b[^\n]*aria-pressed=[^\n]*/g)) {
      assert.doesNotMatch(button, /\b(?:aria-label|label|name)=\{[^}]*\?/, `${file}: a name that changes`);
      if (!/\b(?:aria-label|label|name)=/.test(button)) assert.doesNotMatch(button, /\btitle=\{[^}]*\?/, `${file}: a title that changes is the name of a button without words`);
    }
  }
  // A stream's tile says On, Off or Live in its label.
  const tile = studio('live-bar.js').match(/<button[^\n]*lv-tile-go[^\n]*/)[0];
  assert.match(tile, /aria-label=\{label\}/);
  assert.doesNotMatch(tile, /aria-pressed/);
});

test('Show control: Next, Take, Straight cut and Fade between, and Auto are on the Live screen when it is on, and not when it is off', async () => {
  const { LivePanel } = await screens();
  const live = (more) => draw(LivePanel, { s: studioState({ isLive: true, stack: { follow: {}, rotate: { keys: [], every: 20 }, auto: 'off', transition: 'cut' }, ...more }) });
  const off = live({ showControl: false });
  assert.doesNotMatch(off, /st-preview-btn|st-transition|st-auto|st-take/);
  assert.match(off, /st-scenes-area/, 'the scenes are there');
  const on = live({ showControl: true });
  for (const name of ['st-preview-btn', 'st-transition', 'st-auto']) assert.match(on, new RegExp(name), name);
  assert.match(live({ showControl: true, holding: true }), /st-take-btn/);
  // In use, it is in view whatever was chosen; put away, what it was doing stops.
  const win = studio('window.js');
  assert.match(win, /const showControl = settings\.showControl \|\| controlInUse;/);
  assert.match(win, /if \(!on\) \{\s+if \(stackRef\.current\.previewFirst\) togglePreview\(\);\s+if \(stackRef\.current\.auto !== 'off'\) setAuto\('off'\);/);
});

test('the end is one card over the picture, with the scenes still under it', async () => {
  const { RecordPanel, EndCard } = await screens();
  const saved = { path: 'D:\\Videos\\Recording 2026-12-24 10.00.00.webm', seconds: 754, written: 5_000_000, thumb: null };
  const s = studioState({ saved, ended: null, ending: true, askRename() {}, clearEnd() {} });
  const html = draw(RecordPanel, { s });
  const at = html.indexOf('st-end"');
  assert.ok(at > html.indexOf('st-air') && at < html.indexOf('st-under-frame'), 'on the picture itself');
  assert.match(html, /st-scenes-area/, 'and the scenes stay where they are');
  for (const name of ['st-play', 'st-rename', 'st-edit', 'st-show', 'st-again']) assert.match(html, new RegExp(name), name);
  assert.match(textOf(html), /12 min 34 s/);
  assert.doesNotMatch(draw(RecordPanel, { s: studioState({ saved, ending: false }) }), /st-end"/);
  // A broadcast: the same card with its length, and with no copy it says so and offers no file.
  const aired = draw(EndCard, { s: { ...s, ended: { seconds: 61 } } });
  assert.match(textOf(aired), /Broadcast ended · 1 min 1 s/);
  assert.match(aired, /st-play[\s\S]*st-rename[\s\S]*st-edit[\s\S]*st-show[\s\S]*st-again/);
  const bare = draw(EndCard, { s: { ...s, saved: null, ended: { seconds: 61 } } });
  assert.match(textOf(bare), /No copy was kept on this PC\./);
  assert.doesNotMatch(bare, /st-play|st-rename|st-edit|st-show/);
  assert.match(bare, /st-again/);
  // Live Broadcast draws the same one, and only a broadcast that went out ends with it.
  assert.match(studio('live-panel.js'), /\{s\.ending \? <EndCard s=\{s\} \/> : /);
  assert.match(studio('window.js'), /if \(p === 'off' && wasOut\.current != null\) \{ setEnded\(/);
});

test('a trial ends on the same card, with how it went in plain words and never as a broadcast', async () => {
  const { EndCard, trialLines } = await screens();
  const good = { seconds: 12, enough: true, fps: 29.8, asked: 30, held: true, mbps: 4.46, dropped: 0, sound: 'heard' };
  const card = (tried) => draw(EndCard, { s: { ...studioState({ clearEnd() {} }), saved: null, ended: { seconds: tried.seconds, tried } } });
  const html = card(good);
  const text = textOf(html);
  assert.match(text, /Trial ended · 12 s/);
  assert.match(text, /The speed held: 30 of 30 pictures a second, at 4\.5 Mb\/s\./);
  assert.match(text, /Pictures dropped: 0/);
  assert.match(text, /Sound was heard\./);
  assert.match(text, /Nothing left this computer/);
  assert.doesNotMatch(text, /[Bb]roadcast|[Oo]n air|No copy/);
  assert.match(html, /st-again/);
  assert.match(trialLines({ ...good, held: false, fps: 14.2 })[0], /did not hold: 14 of 30/);
  // Sound let go is told only when there was some (S82).
  assert.doesNotMatch(text, /sound dropped/);
  assert.match(trialLines({ ...good, droppedSound: 4 })[2], /Pieces of sound dropped: 4/);
  assert.match(trialLines({ ...good, sound: 'silent' })[2], /nothing was heard/);
  assert.match(trialLines({ ...good, sound: 'none' })[2], /No sound was sent/);
  assert.deepEqual(trialLines({ ...good, enough: false }).length, 1);
  // Nothing in the window calls it live.
  assert.match(studio('window.js'), /const live = running && !trying;/);
  assert.match(studio('live-bar.js'), /const airWord = trying \? t\('studio\.trying-nobody-see'\)/);
  assert.match(studio('live-bar.js'), /const open = running && !trying;/);
});

test('choosing a window or a screen is on the picture itself, on Next while the picture on air is held', async () => {
  const { RecordPanel } = await screens();
  const s = studioState({ pickRow: { kind: 'window', item: 'w1', current: '' }, choosePick() {}, setPickRow() {}, sources: [{ id: 'a', kind: 'window', name: 'Letter' }] });
  const html = draw(RecordPanel, { s });
  const at = html.indexOf('st-pick-over');
  assert.ok(at > html.indexOf('st-air') && at < html.indexOf('st-under-frame'));
  assert.match(studio('live-panel.js'), /className="st-next"[^>]*><PickRow s=\{s\} \/>/);
  assert.match(studio('live-panel.js'), /holding \? null : <PickRow s=\{s\} \/>/);
});

test('Rename on the end card keeps the folder and the ending, and takes out what a file name cannot have', async () => {
  const { nameToChange, renamedTo } = await screens();
  const file = 'D:\\Videos\\Recording 1.webm';
  assert.equal(nameToChange(file), 'Recording 1');
  assert.deepEqual(renamedTo(file, 'Lesson v1.2'), { name: 'Lesson v1.2.webm', path: 'D:\\Videos\\Lesson v1.2.webm' });
  assert.equal(renamedTo(file, 'Lesson.WEBM').name, 'Lesson.webm');
  assert.equal(renamedTo(file, '..\\a/b: c?').name, '.. a b c.webm');
  assert.equal(renamedTo(file, ' ?? '), null);
  assert.equal(renamedTo('/home/me/talk.webm', 'x').path, '/home/me/x.webm');
});
