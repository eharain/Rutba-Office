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
          "export { PropertiesColumn, ItemProps } from './apps/desktop/renderer/studio/properties.js';",
          "export { soundOn, soundTurned } from './apps/desktop/renderer/studio/list.js';",
          "export { SourcesColumn } from './apps/desktop/renderer/studio/sources-column.js';",
          "export { PickRow, SceneStrip } from './apps/desktop/renderer/studio/scene-strip.js';",
          "export { noVoiceText } from './apps/desktop/renderer/spoken/voices.js';",
          "export { studioKeys, KeysDialog } from './apps/desktop/renderer/studio/keys-list.js';",
          "export { StudioSettings } from './apps/desktop/renderer/studio/settings-dialog.js';",
          "export { useSetups } from './apps/desktop/renderer/studio/setups-menu.js';",
          "export { MorePanel } from './apps/desktop/renderer/studio/more-panel.js';",
          "export { pictureChoices, watchingNow } from './apps/desktop/renderer/studio/shared.js';",
          "export { recordingsMenu, pointerAtRisk, PointerNote } from './apps/desktop/renderer/studio/record-extras.js';",
          "export { Prompter, PrompterDialog, prompterOf } from './apps/desktop/renderer/studio/prompter.js';",
          "export { normaliseStudio } from '@rutba/studio/compositor';",
          "export { StreamForm } from './apps/desktop/renderer/apps/broadcast/live-dialog.js';",
          "export { FollowPairDialog, pairChoices } from './apps/desktop/renderer/studio/follow-pair.js';",
          "export { streamTrouble, PressedDialog, LIVE_BAR_CSS } from './apps/desktop/renderer/studio/live-bar.js';",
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
  changeFrame: noop, changeStack: noop, withBox: noop, withItem: noop, inFrame: (it) => it, chooseSource: noop,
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
  assert.match(studio('parts.js'), /st-drawn[^\n]*t\('common\.crop'\)/);
  for (const frame of ['window.js', 'tall-frame.js']) assert.match(studio(frame), /<Drawn drawing=\{drawing\} \/>/, `${frame} draws that box`);
});

test('point 11: the no-voice message says where a voice is added', async () => {
  const { noVoiceText } = await screens();
  assert.match(noVoiceText(), /^No voice has been added\. Add one in Voices and languages, on the menu\.$/);
  assert.match(studio('spoken-run.js'), /new Error\(noVoiceText\(\)\)/);
});

test('Place shows its eight pictures; the percent boxes open under Exact place (S59 point 3)', async () => {
  const closed = await drawProps(S({ selItem: ITEM }));
  assert.equal([...closed.matchAll(/st-place-/g)].length >= 8, true, 'the places stay in view');
  assert.match(closed, /class="st-link st-exact" aria-expanded="false"/);
  assert.match(textOf(closed), /Exact place/);
  assert.doesNotMatch(closed, /st-box-[xywh]/);
});

test('point 9: Left, Top, Width and Height show their unit, percent of the frame', async () => {
  const { ItemProps } = await screens();
  const html = renderToStaticMarkup(React.createElement(ItemProps, { s: S({ selItem: ITEM }), item: ITEM, exact: true, setExact: noop }));
  for (const cls of ['st-box-x', 'st-box-y', 'st-box-w', 'st-box-h']) {
    const at = html.indexOf(cls);
    assert.ok(at > 0, cls);
    const after = html.slice(at, at + 400);
    assert.match(after, /class="st-unit"[^>]*>%<\/span>/, `${cls} has % beside it`);
  }
  assert.match(html, /aria-label="Width, in percent of the frame"/);
  assert.doesNotMatch(html, />(Left|Top|Width|Height) %</, "the label carries no unit of its own");
});

const MEDIA = { streamOf: () => null, stillOf: () => null, imageUrl: () => '', stateOf: () => 'idle', errorOf: () => null, soundState: () => 'idle', soundError: () => null, levelOf: () => 0 };
const drawSources = async (items) => {
  const { SourcesColumn } = await screens();
  return renderToStaticMarkup(React.createElement(SourcesColumn, { thumbs: {}, s: S({
    named: { items, sounds: [] }, media: MEDIA, selected: null, setSelected: noop, missing: [], onAirIds: [], sources: [],
    act: { live: noop, show: noop, move: noop, copyOf: noop, removeItem: noop, rename: noop, addItems: () => [], sound: noop, cameraDetails: noop },
  }) }));
};
const rowOf = (html, id) => { const at = html.indexOf(`data-id="${id}"`); return html.slice(at, html.indexOf('st-more', at)); };

test('point 1, S59 point 3: each source is one line with an eye that says what it does, and Start and Stop are in its menu', async () => {
  const cam = { id: 'c1', kind: 'camera', ref: 'cam-a', name: 'Desk camera', on: true, live: true, box: ITEM.box };
  const camStopped = { ...cam, id: 'c2', live: false };
  const hidden = { ...cam, id: 'c3', on: false };
  const html = await drawSources([cam, camStopped, hidden]);
  assert.match(rowOf(html, 'c1'), /st-eye on" data-tip="Take off the frame" aria-label="Take off the frame"/);
  const stoppedRow = textOf(rowOf(html, 'c2'));
  assert.match(stoppedRow, /Stopped: no picture coming in\./);
  assert.match(rowOf(html, 'c3'), /st-eye" data-tip="Show on the frame" aria-label="Show on the frame"/);
  assert.match(textOf(html), /Not shown/, 'the hidden row sits under Not shown');
  // One line each: the eye and the menu, nothing else to press.
  assert.doesNotMatch(html, /st-run|st-src-acts/);
  const menu = studio('sources-column.js');
  assert.match(menu, /label: it\.live \? t\('studio\.sources-column\.stop-the-picture'\) : t\('studio\.sources-column\.start-the-picture'\)/);
});

test('point 2: a window not chosen yet reads as waiting for a choice, not as broken', async () => {
  const html = await drawSources([{ id: 'w1', kind: 'window', ref: '', name: '', on: true, live: false, box: ITEM.box }]);
  const row = rowOf(html, 'w1');
  assert.doesNotMatch(textOf(row), /not chosen yet/);
  assert.match(textOf(row), /Chosen when you first show it\./);
  assert.match(textOf(row), /Choose/);
  assert.doesNotMatch(row, /class="[^"]*\bmiss\b/, 'not marked as missing');
  const { PickRow } = await screens();
  const drawPick = (sources) => renderToStaticMarkup(React.createElement(PickRow, { s: { pickRow: { kind: 'window', item: 'w1', current: '' }, sources, choosePick: noop, setPickRow: noop } }));
  assert.match(textOf(drawPick([])), /Which window to show\?/, 'said with no window to choose too');
  const pick = drawPick([{ id: 'a', kind: 'window', name: 'Letter', thumbnail: 'data:,x' }, { id: 'b', kind: 'screen', name: 'Screen 1' }]);
  // On the picture itself, a picture and a name for each window (S59 point 8).
  assert.match(pick, /^<div class="st-end st-pick-over">/);
  assert.match(pick, /data-source="a"[^>]*><img src="data:,x"[^>]*><span>Letter/);
  assert.doesNotMatch(pick, /Screen 1/);
  assert.match(textOf(pick), /Which window to show\? A new session asks once\./);
});

const SCENES = [
  { key: 'wide', name: 'Wide', own: true, layers: [] },
  { key: 'cam:1', name: 'Camera 1', own: true, layers: [] },
  { key: 'back-soon', name: 'Back soon', back: true, layers: [] },
];
const drawStrip = async ({ editing, isLive = false, onAirKey = '', airNow = false, menuFor = (sc) => (sc.own ? [{ label: 'Rename' }] : []), lost = {} }) => {
  const { SceneStrip } = await screens();
  return renderToStaticMarkup(React.createElement(SceneStrip, { editing, small: editing, s: S({
    scenes: SCENES, stack: { items: [], follow: {}, rotate: { keys: [] } }, media: MEDIA, isLive,
    sceneLost: (sc) => lost[sc.key] || [], unsetScene: () => false, sceneMenuItems: menuFor, sceneMenu: null, setSceneMenu: noop,
    pickScene: noop, openSetupAt: noop, moveSceneBy: noop, saveAsScene: noop, anyShown: true, onAirKey, airNow, nextKey: 'wide', holding: false,
  }) }));
};

test('a scene with a source not found keeps its own name; the mark and its tip say what is lost (B190)', async () => {
  const named = (html) => [...html.matchAll(/class="st-scene-name">([^<]*)</g)].map((m) => m[1]);
  const well = named(await drawStrip({ editing: false }));
  const html = await drawStrip({ editing: false, lost: { wide: [{ id: 'c', scope: 'item', name: 'HD webcam' }] } });
  assert.deepEqual(named(html), well);
  assert.equal([...html.matchAll(/st-lost-mark/g)].length, 1);
  const mark = /<span class="st-lost-mark"[^>]*>/.exec(html)[0];
  for (const attr of ['aria-label', 'data-tip']) assert.match(mark, new RegExp(`${attr}="[^"]*HD webcam[^"]*"`));
});

test('Save as scene stands beside the row of scenes, not in it, so it lies on none (S70)', async () => {
  const html = await drawStrip({ editing: true });
  const beside = html.indexOf('st-scenes-beside');
  const save = html.lastIndexOf('<button', html.indexOf('st-scene-save'));
  assert.ok(beside > 0 && save > beside, 'both stand in one line');
  // Every element of the row is closed before the button starts.
  const row = html.slice(html.lastIndexOf('<div', html.indexOf('role="toolbar"')), save);
  assert.equal([...row.matchAll(/<div\b/g)].length, [...row.matchAll(/<\/div>/g)].length);
  assert.doesNotMatch(await drawStrip({ editing: false }), /st-scene-save|st-scenes-beside/);
  const css = fs.readFileSync(new URL('../apps/desktop/renderer/studio/css.js', import.meta.url), 'utf8');
  assert.doesNotMatch(/^\.st-scene-save \{[^}]*\}/m.exec(css)[0], /sticky|z-index/);
});

test('a scene says SHOWING until a stream is live, and ON AIR only then (B153)', async () => {
  const before = await drawStrip({ editing: false, isLive: true, onAirKey: 'wide' });
  assert.match(before, /class="st-tag air showing">SHOWING</);
  assert.doesNotMatch(before, /ON AIR/);
  const during = await drawStrip({ editing: false, isLive: true, onAirKey: 'wide', airNow: true });
  assert.match(during, /class="st-tag air">ON AIR</);
  assert.doesNotMatch(during, /showing/i);
  // The picture's label, its LIVE badge, Set up's small picture, the status line and the title all ask the same thing.
  const panel = studio('live-panel.js');
  assert.match(panel, /const onAirLabel = airNow \? t\('studio\.live-panel\.on-air'\) : t\('studio\.showing'\);/);
  assert.match(panel, /\{airNow \? <span className="st-live-badge"/);
  assert.match(studio('setup-panel.js'), /s\.airNow \? t\('studio\.setup-panel\.on-air-now'\) : t\('studio\.showing'\)/);
  assert.match(studio('window.js'), /airNow \? t\('studio\.window\.on-air-name', \{ name: airName \}\) : t\('studio\.window\.showing-name'/);
  assert.match(studio('window.js'), /const airNow = live && wentOut;/);
});

test('a sound is turned on and off by one button, in one place (S59 point 3)', async () => {
  const { soundOn, soundTurned } = await screens();
  const pressed = (x) => { const next = { ...x, ...soundTurned(x) }; assert.notEqual(soundOn(next), soundOn(x), JSON.stringify(x)); return next; };
  for (const kind of ['mic', 'system']) for (const live of [true, false]) for (const muted of [true, false]) pressed(pressed({ kind, live, muted }));
  assert.equal(pressed({ kind: 'mic', live: true, muted: false }).live, true, 'a microphone is muted, and comes back at once');
  // Under the picture and in Arrange the same rule is used; Properties has the level and no second mute.
  for (const file of ['bottom-bar.js', 'sources-column.js']) assert.match(studio(file), /soundTurned\(/);
  assert.doesNotMatch(studio('properties.js'), /muted: !|st-bar-mute/);
});

test('the speaker of a sound is coloured only while it is on and heard (B154)', async () => {
  const { SourcesColumn } = await screens();
  const draw = (sound, state) => renderToStaticMarkup(React.createElement(SourcesColumn, { thumbs: {}, s: S({
    named: { items: [], sounds: [{ id: 's1', kind: 'system', name: 'Computer sound', ...sound }] }, media: { ...MEDIA, soundState: () => state }, selected: null, setSelected: noop, missing: [], onAirIds: [], sources: [],
    act: { live: noop, show: noop, move: noop, copyOf: noop, removeItem: noop, rename: noop, addItems: () => [], sound: noop, cameraDetails: noop },
  }) }));
  assert.match(draw({ live: true, muted: false }, 'live'), /st-mute on"/);
  assert.match(draw({ live: false, muted: false }, 'idle'), /st-mute"/, 'off');
  assert.match(draw({ live: true, muted: true }, 'live'), /st-mute"/, 'muted');
  assert.match(draw({ live: true, muted: false }, 'held'), /st-mute"/, 'held back while guests are in');
});

test('the number of people watching is not shown until a platform says one', async () => {
  const { watchingNow } = await screens();
  assert.equal(watchingNow([]), null);
  assert.equal(watchingNow([{ id: 'a', state: 'live' }, { id: 'b', state: 'live', viewers: null }]), null);
  assert.equal(watchingNow([{ id: 'a' }, { id: 'b', viewers: 0 }]), 0, 'a nought that was counted is one');
  assert.equal(watchingNow([{ viewers: 3 }, {}, { viewers: 4 }]), 7);
  assert.match(studio('window.js'), /const viewers = live \? watchingNow\(liveStatus\) : null;/);
  assert.match(studio('live-bar.js'), /\{open && viewers != null \? <span className="st-viewers"/);
});

test('point 3: in Set up each scene with a menu has a button for it, not right-click alone', async () => {
  const setup = await drawStrip({ editing: true });
  assert.equal(setup.split('class="st-scene-more"').length - 1, 2, 'one for each own scene');
  assert.match(setup, /aria-label="More for Wide"/);
  assert.match(setup, /data-tip="Rename, copy, update or delete this scene"/);
  // The scenes are still the same buttons the window checks find.
  assert.match(setup, /class="st-scene on" data-scene="wide"/);
  // Out of Set up a click on a scene changes it, and there is no menu.
  const main = await drawStrip({ editing: false });
  assert.doesNotMatch(main, /st-scene-more/);
  // The button opens the same menu as the right-click.
  const strip = fs.readFileSync(path.join(root, 'apps', 'desktop', 'renderer', 'studio', 'scene-strip.js'), 'utf8');
  assert.match(strip, /st-scene-more[\s\S]*?s\.setSceneMenu\(\{ x: r\.left, y: r\.bottom \+ 4, sc \}\)/);
});

test('point 25: Back soon is reached from its scene card and from any source in Properties', async () => {
  // In Live's Set up, Back soon's card has a menu with one entry, which opens its settings.
  const win = studio('window.js');
  assert.match(win, /if \(sc\.back && isLive\) return \[\{ label: t\('studio\.window\.set-back-soon'\)[^\n]*setSelected\(null\); setPanel\('setup'\);/);
  const setup = await drawStrip({ editing: true, isLive: true, menuFor: (sc) => (sc.back || sc.own ? [{ label: 'x' }] : []) });
  assert.match(setup, /data-tip="Set up Back soon"/);
  // With a source selected in Live, Properties offers the way to Back soon and Auto.
  const live = await drawProps(S({ selItem: ITEM, isLive: true, showControl: true, setSelected: noop }));
  assert.match(textOf(live), /Back soon and Auto/);
  const without = await drawProps(S({ selItem: ITEM, isLive: true, showControl: false, setSelected: noop }));
  assert.match(textOf(without), /Back soon/);
  assert.doesNotMatch(textOf(without), /Auto/, 'Auto is part of Show control');
  assert.match(live, /st-to-extras/);
  const rec = await drawProps(S({ selItem: ITEM, isLive: false }));
  assert.doesNotMatch(rec, /st-to-extras/, 'the Recorder has no Back soon');
});

test('point 4: the keys are listed in one place, from the menu and from the top line', async () => {
  const { studioKeys } = await screens();
  const live = studioKeys({ isLive: true });
  const rec = studioKeys({ isLive: false, stopKey: 'Ctrl+Shift+F9' });
  const keysOf = (list) => list.map((k) => k.keys);
  assert.deepEqual(keysOf(live), ['Ctrl+1', 'Ctrl+2', '1 … 9', 'B', 'Space', 'Ctrl+Z', 'Ctrl+Y']);
  assert.deepEqual(keysOf(rec), ['Ctrl+1', 'Ctrl+2', '1 … 9', 'Ctrl+Z', 'Ctrl+Y', 'Ctrl+Shift+F9']);
  assert.equal(live.find((k) => k.keys === 'B').what, 'Back soon');
  assert.match(live.find((k) => k.keys === 'Space').what, /^Take/);
  assert.equal(live.find((k) => k.keys === 'Ctrl+2').what, 'Open the Live panel');
  assert.equal(rec.at(-1).what, 'Stop the recording');
  for (const k of [...live, ...rec]) assert.ok(k.what && k.where, k.keys);
  // Each key listed is one the window answers (window.js, the keys).
  const win = studio('window.js');
  assert.match(win, /e\.key === '1'\) \{ e\.preventDefault\(\); goPanel\('setup'\)/);
  assert.match(win, /isLive && e\.key\.toLowerCase\(\) === 'b'/);
  assert.match(win, /e\.key === ' ' && holding/);
  // Opened from the menu and from More on the top line (S59).
  assert.match(win, /\{ label: t\('studio\.keyboard-keys'\), icon: 'info', run: \(\) => setKeysOpen\(true\) \}/);
  assert.match(win, /openKeys: \(\) => setKeysOpen\(true\)/);
  assert.match(studio('more-panel.js'), /className="st-keys-btn"[^\n]*onClick=\{then\(s\.openKeys\)\}/);
  assert.match(win, /keysOpen \? <KeysDialog isLive=\{isLive\} stopKey=\{keys\?\.stop \|\| ''\}/);
});

test('point 5: Undo and Redo say they walk back changes made in Arrange alone', async () => {
  const { t } = await screens();
  const win = studio('window.js');
  const undoTip = win.match(/st-undo-btn"[^\n]*?data-tip=\{t\('([^']+)'/)[1];
  const redoTip = win.match(/st-redo-btn"[^\n]*?data-tip=\{t\('([^']+)'/)[1];
  assert.equal(t(undoTip, { panel: 'Live' }), 'Undo a change made in Arrange (Ctrl+Z). Changes made on the Live panel are not undone.');
  assert.equal(t(redoTip), 'Redo a change made in Arrange (Ctrl+Y).');
});

const SETTINGS = { size: 1080, fps: 30, quality: 'standard', folder: 'D:\\Videos\\Recordings', isolated: false, liveCopy: false, countdown: 3, minimise: false, shot: 'program', shotTimer: 0 };
const drawSettings = async (more = {}) => {
  const { StudioSettings } = await screens();
  return renderToStaticMarkup(React.createElement(StudioSettings, { settings: SETTINGS, setupName: 'My setup', kept: true, busy: false, change: noop, chooseFolder: noop, onClose: noop, ...more }));
};
const heads = (html) => [...html.matchAll(/<div class="st-set-head"><h2>([^<]*)<\/h2><span>([^<]*)<\/span>/g)].map((m) => [m[1], m[2].replace(/&#x27;/g, "'")]);

test('point 6: Settings are grouped by topic, What is made and How you work, with where each is kept in its note', async () => {
  const saved = heads(await drawSettings());
  assert.deepEqual(saved.map((h) => h[0]), ['What is made', 'How you work']);
  assert.equal(saved[0][1], 'My setup: kept with the setup, and in its file');
  assert.equal(saved[1][1], 'The same whichever setup is open');
  // A new session is the same two groups, not a third name.
  const fresh = heads(await drawSettings({ kept: false }));
  assert.deepEqual(fresh.map((h) => h[0]), ['What is made', 'How you work']);
  assert.equal(fresh[0][1], 'For this session; the folder chosen last is used again. Save the session as a setup to keep the rest.');
  // What sits in each group.
  const html = await drawSettings();
  const [made, how] = html.split('aria-label="How you work"');
  for (const cls of ['st-size', 'st-fps', 'st-quality']) assert.match(made, new RegExp(cls));
  for (const cls of ['st-countdown', 'st-shot-of', 'st-shot-timer']) assert.match(how, new RegExp(cls));
});

test('point 7: a new session saves to the folder chosen last; streams stay off, as a clean session is', async () => {
  const win = studio('window.js');
  // Chosen: remembered beside the settings kept in every setup.
  assert.match(win, /change\(\{ folder: picked\[0\] \}\);\s*\/\/[^\n]*\n\s*globalRef\.current = \{ \.\.\.globalRef\.current, lastFolder: picked\[0\] \};\s*store\.setGlobal\(globalRef\.current\);/);
  // Used where a setup has no folder of its own, before the default.
  const use = win.indexOf('if (!joined.folder && globalRef.current.lastFolder) joined.folder = globalRef.current.lastFolder;');
  const fallback = win.indexOf('if (!joined.folder && paths?.videos)');
  assert.ok(use > 0 && use < fallback);
  // Settings kept in every setup no longer drop it when one of them changes.
  assert.match(win, /globalRef\.current = \{ \.\.\.globalRef\.current, \.\.\.globalSettings\(next\) \};/);
  // It never becomes a setup's own setting: joining drops a key it does not know.
  const { normaliseStudio } = await screens();
  assert.equal('lastFolder' in normaliseStudio({ ...SETTINGS, lastFolder: 'E:\\Clips' }), false);
});

/** More as the window draws it, with the setups read as the window reads them. */
const drawMore = async (more = {}, setup = {}) => {
  const { MorePanel, useSetups } = await screens();
  const Whole = () => {
    const setups = useSetups({ setup: { id: 'a', name: 'Morning show' }, index: null, saved: true, ...setup });
    return React.createElement(MorePanel, { s: { settings: SETTINGS, busy: false, into: null, recent: [], shell: {}, change: noop, takePicture: noop, editPrompter: noop, setups, ...more }, onClose: noop });
  };
  return renderToStaticMarkup(React.createElement(Whole));
};

test('point 8: the locked Saved setups says on the screen why its menu is gone', async () => {
  const live = await drawMore({}, { busy: true, lockedWhy: 'locked while live' });
  const row = live.match(/<button[^>]*class="st-more-row st-setup-btn locked"[^>]*disabled=""[^>]*>[\s\S]*?<\/button>/)[0];
  assert.match(textOf(row), /Saved setups Morning show, locked while live/);
  assert.match(row, /data-icon="lock"/);
  const open = (await drawMore()).match(/<button[^>]*class="st-more-row st-setup-btn"[^>]*>[\s\S]*?<\/button>/)[0];
  assert.match(textOf(open), /Saved setups Morning show is open\./);
  assert.doesNotMatch(open, /disabled=""/);
  // The words come from what is going on.
  const win = studio('window.js');
  assert.match(win, /lockedWhy: live \? t\('studio\.window\.locked-while-live'\) : trying \? t\('studio\.window\.locked-while-try'\) : phase !== 'setup' \? t\('studio\.window\.locked-while'\) : setup\?\.tools \? t\('studio\.window\.kept-opened-window'\) : ''/);
  const { t } = await screens();
  assert.equal(t('studio.window.locked-while'), 'locked while recording');
  assert.equal(t('studio.window.kept-opened-window'), 'kept for what opened this window');
});

test('point 12: what Take a picture takes, and when, are chosen beside its button', async () => {
  const { pictureChoices } = await screens();
  const html = await drawMore({ settings: { ...SETTINGS, folder: 'D:\\Rec' }, shotCount: null, pictureKey: 'F8' });
  const shoot = html.match(/<button[^>]*class="st-more-row st-shoot"[^>]*>[\s\S]*?<\/button>/)[0];
  assert.doesNotMatch(shoot, /disabled=""/);
  assert.match(textOf(shoot), /Take a picture .* F8/, 'with its key');
  assert.match(html, /class="st-more-opt st-shoot-pick"[^>]*data-tip="Take Picture: of what, and when"[^>]*>Options/);
  assert.match(await drawMore({ settings: { ...SETTINGS, folder: 'D:\\Rec' }, shotCount: 3 }), /st-shoot"[^>]*disabled=""/, 'not twice while the timer runs');
  assert.match(studio('window.js'), /className="rec-count st-shot-count" aria-live="assertive"/, 'and the timer counts over the picture');
  const changed = [];
  const items = pictureChoices({ ...SETTINGS, shot: 'program', shotTimer: 3 }, (p) => changed.push(p));
  assert.deepEqual(items.map((i) => i.label), ['Take Picture of', 'Picture timer']);
  const [of, timer] = items;
  assert.deepEqual(of.items.map((i) => [i.label, i.checked]), [['What is shown', true], ['The selected source', false]]);
  assert.deepEqual(timer.items.map((i) => [i.label, i.checked]), [['At once', false], ['After 3 s', true], ['After 5 s', false], ['After 10 s', false]]);
  of.items[1].run();
  timer.items[3].run();
  assert.deepEqual(changed, [{ shot: 'selected' }, { shotTimer: 10 }]);
  // The same two settings as in Settings, so both places stay one.
  const dialog = studio('settings-dialog.js');
  assert.match(dialog, /change\(\{ shot: v \}\)/);
  assert.match(dialog, /change\(\{ shotTimer: v \}\)/);
});

test('point 13: the size, the frames, the quality and the folder are said once, in Settings; the status line has the time left on the disk', async () => {
  assert.doesNotMatch(textOf(await drawMore()), /1920|frames a second|Standard|Saves to/);
  assert.doesNotMatch(studio('record-panel.js'), /settings\.(size|fps|quality)/);
  const main = studio('window.js');
  const status = main.slice(main.indexOf('<span className="st-status"'), main.indexOf('const overlayShared'));
  assert.match(status, /\{diskNote && !recording \?/);
  assert.doesNotMatch(status, /settings\.(size|fps|quality|folder)/);
  const dialog = studio('settings-dialog.js');
  for (const one of ['size', 'fps', 'quality', 'folder']) assert.match(dialog, new RegExp(`settings\\.${one}\\b`));
});

test('point 14: the recent recordings, each with Play, Edit in Video and Show in folder, from More', async () => {
  const { recordingsMenu } = await screens();
  const calls = [];
  const shell = { win: { create: (a) => calls.push(['open', a]) }, shell: { showInFolder: (a) => calls.push(['show', a]), openPath: (a) => { calls.push(['folder', a]); return Promise.resolve(); } } };
  const items = recordingsMenu([{ name: 'Demo.mp4', path: 'D:\\Rec\\Demo.mp4' }], shell, 'D:\\Rec');
  assert.equal(items[0].label, 'Demo.mp4');
  assert.deepEqual(items[0].items.map((i) => i.label), ['Play', 'Edit in Video', 'Show in folder']);
  for (const i of items[0].items) i.run();
  items.at(-1).run();
  assert.deepEqual(calls, [
    ['open', { app: 'video', file: 'D:\\Rec\\Demo.mp4' }],
    ['open', { app: 'video', file: 'D:\\Rec\\Demo.mp4', query: { edit: 1 } }],
    ['show', { path: 'D:\\Rec\\Demo.mp4' }],
    ['folder', { path: 'D:\\Rec' }],
  ]);
  const none = recordingsMenu([], shell, '');
  assert.equal(none[0].label, 'No recordings yet');
  assert.equal(none.at(-1).disabled, true);
  assert.match(await drawMore(), /class="st-more-row st-recordings" aria-haspopup="menu"/);
});

test('point 15: Keep sources apart is a switch in More too, with the same short name in Settings', async () => {
  const html = await drawMore();
  assert.match(html, /rec-toggle st-apart/);
  assert.match(textOf(html), /Keep sources apart Also save the screen, camera and sound as their own files, to edit as layers in Video\. Set before recording\./);
  // Off while recording, and not in a Recorder opened for a slide.
  assert.match(await drawMore({ busy: true }), /rec-toggle off st-apart/);
  assert.doesNotMatch(await drawMore({ into: { title: 'Slide 3' } }), /st-apart/);
  const settings = await drawSettings({ apart: true });
  assert.match(textOf(settings), /Keep sources apart/);
  assert.doesNotMatch(textOf(settings), /Each source as its own file/);
});

test('point 16: a person recording on their own brings up the prompter with a script of their own', async () => {
  const { Prompter, PrompterDialog, prompterOf } = await screens();
  // More offers it when no slide gave a script, and not when one did.
  assert.match(await drawMore(), /class="st-more-row st-prompter-btn"[^>]*aria-pressed="false"/);
  assert.match(await drawMore({ ownPrompter: { title: 'Your script', script: 'Hello', speed: 2.5 } }), /class="st-more-row st-prompter-btn on"/);
  assert.doesNotMatch(await drawMore({ brief: { prompter: { title: 'Slide 2', script: 'x', speed: 2.5 } } }), /st-prompter-btn/);
  // The dialog: type or paste, Show above the picture, and Hide once there is one.
  const ask = renderToStaticMarkup(React.createElement(PrompterDialog, { script: '', onShow: noop, onHide: null, onClose: noop }));
  assert.match(ask, /st-prompter-script/);
  assert.match(textOf(ask), /Show above the picture/);
  assert.doesNotMatch(ask, /st-prompter-hide/);
  assert.match(renderToStaticMarkup(React.createElement(PrompterDialog, { script: 'Hi', onShow: noop, onHide: noop, onClose: noop })), /st-prompter-hide/);
  // Shown as a slide's is, with Edit for one's own; a slide's script comes first, as before.
  const own = { title: 'Your script', script: 'Good morning, and welcome.', speed: 2.5 };
  const shown = renderToStaticMarkup(React.createElement(Prompter, { s: { ownPrompter: own, recording: false, elapsed: 0, editPrompter: noop, setPrompterSpeed: noop } }));
  assert.match(shown, /class="rec-prompter"/);
  assert.match(textOf(shown), /Your script/);
  assert.match(textOf(shown), /Good morning, and welcome\./);
  assert.match(shown, /rec-prompter-edit/);
  const slide = { title: 'Slide 2', script: 'From the slide.', speed: 2.5 };
  assert.equal(prompterOf({ brief: { prompter: slide }, ownPrompter: own }), slide);
  assert.equal(prompterOf({ brief: null, ownPrompter: null }), null);
  const fromSlide = renderToStaticMarkup(React.createElement(Prompter, { s: { brief: { prompter: slide }, ownPrompter: own, recording: false, elapsed: 0, editPrompter: noop, setPrompterSpeed: noop } }));
  assert.doesNotMatch(fromSlide, /rec-prompter-edit/);
  // The speed of one's own is kept here; a slide's still goes back to the session that asked.
  const win = studio('window.js');
  assert.match(win, /if \(!brief\?\.prompter\) \{ setOwnPrompter\(\(p\) => \(p \? \{ \.\.\.p, speed \} : p\)\); return; \}\s*setBrief[^\n]*\n\s*link\.current\?\.post\(\{ type: 'speed', value: speed \}\);/);
  assert.match(win, /\{brief\?\.prompter \|\| ownPrompter \? <style>\{PROMPTER_CSS\}<\/style> : null\}/);
});

test('point 17: before recording for another window, the pointer is warned of, with Use the screen', async () => {
  const { pointerAtRisk, PointerNote } = await screens();
  const win = { id: 'w', kind: 'window', ref: 'window:12', on: true };
  const scr = { id: 's', kind: 'screen', ref: 'screen:0', on: true };
  assert.equal(pointerAtRisk({ items: [win] }), win);
  assert.equal(pointerAtRisk({ items: [win, scr] }), null, 'a screen beside it keeps the pointer');
  assert.equal(pointerAtRisk({ items: [{ ...win, on: false }] }), null, 'a window not shown is not recorded');
  assert.equal(pointerAtRisk({ items: [{ ...win, ref: '' }] }), null, 'a window not chosen yet');
  const used = [];
  const html = renderToStaticMarkup(React.createElement(PointerNote, { s: { pointerRisk: win, canUseScreen: true, useScreenFor: (it) => used.push(it) } }));
  assert.match(textOf(html), /The pointer is not written down over another program's window\. Record its screen to keep it\./);
  assert.match(html, /class="st-made st-use-screen"/);
  assert.equal(renderToStaticMarkup(React.createElement(PointerNote, { s: { pointerRisk: null } })), '');
  // Said on the Record panel before recording, where the pointer is written down at all.
  assert.match(studio('record-panel.js'), /\{phase === 'setup' \? <PointerNote s=\{s\} \/> : null\}/);
  const w = studio('window.js');
  assert.match(w, /pointerRisk: into && into\.into !== 'slide' \? pointerAtRisk\(airStack\) : null/);
  // Use the screen turns that source into the screen, its crop dropped.
  assert.match(w, /const patch = \{ kind: 'screen', ref: screen\.id, name: screen\.name, was: '', crop: null,/);
  // The message once recording has started stays, for a case this misses.
  assert.match(w, /if \(!pt\?\.tracking\) toast\(t\('studio\.window\.pointer-not-written'\)/);
});

const live = (file) => fs.readFileSync(path.join(root, 'apps', 'desktop', 'renderer', 'apps', 'broadcast', file), 'utf8');
const PLATFORMS = { youtube: { name: 'YouTube', url: 'rtmp://a.rtmp.youtube.com/live2' }, instagram: { name: 'Instagram' } };

test('point 18: what YouTube and Instagram ask beyond the steps is a note of its own', async () => {
  const { StreamForm } = await screens();
  const html = renderToStaticMarkup(React.createElement(StreamForm, { shell: {}, platforms: PLATFORMS, editing: null }));
  assert.match(html, /class="lv-pnote" role="note"/);
  assert.match(textOf(html), /The first time, YouTube can take up to 24 hours to allow live streaming\. Ask for it a day ahead\./);
  const help = textOf(html.match(/<p class="lv-help">[\s\S]*?<\/p>/)[0]);
  assert.doesNotMatch(help, /24 hours/, 'the steps no longer carry the wait');
  const insta = renderToStaticMarkup(React.createElement(StreamForm, { shell: {}, platforms: PLATFORMS, editing: { id: 'd1', platform: 'instagram', name: 'Mine', shape: 'tall', hasKey: true } }));
  assert.match(textOf(insta), /Instagram gives a new key each time\. Paste the new one here before each broadcast\./);
  // And on its row in My streams.
  assert.match(live('live-dialog.js'), /d\.platform === 'instagram' \? ` · \$\{t\('broadcast\.live-dialog\.new-key-each'\)\}` : ''/);
});

test('point 19: Both adds a wide and a tall stream for one platform', async () => {
  const { StreamForm } = await screens();
  const add = renderToStaticMarkup(React.createElement(StreamForm, { shell: {}, platforms: PLATFORMS, editing: null }));
  assert.match(add, /data-shape="both"/);
  assert.match(textOf(add), /For a wide and a tall stream on this platform, choose Both\./);
  // A stream already made is one shape.
  const change = renderToStaticMarkup(React.createElement(StreamForm, { shell: {}, platforms: PLATFORMS, editing: { id: 'd1', platform: 'youtube', name: 'Mine', shape: 'wide', hasKey: true } }));
  assert.doesNotMatch(change, /data-shape="both"/);
  const src = live('live-dialog.js');
  assert.match(src, /shape: shape === 'both' \? 'wide' : shape,\s*key: key\.trim\(\) \|\| undefined,/);
  // The tall one is saved with no key, so My streams shows it as needing one.
  assert.match(src, /if \(shape === 'both'\) list = await shell\.live\.saveDestination\(\{ platform, name: t\('broadcast\.live-dialog\.name-tall', \{ name: name\.trim\(\) \|\| label \}\), url: address, shape: 'tall', key: tallKey\.trim\(\) \|\| undefined \}\);/);
});

test('point 20: Go live counts down, as Record does, with Cancel', () => {
  const bar = studio('live-bar.js');
  // Pressed: the countdown from Settings, or at once when it is None.
  assert.match(bar, /const go = \(\) => \{ if \(countdown > 0\) setCount\(countdown\); else goRef\.current\(\); \};/);
  // What the window asks first (before-live.js) goes on to the same countdown.
  assert.match(bar, /const ask = \(\) => \{ setUnsetAsk\(false\); if \(!before\?\.\(go\)\) go\(\); \};/);
  // A window with none chosen is asked about before that (S69).
  assert.match(bar, /const press = \(\) => \{ if \(unset\) setUnsetAsk\(true\); else ask\(\); \};/);
  assert.match(bar, /<UnsetWindowAsk name=\{unset\.name\} onGo=\{ask\} /);
  assert.match(bar, /if \(count <= 0\) \{ setCount\(null\); goRef\.current\(\); return undefined; \}/);
  assert.match(bar, /onClick=\{press\}/);
  // While counting: Cancel, and the button says how long is left; .lv-go stays for the window checks.
  assert.match(bar, /<button type="button" className="lv-cancel" onClick=\{\(\) => setCount\(null\)\}>\{t\('common\.cancel'\)\}<\/button>/);
  assert.match(bar, /className="lv-go counting" disabled aria-live="assertive" data-count=\{count\}/);
  // A stream turned off, or a recording started, stops it.
  assert.match(bar, /if \(count != null && \(!model\.canGo \|\| blocked\)\) setCount\(null\);/);
  assert.match(studio('window.js'), /countdown=\{settings\.countdown\}/);
});

test('points 21, 22: where a click on a scene goes is one plain choice, and Keep a copy sits with its shape', async () => {
  const { t } = await screens();
  const panel = studio('live-panel.js');
  // One choice, worded as what a click does, in place of the Preview first box and the hint that changed with it.
  assert.equal(t('studio.live-panel.click-puts'), 'A click puts it');
  assert.equal(t('studio.live-panel.in-next'), 'In Next');
  assert.equal(t('studio.live-panel.keys-1-9'), 'or keys 1 to 9');
  assert.match(panel, /<Seg value=\{stack\.previewFirst \? 'next' : 'air'\} options=\{\[\['air', t\('studio\.live-panel\.on-air'\)\], \['next', t\('studio\.live-panel\.in-next'\)\]\]\}/);
  assert.match(panel, /onChange=\{\(v\) => \{ if \(\(v === 'next'\) !== Boolean\(stack\.previewFirst\)\) s\.togglePreview\(\); \}\}/);
  assert.doesNotMatch(panel, /type="checkbox"/);
  // .st-preview-btn, clicked as the window checks do, still turns it the other way.
  assert.match(panel, /<span className="st-preview-btn" data-on=\{stack\.previewFirst \? '1' : '0'\} onClick=\{\(e\) => \{ if \(e\.target === e\.currentTarget\) s\.togglePreview\(\); \}\}>/);
  // What a click goes on with stays apart, after the gap.
  assert.ok(panel.indexOf('st-click-to') < panel.indexOf('st-dock-gap') && panel.indexOf('st-dock-gap') < panel.indexOf('{showControl && !holding ? transition : null}'));
  // Keep a copy and its shape in one group.
  const live = await drawMore({ isLive: true, settings: { ...SETTINGS, liveCopy: true, liveCopyShape: 'wide' } });
  assert.match(live, /class="st-more-pair st-copy-group on">[\s\S]*?st-keep-copy"[\s\S]*?class="[^"]*st-copy-shape"[\s\S]*?Wide[\s\S]*?Tall/);
  const barred = await drawMore({ isLive: true, noCopy: true, settings: { ...SETTINGS, liveCopy: true, liveCopyShape: 'wide' } });
  assert.match(barred, /rec-toggle off st-keep-copy/, 'not while the meeting lets no copy be kept');
  assert.doesNotMatch(barred, /st-copy-shape/);
  assert.equal(t('studio.keys-list.panel-click-puts', { panel: 'Live' }), 'Live, when a click puts a scene In Next');
});

test('point 23: Follow the speaker not paired yet opens the pairing, shots beside microphones', async () => {
  const { FollowPairDialog, pairChoices } = await screens();
  const scenes = [
    { key: 'wide', name: 'Wide', own: true },
    { key: 'cam:a', name: 'Anna', own: true },
    { key: 'cam:b', name: 'Bilal', own: true },
    { key: 'cam:c', name: 'Chen', own: true },
    { key: 'back', name: 'Back soon', own: true, back: true },
  ];
  const cams = scenes.slice(1, 4);
  const mics = [{ id: 'm1', name: 'Desk mic' }, { id: 'm2', name: 'Headset' }];
  // Three cameras, two microphones: the app no longer gives up; it guesses in order, and lists each shot.
  const first = pairChoices(scenes, cams, mics, {});
  assert.deepEqual(first.shots.map((x) => x.key), ['cam:a', 'cam:b', 'cam:c'], 'not the wide shot or Back soon');
  assert.deepEqual(first.pairs, { 'cam:a': 'm1', 'cam:b': 'm2' });
  // What was paired by hand comes first.
  assert.deepEqual(pairChoices(scenes, cams, mics, { 'cam:c': 'm2', 'cam:x': 'm1' }).pairs, { 'cam:c': 'm2' });
  const html = renderToStaticMarkup(React.createElement(FollowPairDialog, { ...first, mics, onStart: noop, onClose: noop }));
  assert.match(textOf(html), /Choose whose microphone goes with each shot\. When someone speaks, their shot goes on air\./);
  assert.equal((html.match(/class="rw-select st-pair-mic"/g) || []).length, 3);
  assert.match(html, /aria-label="Microphone for Chen"/);
  assert.match(html, /st-pair-start/);
  // No microphone at all: it says what to add, and only closes.
  const none = renderToStaticMarkup(React.createElement(FollowPairDialog, { ...first, mics: [], onStart: noop, onClose: noop }));
  assert.match(textOf(none), /Add the microphones in Arrange first\./);
  assert.doesNotMatch(none, /st-pair-start/);
  // Wired: the pairing replaces the message, and starting keeps the pairs.
  const w = studio('window.js');
  assert.match(w, /setPairAsk\(pairChoices\(scenes, cameraShots, mics, stack\.follow\)\);/);
  assert.match(w, /changeStack\(\(s\) => \(\{ \.\.\.s, follow: \{ \.\.\.s\.follow, \.\.\.pairs \} \}\), true, \{ record: false \}\);\s*setAuto\('follow'\);/);
  assert.doesNotMatch(w, /follow-speaker-needs/);
});

test('point 24: the tall picture says plainly whether it follows the wide, with Follow the wide again', async () => {
  const { t } = await screens();
  const src = studio('tall-frame.js');
  assert.match(src, /<div className=\{`st-tall-side\$\{kept \? ' kept' : ''\}`\} data-kept=\{kept \? '1' : '0'\}>/);
  assert.equal(t('studio.tall-frame.kept-scene-no'), 'Kept for this scene: it no longer follows the wide picture.');
  assert.match(t('studio.tall-frame.kept-scene-no'), /kept for this scene/i, 'the window check reads these words');
  assert.equal(t('studio.tall-frame.follows-wide-picture'), 'Follows the wide picture. Drag a picture here to set the tall one apart.');
  assert.equal(t('studio.tall-frame.follow-wide-again'), 'Follow the wide again');
  assert.match(src, /<Button primary icon="refresh" label=\{t\('studio\.tall-frame\.follow-wide-again'\)\} className="st-tall-reset"/);
});

test('a stream pressed on air: in trouble it says why with Try again and Turn off, well it asks, and a group asks by name (B152)', async () => {
  const { PressedDialog, LIVE_BAR_CSS } = await screens();
  const none = () => {};
  const tile = (id, name, state) => ({ id, state, on: true, stream: { id, name, platform: 'youtube' } });
  const draw = (p) => renderToStaticMarkup(React.createElement(PressedDialog, { said: new Map([['k', { refused: true }]]), platforms: { youtube: { name: 'YouTube' } }, onRetry: none, onMend: none, onOff: none, onClose: none, ...p }));
  const trouble = draw({ tiles: [tile('a', 'Church', 'retrying')] });
  assert.match(textOf(trouble), /Church, YouTube: the server is not answering\. Trying again\./);
  assert.match(trouble, /lv-retry/);
  assert.match(trouble, /lv-off-now/);
  assert.doesNotMatch(trouble, /lv-mend/, 'nothing to mend here');
  const refused = draw({ tiles: [tile('k', 'Church', 'refused')] });
  assert.match(textOf(refused), /Paste a new key/);
  assert.match(refused, /lv-retry/);
  const well = draw({ tiles: [tile('a', 'Church', 'live')] });
  assert.match(textOf(well), /Turn off Church\?/);
  assert.match(well, /lv-keep/);
  assert.doesNotMatch(well, /lv-retry/);
  const group = draw({ tiles: [tile('a', 'Church', 'live'), tile('b', 'School', 'live')], shape: 'wide' });
  assert.match(textOf(group), /Turn off the wide streams\?/);
  assert.match(textOf(group), /Church, School will stop/);
  // Each icon carries its stream's name, so two streams on one platform are told apart.
  assert.match(studio('live-bar.js'), /<span className="lv-name" dir="auto">\{d\.name\}<\/span>/);
  assert.match(LIVE_BAR_CSS, /\.lv-name \{[^}]*text-overflow: ellipsis/);
});

test('point 26: a stream that fails says which way, and offers Paste a new key', async () => {
  const { streamTrouble } = await screens();
  const name = 'Main, YouTube';
  // The platform turned the key down: said so, and not tried again.
  assert.equal(streamTrouble(name, { state: 'refused' }, { refused: true }), 'Main, YouTube: the platform turned the stream key down. It may be out of date: paste a new one.');
  // The address would not do.
  assert.equal(streamTrouble(name, { state: 'refused' }, { refused: false }), 'Main, YouTube: the server address could not be used. Check it in My streams.');
  // The server not reached is tried again, and is not the key.
  assert.equal(streamTrouble(name, { state: 'retrying' }, {}), 'Main, YouTube: the server is not answering. Trying again.');
  assert.equal(streamTrouble(name, { state: 'live' }, {}), '');
  const bar = studio('live-bar.js');
  // Said once as it happens, with the way to mend it as the message's button.
  assert.match(bar, /if \(tile\.state !== 'refused' \|\| told\.current\.has\(tile\.id\)\) continue;/);
  assert.match(bar, /\{ label: t\('studio\.live-bar\.paste-new-key'\), run: \(\) => setDialog\(\{ start: \{ id: d\.id \} \}\) \}/);
  assert.doesNotMatch(bar, /could-not-connect/);
});
