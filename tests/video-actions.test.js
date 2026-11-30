// Clicks and keys shown on the picture, with a text log of what each click
// hit (S31): the shortcuts pressed while a screen is recorded named as
// Ctrl+Shift+S, F2 or Alt+Down (typing never written down), drawn as a
// badge of keys at the foot of the frame; what each click hit asked of the
// window pressed in ("cell L1", "the Save button", never what is typed in a
// box); and the two made into lines of what was done, in the film's time,
// copied or saved as text from the pointer's properties.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { shortcutLabel } from '../packages/office-shell/src/key-label.js';
import { compactPointer, badgeAt, pointerActions, POINTER_LOOK, BADGE_SECONDS } from '../packages/studio/src/pointer.js';
import { placeTakes } from '../packages/studio/src/recorder.js';
import { emptyProject, planPatches } from '../packages/studio/src/project.js';
import { buildPlan, paintFrame } from '../packages/studio/src/index.js';
import { describeElement, addHitDescriber, describeHit, installHitDescriber } from '../apps/desktop/renderer/hit-describe.js';
import { actionLine, actionLines, actionsText } from '../apps/desktop/renderer/apps/video/actions-log.js';
import { EventEmitter } from 'node:events';
import { listenForPresses, onScreen } from '../packages/office-shell/src/electron/press-listeners.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

const key = (k, code, mods = {}) => ({ type: 'keyDown', key: k, code, control: false, alt: false, shift: false, meta: false, isAutoRepeat: false, ...mods });

test('a shortcut is named; typing is not written down', () => {
  assert.equal(shortcutLabel(key('S', 'KeyS', { control: true, shift: true }), 'win32'), 'Ctrl+Shift+S');
  assert.equal(shortcutLabel(key('F2', 'F2'), 'win32'), 'F2');
  assert.equal(shortcutLabel(key('ArrowDown', 'ArrowDown', { alt: true }), 'win32'), 'Alt+Down');
  assert.equal(shortcutLabel(key('Escape', 'Escape'), 'win32'), 'Esc');
  assert.equal(shortcutLabel(key('!', 'Digit1', { control: true, shift: true }), 'win32'), 'Ctrl+Shift+1', 'the key, not the sign it makes');
  // Letters, capitals and signs typed are none of the log's business.
  assert.equal(shortcutLabel(key('a', 'KeyA'), 'win32'), null);
  assert.equal(shortcutLabel(key('A', 'KeyA', { shift: true }), 'win32'), null);
  assert.equal(shortcutLabel(key('@', 'KeyQ', { control: true, alt: true }), 'win32'), null, 'a sign made with AltGr is typing');
  assert.equal(shortcutLabel(key('S', 'KeyS', { control: true, isAutoRepeat: true }), 'win32'), null, 'a key held down is said once');
  assert.equal(shortcutLabel({ ...key('S', 'KeyS', { control: true }), type: 'keyUp' }, 'win32'), null);
  assert.equal(shortcutLabel(key('Control', 'ControlLeft', { control: true }), 'win32'), null, 'a modifier alone');
  assert.equal(shortcutLabel(key('s', 'KeyS', { meta: true, shift: true }), 'darwin'), 'Shift+Cmd+S');
});

test('kept small: the keys and what was hit go with the pointer, cut short', () => {
  const data = compactPointer({
    samples: [[0, 0.5, 0.5]],
    clicks: [[1.23456, 0.2, 0.3]],
    keys: [[2, 'F2'], [1.5, 'Ctrl+Shift+S'], [3, '  '], ['x', 'F3']],
    hits: [[1.23456, `cell L1${' '.repeat(3)}`], [1.6, 'x'.repeat(200)]],
  });
  assert.deepEqual(data.presses, [[1.5, 'Ctrl+Shift+S'], [2, 'F2']]);
  assert.deepEqual(data.hits[0], [1.235, 'cell L1']);
  assert.equal(data.hits[1][1].length, 80);
  assert.equal(data.clicks[0][0], data.hits[0][0], 'a hit keeps the time of its click');
  // A recording with only shortcuts still makes a pointer layer.
  const { doc } = placeTakes(emptyProject(), [{ ...SCREEN, pointer: { samples: [], clicks: [], keys: [[1, 'F2']] } }]);
  const layer = doc.patches.find((p) => p.type === 'pointer');
  assert.deepEqual(layer.presses, [[1, 'F2']]);
  assert.equal(layer.badges, true);
  assert.equal(POINTER_LOOK.badges, true);
});

test('a badge shows for a while after its key, the latest one on top', () => {
  const presses = [[1, 'F2'], [1.5, 'Ctrl+S']];
  assert.equal(badgeAt(presses, 0.9), null);
  assert.equal(badgeAt(presses, 1.2).keys, 'F2');
  assert.equal(badgeAt(presses, 1.6).keys, 'Ctrl+S');
  assert.equal(badgeAt(presses, 1.5 + BADGE_SECONDS + 0.01), null);
});

const SCREEN = { role: 'screen', url: 'C:/rec/Screen.webm', name: 'Screen', duration: 12, width: 1920, height: 1080, hasAudio: false };
function canvasStub() {
  const calls = [];
  const ctx = new Proxy({ calls, measureText: (s) => ({ width: String(s).length * 10 }), createLinearGradient: () => ({ addColorStop() {} }) }, {
    get: (o, k) => (k in o ? o[k] : (...args) => { calls.push([k, ...args]); }),
    set: (o, k, v) => { o[k] = v; return true; },
  });
  return { width: 0, height: 0, getContext: () => ctx, ctx };
}
function painted(doc, t) {
  const canvas = canvasStub();
  const s = { readyState: 4, paused: true, currentTime: 0, videoWidth: 1920, videoHeight: 1080 };
  const videos = { [SCREEN.url]: { el: s, img: s, width: 1920, height: 1080, duration: 12 } };
  const plan = buildPlan({ canvas, images: [], options: doc.options, layerPatches: planPatches(doc), videos, assets: {} });
  paintFrame(canvas.ctx, plan, t);
  return canvas.ctx.calls.filter((k) => k[0] === 'fillText').map((k) => k[1]);
}

test('drawn: the keys pressed as a badge of keys, or not when switched off', () => {
  const pointer = { samples: [[0, 0.5, 0.5], [6, 0.5, 0.5]], clicks: [], keys: [[2, 'Ctrl+Shift+S']] };
  const { doc } = placeTakes(emptyProject(), [{ ...SCREEN, pointer }]);
  assert.deepEqual(painted(doc, 2.4), ['Ctrl', '+', 'Shift', '+', 'S']);
  assert.deepEqual(painted(doc, 1.9), []);
  const off = { ...doc, patches: doc.patches.map((p) => (p.type === 'pointer' ? { ...p, badges: false } : p)) };
  assert.deepEqual(painted(off, 2.4), []);
});

test('what was done, in the film\'s time: through a trim, a speed and a reversed clip', () => {
  const layer = {
    timing: { start: 10, end: 14 }, offset: 2, speed: 2,
    clicks: [[1, 0.1, 0.1], [3, 0.5, 0.5], [6, 0.2, 0.2], [20, 0, 0]],
    hits: [[3, 'cell L1']],
    presses: [[4, 'F2'], [9, 'Ctrl+S']],
  };
  assert.deepEqual(pointerActions(layer), [
    { at: 10.5, kind: 'click', what: 'cell L1' },
    { at: 11, kind: 'key', keys: 'F2' },
    { at: 12, kind: 'click', what: null },
    { at: 13.5, kind: 'key', keys: 'Ctrl+S' },
  ]);
  const back = pointerActions({ ...layer, backward: true });
  assert.deepEqual(back.map((a) => a.at), [10.5, 12, 13, 13.5]);
  assert.deepEqual(pointerActions({}), []);
  // The lines and the text.
  assert.equal(actionLine({ kind: 'key', keys: 'F2' }), 'Pressed F2');
  assert.equal(actionLine({ kind: 'click', what: 'cell L1' }), 'Clicked cell L1');
  assert.equal(actionLine({ kind: 'click', what: null }), 'Clicked');
  assert.deepEqual(actionLines(layer).map((a) => a.line), ['Clicked cell L1', 'Pressed F2', 'Clicked', 'Pressed Ctrl+S']);
  const text = actionsText(layer).split('\n');
  assert.equal(text.length, 4);
  assert.match(text[0], /\tClicked cell L1$/);
  assert.match(text[1], /\tPressed F2$/);
});

/** A small stand-in for the page's elements. */
function node(tagName, attrs = {}, { text = '', parent = null, labels = null } = {}) {
  return {
    tagName, textContent: text, parentElement: parent, labels,
    getAttribute: (k) => (k in attrs ? attrs[k] : null),
  };
}

test('what a click hit: a control named by its label, never what is typed in a box', () => {
  const button = node('BUTTON', { 'aria-label': 'Save' });
  assert.equal(describeElement(node('SPAN', {}, { parent: button })), 'the Save button', 'the icon in the button');
  assert.equal(describeElement(node('BUTTON', {}, { text: '  Insert\n  row ' })), 'the Insert row button');
  assert.equal(describeElement(node('DIV', { role: 'menuitem' }, { text: 'Paste special' })), 'Paste special in the menu');
  assert.equal(describeElement(node('DIV', { role: 'tab', title: 'Home' })), 'the Home tab');
  assert.equal(describeElement(node('INPUT', { type: 'checkbox', 'aria-label': 'Wrap text' })), 'the Wrap text tick box');
  const typed = node('INPUT', { type: 'text', value: 'my secret words', placeholder: 'Find' }, { text: 'my secret words' });
  assert.equal(describeElement(typed), 'the Find box');
  const unnamed = node('TEXTAREA', {}, { text: 'what was written' });
  assert.equal(describeElement(unnamed), 'a box');
  assert.equal(describeElement(node('P', {}, { text: 'a page of words' })), null, 'a page\'s text is not said');
  assert.equal(describeElement(null), null);
  assert.equal(describeElement(node('A', {}, { text: 'x'.repeat(100) })).length < 80, true, 'a long name is cut');
});

test('an app\'s own describer is asked first, and taken away after', () => {
  const cell = node('DIV', { class: 'sh-cells' });
  const off = addHitDescriber((el) => (el === cell ? 'cell L1' : null));
  try {
    assert.equal(describeElement(cell), 'cell L1');
    assert.equal(describeElement(node('BUTTON', { 'aria-label': 'Bold' })), 'the Bold button');
  } finally { off(); }
  assert.equal(describeElement(cell), null);
  const throws = addHitDescriber(() => { throw new Error('no'); });
  try { assert.equal(describeElement(node('BUTTON', { 'aria-label': 'Bold' })), 'the Bold button'); } finally { throws(); }
  // The window answers the shell through a function it puts on itself.
  const win = { document: { elementFromPoint: (x, y) => (x === 5 && y === 6 ? node('BUTTON', { 'aria-label': 'Undo' }) : null) } };
  installHitDescriber(win);
  assert.equal(win.__rutbaDescribeHit(5, 6), 'the Undo button');
  assert.equal(win.__rutbaDescribeHit(1, 1), null);
  assert.equal(describeHit(0, 0, {}), null);
});

test('presses and keys are listened for in Office\'s app windows on screen only, never in a hidden helper window (R12)', () => {
  const win = ({ app = true, visible = true, minimized = false } = {}) => {
    const w = { app, visible, minimized, destroyed: false, webContents: new EventEmitter() };
    Object.assign(w, { isDestroyed: () => w.destroyed, isVisible: () => w.visible, isMinimized: () => w.minimized });
    return w;
  };
  const sheets = win();
  const minimized = win({ minimized: true });
  const hiddenApp = win({ visible: false });
  // A print being laid out, a picture of an equation, a notice: windows Office keeps, not app windows.
  const printHelper = win({ app: false, visible: false });
  const notice = win({ app: false });
  const all = [sheets, minimized, hiddenApp, printHelper, notice];
  const presses = [];
  const keys = [];
  const listeners = listenForPresses({ all, isAppWindow: (w) => w.app, press: (w, input) => presses.push([w, input.x]), key: (w, input) => keys.push([w, input.key]) });
  assert.deepEqual(listeners.map(([wc, event]) => [all.findIndex((w) => w.webContents === wc), event]), [[0, 'input-event'], [0, 'before-input-event'], [1, 'input-event'], [1, 'before-input-event'], [2, 'input-event'], [2, 'before-input-event']]);
  assert.equal(printHelper.webContents.listenerCount('input-event'), 0, 'a helper window is never listened to');
  assert.equal(notice.webContents.listenerCount('before-input-event'), 0);
  const press = (w, x) => w.webContents.emit('input-event', {}, { type: 'mouseDown', x });
  const type = (w, key) => w.webContents.emit('before-input-event', {}, { type: 'keyDown', key });
  for (const w of all) { press(w, all.indexOf(w)); type(w, `k${all.indexOf(w)}`); }
  sheets.webContents.emit('input-event', {}, { type: 'mouseMove', x: 9 });
  assert.deepEqual(presses, [[sheets, 0]], 'only the app window on screen, and only a press');
  assert.deepEqual(keys, [[sheets, 'k0']]);
  // Restored, a minimized app window is heard; hidden, Sheets no longer is.
  minimized.minimized = false;
  sheets.visible = false;
  press(minimized, 1);
  press(sheets, 0);
  assert.deepEqual(presses, [[sheets, 0], [minimized, 1]]);
  assert.equal(onScreen(minimized), true);
  assert.equal(onScreen(sheets), false);
  // No way to tell Office's windows: nothing is listened to.
  assert.deepEqual(listenForPresses({ all, isAppWindow: undefined, press: () => {}, key: () => {} }), []);
  // The shell hands it the window manager's own list of the windows it opened.
  const ipc = read('packages/office-shell/src/electron/ipc.js');
  assert.match(ipc, /tr\.listeners\.push\(\.\.\.listenForPresses\(\{\s*all: BrowserWindow\.getAllWindows\(\),\s*isAppWindow: windows\?\.isOwnWindow,/);
  assert.doesNotMatch(ipc, /wc\.on\('input-event'/, 'no other listener on every window');
  const manager = read('packages/office-shell/src/electron/windows.js');
  assert.match(manager, /const isOwnWindow = \(w\) => !w\.isDestroyed\(\) && meta\.has\(w\.id\);/);
  assert.match(manager, /fullscreen, isOwnWindow \};/);
});

test('wired: the shell listens for presses and keys in its own windows and asks what was hit; Sheets says the cell', () => {
  const ipc = read('packages/office-shell/src/electron/ipc.js');
  assert.match(read('packages/office-shell/src/electron/press-listeners.js'), /wc\.on\('before-input-event', keyFn\)/);
  assert.match(ipc, /shortcutLabel\(input, process\.platform\)/);
  assert.match(ipc, /globalThis\.__rutbaDescribeHit/);
  assert.match(ipc, /executeJavaScript\(js, false\)/);
  assert.match(ipc, /removeListener\(event, fn\)/, 'both listeners are taken off when the recording stops');
  assert.match(ipc, /keys: tr\.keys, hits: tr\.hits/);
  assert.match(read('apps/desktop/renderer/index.js'), /installHitDescriber\(window\)/);
  const sheets = read('apps/desktop/renderer/apps/sheets.js');
  assert.match(sheets, /addHitDescriber\(/);
  assert.match(sheets, /t\('[^']*', \{ cell: cellRef\(at\.row, at\.col\) \}\)/);
  assert.match(read('apps/desktop/renderer/studio/window.js'), /pointer\.keys\?\.length/);
  const inspector = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(inspector, /<ActionsLog pointer=\{pointer\}/);
  assert.match(inspector, /badges: e\.target\.checked/);
  assert.match(read('apps/desktop/renderer/apps/video/index.js'), /textOut=\{textOut\}/);
});
