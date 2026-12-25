// Where Mail's message and draft windows open (B258, owner, 2026-12-25: a
// window lying exactly on Mail looked like Mail, and Mail was closed for it):
// a step off the window they come from, wholly on its screen, never filling
// it, and never remembered as Mail's own place.

import test from 'node:test';
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { besidePlace, STEP } from '../packages/office-shell/src/electron/beside.js';

const LEAST = { width: 1000, height: 600 };
const FULL_HD = { x: 0, y: 0, width: 1920, height: 1032 };
const inside = (b, a) => b.x >= a.x && b.y >= a.y && b.x + b.width <= a.x + a.width && b.y + b.height <= a.y + a.height;
const place = (from, area = FULL_HD, taken = [], size = from) => besidePlace({ from, size, least: LEAST, area, taken });

test('a step down and across, at the same size where there is room', () => {
  assert.deepEqual(place({ x: 100, y: 40, width: 1440, height: 900 }), { x: 100 + STEP, y: 40 + STEP, width: 1440, height: 900 });
});

test('a little smaller when that is all it takes to stay on the screen', () => {
  const at = place({ x: 100, y: 110, width: 1440, height: 900 });
  assert.deepEqual(at, { x: 132, y: 142, width: 1440, height: 890 });
  assert.ok(inside(at, FULL_HD));
});

test('from a maximised window: a step in from the corner of the screen, at the size Mail goes back to', () => {
  // Windows gives a maximised window's corner as a few pixels off the screen.
  const from = { x: -8, y: -8, width: 1936, height: 1048 };
  assert.deepEqual(place(from, FULL_HD, [], { width: 1440, height: 900 }), { x: 32, y: 32, width: 1440, height: 900 });
  const large = place(from);
  assert.ok(inside(large, FULL_HD) && large.width < 1920 && large.height < 1032, JSON.stringify(large));
});

test('on a small screen, even one smaller than Mail is laid out for, it is still inside and still a step off', () => {
  for (const area of [{ x: 0, y: 0, width: 1366, height: 728 }, { x: 0, y: 0, width: 960, height: 500 }]) {
    const at = place({ x: 0, y: 0, width: area.width, height: area.height }, area);
    assert.ok(inside(at, area), JSON.stringify(at));
    assert.ok(at.x >= STEP && at.y >= STEP, JSON.stringify(at));
  }
});

test('on the screen the first window is on: to the right, to the left and above the main one', () => {
  for (const area of [{ x: 1920, y: 0, width: 2560, height: 1392 }, { x: -1920, y: 0, width: 1920, height: 1032 }, { x: 0, y: -1080, width: 1920, height: 1032 }]) {
    const from = { x: area.x + 60, y: area.y + 20, width: 1440, height: 900 };
    const at = place(from, area);
    assert.deepEqual({ x: at.x, y: at.y }, { x: from.x + STEP, y: from.y + STEP });
    assert.ok(inside(at, area), JSON.stringify(at));
  }
});

test('from a window partly off the screen, or in its far corner, it comes wholly onto it', () => {
  for (const from of [{ x: 1700, y: 900, width: 1440, height: 900 }, { x: -700, y: -20, width: 1440, height: 900 }, { x: 919, y: 431, width: 1000, height: 600 }]) {
    const at = place(from);
    assert.ok(inside(at, FULL_HD), JSON.stringify(at));
    assert.ok(at.width >= LEAST.width && at.height >= LEAST.height, JSON.stringify(at));
    assert.ok(at.x !== from.x && at.y !== from.y);
  }
});

test('many in a row: each on a corner of its own, none off the screen, and a closed one leaves its place free', () => {
  for (const from of [{ x: 100, y: 40, width: 1440, height: 900 }, { x: 0, y: 0, width: 1920, height: 1032 }]) {
    const open = [];
    for (let i = 0; i < 12; i += 1) open.push(place(from, FULL_HD, open));
    assert.ok(open.every((b) => inside(b, FULL_HD)), JSON.stringify(open));
    assert.equal(new Set([from, ...open].map((b) => `${b.x},${b.y}`)).size, 13, JSON.stringify(open));
    assert.deepEqual(open[1], { ...open[0], x: open[0].x + STEP, y: open[0].y + STEP });
    assert.deepEqual(place(from, FULL_HD, open.slice(1)), open[0]);
  }
});

// The window manager itself, on a stand-in for Electron: no window is made.
const made = [];
class FakeWindow {
  constructor(options) {
    Object.assign(this, { options, id: made.length + 1, on_: {}, filled: false, gone: false });
    this.normal = { x: options.x ?? 240, y: options.y ?? 66, width: options.width, height: options.height };
    this.webContents = { on() {}, setWindowOpenHandler() {} };
    made.push(this);
  }
  static getAllWindows() { return made.filter((w) => !w.gone); }
  static fromId(id) { return made.find((w) => w.id === id && !w.gone) ?? null; }
  on(ev, fn) { (this.on_[ev] ||= []).push(fn); }
  once(ev, fn) { this.on(ev, fn); }
  emit(ev) { for (const fn of this.on_[ev] || []) fn({ preventDefault() {} }); }
  maximize() { this.filled = true; }
  getBounds() { return this.filled ? { x: -8, y: -8, width: 1936, height: 1048 } : { ...this.normal }; }
  getNormalBounds() { return { ...this.normal }; }
  isMaximized() { return this.filled; }
  isFullScreen() { return false; }
  isMinimized() { return false; }
  isVisible() { return true; }
  isDestroyed() { return this.gone; }
  getParentWindow() { return null; }
  setAppDetails() {}
  loadURL() {}
  show() {}
  close() { this.emit('close'); this.gone = true; this.emit('closed'); }
}
const display = { id: 1, bounds: { x: 0, y: 0, width: 1920, height: 1080 }, workArea: FULL_HD };
globalThis.rutbaFakeElectron = {
  app: { on() {}, isPackaged: true, getPath: () => '' },
  BrowserWindow: FakeWindow,
  screen: { getAllDisplays: () => [display], getPrimaryDisplay: () => display, getDisplayMatching: () => display },
  nativeTheme: { shouldUseDarkColors: false },
};
registerHooks({
  resolve: (name, context, next) => (name === 'electron'
    ? { url: `data:text/javascript,${encodeURIComponent('const e = globalThis.rutbaFakeElectron; export const { app, BrowserWindow, screen, nativeTheme, protocol, net } = e; export default e;')}`, shortCircuit: true }
    : next(name, context)),
});

test('the window manager: Mail maximised, a message beside it is not, and nothing done to it changes where Mail opens', async (t) => {
  const kept = {};
  for (const name of ['RUTBA_WINDOW_DISPLAY', 'RUTBA_WINDOW_SIZE']) { kept[name] = process.env[name]; delete process.env[name]; }
  t.after(() => { for (const [name, value] of Object.entries(kept)) if (value === undefined) delete process.env[name]; else process.env[name] = value; });
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const { createWindowManager } = await import('../packages/office-shell/src/electron/windows.js');
  const settings = new Map([['window.mail', { x: 240, y: 66, width: 1440, height: 900, maximized: true }]]);
  const windows = createWindowManager({ stores: { settings: { get: (k, d) => settings.get(k) ?? d, set: (k, v) => settings.set(k, v) } } });
  const remembered = JSON.stringify(settings.get('window.mail'));

  const mail = windows.open({ app: 'mail' });
  assert.equal(mail.isMaximized(), true, 'Mail itself opens as it was left');
  const message = windows.open({ app: 'mail', query: { message: '{}' }, besideId: mail.id });
  assert.equal(message.isMaximized(), false);
  assert.deepEqual(message.getBounds(), { x: 32, y: 32, width: 1440, height: 900 });
  const draft = windows.open({ app: 'mail', query: { compose: 'k' }, besideId: mail.id });
  assert.deepEqual(draft.getBounds(), { x: 64, y: 64, width: 1440, height: 900 });

  message.normal = { x: 500, y: 200, width: 1100, height: 700 };
  message.emit('move');
  message.emit('resize');
  draft.maximize();
  draft.emit('resize');
  t.mock.timers.tick(1000);
  message.close();
  draft.close();
  assert.equal(JSON.stringify(settings.get('window.mail')), remembered);
  assert.equal(mail.isDestroyed(), false);

  // A second Mail window from the menu is one of Mail's own: at its place, and remembered.
  const second = windows.open({ app: 'mail' });
  assert.equal(second.isMaximized(), true);
  second.filled = false;
  second.normal = { x: 10, y: 20, width: 1200, height: 800 };
  second.close();
  assert.deepEqual(settings.get('window.mail'), { x: 10, y: 20, width: 1200, height: 800, maximized: false });

  // What a capture asks for stands: the size it names, and the spot above the screens.
  process.env.RUTBA_WINDOW_SIZE = '1300x860';
  process.env.RUTBA_WINDOW_DISPLAY = 'above';
  const shot = windows.open({ app: 'mail', query: { message: '{}' }, besideId: mail.id });
  assert.deepEqual(shot.getBounds(), { x: 100, y: -960, width: 1300, height: 860 });
  // And a check's window stays off every screen, still a step from the one it came from.
  delete process.env.RUTBA_WINDOW_SIZE;
  process.env.RUTBA_WINDOW_DISPLAY = 'offscreen';
  const hidden = windows.open({ app: 'mail' });
  const besideHidden = windows.open({ app: 'mail', query: { message: '{}' }, besideId: hidden.id });
  assert.ok(besideHidden.getBounds().x > display.bounds.width);
  assert.deepEqual(besideHidden.getBounds(), { ...hidden.getBounds(), x: hidden.getBounds().x + STEP, y: hidden.getBounds().y + STEP });
});
