// The file a window is known by (B275): the one it holds now, not the one it
// was opened on. After Letter.docx was saved as Letter.rtf, opening
// Letter.docx brought the Rich Text window forward, and opening Letter.rtf
// made a second window on the same file.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { registerHooks } from 'node:module';

// The window manager and the calls windows make, on a stand-in for Electron: no window is made.
const made = [];
class FakeWindow {
  constructor(options) {
    Object.assign(this, { options, id: made.length + 1, on_: {}, gone: false, forward: 0 });
    this.webContents = { on() {}, setWindowOpenHandler() {}, getURL: () => '', send() {} };
    made.push(this);
  }
  static getAllWindows() { return made.filter((w) => !w.gone); }
  static fromId(id) { return made.find((w) => w.id === id && !w.gone) ?? null; }
  on(ev, fn) { (this.on_[ev] ||= []).push(fn); }
  once(ev, fn) { this.on(ev, fn); }
  getBounds() { return { x: 0, y: 0, width: 1200, height: 800 }; }
  getNormalBounds() { return this.getBounds(); }
  isMaximized() { return false; }
  isFullScreen() { return false; }
  isMinimized() { return false; }
  isVisible() { return true; }
  isDestroyed() { return this.gone; }
  getParentWindow() { return null; }
  setAppDetails() {}
  loadURL() {}
  show() {}
  focus() { this.forward += 1; }
}
const area = { x: 0, y: 0, width: 1920, height: 1032 };
const display = { id: 1, bounds: area, workArea: area };
globalThis.rutbaFakeElectron = {
  app: { on() {}, once() {}, isPackaged: true, getPath: () => '' },
  BrowserWindow: FakeWindow,
  screen: { on() {}, once() {}, getAllDisplays: () => [display], getPrimaryDisplay: () => display, getDisplayMatching: () => display },
  nativeTheme: { on() {}, once() {}, shouldUseDarkColors: false },
};
const NAMES = ['app', 'BrowserWindow', 'screen', 'nativeTheme', 'protocol', 'net', 'dialog', 'shell', 'desktopCapturer', 'nativeImage', 'session', 'Tray', 'Menu', 'powerMonitor', 'powerSaveBlocker', 'ipcMain', 'clipboard', 'ClipboardItem', 'globalShortcut', 'safeStorage', 'utilityProcess', 'webContents', 'systemPreferences', 'Notification'];
registerHooks({
  resolve: (name, context, next) => (name === 'electron'
    ? { url: `data:text/javascript,${encodeURIComponent(`const e = globalThis.rutbaFakeElectron; export const { ${NAMES.join(', ')} } = e; export default e;`)}`, shortCircuit: true }
    : next(name, context)),
});

const { createWindowManager } = await import('../packages/office-shell/src/electron/windows.js');
const { buildImplementations } = await import('../packages/office-shell/src/electron/ipc.js');

const store = () => ({ get: (_k, d) => d, set() {}, list: () => [], add() {}, remove() {}, clear() {} });
const stores = { settings: store(), recent: store(), state: store() };
const quitting = { value: false };
const windows = createWindowManager({ stores });
const { win: calls } = buildImplementations({ stores, windows, quitting });

const at = (name) => path.resolve('D:/Letters', name);
const open = (app, file) => FakeWindow.fromId(calls.create({ app, file }, null).id);
const refuses = (win, file) => assert.throws(() => calls.setFile({ file, check: true }, win), /That file is open in a window\. Close it first\./);

for (const app of ['word', 'sheets', 'slides', 'image', 'base', 'pdf', 'video']) {
  test(`${app}: saved under another name, the window answers to that name and no longer to the first`, () => {
    const [first, second] = [at(`${app}-Letter.one`), at(`${app}-Letter.two`)];
    const win = open(app, first);
    assert.equal(open(app, first), win, 'the file it was opened on finds it');
    calls.setFile({ file: second }, win);
    const forward = win.forward;
    assert.equal(open(app, second), win, 'the new name brings the window forward');
    assert.equal(win.forward, forward + 1);
    const other = open(app, first);
    assert.notEqual(other, win, 'the first file opens in a window of its own');
    assert.equal(open(app, first), other);
  });

  test(`${app}: a new file is known by its name from its first save`, () => {
    const win = open(app, null);
    const file = at(`${app}-New.one`);
    calls.setFile({ file }, win);
    assert.equal(open(app, file), win);
  });
}

test('a file another window of the app holds is not saved over; its own, and one held in another app, are', () => {
  const [mine, theirs] = [at('Mine.docx'), at('Theirs.docx')];
  const [win, other] = [open('word', mine), open('word', theirs)];
  refuses(win, theirs);
  assert.equal(open('word', mine), win, 'asking changes nothing');
  calls.setFile({ file: mine, check: true }, win);
  calls.setFile({ file: theirs, check: true }, open('sheets', at('Book.xlsx')));
  // Moved on to another file, the other window no longer holds the name.
  calls.setFile({ file: at('Elsewhere.docx') }, other);
  calls.setFile({ file: theirs, check: true }, win);
});

test('one file, however its path is written', { skip: process.platform !== 'win32' && 'the case of the letters counts here' }, () => {
  const win = open('word', at('Notes.docx'));
  calls.setFile({ file: at('Minutes.docx') }, win);
  assert.equal(open('word', at('MINUTES.DOCX').replace(/\\/g, '/')), win);
  refuses(open('word', null), at('minutes.docx'));
});

test('a new document started in the same window leaves the old file free to open', () => {
  const file = at('Old.docx');
  const win = open('word', file);
  calls.setFile({ file: null }, win);
  assert.notEqual(open('word', file), win);
});

// A window says which file it holds only if its app asks it to.
test('every app that holds a file tells its window which', () => {
  const dir = new URL('../apps/desktop/renderer/apps/', import.meta.url);
  const source = (name) => fs.readFileSync(new URL(name, dir), 'utf8');
  for (const name of ['word.js', 'sheets.js', 'slides.js', 'image.js', 'base.js', 'pictures.js', 'pdf/index.js', 'video/index.js', 'video/player.js']) assert.match(source(name), /\n  useWindowFile\(shell, /, name);
  for (const name of ['word.js', 'sheets.js', 'slides.js', 'image.js', 'base.js', 'pdf/index.js', 'video/index.js']) assert.match(source(name), /await askFileFree\(shell, /, name);
});
