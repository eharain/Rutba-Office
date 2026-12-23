// The studio's checks start from a setup of their own: one written to the store
// with the sources and settings the check wants, the one the window opens on.
//
// A person's window opens clean and offers the saved setups (D-2026-11-22-11).
// A check's opens on this one: in a check run, and only then, the window opens
// the setup with this id when it is the app's last used (studio/window.js), as
// a person opens one from the Setups menu. The clean start, opening from the
// menu and Reset are checked in verify-studio-setups.js.

import { STORE, CHECK_SETUP, normaliseIndex, normaliseSetup, withSetup, markUsed, setupSettings, globalSettings } from '@rutba/studio/setup';
import { materialiseScenes, normaliseStack } from '@rutba/studio/stack';
import { BrowserWindow } from 'electron';

export { CHECK_SETUP };

/** The three things kept in the store for a setup called `name`, opened in `app`. */
export function checkSetup({ app, stack, studio, name = 'Check' }) {
  const setup = normaliseSetup({ id: CHECK_SETUP, name, app, usedAt: 1, stack: materialiseScenes(normaliseStack(stack)), settings: setupSettings(studio) }, { app });
  return { setup, index: markUsed(withSetup(normaliseIndex({}), setup), CHECK_SETUP, app, 1), global: globalSettings(studio) };
}

const KEYS = [STORE.index, STORE.setup(CHECK_SETUP), STORE.global];

/** The setup written through a window's store; answers what was there, for restoreSetup. */
export async function seedSetup(js, o) {
  const { setup, index, global } = checkSetup(o);
  const kept = await js(`Promise.all(${JSON.stringify(KEYS)}.map((key) => window.rutbaOffice.store.get({ key, fallback: null })))`);
  await js(`Promise.all([
    window.rutbaOffice.store.set({ key: ${JSON.stringify(STORE.index)}, value: ${JSON.stringify(index)} }),
    window.rutbaOffice.store.set({ key: ${JSON.stringify(STORE.setup(CHECK_SETUP))}, value: ${JSON.stringify(setup)} }),
    window.rutbaOffice.store.set({ key: ${JSON.stringify(STORE.global)}, value: ${JSON.stringify(global)} }),
  ]).then(() => 1)`);
  return kept;
}

export const restoreSetup = (js, kept) => js(`Promise.all(${JSON.stringify(KEYS)}.map((key, i) => window.rutbaOffice.store.set({ key, value: ${JSON.stringify(kept)}[i] }))).then(() => 1)`);

/** The setup as it is kept now. */
export const readSetup = (js) => js(`window.rutbaOffice.store.get({ key: ${JSON.stringify(STORE.setup(CHECK_SETUP))}, fallback: null })`);

/** The setup written straight to the settings store, before a window opens. */
export function seedSetupStore(stores, o) {
  const { setup, index, global } = checkSetup(o);
  stores.settings.set(STORE.index, index);
  stores.settings.set(STORE.setup(CHECK_SETUP), setup);
  stores.settings.set(STORE.global, global);
}

export const CHECK_SOUNDS = (mic = true) => [{ id: 'mic-1', kind: 'mic', ref: '', name: '', live: mic, muted: false, gain: 1 }, { id: 'system-1', kind: 'system', ref: '', name: '', live: false, muted: false, gain: 1 }];

/** The windows there are now, for recorderOpened to tell the new one by. */
export const windowsNow = () => new Set(BrowserWindow.getAllWindows().map((w) => w.id));

/** The Recorder window another window has just opened (A7), once it is drawn: { rw, rjs }. */
export async function recorderOpened(until, known, ms = 15000) {
  const fresh = () => BrowserWindow.getAllWindows().find((w) => !known.has(w.id) && !w.isDestroyed() && w.webContents.getURL().includes('app=recorder')) || null;
  await until(() => Boolean(fresh()), 'the Recorder window', ms);
  const rw = fresh();
  const rjs = (code) => rw.webContents.executeJavaScript(code);
  await until(() => rjs(`Boolean(document.querySelector('.st-panels'))`).catch(() => false), 'the Recorder drawn', ms);
  return { rw, rjs };
}

/**
 * What sits behind More (S59), pressed as a person does: More opened where the
 * row is not on the page yet, then the row, once it can be pressed. Answers 1,
 * or which row is missing or stays greyed.
 */
export const IN_MORE = (sel) => `(async () => {
  const row = () => document.querySelector(${JSON.stringify(sel)});
  if (!row()) document.querySelector('.st-more-btn')?.click();
  for (let n = 0; n < 60 && !row(); n += 1) await new Promise((r) => setTimeout(r, 50));
  if (!row()) return 'no ' + ${JSON.stringify(sel)};
  for (let n = 0; n < 120 && row()?.disabled; n += 1) await new Promise((r) => setTimeout(r, 50));
  if (!row() || row().disabled) return 'greyed ' + ${JSON.stringify(sel)};
  row().click();
  return 1;
})()`;

/** More opened, for a check that reads a row in it. Answers whether it is open. */
export const OPEN_MORE = `(async () => {
  if (!document.querySelector('.st-morebox')) document.querySelector('.st-more-btn')?.click();
  for (let n = 0; n < 60 && !document.querySelector('.st-morebox'); n += 1) await new Promise((r) => setTimeout(r, 50));
  return Boolean(document.querySelector('.st-morebox'));
})()`;

/** More put away, where a check has read or changed a switch in it. */
export const CLOSE_MORE = `(document.querySelector('.st-morebox') && document.querySelector('.st-more-btn')?.click(), 1)`;

/** Guests: the button at the top while people are here, its row in More until then. */
export const OPEN_GUESTS = `(async () => {
  const at = document.querySelector('.st-guests-btn');
  if (at) { at.click(); return 1; }
  return ${IN_MORE('.st-guests-open')};
})()`;

/** The four numbers in Properties, behind Exact place. Answers whether they are there. */
export const EXACT_PLACE = `(async () => {
  const there = () => Boolean(document.querySelector('.st-box-w'));
  if (!there()) document.querySelector('.st-exact')?.click();
  for (let n = 0; n < 40 && !there(); n += 1) await new Promise((r) => setTimeout(r, 50));
  return there();
})()`;

/** Which setup is open, as Saved setups in More ticks it; "New session" when it ticks none. Both are put away again. */
export const SETUP_OPEN = `(async () => {
  const pressed = await ${IN_MORE('.st-setup-btn')};
  if (pressed !== 1) return pressed;
  const menu = () => document.querySelector('.rw-menu');
  for (let n = 0; n < 60 && !menu(); n += 1) await new Promise((r) => setTimeout(r, 50));
  if (!menu()) return 'no setups menu';
  const open = [...menu().querySelectorAll('[role="menuitemcheckbox"][aria-checked="true"]')].map((n) => n.textContent).join(' | ');
  menu().dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
  for (let n = 0; n < 40 && menu(); n += 1) await new Promise((r) => setTimeout(r, 50));
  if (document.querySelector('.st-morebox')) document.querySelector('.st-more-btn')?.click();
  return open || 'New session';
})()`;

/** A picture stopped or started from its row's own menu. Answers 1, or what was not there. */
export const PICTURE_RUN = (row) => `(async () => {
  const b = document.querySelector(${JSON.stringify(row)})?.querySelector('.st-more');
  if (!b) return 'no menu on ' + ${JSON.stringify(row)};
  b.click();
  const item = () => document.querySelector('.rw-menu [data-key="stop-the-picture"], .rw-menu [data-key="start-the-picture"]');
  for (let n = 0; n < 60 && !item(); n += 1) await new Promise((r) => setTimeout(r, 50));
  if (!item()) return 'no Stop or Start the picture';
  item().click();
  return 1;
})()`;

/** Every button in sight in the bar at the top and the panel, by its words: what the first screen's count is made from (S59). */
export const FIRST_SCREEN = `[...document.querySelectorAll('.st-top button, .st-panel button')].filter((b) => b.offsetParent).map((b) => (b.innerText || '').trim())`;
/** Whether every one of those has words of its own. X is a platform's whole name. */
export const allWorded = (list) => list.every((w) => /\p{L}{2}/u.test(w) || w.split('\n').pop() === 'X');

/**
 * Live Broadcast with no stream asks where to go live (S59). A check that is
 * about the picture presses "Set up the picture first", as a person would, and
 * is then at the scenes; with a stream set up nothing is asked.
 */
export async function pictureFirst(js, until, ms = 15000) {
  const asked = await js(`window.rutbaOffice.live.destinations().then((l) => l.length === 0)`);
  if (asked) {
    await until(() => js(`Boolean(document.querySelector('.lv-where-later'))`), 'the question where to go live', ms);
    await js(`document.querySelector('.lv-where-later').click(), 1`);
  }
  await until(() => js(`!document.querySelector('.lv-where') && Boolean(document.querySelector('.st-canvas'))`), 'the picture and its scenes', ms);
}

/** Pressed Record, and recording. */
export const RECORDING = `document.querySelector('.st-status')?.dataset.phase === 'recording'`;
export const PRESS_RECORD = `document.querySelector('.st-record')?.click(), 1`;

/** Between the panels, from a check. `h` has js (a code string run in the window) and until. */
export const PANEL = (p) => `document.querySelector('.st-panels [data-panel="${p}"]')?.click(), 1`;
// The second switch is "main", and the panel it shows is Record's or Live's: a wait for a "main" panel ran out each time (15 s, 12 Nov).
const SHOWN = { main: '.st-panel[data-panel="record"], .st-panel[data-panel="live"]' };
export const IN_PANEL = (p) => `Boolean(document.querySelector(${JSON.stringify(SHOWN[p] || `.st-panel[data-panel="${p}"]`)}))`;
