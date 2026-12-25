// The Recorder window another window opens, found by the checks that press for
// one. Kept apart from verify-studio-seed.js, which the feature pictures' list
// (screen-features.js) reads in plain Node: this one needs Electron (B248).

import { BrowserWindow } from 'electron';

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
