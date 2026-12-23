// The computer's own clipboard and global shortcuts, checked on their own
// (the gate's machine lane, where nothing else runs). Everywhere else a
// check run uses stand-ins for both (machine-fakes.js), so check processes
// can run side by side; here the system adapters are proved: words, words
// with a table, and a picture written and read back through the system
// clipboard, the suite's clipboard service reaching it from a window, and a
// global shortcut held and let go. What was on the person's clipboard is put
// back at the end. Run alone with RUTBA_VERIFY_ONLY=machine. In the
// machine lane the system adapters must be the ones in use; a whole run in
// one process (no lane) has the stand-ins like every check run, and puts
// them aside for these checks only, putting them back after.

import { clipboard as electronClipboard, globalShortcut, nativeImage } from 'electron';
import { clipboard as adapter, readHTML, readImage, writeParts, writeImage, useClipboard, uncollectedClipboard } from '@rutba/office-shell/electron/clipboard';
import { shortcuts, useShortcuts, systemShortcuts } from '@rutba/office-shell/electron/shortcuts';

export async function verifyMachine(h) {
  const lane = process.env.RUTBA_VERIFY_LANE || 'all';
  const was = { clipboard: adapter(), shortcuts: shortcuts() };
  const stood = was.clipboard.kind !== 'system' || was.shortcuts.kind !== 'system';
  if (lane !== 'all' || !stood) return machineChecks(h);
  useClipboard(uncollectedClipboard);
  useShortcuts(systemShortcuts);
  try {
    return await machineChecks(h);
  } finally {
    useClipboard(was.clipboard);
    useShortcuts(was.shortcuts);
  }
}

async function machineChecks({ open, check, until }) {
  const c = adapter();
  if (c.kind !== 'system' || shortcuts().kind !== 'system') {
    check('machine: the system adapters are in use in the machine lane', false, `clipboard ${c.kind}, shortcuts ${shortcuts().kind}`);
    return;
  }
  // The computer's clipboard can be out of reach for every program at once
  // (a locked screen, another desktop): said once, plainly, rather than as
  // four checks reading back nothing.
  // Electron's clipboard here answers with a promise, so each call is
  // awaited: compared unawaited, the probe failed on every run.
  let reachable = false;
  for (let i = 0; i < 10 && !reachable; i++) {
    await c.writeText(`machine probe ${i}`);
    reachable = (await electronClipboard.readText()) === `machine probe ${i}`;
    if (!reachable) await new Promise((r) => setTimeout(r, 300));
  }
  if (!reachable) {
    check("machine: the computer's clipboard can be reached (it cannot while the screen is locked or another desktop is showing)", false, 'every write and read for three seconds failed');
    return;
  }
  const kept = await electronClipboard.read().catch(() => []);
  try {
    // Words, through the adapter, are on the system clipboard, and back.
    await c.writeText('machine words');
    const sys = await electronClipboard.readText();
    check('machine: words written through the clipboard adapter are on the computer\'s clipboard, and read back', sys === 'machine words' && (await c.readText()) === 'machine words', JSON.stringify(sys));

    // Words and a table together, as a copy from Worksheets puts them.
    await writeParts({ text: 'a\tb', html: '<table><tr><td>a</td><td>b</td></tr></table>' });
    const html = await readHTML();
    check('machine: words and a table go on the computer\'s clipboard together and come back as they went', /<td>a<\/td>/.test(html) && (await electronClipboard.readText()) === 'a\tb', html.slice(0, 80));

    // A picture.
    const png = nativeImage.createFromBitmap(Buffer.alloc(2 * 2 * 4, 200), { width: 2, height: 2 });
    await writeImage(png);
    const back = await readImage();
    check('machine: a picture goes on the computer\'s clipboard and comes back at its size', !back.isEmpty() && back.getSize().width === 2 && back.getSize().height === 2, JSON.stringify(back.getSize()));

    // The suite's own clipboard service, from a window, reaching the system clipboard.
    const win = await open('word');
    await until(() => win.webContents.executeJavaScript('Boolean(window.rutbaOffice?.clipboard)'), 'the window', 10000).catch(() => {});
    await win.webContents.executeJavaScript(`window.rutbaOffice.clipboard.writeText({ text: 'from a window' })`);
    const fromWindow = await electronClipboard.readText();
    await c.writeText('from the computer');
    const intoWindow = await win.webContents.executeJavaScript('window.rutbaOffice.clipboard.readText()');
    check('machine: the clipboard service a window uses writes to and reads from the computer\'s clipboard',
      fromWindow === 'from a window' && intoWindow === 'from the computer', JSON.stringify({ fromWindow, intoWindow }));
    win.close();

    // A global shortcut held through the adapter is held by the computer, and let go.
    const key = 'CommandOrControl+Alt+Shift+F12';
    const held = shortcuts().register(key, () => {});
    const registered = globalShortcut.isRegistered(key);
    shortcuts().unregister(key);
    check('machine: a global shortcut held through the adapter is held by the computer, and let go',
      held && registered && !globalShortcut.isRegistered(key), JSON.stringify({ held, registered }));
  } catch (err) {
    check('machine: the system adapter checks ran', false, err?.message || String(err));
  } finally {
    // What the person had on the clipboard, put back: kept out of the history,
    // or, where their items cannot be marked, put back as they were.
    try { if (kept.length) await c.write(kept).catch(() => electronClipboard.write(kept)); else await c.clear(); } catch { /* the clipboard is busy: nothing more to do */ }
  }
}
