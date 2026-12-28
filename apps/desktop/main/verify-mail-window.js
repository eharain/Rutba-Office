// Mail: a double-click on a message in the list opens it in a window of its
// own (owner, 2026-10-19: "the double click on mail in mail list should open
// a new window instead in the right pane"). A draft's window is the same one,
// editable (owner, 2026-12-22): the same ribbon, frame and place for it, no
// second Close inside, and the first window is there when it is closed (B258,
// owner, 2026-12-25). Closing the first window leaves a draft's window and the
// words typed in it alone. Neither lies on the first window: each opens a step
// down and across from it, and moved or closed leaves the place Mail remembers
// as it was.
//
// A message arrives and is double-clicked in the list, with a real mouse. A
// second Mail window opens on that message alone: its subject in the title,
// the message read, and no folders or list beside it. The arrow keys there
// stay on the message rather than moving to another. The first window still
// has its list. Deleted from its own window, the message goes to Deleted and
// the window closes. Deleted from the list, that row goes and the rest of the
// list stays as it was. Deleted from the middle of three, the one after it is
// selected and shown in the reading pane, as Outlook does, rather than the
// pane emptied and the list started again from the top. And the first message
// an account sends makes its Sent, which shows in the folders at once, not
// after the window is opened again. Import mail looks where the check points
// it, never at the computer's own mail, and names the files it found and the
// one being read without the folders they are in. A message read takes one from
// the unread count of its account and of its folder alike (B282). Run alone with
// RUTBA_VERIFY_ONLY=mail-window.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { BrowserWindow } from 'electron';
import { labelKeyed } from './verify-keys.js';
import { raise } from './verify-steady.js';
import { CHANNEL_PREFIX } from '@rutba/office-shell/contract';

/**
 * A Mail window of its own as a person sees it: the window's title, the parts
 * of the frame in sight (each looked for at its own middle, so one laid under
 * something else is not), where the message or the draft lies, and how many
 * Close buttons stand inside the frame.
 */
const FRAME = `(() => {
  const inSight = (n) => {
    const b = n?.getBoundingClientRect();
    if (!b || !b.width || !b.height) return false;
    const at = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2);
    return Boolean(at && n.contains(at));
  };
  const shown = document.querySelector('.ml-compose') || document.querySelector('.ml-reader');
  const b = shown?.getBoundingClientRect();
  return {
    title: document.title,
    tabs: [...document.querySelectorAll('.rw-tabs .rw-tab')].filter(inSight).map((n) => n.textContent.trim()),
    ribbon: [...document.querySelectorAll('.rw-ribbon .rw-btn')].filter(inSight).map((n) => n.textContent.trim()).filter(Boolean),
    status: inSight(document.querySelector('.rw-status')),
    area: b ? [b.left, b.top, b.width, b.height].map(Math.round) : null,
    laidOver: shown ? getComputedStyle(shown).position === 'fixed' : null,
    inBody: Boolean(shown?.closest('.rw-body')),
    closes: document.querySelectorAll('.ml-compose-close, .ml-reader-close').length,
  };
})()`;

/** A picture of a window for whoever is working on it, when RUTBA_VERIFY_SHOTS names a folder. */
async function shot(win, name) {
  const dir = process.env.RUTBA_VERIFY_SHOTS;
  if (!dir) return;
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(path.join(dir, `${name}.png`), (await win.webContents.capturePage()).toPNG());
}

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 */
export async function verifyMailWindow(h) {
  const { open, check, until, wait, errorsIn } = h;
  const stamp = Date.now();
  const subject = `Window: the board pack ${stamp}`;
  const raw = [
    'From: Amina Yusuf <amina@work.example>', 'To: You <you@example.com>', `Subject: ${subject}`, `Date: ${new Date(stamp).toUTCString()}`,
    `Message-ID: <window-${stamp}@example.org>`, 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '',
    'The board pack goes out on Friday. Anything you want changed should reach me by Thursday lunchtime.', '',
  ].join('\r\n');
  let win = null;
  let alone = null;
  try {
    win = await open('mail');
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the seeded account in the sidebar', 8000);
    const accountId = await js(`(async () => (await window.rutbaOffice.mail.accounts())[0]?.id || null)()`);
    const mail = (method, args) => js(`window.rutbaOffice.mail.${method}(${JSON.stringify(args)})`);
    await mail('deliverTest', { accountId, folder: 'Inbox', raw });
    const folders = await mail('folders', { accountId });
    const inbox = folders.find((f) => /^inbox$/i.test(f.name || f.path))?.path || 'Inbox';
    const openInbox = () => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed(inbox, { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith(${JSON.stringify(inbox)})))([...document.querySelectorAll('[title="${inbox}"]')]); f?.click(); return 1; })()`);
    await openInbox();
    const rowAt = () => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(subject)})); if (!r) return null; r.scrollIntoView({ block: 'center' }); const b = r.getBoundingClientRect(); return { x: Math.round(b.left + b.width / 2), y: Math.round(b.top + b.height / 2) }; })()`);
    // The harness's until answers true, not the value: the row is read again after it.
    // The list is read again until the new message is in it.
    await until(async () => (await rowAt()) || (await openInbox(), await wait(400), null), 'the message in the list', 12000).catch(() => null);
    const at = await rowAt();

    // A real double-click: two presses, the second counted as the second click.
    const before = BrowserWindow.getAllWindows();
    if (at) {
      const wc = win.webContents;
      wc.sendInputEvent({ type: 'mouseMove', x: at.x, y: at.y });
      for (const clickCount of [1, 2]) {
        wc.sendInputEvent({ type: 'mouseDown', x: at.x, y: at.y, button: 'left', clickCount });
        wc.sendInputEvent({ type: 'mouseUp', x: at.x, y: at.y, button: 'left', clickCount });
      }
    }
    const opened = () => BrowserWindow.getAllWindows().find((w) => !before.includes(w) && !w.isDestroyed()) || null;
    await until(opened, 'a window of its own', 10000).catch(() => null);
    alone = opened();
    const ajs = (code) => alone.webContents.executeJavaScript(code);
    if (alone) {
      await new Promise((resolve) => (alone.webContents.isLoading() ? alone.webContents.once('did-finish-load', resolve) : resolve()));
      await until(() => ajs(`(document.querySelector('.ml-head h2')?.textContent || '').includes(${JSON.stringify(subject)})`), 'the message in its window', 10000).catch(() => {});
      await wait(500);
    }
    const shown = alone
      ? await ajs(`({ heading: document.querySelector('.ml-head h2')?.textContent || '', list: Boolean(document.querySelector('.ml-list')), folders: Boolean(document.querySelector('.ml-compose-cta')), title: document.title, url: location.search })`)
      : null;
    const first = await js(`({ list: document.querySelectorAll('.ml-list .ml-row').length, pane: document.querySelector('.ml-head h2')?.textContent || '' })`);
    check('mail: a double-click on a message in the list opens it in a window of its own, with its subject in the title, the message read and no folders or list beside it, while the first window keeps its list',
      Boolean(at) && Boolean(shown) && shown.heading.includes(subject) && !shown.list && !shown.folders && (shown.title.includes(subject) || alone.getTitle().includes(subject)) && first.list > 0,
      `${at ? 'clicked' : 'no row'}; ${JSON.stringify(shown)}; window title ${alone?.getTitle?.() || ''}; first window ${JSON.stringify(first)}`);

    // The arrow keys in that window scroll the message; they do not open another.
    if (alone) {
      alone.webContents.focus();
      for (const keyCode of ['Down', 'Down', 'Up', 'Down']) {
        alone.webContents.sendInputEvent({ type: 'keyDown', keyCode });
        alone.webContents.sendInputEvent({ type: 'keyUp', keyCode });
      }
      await wait(800);
    }
    const still = alone ? await ajs(`document.querySelector('.ml-head h2')?.textContent || ''`) : '';
    check('mail: in a message\'s own window the arrow keys stay on that message', still.includes(subject), still);

    // A draft double-clicked (owner, 2026-12-22): a window of its own to finish it in, not one to read it in,
    // and the first window keeps its list with no form over it. Changed there and closed unsaved, nothing is
    // lost: the draft stays as it was saved.
    const draftSubject = `Window: a draft to finish ${stamp}`;
    await mail('saveDraft', { accountId, draft: { to: 'amina@work.example', subject: draftSubject, text: 'Half written.', html: '<p>Half written.</p>' } });
    await win.webContents.reload();
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account for the draft', 8000);
    const draftRow = () => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(draftSubject)})); if (!r) return null; r.scrollIntoView({ block: 'center' }); const b = r.getBoundingClientRect(); return { x: Math.round(b.left + b.width / 2), y: Math.round(b.top + b.height / 2) }; })()`);
    const openDrafts = () => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed('Drafts', { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith('Drafts')))([...document.querySelectorAll('[title="Drafts"]')]); f?.click(); return 1; })()`);
    await until(async () => (await draftRow()) || (await openDrafts(), await wait(400), null), 'the draft in the list', 12000).catch(() => null);
    const draftAt = await draftRow();
    const beforeDraft = BrowserWindow.getAllWindows();
    if (draftAt) {
      const wc = win.webContents;
      wc.sendInputEvent({ type: 'mouseMove', x: draftAt.x, y: draftAt.y });
      for (const clickCount of [1, 2]) {
        wc.sendInputEvent({ type: 'mouseDown', x: draftAt.x, y: draftAt.y, button: 'left', clickCount });
        wc.sendInputEvent({ type: 'mouseUp', x: draftAt.x, y: draftAt.y, button: 'left', clickCount });
      }
    }
    const draftOpened = () => BrowserWindow.getAllWindows().find((w) => !beforeDraft.includes(w) && !w.isDestroyed()) || null;
    await until(draftOpened, 'a window for the draft', 10000).catch(() => null);
    const draftWin = draftOpened();
    let inDraftWin = null;
    if (draftWin) {
      const djs = (code) => draftWin.webContents.executeJavaScript(code);
      await new Promise((resolve) => (draftWin.webContents.isLoading() ? draftWin.webContents.once('did-finish-load', resolve) : resolve()));
      await until(() => djs(`(document.querySelector('.ml-compose.alone .ml-rich')?.textContent || '').includes('Half written')`), 'the draft in its window', 10000).catch(() => {});
      await wait(400);
      inDraftWin = await djs(`({ subject: document.querySelector('.ml-compose .ml-head h2 input')?.value || '', body: document.querySelector('.ml-compose .ml-rich')?.textContent || '', reader: Boolean(document.querySelector('.ml-reader')), list: Boolean(document.querySelector('.ml-list')) })`);
    }
    // The click before the double-click opened it in the pane: it has to be gone from there.
    await wait(1000);
    const firstAfter = await js(`({ form: Boolean(document.querySelector('.ml-compose')), list: document.querySelectorAll('.ml-list .ml-row').length })`);
    const windows = BrowserWindow.getAllWindows().filter((w) => !beforeDraft.includes(w) && !w.isDestroyed()).length;
    check('mail: a double-click on a draft opens it in one window of its own, editable, with no form left over the first window (owner, 2026-12-22)',
      Boolean(draftAt) && inDraftWin?.subject === draftSubject && /Half written/.test(inDraftWin?.body || '') && !inDraftWin.reader && !inDraftWin.list && windows === 1 && !firstAfter.form && firstAfter.list > 0,
      `${draftAt ? 'clicked' : 'no row'}; ${JSON.stringify(inDraftWin)}; new windows ${windows}; first window ${JSON.stringify(firstAfter)}`);

    // The two windows side by side (B258: "open in new independent window as read mail opens"): the draft's has
    // the frame a read message's has, with the draft in the same place in it and nothing over the ribbon.
    let frames = null;
    if (alone && draftWin) {
      frames = { message: await ajs(FRAME), draft: await draftWin.webContents.executeJavaScript(FRAME) };
      await shot(alone, 'window-message');
      await shot(draftWin, 'window-draft');
      await shot(win, 'window-first');
    }
    const sameArea = Boolean(frames?.message.area && frames.draft.area) && frames.message.area.every((n, i) => Math.abs(n - frames.draft.area[i]) <= 2);
    check('mail: a draft\'s own window has the frame a read message\'s has: the same ribbon and status bar in sight, the draft where the message is and not over them, its subject in the title and no second Close inside (B258)',
      sameArea && frames.message.tabs.length > 3 && frames.message.ribbon.length > 5 && JSON.stringify(frames.draft.tabs) === JSON.stringify(frames.message.tabs) && JSON.stringify(frames.draft.ribbon) === JSON.stringify(frames.message.ribbon)
        && frames.message.status && frames.draft.status && frames.draft.inBody && !frames.draft.laidOver && frames.draft.closes === 0 && frames.message.closes === 0 && (frames.draft.title.includes(draftSubject) || draftWin.getTitle().includes(draftSubject)),
      JSON.stringify(frames));

    // Neither lies on the first window, which it was then taken for: each a step down and across from the last.
    // Moved, made smaller and (below) closed, the draft's window leaves the place Mail opens at as it was.
    const remembered = () => js(`(async () => JSON.stringify(await window.rutbaOffice.store.get({ key: 'window.mail' })))()`);
    await wait(600);
    const keptBefore = await remembered();
    const spots = alone && draftWin ? [win, alone, draftWin].map((w) => w.getBounds()) : [];
    const stepsOn = (a, b) => b.x - a.x >= 16 && b.x - a.x <= 100 && b.y - a.y >= 16 && b.y - a.y <= 100;
    check('mail: a message\'s own window opens a step down and across from the Mail window it came from, and a draft\'s a step on from that, neither maximised (B258)',
      spots.length === 3 && stepsOn(spots[0], spots[1]) && stepsOn(spots[1], spots[2]) && !alone.isMaximized() && !draftWin.isMaximized(), JSON.stringify(spots));
    if (draftWin) {
      draftWin.setBounds({ x: spots[2].x + 60, y: spots[2].y + 40, width: spots[2].width - 120, height: spots[2].height - 80 });
      await wait(900);
    }
    const keptMoved = await remembered();

    // The arrows there move through no list either: nothing else is opened in the draft's place, or marked read.
    if (draftWin) {
      await draftWin.webContents.executeJavaScript(`document.activeElement?.blur(), 1`);
      draftWin.webContents.focus();
      for (const keyCode of ['Down', 'Down', 'Up', 'J']) for (const type of ['keyDown', 'keyUp']) draftWin.webContents.sendInputEvent({ type, keyCode });
      await wait(800);
    }
    const stillDraft = draftWin ? await draftWin.webContents.executeJavaScript(`({ subject: document.querySelector('.ml-compose .ml-head h2 input')?.value || '', forms: document.querySelectorAll('.ml-compose').length })`) : null;
    check('mail: in a draft\'s own window the arrow keys stay on that draft', stillDraft?.subject === draftSubject && stillDraft.forms === 1, JSON.stringify(stillDraft));

    // Closed by the window's own X: that window only, and the first one is as it was.
    if (draftWin && !draftWin.isDestroyed()) draftWin.close();
    const draftShut = draftWin ? await until(() => draftWin.isDestroyed(), 'the draft\'s window to close', 6000).then(() => true, () => false) : false;
    await wait(500);
    const firstLeft = win.isDestroyed() ? null : await js(`({ list: document.querySelectorAll('.ml-list .ml-row').length, form: Boolean(document.querySelector('.ml-compose')) })`);
    check('mail: a draft\'s own window closed leaves the first Mail window open with its list', draftShut && Boolean(firstLeft) && firstLeft.list > 0 && !firstLeft.form, JSON.stringify({ draftShut, firstLeft }));
    if (draftWin && !draftWin.isDestroyed()) draftWin.destroy();
    const keptClosed = await remembered();
    const firstSpot = win.getBounds();
    check('mail: a draft\'s own window moved, made smaller and closed leaves the place Mail remembers, and the first window, as they were (B258)',
      draftShut && keptMoved === keptBefore && keptClosed === keptBefore && JSON.stringify(firstSpot) === JSON.stringify(spots[0]), JSON.stringify({ keptBefore, keptMoved, keptClosed, firstSpot }));

    // And the other way about: the Mail window the draft was opened from is closed, and the draft's window
    // stays with the words typed in it, which its Save then keeps in the same draft.
    const second = await open('mail');
    const sjs = (code) => second.webContents.executeJavaScript(code);
    const typed = 'Typed, and then Mail was closed. ';
    const inSecond = `[...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(draftSubject)}))`;
    await until(() => sjs(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account in the second window', 8000).catch(() => {});
    await until(async () => (await sjs(`Boolean(${inSecond})`)) || (await sjs(`(() => { const f = ((list) => list.find((n) => ${labelKeyed('Drafts', { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith('Drafts')))([...document.querySelectorAll('[title="Drafts"]')]); f?.click(); return 1; })()`), await wait(400), null), 'the draft in the second window', 12000).catch(() => null);
    const beforeKept = BrowserWindow.getAllWindows();
    await sjs(`(() => { const r = ${inSecond}; for (const type of ['click', 'click', 'dblclick']) r?.dispatchEvent(new MouseEvent(type, { bubbles: true, detail: type === 'dblclick' ? 2 : 1 })); return 1; })()`);
    const keptOpened = () => BrowserWindow.getAllWindows().find((w) => !beforeKept.includes(w) && !w.isDestroyed()) || null;
    await until(keptOpened, 'the draft\'s window again', 10000).catch(() => null);
    const keptWin = keptOpened();
    const kjs = (code) => keptWin.webContents.executeJavaScript(code);
    let afterMain = null;
    let keptText = '';
    if (keptWin) {
      await until(() => kjs(`(document.querySelector('.ml-compose .ml-rich')?.textContent || '').includes('Half written')`), 'the draft in its window again', 10000).catch(() => {});
      await kjs(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, ${JSON.stringify(typed)}); return 1; })()`);
      await wait(400);
      second.close();
      const secondShut = await until(() => second.isDestroyed(), 'the second window to close', 6000).then(() => true, () => false);
      await wait(1000);
      afterMain = { secondShut, open: !keptWin.isDestroyed(), words: keptWin.isDestroyed() ? '' : await kjs(`document.querySelector('.ml-compose .ml-rich')?.textContent || ''`) };
      // What Save in the question its close asks sends (the question is the computer's own box, which no check may open).
      if (!keptWin.isDestroyed()) keptWin.webContents.send(`${CHANNEL_PREFIX}/event/app:command`, { command: 'file.saveAndClose', args: null });
      afterMain.saved = await until(() => keptWin.isDestroyed(), 'the draft kept and its window closed', 8000).then(() => true, () => false);
      const rows = await mail('messages', { accountId, folder: 'Drafts', query: '', limit: 500 });
      const same = (rows.rows || rows || []).filter((r) => (r.subject || '').includes(draftSubject));
      afterMain.drafts = same.length;
      keptText = same.length === 1 ? (await mail('message', { accountId, folder: 'Drafts', id: same[0].id }))?.text || '' : '';
      if (!keptWin.isDestroyed()) keptWin.destroy();
    }
    if (!second.isDestroyed()) second.destroy();
    check('mail: the Mail window a draft was opened from closed, the draft\'s own window stays with what was typed, and Save there keeps it in the same draft (B258)',
      Boolean(afterMain?.secondShut && afterMain.open && afterMain.words.includes(typed.trim()) && afterMain.saved) && afterMain.drafts === 1 && keptText.includes(typed.trim()) && /Half written/.test(keptText),
      JSON.stringify({ ...afterMain, kept: keptText.slice(0, 80) }));
    await openInbox();

    // The ribbon is in reach in that window now: Message there writes a new one, with the draft kept first.
    const more = 'Typed before Message was pressed. ';
    const inFirst = `[...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(draftSubject)}))`;
    await until(async () => (await js(`Boolean(${inFirst})`)) || (await openDrafts(), await wait(400), null), 'the draft in the first window', 12000).catch(() => null);
    const beforeNew = BrowserWindow.getAllWindows();
    await js(`(() => { const r = ${inFirst}; for (const type of ['click', 'click', 'dblclick']) r?.dispatchEvent(new MouseEvent(type, { bubbles: true, detail: type === 'dblclick' ? 2 : 1 })); return 1; })()`);
    const newOpened = () => BrowserWindow.getAllWindows().find((w) => !beforeNew.includes(w) && !w.isDestroyed()) || null;
    await until(newOpened, 'the draft\'s window for Message', 10000).catch(() => null);
    const newWin = newOpened();
    let pressed = null;
    if (newWin) {
      const njs = (code) => newWin.webContents.executeJavaScript(code);
      await until(() => njs(`(document.querySelector('.ml-compose .ml-rich')?.textContent || '').includes('Half written')`), 'the draft in its window for Message', 10000).catch(() => {});
      await njs(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, ${JSON.stringify(more)}); return 1; })()`);
      await wait(400);
      const at = await njs(`(() => { const n = ((list) => list.find((b) => ${labelKeyed('Message')}(b)) || list.find((b) => b.textContent.trim() === 'Message'))([...document.querySelectorAll('.rw-ribbon .rw-btn')]); const b = n.getBoundingClientRect(); return { x: Math.round(b.left + b.width / 2), y: Math.round(b.top + b.height / 2), label: n.textContent.trim() }; })()`);
      for (const type of ['mouseDown', 'mouseUp']) newWin.webContents.sendInputEvent({ type, x: at.x, y: at.y, button: 'left', clickCount: 1 });
      const fresh = await until(() => njs(`Boolean(document.querySelector('.ml-compose')) && !document.querySelector('.ml-compose-draft')`), 'a new message in that window', 8000).then(() => true, () => false);
      await wait(500);
      const rows = await mail('messages', { accountId, folder: 'Drafts', query: '', limit: 500 });
      const same = (rows.rows || rows || []).filter((r) => (r.subject || '').includes(draftSubject));
      const words = same.length === 1 ? (await mail('message', { accountId, folder: 'Drafts', id: same[0].id }))?.text || '' : '';
      pressed = { label: at.label, fresh, open: !newWin.isDestroyed(), drafts: same.length, words: words.slice(0, 120) };
      if (!newWin.isDestroyed()) newWin.destroy();
    }
    check('mail: Message on the ribbon of a draft\'s own window opens a new message there, with what was typed in the draft kept in it first (B258)',
      Boolean(pressed?.fresh && pressed.open) && pressed.drafts === 1 && pressed.words.includes(more.trim()) && /Half written/.test(pressed.words), JSON.stringify(pressed));
    await openInbox();

    // Deleted from its own window: the message goes to Deleted, and the window closes.
    if (alone) {
      await ajs(`(() => { const b = [...document.querySelectorAll('.rw-btn, button')].find((n) => (n.dataset.tip || n.title || n.getAttribute('aria-label') || '').trim().startsWith('Delete') && !n.disabled && n.offsetParent !== null); if (!b) return 'no button'; b.click(); return 'clicked'; })()`);
    }
    const closed = alone ? await until(() => alone.isDestroyed(), 'the window to close', 8000).then(() => true).catch(() => false) : false;
    const left = await mail('messages', { accountId, folder: inbox, query: '', limit: 500 });
    const inInbox = (left.rows || left || []).some((r) => (r.subject || '').includes(subject));
    check('mail: deleted from its own window, the message leaves the inbox and the window closes', closed && !inInbox, `closed ${closed}; still in the inbox ${inInbox}`);

    // Deleted from the list (owner, 2026-10-23: "the email list entirely reloads when and email is
    // deleted rather than just single item removal"): that row goes, and the list stays as it was,
    // never emptied, no spinner over it, the other rows the same rows where they were.
    const keep = `Window: the minutes ${stamp}`;
    const drop = `Window: the agenda ${stamp}`;
    for (const [s, n] of [[keep, 'keep'], [drop, 'drop']]) {
      await mail('deliverTest', { accountId, folder: 'Inbox', raw: raw.replace(subject, s).replace(`<window-${stamp}@`, `<window-${n}-${stamp}@`) });
    }
    await openInbox();
    const rowOf = (s) => `[...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(s)}))`;
    await until(async () => (await js(`Boolean(${rowOf(keep)} && ${rowOf(drop)})`)) || (await openInbox(), await wait(400), false), 'both messages in the list', 12000).catch(() => {});
    const removed = await js(`(async () => {
      const kept = ${rowOf(keep)};
      const target = ${rowOf(drop)};
      if (!kept || !target) return { ready: false };
      kept.dataset.keptRow = '1';
      const top = kept.getBoundingClientRect().top;
      let emptied = false;
      let spun = false;
      const watch = new MutationObserver(() => {
        if (!document.querySelector('.ml-list')) emptied = true;
        // The list's spinner stands where the list was, a button's in the button.
        if ([...document.querySelectorAll('.rw-spinner')].some((n) => !n.closest('button'))) spun = true;
      });
      watch.observe(document.body, { childList: true, subtree: true });
      target.click();
      await new Promise((r) => setTimeout(r, 400));
      const del = [...document.querySelectorAll('.rw-btn, button')].find((n) => (n.dataset.tip || n.title || n.getAttribute('aria-label') || '').trim().startsWith('Delete') && !n.disabled && n.offsetParent !== null);
      if (!del) { watch.disconnect(); return { ready: true, button: false }; }
      del.click();
      for (let i = 0; i < 40 && ${rowOf(drop)}; i++) await new Promise((r) => setTimeout(r, 100));
      await new Promise((r) => setTimeout(r, 1500));
      watch.disconnect();
      const after = ${rowOf(keep)};
      return { ready: true, button: true, gone: !${rowOf(drop)}, sameRow: Boolean(after && after.dataset.keptRow === '1'), emptied, spun, moved: after ? Math.round(after.getBoundingClientRect().top - top) : null };
    })()`);
    check('mail: a message deleted from the list leaves it alone, the list never emptied nor a spinner shown over it, the other messages the same rows', removed.ready && removed.button && removed.gone && removed.sameRow && !removed.emptied && !removed.spun, JSON.stringify(removed));

    // Deleted from the middle of three (owner, 2026-10-24: "it should be
    // selecting the next rather than first"): the third is selected and read.
    // Dated a day ahead, so they are the top three together: other checks date theirs minutes
    // ahead of their own start (Links does), which on a slow run fell between these.
    const three = ['first', 'second', 'third'].map((n, i) => ({ n, s: `Window: the ${n} of three ${stamp}`, at: stamp + 86400000 + (3 - i) * 60000 }));
    for (const { n, s, at } of three) {
      await mail('deliverTest', { accountId, folder: 'Inbox', raw: raw.replace(subject, s).replace(`<window-${stamp}@`, `<window-three-${n}-${stamp}@`).replace(new Date(stamp).toUTCString(), new Date(at).toUTCString()) });
    }
    await openInbox();
    await until(async () => (await js(`Boolean(${three.map(({ s }) => rowOf(s)).join(' && ')})`)) || (await openInbox(), await wait(400), false), 'the three messages in the list', 12000).catch(() => {});
    const order = await js(`[...document.querySelectorAll('.ml-row .ml-subject')].map((n) => n.textContent).filter((s) => s.includes('of three')).map((s) => s.split(' ')[2])`);
    const next = await js(`(async () => {
      const middle = ${rowOf(three[1].s)};
      if (!middle) return { ready: false };
      middle.click();
      for (let i = 0; i < 40 && !(document.querySelector('.ml-reader h2')?.textContent || '').includes(${JSON.stringify(three[1].s)}); i++) await new Promise((r) => setTimeout(r, 100));
      const del = [...document.querySelectorAll('.rw-btn, button')].find((n) => (n.dataset.tip || n.title || n.getAttribute('aria-label') || '').trim().startsWith('Delete') && !n.disabled && n.offsetParent !== null);
      if (!del) return { ready: true, button: false };
      del.click();
      for (let i = 0; i < 40 && ${rowOf(three[1].s)}; i++) await new Promise((r) => setTimeout(r, 100));
      for (let i = 0; i < 40 && !(document.querySelector('.ml-reader h2')?.textContent || '').includes(${JSON.stringify(three[2].s)}); i++) await new Promise((r) => setTimeout(r, 100));
      return {
        ready: true,
        button: true,
        gone: !${rowOf(three[1].s)},
        selected: [...document.querySelectorAll('.ml-row.selected .ml-subject')].map((n) => n.textContent),
        shown: document.querySelector('.ml-reader h2')?.textContent || '',
      };
    })()`);
    check('mail: deleting the middle of three selects the third and shows it in the reading pane, not an empty pane',
      next.ready && next.button && next.gone && JSON.stringify(order) === '["first","second","third"]' && next.selected.length === 1 && next.selected[0].includes(three[2].s) && next.shown.includes(three[2].s),
      JSON.stringify({ order, ...next }));
    // The keys go on from there: Down moves to the message below the third, not the first.
    // The one above is whatever row the list draws above the third; on a busy
    // machine another check's message can be dated between the three, so it
    // is read from the list rather than assumed to be the first of three.
    const above = await js(`(() => { const rows = [...document.querySelectorAll('.ml-row')]; const i = rows.findIndex((r) => r.classList.contains('selected')); return i > 0 ? rows[i - 1].querySelector('.ml-subject')?.textContent || '' : ''; })()`);
    raise(win);
    win.webContents.sendInputEvent({ type: 'keyDown', keyCode: 'Up' });
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode: 'Up' });
    const up = Boolean(above) && await until(() => js(`(document.querySelector('.ml-row.selected .ml-subject')?.textContent || '') === ${JSON.stringify(above)}`), 'Up to the row above', 5000).then(() => true).catch(() => false);
    check('mail: after the delete, Up goes on from the message selected, to the one above it', up, up ? above : await js(`document.querySelector('.ml-row.selected .ml-subject')?.textContent || 'nothing selected'`));

    // A message read: the account, the status bar and the folder all count one fewer (B282).
    const countedSubject = `Window: counted once ${stamp}`;
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: raw.replace(subject, countedSubject).replace(`<window-${stamp}@`, `<window-counted-${stamp}@`) });
    const accountTip = await js(`(async () => { const a = (await window.rutbaOffice.mail.accounts())[0]; return a?.address || a?.name || ''; })()`);
    const unreadShown = () => js(`(() => {
      const of = (n) => Number(n?.querySelector('.count')?.textContent || 0);
      const account = [...document.querySelectorAll('.ml-accounts .rw-item')].find((n) => n.title.includes(${JSON.stringify(accountTip)}));
      const folder = document.querySelector('.ml-drop[data-folder="' + ${JSON.stringify(inbox)} + '"] .rw-item');
      // With nothing unread the status bar has no count to show: that is none, where there is a status bar.
      const status = document.querySelector('.rw-status') && ([...document.querySelectorAll('.rw-status *')].filter((n) => !n.children.length).map((n) => n.textContent).find((s) => /unread/.test(s)) || '0');
      return { account: account ? of(account) : null, folder: folder ? of(folder) : null, status: status ? Number(/\\d+/.exec(status)?.[0] ?? -1) : null };
    })()`);
    const countedRow = `[...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(countedSubject)}))`;
    await until(async () => (await js(`Boolean(${countedRow})`)) || (await openInbox(), await wait(400), null), 'the message to be counted', 12000).catch(() => null);
    await wait(1200);
    const countsBefore = await unreadShown();
    const isUnread = await js(`Boolean(${countedRow}?.classList.contains('unread'))`);
    await js(`(${countedRow}?.click(), 1)`);
    const isRead = await until(() => js(`(() => { const r = ${countedRow}; return Boolean(r && !r.classList.contains('unread')); })()`), 'the message read', 8000).then(() => true).catch(() => false);
    const fewer = (now) => now.account === countsBefore.account - 1 && now.folder === countsBefore.folder - 1 && now.status === countsBefore.status - 1;
    await until(async () => fewer(await unreadShown()), 'one fewer everywhere', 5000).catch(() => {});
    const countsAfter = await unreadShown();
    check('mail: a message read takes one from the unread count of its account, of the status bar and of its folder alike (B282)',
      isUnread && isRead && countsBefore.folder > 0 && fewer(countsAfter), JSON.stringify({ isUnread, isRead, countsBefore, countsAfter }));

    // The first send makes Sent (A6.13): an account with no Sent yet, a
    // message sent from it, and Sent among its folders without a reload.
    const fresh = `sent.window.${stamp}@checks.example`;
    let freshId = null;
    try {
      await js(`window.rutbaOffice.mail.addAccounts({ text: ${JSON.stringify(`Email,Password,Name,IMAP server,IMAP port,SMTP server,SMTP port\r\n${fresh},pw,Sent Check,mail.checks.example,993,mail.checks.example,587\r\n`)} })`);
      freshId = (await js(`window.rutbaOffice.mail.accounts()`)).find((a) => a.email === fresh)?.id || null;
      // A message arrives, so the window lists the account and its Inbox.
      await mail('deliverTest', { accountId: freshId, folder: 'Inbox', raw: raw.replace(subject, `Window: hello ${stamp}`).replace(`<window-${stamp}@`, `<window-sent-${stamp}@`) });
      await until(() => js(`Boolean(document.querySelector('.ml-accounts [title=${JSON.stringify(fresh)}]'))`), 'the new account in the sidebar', 8000);
      await js(`document.querySelector('.ml-accounts [title=${JSON.stringify(fresh)}]').click(), 1`);
      await until(() => js(`Boolean(document.querySelector('[title="Inbox"]'))`), 'its Inbox', 6000);
      const sentBefore = await js(`Boolean(document.querySelector('[title="Sent"]'))`);
      const sentHad = (await mail('folders', { accountId: freshId })).some((f) => f.role === 'sent');
      await mail('queue', { accountId: freshId, draft: { to: 'amina@work.example', subject: `Window: the first sent ${stamp}`, text: 'Thank you.' }, holdSeconds: 0 });
      const sentNow = await until(() => js(`Boolean(document.querySelector('[title="Sent"]'))`), 'Sent among the folders', 8000).then(() => true).catch(() => false);
      check('mail: the first message an account sends makes Sent, which shows among its folders without a reload',
        !sentBefore && !sentHad && sentNow, JSON.stringify({ sentBefore, sentHad, sentNow }));
    } finally {
      if (freshId) await js(`window.rutbaOffice.mail.removeAccount({ id: ${JSON.stringify(freshId)}, keepMail: false })`).catch(() => {});
    }

    // Import mail (A6.12): the scan pointed at a folder the check made, with
    // two Outlook data files named after an address, as Outlook names them.
    const was = process.env.RUTBA_MAIL_IMPORT_HOME;
    const own = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-import-home-'));
    try {
      const outlook = path.join(own, 'AppData', 'Local', 'Microsoft', 'Outlook');
      fs.mkdirSync(outlook, { recursive: true });
      for (const n of ['sam@example.com.pst', 'sam@example.com - old.pst']) fs.writeFileSync(path.join(outlook, n), Buffer.alloc(256, 7));
      process.env.RUTBA_MAIL_IMPORT_HOME = own;
      // Every line the window shows from here on, so a box shown for a moment is read too.
      await js(`(() => { window.__importSeen = new Set(); const note = () => { for (const n of document.querySelectorAll('.rw-dialog, [role="dialog"], .rw-toast')) window.__importSeen.add(n.textContent); }; window.__importWatch = new MutationObserver(note); window.__importWatch.observe(document.body, { childList: true, subtree: true, characterData: true }); return 1; })()`);
      await js(`(() => { ((list) => list.find((t) => ${labelKeyed("Send / Receive")}(t)) || list.find((t) => t.textContent.trim() === 'Send / Receive'))([...document.querySelectorAll('.rw-tab')])?.click(); return 1; })()`);
      await until(() => js(`Boolean(((list) => list.find((b) => ${labelKeyed("Import mail")}(b)) || list.find((b) => b.textContent.trim() === 'Import mail'))([...document.querySelectorAll('.rw-btn')]))`), 'the Import mail button', 4000);
      await js(`((list) => list.find((b) => ${labelKeyed("Import mail")}(b)) || list.find((b) => b.textContent.trim() === 'Import mail'))([...document.querySelectorAll('.rw-btn')]).click(), 1`);
      await until(() => js(`[...document.querySelectorAll('.ml-found-item')].some((n) => n.textContent.includes('sam@example.com - old.pst'))`), 'the files found', 8000).catch(() => {});
      const found = await js(`[...document.querySelectorAll('.ml-found-item')].map((n) => n.textContent)`);
      // Each file's row, indented under its account, ends where the list does: no sideways scroll, no size cut off.
      const fits = await js(`(() => {
        const rows = [...document.querySelectorAll('.ml-found-item')];
        const list = rows[0]?.closest('.ml-found') || rows[0]?.parentElement;
        const right = list ? list.getBoundingClientRect().right : 0;
        const over = rows.filter((r) => r.getBoundingClientRect().right > right + 0.5).map((r) => r.textContent.slice(0, 40));
        let wide = null;
        for (let n = rows[0]; n && n !== document.body; n = n.parentElement) if (n.scrollWidth > n.clientWidth + 1 && getComputedStyle(n).overflowX !== 'visible') { wide = n.className; break; }
        return { rows: rows.length, indented: rows.filter((r) => r.classList.contains('indent')).length, over, wide };
      })()`);
      check('mail: Import mail\'s data-file rows under an Outlook account sit inside the list, with no sideways scroll',
        fits.indented >= 2 && fits.over.length === 0 && !fits.wide, JSON.stringify(fits));
      // The second file chosen: the Importing box names it while it is looked inside.
      await js(`(() => { [...document.querySelectorAll('.ml-found-item')].find((n) => n.textContent.includes('sam@example.com - old.pst'))?.click(); return 1; })()`);
      await wait(2500);
      const seen = await js(`(() => { window.__importWatch?.disconnect(); return [...(window.__importSeen || [])]; })()`);
      const named = (s) => s.includes('sam@example.com - old.pst');
      const leaks = [...found, ...seen].filter((s) => s.includes(own) || s.includes(outlook) || s.includes(os.homedir()));
      check('mail: Import mail looks only where it is pointed and names the files it found, and the one being read, without the folders they are in',
        found.some(named) && found.some((s) => s.includes('sam@example.com.pst')) && seen.some((s) => s.includes('Importing') && named(s)) && leaks.length === 0,
        JSON.stringify({ found: found.length, importing: seen.some((s) => s.includes('Importing') && named(s)), leaks: leaks.map((s) => s.slice(0, 120)) }));
      await js(`(() => { document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); return 1; })()`);
      await wait(300);
    } finally {
      if (was === undefined) delete process.env.RUTBA_MAIL_IMPORT_HOME;
      else process.env.RUTBA_MAIL_IMPORT_HOME = was;
      try { fs.rmSync(own, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 }); } catch { /* left in the temp folder */ }
    }

    // The two made-up data files above are refused, and rightly: that may or may not have shown yet.
    const complaints = [...(await errorsIn(win))].filter((c) => !/not an Outlook data file/.test(c));
    check('mail window: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail window: the check ran to the end', false, err?.message || String(err));
  } finally {
    if (alone && !alone.isDestroyed()) alone.destroy();
  }
}
