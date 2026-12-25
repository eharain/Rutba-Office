// Mail: a draft opens to be finished, not read (owner, 2026-10-20: "a draft
// email is not editable at all it opens it in read view only").
//
// A draft is saved with To, Cc, Bcc, a subject, formatted words and an
// attachment. Opened from Drafts, it opens where a message does, in the
// reading pane, with the header of a message being read, editable (owner,
// 2026-12-22: "the draft should open same way as the other emails open just
// the difference should be editable view or read-only view"). Full view is a
// window of its own, as reading a message is, never over the main window, and
// nothing about it is remembered. Words typed, the attachment and the link to
// the saved draft go with it, and saving there leaves one draft. With the
// reading pane off the draft takes the list's place, as a message clicked does
// (S63). Opened again and sent, it leaves Drafts. A new message still pops out to a window of its own
// (owner, 2026-10-21). Run alone with RUTBA_VERIFY_ONLY=mail-drafts.

import fs from 'node:fs';
import path from 'node:path';
import { BrowserWindow } from 'electron';
import { CHANNEL_PREFIX } from '@rutba/office-shell/contract';
import { labelKeyed } from './verify-keys.js';

/**
 * How Compose is laid out where it is: the address boxes beside Subject, the
 * buttons along the top, what runs off the side, and the room under the
 * editor (owner, 2026-10-27: "fix the email response screen layout ... when
 * its popped out when its dialog and when its docked in").
 */
const LAYOUT = `(() => {
  const root = document.querySelector('.ml-compose');
  if (!root) return null;
  const box = (n) => (n ? n.getBoundingClientRect() : null);
  const control = (name) => (name === 'Subject' && root.querySelector('input.ml-draft-subject')) || [...root.querySelectorAll('.rw-field')].find((f) => f.querySelector('label')?.textContent === name)?.querySelector('input, select');
  const wide = (n) => Math.round(box(n)?.width || 0);
  const head = root.querySelector('.ml-compose-page-head, .ml-head');
  const body = root.querySelector('.ml-compose-page-body');
  const editor = root.querySelector('.ml-rich, .ml-compose-body');
  const form = root.querySelector('.ml-form');
  const buttons = [...head.querySelectorAll('button')].filter((b) => b.offsetParent);
  const h = box(head);
  return {
    width: Math.round(box(root).width),
    to: wide(control('To')), cc: wide(control('Cc')), bcc: wide(control('Bcc')), subject: wide(control('Subject')),
    headOut: buttons.filter((b) => box(b).right > h.right + 1 || box(b).left < h.left - 1 || box(b).bottom > h.bottom + 1).map((b) => b.textContent.trim()),
    overflowX: body.scrollWidth - body.clientWidth,
    overflowY: body.scrollHeight - body.clientHeight,
    gap: Math.round(box(body).bottom - box(form).bottom),
    editor: Math.round(box(editor).height),
    title: Math.round(box(head.querySelector('h2')).left - box(form).left),
  };
})()`;

/**
 * Laid out as a person would want it: To, Cc and Bcc as wide as Subject (To
 * less the Cc / Bcc switch beside it), every button in sight, nothing off the
 * side, and the editor filling the height down to the foot, with no page to
 * scroll. In full view and a window of its own the title starts where the
 * fields do.
 */
function laidOut(m, { column = false } = {}) {
  if (!m) return false;
  const along = (w) => w === 0 || Math.abs(w - m.subject) <= 2;
  return m.to >= m.subject - 120 && along(m.cc) && along(m.bcc) && m.headOut.length === 0 && m.overflowX <= 0 && m.overflowY <= 1 && m.gap <= 30 && m.editor >= 160 && (!column || Math.abs(m.title) <= 2);
}

/**
 * A draft laid out as a message being read: the subject as its heading, To, Cc
 * and Bcc one width under it, every button in sight, nothing off the side, and
 * the editor filling the height down to the foot.
 */
function laidAsMessage(m) {
  if (!m) return false;
  const along = (w) => w === 0 || Math.abs(w - m.cc) <= 2;
  return m.subject >= 160 && m.to >= 150 && along(m.bcc) && (m.cc === 0 || Math.abs(m.to - m.cc) <= 120) && m.headOut.length === 0 && m.overflowX <= 0 && m.overflowY <= 1 && m.gap <= 30 && m.editor >= 160;
}

/** A picture of the window for whoever is working on the layout, when RUTBA_VERIFY_SHOTS names a folder. */
async function shot(win, name) {
  const dir = process.env.RUTBA_VERIFY_SHOTS;
  if (!dir) return;
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(path.join(dir, `${name}.png`), (await win.webContents.capturePage()).toPNG());
}

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 */
export async function verifyMailDrafts(h) {
  const { open, check, until, wait, errorsIn } = h;
  const stamp = Date.now();
  const subject = `Draft: the quarter's numbers ${stamp}`;
  let win = null;
  try {
    win = await open('mail');
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the seeded account', 8000);
    const accountId = await js(`(async () => (await window.rutbaOffice.mail.accounts())[0]?.id || null)()`);
    // The draft, as Save draft keeps one: everything a person wrote.
    const file = await js(`window.rutbaOffice.fs.temp({ ext: 'txt', bytes: new TextEncoder().encode('Figures attached.') }).then((r) => r.path)`);
    const draft = { to: 'Amina Yusuf <amina@work.example>', cc: 'tomas@berg-partners.example', bcc: 'files@work.example', subject, text: 'The board pack goes out Friday.', html: '<p>The board pack goes out <b>Friday</b>.</p>', attachments: [{ filename: 'figures.txt', path: file, size: 17 }] };
    await js(`window.rutbaOffice.mail.saveDraft({ accountId: ${JSON.stringify(accountId)}, draft: ${JSON.stringify(draft)} })`);
    // The window reads its folders again, as it does when mail arrives.
    await win.webContents.reload();
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account again', 8000);
    const drafts = () => js(`window.rutbaOffice.mail.messages({ accountId: ${JSON.stringify(accountId)}, folder: 'Drafts', query: '', limit: 200 }).then((r) => (r.rows || r).filter((m) => (m.subject || '').includes(${JSON.stringify(String(stamp))})).map((m) => ({ id: m.id, subject: m.subject })))`);
    const openDrafts = () => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed("Drafts", { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith('Drafts')))([...document.querySelectorAll('[title="Drafts"]')]); f?.click(); return Boolean(f); })()`);
    const openRow = (words) => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(String(stamp))}) && row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(words)})); if (!r) return false; r.click(); return true; })()`);
    // A draft's subject is the heading of its header; a new message's is a field.
    const box = (name) => `(${name === 'Subject'} && document.querySelector('.ml-compose input.ml-draft-subject')) || [...document.querySelectorAll('.ml-compose .rw-field')].find((f) => f.querySelector('label')?.textContent === ${JSON.stringify(name)})?.querySelector('input')`;
    const field = (name) => `(${box(name)})?.value ?? null`;
    const put = (name, value) => `(() => { const n = ${box(name)}; if (!n) return 0; Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(n, ${JSON.stringify(value)}); n.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`;
    // Drafts, then the draft: pressed again until the folders of a window just loaded are there.
    const toDraft = (words) => until(async () => (await openDrafts()) && (await wait(400), await openRow(words)), `the draft "${words}" in Drafts`, 10000).catch(() => {});
    const press = (label, run = js) => run(`((list) => list.find((b) => ${labelKeyed(label)}(b) && !b.disabled) || list.find((b) => b.textContent.trim() === ${JSON.stringify(label)} && !b.disabled))([...document.querySelectorAll('.ml-compose .rw-btn, .ml-compose button')])?.click(), 1`);
    // The window of its own a draft or a new message goes to.
    const windowsNow = () => new Set(BrowserWindow.getAllWindows().map((w) => w.id));
    const composeWindow = async (before) => {
      const find = () => BrowserWindow.getAllWindows().find((w) => !before.has(w.id) && !w.isDestroyed() && /compose=/.test(w.webContents.getURL())) || null;
      await until(find, 'the window of its own', 8000).catch(() => {});
      return find();
    };
    const gone = (w) => until(() => w.isDestroyed() || null, 'the window to close', 6000).then(() => true, () => false);
    const kept = () => js(`window.rutbaOffice.store.get({ key: 'mail.composePlace', fallback: null })`);
    const keep = (key, value) => js(`window.rutbaOffice.store.set({ key: ${JSON.stringify(key)}, value: ${JSON.stringify(value)} })`);
    const reload = async (what) => {
      await win.webContents.reload();
      await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), what, 8000);
    };

    await toDraft('Draft:');
    const composing = await until(() => js(`Boolean(document.querySelector('.ml-compose-docked .ml-form'))`), 'Compose docked in the reading pane', 8000).then(() => true).catch(() => false);
    const shown = await js(`({ to: ${field('To')}, cc: ${field('Cc')}, bcc: ${field('Bcc')}, subject: ${field('Subject')}, files: [...document.querySelectorAll('.ml-compose .ml-attachment')].map((n) => n.textContent), noDialog: !document.querySelector('.rw-dialog .ml-form'), list: Boolean(document.querySelector('.ml-list')) })`);
    check('mail drafts: a draft opened from Drafts is in Compose, docked in the reading pane beside the list (owner, 2026-10-21), with its To, Cc, Bcc, subject and attachment',
      composing && shown.noDialog && shown.list && /amina@work\.example/.test(shown.to || '') && /tomas@/.test(shown.cc || '') && /files@/.test(shown.bcc || '') && shown.subject === subject && shown.files.some((x) => x.includes('figures.txt')),
      JSON.stringify({ composing, shown }));
    // The same header as a message being read, editable: the subject its heading, who it is for under it, the date beside.
    const header = await js(`(() => { const h = document.querySelector('.ml-compose .ml-head'); return { header: Boolean(h), subject: h?.querySelector('h2 input')?.value ?? null, avatar: Boolean(h?.querySelector('.ml-avatar')), to: h?.querySelector('.ml-meta-text input')?.value ?? null, date: h?.querySelector('.ml-date')?.textContent || '', bar: Boolean(document.querySelector('.ml-compose .ml-compose-page-head')) }; })()`);
    check('mail drafts: a draft has the header of a message being read, editable: the subject its heading, the recipients under it, the date beside (owner, 2026-12-22)',
      header.header && header.subject === subject && header.avatar && /amina@/.test(header.to || '') && Boolean(header.date) && !header.bar,
      JSON.stringify(header));
    const laidDocked = await js(LAYOUT);
    await shot(win, 'draft-docked');
    // A narrow window: the reading pane is narrow too, and nothing may go out of sight sideways.
    const [w0, h0] = win.getSize();
    win.setSize(1000, 760);
    await wait(500);
    const laidNarrow = await js(LAYOUT);
    await shot(win, 'draft-docked-narrow');
    win.setSize(w0, h0);
    await wait(300);

    // Full view is a window of its own, as reading a message is: what was typed goes with it, the main
    // window is not covered, and nothing about it is remembered.
    const typed = `Typed before Full view ${stamp}. `;
    await js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, ${JSON.stringify(typed)}); return 1; })()`);
    await wait(200);
    const placeBefore = await kept();
    let before = windowsNow();
    await js(`document.querySelector('.ml-compose-full')?.click(), 1`);
    let draftWin = await composeWindow(before);
    const djs = (code) => draftWin.webContents.executeJavaScript(code);
    let inWindow = null;
    let laidAlone = null;
    if (draftWin) {
      await until(() => djs(`(document.querySelector('.ml-compose.alone .ml-rich')?.textContent || '').includes('board pack')`), 'the draft in its window', 8000).catch(() => {});
      await wait(400);
      inWindow = await djs(`({ header: Boolean(document.querySelector('.ml-compose .ml-head h2 input')), subject: ${field('Subject')}, cc: ${field('Cc')}, body: document.querySelector('.ml-compose .ml-rich')?.textContent || '', files: document.querySelectorAll('.ml-compose .ml-attachment').length, list: Boolean(document.querySelector('.ml-list')), fullButton: Boolean(document.querySelector('.ml-compose-full')), popOut: Boolean(document.querySelector('.ml-compose-popout')), title: document.title, close: Boolean(document.querySelector('.ml-compose-close')), under: Math.round(document.querySelector('.ml-compose').getBoundingClientRect().top - document.querySelector('.rw-ribbon').getBoundingClientRect().bottom) })`);
      inWindow.windowTitle = draftWin.getTitle();
      laidAlone = await djs(LAYOUT);
      await shot(draftWin, 'draft-window');
    }
    const mainLeft = await until(() => js(`!document.querySelector('.ml-compose') && Boolean(document.querySelector('.ml-list'))`), 'the main window left uncovered', 4000).then(() => true, () => false);
    const placeAfter = await kept();
    check('mail drafts: Full view opens the draft in a window of its own with everything written, never over the main window, and remembers nothing (owner, 2026-12-22)',
      Boolean(inWindow) && inWindow.header && inWindow.subject === subject && /tomas@/.test(inWindow.cc || '') && inWindow.body.includes('Typed before Full view') && /board pack/.test(inWindow.body) && inWindow.files === 1 && !inWindow.list && !inWindow.fullButton && !inWindow.popOut && (inWindow.title.includes(String(stamp)) || inWindow.windowTitle.includes(String(stamp))) && mainLeft && placeAfter === placeBefore,
      JSON.stringify({ window: Boolean(draftWin), inWindow, mainLeft, placeBefore, placeAfter }));

    check('mail drafts: in that window the draft is under the ribbon, as a message read in its own window is, with no Close of its own beside the window\'s (B258)',
      Boolean(inWindow) && inWindow.under >= 0 && !inWindow.close, JSON.stringify({ under: inWindow?.under, close: inWindow?.close }));

    // A new subject, saved in that window: one draft, the new subject, the words typed and the attachment kept,
    // and the list of the main window says so without being asked.
    const edited = `Draft, edited: the quarter's numbers ${stamp}`;
    if (draftWin) {
      await djs(put('Subject', edited));
      await wait(200);
      await press('Save draft', djs);
    }
    const windowShut = draftWin ? await gone(draftWin) : false;
    await wait(500);
    const after = await drafts();
    const stored1 = after.length === 1 ? await js(`window.rutbaOffice.mail.message({ accountId: ${JSON.stringify(accountId)}, folder: 'Drafts', id: ${JSON.stringify(after[0].id)} })`) : null;
    const listed = await until(() => js(`[...document.querySelectorAll('.ml-row .ml-subject')].some((n) => n.textContent.includes('Draft, edited') && n.textContent.includes(${JSON.stringify(String(stamp))}))`), 'the list to say so', 6000).then(() => true, () => false);
    check('mail drafts: saved in its own window it replaces itself: one draft, with the new subject, the words typed, its Cc and attachment, listed at once in the main window',
      windowShut && after.length === 1 && /edited/.test(after[0].subject) && /Typed before Full view/.test(stored1?.text || '') && (stored1?.cc || []).length === 1 && (stored1?.attachments || []).some((a) => a.filename === 'figures.txt') && listed,
      JSON.stringify({ windowShut, after, text: (stored1?.text || '').slice(0, 60), cc: stored1?.cc, files: (stored1?.attachments || []).map((a) => a.filename), listed }));

    // The next draft opens in the reading pane again, whatever was kept for a new message or a reply.
    await keep('mail.composePlace', 'full');
    await reload('the account for the next draft');
    await toDraft('edited');
    await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-rich'))`), 'the draft again', 8000).catch(() => {});
    await wait(300);
    const next = await js(`({ docked: Boolean(document.querySelector('.ml-compose-docked')), page: Boolean(document.querySelector('.ml-compose-page')), list: Boolean(document.querySelector('.ml-list')) })`);
    // A new message still goes where it was last put (unchanged).
    await js(`document.querySelector('.ml-compose-cta button')?.click(), 1`);
    const newFull = await until(() => js(`Boolean(document.querySelector('.ml-compose-page .ml-form')) && !document.querySelector('input.ml-draft-subject')`), 'a new message in full view', 6000).then(() => true, () => false);
    const laidFull = await js(LAYOUT);
    await shot(win, 'compose-full');
    check('mail drafts: the next draft opens in the reading pane again, while a new message keeps the place last chosen for it',
      next.docked && !next.page && next.list && newFull, JSON.stringify({ next, newFull }));
    await press('Discard');
    await keep('mail.composePlace', 'docked');

    // The reading pane off: the draft takes the list's place, Close gives the list back, and Full view is a window still.
    const view = await js(`window.rutbaOffice.store.get({ key: 'mail.view', fallback: null })`);
    await keep('mail.view', { ...(view || {}), layout: 'off' });
    await reload('the account with the reading pane off');
    await toDraft('edited');
    await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-rich'))`), 'the draft in the place of the list', 8000).catch(() => {});
    await wait(300);
    const seen = `(() => { const list = document.querySelector('.ml-list'); return { docked: Boolean(document.querySelector('.ml-compose-docked')), page: Boolean(document.querySelector('.ml-compose-page')), listShown: Boolean(list && list.offsetParent), folders: Boolean(document.querySelector('.ml-compose-cta')), wide: Math.round(document.querySelector('.ml-compose')?.getBoundingClientRect().width || 0) }; })()`;
    const off = await js(seen);
    await shot(win, 'draft-pane-off');
    await js(`document.querySelector('.ml-compose-close')?.click(), 1`);
    const backToList = await until(() => js(`!document.querySelector('.ml-compose') && Boolean(document.querySelector('.ml-list')?.offsetParent)`), 'the list back', 6000).then(() => true, () => false);
    await until(() => openRow('edited'), 'the draft once more', 8000).catch(() => {});
    await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-rich'))`), 'the draft once more in place', 8000).catch(() => {});
    before = windowsNow();
    await js(`document.querySelector('.ml-compose-full')?.click(), 1`);
    draftWin = await composeWindow(before);
    const offWindow = Boolean(draftWin);
    const listAfter = await until(() => js(`!document.querySelector('.ml-compose') && Boolean(document.querySelector('.ml-list')?.offsetParent)`), 'the list after Full view', 6000).then(() => true, () => false);
    if (draftWin) {
      await until(() => djs(`Boolean(document.querySelector('.ml-compose .ml-rich'))`), 'the draft in its window again', 8000).catch(() => {});
      await wait(300);
      await djs(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, 'Kept by the close question. '); return 1; })()`);
      await wait(300);
    }
    // The window holds unsaved words, and Save in the question its close asks keeps them in the same draft.
    // (The question is the computer's own box, which no check may open: what its Save sends is sent here.)
    const held = draftWin ? await djs(`Boolean(document.querySelector('.ml-compose.alone'))`) : false;
    if (draftWin) draftWin.webContents.send(`${CHANNEL_PREFIX}/event/app:command`, { command: 'file.saveAndClose', args: null });
    const savedShut = draftWin ? await gone(draftWin) : false;
    await wait(500);
    const afterClose = await drafts();
    const keptWords = afterClose.length === 1 ? await js(`window.rutbaOffice.mail.message({ accountId: ${JSON.stringify(accountId)}, folder: 'Drafts', id: ${JSON.stringify(afterClose[0].id)} }).then((m) => m?.text || '')`) : '';
    check('mail drafts: Save in the question a draft window asks on closing keeps the words in the same draft, never a second one',
      held && savedShut && /Kept by the close question/.test(keptWords), JSON.stringify({ held, savedShut, afterClose, words: keptWords.slice(0, 60) }));
    check('mail drafts: with the reading pane off a draft takes the place of the list, as a message does, Close gives the list back, and Full view is a window of its own',
      off.docked && !off.page && !off.listShown && off.folders && backToList && offWindow && listAfter,
      JSON.stringify({ off, backToList, offWindow, listAfter }));
    // A message clicked is read there too (S63): the list gives way once it is here, Close and "u" give the list back
    // with its row selected, "j" reads the next one in the same place, and a double-click is still a window of its own.
    const read = ['first', 'second'].map((w) => `Read in place: ${w} ${stamp}`);
    for (const [n, s] of read.entries()) {
      await js(`window.rutbaOffice.mail.deliverTest(${JSON.stringify({
        accountId, folder: 'Inbox',
        raw: ['From: Amina Yusuf <amina@work.example>', 'To: You <you@example.com>', `Subject: ${s}`, `Date: ${new Date(stamp + 86_400_000 - n * 60_000).toUTCString()}`,
          `Message-ID: <read-in-place-${n}-${stamp}@example.org>`, 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '', `Words of message ${n}.`, ''].join('\r\n'),
      })})`);
    }
    await reload('the account with two more messages');
    const inInbox = (s) => `[...document.querySelectorAll('.ml-list .ml-row')].find((r) => r.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(s)}))`;
    const openInbox = () => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed('Inbox', { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith('Inbox')))([...document.querySelectorAll('[title="Inbox"], [title="INBOX"]')]); f?.click(); return Boolean(f); })()`);
    await until(async () => (await js(`Boolean(${inInbox(read[0])} && ${inInbox(read[1])})`)) || (await openInbox(), await wait(400), false), 'the two messages in the Inbox', 10000).catch(() => {});
    const place = () => js(`(() => { const list = document.querySelector('.ml-list'); const r = document.querySelector('.ml-reader'); const row = document.querySelector('.ml-list .ml-row.selected'); return { list: Boolean(list && list.offsetParent), reader: Boolean(r && r.offsetParent), reads: r?.textContent.match(/Read in place: \\w+/)?.[0] || '', row: row?.querySelector('.ml-subject')?.textContent.match(/Read in place: \\w+/)?.[0] || '', focus: document.activeElement?.className || '' }; })()`);
    const inPlace = (word) => until(async () => { const p = await place(); return p.reader && !p.list && p.reads.endsWith(word); }, `the ${word} message in the place of the list`, 6000).then(() => true, () => false);
    const listBack = () => until(async () => { const p = await place(); return p.list && !p.reader; }, 'the list again', 6000).then(() => true, () => false);
    const key = (keyCode) => { for (const type of ['keyDown', 'char', 'keyUp']) win.webContents.sendInputEvent({ type, keyCode }); };
    await js(`${inInbox(read[0])}?.click(), 1`);
    const clickedOpens = await inPlace('first');
    const whileRead = await place();
    await shot(win, 'message-pane-off');
    await js(`document.querySelector('.ml-reader-close')?.click(), 1`);
    const closeGives = await listBack();
    await wait(200);
    const afterRead = await place();
    check('mail: with the reading pane off a message clicked is read in the place of the list, and Close gives the list back with its row selected and the keys on it',
      clickedOpens && closeGives && afterRead.row.endsWith('first') && /ml-row/.test(afterRead.focus), JSON.stringify({ clickedOpens, whileRead, closeGives, afterRead }));
    // The same row again, which is selected already; then on to the next, and back.
    await js(`${inInbox(read[0])}?.click(), 1`);
    const again = await inPlace('first');
    await wait(600);
    key('j');
    const nextReads = await inPlace('second');
    key('u');
    const byKey = await listBack();
    const afterKeys = await place();
    key('k');
    await wait(900);
    const movedOnly = await place();
    check('mail: read in the place of the list, the row opens again, "j" reads the next message there and "u" goes back to the list, where the keys only select',
      again && nextReads && byKey && afterKeys.row.endsWith('second') && movedOnly.list && !movedOnly.reader && movedOnly.row.endsWith('first'), JSON.stringify({ again, nextReads, byKey, afterKeys, movedOnly }));
    // A real double-click, the first press of which hides the list.
    before = windowsNow();
    const spot = await js(`(() => { const r = ${inInbox(read[1])}; if (!r) return null; r.scrollIntoView({ block: 'center' }); const b = r.querySelector('.ml-subject').getBoundingClientRect(); return { x: Math.round(b.left + 20), y: Math.round(b.top + b.height / 2) }; })()`);
    const pressAt = (clickCount) => { for (const type of ['mouseDown', 'mouseUp']) win.webContents.sendInputEvent({ type, ...spot, button: 'left', clickCount }); };
    if (spot) { pressAt(1); await wait(250); pressAt(2); }
    const ownWindow = () => BrowserWindow.getAllWindows().find((w) => !before.has(w.id) && !w.isDestroyed()) || null;
    await until(ownWindow, 'the message in a window of its own', 8000).catch(() => {});
    const readWin = ownWindow();
    const listThere = await listBack();
    await wait(900);
    const settled = await place();
    check('mail: with the reading pane off a double-click still opens the message in a window of its own, and the list is there after it',
      Boolean(readWin) && listThere && settled.list && !settled.reader, JSON.stringify({ spot, ownWindow: Boolean(readWin), listThere, settled }));
    if (readWin) readWin.destroy();
    const taken = (await js(`window.rutbaOffice.mail.messages({ accountId: ${JSON.stringify(accountId)}, folder: 'Inbox', query: '', limit: 200 })`));
    const ids = (taken.rows || taken).filter((r) => read.includes(r.subject)).map((r) => r.id);
    if (ids.length) await js(`window.rutbaOffice.mail.delete({ accountId: ${JSON.stringify(accountId)}, folder: 'Inbox', ids: ${JSON.stringify(ids)} })`);
    await keep('mail.view', { ...(view || {}), layout: 'right' });
    await reload('the account with the pane back');

    // Opened again and sent: it leaves Drafts.
    await toDraft('edited');
    await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-form'))`), 'Compose again', 8000).catch(() => {});
    await press('Send');
    const sentAway = await until(async () => (await drafts()).length === 0, 'the draft gone', 8000).then(() => true).catch(() => false);
    check('mail drafts: a draft sent leaves Drafts', sentAway, JSON.stringify(await drafts()));

    // Pop out (owner, 2026-10-21: "should also expand to a separate window as the read email
    // window does"): the new message as written goes to a Mail window of its own, the composer
    // here closes, and Discard there closes that window.
    before = windowsNow();
    await js(`document.querySelector('.ml-compose-cta button')?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-form'))`), 'a new message', 6000).catch(() => {});
    await js(put('Subject', `Popped out ${stamp}`));
    await wait(200);
    await js(`document.querySelector('.ml-compose-popout')?.click(), 1`);
    const popped = await composeWindow(before);
    const pjs = (code) => popped.webContents.executeJavaScript(code);
    let there = null;
    if (popped) {
      await until(() => pjs(`Boolean(document.querySelector('.ml-compose-page.alone .ml-form'))`), 'Compose in its window', 8000).catch(() => {});
      await wait(300);
      there = await pjs(`({ subject: ${field('Subject')}, popOut: Boolean(document.querySelector('.ml-compose-popout')) })`);
    }
    const leftHere = await until(() => js(`!document.querySelector('.ml-compose')`), 'the composer here to close', 4000).then(() => true, () => false);
    if (popped) await press('Discard', pjs);
    const closed = popped ? await gone(popped) : false;
    check('mail drafts: Pop out puts a new message as written in a Mail window of its own, closes it here, and Discard there closes that window',
      Boolean(popped) && there?.subject === `Popped out ${stamp}` && there?.popOut === false && leftHere && closed,
      JSON.stringify({ popped: Boolean(popped), there, leftHere, closed }));

    check('mail drafts: laid out docked, narrow and in a window of its own, a draft keeps its header and every button in sight and its editor fills the height, as a new message in full view does (owner, 2026-10-27)',
      laidAsMessage(laidDocked) && laidAsMessage(laidAlone) && laidAsMessage(laidNarrow ? { ...laidNarrow, overflowY: 0, gap: 0 } : null) && laidOut(laidFull, { column: true }),
      JSON.stringify({ docked: laidDocked, narrow: laidNarrow, window: laidAlone, full: laidFull }));

    // Clicking from one draft to another: each shows its own words, and neither takes the other's.
    const flip = (who, mail) => ({ to: `${who} <${mail}>`, subject: `Flip ${who} ${stamp}`, text: `Words written for ${who}.`, html: `<p>Words written for ${who}.</p>` });
    for (const d of [flip('Alex', 'alex@flip.example'), flip('Abadi', 'abadi@flip.example')]) await js(`window.rutbaOffice.mail.saveDraft({ accountId: ${JSON.stringify(accountId)}, draft: ${JSON.stringify(d)} })`);
    await win.webContents.reload();
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account for the two drafts', 8000);
    const form = () => js(`({ to: ${field('To')}, subject: ${field('Subject')}, body: document.querySelector('.ml-compose .ml-rich')?.textContent ?? null })`);
    const showing = async (who) => {
      let seen = null;
      await until(async () => { const f = await form(); if (f.subject === `Flip ${who} ${stamp}` && f.body) seen = f; return Boolean(seen); }, `the form for ${who}`, 8000).catch(() => {});
      return seen;
    };
    const stored = (who) => js(`window.rutbaOffice.mail.messages({ accountId: ${JSON.stringify(accountId)}, folder: 'Drafts', query: '', limit: 200 }).then(async (r) => { const m = (r.rows || r).find((x) => x.subject === ${JSON.stringify(`Flip ${who} ${stamp}`)}); return m ? window.rutbaOffice.mail.message({ accountId: ${JSON.stringify(accountId)}, folder: 'Drafts', id: m.id }) : null; }).then((m) => m?.text ?? null)`);
    await until(async () => (await openDrafts()) && (await wait(400), await openRow('Flip Alex')), 'the first of the two drafts', 10000).catch(() => {});
    const alexForm = await showing('Alex');
    await openRow('Flip Abadi');
    const abadiForm = await showing('Abadi');
    check('mail drafts: clicking another draft shows that draft\'s own words under its own recipient, not the last one\'s',
      /alex@flip/.test(alexForm?.to || '') && /written for Alex/.test(alexForm?.body || '') && /abadi@flip/.test(abadiForm?.to || '') && /written for Abadi/.test(abadiForm?.body || '') && !/Alex/.test(abadiForm?.body || ''),
      JSON.stringify({ alexForm, abadiForm }));
    await js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, 'Added for Abadi. '); return 1; })()`);
    await openRow('Flip Alex');
    const backToAlex = await showing('Alex');
    await until(async () => /Added for Abadi/.test((await stored('Abadi')) || ''), 'the change kept in Drafts', 8000).catch(() => {});
    const flipKept = await stored('Abadi');
    const alexStored = await stored('Alex');
    check('mail drafts: a draft changed and clicked away from is kept in Drafts, and the other draft does not take its words',
      /Added for Abadi/.test(flipKept || '') && /written for Abadi/.test(flipKept || '') && !/Abadi/.test(backToAlex?.body || '') && /written for Alex/.test(alexStored || '') && !/Abadi/.test(alexStored || ''),
      JSON.stringify({ flipKept, backToAlex, alexStored }));

    // Sent and the other folders are for reading: the form gives way to the message clicked.
    const sentOne = (n) => ({ accountId, draft: { to: 'amina@work.example', subject: `Flip sent ${n} ${stamp}`, text: `Words already sent, ${n}.` }, holdSeconds: 0 });
    for (const n of ['one', 'two']) await js(`window.rutbaOffice.mail.queue(${JSON.stringify(sentOne(n))})`);
    await until(() => js(`window.rutbaOffice.mail.messages({ accountId: ${JSON.stringify(accountId)}, folder: 'Sent', limit: 200 }).then((r) => r.rows.filter((m) => (m.subject || '').startsWith('Flip sent') && m.subject.includes(${JSON.stringify(String(stamp))})).length === 2)`), 'the two sent messages', 15000).catch(() => {});
    await win.webContents.reload();
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account for the sent messages', 8000);
    const openSent = () => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed("Sent", { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith('Sent')))([...document.querySelectorAll('[title="Sent"]')]); f?.click(); return Boolean(f); })()`);
    const reading = (words) => until(() => js(`(() => { const r = document.querySelector('.ml-reader'); return !document.querySelector('.ml-compose') && Boolean(r) && r.textContent.includes(${JSON.stringify(words)}); })()`), `the message reading "${words}"`, 8000).then(() => true).catch(() => false);
    const typeInForm = (words) => js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, ${JSON.stringify(words)}); return 1; })()`);
    const formGone = () => until(() => js(`!document.querySelector('.ml-compose')`), 'the form to go', 8000).then(() => true).catch(() => false);

    await until(async () => (await openDrafts()) && (await wait(400), await openRow('Flip Alex')), 'the draft before Sent', 10000).catch(() => {});
    await showing('Alex');
    await typeInForm('Added before Sent. ');
    await openSent();
    const draftWent = await formGone();
    const keptGoingToSent = await until(async () => { const t = await stored('Alex'); return /Added before Sent/.test(t || '') ? t : null; }, 'the change kept on the way to Sent', 8000).catch(() => null);
    check('mail drafts: going to Sent takes the open draft away and keeps what was changed in it',
      draftWent && Boolean(keptGoingToSent), JSON.stringify({ draftWent, keptGoingToSent }));
    await until(() => openRow('Flip sent one'), 'the first sent message', 8000).catch(() => {});
    const readsSent = await reading('Flip sent one');
    await shot(win, 'mail-sent-reads');
    check('mail drafts: a message clicked in Sent opens to read, with no form to write in', readsSent, `reader: ${await js(`document.querySelector('.ml-reader')?.textContent.slice(0, 120) ?? null`)}`);

    // A form left open over Sent, by Reply: the next message clicked still opens to read, and the reply is kept.
    await js(`document.querySelector('.ml-reader [title="Reply"], .ml-reader [data-tip="Reply"], [aria-label="Reply"]')?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-rich'))`), 'the reply form', 6000).catch(() => {});
    await wait(300);
    await typeInForm('A reply left half written. ');
    await openRow('Flip sent two');
    const readsNext = await reading('Flip sent two');
    const replyKept = await until(() => js(`window.rutbaOffice.mail.messages({ accountId: ${JSON.stringify(accountId)}, folder: 'Drafts', query: '', limit: 200 }).then((r) => (r.rows || r).filter((m) => (m.subject || '').includes('Flip sent one')).length === 1)`), 'the reply in Drafts', 8000).then(() => true).catch(() => false);
    check('mail drafts: with a reply open, the next message clicked opens to read and the reply is kept in Drafts', readsNext && replyKept, JSON.stringify({ readsNext, replyKept }));

    // The place can be emptied, and the next message opened fills it again.
    const emptyPlace = () => until(() => js(`!document.querySelector('.ml-compose') && !document.querySelector('.ml-reader')`), 'the place to be empty', 8000).then(() => true).catch(() => false);
    await js(`document.querySelector('.ml-reader-close')?.click(), 1`);
    const readerShut = await emptyPlace();
    check('mail drafts: the read view has a Close that leaves the place empty', readerShut, `buttons: ${await js(`document.querySelectorAll('.ml-reader-close').length`)}`);
    await until(() => openRow('Flip sent one'), 'the sent message again', 8000).catch(() => {});
    const readsAgain = await reading('Flip sent one');
    await js(`document.querySelector('.ml-reader-close')?.click(), 1`);
    await emptyPlace();
    await until(async () => (await openDrafts()) && (await wait(400), await openRow('Flip Alex')), 'the draft to close', 10000).catch(() => {});
    await showing('Alex');
    await typeInForm('Added before Close. ');
    await js(`document.querySelector('.ml-compose-close')?.click(), 1`);
    const formShut = await emptyPlace();
    const keptOnClose = await until(async () => { const t = await stored('Alex'); return /Added before Close/.test(t || '') ? t : null; }, 'the change kept on Close', 8000).catch(() => null);
    await until(() => openRow('Flip Alex'), 'the same draft again', 8000).catch(() => {});
    const opensAgain = await until(async () => { const f = await form(); return /Added before Close/.test(f?.body || '') ? f : null; }, 'the draft in a new form', 8000).catch(() => null);
    await shot(win, 'mail-form-close');
    check('mail drafts: Close on the form keeps what was changed and empties the place, and the same draft opens again in a form of its own',
      formShut && Boolean(keptOnClose) && Boolean(opensAgain) && readsAgain, JSON.stringify({ formShut, keptOnClose: Boolean(keptOnClose), opensAgain, readsAgain }));

    // A draft comes from the server like any message, and Compose is the main window's own page.
    const hostile = { to: 'x@work.example', subject: `Hostile draft ${stamp}`, text: 'words kept', html: '<p>words <b>kept</b></p><img src="x" onerror="window.__draftRan=1"><img src="rutba://file/abc"><a href="javascript:window.__draftRan=2">a link</a><iframe srcdoc="<b>x</b>"></iframe><form action="https://evil.example"><input name="p"></form><script>window.__draftRan=3</script>', attachments: [] };
    await js(`window.rutbaOffice.mail.saveDraft({ accountId: ${JSON.stringify(accountId)}, draft: ${JSON.stringify(hostile)} })`);
    await win.webContents.reload();
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account for the hostile draft', 8000);
    await until(async () => (await openDrafts()) && (await wait(400), await openRow('Hostile draft')), 'the hostile draft', 10000).catch(() => {});
    await until(() => js(`Boolean(document.querySelector('.ml-rich'))`), 'the hostile draft in Compose', 8000).catch(() => {});
    await wait(300);
    const written = await js(`document.querySelector('.ml-rich')?.innerHTML || ''`);
    const ran = await js(`window.__draftRan ?? null`);
    check('mail drafts: a draft is made safe before it goes into Compose, and its words stay', /kept/.test(written) && !/onerror|javascript:|<iframe|<form|<script|rutba:/i.test(written) && ran === null, JSON.stringify({ ran, written: written.slice(0, 200) }));

    const complaints = await errorsIn(win);
    check('mail drafts: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail drafts: the check ran to the end', false, err?.message || String(err));
  }
}
