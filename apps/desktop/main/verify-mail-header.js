// A message's header in a narrow reading pane (owner, 2026-12-23: "check the
// text and email and buttons overlapping each other when the view is made
// smaller in email read pane").
//
// A message with a long name, address, subject and attachment name is read at
// the window's smallest size, with the window and the message zoomed, right to
// left, and in a window of its own. Nothing in the header may lie over anything
// else or run out of the pane, and no button's words may wrap: the date and
// buttons take a second row, and the address is cut with dots, whole on hover.
// With room to spare they stay on one row.
//
// The Read Aloud bar over the message, in the same narrow pane, with all it
// can say at once: each sentence stays a line, on a row of its own if need be,
// nothing lies over anything else, and Stop reading stays in sight (B283).
//
// An attachment whose encoding is damaged says so beside its name (B292).
// Run alone with RUTBA_VERIFY_ONLY=mail-header.

import fs from 'node:fs';
import path from 'node:path';
import { BrowserWindow } from 'electron';
import { labelKeyed } from './verify-keys.js';

/** A picture of the window for whoever is working on the layout, when RUTBA_VERIFY_SHOTS names a folder. */
async function shot(win, name) {
  const dir = process.env.RUTBA_VERIFY_SHOTS;
  if (!dir) return;
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(path.join(dir, `${name}.png`), (await win.webContents.capturePage()).toPNG());
}

/** Run in the page: how the header of the message being read is laid out. */
const MEASURE = `(() => {
  const head = document.querySelector('.ml-reader .ml-head');
  if (!head) return null;
  const all = (selector) => [...head.querySelectorAll(selector)];
  const box = (el) => ({ name: (el.getAttribute('class') || el.tagName).split(' ').slice(-1)[0], r: el.getBoundingClientRect() });
  const apart = [...all('.ml-avatar'), ...all('.ml-from > *'), ...all('.ml-to'), ...all('.ml-meta-actions > :not(.ml-meta-buttons)'), ...all('.ml-meta-buttons > *')].map(box).filter((b) => b.r.width > 0);
  const overlaps = [];
  for (let i = 0; i < apart.length; i++) {
    for (let j = i + 1; j < apart.length; j++) {
      const a = apart[i].r;
      const b = apart[j].r;
      if (Math.min(a.right, b.right) - Math.max(a.left, b.left) > 1 && Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > 1) overlaps.push(apart[i].name + ' over ' + apart[j].name);
    }
  }
  const h = head.getBoundingClientRect();
  const outside = [...apart, ...all('h2 > span, .ml-attachment, .ml-strip > *').map(box)].filter((b) => b.r.right > h.right + 1 || b.r.left < h.left - 1).map((b) => b.name);
  const wrapped = all('button').filter((b) => b.offsetHeight > 36).map((b) => box(b).name);
  const text = head.querySelector('.ml-meta-text').getBoundingClientRect();
  const actions = head.querySelector('.ml-meta-actions').getBoundingClientRect();
  const address = head.querySelector('.ml-from > .ml-addr');
  return {
    width: Math.round(head.clientWidth),
    overlaps,
    outside,
    wrapped,
    sideways: head.scrollWidth - head.clientWidth,
    secondRow: actions.top >= text.bottom - 1,
    buttonRows: new Set(all('.ml-meta-buttons > *').map((b) => Math.round(b.getBoundingClientRect().top))).size,
    cut: address ? address.scrollWidth > address.clientWidth : null,
    dots: address ? getComputedStyle(address).textOverflow : null,
    whole: address ? address.title : null,
  };
})()`;

/**
 * Run in the page: the Read Aloud bar with both of the sentences it can say while an added voice is
 * made slowly. That takes a voice pack, so here the two are put where the bar puts its own.
 */
const MEASURE_BAR = `(() => {
  const bar = document.querySelector('.ml-reader .read-aloud-bar') || document.querySelector('.read-aloud-bar');
  if (!bar) return null;
  const home = bar.querySelector('.read-aloud-where').parentElement;
  const after = [...home.querySelectorAll(':scope > .read-aloud-field, :scope > .read-aloud-lang')].pop();
  const added = ['Preparing the next sentence.', 'This voice is slow on this computer.'].map((words) => {
    const n = document.createElement('span');
    n.className = 'read-aloud-said';
    n.textContent = words;
    return n;
  });
  after.after(...added);
  const line = (n) => { const r = document.createRange(); r.selectNodeContents(n); return new Set([...r.getClientRects()].map((b) => Math.round(b.top))).size; };
  const box = (n) => ({ name: n.className || n.tagName, r: n.getBoundingClientRect() });
  const offer = document.querySelector('.ml-read-aloud-offer button');
  const parts = [...bar.querySelectorAll('button, .read-aloud-where, .read-aloud-field, .read-aloud-lang, .read-aloud-said'), ...(offer ? [offer] : [])].map(box).filter((b) => b.r.width > 0);
  const overlaps = [];
  for (let i = 0; i < parts.length; i++) {
    for (let j = i + 1; j < parts.length; j++) {
      const a = parts[i].r;
      const b = parts[j].r;
      if (Math.min(a.right, b.right) - Math.max(a.left, b.left) > 1 && Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > 1) overlaps.push(parts[i].name + ' over ' + parts[j].name);
    }
  }
  const b = bar.getBoundingClientRect();
  const out = {
    width: Math.round(b.width),
    height: Math.round(b.height),
    lines: added.map(line),
    whereLines: line(bar.querySelector('.read-aloud-where')),
    overlaps,
    outside: parts.filter((p) => p.r.right > b.right + 1 || p.r.left < b.left - 1).map((p) => p.name),
    offer: Boolean(offer),
  };
  for (const n of added) n.dataset.checkAdded = '1';
  return out;
})()`;
const CLEAR_BAR = `(document.querySelectorAll('[data-check-added]').forEach((n) => n.remove()), 1)`;
const barTidy = (m) => Boolean(m) && m.lines.every((n) => n === 1) && m.whereLines === 1 && m.overlaps.length === 0 && m.outside.length === 0;

// Apart, inside the pane, and the address cut only once the date and buttons have already left its row.
const tidy = (m) => Boolean(m) && m.overlaps.length === 0 && m.outside.length === 0 && m.wrapped.length === 0 && m.sideways <= 1 && (m.secondRow || m.cut !== true);
const told = (m) => JSON.stringify(m);

export async function verifyMailHeader(h) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const stamp = Date.now();
  const ADDRESS = 'accounts.receivable.notifications.department.for.the.northern.region@a-very-long-subdomain-name-that-goes-on-and-on.example';
  const LONG = `Header: Quarterly_reconciliation_statement_for_the_northern_region_final_version ${stamp}`;
  const SHORT = `Header: lunch ${stamp}`;
  const long = [
    `From: "Alexandra Featherstonehaugh of the Northern Region Accounts Department" <${ADDRESS}>`,
    'To: You <you@example.com>, The Whole Northern Region Accounts Team <team@example.com>', 'Cc: Regional Management Committee <committee@example.com>',
    `Subject: ${LONG}`, `Date: ${new Date(stamp).toUTCString()}`, `Message-ID: <header-${stamp}-1@example.org>`, 'MIME-Version: 1.0',
    'Content-Type: multipart/mixed; boundary="h"', '',
    '--h', 'Content-Type: text/html; charset=utf-8', '', '<p>The statement is attached.</p><img src="https://images.example.com/open.gif" width="1" height="1">',
    // Not a PDF: the other checks share this inbox, and a PDF here would be read for an invoice whenever it is selected.
    '--h', 'Content-Type: text/plain', 'Content-Disposition: attachment; filename="Quarterly_reconciliation_statement_for_the_northern_region_accounts_department_final_version_2.txt"', '', 'Figures.',
    '--h--', '',
  ].join('\r\n');
  const short = [
    'From: Pat <pat@example.com>', 'To: You <you@example.com>', `Subject: ${SHORT}`, `Date: ${new Date(stamp - 60000).toUTCString()}`,
    `Message-ID: <header-${stamp}-2@example.org>`, 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '', 'One o\'clock?', '',
  ].join('\r\n');

  // Two finished blocks of base64 joined: read whole, and said to be damaged (B292).
  const DAMAGED = `Header: joined file ${stamp}`;
  const joined = [
    'From: Pat <pat@example.com>', 'To: You <you@example.com>', `Subject: ${DAMAGED}`, `Date: ${new Date(stamp - 120000).toUTCString()}`,
    `Message-ID: <header-${stamp}-3@example.org>`, 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="h"', '',
    '--h', 'Content-Type: text/plain', '', 'The file is attached.',
    '--h', 'Content-Type: text/plain', 'Content-Transfer-Encoding: base64', `Content-Disposition: attachment; filename="joined-${stamp}.txt"`, '',
    Buffer.alloc(100, 'a').toString('base64') + Buffer.alloc(200, 'b').toString('base64'),
    '--h--', '',
  ].join('\r\n');

  let win = null;
  let other = null;
  let size = null;
  try {
    win = await open('mail');
    size = win.getContentSize();
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the seeded account in the sidebar', 8000);
    const accountId = await js(`(async () => (await window.rutbaOffice.mail.accounts())[0]?.id || null)()`);
    const mail = (method, args) => js(`window.rutbaOffice.mail.${method}(${JSON.stringify(args)})`);
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: short });
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: long });
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: joined });
    const folders = await mail('folders', { accountId });
    const inbox = folders.find((f) => /^inbox$/i.test(f.name || f.path))?.name || 'Inbox';
    const openInbox = () => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed(inbox, { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith(${JSON.stringify(inbox)})))([...document.querySelectorAll('[title="${inbox}"]')]); f?.click(); return 1; })()`);
    const onRow = (subject, event) => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(subject)})); if (!r) return false; r.dispatchEvent(new MouseEvent(${JSON.stringify(event)}, { bubbles: true })); return true; })()`);
    const read = async (subject) => {
      await openInbox();
      await until(() => onRow(subject, 'click'), `"${subject}" in the list`, 8000).catch(() => {});
      await until(() => js(`(document.querySelector('.ml-reader .ml-head h2')?.textContent || '').includes(${JSON.stringify(subject)})`), `"${subject}" in the reading pane`, 6000).catch(() => {});
      await wait(600);
    };
    const sized = async (width, height, factor = 1) => {
      win.setContentSize(width, height);
      win.webContents.setZoomFactor(factor);
      await wait(700);
      return js(MEASURE);
    };

    // A damaged attachment says so beside its name, in the reading pane and among all the attachments; a whole one does not (B292).
    await read(DAMAGED);
    const mark = `((n) => n ? { words: n.textContent.replace(/^[^\\p{L}]+/u, ''), name: n.closest('button').querySelector('.name').textContent, size: n.closest('button').textContent.includes('300') } : null)`;
    const marked = await js(`${mark}(document.querySelector('.ml-reader .ml-attachment .damaged'))`);
    await shot(win, 'attachment-damaged');
    await read(LONG);
    const unmarked = await js(`Boolean(document.querySelector('.ml-reader .ml-attachment')) && !document.querySelector('.ml-reader .ml-attachment .damaged')`);
    const files = await mail('files', { accountId, query: String(stamp) });
    const listed = (files?.rows || []).filter((f) => f.filename === `joined-${stamp}.txt`).map((f) => ({ size: f.size, damaged: f.damaged }));
    check('mail header: a damaged attachment is read as far as it can be and says that it is damaged beside its name, and a whole one says nothing (B292)',
      Boolean(marked?.words) && marked.size && marked.name === `joined-${stamp}.txt` && unmarked && listed.length === 1 && listed[0].size === 300 && listed[0].damaged === true, told({ marked, unmarked, listed }));

    await read(LONG);
    const least = win.getMinimumSize();
    const narrow = await sized(Math.max(least[0], 1000), Math.max(least[1], 700));
    await shot(win, 'header-narrow');
    check('mail header: in the narrowest window nothing lies over anything else, no button wraps, and the date and buttons take a second row',
      tidy(narrow) && narrow.secondRow && narrow.buttonRows === 1, told(narrow));
    check('mail header: the long address is cut with dots, and is whole on hover', narrow?.cut === true && narrow.dots === 'ellipsis' && narrow.whole === ADDRESS, told({ cut: narrow?.cut, dots: narrow?.dots, whole: narrow?.whole }));

    // Read Aloud over the message in the same narrow window, then in the window the fault was seen in (B283). No
    // sound comes out: the system's voice is spoken at volume 0.
    await js(`(() => { const speak = SpeechSynthesis.prototype.speak; SpeechSynthesis.prototype.speak = function (u) { u.volume = 0; return speak.call(this, u); }; return 1; })()`);
    await js(`(((list) => list.find((n) => ${labelKeyed('Read aloud')}(n)) || list.find((n) => /^read aloud$/i.test(n.textContent.trim())))([...document.querySelectorAll('.rw-ribbon .rw-btn')])?.click(), 1)`);
    const barThere = await ok(until(() => js(`Boolean(document.querySelector('.read-aloud-bar'))`), 'the Read Aloud bar', 6000));
    await js(`(((list) => list.find((n) => ${labelKeyed('Pause', { tip: true })}(n)) || list.find((n) => (n.dataset.tip || n.title) === 'Pause'))([...document.querySelectorAll('.read-aloud-bar button')])?.click(), 1)`);
    await wait(500);
    const barNarrow = await js(MEASURE_BAR);
    await shot(win, 'read-aloud-narrow');
    await js(CLEAR_BAR);
    await sized(1456, 900);
    const barSeen = await js(MEASURE_BAR);
    await shot(win, 'read-aloud-1456');
    await js(CLEAR_BAR);
    check('mail header: the Read Aloud bar in a narrow reading pane keeps each thing it says on one line, with nothing over anything else or out of the pane (B283)',
      barThere && barTidy(barNarrow) && barTidy(barSeen), told({ barNarrow, barSeen }));
    await js(`(((list) => list.find((n) => ${labelKeyed('Stop reading', { tip: true })}(n)) || list.find((n) => (n.dataset.tip || n.title) === 'Stop reading'))([...document.querySelectorAll('.read-aloud-bar button')])?.click(), 1)`);
    await until(() => js(`!document.querySelector('.read-aloud-bar')`), 'the bar to close', 4000).catch(() => {});

    const larger = await sized(1366, 768, 1.25);
    const larger2 = await sized(1600, 900, 1.5);
    await shot(win, 'header-zoomed-window');
    check('mail header: with the whole window\'s text larger the header stays apart', tidy(larger) && tidy(larger2), told({ at125: larger, at150: larger2 }));

    await sized(1280, 800);
    await js(`(() => { document.querySelector('.ml-reader').style.zoom = '1.75'; return 1; })()`);
    await wait(600);
    const zoomed = await js(MEASURE);
    await shot(win, 'header-zoomed-message');
    check('mail header: with the message zoomed in the header stays apart', tidy(zoomed), told(zoomed));
    await js(`(() => { document.querySelector('.ml-reader').style.zoom = ''; return 1; })()`);

    await js(`(() => { document.documentElement.dir = 'rtl'; return 1; })()`);
    const mirrored = await sized(Math.max(least[0], 1000), 700);
    await shot(win, 'header-rtl');
    check('mail header: right to left, the same', tidy(mirrored) && mirrored.secondRow && mirrored.buttonRows === 1 && mirrored.whole === ADDRESS, told(mirrored));
    await js(`(() => { document.documentElement.dir = 'ltr'; return 1; })()`);

    await sized(1900, 900);
    await read(SHORT);
    const wide = await js(MEASURE);
    await shot(win, 'header-wide');
    check('mail header: with room to spare the date and buttons stay beside the sender', tidy(wide) && wide.secondRow === false, told(wide));

    // In a window of its own, at its smallest and with its text larger.
    await openInbox();
    await wait(600);
    const before = BrowserWindow.getAllWindows();
    await until(() => onRow(LONG, 'dblclick'), 'the long message in the list', 8000).catch(() => {});
    await ok(until(() => BrowserWindow.getAllWindows().some((w) => !before.includes(w) && !w.isDestroyed()), 'the message window', 8000));
    other = BrowserWindow.getAllWindows().find((w) => !before.includes(w) && !w.isDestroyed()) || null;
    let alone = null;
    let aloneLarger = null;
    if (other) {
      const ojs = (code) => other.webContents.executeJavaScript(code);
      await ok(until(() => ojs(`(document.querySelector('.ml-reader .ml-head h2')?.textContent || '').includes(${JSON.stringify(LONG)})`), 'the message in its window', 10000));
      const own = other.getMinimumSize();
      other.setContentSize(Math.max(own[0], 560), Math.max(own[1], 500));
      await wait(800);
      alone = await ojs(MEASURE);
      await shot(other, 'header-own-window');
      other.webContents.setZoomFactor(1.5);
      await wait(800);
      aloneLarger = await ojs(MEASURE);
      other.webContents.setZoomFactor(1);
    }
    check('mail header: in a window of its own, small and with larger text, the same', tidy(alone) && tidy(aloneLarger), told({ alone, aloneLarger }));

    const complaints = await errorsIn(win);
    check('mail header: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail header: the check ran to the end', false, err?.message || String(err));
  } finally {
    // The zoom is kept for the origin: the other mail checks get the window as it was.
    if (win && !win.isDestroyed()) {
      win.webContents.setZoomFactor(1);
      if (size) win.setContentSize(size[0], size[1]);
    }
    if (other && !other.isDestroyed()) other.destroy();
  }
}
