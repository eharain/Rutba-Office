// Mail: what a person set or wrote in a form is kept.
//
// A draft saved with Sign and Encrypt on opens with them on. With no
// certificate for the address on this computer the form says so, Send is
// refused, and either can be switched off. With the certificate imported the
// buttons are on in the reading pane and in a window of the draft's own, and
// one switched off is still off when the draft is opened again.
//
// A message taken back with Undo is in Drafts from that moment: closing the
// form or clicking another message leaves it there, and a form being written
// when Undo is pressed is kept too.
//
// Send in a window of its own, for a new message and for a draft, offers Undo
// in the main window.
//
// A change of formatting alone, in a reply, is a change: closing the form keeps
// the reply in Drafts. A reply or a new message left untouched is not kept.
//
// New message, Reply, Reply all, Forward or a mailto link pressed while a
// changed form is in view, in the reading pane or the whole window, keeps that
// form in Drafts first. An untouched one is not kept, and one that cannot be
// kept stays, with nothing opened over it.
//
// What is typed with formatting is still there after Attachments, People, the
// whole window, or the reading pane switched off and back, and still counts as
// a change: closing the form keeps it.
//
// An account and certificates are made for the check and taken away at the
// end. Run alone with RUTBA_VERIFY_ONLY=mail-kept.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { BrowserWindow, ipcMain } from 'electron';
import { sendEvent } from '@rutba/office-shell/electron/main';
import { CHANNEL_PREFIX } from '@rutba/office-shell/contract';
import { makeIdentities, makePkcs12 } from '../../../tests/fixtures/smime-keys.js';
import { labelKeyed } from './verify-keys.js';

const PASSWORD = 'Harbour 2026';
const NAME = 'Kept Owner';

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 */
export async function verifyMailKept(h) {
  const { open, check, until, wait, errorsIn } = h;
  const stamp = Date.now();
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-verify-kept-'));
  let win = null;
  let js = null;
  let accountId = null;
  let thumbprint = null;
  let undo = null;
  try {
    const people = makeIdentities({ org: 'Rutba Check Authority' });
    const p12 = path.join(root, 'Kept Owner.p12');
    fs.writeFileSync(p12, makePkcs12(people.owner, PASSWORD, { chain: [people.ca.cert] }));

    win = await open('mail');
    js = (code) => win.webContents.executeJavaScript(code);
    const mail = (method, args) => js(`window.rutbaOffice.mail.${method}(${JSON.stringify(args ?? {})})`);
    const seen = (code, what, ms = 8000) => until(() => js(code), what, ms).then(() => true, () => false);
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the sidebar', 10000);
    undo = await js(`window.rutbaOffice.store.get({ key: 'mail.undoSeconds', fallback: null })`);
    accountId = (await mail('addAccount', { account: { email: people.owner.email, name: NAME, local: true } })).id;

    const chooseAccount = (w = js) => w(`(() => { const b = [...document.querySelectorAll('.ml-accounts button')].find((n) => n.textContent.trim().startsWith(${JSON.stringify(NAME)})); b?.click(); return Boolean(b); })()`);
    const openFolder = (folder) => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed('Drafts', { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith(${JSON.stringify(folder)})))([...document.querySelectorAll('[title="${folder}"]')]); f?.click(); return Boolean(f); })()`);
    const openRow = (words) => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(words)})); if (!r) return false; r.click(); return true; })()`);
    // The window reads its folders again, then this account's Drafts, then the draft.
    const reload = async () => {
      await win.webContents.reload();
      await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account again', 8000);
      await chooseAccount();
      await wait(300);
    };
    const toDraft = async (subject) => {
      await until(async () => (await openFolder('Drafts')) && (await wait(300), await openRow(subject)), `the draft "${subject}"`, 10000).catch(() => {});
      await seen(`Boolean(document.querySelector('.ml-compose .ml-security'))`, `the form for "${subject}"`);
      await wait(400);
    };
    const BUTTONS = `(() => { const b = (c) => document.querySelector(c); const state = (c) => (b(c) ? { on: b(c).getAttribute('aria-pressed') === 'true', off: b(c).disabled } : null); return { form: Boolean(b('.ml-compose .ml-security')), sign: state('.ml-security-sign'), encrypt: state('.ml-security-encrypt'), said: b('.ml-security-stranded')?.textContent || '' }; })()`;
    const press = (selector, w = js) => w(`document.querySelector(${JSON.stringify(selector)})?.click(), 1`);
    const sendButton = (w = js) => w(`((list) => list.find((b) => ${labelKeyed('Send')}(b)) || list.find((b) => b.textContent.trim() === 'Send'))([...document.querySelectorAll('.ml-compose .rw-btn')])?.click(), 1`);
    const save = (draft) => mail('saveDraft', { accountId, draft });

    /* Sign and Encrypt, kept with a draft. */

    const sealed = `Kept sealed ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: sealed, text: 'To be sent signed and encrypted.', smime: { sign: true, encrypt: true } });
    await reload();
    await toDraft(sealed);
    const bare = await js(BUTTONS);
    check('mail kept: a draft saved with Sign and Encrypt on opens with them on, and with no certificate here the form says so',
      bare.sign?.on === true && bare.encrypt?.on === true && bare.sign?.off === false && bare.encrypt?.off === false && bare.said !== '',
      JSON.stringify(bare));
    await sendButton();
    await wait(1200);
    const refused = { form: (await js(BUTTONS)).form, outbox: (await mail('outbox')).filter((i) => i.draft?.subject === sealed).length };
    check('mail kept: such a draft is not sent: the form stays and nothing waits to go', refused.form && refused.outbox === 0, JSON.stringify(refused));
    await press('.ml-security-sign');
    await wait(200);
    await press('.ml-security-encrypt');
    await wait(300);
    const off = await js(BUTTONS);
    check('mail kept: each can be switched off there, and then the form says nothing more',
      off.sign?.on === false && off.encrypt?.on === false && off.said === '', JSON.stringify(off));
    await press('.ml-compose-close');
    await seen(`!document.querySelector('.ml-compose')`, 'the form to close');

    thumbprint = (await mail('importIdentity', { path: p12, password: PASSWORD })).thumbprint;
    const signed = `Kept signed ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: signed, text: 'To be sent signed.', smime: { sign: true, encrypt: true } });
    await reload();
    await toDraft(signed);
    const docked = await js(BUTTONS);
    // One switched off in the form, then another message clicked: the draft keeps the change.
    await press('.ml-security-encrypt');
    await wait(300);
    await openRow(sealed);
    await seen(`document.querySelector('.ml-compose input.ml-draft-subject')?.value === ${JSON.stringify(sealed)}`, 'the other draft');
    await wait(300);
    await toDraft(signed);
    await seen(`document.querySelector('.ml-compose input.ml-draft-subject')?.value === ${JSON.stringify(signed)}`, 'the first draft again');
    await wait(300);
    const again = await js(BUTTONS);
    check('mail kept: with the certificate here they are on in the reading pane, and one switched off is still off when the draft is opened again',
      docked.sign?.on === true && docked.encrypt?.on === true && docked.said === '' && again.sign?.on === true && again.encrypt?.on === false,
      JSON.stringify({ docked, again }));
    const before = new Set(BrowserWindow.getAllWindows().map((w) => w.id));
    await press('.ml-compose-full');
    const alone = () => BrowserWindow.getAllWindows().find((w) => !before.has(w.id) && !w.isDestroyed() && /compose=/.test(w.webContents.getURL())) || null;
    await until(alone, 'the window of its own', 8000).catch(() => {});
    const own = alone();
    let inOwn = null;
    if (own) {
      const ojs = (code) => own.webContents.executeJavaScript(code);
      await until(() => ojs(`Boolean(document.querySelector('.ml-compose .ml-security'))`), 'the form in its window', 8000).catch(() => {});
      await wait(500);
      inOwn = await ojs(BUTTONS);
      await press('.ml-compose-close', ojs);
      await until(() => own.isDestroyed() || null, 'the window to close', 4000).catch(() => {});
      if (!own.isDestroyed()) own.destroy();
    }
    check('mail kept: in a window of its own the draft has the same buttons on',
      inOwn?.sign?.on === true && inOwn?.encrypt?.on === false && inOwn?.said === '', JSON.stringify(inOwn));

    /* Undo: the message taken back is in Drafts. */

    await js(`window.rutbaOffice.store.set({ key: 'mail.undoSeconds', value: 600 }).then(() => 1)`);
    const box = (name) => `(${name === 'Subject'} && document.querySelector('.ml-compose input.ml-draft-subject')) || [...document.querySelectorAll('.ml-compose .rw-field')].find((f) => f.querySelector('label')?.textContent === ${JSON.stringify(name)})?.querySelector('input')`;
    const put = (name, value) => js(`(() => { const n = ${box(name)}; if (!n) return 0; Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(n, ${JSON.stringify(value)}); n.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`);
    const type = (words) => js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); if (!el) return 0; el.focus(); document.execCommand('insertText', false, ${JSON.stringify(words)}); return 1; })()`);
    const subjectIs = (subject) => seen(`(${box('Subject')})?.value === ${JSON.stringify(subject)}`, `the form for "${subject}"`);
    const write = async (subject, words) => {
      await js(`((list) => list.find((b) => ${labelKeyed('New message', { tip: true, start: true })}(b) && b.offsetParent) || list.find((b) => b.offsetParent && (b.title || '').startsWith('New message')) || document.querySelector('.ml-side button'))([...document.querySelectorAll('button')])?.click(), 1`);
      if (!(await seen(`Boolean(document.querySelector('.ml-compose .ml-rich')) && (${box('Subject')})?.value === ''`, 'an empty form'))) throw new Error('no empty form to write in');
      await wait(300);
      await put('To', 'amina@northwind.example');
      await put('Subject', subject);
      await type(words);
      await wait(300);
    };
    // Every account's drafts whose subject says so: a new message goes from the account that sends.
    const draftsOf = async (words) => {
      const found = [];
      for (const a of await mail('accounts')) {
        const { rows } = await mail('messages', { accountId: a.id, folder: 'Drafts', query: '', limit: 200 });
        for (const r of rows.filter((m) => (m.subject || '').includes(words))) found.push({ accountId: a.id, folder: 'Drafts', id: r.id });
      }
      return found;
    };
    // What is held under a subject: the drafts, with their words, and what waits to go.
    const held = async (subject) => {
      const rows = await draftsOf(subject);
      const texts = [];
      for (const where of rows) texts.push((await mail('message', where))?.text || '');
      return { drafts: rows.length, waiting: (await mail('outbox')).filter((i) => i.draft?.subject === subject).length, texts };
    };
    const sendThenUndo = async (subject) => {
      await sendButton();
      if (!(await seen(`Boolean(document.querySelector('.ml-outbox button')) && !document.querySelector('.ml-compose')`, `"${subject}" waiting to go`))) throw new Error('nothing waits to go: ' + subject);
      await press('.ml-outbox button');
      await subjectIs(subject);
      await wait(600);
    };
    const inDrafts = (h, words) => h.drafts === 1 && h.waiting === 0 && h.texts[0].includes(words);

    await chooseAccount();
    await wait(300);
    await openFolder('Drafts');
    await wait(400);

    const closed = `Kept undone closed ${stamp}`;
    await write(closed, 'Written once, then taken back.');
    await sendThenUndo(closed);
    await press('.ml-compose-close');
    await wait(900);
    const one = await held(closed);
    check('mail kept: a new message taken back with Undo and closed is in Drafts', inDrafts(one, 'taken back'), JSON.stringify(one));

    const away = `Kept undone away ${stamp}`;
    await write(away, 'Taken back, then left for another message.');
    await sendThenUndo(away);
    await openFolder('Drafts');
    await wait(400);
    await openRow(sealed);
    await subjectIs(sealed);
    await wait(900);
    const two = await held(away);
    check('mail kept: one taken back and left for another message is in Drafts', inDrafts(two, 'another message'), JSON.stringify(two));
    await press('.ml-compose-close');
    await wait(400);

    const fromDraft = `Kept undone draft ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: fromDraft, text: 'A draft, sent and taken back.' });
    await reload();
    await toDraft(fromDraft);
    await subjectIs(fromDraft);
    await sendThenUndo(fromDraft);
    await type('Changed after Undo. ');
    await wait(300);
    await press('.ml-compose-close');
    await wait(900);
    const three = await held(fromDraft);
    check('mail kept: a draft taken back is in Drafts once, with what was changed afterwards',
      inDrafts(three, 'Changed after Undo.'), JSON.stringify(three));

    const untouched = `Kept undone untouched ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: untouched, text: 'A draft, sent, taken back and left alone.' });
    await reload();
    await toDraft(untouched);
    await subjectIs(untouched);
    await sendThenUndo(untouched);
    await press('.ml-compose-close');
    await wait(900);
    const alone3 = await held(untouched);
    check('mail kept: a draft taken back and closed as it was is still in Drafts, once', inDrafts(alone3, 'left alone'), JSON.stringify(alone3));

    const first = `Kept undone first ${stamp}`;
    const second = `Kept being written ${stamp}`;
    await write(first, 'Sent, to be taken back while another is written.');
    await sendButton();
    await seen(`Boolean(document.querySelector('.ml-outbox button')) && !document.querySelector('.ml-compose')`, 'the first waiting');
    await write(second, 'Still being written when Undo is pressed.');
    await press('.ml-outbox button');
    await subjectIs(first);
    await wait(900);
    const four = { first: await held(first), second: await held(second) };
    check('mail kept: Undo pressed while another message is being written keeps both',
      inDrafts(four.first, 'taken back') && inDrafts(four.second, 'Still being written'), JSON.stringify(four));
    await press('.ml-compose-close');
    await wait(400);

    /* Send in a window of its own: Undo is offered here, in the main window. */

    const onlyWaiting = (r) => r.waiting?.drafts === 0 && r.waiting?.waiting === 1;
    const sendFromOwn = async (subject, opener, typed = '') => {
      const before = new Set(BrowserWindow.getAllWindows().map((w) => w.id));
      if (typeof opener === 'function') await opener();
      else await press(opener);
      const find = () => BrowserWindow.getAllWindows().find((w) => !before.has(w.id) && !w.isDestroyed() && /compose=/.test(w.webContents.getURL())) || null;
      await until(find, 'the window of its own', 8000);
      const w = find();
      const ojs = (code) => w.webContents.executeJavaScript(code);
      // The form is handed over through the store and drawn after the window is.
      await until(() => ojs(`(${box('Subject')})?.value === ${JSON.stringify(subject)}`), 'the message in its window', 8000);
      await wait(400);
      if (typed) {
        await ojs(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); el.focus(); document.execCommand('insertText', false, ${JSON.stringify(typed)}); return 1; })()`);
        await wait(400);
      }
      await sendButton(ojs);
      const closed = await until(() => w.isDestroyed() || null, 'the window to close', 6000).then(() => true, () => false);
      // Left open, what it shows.
      const showing = w.isDestroyed() ? '' : await ojs(`document.body.innerText.slice(0, 300)`).catch(() => '');
      if (!w.isDestroyed()) w.destroy();
      const offered = await seen(`Boolean(document.querySelector('.ml-outbox button'))`, 'Undo in the main window', 5000);
      // While it waits to go, it is not in Drafts as well: the window that closed had removed it.
      await wait(600);
      const waiting = offered ? await held(subject) : null;
      if (offered) {
        await press('.ml-outbox button');
        await subjectIs(subject);
        await wait(900);
      }
      const held1 = await held(subject);
      // Left waiting (nothing was offered), it would be offered to the next case.
      for (const i of (await mail('outbox')).filter((o) => o.draft?.subject === subject)) await mail('unsend', { id: i.id });
      await press('.ml-compose-close');
      await wait(600);
      return { closed, offered, waiting: waiting && { drafts: waiting.drafts, waiting: waiting.waiting }, held: held1, ...(showing ? { showing } : {}) };
    };
    const popped = `Kept sent from its window ${stamp}`;
    await write(popped, 'Sent from a window of its own.');
    const poppedSent = await sendFromOwn(popped, '.ml-compose-popout');
    check('mail kept: Send in a window of its own offers Undo in the main window, and Undo puts the message in Drafts',
      poppedSent.closed && poppedSent.offered && onlyWaiting(poppedSent) && inDrafts(poppedSent.held, 'window of its own'), JSON.stringify(poppedSent));

    const ownDraft = `Kept draft sent from its window ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: ownDraft, text: 'A draft sent from a window of its own.' });
    await reload();
    await toDraft(ownDraft);
    await subjectIs(ownDraft);
    const six0 = await sendFromOwn(ownDraft, '.ml-compose-full');
    check('mail kept: so does Send in the window of a draft, and Undo leaves that draft in Drafts once',
      six0.closed && six0.offered && onlyWaiting(six0) && inDrafts(six0.held, 'draft sent from'), JSON.stringify(six0));

    // The other way in, a double-click in the list, and words typed in that window before Send.
    const doubled = `Kept draft double-clicked ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: doubled, text: 'A draft opened by a double-click.' });
    await reload();
    await openFolder('Drafts');
    await seen(`[...document.querySelectorAll('.ml-row .ml-subject')].some((n) => n.textContent.includes(${JSON.stringify(doubled)}))`, 'the draft in the list');
    const doubleClick = () => js(`((r) => r?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })))([...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(doubled)}))), 1`);
    const byDouble = await sendFromOwn(doubled, doubleClick, 'Typed in its own window. ');
    check('mail kept: a draft double-clicked, changed and sent closes its window, and Undo keeps the change in Drafts once',
      byDouble.closed && byDouble.offered && onlyWaiting(byDouble) && inDrafts(byDouble.held, 'Typed in its own window.'), JSON.stringify(byDouble));

    const fullTyped = `Kept draft full and typed ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: fullTyped, text: 'A draft taken to a window of its own.' });
    await reload();
    await toDraft(fullTyped);
    await subjectIs(fullTyped);
    const byFull = await sendFromOwn(fullTyped, '.ml-compose-full', 'Added in that window. ');
    check('mail kept: so does one changed in the window Full view gave it',
      byFull.closed && byFull.offered && onlyWaiting(byFull) && inDrafts(byFull.held, 'Added in that window.'), JSON.stringify(byFull));

    /* A change of formatting alone. */

    // A message in Sent of the account that sends, to reply to.
    const sender = (await mail('accounts'))[0];
    const answered = `Kept answered ${stamp}`;
    await mail('queue', { accountId: sender.id, draft: { to: 'amina@northwind.example', subject: answered, text: 'Words already sent.' }, holdSeconds: 0 });
    await until(async () => (await mail('messages', { accountId: sender.id, folder: 'Sent', query: '', limit: 200 })).rows.some((r) => r.subject === answered), 'the message in Sent', 15000);
    await win.webContents.reload();
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the account again', 8000);
    const reply = async () => {
      await js(`((b) => b?.click())([...document.querySelectorAll('.ml-accounts button')].find((n) => n.textContent.trim().startsWith(${JSON.stringify(sender.name || sender.email)}))), 1`);
      await until(async () => (await openFolder('Sent')) && (await wait(400), await openRow(answered)), 'the message to reply to', 10000);
      await until(() => js(`Boolean(document.querySelector('.ml-reader [title="Reply"], .ml-reader [data-tip="Reply"], [aria-label="Reply"]'))`), 'the Reply button', 8000);
      await press('.ml-reader [title="Reply"], .ml-reader [data-tip="Reply"], [aria-label="Reply"]');
      await until(() => js(`Boolean(document.querySelector('.ml-compose .ml-rich')?.textContent.includes('Words already sent.'))`), 'the reply form', 8000);
      await wait(600);
    };
    const boldQuoted = () => js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let n = walk.nextNode(); while (n && !n.textContent.includes('Words already sent.')) n = walk.nextNode(); if (!n) return 0; el.focus(); const range = document.createRange(); range.selectNodeContents(n); getSelection().removeAllRanges(); getSelection().addRange(range); document.execCommand('bold'); return 1; })()`);

    await reply();
    await press('.ml-compose-close');
    await wait(900);
    const untouchedReply = await held(answered);
    check('mail kept: a reply closed as it opened is not kept in Drafts', untouchedReply.drafts === 0, JSON.stringify(untouchedReply));
    await reply();
    await boldQuoted();
    await wait(300);
    await press('.ml-compose-close');
    await wait(900);
    const quoteBold = /<(b|strong)[^>]*>Words already sent|font-weight: ?(bold|[6-9]00)[^>]*>Words already sent/i;
    const boldRows = await draftsOf(answered);
    const madeBold = { ...(await held(answered)), bold: quoteBold.test(boldRows.length ? (await mail('message', boldRows[0]))?.html || '' : '') };
    check('mail kept: a reply with only its formatting changed is kept in Drafts when it is closed',
      madeBold.drafts === 1 && madeBold.bold, JSON.stringify(madeBold));

    await chooseAccount();
    const before7 = (await draftsOf('')).length;
    await js(`((list) => list.find((b) => ${labelKeyed('New message', { tip: true, start: true })}(b) && b.offsetParent) || list.find((b) => b.offsetParent && (b.title || '').startsWith('New message')) || document.querySelector('.ml-side button'))([...document.querySelectorAll('button')])?.click(), 1`);
    await seen(`Boolean(document.querySelector('.ml-compose .ml-rich'))`, 'an empty form');
    await wait(600);
    await press('.ml-compose-close');
    await wait(900);
    const after7 = (await draftsOf('')).length;
    check('mail kept: a new message closed as it opened is not kept either', after7 === before7, JSON.stringify({ before: before7, after: after7 }));

    /* Another view and back: what was typed is still there, and still a change. */

    // The folder pane's own line for a view, which the ribbon also has a button for.
    const press1 = (label) => js(`((list) => list.find((b) => ${labelKeyed(label, { start: true })}(b)) || list.find((b) => b.textContent.trim() === ${JSON.stringify(label)}))([...document.querySelectorAll('button.rw-item')])?.click(), 1`);
    const inView = async (view) => {
      await press1(view);
      const there = `[...document.querySelectorAll('button.rw-item[aria-current]')].some((b) => b.textContent.trim() === ${JSON.stringify(view)})`;
      if (!(await seen(there, `the ${view} view`))) throw new Error(`the ${view} view did not open: ` + await js(`JSON.stringify([...document.querySelectorAll('button.rw-item')].map((b) => [b.textContent.trim(), b.getAttribute('aria-current')]))`));
      await wait(600);
    };
    const ribbon = (name) => js(`((list) => list.find((n) => n.textContent.trim() === ${JSON.stringify(name)}))([...document.querySelectorAll('.rw-tab')])?.click(), 1`);
    const pane = async (name) => {
      await ribbon('View');
      await wait(300);
      await js(`((list) => list.find((b) => b.offsetParent && b.textContent.trim() === ${JSON.stringify(name)}))([...document.querySelectorAll('button')])?.click(), 1`);
      await wait(600);
      await ribbon('Home');
      await wait(300);
    };
    const bold = (words) => js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); if (!el) return 0; el.focus(); document.execCommand('bold'); document.execCommand('insertText', false, ${JSON.stringify(words)}); document.execCommand('bold'); return 1; })()`);
    const editor = () => js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); return { shown: Boolean(el?.offsetParent), html: el?.innerHTML || '' }; })()`);
    const BOLD = /<(b|strong)>Heavy words|font-weight: ?(bold|[6-9]00)[^>]*>Heavy words/i;
    const stillThere = (e) => e.shown && BOLD.test(e.html);
    const keptBold = async (subject) => {
      const h = await held(subject);
      const rows = await draftsOf(subject);
      const html = rows.length ? (await mail('message', rows[0]))?.html || '' : '';
      return { ...h, bold: BOLD.test(html) };
    };
    const inDraftsBold = (h) => h.drafts === 1 && h.waiting === 0 && h.bold;
    const away1 = async (view) => {
      await inView(view);
      await openFolder('Drafts');
      await seen(`Boolean(document.querySelector('.ml-tools')?.offsetParent)`, 'the mail view again');
      await wait(600);
    };

    await reload();
    await openFolder('Drafts');
    await wait(400);
    for (const view of ['Attachments', 'People']) {
      const subject = `Kept over ${view} ${stamp}`;
      await write(subject, 'Plain words. ');
      await bold('Heavy words');
      await wait(300);
      await away1(view);
      const back = await editor();
      await press('.ml-compose-close');
      await wait(900);
      const h = await keptBold(subject);
      check(`mail kept: formatted words are there after ${view} and back, and closing the form keeps them in Drafts`,
        stillThere(back) && inDraftsBold(h), JSON.stringify({ back, held: h }));
    }

    const draftView = `Kept over draft ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: draftView, text: 'A draft, to be added to. ' });
    await reload();
    await toDraft(draftView);
    await subjectIs(draftView);
    await bold('Heavy words');
    await wait(300);
    // A folder clicked puts a draft away, so back by the ribbon's own button, which leaves it open.
    await inView('Attachments');
    const byRibbon = () => js(`((list) => list.find((b) => ${labelKeyed('Attachments', { start: true })}(b) && b.offsetParent) || list.find((b) => b.offsetParent && b.textContent.trim() === 'Attachments'))([...document.querySelectorAll('button:not(.rw-item)')])?.click() ?? Boolean(document.querySelector('.ml-tools')?.offsetParent)`);
    for (const tab of await js(`[...document.querySelectorAll('.rw-tab')].map((n) => n.textContent.trim())`)) {
      await ribbon(tab);
      await wait(250);
      if (await js(`[...document.querySelectorAll('button:not(.rw-item)')].some((b) => b.offsetParent && b.textContent.trim() === 'Attachments')`)) break;
    }
    await byRibbon();
    await seen(`Boolean(document.querySelector('.ml-tools')?.offsetParent)`, 'the mail view again');
    await wait(600);
    const draftBack = await editor();
    await ribbon('Home');
    await wait(250);
    await press('.ml-compose-close');
    await wait(900);
    const five = await keptBold(draftView);
    check('mail kept: a draft added to is as it was after Attachments and back, and closing it keeps the change',
      stillThere(draftBack) && inDraftsBold(five), JSON.stringify({ back: draftBack, held: five }));

    const hidden = `Kept out of sight ${stamp}`;
    await write(hidden, 'Plain words. ');
    await bold('Heavy words');
    await wait(300);
    await inView('Attachments');
    const next = `Kept the next ${stamp}`;
    await write(next, 'Started while another was out of sight.');
    await wait(600);
    const nextShown = await editor();
    const six = await keptBold(hidden);
    check('mail kept: a new message started from another view keeps the one out of sight in Drafts, and is shown',
      inDraftsBold(six) && nextShown.shown && nextShown.html.includes('out of sight'), JSON.stringify({ shown: nextShown, held: six }));
    await press('.ml-compose-close');
    await wait(400);
    await openFolder('Drafts');
    await wait(400);

    const whole = `Kept whole window ${stamp}`;
    await write(whole, 'Plain words. ');
    await bold('Heavy words');
    await wait(300);
    await press('.ml-compose-full');
    await seen(`Boolean(document.querySelector('.ml-compose-small'))`, 'the whole window');
    await wait(400);
    await press('.ml-compose-small');
    await seen(`Boolean(document.querySelector('.ml-compose-full'))`, 'the reading pane again');
    await wait(400);
    const wholeBack = await editor();
    await press('.ml-compose-close');
    await wait(900);
    const seven = await keptBold(whole);
    check('mail kept: after the whole window and back the words are there, and closing the form keeps them in Drafts',
      stillThere(wholeBack) && inDraftsBold(seven), JSON.stringify({ back: wholeBack, held: seven }));

    const layout = `Kept pane off ${stamp}`;
    await write(layout, 'Plain words. ');
    await bold('Heavy words');
    await wait(300);
    await pane('Off');
    const offPane = await editor();
    await pane('Right');
    const rightPane = await editor();
    await press('.ml-compose-close');
    await wait(900);
    const eight = await keptBold(layout);
    check('mail kept: with the reading pane switched off and on again the words are there, and closing the form keeps them in Drafts',
      stillThere(offPane) && stillThere(rightPane) && inDraftsBold(eight), JSON.stringify({ off: offPane, right: rightPane, held: eight }));

    /* Another form asked for while a changed one is in view. */

    // The ribbon's own button, outside any form.
    const command = (label) => js(`((list) => { const b = list.find((n) => ${labelKeyed(label, { tip: true, start: true })}(n)) || list.find((n) => n.textContent.trim() === ${JSON.stringify(label)}) || list.find((n) => (n.title || '').startsWith(${JSON.stringify(label)})); b?.click(); return Boolean(b) && !b.disabled; })([...document.querySelectorAll('button')].filter((n) => n.offsetParent && !n.closest('.ml-compose') && !n.closest('.ml-side')))`);
    const inForm = () => js(`(() => { const el = document.querySelector('.ml-compose .ml-rich'); return { form: Boolean(el), subject: (${box('Subject')})?.value ?? null, words: el?.textContent || '' }; })()`);
    const newSubject = (subject) => seen(`(${box('Subject')})?.value === ${JSON.stringify(subject)}`, `the form "${subject}"`, 5000);
    const closeForm = async () => {
      await press('.ml-compose-close');
      await seen(`!document.querySelector('.ml-compose')`, 'the form to close');
      await wait(600);
    };
    // The message to answer, open in the reading pane.
    const atAnswered = async () => {
      await js(`((b) => b?.click())([...document.querySelectorAll('.ml-accounts button')].find((n) => n.textContent.trim().startsWith(${JSON.stringify(sender.name || sender.email)}))), 1`);
      await until(async () => (await openFolder('Sent')) && (await wait(400), await openRow(answered)), 'the message to answer', 10000);
      await seen(`Boolean(document.querySelector('.ml-reader'))`, 'the message');
      await wait(600);
    };
    // One changed form in view, then another asked for: the first is in Drafts, the second shows.
    const over = async (label, ask, expected, { whole = false } = {}) => {
      const subject = `Kept under ${label}${whole ? ' whole' : ''} ${stamp}`;
      await write(subject, 'Written, and another form asked for. ');
      if (whole) {
        await press('.ml-compose-full');
        await seen(`Boolean(document.querySelector('.ml-compose-small'))`, 'the whole window');
        await wait(400);
      }
      await ask();
      const came = await newSubject(expected);
      await wait(900);
      const h = await held(subject);
      const now = await inForm();
      check(`mail kept: ${label} pressed over a changed form${whole ? ' in the whole window' : ''} keeps it in Drafts and opens the new one`,
        came && inDrafts(h, 'another form asked for'), JSON.stringify({ shown: now, held: h }));
      await closeForm();
    };

    await reload();
    await atAnswered();
    await over('New message', () => command('New message'), '');
    await atAnswered();
    await over('Reply', () => command('Reply'), `Re: ${answered}`);
    await atAnswered();
    await over('Reply all', () => command('Reply all'), `Re: ${answered}`);
    await atAnswered();
    await over('Forward', () => command('Forward'), `Fwd: ${answered}`);
    const linked = `Kept from a link ${stamp}`;
    await atAnswered();
    await over('a mailto link', async () => sendEvent(win, 'app:link', { mailto: `mailto:bo@work.example?subject=${encodeURIComponent(linked)}` }), linked);
    await atAnswered();
    await over('New message', () => command('New message'), '', { whole: true });
    await atAnswered();
    await over('a mailto link', async () => sendEvent(win, 'app:link', { mailto: `mailto:bo@work.example?subject=${encodeURIComponent(linked)}` }), linked, { whole: true });
    await js(`window.rutbaOffice.store.set({ key: 'mail.composePlace', value: 'docked' }).then(() => 1)`);
    await reload();

    // A reply, changed, with New message pressed over it.
    for (const { accountId: a, folder, id } of await draftsOf(answered)) await mail('delete', { accountId: a, folder, ids: [id] });
    await atAnswered();
    await command('Reply');
    await newSubject(`Re: ${answered}`);
    await wait(400);
    await type('Half an answer. ');
    await wait(300);
    await command('New message');
    await newSubject('');
    await wait(900);
    const halfAnswer = await held(answered);
    check('mail kept: so is a reply with words added to it', inDrafts(halfAnswer, 'Half an answer.'), JSON.stringify(halfAnswer));
    await closeForm();

    // A saved draft open in the pane and added to.
    const reopened = `Kept under a draft ${stamp}`;
    await save({ to: 'amina@northwind.example', subject: reopened, text: 'A draft, added to. ' });
    await reload();
    await toDraft(reopened);
    await subjectIs(reopened);
    await type('Then New message was pressed. ');
    await wait(300);
    await command('New message');
    await newSubject('');
    await wait(1500);
    const draftNow2 = { held: await held(reopened), shown: await inForm() };
    check('mail kept: so is a saved draft added to, kept once, and the new message stays on the screen',
      inDrafts(draftNow2.held, 'New message was pressed') && draftNow2.shown.form && draftNow2.shown.subject === '', JSON.stringify(draftNow2));
    await closeForm();

    // Untouched: nothing kept, by any of them.
    await atAnswered();
    const beforeUntouched = (await draftsOf('')).length;
    for (const label of ['Reply', 'New message', 'Forward', 'Reply all', 'New message']) {
      await command(label);
      await seen(`Boolean(document.querySelector('.ml-compose .ml-rich'))`, 'a form');
      await wait(700);
    }
    await closeForm();
    const afterUntouched = (await draftsOf('')).length;
    check('mail kept: forms opened one over another with nothing written in them leave nothing in Drafts',
      afterUntouched === beforeUntouched, JSON.stringify({ before: beforeUntouched, after: afterUntouched }));

    // Not kept (the save fails): the form stays as it was, and nothing opens over it.
    const stuck = `Kept though not saved ${stamp}`;
    await atAnswered();
    await write(stuck, 'Cannot be saved just now. ');
    const channel = `${CHANNEL_PREFIX}/mail:saveDraft`;
    const real = ipcMain._invokeHandlers.get(channel);
    let tried = 0;
    ipcMain.removeHandler(channel);
    ipcMain.handle(channel, () => { tried += 1; throw new Error('The check: the draft could not be saved.'); });
    const stayed = [];
    try {
      for (const [label, ask] of [['New message', () => command('New message')], ['Reply', () => command('Reply')], ['Forward', () => command('Forward')], ['a mailto link', async () => sendEvent(win, 'app:link', { mailto: 'mailto:bo@work.example?subject=Over' })]]) {
        await ask();
        await wait(900);
        stayed.push({ label, ...(await inForm()) });
      }
    } finally {
      ipcMain.removeHandler(channel);
      ipcMain._invokeHandlers.set(channel, real);
    }
    check('mail kept: a form that cannot be kept stays as it was, and the new one does not open',
      tried === 4 && stayed.every((f) => f.subject === stuck && f.words.includes('Cannot be saved just now.')), JSON.stringify({ tried, stayed }));
    await closeForm();

    // The save this check made fail says so, as it should.
    const complaints = (await errorsIn(win)).filter((c) => c && !String(c).includes('The check: the draft could not be saved.'));
    check('mail kept: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail kept: the check ran to the end', false, err?.stack || err?.message || String(err));
  } finally {
    try {
      if (js) {
        await js(`window.rutbaOffice.store.set({ key: 'mail.undoSeconds', value: ${JSON.stringify(undo ?? 8)} }).then(() => 1)`).catch(() => {});
        // What the check left waiting or in another account's Drafts goes with it.
        await js(`(async () => {
          const mail = window.rutbaOffice.mail;
          for (const i of (await mail.outbox()).filter((o) => (o.draft?.subject || '').includes('${stamp}'))) await mail.unsend({ id: i.id });
          for (const a of await mail.accounts()) {
            const { rows } = await mail.messages({ accountId: a.id, folder: 'Drafts', query: '', limit: 200 });
            const ids = rows.filter((m) => (m.subject || '').includes('${stamp}')).map((m) => m.id);
            if (ids.length) await mail.delete({ accountId: a.id, folder: 'Drafts', ids });
          }
          return 1;
        })()`).catch(() => {});
        if (thumbprint) await js(`window.rutbaOffice.mail.removeIdentity({ thumbprint: ${JSON.stringify(thumbprint)} })`).catch(() => {});
        if (accountId) await js(`window.rutbaOffice.mail.removeAccount({ id: ${JSON.stringify(accountId)}, keepMail: false })`).catch(() => {});
      }
    } finally {
      fs.rmSync(root, { recursive: true, force: true });
    }
  }
}
