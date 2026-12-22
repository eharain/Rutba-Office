// Mail: what a person set or wrote in a form is kept.
//
// A draft saved with Sign and Encrypt on opens with them on. With no
// certificate for the address on this computer the form says so, Send is
// refused, and either can be switched off. With the certificate imported the
// buttons are on in the reading pane and in a window of the draft's own, and
// one switched off is still off when the draft is opened again.
//
// An account and certificates are made for the check and taken away at the
// end. Run alone with RUTBA_VERIFY_ONLY=mail-kept.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { BrowserWindow } from 'electron';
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
    const sendButton = () => js(`((list) => list.find((b) => ${labelKeyed('Send')}(b)) || list.find((b) => b.textContent.trim() === 'Send'))([...document.querySelectorAll('.ml-compose .rw-btn')])?.click(), 1`);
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

    const complaints = (await errorsIn(win)).filter(Boolean);
    check('mail kept: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail kept: the check ran to the end', false, err?.stack || err?.message || String(err));
  } finally {
    try {
      if (js) {
        await js(`window.rutbaOffice.store.set({ key: 'mail.undoSeconds', value: ${JSON.stringify(undo ?? 8)} }).then(() => 1)`).catch(() => {});
        if (thumbprint) await js(`window.rutbaOffice.mail.removeIdentity({ thumbprint: ${JSON.stringify(thumbprint)} })`).catch(() => {});
        if (accountId) await js(`window.rutbaOffice.mail.removeAccount({ id: ${JSON.stringify(accountId)}, keepMail: false })`).catch(() => {});
      }
    } finally {
      fs.rmSync(root, { recursive: true, force: true });
    }
  }
}
