// Two people signed in at once, each at a browser of their own, on a server
// started from a configuration file: a letter shared by a link, changed by the
// other, taken back, and work that was not saved found again after signing out.

import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { after, before, describe } from 'node:test';
import { fileURLToPath } from 'node:url';
import { findBrowser, hiddenBrowser } from './chrome.js';
import { ask, clearUp, freePort, startProgram } from './program.js';
import { startProvider } from './provider.js';

const corpus = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..', '..', 'tests', 'corpus-public');
const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-people-')));
const READY = "document.documentElement.dataset.ready === '1'";
const says = (words) => `document.body.innerText.includes(${JSON.stringify(words)})`;
const row = (name) => `([...document.querySelectorAll('.on-files .on-row')].find((r) => r.querySelector('.on-name').textContent === ${JSON.stringify(name)}))`;
const end = `([...document.querySelectorAll('[data-block]')].filter((e) => e.textContent.trim().startsWith('Bo Lindqvist')).pop())`;
const BARS = "(document.querySelector('.on-bars')?.innerText || '')";
/** RUTBA_ONLINE_PICTURES names a folder for a picture of each new part of a page. */
const look = async (page, name) => { if (process.env.RUTBA_ONLINE_PICTURES) await page.picture(path.join(process.env.RUTBA_ONLINE_PICTURES, `people-${name}.png`)); };
const quiet = (page, allowed = /^$/) => assert.deepEqual(page.errors.filter((e) => !allowed.test(e)), []);

const exe = findBrowser();
describe('people', { skip: exe ? false : 'there is no Chrome or Edge on this computer' }, () => {
  let browser;
  let provider;
  let server;
  let file;
  before(async () => {
    const port = await freePort();
    const address = `http://localhost:${port}`;
    provider = await startProvider({ people: { anna: { name: 'Anna Bell' }, ben: { name: 'Ben Carr' }, cara: { name: 'Cara Dunn' } }, redirects: [`${address}/auth/callback`] });
    file = path.join(base, 'office.json');
    fs.writeFileSync(file, JSON.stringify({
      address, listen: { port }, files: 'files', data: 'data', people: { who: 'invited', byLink: true },
      signIn: [{ name: 'Test account', issuer: provider.issuer, client: provider.client }],
    }));
    [browser, server] = await Promise.all([hiddenBrowser(exe), startProgram('--config', file)]);
  });
  after(async () => {
    await browser?.close();
    await provider?.close();
    await clearUp(base);
  });

  /** Opens an address as somebody who is not signed in, and signs them in at the provider. */
  const signIn = async (who, id, address) => {
    const page = await who.page(address);
    await page.click(`#${id}`);
    return page;
  };
  const open = async (who, start, name) => {
    await start.until(`Boolean(${row(name)})`);
    const page = await who.page(await start.eval(`${row(name)}.querySelector('a').href`));
    await page.until(READY);
    await page.until(says('Bo Lindqvist'));
    return page;
  };
  const write = async (page, words) => {
    await page.click(end);
    await page.key('End');
    await page.type(words);
    await page.until(says(words));
  };
  /** Saved: the drive has a newer one than it had. `start` is the page of files of somebody who can see it. */
  const save = async (page, start) => {
    const at = "fetch('api/files?q=Letter', { headers: { 'x-office-request': '1' } }).then((r) => r.json()).then((d) => d.nodes.find((f) => f.name === 'Letter.docx').modified)";
    const was = await start.eval(at);
    await page.key('s', { ctrl: true });
    await start.until(`${at}.then((now) => now !== ${JSON.stringify(was)})`);
  };
  const share = async (start, name) => {
    await start.click(`${row(name)}.querySelector('[aria-haspopup]')`);
    await start.click("([...document.querySelectorAll('.on-menu button')].find((b) => b.textContent.startsWith('Share')))");
    await start.until("Boolean(document.querySelector('dialog .on-who'))");
  };

  test('sign in, share by a link, change it as the other, take it back, sign out, and find the copy', async () => {
    const [anna, ben, cara] = await Promise.all([browser.person(), browser.person(), browser.person()]);
    const [link] = (await ask('--config', file, '--invite', 'Anna')).match(/http:\/\/\S+/);
    const annas = await signIn(anna, 'anna', link);
    await annas.until("document.querySelector('.on-person')?.textContent === 'Anna Bell'");
    fs.copyFileSync(path.join(corpus, 'docx/letter.docx'), path.join(base, 'Letter.docx'));
    await annas.choose([path.join(base, 'Letter.docx')], () => annas.press('Add from this computer'));
    const hers = await open(anna, annas, 'Letter.docx');
    await write(hers, ', from Anna');
    await save(hers, annas);
    await hers.close();

    // Somebody nobody invited is told so by name, and has no way in.
    const caras = await signIn(cara, 'cara', `${server.at}/`);
    await caras.until(says('Cara Dunn, but this server is not open to you'));
    quiet(caras, /403/);

    await share(annas, 'Letter.docx');
    await annas.until(says('Nobody else'));
    await annas.eval("(document.querySelector('.on-invite select').value = 'edit')");
    await annas.press('Make a link', "document.querySelector('dialog')");
    const invitation = await annas.until("document.querySelector('.on-link-made:not([hidden]) input')?.value");
    await look(annas, 'link');
    assert.match(invitation, /\/join\/[\w-]{43}$/);

    const bens = await signIn(ben, 'ben', invitation);
    await bens.until(says('Anna Bell invites you'));
    assert.equal(await bens.eval("location.href.includes('/join/')"), false);
    await look(bens, 'invited');
    await bens.press('Accept');
    const his = await open(ben, bens, 'Letter.docx');
    await his.until(says('Bo Lindqvist, from Anna'));
    await write(his, ', and Ben');
    await save(his, annas);

    // The link was for one person.
    const late = await cara.page(invitation);
    await late.until(says('this server is not open to you'));

    await annas.press('Close', "document.querySelector('dialog')");
    await annas.until("!document.querySelector('dialog')");
    await share(annas, 'Letter.docx');
    await annas.until("document.querySelector('.on-who .on-name')?.textContent === 'Ben Carr'");
    await look(annas, 'who');
    // Ben still has it open, with something in it that is not saved.
    await write(his, ', not yet');
    await annas.press('Stop sharing');
    await annas.until(`document.querySelector('dialog .on-who').innerText.includes('Nobody else')`);
    await his.key('s', { ctrl: true });
    await his.until(`${BARS}.includes('You may no longer change Letter.docx')`);
    assert.ok(await his.eval(says('and Ben, not yet')));
    await look(his, 'taken-off');
    await annas.press('Close', "document.querySelector('dialog')");
    const read = await open(anna, annas, 'Letter.docx');
    await read.until(says('from Anna, and Ben'));
    assert.equal(await read.eval(says('not yet')), false);

    // Signed out here and at the provider, with the work still open.
    await bens.press('Sign out');
    await bens.click('#back');
    await bens.until("Boolean(document.querySelector('#ben'))");
    await his.until(`${BARS}.includes('You are signed out')`);
    await look(his, 'signed-out');
    await his.close();
    await bens.click('#ben');
    await bens.until(says('Open the copy'));
    await look(bens, 'copy');
    const copy = await ben.page(await bens.eval("[...document.querySelectorAll('a')].find((a) => a.textContent === 'Open the copy').href"));
    await copy.until(says('and Ben, not yet'));
    assert.equal(await bens.eval(`Boolean(${row('Letter.docx')})`) && await bens.eval(`${row('Letter.docx')}.querySelector('a.on-name') !== null`), false);
    // The other person's session was not touched by it.
    await write(read, ', still here');
    await save(read, annas);
    quiet(read);
    quiet(annas);
    quiet(copy);
  });
});
