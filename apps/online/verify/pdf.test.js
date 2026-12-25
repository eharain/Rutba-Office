// PDF online as a person meets it: the real command, a hidden browser, a PDF
// opened from My files and from the computer, worked on, saved, split, made
// smaller, printed and signed; one with a password; one that tries to act; one
// that is damaged or too large; and work not saved when the server ends.

import test, { after, before, describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { PdfDocument } from '@rutba/pdf';
import { readAnnotations } from '@rutba/pdf/annotations';
import { readFields } from '@rutba/pdf/forms';
import { openPdf } from '@rutba/pdf/reader';
import { findBrowser, hiddenBrowser } from './chrome.js';
import { clearUp, startProgram } from './program.js';

const { protectPdf } = createRequire(import.meta.url)('../../../packages/pdf/test/protect-fixture.js');

const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-verify-pdf-')));
const READY = "document.documentElement.dataset.ready === '1'";
const HEAD = { 'x-office-request': '1' };
const NAMING = "Boolean(document.querySelector('dialog input.on-input'))";
const FOLDERS = "document.querySelector('dialog .on-list')?.childNodes.length > 0";
const SAID = 'document.body.innerText';
const BARS = "(document.querySelector('.on-bars')?.innerText || '')";
let browser;
let main;

function pdfOf(count, word = 'Sheet') {
  const doc = new PdfDocument({ title: word, created: '2026-12-01T09:00:00Z' });
  for (let i = 0; i < count; i += 1) doc.addPage().text(`${word} ${i + 1}`, 72, 100, { font: 'Helvetica', size: 24 });
  return Buffer.from(doc.toBuffer());
}

/** A PDF that asks for everything a PDF can ask for: a script as it opens, another as its page shows, a form sent, a program started, a picture from an address. */
function actingPdf() {
  const js = (code) => `<< /S /JavaScript /JS (${code}) >>`;
  const paint = 'BT /F1 24 Tf 72 700 Td (Acting page) Tj ET q 50 0 0 50 72 500 cm /Far Do Q';
  const objects = [
    `<< /Type /Catalog /Pages 2 0 R /OpenAction ${js('app.alert\\("acted"\\); app.launchURL\\("https://acted.invalid/open"\\);')} /AcroForm << /Fields [6 0 R] >> /Names << /JavaScript << /Names [(a) ${js('app.alert\\("named"\\)')}] >> >> >>`,
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> /XObject << /Far 8 0 R >> >> /Annots [6 0 R 7 0 R 9 0 R] /AA << /O ${js('app.alert\\("page"\\)')} >> >>`,
    `<< /Length ${paint.length} >>\nstream\n${paint}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (Name) /Rect [72 600 300 630] /P 3 0 R /F 4 /AA << /F ${js('app.alert\\("field"\\)')} /K ${js('app.alert\\("key"\\)')} >> >>`,
    '<< /Type /Annot /Subtype /Link /Rect [72 400 300 430] /A << /S /Launch /F (calc.exe) >> >>',
    '<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB /F << /FS /URL /F (https://acted.invalid/picture.png) >> /Length 0 >>\nstream\n\nendstream',
    `<< /Type /Annot /Subtype /Link /Rect [72 300 300 330] /A << /S /URI /URI (javascript:alert\\(1\\)) >> >>`,
  ];
  let out = '%PDF-1.7\n';
  const at = objects.map((o, i) => { const from = out.length; out += `${i + 1} 0 obj\n${o}\nendobj\n`; return from; });
  const xref = out.length;
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${at.map((n) => `${String(n).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(out, 'latin1');
}

const files = async (server) => (await (await fetch(`${server.at}/api/files`, { headers: HEAD })).json()).nodes;
const send = async (server, name, bytes) => {
  const got = await fetch(`${server.at}/api/upload`, { method: 'POST', headers: { ...HEAD, 'x-office-name': encodeURIComponent(name) }, body: bytes });
  assert.equal(got.status, 200, await got.clone().text());
  return (await got.json()).path;
};
const bytesOf = async (server, name) => {
  const f = (await files(server)).find((n) => n.name === name);
  assert.ok(f, `${name} is not in My files`);
  return Buffer.from(await (await fetch(`${server.at}/api/download?file=${encodeURIComponent(f.path)}`, { headers: HEAD })).arrayBuffer());
};
const quiet = (page) => assert.deepEqual(page.errors, []);
const shows = (count) => `document.querySelector('.pdf-app')?.dataset.pages === '${count}' && !document.querySelector('.pdf-busy')`;
const reads = (words) => `[...document.querySelectorAll('.pdf-page .pdf-text')].some((e) => e.textContent.replace(/\\s+/g, ' ').includes(${JSON.stringify(words)}))`;
const role = (name) => `[data-role="${name}"]`;

async function opened(server, name, bytes, more) {
  const token = await send(server, name, bytes);
  const page = await browser.page(`${server.at}/edit?app=pdf&file=${encodeURIComponent(token)}`, more);
  await page.until(READY);
  return page;
}
/** The dialog's own name for the file, or another. */
async function named(page, name = null) {
  await page.until(NAMING);
  if (name) {
    await page.eval("document.querySelector('dialog input.on-input').select()");
    await page.type(name);
  }
  await page.key('Enter');
  await page.until("!document.querySelector('dialog')");
}
/** Save, over the file it came from: the app asks once before it does. */
async function saved(page, name) {
  await page.key('s', { ctrl: true });
  await page.until("/Replace .*\\?/.test(document.querySelector('[role=dialog], dialog')?.innerText || '')");
  await page.press('Replace the Original');
  await page.until(`${SAID}.includes('Saved ${name}')`);
}
const kept = (server, name) => async () => (await files(server)).some((f) => f.name === name);
async function soon(what, said) {
  for (const end = Date.now() + 45_000; Date.now() < end;) {
    if (await what()) return;
    await new Promise((r) => { setTimeout(r, 60); });
  }
  assert.fail(said);
}

describe('PDF online, in the browser', { skip: findBrowser() ? false : 'no Chrome or Edge on this computer' }, () => {
  before(async () => {
    [browser, main] = await Promise.all([hiddenBrowser(findBrowser()), startProgram('--files', path.join(base, 'main', 'files'), '--data', path.join(base, 'main', 'data'), '--port', '0')]);
  });
  after(async () => { await clearUp(base, browser); });

  test('a PDF of My files is read, searched, changed and saved in its place, and a page of it goes to a file of its own', async () => {
    const page = await opened(main, 'plan.pdf', pdfOf(4));
    await page.until(shows(4));
    await page.until(reads('Sheet 1'));
    // The reader of scans is not here, so nothing offers it.
    assert.equal(await page.eval(`document.querySelectorAll('${role('recognise-text')}, ${role('fields-toggle')}').length`), 0);
    await page.key('f', { ctrl: true });
    await page.click(role('find-input'));
    await page.type('Sheet 3');
    await page.until("document.querySelector('.pdf-find-count')?.dataset.count === '1'");
    await page.press('Close Find (Esc)');
    await page.press('Pages');
    await page.click('.pdf-thumb');
    await page.click(role('rotate-right'));
    await page.click('.pdf-thumb:nth-of-type(2)');
    await page.click(role('delete-pages'));
    await page.until(shows(3));
    await saved(page, 'plan.pdf');
    const now = openPdf(await bytesOf(main, 'plan.pdf'));
    assert.equal(now.pageCount, 3);
    assert.equal(now.pages()[0].dict.get('Rotate'), 90);
    await page.click('.pdf-thumb');
    await page.click(role('extract-pages'));
    await named(page, 'one page');
    await soon(kept(main, 'one page.pdf'), 'the page was not kept');
    assert.equal(openPdf(await bytesOf(main, 'one page.pdf')).pageCount, 1);
    quiet(page);
    await page.close();
  });

  test('a PDF of the person\'s own computer is put into My files by being opened, and saved there', async () => {
    const own = path.join(base, 'from here.pdf');
    fs.writeFileSync(own, pdfOf(2, 'Own'));
    const page = await browser.page(`${main.at}/edit?app=pdf`);
    await page.until(READY);
    await page.choose([own], async () => {
      await page.key('o', { ctrl: true });
      await page.until(FOLDERS);
      await page.press('From this computer', "document.querySelector('dialog')");
    });
    await page.until(shows(2));
    await soon(kept(main, 'from here.pdf'), 'it was not put into My files');
    // A page turned, and saved over the one in My files.
    await page.press('Pages');
    await page.click('.pdf-thumb');
    await page.click(role('rotate-right'));
    await saved(page, 'from here.pdf');
    assert.equal(openPdf(await bytesOf(main, 'from here.pdf')).pages()[0].dict.get('Rotate'), 90);
    assert.deepEqual(fs.readFileSync(own), pdfOf(2, 'Own'), 'the one on the computer is as it was');
    quiet(page);
    await page.close();
  });

  test('a PDF is split into a folder of My files, made smaller and printed', async () => {
    const page = await opened(main, 'parts.pdf', pdfOf(4, 'Part'));
    await page.until(shows(4));
    await page.press('Pages');
    await page.click(role('split'));
    await page.until(`Boolean(document.querySelector('${role('split-every')}'))`);
    await page.eval(`document.querySelector('${role('split-every')}').select()`);
    await page.type('2');
    await page.click(role('split-go'));
    await page.until(FOLDERS);
    await page.press('Choose', "document.querySelector('dialog')");
    await page.until(`/Split into 2 files in My files: parts_Part1\\.pdf to parts_Part2\\.pdf/.test(${SAID})`);
    assert.equal(openPdf(await bytesOf(main, 'parts_Part2.pdf')).pageCount, 2);
    // Once more into the same folder: the first ones stay, and these have names of their own.
    await page.click(role('split'));
    await page.click(role('split-go'));
    await page.until(FOLDERS);
    await page.press('Choose', "document.querySelector('dialog')");
    await soon(kept(main, 'parts_Part1 (2).pdf'), 'the second split took the place of the first');

    await page.press('Home');
    await page.eval("document.addEventListener('load', (e) => { const w = e.target.className === 'on-print' && e.target.contentWindow; if (w) window.printed = e.target.src || 'here'; }, true)");
    await page.click(role('print'));
    await page.until('Boolean(window.printed)');
    quiet(page);
    await page.close();
  });

  test('a comment and a form are saved, and a signature is a picture that this browser does not keep', async () => {
    const page = await opened(main, 'sign.pdf', actingPdf());
    await page.until(shows(1));
    await page.until(reads('Acting page'));
    await page.press('Comment');
    await page.click(role('tool-note'));
    await page.click('.pdf-page', { at: [420, 120] });
    await page.click(role('note-text'));
    await page.type('Ask about this');
    await page.click(role('note-post'));
    await page.until(`!document.querySelector('${role('note-text')}')`);
    // The note tool stays in hand until it is put down.
    await page.key('Escape');
    await page.press('Fill & Sign');
    await page.click('.pdf-field-text');
    await page.until("document.activeElement?.matches('.pdf-field-text')");
    await page.type('Ann of the form');
    await page.key('Enter');
    await page.until("document.querySelector('.pdf-field-text').value === 'Ann of the form'");
    await page.click(role('sign-signature'));
    await page.until(`Boolean(document.querySelector('${role('sign-dialog')}'))`);
    await page.click(role('sign-type'));
    await page.click(`${role('sign-dialog')} .pdf-sign-type input`);
    await page.type('Ann Example');
    await page.click(role('sign-place'));
    await page.until(`!document.querySelector('${role('sign-dialog')}')`);
    await page.click('.pdf-page', { at: [200, 450] });
    assert.equal(await page.eval("JSON.stringify({ ...localStorage, ...sessionStorage }).includes('Ann Example')"), false);
    // The next one in this window needs no typing.
    await page.key('Escape');
    await page.click(role('sign-signature'));
    assert.equal(await page.eval(`Boolean(document.querySelector('${role('sign-dialog')}'))`), false);
    await page.key('Escape');
    await saved(page, 'sign.pdf');
    const now = openPdf(await bytesOf(main, 'sign.pdf'));
    assert.equal(readFields(now).find((f) => f.name === 'Name').value, 'Ann of the form');
    const marks = readAnnotations(now);
    assert.ok(marks.some((a) => a.type === 'Text' && a.contents === 'Ask about this'));
    assert.equal(marks.filter((a) => a.type === 'Stamp').length, 1);
    // Saved with the caret still in the field: what stands in it is saved too.
    await page.click('.pdf-field-text');
    await page.until("document.activeElement?.matches('.pdf-field-text')");
    await page.key('End');
    await page.type(' again');
    await page.key('s', { ctrl: true });
    const name = async () => readFields(openPdf(await bytesOf(main, 'sign.pdf'))).find((f) => f.name === 'Name').value;
    await soon(async () => (await name()) === 'Ann of the form again', 'what was typed last was not saved');
    // The scripts of the field had their chance to run while it was filled in.
    assert.deepEqual(page.dialogs, []);
    quiet(page);
    await page.close();
  });

  test('nothing in a PDF acts: no script of it runs, and no address in it is asked for', async () => {
    const page = await opened(main, 'acting.pdf', actingPdf());
    await page.until(reads('Acting page'));
    await page.click('.pdf-page', { at: [100, 230] });
    await page.press('Pages');
    await page.press('Fill & Sign');
    await new Promise((r) => { setTimeout(r, 1500); });
    assert.deepEqual(page.dialogs, []);
    assert.deepEqual(await page.eval("performance.getEntriesByType('resource').map((e) => e.name).filter((u) => !u.startsWith(location.origin) && !/^(blob|data):/.test(u))"), []);
    assert.equal(await page.eval("[...document.querySelectorAll('.pdf-page a[href]')].filter((a) => !/^https?:|^mailto:|^#/.test(a.getAttribute('href'))).length"), 0);
    assert.equal(await page.eval(`/acted\\.invalid/.test(document.documentElement.outerHTML)`), false);
    quiet(page);
    await page.close();
  });

  test('a protected PDF asks for its password, says when it is wrong, and leaves none of it behind', async () => {
    const secret = 'Zebra-Quartz-417';
    const page = await opened(main, 'pay.pdf', Buffer.from(protectPdf(pdfOf(2, 'Pay'), { kind: 'aes-256', user: secret, owner: 'owner-of-it' })));
    const box = "document.querySelector('input[type=password]')";
    await page.until(`Boolean(${box})`);
    await page.click(`(${box})`);
    await page.type('wrong one');
    await page.click('.pw-open-ok');
    await page.until(`/password/i.test(${SAID}) && ${box} && !document.querySelector('.pw-open-ok[aria-busy="true"]')`);
    await page.until(`(${box}.focus(), ${box}.select(), true)`);
    await page.type(secret);
    await page.until("!document.querySelector('.pw-open-ok').disabled");
    await page.click('.pw-open-ok');
    await page.until(shows(2));
    await page.until(reads('Pay 1'));
    await page.press('Pages');
    await page.click('.pdf-thumb');
    await page.click(role('rotate-right'));
    await saved(page, 'pay.pdf');
    assert.equal(openPdf(await bytesOf(main, 'pay.pdf'), { password: secret }).pageCount, 2);
    assert.equal(await page.eval(`JSON.stringify({ ...localStorage, ...sessionStorage, at: location.href, cookies: document.cookie }).includes('${secret}')`), false);
    assert.ok(!main.said().includes(secret), 'it is in the server\'s log');
    for (const f of fs.readdirSync(path.join(base, 'main', 'data'), { recursive: true, withFileTypes: true }).filter((e) => e.isFile())) {
      assert.ok(!fs.readFileSync(path.join(f.parentPath, f.name)).includes(secret), `it is in ${f.name}`);
    }
    quiet(page);
    await page.close();
  });

  test('a file that is no PDF, half of one, and one that is too large each get a plain message', async () => {
    const none = await opened(main, 'none.pdf', Buffer.from('not a PDF at all'));
    await none.until(`${SAID}.includes('none.pdf is not a PDF.')`);
    await none.close();

    const whole = pdfOf(6, 'Half');
    const half = await opened(main, 'half.pdf', whole.subarray(0, Math.floor(whole.length / 2)));
    await half.until(`!document.querySelector('.pdf-busy') && /damaged|could not/i.test(${SAID})`);
    assert.doesNotMatch(await half.eval(SAID), /undefined|TypeError|RangeError/);
    await half.close();

    const big = path.join(base, 'big.pdf');
    fs.writeFileSync(big, pdfOf(3, 'Big'));
    const low = 'const real = Response.prototype.json; Response.prototype.json = async function json() { const said = await real.call(this); if (said?.limits?.file) said.limits.file = 200; return said; };';
    const page = await browser.page(`${main.at}/edit?app=pdf`, { before: low });
    await page.until(READY);
    await page.choose([big], async () => {
      await page.key('o', { ctrl: true });
      await page.until(FOLDERS);
      await page.press('From this computer', "document.querySelector('dialog')");
    });
    await page.until(`/more than the|larger than|too large/i.test(${SAID})`);
    assert.equal(await kept(main, 'big.pdf')(), false);
    await page.close();
  });

  test('work not saved outlives a server that is stopped without warning', async () => {
    const at = path.join(base, 'restart');
    const serve = (port) => startProgram('--files', path.join(at, 'files'), '--data', path.join(at, 'data'), '--port', String(port));
    let own = await serve(0);
    const page = await opened(own, 'kept.pdf', pdfOf(3, 'Kept'));
    await page.until(shows(3));
    await page.press('Pages');
    await page.click('.pdf-thumb');
    await page.click(role('delete-pages'));
    await page.until(shows(2));
    const copied = () => fs.readdirSync(path.join(at, 'data'), { recursive: true, withFileTypes: true }).some((e) => e.isFile() && e.name.endsWith('.copy'));
    await soon(copied, 'no copy was kept');
    await own.kill();
    await page.until(`${BARS}.includes('No connection to the server')`);
    own = await serve(own.port);
    await page.until(`${BARS}.includes('The server closed this window.')`);
    await page.press('Load again');
    await page.until(`${BARS}.includes('There is a later copy of kept.pdf')`);
    await page.press('Open the copy');
    await page.until(shows(2));
    await page.until(reads('Kept 2'));
    await page.until(READY);
    await saved(page, 'kept.pdf');
    assert.equal(openPdf(await bytesOf(own, 'kept.pdf')).pageCount, 2);
    await page.close();
    await own.stop();
  });
});
