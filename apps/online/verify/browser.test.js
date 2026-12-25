// The online version as a person meets it: the real command, a hidden browser,
// real files opened, changed, saved and opened again.
//
//   npm run verify:online      builds both parts, then runs this
//
// Each test has its own documents and its own tabs, so they run side by side.
// The one that stops the server has a server to itself.

import test, { after, before, describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readZip } from '@rutba/ooxml';
import { findBrowser, hiddenBrowser } from './chrome.js';
import { clearUp, startProgram } from './program.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const corpus = path.resolve(here, '..', '..', '..', 'tests', 'corpus-public');
const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-verify-')));
const picture = path.join(base, 'red dot.png');
let browser;
let main;

/** The command, as `npm run online` starts it. */
async function serve(name, files, { port = 0 } = {}) {
  const program = await startProgram('--files', path.join(base, name, 'files'), '--data', path.join(base, name, 'data'), '--port', String(port));
  await fill(program.at, files);
  return program;
}
/** Files from the corpus, sent up as a person's own are. */
async function fill(at, files) {
  for (const [to, from] of Object.entries(files)) {
    const res = await fetch(`${at}/api/upload`, { method: 'POST', body: fs.readFileSync(path.join(corpus, from)), headers: { 'x-office-request': '1', 'x-office-name': to, 'content-type': 'application/octet-stream' } });
    assert.equal(res.status, 200, await res.clone().text());
  }
}

/** A file made here, sent up the same way. */
async function send(server, name, bytes) {
  const res = await fetch(`${server.at}/api/upload`, { method: 'POST', body: bytes, headers: { 'x-office-request': '1', 'x-office-name': name, 'content-type': 'application/octet-stream' } });
  assert.equal(res.status, 200, await res.clone().text());
}
/** An uncompressed TIFF of one grey, which no browser here draws by itself. */
function tiff(width, height) {
  const tags = [[256, 3, width], [257, 3, height], [258, 3, 8], [259, 3, 1], [262, 3, 1], [273, 4, 122], [277, 3, 1], [278, 3, height], [279, 4, width * height]];
  const head = Buffer.alloc(122);
  head.write('II*\0', 0, 'latin1');
  head.writeUInt32LE(8, 4);
  head.writeUInt16LE(tags.length, 8);
  tags.forEach(([tag, type, value], i) => {
    const at = 10 + i * 12;
    head.writeUInt16LE(tag, at);
    head.writeUInt16LE(type, at + 2);
    head.writeUInt32LE(1, at + 4);
    if (type === 3) head.writeUInt16LE(value, at + 8); else head.writeUInt32LE(value, at + 8);
  });
  return Buffer.concat([head, Buffer.alloc(width * height, 0x60)]);
}
/** Image has a picture on its stage. */
const STAGE = "Boolean(document.querySelector('[data-role=\"zoom\"]'))";

const listed = async (server, name) => {
  const said = await (await fetch(`${server.at}/api/files?q=${encodeURIComponent(name)}`, { headers: { 'x-office-request': '1' } })).json();
  return said.nodes.find((f) => f.name === name);
};
/** A file as it is in the drive now. */
const bytesOf = async (server, name) => {
  const f = await listed(server, name);
  assert.ok(f, `${name} is not listed`);
  const res = await fetch(`${server.at}/api/download?file=${encodeURIComponent(f.path)}`, { headers: { 'x-office-request': '1' } });
  assert.equal(res.status, 200);
  return Buffer.from(await res.arrayBuffer());
};
const READY = "document.documentElement.dataset.ready === '1'";
async function openFile(server, name, words, more, where = browser) {
  const f = await listed(server, name);
  assert.ok(f, `${name} is not listed`);
  const page = await where.page(`${server.at}/edit?app=${f.app}&file=${encodeURIComponent(f.path)}`, more);
  await page.until(READY);
  await page.until(`document.body.innerText.includes(${JSON.stringify(words)})`);
  return page;
}
const paragraph = (words) => `([...document.querySelectorAll('[data-block]')].filter((e) => e.textContent.trim().startsWith(${JSON.stringify(words)})).pop())`;
const cell = (ref) => `(document.querySelector('.sh-cell[data-ref="${ref}"]'))`;
const BARS = "(document.querySelector('.on-bars')?.innerText || '')";
const partsOf = async (server, name) => new Map(readZip(await bytesOf(server, name)).entries.map((e) => [e.name, e.data.toString('utf8')]));
const savedAt = async (server, name) => (await listed(server, name)).modified;
const saved = async (server, name, was, page) => {
  const end = Date.now() + 15000;
  while (await savedAt(server, name) === was) {
    if (Date.now() > end) assert.fail(`${name} was not saved: ${await page.eval("[document.title, document.activeElement.outerHTML.slice(0, 200), document.querySelector('dialog')?.innerText, document.querySelector('.on-bars')?.innerText].join(' | ')")} ${page.errors.join(' | ')}`);
    await new Promise((r) => { setTimeout(r, 50); });
  }
};
/** What a page may say to its console here and still be well: the browser's own note of a line cut on purpose. */
const quiet = (page, allowed = /^$/) => assert.deepEqual(page.errors.filter((e) => !allowed.test(e)), []);

const exe = findBrowser();
describe('in a browser', { concurrency: 4, skip: exe ? false : 'there is no Chrome or Edge on this computer' }, () => {
  before(async () => {
    fs.writeFileSync(picture, Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAEklEQVR4nGP4z8CAB+GTG8HSALfKY52fTcuYAAAAAElFTkSuQmCC', 'base64'));
    [browser, main] = await Promise.all([hiddenBrowser(exe), serve('main', {
      'letter.docx': 'docx/letter.docx', 'typing.docx': 'docx/letter.docx', 'late.docx': 'docx/letter.docx', 'line.docx': 'docx/letter.docx', 'pictures.docx': 'docx/letter.docx', 'holder.docx': 'docx/letter.docx',
      'found.docx': 'docx/letter.docx', 'budget.xlsx': 'xlsx/budget.xlsx', 'cells.xlsx': 'xlsx/budget.xlsx', 'found.xlsx': 'xlsx/budget.xlsx',
      'deck.pptx': 'pptx/office-showcase.pptx', 'show.pptx': 'pptx/office-showcase.pptx', 'holder.pptx': 'pptx/office-showcase.pptx', 'figures.xlsx': 'xlsx/budget.xlsx',
    })]);
  });
  after(async () => {
    await clearUp(base, browser);
  });

  test('a letter is opened, changed, saved and opened again, and nothing else in it changes', async () => {
    const then = await partsOf(main, 'letter.docx');
    const was = await savedAt(main, 'letter.docx');
    const page = await openFile(main, 'letter.docx', 'Bo Lindqvist');
    await page.click(paragraph('Bo Lindqvist'));
    await page.key('End');
    await page.type(', Director');
    await page.until("document.body.innerText.includes('Bo Lindqvist, Director')");
    await page.key('s', { ctrl: true });
    await saved(main, 'letter.docx', was, page);
    const now = await partsOf(main, 'letter.docx');
    assert.deepEqual([...now.keys()].sort(), [...then.keys()].sort());
    const changed = [...now].filter(([name, text]) => text !== then.get(name)).map(([name]) => name);
    assert.ok(changed.includes('word/document.xml'));
    assert.deepEqual(changed.filter((name) => !/^(word\/document\.xml|docProps\/(core|app)\.xml)$/.test(name)), []);
    const words = (xml) => [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((t) => t[1]).join(''));
    assert.deepEqual(words(now.get('word/document.xml')), words(then.get('word/document.xml')).map((p) => (p === 'Bo Lindqvist' ? 'Bo Lindqvist, Director' : p)));
    quiet(page);
    await page.close();
    const again = await openFile(main, 'letter.docx', 'Bo Lindqvist, Director');
    quiet(again);
    await again.close();
  });

  test('a workbook is opened, changed, worked out, saved and opened again', async () => {
    const then = await partsOf(main, 'budget.xlsx');
    const was = await savedAt(main, 'budget.xlsx');
    const page = await openFile(main, 'budget.xlsx', 'Salaries');
    const total = await page.eval(`${cell('B5')}.textContent`);
    await page.click(cell('B2'));
    await page.key('Delete');
    await page.until(`${cell('B2')}.textContent.trim() === ''`);
    // Two values one after the other, as fast as keys can come.
    for (const value of ['1500', '8500']) {
      await page.keys(value);
      await page.key('Enter');
    }
    await page.until(`/1,?500/.test(${cell('B2')}.textContent) && /8,?500/.test(${cell('B3')}.textContent)`);
    await page.until(`${cell('B5')}.textContent !== ${JSON.stringify(total)}`);
    const sum = await page.eval(`${cell('B5')}.textContent`);
    assert.match(sum.replace(/,/g, ''), /10310\.25/);
    await page.key('s', { ctrl: true });
    await saved(main, 'budget.xlsx', was, page);
    const now = await partsOf(main, 'budget.xlsx');
    assert.deepEqual([...now.keys()].sort(), [...then.keys()].sort());
    assert.match(now.get('xl/worksheets/sheet1.xml'), /<c r="B2"[^>]*><v>1500<\/v>/);
    assert.match(now.get('xl/worksheets/sheet1.xml'), /<c r="B3"[^>]*><v>8500<\/v>/);
    quiet(page);
    await page.close();
    const again = await openFile(main, 'budget.xlsx', 'Salaries');
    await again.until(`${cell('B5')}.textContent === ${JSON.stringify(sum)}`);
    quiet(again);
    await again.close();
  });

  test('letters typed one after another land in order, also while the line is down', async () => {
    const page = await openFile(main, 'typing.docx', 'Bo Lindqvist');
    await page.click(paragraph('Bo Lindqvist'));
    await page.key('End');
    for (const letter of ', one two') await page.type(letter);
    await page.until("document.body.innerText.includes('Bo Lindqvist, one two')");
    await page.offline(true);
    for (const letter of ' three') await page.type(letter);
    await page.until(`${BARS}.includes('No connection to the server')`);
    await page.offline(false);
    await page.until("document.body.innerText.includes('Bo Lindqvist, one two three')");
    await page.until(`!${BARS}.includes('No connection')`);
    quiet(page, /ERR_INTERNET_DISCONNECTED/);
    await page.close();
  });

  test('an answer that comes late does not put older words over newer ones', async () => {
    // Each call has a connection of its own, so the answer to one letter can come after the answer to the next.
    const held = (word) => `(() => { const real = window.fetch; let n = 0; window.fetch = async (at, how) => { const res = await real(at, how); if (String(at).includes('${word}') && (n += 1) === 2) await new Promise((r) => { setTimeout(r, 1500); }); return res; }; })()`;
    const page = await openFile(main, 'late.docx', 'Bo Lindqvist');
    await page.click(paragraph('Bo Lindqvist'));
    await page.key('End');
    await page.eval(held('doc/apply'));
    for (const letter of ', one') await page.type(letter);
    await page.until("document.body.innerText.includes('Bo Lindqvist, one')");
    await new Promise((r) => { setTimeout(r, 2500); });
    assert.ok(await page.eval("document.body.innerText.includes('Bo Lindqvist, one')"), 'the letters typed last are no longer shown');
    await page.type('!');
    await page.until("document.body.innerText.includes('Bo Lindqvist, one!')");
    quiet(page);
    await page.close();
  });

  test('a new document is saved under a name, saved as another, and found on the page of files', async () => {
    const page = await browser.page(`${main.at}/edit?app=word`);
    await page.until(READY);
    await page.click('[contenteditable=true]');
    await page.type('A new page');
    await page.until("document.body.innerText.includes('A new page')");
    for (const [name, shift] of [['Fresh', false], ['Fresher', true]]) {
      await page.key('s', { ctrl: true, shift });
      await page.until("Boolean(document.querySelector('dialog input'))");
      await page.eval("document.querySelector('dialog input').select()");
      await page.type(name);
      await page.key('Enter');
      await page.until(`document.title.startsWith('${name}.docx') && decodeURIComponent(location.search).includes('/${name}.docx')`);
    }
    assert.match((await partsOf(main, 'Fresher.docx')).get('word/document.xml'), /A new page/);
    const start = await browser.page(`${main.at}/`);
    await start.until("[...document.querySelectorAll('.on-files .on-name')].filter((e) => e.textContent.startsWith('Fresh')).length === 2");
    assert.ok(await start.eval("Boolean(document.querySelector('a[href=\"source\"]'))"));
    // Files are added from this computer, and what no app here opens is refused by name.
    fs.copyFileSync(path.join(corpus, 'docx/multilingual.docx'), path.join(base, 'From here.docx'));
    fs.writeFileSync(path.join(base, 'not ours.exe'), 'MZ');
    await start.choose([path.join(base, 'From here.docx'), picture, path.join(base, 'not ours.exe')], () => start.press('Add from this computer'));
    await start.until("document.body.innerText.includes('From here.docx')");
    await start.until("[...document.querySelectorAll('.on-files .on-name')].some((e) => e.textContent.startsWith('red dot.png'))");
    await start.until(`${BARS}.includes('not ours.exe')`);
    assert.equal(await start.eval(`${BARS}.includes('red dot.png')`), false, 'Image opens a picture, so it is not refused');
    // The name saved over has its earlier version.
    await page.type('!');
    await page.until("document.body.innerText.includes('!')");
    await page.key('s', { ctrl: true });
    await start.until("fetch('api/files?q=Fresher', { headers: { 'X-Office-Request': '1' } }).then((r) => r.json()).then((f) => fetch('api/versions?file=' + encodeURIComponent(f.nodes[0].path), { headers: { 'X-Office-Request': '1' } })).then((r) => r.json()).then((v) => v.versions.length === 2)");
    await start.click("([...document.querySelectorAll('.on-row')].find((r) => r.textContent.includes('Fresher')).querySelector('button'))");
    await start.until("document.querySelectorAll('dialog .on-row').length === 2");
    quiet(page);
    quiet(start, /415|400/);
    await Promise.all([page.close(), start.close()]);
  });

  test('a new workbook is filled in, undone and redone, saved, and listed among the recent files', async () => {
    const page = await browser.page(`${main.at}/edit?app=sheets`);
    await page.until(READY);
    await page.until("Boolean(document.querySelector('.sh-cell, .sh-grid'))");
    await page.keys('40');
    await page.key('Enter');
    await page.keys('=A1+2');
    await page.key('Enter');
    await page.until(`${cell('A2')}?.textContent === '42'`);
    await page.key('z', { ctrl: true });
    await page.until(`!${cell('A2')}?.textContent`);
    await page.key('y', { ctrl: true });
    await page.until(`${cell('A2')}?.textContent === '42'`);
    await page.key('s', { ctrl: true });
    await page.until("Boolean(document.querySelector('dialog input'))");
    await page.eval("document.querySelector('dialog input').select()");
    await page.type('Sums');
    await page.key('Enter');
    await page.until("document.title.startsWith('Sums.xlsx')");
    assert.match([...await partsOf(main, 'Sums.xlsx')].find(([n]) => /worksheets\/sheet1\.xml$/.test(n))[1], /<f>A1\+2<\/f><v>42<\/v>/);
    const recent = await browser.page(`${main.at}/edit?app=sheets&start=1`);
    await recent.until("document.body.innerText.includes('Sums')");
    quiet(page);
    quiet(recent);
    await Promise.all([page.close(), recent.close()]);
  });

  test('a presentation is opened, changed, saved and opened again', async () => {
    const then = await partsOf(main, 'deck.pptx');
    const was = await savedAt(main, 'deck.pptx');
    const page = await openFile(main, 'deck.pptx', 'The Rutba Office showcase');
    const shape = "([...document.querySelectorAll('.sl-slide [data-shape]')].find((e) => e.tagName !== 'g' && /showcase/.test(document.querySelector('.sl-svg g[data-shape=\"' + e.dataset.shape + '\"]')?.textContent || '')))";
    await page.click(shape, { count: 2 });
    await page.until("document.activeElement.isContentEditable || document.activeElement.tagName === 'TEXTAREA'");
    await page.key('End', { ctrl: true });
    await page.type(' online');
    await page.key('Escape');
    await page.until("/showcase online/.test(document.querySelector('.sl-svg').textContent)");
    await page.key('s', { ctrl: true });
    await saved(main, 'deck.pptx', was, page);
    const now = await partsOf(main, 'deck.pptx');
    assert.deepEqual([...now.keys()].sort(), [...then.keys()].sort());
    assert.match(now.get('ppt/slides/slide1.xml'), /showcase online/);
    for (const [name, text] of now) if (/^ppt\/(slides|slideLayouts|slideMasters|theme)\//.test(name) && name !== 'ppt/slides/slide1.xml') assert.equal(text, then.get(name), name);
    quiet(page);
    await page.close();
    const again = await openFile(main, 'deck.pptx', 'The Rutba Office showcase online');
    quiet(again);
    await again.close();
  });

  test('a show runs in the tab and ends with Escape, also when the browser keeps the key', async () => {
    // Full screen is given to the tab in front and to no other, and the other checks here open tabs at the same time.
    const own = await hiddenBrowser(exe);
    try {
      const page = await openFile(main, 'show.pptx', 'The Rutba Office showcase', undefined, own);
      await page.eval('window.samePage = true');
      const running = "Boolean(document.querySelector('.sl-present'))";
      await page.key('F5');
      await page.until(`${running} && Boolean(document.fullscreenElement)`);
      await page.until("/Rutba Office showcase/.test(document.querySelector('.sl-present').textContent)");
      await page.key('ArrowRight');
      await page.until("/First point/.test(document.querySelector('.sl-present').textContent)");
      await page.key('Escape');
      await page.until(`!${running} && !document.fullscreenElement`);
      // Full screen ended by the browser itself: no key comes to the page, and the show ends all the same. So it does
      // when the show was begun again as soon as the one before had ended, which the browser may tell as one change.
      for (let i = 0; i < 4; i += 1) {
        await page.key('F5');
        await page.until(`${running} && Boolean(document.fullscreenElement)`);
        await page.eval('document.exitFullscreen()');
        await page.until(`!${running} && !document.fullscreenElement`);
        await page.key('F5');
        await page.until(running);
        await page.key('Escape');
        await page.until(`!${running} && !document.fullscreenElement`);
      }
      assert.equal(await page.eval('window.samePage'), true, 'F5 starts the show and does not load the page again');
      quiet(page);
    } finally { await own.close(); }
  });

  test('a picture goes in, comes out with Undo, and the letter leaves as a PDF', async () => {
    const page = await openFile(main, 'pictures.docx', 'Bo Lindqvist');
    await page.click(paragraph('Bo Lindqvist'));
    await page.key('End');
    const there = await page.eval("document.querySelectorAll('[contenteditable] img').length");
    await page.press('Insert');
    await page.press('Pictures');
    await page.choose([picture], () => page.press('From this computer', "document.querySelector('dialog')"));
    await page.until(`[...document.querySelectorAll('[contenteditable] img')].filter((i) => i.naturalWidth === 10).length === ${there + 1}`);
    await page.click(paragraph('Bo Lindqvist'));
    await page.key('z', { ctrl: true });
    await page.until(`document.querySelectorAll('[contenteditable] img').length === ${there}`);
    await page.press('Rutba Office');
    await page.press('Export as PDF…');
    await page.until("Boolean(document.querySelector('dialog input'))");
    await page.key('Enter');
    await page.until(`${BARS}.includes('pictures.pdf is in My files.') && Boolean(document.querySelector('.on-bars a[download]'))`);
    assert.equal((await bytesOf(main, 'pictures.pdf')).subarray(0, 5).toString(), '%PDF-');
    quiet(page);
    await page.close();
  });

  test('a picture is opened, turned, exported, kept with its layers and printed, in the page', async () => {
    await send(main, 'dot.png', fs.readFileSync(picture));
    // What the print window would be given, in place of the window itself. It is set in the page alone: the frame it prints runs no script.
    const standIn = "document.addEventListener('load', (e) => { const w = e.target.className === 'on-print' && e.target.contentWindow; if (w) w.print = () => { window.printed = [...w.document.querySelectorAll('section.sheet img')].map((i) => i.naturalWidth); }; }, true);";
    const page = await openFile(main, 'dot.png', 'dot.png');
    await page.eval(standIn);
    await page.until(STAGE);
    await page.press('Right');
    await page.until('/1 edit/.test(document.body.innerText)');
    await page.press('Export');
    await page.press('Export…');
    await page.until("Boolean(document.querySelector('dialog input'))");
    await page.key('Enter');
    await page.until(`Boolean(document.querySelector('.on-bars a[download]'))`);
    const out = (await (await fetch(`${main.at}/api/files?q=dot`, { headers: { 'x-office-request': '1' } })).json()).nodes.map((f) => f.name).filter((n) => n !== 'dot.png' && n !== 'red dot.png');
    assert.equal(out.length, 1, 'the export is a file of its own');
    assert.equal((await bytesOf(main, out[0])).subarray(1, 4).toString(), 'PNG');
    assert.deepEqual(await bytesOf(main, 'dot.png'), fs.readFileSync(picture), 'the picture itself is as it was');

    await page.press('Home');
    await page.click('[data-role="save-project"]');
    await page.until("Boolean(document.querySelector('dialog input'))");
    await page.key('Enter');
    await page.until("/\\.rimg/.test(decodeURIComponent(location.href)) && !document.querySelector('dialog')");
    const [project] = readZip(await bytesOf(main, 'dot.rimg')).entries;
    assert.ok(project, 'the project is a file with something in it');

    await page.click('[data-role="print"]');
    await page.until("/1 page/.test(document.querySelector('[role=\"dialog\"], dialog')?.innerText)");
    await page.click("([...document.querySelectorAll('[role=\"dialog\"] button, dialog button')].filter((b) => b.textContent.trim() === 'Print' && !b.disabled).pop())");
    await page.until('window.printed?.length === 1 && window.printed[0] > 0');
    quiet(page);
    await page.close();

    const again = await openFile(main, 'dot.rimg', 'dot.rimg');
    await again.until('/1 layer/.test(document.body.innerText)');
    quiet(again);
    await again.close();
  });

  test('a picture the browser does not draw, and one from the computer, open in Image', async () => {
    await send(main, 'scan.tif', tiff(12, 9));
    const scan = await openFile(main, 'scan.tif', 'scan.tif');
    await scan.until(`${STAGE} && /12 × 9/.test(document.body.innerText)`);
    quiet(scan);
    await scan.close();

    const own = path.join(base, 'from here.png');
    fs.copyFileSync(picture, own);
    const page = await browser.page(`${main.at}/edit?app=image`);
    await page.until(READY);
    await page.press('Open');
    // The list of My files comes after the window and moves its buttons.
    await page.until("Boolean(document.querySelector('dialog [role=\"option\"]'))");
    await page.choose([own], () => page.press('From this computer', "document.querySelector('dialog')"));
    await page.until(STAGE);
    // It is in My files now, and the window's address is that file's.
    await page.until("/^\\/f\\/.*from here\\.png$/.test(decodeURIComponent(new URL(location.href).searchParams.get('file')))");
    assert.deepEqual(await bytesOf(main, 'from here.png'), fs.readFileSync(own));
    quiet(page);
    await page.close();
  });

  for (const [name, words, part] of [['holder.docx', 'Bo Lindqvist', /^word\/embeddings\/.*\.xlsx$/], ['holder.pptx', 'The Rutba Office showcase', /^ppt\/embeddings\/.*\.xlsx$/]]) {
    test(`a workbook in My files goes into ${name} as an object, whole`, async () => {
      const had = new Set((await partsOf(main, name)).keys());
      const was = await savedAt(main, name);
      const page = await openFile(main, name, words);
      if (name.endsWith('docx')) await page.click(paragraph(words));
      await page.press('Insert');
      await page.press('Object');
      await page.click('.obj-mode-file');
      await page.click('.obj-browse');
      const row = "([...document.querySelectorAll('dialog [role=\"option\"]')].find((e) => /figures\\.xlsx/.test(e.textContent)))";
      await page.click(row, { count: 2 });
      await page.until("document.querySelector('.obj-path')?.textContent === 'figures.xlsx'");
      const drawn = "document.querySelectorAll('img, image').length";
      const before = await page.eval(drawn);
      await page.click('.obj-ok');
      await page.until(`!document.querySelector('.obj') && ${drawn} > ${before}`);
      await page.key('s', { ctrl: true });
      await saved(main, name, was, page);
      const made = readZip(await bytesOf(main, name)).entries.filter((e) => part.test(e.name) && !had.has(e.name));
      assert.equal(made.length, 1);
      assert.ok(made[0].data.equals(await bytesOf(main, 'figures.xlsx')), 'the workbook is in the file as it is in My files');
      quiet(page);
      await page.close();
    });
  }

  test('find goes to the words, in a letter and in a workbook', async () => {
    await Promise.all([
      openFile(main, 'found.docx', 'Bo Lindqvist').then(async (page) => {
        await page.key('f', { ctrl: true });
        await page.until("['INPUT', 'TEXTAREA'].includes(document.activeElement.tagName)");
        await page.type('Lindqvist');
        await page.key('Enter');
        await page.until("document.body.innerText.includes('1 of 1')");
        quiet(page);
        await page.close();
      }),
      openFile(main, 'found.xlsx', 'Salaries').then(async (page) => {
        await page.key('f', { ctrl: true });
        await page.until("['INPUT', 'TEXTAREA'].includes(document.activeElement.tagName)");
        await page.type('Travel');
        await page.key('Enter');
        await page.until("document.body.innerText.includes('1 of 1')");
        quiet(page);
        await page.close();
      }),
    ]);
  });

  test('words are copied and pasted, and cells as well', async () => {
    // The page's own clipboard and not the computer's, which is somebody's.
    const own = `(() => {
      let held = [];
      const clipboard = {
        read: async () => held,
        write: async (items) => { held = items; },
        readText: async () => { for (const i of held) if (i.types.includes('text/plain')) return (await i.getType('text/plain')).text(); return ''; },
        writeText: async (text) => { held = [new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }) })]; },
      };
      Object.defineProperty(Navigator.prototype, 'clipboard', { get: () => clipboard });
    })()`;
    const page = await openFile(main, 'cells.xlsx', 'Salaries', { before: own });
    await page.click(cell('A2'));
    await page.key('c', { ctrl: true });
    await page.until("navigator.clipboard.readText().then((s) => s.includes('Rent'))");
    await page.click(cell('A4'));
    await page.key('v', { ctrl: true });
    await page.until(`${cell('A4')}.textContent.includes('Rent')`);
    // What only the desktop program does is said in a line, not left silent.
    await page.press('View');
    await page.press('Arrange All');
    await page.until(`${BARS}.includes('This works in the Rutba Office desktop program.')`);
    quiet(page);
    await page.close();
  });

  test('a file open in one tab is not opened in another, in front or behind', async () => {
    const first = await openFile(main, 'line.docx', 'Bo Lindqvist');
    const address = await first.eval('location.href');
    // The first word of a page gone out of sight comes late: it is still not taken for one that was closed.
    await first.late('*once=1*', 2500);
    for (const front of [true, false]) {
      await first.inFront(front);
      const second = await browser.page(address);
      await second.until("document.body.innerText.includes('You have this file open in another tab.')");
      await second.close();
    }
    await first.close();
    await openFile(main, 'line.docx', 'Bo Lindqvist').then((p) => p.close());
  });

  test('seven windows in view at once all work, though a browser has six lines to one server', async () => {
    const own = await serve('many', { 'line.docx': 'docx/letter.docx' });
    const pages = await Promise.all(Array.from({ length: 6 }, () => browser.page(`${own.at}/edit?app=word`)));
    for (const page of pages) await page.until(READY);
    const last = await openFile(own, 'line.docx', 'Bo Lindqvist');
    await pages[0].click('[data-block]');
    await pages[0].type('Still here');
    await pages[0].until("document.body.innerText.includes('Still here')");
    await last.close();
    await openFile(own, 'line.docx', 'Bo Lindqvist').then((p) => p.close());
    for (const page of pages) quiet(page);
    await Promise.all(pages.map((p) => p.close()));
    await own.stop();
  });

  test('the drive on the page of files: folders, a new name, a move, the trash and back', async () => {
    const own = await serve('drive', { 'plan.docx': 'docx/letter.docx', 'spare.docx': 'docx/letter.docx' });
    const start = await browser.page(`${own.at}/`);
    const row = (name) => `([...document.querySelectorAll('.on-files .on-row')].find((r) => r.querySelector('.on-name').textContent === ${JSON.stringify(name)}))`;
    const names = (...all) => start.until(`JSON.stringify([...document.querySelectorAll('section:last-of-type .on-files .on-name')].map((e) => e.textContent)) === ${JSON.stringify(JSON.stringify(all))}`);
    const choose = async (name, what) => {
      await start.click(`${row(name)}.querySelector('[aria-haspopup]')`);
      await start.until("Boolean(document.querySelector('.on-menu'))");
      await start.click(`([...document.querySelectorAll('.on-menu button')].find((b) => b.textContent === ${JSON.stringify(what)}))`);
    };
    const asked = async (typed) => {
      await start.until("Boolean(document.querySelector('dialog input'))");
      await start.eval("document.querySelector('dialog input').select()");
      await start.type(typed);
      await start.key('Enter');
    };
    await names('plan.docx', 'spare.docx');
    await start.until("/\\d KB used/.test(document.body.innerText)");
    await start.press('New folder…');
    await asked('Letters');
    await names('Letters', 'plan.docx', 'spare.docx');
    // A name already taken is said in the dialog, which stays.
    await choose('plan.docx', 'Rename…');
    await asked('spare');
    await start.until("Boolean(document.querySelector('dialog .on-said')?.textContent)");
    await asked('Our plan');
    await names('Letters', 'Our plan.docx', 'spare.docx');
    await choose('Our plan.docx', 'Move…');
    await start.until("Boolean(document.querySelector('dialog [data-folder]'))");
    await start.click('dialog [data-folder]');
    await start.until("document.querySelector('dialog [aria-current]')?.textContent === 'Letters'");
    await start.press('Move here');
    await names('Letters', 'spare.docx');
    await start.click(`${row('Letters')}.querySelector('a')`);
    await names('Our plan.docx');
    assert.match(await start.eval("document.querySelector('.on-app a').getAttribute('href')"), /folder=/);
    // A document made from here is saved here.
    const page = await browser.page(new URL(await start.eval("document.querySelector('.on-app.word a').href")).href);
    await page.until(READY);
    await page.click('[contenteditable=true]');
    await page.type('Kept in its folder');
    await page.key('s', { ctrl: true });
    await page.until("document.querySelector('dialog [aria-current]')?.textContent === 'Letters'");
    await page.eval("document.querySelector('dialog input').select()");
    await page.type('Beside it');
    await page.key('Enter');
    await page.until("document.title.startsWith('Beside it.docx')");
    // Enter pressed before the folder is there waits for it, and is not lost.
    await page.late('*api/files*', 600);
    await page.key('s', { ctrl: true, shift: true });
    await page.until("Boolean(document.querySelector('dialog input'))");
    await page.key('Enter');
    await page.until("document.querySelector('dialog .on-said')?.textContent.includes('Beside it.docx')");
    assert.equal(await page.eval("document.querySelector('dialog [aria-current]').textContent"), 'Letters');
    await page.key('Escape');
    await page.until("!document.querySelector('dialog')");
    // Save As starts where the file is, and asks before it takes a name that is there.
    await page.key('s', { ctrl: true, shift: true });
    await page.until("document.querySelector('dialog [aria-current]')?.textContent === 'Letters'");
    await page.eval("document.querySelector('dialog input').select()");
    await page.type('Our plan');
    await page.key('Enter');
    await page.until("document.querySelector('dialog .on-said')?.textContent.includes('Our plan.docx')");
    await page.key('Escape');
    await page.close();
    await start.eval('history.back()');
    await names('Letters', 'spare.docx');
    await choose('Letters', 'Move to trash');
    await names('spare.docx');
    await start.press('Trash can');
    await names('Letters');
    await start.press('Restore');
    await start.until("document.body.innerText.includes('The trash is empty.')");
    await start.press('My files');
    await names('Letters', 'spare.docx');
    await choose('spare.docx', 'Move to trash');
    await names('Letters');
    await start.press('Trash can');
    await names('spare.docx');
    await start.press('Delete for good');
    await start.until("Boolean(document.querySelector('dialog'))");
    await start.click('dialog .on-foot button');
    await start.until("document.body.innerText.includes('The trash is empty.')");
    assert.equal(await listed(own, 'spare.docx'), undefined);
    assert.ok(await listed(own, 'Beside it.docx'));
    quiet(start, /409/);
    await start.close();
    await own.stop();
  });

  test('work outlives a server that is stopped without warning', async () => {
    let own = await serve('restart', { 'kept.docx': 'docx/letter.docx' });
    const page = await openFile(own, 'kept.docx', 'Bo Lindqvist');
    await page.click(paragraph('Bo Lindqvist'));
    await page.key('End');
    await page.type(', not yet saved');
    await page.until("document.body.innerText.includes('not yet saved')");
    // Nothing is told to the server: the copy it makes by the clock, every half minute, is all there is.
    const kept = () => fs.readdirSync(path.join(base, 'restart', 'data'), { recursive: true, withFileTypes: true }).some((e) => e.isFile() && /recover/i.test(e.parentPath));
    for (let i = 0; i < 900 && !kept(); i += 1) await new Promise((r) => { setTimeout(r, 50); });
    assert.ok(kept(), 'no copy was kept');
    await own.kill();
    await page.until(`${BARS}.includes('No connection to the server')`);
    own = await serve('restart', {}, { port: own.port });
    await page.until(`${BARS}.includes('The server closed this window.')`);
    await page.press('Load again');
    await page.until(`${BARS}.includes('There is a later copy of kept.docx')`);
    assert.equal(await page.eval("document.body.innerText.includes('not yet saved.')"), false);
    await page.press('Open the copy');
    await page.until("document.body.innerText.includes('Bo Lindqvist, not yet saved')");
    const was = await savedAt(own, 'kept.docx');
    await page.until(READY);
    await page.key('s', { ctrl: true });
    await saved(own, 'kept.docx', was, page);
    assert.match((await partsOf(own, 'kept.docx')).get('word/document.xml'), /not yet saved/);
    await page.close();
    await own.stop();
  });
});
