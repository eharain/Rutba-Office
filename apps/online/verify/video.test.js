// Video online as a person meets it: the real command, a hidden browser, a film
// put together in the page, kept, and exported with the tab in front, hidden for
// a while, hidden until the browser takes the encoder away, and hidden where the
// film can only be recorded.
//
// A hidden browser says of every tab that it is in front, so here the page is
// told that it is hidden, as a browser would tell it.

import test, { after, before, describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { findBrowser, hiddenBrowser } from './chrome.js';
import { clearUp, startProgram } from './program.js';

const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-verify-video-')));
const picture = path.join(base, 'red dot.png');
const RED = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAEklEQVR4nGP4z8CAB+GTG8HSALfKY52fTcuYAAAAAElFTkSuQmCC', 'base64');
const READY = "document.documentElement.dataset.ready === '1'";
const CLIP = "document.querySelectorAll('.vd-clip:not(.missing)').length === 1";
const BUSY = "document.querySelector('.vd-export-busy')";
const HEAD = { 'x-office-request': '1' };
const pause = (ms) => new Promise((r) => { setTimeout(r, ms); });
let browser;
let main;

/** What the page is told of its tab, and every encoder it makes, for a test to take away. */
const TAB = `(() => {
  let state = 'visible';
  Object.defineProperty(document, 'visibilityState', { get: () => state });
  Object.defineProperty(document, 'hidden', { get: () => state === 'hidden' });
  window.tab = (to) => { state = to; document.dispatchEvent(new Event('visibilitychange')); };
  const Real = window.VideoEncoder;
  if (!Real) return;
  window.encoders = [];
  window.VideoEncoder = class extends Real {
    constructor(init) { super(init); this.said = init.error; this.frames = 0; window.encoders.push(this); }
    encode(...given) { this.frames += 1; return super.encode(...given); }
  };
  window.takeEncoders = () => window.encoders.filter((e) => e.state !== 'closed').map((e) => { e.close(); e.said(new DOMException('Codec reclaimed due to inactivity.', 'QuotaExceededError')); }).length;
})()`;

const files = async (server) => (await (await fetch(`${server.at}/api/files`, { headers: HEAD })).json()).nodes;
const bytesOf = async (server, name) => {
  const f = (await files(server)).find((n) => n.name === name);
  assert.ok(f, `${name} is not in My files`);
  return Buffer.from(await (await fetch(`${server.at}/api/download?file=${encodeURIComponent(f.path)}`, { headers: HEAD })).arrayBuffer());
};
const quiet = (page) => assert.deepEqual(page.errors, []);

/** A new project of one picture, chosen from the computer. */
async function started(server, more = '') {
  const page = await browser.page(`${server.at}/edit?app=video`, { before: `${TAB};${more}` });
  await page.until(READY);
  await page.choose([picture], async () => {
    await page.press('Add Media', "document.querySelector('.vd-start-actions')");
    // The dialog grows as the files it lists arrive, and its buttons move with it.
    await page.until("document.querySelector('dialog .on-list')?.childNodes.length > 0");
    await page.press('From this computer', "document.querySelector('dialog')");
  });
  await page.until(CLIP);
  return page;
}

/** Export asked for, under this name. Answers once it runs. */
async function exporting(page, name) {
  await page.key('e', { ctrl: true });
  await page.until("/Keep this tab in front/.test(document.querySelector('.vd-export-dialog')?.innerText)");
  // Which films this browser can make is asked of it first; until it says, there is nothing to press.
  await page.until("document.querySelector('.vd-export-go').disabled === false && document.querySelector('.vd-export-dialog').getAnimations({ subtree: true }).every((a) => a.playState !== 'running')");
  await page.click('.vd-export-go');
  await page.until("Boolean(document.querySelector('dialog input:not([type=checkbox])')) && !document.querySelector('.vd-export-dialog')");
  await page.eval("document.querySelector('dialog input:not([type=checkbox])').select()");
  await page.type(name);
  await page.key('Enter');
  await page.until(`Boolean(${BUSY})`);
}
const ended = "document.querySelector('.vd-editor')?.dataset.exportError";
const isFilm = (bytes) => assert.equal(bytes.subarray(4, 8).toString(), 'ftyp');

const exe = findBrowser();
describe('Video in a browser', { concurrency: 2, skip: exe ? false : 'there is no Chrome or Edge on this computer' }, () => {
  before(async () => {
    fs.writeFileSync(picture, RED);
    const serve = (name, ...more) => startProgram('--files', path.join(base, name, 'files'), '--data', path.join(base, name, 'data'), '--port', '0', ...more);
    [browser, main] = await Promise.all([hiddenBrowser(exe), serve('main')]);
  });
  after(async () => {
    await clearUp(base, browser);
  });

  test('a project is made from a file on the computer, saved with it, opened again and exported; a hidden tab waits', async () => {
    const page = await started(main);
    // Nothing here records.
    assert.equal(await page.eval("[...document.querySelectorAll('button')].filter((b) => /^Record/.test(b.textContent.trim() || b.getAttribute('aria-label') || '')).length"), 0);
    await page.key('s', { ctrl: true });
    await page.until("Boolean(document.querySelector('dialog input'))");
    await page.eval("document.querySelector('dialog input').select()");
    await page.type('dot film.rvid');
    await page.key('Enter');
    await page.until("/^\\/f\\/.*dot film\\.rvid$/.test(decodeURIComponent(new URL(location.href).searchParams.get('file')))");
    assert.deepEqual(await bytesOf(main, 'red dot.png'), RED, 'the picture is in My files beside the project');
    const at = await page.eval('location.href');
    quiet(page);
    await page.close();

    const again = await browser.page(at, { before: TAB });
    await again.until(READY);
    await again.until(CLIP);
    await exporting(again, 'waited.mp4');
    await again.eval("window.tab('hidden')");
    await again.until(`${BUSY}?.querySelector('.vd-export-front').dataset.hidden === '1' && /Waiting, because this tab/.test(${BUSY}.innerText)`);
    // A frame on its way when the tab went is finished; then nothing more is.
    await pause(1000);
    const frames = await again.eval('window.encoders.reduce((n, e) => n + e.frames, 0)');
    await pause(2000);
    assert.equal(await again.eval('window.encoders.reduce((n, e) => n + e.frames, 0)'), frames);
    assert.equal(await again.eval(`Boolean(${BUSY})`), true);
    assert.ok(!(await files(main)).some((f) => f.name === 'waited.mp4'));
    await again.eval("window.tab('visible')");
    await again.until(`!${BUSY}`);
    isFilm(await bytesOf(main, 'waited.mp4'));
    quiet(again);
    await again.close();
  });

  test('an encoder the browser took from the hidden tab is made again when it is back', async () => {
    const page = await started(main);
    await exporting(page, 'taken.mp4');
    await page.until('window.encoders.some((e) => e.frames > 3)');
    assert.ok(await page.eval("(window.tab('hidden'), window.takeEncoders())") > 0);
    const made = await page.eval('window.encoders.length');
    await pause(1500);
    assert.equal(await page.eval('window.encoders.length'), made, 'not tried again behind another tab');
    assert.equal(await page.eval(`Boolean(${BUSY})`), true);
    await page.eval("window.tab('visible')");
    await page.until(`!${BUSY}`);
    assert.ok(await page.eval('window.encoders.length') > made);
    isFilm(await bytesOf(main, 'taken.mp4'));
    await page.until(CLIP);
    await page.close();
  });

  test('a film that can only be recorded stops when its tab is hidden, says why, and the project is as it was', async () => {
    const page = await started(main, 'delete window.VideoEncoder');
    await exporting(page, 'recorded.webm');
    await pause(500);
    await page.eval("window.tab('hidden')");
    await page.until(`!${BUSY} && /this tab was hidden, and here the film can only be recorded/.test(document.body.innerText)`);
    assert.ok(!(await files(main)).some((f) => f.name.startsWith('recorded')), 'no half film is kept');
    await page.eval("window.tab('visible')");
    assert.equal(await page.eval(CLIP), true);
    quiet(page);
    await page.close();
  });

  test('a film larger than My files takes is saved to the computer', async () => {
    // The server says what it takes when the window opens; here the page hears of far less.
    const page = await started(main, 'const json = Response.prototype.json; Response.prototype.json = async function () { const said = await json.call(this); if (said?.limits?.file) said.limits.file = 1000; return said; }');
    await exporting(page, 'large.mp4');
    await page.until("Boolean(document.querySelector('.on-bars a[download=\"large.mp4\"]'))");
    await page.until(`!${BUSY}`);
    assert.match(await page.eval("document.querySelector('.on-bars').innerText"), /large\.mp4 is saved to this computer/);
    const film = await page.eval("fetch(document.querySelector('.on-bars a[download=\"large.mp4\"]').href).then((r) => r.arrayBuffer()).then((b) => [b.byteLength, String.fromCharCode(...new Uint8Array(b, 4, 4))])");
    assert.ok(film[0] > 1000);
    assert.equal(film[1], 'ftyp');
    assert.ok(!(await files(main)).some((f) => f.name === 'large.mp4'));
    quiet(page);
    await page.close();
  });
});
