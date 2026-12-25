// Pasting into Documents with its formatting: a page another program copied
// keeps its bold, links, lists, table and held picture, one Undo takes all of
// it away, and Paste Text Only (Ctrl+Shift+V and the right-click) brings the
// words alone. A copy made in Documents comes back with its formatting, its
// table and its picture. Nothing in the page runs, and nothing it names is
// asked for.
// Run alone with RUTBA_VERIFY_ONLY=paste.
//
// Every paste here is read from a stand-in for the clipboard. The browser's
// own paste would look at the computer's, so no check presses Ctrl+V, and a
// guard behind the page's handlers stops any paste key the page leaves alone.

import fs from 'node:fs';
import path from 'node:path';
import { clipboard, useClipboard, memoryClipboard, writeParts, writeImage } from '@rutba/office-shell/electron/clipboard';
import { nativeImage } from 'electron';

const GUARD = `(() => {
  window.__left = 0;
  const last = (e) => { if (e.ctrlKey && e.key.toLowerCase() === 'v' && !e.defaultPrevented) { window.__left += 1; e.preventDefault(); } };
  // The page puts its own handler on again as it draws: this one goes behind it at every key.
  window.addEventListener('keydown', () => { window.removeEventListener('keydown', last); window.addEventListener('keydown', last); }, true);
  for (const type of ['copy', 'cut', 'paste']) window.addEventListener(type, (e) => e.preventDefault());
  return true;
})()`;

// The caret at the end of the first paragraph of words in the body's own weight, on the page.
const CARET = `(() => {
  for (const block of document.querySelectorAll('.wd-block[data-block]')) {
    if (!/[A-Za-z]{5,}/.test(block.textContent) || block.querySelector('.wd-marker')) continue;
    if ([...block.querySelectorAll('*')].some((n) => Number(getComputedStyle(n).fontWeight) >= 600)) continue;
    block.closest('[contenteditable="true"]')?.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let last = null;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if (/\\S/.test(node.textContent)) last = node;
    window.getSelection().collapse(last, last.textContent.length);
    const r = block.getBoundingClientRect();
    return { x: Math.round(r.left + 12), y: Math.round(r.top + r.height / 2), words: block.textContent };
  }
  return null;
})()`;

// What is on the page: its words, and what of the pasted page can be seen in them.
const SEEN = `(() => {
  const spans = [...document.querySelectorAll('.wd-block[data-block] *')].filter((n) => !n.children.length && n.textContent.trim());
  const look = (words) => { const n = spans.find((s) => s.textContent.includes(words)); return n ? getComputedStyle(n) : null; };
  const lines = [...document.querySelectorAll('.wd-block[data-block]')].map((b) => b.textContent);
  return {
    lines,
    bold: Number(look('zzheavy')?.fontWeight || 0) >= 600,
    slanted: look('zzslanted')?.fontStyle === 'italic',
    larger: parseFloat(look('zzheading')?.fontSize || 0) > parseFloat(look('zzordinary')?.fontSize || 99),
    cells: document.querySelectorAll('.wd-page td, .wd-table td, td').length,
    pictures: document.querySelectorAll('img.wd-image').length,
  };
})()`;

// Any handler still on an element of the window. Office writes none of its own as an attribute, so one is the page's.
const HANDLERS = `[...document.querySelectorAll('*')].flatMap((n) => n.getAttributeNames().filter((a) => /^on/i.test(a)).map((a) => n.tagName.toLowerCase() + ' ' + a))`;

const page = (picture) => `<html><head><style>p{background:url(https://bad.test/a.png)}</style></head><body><!--StartFragment--><h1>zzheading</h1><p onclick="window.__ran=1">zzordinary and <b>zzheavy</b> and <i>zzslanted</i> and <a href="https://example.test/">zzlink</a></p><ol><li>zzfirst</li><li>zzsecond</li></ol><table border="1"><tr><td>zzcell</td><td><img src="data:image/png;base64,${picture}" width="40" height="30"></td></tr></table><p><img src="https://bad.test/cat.png" alt="zzcat" onerror="window.__ran=1"><script>window.__ran=1</script></p><!--EndFragment--></body></html>`;
const WORDS = 'zzheading\r\nzzordinary and zzheavy and zzslanted and zzlink\r\nzzfirst\r\nzzsecond\r\nzzcell\t';

export async function verifyPaste({ open, check, until, wait, errorsIn }, { dir, files, press }) {
  const ok = (p) => p.then(() => true).catch(() => false);
  const was = clipboard();
  useClipboard(memoryClipboard());
  try {
    const file = path.join(dir, 'paste-check.docx');
    fs.copyFileSync(files.docx, file);
    const picture = nativeImage.createFromBuffer(fs.readFileSync(files.png)).resize({ width: 40, height: 30 }).toPNG().toString('base64');
    const win = await open('word', file);
    const wc = win.webContents;
    const js = (code) => wc.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.wd-block[data-block]').length > 0`), 'the document', 10000);
    await wait(500);
    await js(GUARD);
    // Every address the window asks for from here on.
    const asked = [];
    if (!wc.debugger.isAttached()) wc.debugger.attach('1.3');
    wc.debugger.on('message', (_e, method, params) => { if (method === 'Network.requestWillBeSent') asked.push(params.request.url.slice(0, 80)); });
    await wc.debugger.sendCommand('Network.enable');

    const seen = () => js(SEEN);
    const words = (s) => JSON.stringify(s.lines);
    const start = await seen();
    const put = async () => { const at = await js(CARET); await wait(250); return at; };
    const button = (name) => js(`(() => { const b = [...document.querySelectorAll('.rw-ribbon button')].find((n) => n.textContent.trim() === '${name}'); if (!b || b.disabled) return false; b.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true })); b.click(); return true; })()`);
    const undone = async () => {
      await press(wc, 'Z', { modifiers: ['control'] });
      return ok(until(async () => { const s = await seen(); return words(s) === words(start) && s.pictures === start.pictures && s.cells === start.cells; }, 'the paste undone', 6000));
    };

    await writeParts({ text: WORDS, html: page(picture) });
    await put();
    const pressed = await button('Paste');
    const came = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzcell')), 'the page pasted', 8000));
    await wait(600);
    const whole = await seen();
    check('paste: a page copied elsewhere comes into Documents with its heading, bold, italic, table and held picture',
      pressed && came && whole.bold && whole.slanted && whole.larger && whole.cells === start.cells + 2 && whole.pictures === start.pictures + 1,
      JSON.stringify({ pressed, came, ...whole, lines: whole.lines.filter((l) => l.includes('zz')), was: { cells: start.cells, pictures: start.pictures } }));
    const numbered = whole.lines.filter((l) => /zz(first|second)/.test(l));
    check('paste: its numbered list is numbered, and a picture that is only an address comes as its words',
      numbered.length === 2 && await js(`['1', '2'].every((n, i) => { const b = [...document.querySelectorAll('.wd-block[data-block]')].find((x) => x.textContent.includes(['zzfirst', 'zzsecond'][i])); return Boolean(b) && (b.textContent + ' ' + (b.querySelector('[data-marker]')?.dataset.marker || '') + ' ' + (b.dataset.marker || '')).includes(n); })`) && whole.lines.some((l) => l.includes('zzcat')),
      JSON.stringify({ numbered, html: await js(`[...document.querySelectorAll('.wd-block[data-block]')].find((x) => x.textContent.includes('zzfirst'))?.outerHTML.slice(0, 400)`) }));
    const ran = await js('window.__ran === undefined');
    // The onclick would run only on a press, which nothing here makes, so it is looked for as well.
    const handlers = await js(HANDLERS);
    const out = asked.filter((u) => !/^(rutba|data|blob|devtools):/.test(u));
    check('paste: nothing in the page runs, and the window asks for nothing it names', ran && handlers.length === 0 && out.length === 0, JSON.stringify({ ran, handlers, out }));
    check('paste: one Undo takes the whole paste away', await undone(), JSON.stringify({ now: (await seen()).lines.filter((l) => l.includes('zz')) }));

    // Paste Text Only, by its keys and from the right-click.
    await put();
    await press(wc, 'V', { modifiers: ['control', 'shift'] });
    const byKeys = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzcell')), 'the words pasted', 8000));
    await wait(400);
    const plain = await seen();
    const leftKeys = await js('window.__left');
    const bare = (s) => !s.bold && !s.slanted && s.cells === start.cells && s.pictures === start.pictures;
    const plainUndone = await undone();
    check('paste: Ctrl+Shift+V pastes the words alone, and one Undo takes them away',
      byKeys && leftKeys === 0 && bare(plain) && plainUndone, JSON.stringify({ byKeys, leftKeys, plainUndone, ...plain, lines: plain.lines.filter((l) => l.includes('zz')) }));

    const at = await put();
    for (const type of ['mousePressed', 'mouseReleased']) await wc.debugger.sendCommand('Input.dispatchMouseEvent', { type, x: at.x, y: at.y, button: 'right', clickCount: 1 });
    // In either case: a word the English pack does not have yet shows as its key's name, in small letters.
    const item = `[...document.querySelectorAll('.rw-menu button')].find((n) => /^paste text only\\s*Ctrl\\+Shift\\+V$/i.test(n.textContent.trim()))`;
    const offered = await ok(until(() => js(`Boolean(${item})`), 'the menu item', 4000));
    if (offered) await js(`${item}.click(), 1`);
    const byMenu = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzcell')), 'the words from the menu', 8000));
    await wait(400);
    const chosen = await seen();
    const menuUndone = await undone();
    check('paste: Paste Text Only on the right-click does the same', offered && byMenu && bare(chosen) && menuUndone, JSON.stringify({ at, offered, byMenu, menuUndone, menu: await js(`[...document.querySelectorAll('.rw-menu button')].map((n) => n.textContent.trim())`) }));

    // With the caret in the Find box the keys are the box's.
    await press(wc, 'F', { modifiers: ['control'] });
    const box = await ok(until(() => js(`(() => { const n = [...document.querySelectorAll('input')].find((i) => i.offsetParent && i.type !== 'checkbox' && !i.closest('.rw-ribbon, .rw-titlebar')); if (!n) return false; n.focus(); return document.activeElement === n; })()`), 'the Find box', 5000));
    const had = await js('window.__left');
    await press(wc, 'V', { modifiers: ['control', 'shift'] });
    await wait(600);
    check('paste: with the caret in the Find box Ctrl+Shift+V is left to the box, and the page is as it was',
      box && (await js('window.__left')) === had + 1 && words(await seen()) === words(start), JSON.stringify({ box, had, left: await js('window.__left') }));
    await press(wc, 'Escape');
    await wait(400);

    // A copy made here comes back as it was: a word with its look, then all of it.
    await writeParts({ text: WORDS, html: page(picture) });
    await put();
    await button('Paste');
    await until(async () => (await seen()).lines.some((l) => l.includes('zzcell')), 'the page pasted again', 8000).catch(() => {});
    await wait(500);
    await js(`(() => { const s = [...document.querySelectorAll('.wd-block[data-block] *')].find((n) => !n.children.length && n.textContent.includes('zzheavy')); const r = document.createRange(); r.selectNodeContents(s); const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r); return true; })()`);
    await wait(250);
    await writeParts({ text: 'before' });
    await button('Copy');
    const copied = await ok(until(async () => (await clipboard().readText()) === 'zzheavy', 'the word copied', 5000));
    await undone();
    await put();
    await button('Paste');
    const back = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzheavy')), 'the word pasted', 6000));
    await wait(300);
    const own = await seen();
    // The same copy, as words alone.
    const boldUndone = await undone();
    await put();
    await press(wc, 'V', { modifiers: ['control', 'shift'] });
    const plainBack = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzheavy')), 'the word alone', 6000));
    await wait(300);
    const aloneNow = await seen();
    const ownUndone = await undone();
    check('paste: a word copied in Documents keeps its bold, and Paste Text Only brings the word alone',
      copied && back && own.bold && boldUndone && plainBack && !aloneNow.bold && ownUndone, JSON.stringify({ copied, back, bold: own.bold, boldUndone, plainBack, plain: aloneNow.bold, ownUndone }));

    await writeParts({ text: WORDS, html: page(picture) });
    await put();
    await button('Paste');
    await until(async () => (await seen()).lines.some((l) => l.includes('zzcell')), 'the page pasted a third time', 8000).catch(() => {});
    await wait(500);
    await js(`(() => {
      const blocks = [...document.querySelectorAll('.wd-block[data-block]')];
      const first = blocks.find((b) => b.textContent.includes('zzheading'));
      const last = blocks.findLast((b) => b.textContent.includes('zzcat') || b.querySelector('img.wd-image'));
      const r = document.createRange();
      r.setStart(first, 0);
      r.setEnd(last, last.childNodes.length);
      const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r);
      return true;
    })()`);
    await wait(250);
    await writeParts({ text: 'before' });
    await button('Copy');
    const allCopied = await ok(until(async () => /zzheading[^]*zzcell/.test(await clipboard().readText()), 'all of it copied', 5000));
    await undone();
    await put();
    await button('Paste');
    const allBack = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzcell')), 'all of it pasted', 8000));
    await wait(500);
    const same = await seen();
    const allUndone = await undone();
    check('paste: a heading, a list, a table and its picture copied in Documents come back as they were, and one Undo takes them away',
      allCopied && allBack && same.bold && same.slanted && same.larger && same.cells === start.cells + 2 && same.pictures === start.pictures + 1 && allUndone,
      JSON.stringify({ allCopied, allBack, bold: same.bold, slanted: same.slanted, larger: same.larger, cells: [start.cells, same.cells], pictures: [start.pictures, same.pictures], allUndone }));

    // A picture copied by itself comes with a page that only names it: the picture is what is pasted.
    const both = nativeImage.createFromBuffer(fs.readFileSync(files.png));
    await writeImage(both);
    const items = await clipboard().read();
    const held = await (await items[0].getType('image/png')).arrayBuffer();
    const Item = items[0].constructor;
    await clipboard().write([new Item({ 'text/html': new Blob(['<img src="file:///C:/none/clip_image001.png" alt="zzalone">'], { type: 'text/html' }), 'image/png': new Blob([held], { type: 'image/png' }) })]);
    await put();
    await button('Paste');
    const alone = await ok(until(async () => (await seen()).pictures === start.pictures + 1, 'the picture pasted', 8000));
    const named = (await seen()).lines.some((l) => l.includes('zzalone'));
    const aloneUndone = await undone();
    check('paste: a picture copied by itself is pasted as the picture, not as its address', alone && !named && aloneUndone, JSON.stringify({ alone, named, aloneUndone }));

    // The caret in a table cell: the picture lands in that cell, no wider than it, and the words stay.
    await writeParts({ text: 'cell', html: '<table><tr><td>zzleft</td><td>zzright</td></tr></table>' });
    await put();
    await button('Paste');
    const celled = await ok(until(async () => (await seen()).cells === start.cells + 2, 'a table to paste into', 8000));
    await wait(400);
    await js(`(() => { const n = [...document.querySelectorAll('td .wd-block[data-block] *')].find((s) => !s.children.length && s.textContent.includes('zzright')); const r = document.createRange(); r.selectNodeContents(n); r.collapse(false); const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r); return true; })()`);
    await wait(250);
    await writeImage(nativeImage.createFromBuffer(fs.readFileSync(files.png)).resize({ width: 900, height: 300 }));
    await button('Paste');
    const inCell = `(() => { const img = [...document.querySelectorAll('td')].find((c) => c.textContent.includes('zzright'))?.querySelector('img.wd-image'); if (!img) return null; const i = img.getBoundingClientRect(); const c = img.closest('td').getBoundingClientRect(); return { inside: i.left >= c.left - 1 && i.right <= c.right + 1, shape: Math.round((i.width / i.height) * 10) / 10 }; })()`;
    const landed = await ok(until(async () => Boolean(await js(inCell)), 'the picture in the cell', 8000));
    await wait(400);
    const where = await js(inCell);
    await press(wc, 'Z', { modifiers: ['control'] });
    const cellUndone = (await ok(until(async () => { const s = await seen(); return s.pictures === start.pictures && s.cells === start.cells + 2; }, 'the picture undone', 6000))) && await undone();
    check('paste: a picture pasted in a table cell lands in that cell, no wider than it, and one Undo takes it out',
      celled && landed && where?.inside && where.shape === 3 && cellUndone, JSON.stringify({ celled, landed, where, cellUndone }));

    // Two hundred pages: the window answers while the engine works.
    const long = `<p>${'Made up words that fill a line of the page and say nothing. '.repeat(6)}</p>`.repeat(16);
    await writeParts({ text: 'long', html: Array.from({ length: 200 }, (_, i) => `<h2>zzpart ${i}</h2>${long}`).join('') });
    await put();
    await js(`(() => { window.__gap = 0; let last = performance.now(); const t = setInterval(() => { const now = performance.now(); window.__gap = Math.max(window.__gap, now - last); last = now; }, 20); window.__stop = () => clearInterval(t); return true; })()`);
    const from = Date.now();
    await button('Paste');
    const all = await ok(until(async () => (await seen()).lines.some((l) => l.includes('zzpart')), 'the long page', 60000));
    const took = Date.now() - from;
    await wait(500);
    const gap = await js('window.__stop(), Math.round(window.__gap)');
    const gone = await undone();
    check('paste: two hundred pages arrive, the window never stops for five seconds, and one Undo takes them away', all && gap < 5000 && gone, JSON.stringify({ all, took, longestStop: gap, gone }));

    const complaints = await errorsIn(win);
    check('paste: Documents reports nothing', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } finally {
    useClipboard(was);
  }
}
