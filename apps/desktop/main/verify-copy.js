// Copy, Cut and Paste. In Documents, from the keyboard: the words reach the
// clipboard through the copy service, a cut takes them out only once they are
// there, and a clipboard that will not take them says so and leaves the words
// where they are. In Image, a copied selection reaches the clipboard as a
// picture. Then the same three from the ribbon and the right-click: Documents,
// a text box and a password box, Presentations, Image and a PDF page's text.
// Run alone with RUTBA_VERIFY_ONLY=copy.
//
// The window has a guard of its own behind the page's handlers, which cancels
// every copy and cut: should the page ever leave one to the browser, the check
// fails and nothing reaches the computer's clipboard.

import fs from 'node:fs';
import path from 'node:path';
import pdfWriter from '@rutba/pdf';
import { nativeImage } from 'electron';
import { clipboard, useClipboard, memoryClipboard, writeImage } from '@rutba/office-shell/electron/clipboard';

const { PdfDocument } = pdfWriter;

// A text box and a password box of the check's own, over the window.
const BOXES = `(() => {
  for (const [id, type, value, top] of [['check-plain', 'text', 'alpha beta', 220], ['check-secret', 'password', 'secret', 270]]) {
    const box = document.createElement('input');
    box.id = id;
    box.type = type;
    box.value = value;
    box.style.cssText = 'position:fixed;left:240px;top:' + top + 'px;width:220px;height:28px;z-index:50';
    document.body.appendChild(box);
  }
  return true;
})()`;

/** The mouse and the menus of one window. */
function hands(win, { until, wait }) {
  const wc = win.webContents;
  const js = (code) => wc.executeJavaScript(code);
  if (!wc.debugger.isAttached()) wc.debugger.attach('1.3');
  const send = (type, at, button) => wc.debugger.sendCommand('Input.dispatchMouseEvent', { type, x: at.x, y: at.y, button, clickCount: 1 });
  const click = async (at, button = 'left') => {
    await wc.debugger.sendCommand('Input.dispatchMouseEvent', { type: 'mouseMoved', x: at.x, y: at.y });
    await send('mousePressed', at, button);
    await send('mouseReleased', at, button);
  };
  const items = () => js(`[...document.querySelectorAll('.rw-menu button')].map((b) => ({ text: b.textContent.trim(), disabled: b.disabled || b.getAttribute('aria-disabled') === 'true' }))`);
  /** Right-click at `at`, and what the menu offers: true where Cut, Copy or Paste can act, false where greyed, absent where not offered. */
  const menuAt = async (at) => {
    await js(`document.querySelector('.rw-menu')?.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), 1`);
    await until(async () => (await items()).length === 0, 'the last menu gone', 4000).catch(() => {});
    await click(at, 'right');
    await until(async () => (await items()).length > 0, 'the menu', 4000).catch(() => {});
    const offered = {};
    for (const item of await items()) {
      const name = ['Cut', 'Copy', 'Paste'].find((n) => item.text === n || item.text.startsWith(`${n}Ctrl`));
      if (name) offered[name] = !item.disabled;
    }
    return offered;
  };
  const choose = async (name) => {
    const done = await js(`(() => { const b = [...document.querySelectorAll('.rw-menu button')].find((n) => n.textContent.trim() === '${name}' || n.textContent.trim().startsWith('${name}Ctrl')); if (!b || b.disabled) return false; b.click(); return true; })()`);
    await wait(250);
    return done;
  };
  /** The middle of the first element `find` answers, or null. */
  const middle = (find) => js(`(() => { const n = ${find}; if (!n) return null; const r = n.getBoundingClientRect(); return { x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2) }; })()`);
  return { js, click, menuAt, choose, middle };
}

const same = (offered, cut, copy, paste) => offered.Cut === cut && offered.Copy === copy && offered.Paste === paste;

/** The size a PNG on the clipboard says it is, or null when there is no picture there. */
async function pictureSize() {
  for (const item of await clipboard().read()) {
    if (!item.types.includes('image/png')) continue;
    const bytes = Buffer.from(await (await item.getType('image/png')).arrayBuffer());
    return { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
  }
  return null;
}

/** Pictures: Copy puts the picture there, and the path has an item of its own. */
async function verifyPictures({ open, check, until, wait, errorsIn }, { dir, files, press }) {
  const ok = (p) => p.then(() => true).catch(() => false);
  const folder = path.join(dir, 'copy-pictures');
  fs.mkdirSync(folder, { recursive: true });
  const file = path.join(folder, 'photo.png');
  fs.copyFileSync(files.png, file);
  const win = await open('pictures', file);
  const view = hands(win, { until, wait });
  const { js } = view;
  await until(() => js(`(document.querySelector('.pv-image')?.naturalWidth || 0) > 0`), 'the picture', 10000);
  await wait(500);
  await js(GUARD);
  const size = await js(`(() => { const n = document.querySelector('.pv-image'); return { width: n.naturalWidth, height: n.naturalHeight }; })()`);
  const arrived = async () => {
    const got = await pictureSize();
    return got && got.width === size.width && got.height === size.height;
  };
  const copiedAfter = async (act) => {
    await clipboard().writeText('before');
    await act();
    return ok(until(arrived, 'the picture on the clipboard', 6000));
  };
  const stage = () => view.middle(`document.querySelector('.pv-image')`);

  const byKey = await copiedAfter(() => press(win.webContents, 'C', { modifiers: ['control'] }));
  let offered;
  let chose;
  const byMenu = await copiedAfter(async () => {
    offered = await view.menuAt(await stage());
    chose = await view.choose('Copy');
  });
  // Pictures opens with its ribbon folded away: Home shows it.
  await js(`[...document.querySelectorAll('.rw-tab')].find((n) => n.textContent.trim() === 'Home')?.click(), 1`);
  const ribbonCopy = `[...document.querySelectorAll('.rw-ribbon button')].find((b) => b.textContent.trim() === 'Copy')`;
  await until(() => js(`Boolean(${ribbonCopy})`), 'the ribbon', 4000);
  await wait(300);
  const byRibbon = await copiedAfter(async () => view.click(await view.middle(ribbonCopy)));
  check('copy: Ctrl+C, the right-click and the ribbon in Pictures each put the picture on the clipboard, at its own size',
    byKey && offered.Copy === true && chose && byMenu && byRibbon,
    JSON.stringify({ size, byKey, offered, byMenu, byRibbon, onClipboard: await pictureSize() }));

  await view.menuAt(await stage());
  await view.choose('Copy the path');
  const pathCopied = await ok(until(async () => (await clipboard().readText()) === file, 'the path on the clipboard', 4000));
  check('copy: Copy the path stays an item of its own in Pictures',
    pathCopied, JSON.stringify({ onClipboard: await clipboard().readText() }));

  const complaints = await errorsIn(win);
  check('copy: Pictures reports nothing', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
}

/** The same three from the ribbon and the right-click, on the stand-in. */
async function verifyMenus({ open, check, until, wait, errorsIn }, { dir, files, press }) {
  const ok = (p) => p.then(() => true).catch(() => false);
  const words = () => clipboard().readText();
  const picture = async () => (await clipboard().read()).some((item) => item.types.includes('image/png'));

  /* ── Documents ── */
  const docFile = path.join(dir, 'copy-menus.docx');
  fs.copyFileSync(files.docx, docFile);
  const doc = await open('word', docFile);
  const word = hands(doc, { until, wait });
  const { js } = word;
  await until(() => js(`document.querySelectorAll('.wd-block[data-block]').length > 0`), 'the document', 10000);
  await wait(500);
  await js(GUARD);
  const textOf = (block) => js(`document.querySelector('.wd-block[data-block="${block}"]')?.textContent || ''`);
  const selectionAt = () => word.middle(`window.getSelection().rangeCount ? window.getSelection().getRangeAt(0) : null`);
  const collapse = () => js(`(() => { window.getSelection().collapseToStart(); return true; })()`);

  await clipboard().writeText('before');
  const first = await js(SELECT);
  await wait(200);
  let offered = await word.menuAt(await selectionAt());
  await word.choose('Copy');
  const copied = await ok(until(async () => (await words()) === first.word, 'the word on the clipboard', 4000));
  check('copy: the right-click on selected words in Documents offers Cut, Copy and Paste, and Copy copies them',
    same(offered, true, true, true) && copied, JSON.stringify({ offered, onClipboard: await words() }));

  await clipboard().writeText('PASTED');
  await collapse();
  await wait(200);
  offered = await word.menuAt(await selectionAt());
  await word.choose('Paste');
  const pasted = await ok(until(async () => (await textOf(first.block)).includes('PASTED'), 'the words pasted', 5000));
  check('copy: with nothing selected Cut and Copy are greyed, and Paste puts the clipboard\'s words in',
    same(offered, false, false, true) && pasted, JSON.stringify({ offered, text: await textOf(first.block) }));

  await wait(400);
  const second = await js(SELECT);
  await wait(200);
  offered = await word.menuAt(await selectionAt());
  await word.choose('Cut');
  const cut = await ok(until(async () => (await textOf(second.block)) === second.text.replace(second.word, ''), 'the word cut', 5000));
  check('copy: Cut on the right-click takes the words out and puts them on the clipboard',
    cut && (await words()) === second.word, JSON.stringify({ word: second.word, onClipboard: await words(), text: await textOf(second.block) }));
  await press(doc.webContents, 'Escape');

  const ribbon = (name) => `[...document.querySelectorAll('.rw-ribbon button')].find((b) => b.textContent.trim() === '${name}')`;
  const greyed = () => js(`['Cut', 'Copy', 'Paste'].map((n) => [...document.querySelectorAll('.rw-ribbon button')].find((b) => b.textContent.trim() === n)?.disabled)`);
  await wait(400);
  await js(SELECT);
  await collapse();
  await wait(250);
  const none = await greyed();
  await clipboard().writeText('before');
  const third = await js(SELECT);
  await wait(250);
  const some = await greyed();
  await word.click(await word.middle(ribbon('Copy')));
  const ribbonCopied = await ok(until(async () => (await words()) === third.word, 'the word from the ribbon', 4000));
  await clipboard().writeText('before');
  await word.click(await word.middle(ribbon('Cut')));
  const ribbonCut = await ok(until(async () => (await textOf(third.block)) === third.text.replace(third.word, ''), 'the word cut from the ribbon', 5000));
  const cutHeld = await words();
  await wait(400);
  await word.click(await word.middle(ribbon('Paste')));
  const ribbonPasted = await ok(until(async () => (await textOf(third.block)) === third.text, 'the word pasted back', 5000));
  check('copy: the ribbon\'s Cut and Copy are greyed until words are selected, and its three buttons do their work',
    String(none) === 'true,true,false' && String(some) === 'false,false,false' && ribbonCopied && ribbonCut && cutHeld === third.word && ribbonPasted,
    JSON.stringify({ none, some, ribbonCopied, ribbonCut, cutHeld, ribbonPasted }));

  // A picture another program put on the clipboard: the three ways to paste it.
  await wait(400);
  await js(SELECT);
  await collapse();
  await writeImage(nativeImage.createFromBuffer(fs.readFileSync(files.png)));
  const pictures = () => js(`document.querySelectorAll('img.wd-image').length`);
  const before = await pictures();
  offered = await word.menuAt(await selectionAt());
  const pictureOffered = same(offered, false, false, true);
  await word.choose('Paste');
  const byMenu = await ok(until(async () => (await pictures()) === before + 1, 'the picture pasted from the menu', 6000));
  await wait(600);
  await js(SELECT);
  await collapse();
  await wait(250);
  await word.click(await word.middle(ribbon('Paste')));
  const byRibbon = await ok(until(async () => (await pictures()) === before + 2, 'the picture pasted from the ribbon', 6000));
  await wait(600);
  await js(SELECT);
  await collapse();
  await wait(250);
  await press(doc.webContents, 'V', { modifiers: ['control'] });
  const byKeys = await ok(until(async () => (await pictures()) === before + 3, 'the picture pasted from the keys', 6000));
  // No wider than the text it goes into.
  const fits = await js(`[...document.querySelectorAll('img.wd-image')].every((n) => n.getBoundingClientRect().width <= n.closest('.wd-block').getBoundingClientRect().width + 1)`);
  check('copy: a picture another program copied pastes into Documents from the right-click, the ribbon and Ctrl+V, no wider than the text',
    pictureOffered && byMenu && byRibbon && byKeys && fits, JSON.stringify({ offered, before, now: await pictures(), byMenu, byRibbon, byKeys, fits }));

  /* ── a text box and a password box ── */
  await js(BOXES);
  await clipboard().writeText('before');
  await js(`(() => { const b = document.getElementById('check-plain'); b.focus(); b.setSelectionRange(0, 5); return true; })()`);
  offered = await word.menuAt({ x: 256, y: 234 });
  await word.choose('Copy');
  const boxCopied = await ok(until(async () => (await words()) === 'alpha', 'the box\'s word', 4000));
  check('copy: a text box\'s right-click offers Cut, Copy and Paste, and Copy copies what is selected in it',
    same(offered, true, true, true) && boxCopied, JSON.stringify({ offered, onClipboard: await words() }));

  offered = await word.menuAt({ x: 256, y: 284 });
  await word.choose('Paste');
  const boxPasted = await ok(until(() => js(`document.getElementById('check-secret').value.includes('alpha')`), 'the words in the password box', 4000));
  check('copy: a password box\'s right-click offers Paste only, and Paste works',
    offered.Cut === undefined && offered.Copy === undefined && offered.Paste === true && boxPasted, JSON.stringify({ offered, boxPasted }));
  let complaints = await errorsIn(doc);
  check('copy: Documents reports nothing for its menus', complaints.length === 0, complaints.join(' | ') || 'nothing reported');

  /* ── Presentations ── */
  const deckFile = path.join(dir, 'copy-menus.pptx');
  fs.copyFileSync(files.pptx, deckFile);
  const slides = await open('slides', deckFile);
  const deck = hands(slides, { until, wait });
  const shapes = () => deck.js(`document.querySelectorAll('.sl-hit').length`);
  await until(async () => (await shapes()) > 0, 'the slide', 15000);
  await wait(500);
  await deck.js(GUARD);
  const shapeAt = () => deck.middle(`document.querySelector('.sl-hit')`);
  const bare = () => deck.js(`(() => { const r = document.querySelector('.sl-stage').getBoundingClientRect(); return { x: Math.round(r.left + 6), y: Math.round(r.top + 6) }; })()`);
  const count = await shapes();
  offered = await deck.menuAt(await shapeAt());
  const beforeCopy = same(offered, true, true, false);
  await deck.choose('Copy');
  await until(() => deck.js(`Boolean(document.querySelector('.rw-toast'))`), 'the copied note', 5000).catch(() => {});
  offered = await deck.menuAt(await shapeAt());
  const afterCopy = same(offered, true, true, true);
  await deck.choose('Paste');
  const added = await ok(until(async () => (await shapes()) === count + 1, 'the shape pasted', 6000));
  check('copy: a shape\'s right-click in Presentations copies it, and Paste, greyed until then, puts it on the slide',
    beforeCopy && afterCopy && added, JSON.stringify({ beforeCopy, afterCopy, count, now: await shapes() }));

  await wait(500);
  await deck.menuAt(await deck.middle(`[...document.querySelectorAll('.sl-hit')].at(-1)`));
  await deck.choose('Cut');
  const taken = await ok(until(async () => (await shapes()) === count, 'the shape cut', 6000));
  offered = await deck.menuAt(await bare());
  const onBare = same(offered, false, false, true);
  await deck.choose('Paste');
  const back = await ok(until(async () => (await shapes()) === count + 1, 'the shape pasted back', 6000));
  complaints = await errorsIn(slides);
  check('copy: Cut takes a shape off the slide, and the bare slide\'s right-click offers Paste',
    taken && onBare && back && complaints.length === 0, JSON.stringify({ taken, offered, back, complaints }));

  // The keys: a click chooses the shape, Ctrl+C takes it and Ctrl+V puts it down.
  await wait(500);
  const had0 = await shapes();
  await deck.click(await shapeAt());
  await wait(300);
  await clipboard().writeText('before');
  await press(slides.webContents, 'C', { modifiers: ['control'] });
  const asPicture = await ok(until(picture, 'the shape on the clipboard as a picture', 6000));
  const shapeSize = await pictureSize();
  await wait(400);
  await press(slides.webContents, 'V', { modifiers: ['control'] });
  const keyed = await ok(until(async () => (await shapes()) === had0 + 1, 'the shape pasted from the keys', 6000));
  check('copy: Ctrl+C then Ctrl+V in Presentations puts a copy of the chosen shape on the slide', keyed, JSON.stringify({ had: had0, now: await shapes() }));
  // Twice the shape's size on the slide, and its words drawn: not one colour.
  const inked = shapeSize && await (async () => {
    for (const item of await clipboard().read()) {
      if (!item.types.includes('image/png')) continue;
      const data = nativeImage.createFromBuffer(Buffer.from(await (await item.getType('image/png')).arrayBuffer())).toBitmap();
      const seen = new Set();
      for (let i = 0; i + 3 < data.length; i += 4) seen.add(data.readUInt32LE(i));
      return seen.size;
    }
    return 0;
  })();
  check('copy: a shape copied in Presentations is also on the clipboard as a picture of it, for other programs',
    asPicture && shapeSize.width < 2560 && shapeSize.height < 1440 && inked > 8, JSON.stringify({ asPicture, shapeSize, colours: inked }));

  // The same on a layout in Slide Master view, whose shapes are not a slide's.
  await deck.js(`[...document.querySelectorAll('.rw-tab')].find((n) => n.textContent.trim() === 'View')?.click(), 1`);
  await wait(300);
  await deck.js(`[...document.querySelectorAll('.rw-ribbon button')].find((n) => n.textContent.trim() === 'Slide Master')?.click(), 1`);
  await until(() => deck.js(`Boolean(document.querySelector('.sl-masterstrip')) && Boolean(document.querySelector('.sl-hit'))`), 'the layout on the stage', 10000);
  await wait(800);
  const onLayout = await shapes();
  await deck.menuAt(await shapeAt());
  await deck.choose('Copy');
  await wait(800);
  await deck.menuAt(await shapeAt());
  await deck.choose('Paste');
  const layoutPasted = await ok(until(async () => (await shapes()) === onLayout + 1, 'the shape pasted on the layout', 6000));
  complaints = await errorsIn(slides);
  check('copy: in Slide Master view a shape of the layout on the stage is copied and pasted', layoutPasted && complaints.length === 0,
    JSON.stringify({ had: onLayout, now: await shapes(), complaints }));

  /* ── Image ── */
  const image = await open('image', files.png);
  const paint = hands(image, { until, wait });
  await until(() => paint.js(`(document.querySelector('.im-canvas')?.width || 0) > 0`), 'the picture', 15000);
  await wait(500);
  await paint.js(GUARD);
  const canvas = () => paint.middle(`document.querySelector('.im-canvas')`);
  await clipboard().writeText('before');
  offered = await paint.menuAt(await canvas());
  const unpicked = same(offered, false, true, false);
  await paint.choose('Copy');
  const whole = await ok(until(picture, 'the picture on the clipboard', 6000));
  check('copy: the right-click on a picture in Image copies it, Cut greyed with nothing selected and Paste with no picture to paste',
    unpicked && whole, JSON.stringify({ offered, whole }));

  await press(image.webContents, 'A', { modifiers: ['control'] });
  await wait(500);
  // Cut takes from the chosen layer, as Delete does: choose the picture's own.
  await paint.js(`document.querySelector('.im-layer[data-layer="background"]')?.click(), 1`);
  await wait(300);
  await clipboard().writeText('before');
  offered = await paint.menuAt(await canvas());
  const picked = same(offered, true, true, false);
  await paint.choose('Cut');
  const cutPicture = await ok(until(picture, 'the cut selection on the clipboard', 6000));
  await wait(500);
  offered = await paint.menuAt(await canvas());
  const layers = () => paint.js(`Number(document.querySelector('.im-canvas-wrap')?.dataset.layers || 0)`);
  const had = await layers();
  await paint.choose('Paste');
  const layered = await ok(until(async () => (await layers()) === had + 1, 'the pasted layer', 6000));
  complaints = await errorsIn(image);
  check('copy: with a selection Cut puts it on the clipboard as a picture, and Paste adds it back as a layer',
    picked && cutPicture && offered.Paste === true && layered && complaints.length === 0,
    JSON.stringify({ picked, cutPicture, offered, had, now: await layers(), complaints }));

  await press(image.webContents, 'A', { modifiers: ['control'] });
  await wait(500);
  await clipboard().writeText('before');
  await press(image.webContents, 'X', { modifiers: ['control'] });
  const keyCut = await ok(until(picture, 'the selection cut from the keys', 6000));
  check('copy: Ctrl+X in Image puts the selection on the clipboard as a picture', keyCut, JSON.stringify({ types: (await clipboard().read()).map((i) => i.types) }));

  /* ── a message being written ── */
  const mail = await open('mail');
  const post = hands(mail, { until, wait });
  await until(() => post.js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the seeded account', 8000);
  await post.js(`document.querySelector('.ml-compose-cta button')?.click(), 1`);
  await until(() => post.js(`Boolean(document.querySelector('.ml-rich'))`), 'the message being written', 8000);
  await wait(500);
  await post.js(GUARD);
  await post.js(`(() => { const el = document.querySelector('.ml-rich'); el.focus(); const s = window.getSelection(); s.selectAllChildren(el); s.collapseToStart(); document.execCommand('insertText', false, 'Northwind figures'); return true; })()`);
  const pick = () => post.js(`(() => { const el = document.querySelector('.ml-rich'); const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); for (let n = walker.nextNode(); n; n = walker.nextNode()) { const at = n.textContent.indexOf('Northwind'); if (at < 0) continue; const r = document.createRange(); r.setStart(n, at); r.setEnd(n, at + 9); el.focus(); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); return true; } return false; })()`);
  const written = () => post.js(`document.querySelector('.ml-rich').textContent`);
  await clipboard().writeText('before');
  await pick();
  await wait(200);
  await press(mail.webContents, 'C', { modifiers: ['control'] });
  const mailKeyed = await ok(until(async () => (await words()) === 'Northwind', 'the word from a message', 4000));
  await clipboard().writeText('before');
  await pick();
  await wait(200);
  offered = await post.menuAt(await post.middle(`window.getSelection().getRangeAt(0)`));
  await post.choose('Copy');
  const mailCopied = await ok(until(async () => (await words()) === 'Northwind', 'the word from the menu', 4000));
  await clipboard().writeText('Contoso');
  await pick();
  await wait(200);
  await post.menuAt(await post.middle(`window.getSelection().getRangeAt(0)`));
  await post.choose('Paste');
  const mailPasted = await ok(until(async () => (await written()).includes('Contoso figures'), 'the words pasted into the message', 5000));
  complaints = await errorsIn(mail);
  check('copy: in a message being written Ctrl+C copies, and its right-click offers Cut, Copy and Paste, which work',
    mailKeyed && same(offered, true, true, true) && mailCopied && mailPasted && complaints.length === 0,
    JSON.stringify({ mailKeyed, offered, mailCopied, mailPasted, written: (await written()).slice(0, 80), complaints }));

  /* ── a PDF page's text ── */
  const pdfFile = path.join(dir, 'copy-menus.pdf');
  const made = new PdfDocument({ title: 'Copy check' });
  made.addPage().text('Sales rose in every region this quarter.', 72, 120, { font: 'Helvetica', size: 16 });
  fs.writeFileSync(pdfFile, made.toBuffer());
  const pdf = await open('pdf', pdfFile);
  const page = hands(pdf, { until, wait });
  const span = `[...document.querySelectorAll('.textLayer span')].find((n) => n.textContent.includes('Sales'))`;
  await until(() => page.js(`Boolean(${span})`), 'the page\'s words', 15000);
  await wait(500);
  await page.js(GUARD);
  await clipboard().writeText('before');
  const chosen = await page.js(`(() => { const n = ${span}; const r = document.createRange(); r.selectNodeContents(n); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); return s.toString(); })()`);
  offered = await page.menuAt(await page.middle(span));
  await page.choose('Copy');
  const fromPage = await ok(until(async () => (await words()) === chosen, 'the page\'s words on the clipboard', 4000));
  complaints = await errorsIn(pdf);
  check('copy: the right-click on a PDF page\'s words copies them, Cut and Paste greyed',
    same(offered, false, true, false) && fromPage && complaints.length === 0,
    JSON.stringify({ offered, chosen, onClipboard: await words(), complaints }));

  await clipboard().writeText('before');
  await page.js(`(() => { const r = document.createRange(); r.selectNodeContents(${span}); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); return true; })()`);
  await wait(200);
  await press(pdf.webContents, 'C', { modifiers: ['control'] });
  const pageKeyed = await ok(until(async () => (await words()) === chosen, 'the page\'s words from the keys', 4000));
  check('copy: Ctrl+C on a PDF page\'s words copies them', pageKeyed, JSON.stringify({ chosen, onClipboard: await words() }));
}

const GUARD = `(() => {
  window.__copies = [];
  for (const type of ['copy', 'cut']) window.addEventListener(type, (e) => { window.__copies.push({ type, taken: e.defaultPrevented }); e.preventDefault(); });
  return true;
})()`;

// The first word of five letters or more in the document, selected.
const SELECT = `(() => {
  for (const block of document.querySelectorAll('.wd-block[data-block]')) {
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const found = /[A-Za-z]{5,}/.exec(node.textContent);
      if (!found) continue;
      block.closest('[contenteditable="true"]')?.focus();
      const range = document.createRange();
      range.setStart(node, found.index);
      range.setEnd(node, found.index + found[0].length);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      return { word: found[0], block: Number(block.dataset.block), text: block.textContent };
    }
  }
  return null;
})()`;

export async function verifyCopy(h, { dir, files, press }) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const was = clipboard();
  const stand = memoryClipboard();
  let refusing = false;
  useClipboard({
    ...stand,
    kind: stand.kind,
    read: () => stand.read(),
    readText: () => stand.readText(),
    write: (items) => (refusing ? Promise.reject(new Error('held by another program')) : stand.write(items)),
    writeText: (text) => (refusing ? Promise.reject(new Error('held by another program')) : stand.writeText(text)),
    clear: () => stand.clear(),
  });
  const copyFile = path.join(dir, 'copy-check.docx');
  try {
    fs.copyFileSync(files.docx, copyFile);
    const win = await open('word', copyFile);
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.wd-block[data-block]').length > 0`), 'the document', 10000);
    await wait(500);
    await js(GUARD);
    const textOf = (block) => js(`document.querySelector('.wd-block[data-block="${block}"]')?.textContent || ''`);
    const seen = () => js(`window.__copies.splice(0)`);

    await clipboard().writeText('before');
    const first = await js(SELECT);
    await wait(200);
    await press(win.webContents, 'C', { modifiers: ['control'] });
    const copiedIt = await ok(until(async () => (await clipboard().readText()) === first.word, 'the word on the clipboard', 4000));
    const copySeen = await seen();
    check('copy: Ctrl+C in Documents puts the words on the clipboard through the service, and the page takes the event from the browser',
      copiedIt && copySeen.length === 1 && copySeen[0].type === 'copy' && copySeen[0].taken === true && (await textOf(first.block)) === first.text,
      JSON.stringify({ word: first.word, onClipboard: await clipboard().readText(), seen: copySeen }));

    // The clipboard holds something else: with the word already there, the cut would be safe to make.
    await clipboard().writeText('before');
    refusing = true;
    await js(SELECT);
    await wait(200);
    await press(win.webContents, 'X', { modifiers: ['control'] });
    const told = await ok(until(() => js(`Boolean(document.querySelector('.rw-toast.bad'))`), 'the message that it failed', 5000));
    await wait(400);
    const said = await js(`document.querySelector('.rw-toast.bad')?.textContent || ''`);
    check('copy: a cut the clipboard will not take says so and leaves the words in the document',
      told && (await textOf(first.block)) === first.text,
      JSON.stringify({ told, said, text: await textOf(first.block) }));
    refusing = false;
    await seen();

    await clipboard().writeText('before');
    await js(SELECT);
    await wait(200);
    await press(win.webContents, 'X', { modifiers: ['control'] });
    const cutOut = await ok(until(async () => (await textOf(first.block)) !== first.text, 'the word cut out', 5000));
    const cutSeen = await seen();
    check('copy: Ctrl+X in Documents takes the words out once they are on the clipboard',
      cutOut && (await clipboard().readText()) === first.word && (await textOf(first.block)) === first.text.replace(first.word, '')
        && cutSeen.length === 1 && cutSeen[0].type === 'cut' && cutSeen[0].taken === true,
      JSON.stringify({ onClipboard: await clipboard().readText(), text: await textOf(first.block), seen: cutSeen }));

    // The one message the refusal above was there to bring is not a complaint.
    const complaints = (await errorsIn(win)).filter((c) => c !== said);
    check('copy: the window reports nothing else', complaints.length === 0, complaints.join(' | ') || 'nothing reported');

    await clipboard().writeText('before');
    const image = await open('image', files.png);
    const look = (code) => image.webContents.executeJavaScript(code);
    await until(() => look(`(document.querySelector('.im-canvas')?.width || 0) > 0`), 'the picture', 15000);
    await wait(500);
    const size = await look(`(() => { const c = document.querySelector('.im-canvas'); return { width: c.width, height: c.height }; })()`);
    await press(image.webContents, 'A', { modifiers: ['control'] });
    await wait(400);
    await press(image.webContents, 'C', { modifiers: ['control'] });
    const held = async () => (await clipboard().read()).some((item) => item.types.includes('image/png'));
    const took = await ok(until(held, 'the selection on the clipboard', 6000));
    const toasts = () => look(`[...document.querySelectorAll('.rw-toast')].map((n) => ({ bad: n.classList.contains('bad'), text: n.textContent }))`);
    await until(async () => (await toasts()).length > 0, 'the message', 5000).catch(() => {});
    const messages = await toasts();
    const errors = await errorsIn(image);
    check('copy: Ctrl+A then Ctrl+C in Image puts the selection on the clipboard as a picture and says so',
      took && messages.length > 0 && messages.every((m) => !m.bad) && errors.length === 0,
      JSON.stringify({ took, size, messages, errors }));
    await verifyMenus(h, { dir, files, press });
    await verifyPictures(h, { dir, files, press });
  } finally {
    refusing = false;
    useClipboard(was);
  }
}
