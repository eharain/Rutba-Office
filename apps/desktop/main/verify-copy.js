// Copy and Cut with the keyboard, in Documents: the words reach the clipboard
// through the copy service, a cut takes them out only once they are there, and
// a clipboard that will not take them says so and leaves the words where they
// are. In Image, a copied selection reaches the clipboard as a picture. Run
// alone with RUTBA_VERIFY_ONLY=copy.
//
// The window has a guard of its own behind the page's handlers, which cancels
// every copy and cut: should the page ever leave one to the browser, the check
// fails and nothing reaches the computer's clipboard.

import fs from 'node:fs';
import path from 'node:path';
import { clipboard, useClipboard, memoryClipboard } from '@rutba/office-shell/electron/clipboard';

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
  } finally {
    refusing = false;
    useClipboard(was);
  }
}
