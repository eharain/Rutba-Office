// The file a window is known by (B275), in every app that saves one. Saved
// under another name, or saved for the first time, the window comes forward
// for the file it holds now, and the file it was opened on opens in a window of
// its own. A name another window holds is not saved over. Run alone with
// RUTBA_VERIFY_ONLY=windowfile.
import fs from 'node:fs';
import path from 'node:path';
import { BrowserWindow } from 'electron';
import { buildDocx } from '@rutba/ooxml/build';

/**
 * @param {object} h the harness: open, check, until, wait, press
 * @param {{ dir: string, files: object }} args where the files are made, and the fixtures
 */
export async function verifyWindowFile({ open, check, until, wait, press }, { dir, files }) {
  const root = path.join(dir, 'window-file');
  fs.mkdirSync(root, { recursive: true });
  const js = (win, code) => win.webContents.executeJavaScript(code);
  const answer = (file) => globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: file });
  const own = (from, name) => { const to = path.join(root, name); fs.copyFileSync(from, to); return to; };
  const size = (file) => { try { return fs.statSync(file).size; } catch { return 0; } };
  /** The window a file opens in, asked as the launcher and the other apps ask. */
  const opensIn = (win, app, file) => js(win, `window.rutbaOffice.win.create(${JSON.stringify({ app, file })}).then((r) => r.id)`);
  const shut = (id) => { const w = BrowserWindow.fromId(id); if (w && !w.isDestroyed()) w.destroy(); };

  /** Save As in one app, then both names opened again. */
  const saved = async (app, { from = null, to, ready, menu = false }) => {
    const says = from ? 'saved under another name, the window is known by that name and the first file opens in a window of its own' : 'saved for the first time, the window is known by its name';
    try {
      const win = await open(app, from);
      await until(() => js(win, `Boolean(document.querySelector(${JSON.stringify(ready)}))`), `${app} ready`, 20000);
      await wait(500);
      answer(to);
      if (menu) {
        await js(win, `document.querySelector('.rw-appmark').click(), 1`);
        await until(() => js(win, `[...document.querySelectorAll('.rw-menu button')].some((b) => /^save as/i.test(b.textContent.trim()))`), 'the Save As item', 4000);
        await js(win, `[...document.querySelectorAll('.rw-menu button')].find((b) => /^save as/i.test(b.textContent.trim())).click(), 1`);
      } else await press(win.webContents, 'S', { modifiers: ['control', 'shift'] });
      const written = await until(() => size(to) > 0, 'the file', 15000).then(() => true).catch(() => false);
      await wait(1000);
      const now = await opensIn(win, app, to);
      const first = from ? await opensIn(win, app, from) : null;
      check(`${app}: ${says}`, written && now === win.id && (!from || first !== win.id), JSON.stringify({ written, window: win.id, now, first }));
      for (const id of new Set([now, first])) if (id && id !== win.id) shut(id);
      return win;
    } catch (err) {
      check(`${app}: ${says}`, false, err?.message || String(err));
      return null;
    }
  };

  const letter = path.join(root, 'Letter.docx');
  const other = path.join(root, 'Other.docx');
  fs.writeFileSync(letter, buildDocx({ paragraphs: ['A letter'] }));
  fs.writeFileSync(other, buildDocx({ paragraphs: ['Another letter'] }));
  const page = '.wd-page [data-block]';
  const word = await saved('word', { from: letter, to: path.join(root, 'Letter.rtf'), ready: page });
  if (word && !word.isDestroyed()) {
    const holder = await open('word', other);
    await until(() => js(holder, `Boolean(document.querySelector('${page}'))`), 'the other letter', 10000).catch(() => false);
    const before = fs.readFileSync(other);
    answer(other);
    await press(word.webContents, 'S', { modifiers: ['control', 'shift'] });
    // A label newer than the lang-en copy Office carries shows as its key's name until that copy is made again.
    const told = await until(() => js(word, `(window.__badToasts || []).some((s) => /That file is open in a window\\. Close it first\\.|file open window/.test(s))`), 'the refusal', 8000).then(() => true).catch(() => false);
    const kept = Buffer.compare(fs.readFileSync(other), before) === 0;
    const title = await js(word, `document.querySelector('.rw-doctitle')?.textContent || ''`);
    check('word: Save As over a file open in another window is refused, and both files are left as they were',
      told && kept && title.includes('Letter.rtf'), JSON.stringify({ told, kept, title, said: await js(word, 'window.__badToasts') }));
  }
  await saved('word', { to: path.join(root, 'New letter.docx'), ready: page });
  await saved('sheets', { from: own(files.xlsx, 'Sales.xlsx'), to: path.join(root, 'Sales two.xlsx'), ready: '.sh' });
  await saved('slides', { from: own(files.pptx, 'Deck.pptx'), to: path.join(root, 'Deck two.pptx'), ready: '.rw-doctitle' });
  if (files.png) await saved('image', { from: own(files.png, 'Picture.png'), to: path.join(root, 'Picture.rimg'), ready: '.im-canvas' });
  await saved('video', { to: path.join(root, 'Film.rvid'), ready: '.vd-editor' });

  if (word && !word.isDestroyed()) {
    const pdf = path.join(root, 'Letter.pdf');
    answer(pdf);
    await press(word.webContents, 'S', { modifiers: ['control', 'shift'] });
    await until(() => size(pdf) > 0, 'a PDF to open', 15000).catch(() => false);
    await wait(500);
    await saved('pdf', { from: pdf, to: path.join(root, 'Letter two.pdf'), ready: '.pdf-thumb' });
    const shop = path.join(root, 'Shop.rbase');
    await js(word, `window.rutbaOffice.base.create({ file: ${JSON.stringify(shop)} }).then((s) => window.rutbaOffice.base.close({ id: s.id }))`);
    await saved('base', { from: shop, to: path.join(root, 'Shop two.rbase'), ready: '.rw-appmark', menu: true });
  }
}
