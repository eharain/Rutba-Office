// Documents: a plain text file with an ending of its own (B215). A .log opened and Ctrl+S refused it; it is
// written back as the text it is. A password set on such a file could not be taken off again: the Encrypt box
// kept OK grey with nothing typed. It offers to remove it now.
// Run alone with RUTBA_VERIFY_ONLY=word-plain-file.
import fs from 'node:fs';
import path from 'node:path';
import { pageWindow } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, typeText, errorsIn, doc */
export async function verifyWordPlainFile(h, { dir }) {
  const { check, until, wait, typeText, errorsIn, doc } = h;
  const ok = (p) => p.then(() => true, () => false);
  try {
    const file = path.join(dir, 'server.log');
    fs.writeFileSync(file, 'First line\nSecond line\n');
    const page = await pageWindow(h, file);
    const { js } = page;
    // Two lines with no empty one between them are one paragraph: the caret is after the second.
    await typeText(page.wc, ' more');
    await until(() => page.unsaved(), 'the unsaved mark', 4000);
    await wait(300);
    await page.saveKey();
    const said = await page.saysSaved('server.log');
    const kept = { said, text: fs.readFileSync(file, 'utf8'), errors: await errorsIn(page.w), unsaved: await page.unsaved() };
    check('word: Ctrl+S writes a .log back as the text it is', said && kept.text === 'First line\nSecond line more\n' && kept.errors.length === 0 && !kept.unsaved, JSON.stringify(kept));

    const there = (sel) => ok(until(() => js(`Boolean(document.querySelector(${JSON.stringify(sel)}))`), sel, 5000));
    const click = (sel) => js(`(() => { const e = document.querySelector(${JSON.stringify(sel)}); e?.click(); return Boolean(e); })()`);
    const fill = async (sel, text) => { await js(`document.querySelector(${JSON.stringify(sel)}).focus(), 1`); await page.wc.insertText(text); await wait(100); };
    await click('.rw-appmark');
    await until(() => js(`[...document.querySelectorAll('.rw-menu button')].some((n) => n.textContent.trim() === 'Info')`), 'the Info item', 5000);
    await js(`[...document.querySelectorAll('.rw-menu button')].find((n) => n.textContent.trim() === 'Info').click(), 1`);
    const encrypt = async () => {
      await there('.pw-card-tile');
      await click('.pw-card-tile');
      await there('.pw-menu-item[data-item="encrypt"]');
      await click('.pw-menu-item[data-item="encrypt"]');
      return there('.pw-set-password');
    };
    const held = () => Boolean(doc.meta({ id: page.id }).holdsPassword);
    await encrypt();
    await fill('.pw-set-password', 'Basalt 42!');
    await fill('.pw-set-again', 'Basalt 42!');
    await click('.pw-set-ok');
    const set = await ok(until(held, 'the password held', 5000));
    await wait(400);
    await encrypt();
    // The file itself needs no password to open, and the box does not say it does (B208).
    const box = await js(`({ says: Boolean(document.querySelector('.pw-set-current')), ready: document.querySelector('.pw-set-ok')?.disabled === false })`);
    await click('.pw-set-ok');
    const off = await ok(until(() => !held(), 'the password gone', 5000));
    check('word: a password set on a plain text file can be taken off again in the Encrypt box', set && !box.says && box.ready && off, JSON.stringify({ set, ...box, off }));
  } catch (err) {
    check('word: the checks of a plain text file ran', false, err.message);
  }
}
