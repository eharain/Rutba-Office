// Word: Save As in the Documents app menu (2.18.0, A3.7). In 2.17.1 the
// menu behind the app mark had Open and Save as Template but no Save As, so
// a copy under a new name was only Ctrl+Shift+S away. Now Save as… sits
// beside them, writes the document under the name chosen, and the window
// goes on with the new file. Run alone with RUTBA_VERIFY_ONLY=wordsaveas.
// A new document saved as Rich Text is written as one and opens again (B130).
// Saved as Rich Text, the window goes on with the .rtf: Ctrl+S writes it, and
// the .docx it was is left as it was (B205).
import fs from 'node:fs';
import path from 'node:path';
import { OoxmlPackage } from '@rutba/ooxml';
import { buildDocx } from '@rutba/ooxml/build';

/**
 * @param {object} h the harness: open, check, until, wait, press, errorsIn
 * @param {{ dir: string }} args where the fixture is written
 */
export async function verifyWordSaveAs({ open, check, until, wait, press, errorsIn }, { dir }) {
  const file = path.join(dir, 'rota.docx');
  const copy = path.join(dir, 'rota-december.docx');
  fs.writeFileSync(file, buildDocx({ paragraphs: ['Rota for November', 'Sam opens on Mondays.'] }));
  const original = fs.readFileSync(file);
  let win = null;
  try {
    win = await open('word', file);
    const wc = win.webContents;
    const js = (code) => wc.executeJavaScript(code);
    const items = () => js(`[...document.querySelectorAll('.rw-menu button')].map((b) => b.textContent.trim())`);
    await until(() => js(`Boolean(document.querySelector('.wd-page [data-block="1"]'))`), 'the paragraphs', 8000);

    // A word changed, then the menu behind the app mark.
    await js(`(() => {
      const el = document.querySelector('.wd-page [data-block="0"]');
      const t = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode();
      document.querySelector('.wd-page').focus();
      const r = document.createRange(); r.setStart(t, 9); r.setEnd(t, 17);
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
      document.querySelector('.wd-page').dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      return 1;
    })()`);
    await wait(200);
    for (const ch of 'December') {
      wc.sendInputEvent({ type: 'keyDown', keyCode: ch });
      wc.sendInputEvent({ type: 'char', keyCode: ch });
      wc.sendInputEvent({ type: 'keyUp', keyCode: ch });
      await wait(40);
    }
    await until(() => js(`document.querySelector('.wd-page [data-block="0"]')?.textContent === 'Rota for December'`), 'the word typed', 3000).catch(() => false);
    await js(`document.querySelector('.rw-appmark').click(), 1`);
    await until(async () => (await items()).some((s) => s.startsWith('Save as…')), 'the Save as item', 4000).catch(() => false);
    const listed = await items();
    const where = (label) => listed.findIndex((s) => s.startsWith(label) && !s.startsWith(label + ' '));
    const at = where('Save as…');
    // Save as Strict Open XML Document… (2.19.0) sits between them.
    check('word: the app menu offers Save as… beside Open… and Save as Template…',
      at > where('Open…') && where('Open…') >= 0 && listed[at + 1]?.startsWith('Save as Strict Open XML Document…') && listed[at + 2]?.startsWith('Save as Template…'),
      JSON.stringify(listed.slice(0, 8)));

    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: copy });
    await js(`[...document.querySelectorAll('.rw-menu button')].find((b) => b.textContent.trim().startsWith('Save as…') && !b.textContent.includes('Template'))?.click(), 1`);
    let words = '';
    const written = await until(() => {
      try {
        words = OoxmlPackage.read(fs.readFileSync(copy)).text('word/document.xml');
        return words.includes('Rota for December') || (words.includes('Rota for ') && words.includes('December'));
      } catch { return false; }
    }, 'the copy written', 6000).then(() => true).catch(() => false);
    const untouched = Buffer.compare(fs.readFileSync(file), original) === 0;
    const title = await until(() => js(`document.title.includes('rota-december') || document.body.textContent.includes('rota-december')`), 'the window on the copy', 4000).then(() => true).catch(() => false);
    check('word: Save as… writes the document under the new name, leaves the first file as it was, and the window goes on with the copy',
      written && untouched && title, JSON.stringify({ written, untouched, title }));

    // A new, blank document, saved as Rich Text and opened again.
    const rich = path.join(dir, 'rota-new.rtf');
    const fresh = await open('word', null);
    const fjs = (code) => fresh.webContents.executeJavaScript(code);
    await until(() => fjs(`Boolean(document.querySelector('.wd-page [data-block]'))`), 'the blank page', 8000);
    await fjs(`(() => {
      const page = document.querySelector('.wd-page');
      page.focus();
      const r = document.createRange(); r.selectNodeContents(page.querySelector('[data-block="0"]')); r.collapse(false);
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
      page.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      return 1;
    })()`);
    await until(() => fjs(`(() => { const p = document.querySelector('.wd-page'); return Boolean(p && p.isContentEditable && document.activeElement === p); })()`), 'the page to be editable and focused', 6000).catch(() => {});
    fresh.webContents.insertText('Rota for the new year');
    await until(() => fjs(`/Rota for the new year/.test(document.querySelector('.wd-page')?.textContent || '')`), 'the text typed', 6000);
    await fjs(`document.querySelector('.rw-appmark').click(), 1`);
    await until(() => fjs(`[...document.querySelectorAll('.rw-menu button')].some((b) => b.textContent.trim().startsWith('Save as…'))`), 'the Save as item', 4000).catch(() => false);
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: rich });
    await fjs(`[...document.querySelectorAll('.rw-menu button')].find((b) => b.textContent.trim().startsWith('Save as…') && !b.textContent.includes('Template'))?.click(), 1`);
    let head = '';
    const saved = await until(() => {
      try {
        head = fs.readFileSync(rich, 'latin1');
        return head.startsWith('{\\rtf1') && head.includes('Rota for the new year');
      } catch { return false; }
    }, 'the Rich Text file', 6000).then(() => true).catch(() => false);
    let shown = false;
    if (saved) {
      const again = await open('word', rich);
      shown = await until(() => again.webContents.executeJavaScript(`/Rota for the new year/.test(document.querySelector('.wd-page')?.textContent || '')`), 'the file opened again', 8000).then(() => true).catch(() => false);
    }
    check('word: a new document saved as Rich Text (.rtf) is written as one and opens again with its words',
      saved && shown, JSON.stringify({ saved, shown, head: head.slice(0, 40) }));
    // A document of the person's own, saved as Rich Text, then typed in and saved.
    const plan = path.join(dir, 'plan.docx');
    const planRich = path.join(dir, 'plan.rtf');
    fs.writeFileSync(plan, buildDocx({ paragraphs: ['Plan for the spring'] }));
    const planBefore = fs.readFileSync(plan);
    const third = await open('word', plan);
    const tjs = (code) => third.webContents.executeJavaScript(code);
    const caretAtEnd = () => tjs(`(() => {
      const page = document.querySelector('.wd-page');
      page.focus();
      const r = document.createRange(); r.selectNodeContents(page.querySelector('[data-block="0"]')); r.collapse(false);
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
      page.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      return 1;
    })()`);
    const read = (file) => { try { return fs.readFileSync(file, 'latin1'); } catch { return ''; } };
    await until(() => tjs(`Boolean(document.querySelector('.wd-page [data-block="0"]'))`), 'the paragraph', 8000);
    await tjs(`document.querySelector('.rw-appmark').click(), 1`);
    await until(() => tjs(`[...document.querySelectorAll('.rw-menu button')].some((b) => b.textContent.trim().startsWith('Save as…'))`), 'the Save as item', 4000).catch(() => false);
    // Every notice is kept as it shows: one stays only a few seconds, less than a busy machine may take to look.
    await tjs(`(() => { window.__said = []; new MutationObserver(() => { for (const n of document.querySelectorAll('.rw-toast')) window.__said.push(n.textContent); }).observe(document.body, { childList: true, subtree: true }); return 1; })()`);
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: planRich });
    await tjs(`[...document.querySelectorAll('.rw-menu button')].find((b) => b.textContent.trim().startsWith('Save as…') && !b.textContent.includes('Template'))?.click(), 1`);
    const made = await until(() => read(planRich).includes('Plan for the spring'), 'the Rich Text file', 6000).then(() => true).catch(() => false);
    // A label newer than the lang-en copy Office carries shows as its key's name until that copy is made again.
    const said = await until(() => tjs(`(window.__said || []).some((s) => /^RTF cannot hold everything\\. Saving now writes the RTF file\\.$|^format cannot hold$/.test(s.trim()))`), 'what is said about the format', 4000).then(() => true).catch(() => false);
    const notices = await tjs(`[...new Set(window.__said || [])]`);
    await caretAtEnd();
    await wait(200);
    third.webContents.insertText(' and the summer');
    await until(() => tjs(`/and the summer/.test(document.querySelector('.wd-page')?.textContent || '')`), 'the words typed', 6000).catch(() => false);
    await wait(300);
    // Read after the edit has been answered: that answer is what put the first file back before.
    const named = await tjs(`document.querySelector('.rw-doctitle')?.textContent || ''`);
    await press(third.webContents, 'S', { modifiers: ['control'] });
    const later = await until(() => read(planRich).includes('and the summer'), 'the later words in the .rtf', 6000).then(() => true).catch(() => false);
    const kept = Buffer.compare(fs.readFileSync(plan), planBefore) === 0;
    check('word: saved as Rich Text, the window goes on with the .rtf: Ctrl+S writes it, the .docx is left as it was, and what the format cannot hold is said',
      made && said && later && kept && named.includes('plan.rtf'), JSON.stringify({ made, said, later, kept, named, notices }));

    const complaints = [...await errorsIn(win), ...await errorsIn(fresh), ...await errorsIn(third)];
    check('word: the Save As checks report nothing', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('word: the Save As checks ran', false, err?.message || String(err));
  }
}
