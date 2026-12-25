// Presentations: Ctrl+S with a text box, a table's cell or the notes still being typed in (B220). The file was
// written without those words. It takes them now, and the box stays open with the caret in it.
// Run alone with RUTBA_VERIFY_ONLY=deck-save-words.
import fs from 'node:fs';
import path from 'node:path';
import { buildPptx, Deck } from '@rutba/presentation';
import { deckWindow, onDisk } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, doc */
export async function verifyDeckSaveWords(h, { dir }) {
  const { check, until, wait, doc } = h;
  const file = path.join(dir, 'deck-save-words.pptx');
  const slideOnDisk = () => onDisk(doc, file, (m) => JSON.stringify(m.slide), { slide: 0 });
  try {
    const d = Deck.open(buildPptx({ title: 'Plan', slides: [{ layout: 'title', title: 'Spring', body: ['One'] }] }));
    d.addTable(0, { rows: 2, cols: 2, cells: [['Tea', ''], ['', '']] });
    fs.writeFileSync(file, Buffer.from(await d.save()));
    const deck = await deckWindow(h, file);
    const saves = async (words) => {
      await deck.js('(window.__said.length = 0, 1)');
      await deck.saveKey();
      const said = await deck.saysSaved(path.basename(file));
      return { said, file: (await slideOnDisk()).includes(words), unsaved: await deck.unsaved() };
    };

    await deck.openBox('.sl-hit[data-shape]');
    await deck.type(' sale');
    const box = await saves('Spring sale');
    box.open = await deck.boxOpen();
    check('presentations: Ctrl+S with a text box open saves its words, and the box stays open', box.said && box.file && !box.unsaved && box.open?.includes('Spring sale'), JSON.stringify(box));
    await deck.type(' week');
    const on = await saves('Spring sale week');
    on.open = await deck.boxOpen();
    check('presentations: typing goes on in that box, and the next Ctrl+S saves it too', on.said && on.file && on.open?.includes('Spring sale week'), JSON.stringify(on));
    await deck.js(`document.querySelector('.sl-editor [contenteditable="true"], .sl-editor')?.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), 1`);
    await until(async () => (await deck.boxOpen()) === null, 'the box to close', 4000).catch(() => {});
    const left = { held: deck.slide().includes('Spring sale week'), unsaved: await deck.unsaved() };
    check('presentations: left with nothing more typed, the words stay and the file is still saved', left.held && !left.unsaved, JSON.stringify(left));

    await deck.openBox('.sl-cell-hit[data-row="0"][data-col="0"]');
    await deck.type(' and cake');
    const cell = await saves('Tea and cake');
    check('presentations: Ctrl+S with a table\'s cell open saves its words', cell.said && cell.file, JSON.stringify(cell));
    await deck.js(`document.querySelector('.sl-editor [contenteditable="true"], .sl-editor')?.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), 1`);
    await wait(300);

    // The notes under the slide go to the document a little after the typing stops: the save comes before that.
    const put = (sel) => deck.js(`(() => { const b = document.querySelector(${JSON.stringify(sel)}); if (!b) return false; b.focus(); b.setSelectionRange(b.value.length, b.value.length); return true; })()`);
    await until(() => deck.js(`Boolean(document.querySelector('[data-role="slide-notes"]'))`), 'the notes', 5000);
    await put('[data-role="slide-notes"]');
    deck.wc.insertText('Thank the staff');
    await until(() => deck.js(`document.querySelector('[data-role="slide-notes"]').value.includes('Thank the staff')`), 'the notes typed', 2000);
    const notes = await saves('Thank the staff');
    check('presentations: Ctrl+S just after typing notes saves the notes', notes.said && notes.file && !notes.unsaved, JSON.stringify(notes));
  } catch (err) {
    check('presentations: the checks of saving with words open ran', false, err.message);
  }
}
