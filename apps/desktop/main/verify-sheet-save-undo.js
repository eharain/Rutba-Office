// Worksheets: Undo after a save, then another save (B245). The window showed the old value again and said it
// had saved, but the file kept the value that was undone. The file, the recovery copy and a copy made with
// Save As have what the window shows, after Undo and after Redo.
// Run alone with RUTBA_VERIFY_ONLY=sheet-save-undo.
import fs from 'node:fs';
import path from 'node:path';
import { buildXlsx } from '@rutba/ooxml/build';
import { bookWindow, cellOf, onDisk } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, typeText, doc */
export async function verifySheetSaveUndo(h, { dir }) {
  const { check, until, wait, press, doc } = h;
  const text = (ref) => (m) => cellOf(m, ref)?.text ?? '';
  try {
    const file = path.join(dir, 'save-undo.xlsx');
    fs.writeFileSync(file, buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept', 'Old words'], ['', 5]] }] }));
    const book = await bookWindow(h, file);
    const inFile = () => onDisk(doc, file, text('B1'));
    // The key, then the mark of unsaved work gone and the file written.
    const save = async () => {
      const before = fs.statSync(file).mtimeMs;
      await wait(50);
      await book.saveKey();
      await until(() => fs.statSync(file).mtimeMs !== before, 'the file to be written', 15000);
      await until(async () => !(await book.unsaved()), 'the window to have saved', 8000);
    };
    const shows = (words) => until(() => book.textOf('B1') === words, `B1 to show ${words}`, 5000);

    await book.begin('B1', 'New words');
    await press(book.wc, 'Return');
    await shows('New words');
    await save();
    const first = await inFile();
    await press(book.wc, 'z', { modifiers: ['control'] });
    await shows('Old words');
    await wait(300);
    await doc.autosave({ now: true });
    const left = (await doc.recoverable()).find((e) => e.from === file);
    let copy = null;
    if (left) {
      const s = await doc.recover({ file: left.file });
      try { copy = text('B1')(doc.model({ id: s.id })); } finally { doc.close({ id: s.id }); }
    }
    check('sheets: the recovery copy made after Undo has the value the window shows', first === 'New words' && copy === 'Old words', JSON.stringify({ first, copy }));
    await save();
    const undone = await inFile();
    check('sheets: save, Undo and save again leaves in the file what the window shows', undone === 'Old words', JSON.stringify({ undone }));

    await press(book.wc, 'y', { modifiers: ['control'] });
    await shows('New words');
    await save();
    const redone = await inFile();
    check('sheets: Redo and another save puts the value in the file again', redone === 'New words', JSON.stringify({ redone }));

    await press(book.wc, 'z', { modifiers: ['control'] });
    await shows('Old words');
    const other = path.join(dir, 'save-undo-copy.xlsx');
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: other });
    await book.saveAsKey();
    const said = await book.saysSaved('save-undo-copy.xlsx');
    if (globalThis.__rutbaCheckDialogAnswers) globalThis.__rutbaCheckDialogAnswers.length = 0; // not left for another check
    const as = { said, copy: fs.existsSync(other) ? await onDisk(doc, other, text('B1')) : null, first: await inFile() };
    check('sheets: Save As after Undo writes what the window shows', said && as.copy === 'Old words' && as.first === 'New words', JSON.stringify(as));
  } catch (err) {
    check('sheets: the checks of Undo after a save ran', false, err.message);
  }
}
