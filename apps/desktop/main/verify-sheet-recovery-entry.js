// Worksheets: an entry still open in its cell is in the recovery copy (S72). A crash with a long entry half
// typed left nothing of it. The window tells the service what is typed as it is typed; plain words, and words
// with looks of their own. Given up with Esc, it is in no copy.
// Run alone with RUTBA_VERIFY_ONLY=sheet-recovery-entry.
import fs from 'node:fs';
import path from 'node:path';
import { buildXlsx } from '@rutba/ooxml/build';
import { bookWindow, cellOf } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, typeText, doc */
export async function verifySheetRecoveryEntry(h, { dir }) {
  const { check, wait, press, doc } = h;
  const write = (name) => {
    const file = path.join(dir, `recovery-entry-${name}.xlsx`);
    fs.writeFileSync(file, buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept', 'Old words'], ['', 5]] }] }));
    return file;
  };
  // The copy a crash now would leave of this workbook, opened as the start screen opens it.
  const copyOf = async (file, read) => {
    await wait(700);
    await doc.autosave({ now: true });
    const left = (await doc.recoverable()).find((e) => e.from === file);
    if (!left) return null;
    const s = await doc.recover({ file: left.file });
    try { return read(doc.model({ id: s.id })); } finally { doc.close({ id: s.id }); }
  };
  try {
    const file = write('plain');
    const book = await bookWindow(h, file);
    await book.begin('B1', ' and a long tale', { f2: true });
    const plain = { copy: await copyOf(file, (m) => cellOf(m, 'B1')?.text), open: await book.editor(), cell: book.textOf('B1') };
    check('sheets: an entry still open in its cell is in the recovery copy, and stays open', plain.copy === 'Old words and a long tale' && plain.open === 'Old words and a long tale' && plain.cell === 'Old words', JSON.stringify(plain));
    const untouched = await book.editor();
    await press(book.wc, 'Escape');
    const given = { untouched, copy: await copyOf(file, (m) => cellOf(m, 'B1')?.text), cell: book.textOf('B1') };
    check('sheets: an entry given up with Esc is in no copy', given.copy === null && given.cell === 'Old words', JSON.stringify(given));

    const richFile = write('rich');
    const s = await doc.open({ path: richFile });
    await doc.apply({ id: s.id, ops: [{ op: 'goToRef', ref: 'B1' }, { op: 'beginEdit' }, { op: 'updateDraft', text: 'Old words' }, { op: 'commitEdit', move: 'none', runs: [{ text: 'Old ' }, { text: 'words', bold: true }] }] });
    await doc.save({ id: s.id, path: richFile });
    doc.close({ id: s.id });
    const rich = await bookWindow(h, richFile);
    await rich.begin('B1', ' too', { f2: true });
    const richOpen = await rich.js(`Boolean(document.querySelector('.sh-rich'))`);
    const runs = await copyOf(richFile, (m) => (cellOf(m, 'B1')?.runs || []).map((r) => [r.text, Boolean(r.bold)]));
    check('sheets: words with looks of their own, still open, are in the recovery copy with their looks', richOpen && JSON.stringify(runs) === JSON.stringify([['Old ', false], ['words too', true]]), JSON.stringify({ richOpen, runs }));
    await press(rich.wc, 'Escape');
    await wait(400);
  } catch (err) {
    check('sheets: the checks of an open entry in the recovery copy ran', false, err.message);
  }
}
