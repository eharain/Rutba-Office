// Worksheets: Ctrl+S with an entry still open in its cell (B220). The file was written without the entry and
// the window said it had saved. The entry goes in its cell first, as in Excel: plain words, words with looks of
// their own, and under a new name with Save As. An entry its cell refuses is not a save.
// Run alone with RUTBA_VERIFY_ONLY=sheet-save-entry.
import fs from 'node:fs';
import path from 'node:path';
import { buildXlsx } from '@rutba/ooxml/build';
import { validationSpec } from '../renderer/apps/sheets/rule-specs.js';
import { bookWindow, cellOf, onDisk } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, typeText, errorsIn, doc */
export async function verifySheetSaveEntry(h, { dir }) {
  const { check, until, wait, errorsIn, doc } = h;
  const write = (name) => {
    const file = path.join(dir, `save-entry-${name}.xlsx`);
    fs.writeFileSync(file, buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept', 'Old words'], ['', 5]] }] }));
    return file;
  };
  const given = async (file, ops) => {
    const s = await doc.open({ path: file });
    await doc.apply({ id: s.id, ops: [{ op: 'goToRef', ref: 'B1' }, ...ops] });
    await doc.save({ id: s.id, path: file });
    doc.close({ id: s.id });
  };
  const text = (ref) => (m) => cellOf(m, ref)?.text ?? '';
  try {
    const file = write('plain');
    const book = await bookWindow(h, file);
    await book.begin('B1', ' and more', { f2: true });
    await book.saveKey();
    const said = await book.saysSaved(path.basename(file));
    const plain = { said, file: await onDisk(doc, file, text('B1')), cell: book.textOf('B1'), unsaved: await book.unsaved() };
    check('sheets: Ctrl+S with an entry open puts it in its cell, and the file has it', said && plain.file === 'Old words and more' && plain.cell === 'Old words and more' && !plain.unsaved, JSON.stringify(plain));

    const copy = path.join(dir, 'save-entry-copy.xlsx');
    await book.begin('A2', 'New name');
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: copy });
    await book.saveAsKey();
    const under = { said: await book.saysSaved('save-entry-copy.xlsx') };
    if (globalThis.__rutbaCheckDialogAnswers) globalThis.__rutbaCheckDialogAnswers.length = 0; // not left for another check
    under.copy = fs.existsSync(copy) ? await onDisk(doc, copy, text('A2')) : null;
    under.first = await onDisk(doc, file, text('A2'));
    check('sheets: Save As with an entry open writes it under the new name, the first file left as it was', under.said && under.copy === 'New name' && under.first === '', JSON.stringify(under));

    const richFile = write('rich');
    await given(richFile, [{ op: 'beginEdit' }, { op: 'updateDraft', text: 'Old words' }, { op: 'commitEdit', move: 'none', runs: [{ text: 'Old ' }, { text: 'words', bold: true }] }]);
    const rich = await bookWindow(h, richFile);
    await rich.begin('B1', ' too', { f2: true });
    const richOpen = await rich.js(`Boolean(document.querySelector('.sh-rich'))`);
    await rich.saveKey();
    const richSaid = await rich.saysSaved(path.basename(richFile));
    const runs = await onDisk(doc, richFile, (m) => (cellOf(m, 'B1')?.runs || []).map((r) => [r.text, Boolean(r.bold)]));
    check('sheets: Ctrl+S with words of their own looks open saves the words and their looks', richOpen && richSaid && JSON.stringify(runs) === JSON.stringify([['Old ', false], ['words too', true]]), JSON.stringify({ richOpen, richSaid, runs }));

    const ruleFile = write('rule');
    await given(ruleFile, [{ op: 'validation', spec: validationSpec({ kind: 'list', list: 'Tea, Coffee' }) }]);
    const before = fs.readFileSync(ruleFile);
    const rule = await bookWindow(h, ruleFile);
    await rule.begin('B1', 'Milk');
    await rule.saveKey();
    await until(async () => (await errorsIn(rule.w)).length > 0, 'the reason', 6000).catch(() => {});
    await wait(600);
    const refused = { same: before.equals(fs.readFileSync(ruleFile)), said: await errorsIn(rule.w), cell: rule.textOf('B1'), saved: (await rule.said()).some((s) => s.includes(path.basename(ruleFile))) };
    check('sheets: Ctrl+S with an entry its cell refuses says why, and does not say it saved', refused.same && refused.said.length === 1 && refused.cell === 'Old words' && !refused.saved, JSON.stringify(refused));
  } catch (err) {
    check('sheets: the checks of saving with an entry open ran', false, err.message);
  }
}
