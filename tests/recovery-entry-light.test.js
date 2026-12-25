// The recovery copy of a large workbook with an entry open in a cell held the windows for seconds
// (B247): the copy was opened again as a sheet to be shown, only to put one cell in it. The cell is
// now written in the copy's own parts, and holds what the whole way leaves there.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { createMemoryFiles, setMemoryFiles } from '../apps/desktop/main/memory-files.js';
import { SheetView, workbookWithEntry } from '@rutba/sheet-view';
import { Workbook } from '@rutba/ooxml';
import { buildXlsx } from '@rutba/ooxml/build';

const plainBook = () => buildXlsx({ sheets: [
  { name: 'Sheet1', rows: [['Kept', 'Name', 3], [1, 2, 5], [4, 5, 6]] },
  { name: 'My Data', rows: [[7]] },
] });

/** A sheet with a formula, a date, a percentage, Text, quoted words, words with looks, and a row and a column with a style. */
function fullBook() {
  const v = SheetView.open(plainBook());
  for (const [row, text] of [[4, '=SUM(A2:A3)'], [5, '30/11/2026'], [6, '12%'], [8, '=A6+1'], [11, "'=words"]]) {
    v.setCell(row, 0, text);
  }
  v.workbook.setCellRuns('Sheet1', 7, 0, [{ text: 'Red', bold: true }, { text: ' plain' }]);
  const w = Workbook.open(v.save());
  w.setColStyle('Sheet1', 3, 1);
  w.setRowStyle('Sheet1', 9, 2);
  return Buffer.from(w.save());
}

/** What a person sees and would edit, over the cells the entries touch. */
function seen(bytes) {
  const v = SheetView.open(Buffer.from(bytes));
  const out = {};
  for (const sheet of ['Sheet1', 'My Data']) {
    v.activeSheet = sheet;
    for (let r = 0; r < 13; r += 1) {
      for (let c = 0; c < 5; c += 1) {
        const runs = v._cellRuns(sheet, r, c)?.map((x) => [x.text, Boolean(x.bold)]);
        out[`${sheet} ${r},${c}`] = JSON.stringify([v.calc.getInput(sheet, r, c), v.displayValue(r, c)?.text, v.styleFor(r, c)?.numFmt ?? 'General', runs ?? null]);
      }
    }
  }
  return out;
}

const TEXTS = ['abc', '12', '1,234.50', '30/11/2026', '45%', '10:30', 'TRUE', "'=x", "'007", '007', 'a & <b>', 'Red plain',
  'Red plainer', 'line\nbreak', '=A2+1', '=SUM(A2,', '=DATE(2026,1,2)', '=A6', '=NOPE(1)', "='My Data'!A1*2"];

test('the entry written in the copy is what the whole sheet would have made of it', () => {
  const bytes = fullBook();
  // Every entry over words with looks; the ones a cell's own content or style changes, over the rest.
  const some = ['abc', '12', '45%', "'=x", '=A6'];
  for (const [row, col, texts] of [[7, 0, TEXTS], [0, 0, ['30/11/2026', '=DATE(2026,1,2)', '10:30']], [4, 0, some], [5, 0, some], [9, 0, some], [10, 3, some], [11, 0, ['=x', 'abc']]]) {
    for (const text of texts) {
      const entry = { sheet: 'Sheet1', row, col, text };
      const light = workbookWithEntry(Buffer.from(bytes), entry);
      assert.ok(light, `${text} is written without the whole sheet`);
      assert.deepEqual(seen(light.save()), seen(SheetView.open(Buffer.from(bytes)).putEntry(entry).save()), `${text} at ${row},${col}`);
    }
  }
});

test('looks given with the entry go with its words, and never make words of a number', () => {
  const put = (text, runs) => {
    const v = SheetView.open(workbookWithEntry(Buffer.from(plainBook()), { sheet: 'Sheet1', row: 0, col: 1, text, runs }).save());
    return [v.calc.getInput('Sheet1', 0, 1), v._cellRuns('Sheet1', 0, 1)?.map((r) => [r.text, Boolean(r.bold)]) ?? null];
  };
  assert.deepEqual(put('Lost?', [{ text: 'Lo', bold: true }, { text: 'st?' }]), ['Lost?', [['Lo', true], ['st?', false]]]);
  assert.deepEqual(put('12', [{ text: '12', bold: true }]), [12, null]);
});

test('an equals sign alone stays as it was typed', () => {
  const book = workbookWithEntry(Buffer.from(plainBook()), { sheet: 'Sheet1', row: 0, col: 0, text: '=' });
  assert.equal(SheetView.open(book.save()).displayValue(0, 0).text, '=');
});

test('a formula of several cells, or a sheet that has one, is left to the whole way', () => {
  const at = (row, col, text) => ({ sheet: 'Sheet1', row, col, text });
  assert.equal(workbookWithEntry(Buffer.from(plainBook()), at(4, 0, '=SEQUENCE(3)')), null);
  const v = SheetView.open(plainBook());
  v.setCell(4, 0, '=SEQUENCE(3)');
  const bytes = Buffer.from(v.save());
  assert.equal(workbookWithEntry(bytes, at(5, 0, 'in the block')), null);
  assert.ok(workbookWithEntry(bytes, { sheet: 'My Data', row: 0, col: 0, text: 'elsewhere' }));
});

test('answers that read the cell are worked out again when the copy is opened', () => {
  const bytes = workbookWithEntry(fullBook(), { sheet: 'Sheet1', row: 1, col: 0, text: '10' }).save();
  assert.equal(SheetView.open(Buffer.from(bytes)).displayValue(4, 0).text, '14');
  assert.match(Workbook.open(Buffer.from(bytes)).pkg.text('xl/workbook.xml'), /fullCalcOnLoad="1"/);
  const none = workbookWithEntry(Buffer.from(plainBook()), { sheet: 'Sheet1', row: 1, col: 0, text: '10' }).save();
  assert.doesNotMatch(Workbook.open(Buffer.from(none)).pkg.text('xl/workbook.xml'), /fullCalcOnLoad="1"/, 'nothing is asked of a workbook with no formula');
});

test('a workbook saved as Strict is copied as Strict, and the one on the screen keeps its own cell', () => {
  const home = tempDir('rl-entry-strict-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = path.join(home, 'Book.xlsx');
  const strict = Workbook.open(fullBook());
  strict.pkg.saveConformance = 'strict';
  fs.writeFileSync(file, strict.save());
  const { id } = service.open({ path: file });
  service.apply({ id, ops: [{ op: 'setCell', row: 2, col: 1, value: '50' }] });
  service.apply({ id, ops: [{ op: 'select', row: 0, col: 0 }, { op: 'beginEdit' }] });
  service.apply({ id, ops: [{ op: 'holdEntry', text: 'Half a wor' }] });
  service.autosave({ now: true });
  const [name] = fs.readdirSync(recoveryDir).filter((f) => f.endsWith('.xlsx'));
  const copy = SheetView.open(fs.readFileSync(path.join(recoveryDir, name)));
  assert.equal(copy.pkg.conformance, 'strict');
  assert.equal(copy.calc.getInput('Sheet1', 0, 0), 'Half a wor');
  assert.equal(copy.calc.getInput('Sheet1', 2, 1), 50, 'the unsaved change with it');
  service.apply({ id, ops: [{ op: 'cancelEdit' }] });
  service.save({ id });
  const saved = SheetView.open(fs.readFileSync(file));
  assert.equal(saved.calc.getInput('Sheet1', 0, 0), 'Kept');
  assert.equal(saved.calc.getInput('Sheet1', 2, 1), 50);
});

test('a copy with an entry open does not open the workbook a second time', async (t) => {
  t.after(() => setMemoryFiles(null));
  const home = tempDir('rl-entry-light-');
  const recoveryDir = path.join(home, 'recovery');
  const table = createMemoryFiles({ root: path.join(home, 'locker', 'mem') });
  setMemoryFiles(table);
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = path.join(home, 'Book.xlsx');
  fs.writeFileSync(file, plainBook());
  const sealed = [];
  const locked = table.add({ name: 'Locked.xlsx', bytes: plainBook(), save: async () => ({}), recover: async (b) => { sealed.push(Buffer.from(b)); return true; } });
  const ids = [file, locked].map((p) => service.open({ path: p }).id);
  for (const id of ids) {
    service.apply({ id, ops: [{ op: 'select', row: 0, col: 0 }, { op: 'beginEdit' }] });
    service.apply({ id, ops: [{ op: 'holdEntry', text: 'Half a wor' }] });
  }
  const open = t.mock.method(SheetView, 'open');
  service.autosave({ now: true });
  for (let i = 0; i < 500 && !sealed.length; i += 1) await new Promise((r) => setTimeout(r, 10));
  assert.equal(open.mock.callCount(), 0);
  const [name] = fs.readdirSync(recoveryDir).filter((f) => f.endsWith('.xlsx'));
  for (const bytes of [fs.readFileSync(path.join(recoveryDir, name)), sealed[0]]) {
    assert.equal(SheetView.open(bytes).calc.getInput('Sheet1', 0, 0), 'Half a wor');
  }
});
