// The file holds what the sheet shows after Undo and Redo, however many times the workbook was saved
// or copied for recovery in between (B245). Undo put the set of unsaved cells back as it was before the
// step, from before the save, so the next save left the undone value in the file.
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { setMemoryFiles } from '../apps/desktop/main/memory-files.js';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';

after(() => setMemoryFiles(null));

const book = () => buildXlsx({ sheets: [
  { name: 'Sheet1', rows: [['Kept', 'Name', 5], [1, 2, '=A2+B2'], ['x', 'y', 'z']] },
  { name: 'Other', rows: [['=Sheet1!A2*10', 'there']] },
] });
const ref = (r, c) => String.fromCharCode(65 + c) + (r + 1);
/** What a sheet holds: every cell's entry, answer, looks and words' looks, by sheet. */
const shown = (view) => {
  const out = {};
  for (const name of view.workbook.sheetNames()) {
    for (let r = 0; r < 9; r++) for (let c = 0; c < 7; c++) {
      const input = view.calc.getInput(name, r, c);
      const style = view.styles.byStyleIndex[view._styleIndexAt(name, r, c) ?? -1] ?? null;
      const looks = [Boolean(style?.font?.bold), Boolean(style?.font?.italic)];
      if ((input ?? '') === '' && !looks.some(Boolean)) continue;
      out[name + '!' + ref(r, c)] = [input, ...looks];
    }
  }
  return out;
};
const reopened = (bytes) => SheetView.open(Buffer.from(bytes));
const same = (view, note) => assert.deepEqual(shown(reopened(view.save())), shown(view), note);
const pick = (view, r, c) => { view.activeSheet = 'Sheet1'; view.selection.collapseTo(r, c); return view; };

for (const [how, write] of [['saved', (v) => v.save()], ['copied for recovery', (v) => v.serialize()]]) {
  test(`typed, ${how}, undone: the next save has the old value, and Redo the new one`, () => {
    const v = SheetView.open(book());
    v.setCell(0, 0, 'Changed');
    write(v);
    v.undo();
    assert.equal(v.calc.getInput('Sheet1', 0, 0), 'Kept');
    assert.equal(reopened(v.save()).calc.getInput('Sheet1', 0, 0), 'Kept', 'the file has what the sheet shows');
    v.redo();
    assert.equal(reopened(v.save()).calc.getInput('Sheet1', 0, 0), 'Changed');
    v.undo();
    write(v);
    v.redo();
    same(v, 'redone after a save');
  });

  test(`a new cell and a formula, ${how}, undone: neither is left in the file`, () => {
    const v = SheetView.open(book());
    v.setCell(5, 1, 'New');
    v.setCell(1, 2, '=A2*B2');
    write(v);
    v.undo();
    v.undo();
    const back = reopened(v.save());
    assert.equal(back.calc.getInput('Sheet1', 5, 1) ?? '', '');
    assert.equal(back.calc.getInput('Sheet1', 1, 2), '=A2+B2');
  });

  test(`bold, ${how}, undone: the file has no bold, and Redo has it again`, () => {
    const v = SheetView.open(book());
    pick(v, 0, 1).setFormat({ bold: 'toggle' });
    write(v);
    v.undo();
    same(v, 'undone');
    v.redo();
    same(v, 'redone');
    assert.equal(shown(v)['Sheet1!B1'][1], true);
  });

  test(`a row put in, ${how}, undone: the file has the rows as they were, and Redo the new one`, () => {
    const v = SheetView.open(book());
    v.setCell(0, 0, 'Before');
    v.insertRows(1);
    write(v);
    v.undo();
    same(v, 'undone');
    v.redo();
    same(v, 'redone');
    v.undo();
    v.undo();
    same(v, 'the typing before it undone too');
    assert.equal(v.calc.getInput('Sheet1', 0, 0), 'Kept');
  });

  test(`typed, ${how}, a row put in, both undone: the typing is undone in the file too`, () => {
    const v = SheetView.open(book());
    v.setCell(0, 0, 'Before');
    write(v);
    v.insertRows(1);
    v.undo();
    same(v, 'the row undone');
    v.undo();
    same(v, 'the typing undone');
    v.redo();
    write(v);
    v.redo();
    same(v, 'both redone');
  });
}

test('another entry waiting when a step before the save is undone is saved with it', () => {
  const v = SheetView.open(book());
  v.setCell(0, 0, 'One');
  v.save();
  v.setCell(2, 2, 'Two');
  v.setCell(2, 1, 'Three');
  v.undo();
  v.undo();
  v.undo();
  same(v);
  v.redo();
  v.redo();
  same(v);
});

test('words with looks of their own come back with them when typing over them is undone after a save', () => {
  const runs = [{ text: 'Ba', b: true }, { text: 'sket' }];
  const v = SheetView.open(book());
  v.workbook.setCellRuns('Sheet1', 0, 0, runs);
  const w = reopened(v.workbook.save());
  const looks = (x) => (x._cellRuns('Sheet1', 0, 0) ?? []).map((r) => r.text);
  assert.deepEqual(looks(w), ['Ba', 'sket']);
  w.setCell(0, 0, 12);
  w.save();
  w.undo();
  assert.deepEqual(looks(w), ['Ba', 'sket'], 'on the sheet');
  assert.deepEqual(looks(reopened(w.save())), ['Ba', 'sket'], 'and in the file');
});

test('undoing the only change still reads as saved, and undoing past a save as unsaved', () => {
  const v = SheetView.open(book());
  v.setCell(0, 0, 'One');
  v.undo();
  assert.equal(v.isDirty, false);
  v.redo();
  v.save();
  assert.equal(v.isDirty, false);
  v.undo();
  assert.equal(v.isDirty, true);
});

// Any mix of typing, looks, rows, undo, redo and saves: the file is what the sheet shows.
test('a long mix of edits, saves, copies, undo and redo leaves the file as the sheet', () => {
  for (let seed = 1; seed <= 40; seed++) {
    let n = seed * 7919;
    const pickOf = (k) => { n = (n * 1103515245 + 12345) % 2147483648; return Math.floor(n / 65536) % k; };
    const v = SheetView.open(book());
    const did = [];
    for (let i = 0; i < 24; i++) {
      const r = pickOf(5);
      const c = pickOf(4);
      const act = pickOf(12);
      if (act <= 2) { pick(v, r, c).setCell(r, c, act === 2 ? '=A2+' + i : 'w' + i); did.push('type ' + ref(r, c)); }
      else if (act === 3) { pick(v, r, c).setFormat({ [i % 2 ? 'bold' : 'italic']: 'toggle' }); did.push('look ' + ref(r, c)); }
      else if (act === 4) { pick(v, r, c).insertRows(r); did.push('row at ' + (r + 1)); }
      else if (act === 5) { pick(v, r, c).deleteCols(c); did.push('column out ' + ref(r, c)); }
      else if (act <= 8) { v.undo(); did.push('undo'); }
      else if (act === 9) { v.redo(); did.push('redo'); }
      else if (act === 10) { v.serialize(); did.push('copy'); }
      else { v.save(); did.push('save'); }
    }
    assert.deepEqual(shown(reopened(v.serialize())), shown(v), 'seed ' + seed + ': ' + did.join(', '));
  }
});

// Through the document service: Save, Save As and the recovery copy.
test('Save, Save As and the recovery copy have what the sheet shows after Undo and Redo', () => {
  const home = tempDir('rl-undo-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = path.join(home, 'Book.xlsx');
  fs.writeFileSync(file, book());
  const { id } = service.open({ path: file });
  const at = (p) => SheetView.open(fs.readFileSync(p)).calc.getInput('Sheet1', 0, 0);
  const copy = () => path.join(recoveryDir, fs.readdirSync(recoveryDir).find((f) => f.endsWith('.xlsx')));
  service.apply({ id, ops: [{ op: 'setCell', row: 0, col: 0, value: 'Changed' }] });
  service.save({ id });
  assert.equal(at(file), 'Changed');
  service.undo({ id });
  service.autosave({ now: true });
  assert.equal(at(copy()), 'Kept', 'the recovery copy');
  const other = path.join(home, 'Other.xlsx');
  service.save({ id, path: other });
  assert.equal(at(other), 'Kept', 'Save As');
  service.redo({ id });
  service.autosave({ now: true });
  assert.equal(at(copy()), 'Changed', 'the recovery copy after Redo');
  service.undo({ id });
  service.save({ id });
  assert.equal(at(other), 'Kept', 'Save after a recovery copy and an undo');
});
