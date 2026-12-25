// An entry still open in a cell is in the workbook's recovery copy (S72): a crash, or a Locker lock,
// loses no word typed there. The workbook on the screen does not change by it, and an entry given up
// is in no copy.
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { createMemoryFiles, setMemoryFiles, unsavedOf } from '../apps/desktop/main/memory-files.js';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';

after(() => setMemoryFiles(null));

const until = async (fn, ms = 5000) => {
  const end = Date.now() + ms;
  while (!fn() && Date.now() < end) await new Promise((r) => setTimeout(r, 10));
};
const bookBytes = () => buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept', 'Name'], [1, 2]] }] });
const at = (bytes, row, col) => SheetView.open(Buffer.from(bytes)).calc.getInput('Sheet1', row, col);

function setup() {
  const home = tempDir('rl-entry-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = path.join(home, 'Book.xlsx');
  fs.writeFileSync(file, bookBytes());
  const { id } = service.open({ path: file });
  const run = (...ops) => service.apply({ id, ops });
  const begin = (row, col) => run({ op: 'select', row, col }, { op: 'beginEdit' });
  const copies = () => fs.readdirSync(recoveryDir).filter((f) => f.endsWith('.xlsx')).map((f) => fs.readFileSync(path.join(recoveryDir, f)));
  return { file, service, id, run, begin, copies, now: () => service.autosave({ now: true }) };
}

test('the recovery copy has the entry still open in its cell, and the workbook does not change', () => {
  const b = setup();
  b.begin(0, 0);
  b.run({ op: 'holdEntry', text: 'Half a wor' });
  assert.equal(b.service.meta({ id: b.id }).dirty, false, 'typing in a cell is no change yet');
  assert.equal(b.now().length, 1, 'a workbook with nothing else unsaved is copied');
  assert.equal(at(b.copies()[0], 0, 0), 'Half a wor');
  assert.equal(at(b.copies()[0], 0, 1), 'Name');
  assert.deepEqual(b.now(), [], 'the same words are not copied twice');
  b.run({ op: 'holdEntry', text: 'Half a word more' });
  b.now();
  assert.equal(b.copies().length, 1);
  assert.equal(at(b.copies()[0], 0, 0), 'Half a word more', 'what was typed since is copied');
  assert.equal(b.service.model({ id: b.id }).editing?.startedFrom, 'Kept', 'the entry is still open');
  // Saved as it is: the entry is the window's to put in its cell first.
  b.service.save({ id: b.id });
  assert.equal(at(fs.readFileSync(b.file), 0, 0), 'Kept', 'the copy put nothing in the workbook itself');
});

test('a window lost with an entry open leaves the entry in the copy that is offered', () => {
  const b = setup();
  b.run({ op: 'setCell', row: 1, col: 0, value: '5' });
  b.begin(3, 2);
  b.run({ op: 'holdEntry', text: 'Lost?', runs: [{ text: 'Lo', bold: true }, { text: 'st?' }] });
  b.service.leaveWindow(null);
  const [left] = b.service.recoverable();
  const back = b.service.recover({ file: left.file });
  b.service.apply({ id: back.id, ops: [{ op: 'select', row: 3, col: 2 }] });
  assert.equal(b.service.model({ id: back.id }).formulaBar, 'Lost?');
  assert.equal(at(b.copies()[0], 1, 0), 5);
  const [bytes] = b.copies();
  const runs = SheetView.open(bytes)._cellRuns('Sheet1', 3, 2);
  assert.deepEqual(runs?.map((r) => [r.text, Boolean(r.bold)]), [['Lo', true], ['st?', false]], 'its looks with it');
});

test('a formula half typed is kept as it was typed', () => {
  const b = setup();
  b.begin(4, 0);
  b.run({ op: 'holdEntry', text: '=SUM(A2,' });
  b.now();
  assert.match(String(at(b.copies()[0], 4, 0)), /=SUM\(A2,/);
});

test('an entry given up is in no copy, one entered is copied as entered', () => {
  const b = setup();
  b.begin(0, 0);
  b.run({ op: 'holdEntry', text: 'Not this' });
  b.now();
  b.run({ op: 'cancelEdit' });
  assert.equal(b.copies().length, 0, 'the copy went with it');
  assert.deepEqual(b.now(), []);
  b.begin(0, 0);
  b.run({ op: 'holdEntry', text: 'Enter' });
  b.now();
  b.run({ op: 'updateDraft', text: 'Entered' }, { op: 'commitEdit', move: 'none' });
  b.now();
  assert.equal(at(b.copies()[0], 0, 0), 'Entered');
  b.begin(0, 0);
  b.run({ op: 'holdEntry', text: 'Changed my mind' });
  b.now();
  b.run({ op: 'cancelEdit' });
  b.now();
  assert.equal(at(b.copies()[0], 0, 0), 'Entered', 'the unsaved change before it is still copied');
});

test('a lock of a file from the Locker is handed the open entry, and an older sealed copy never stands for it', async () => {
  const home = tempDir('rl-entry-mem-');
  const table = createMemoryFiles({ root: path.join(home, 'locker', 'mem') });
  setMemoryFiles(table);
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir: path.join(home, 'recovery') });
  const sealed = [];
  let forgotten = 0;
  const p = table.add({
    name: 'Book.xlsx',
    bytes: bookBytes(),
    save: async () => {},
    recover: async (bytes, how) => { sealed.push({ bytes: Buffer.from(bytes), how }); return true; },
    forget: async () => { forgotten += 1; },
  });
  const { id } = service.open({ path: p });
  const run = (...ops) => service.apply({ id, ops });
  assert.equal(await unsavedOf(p), null, 'nothing unsaved');
  run({ op: 'select', row: 0, col: 0 }, { op: 'beginEdit' });
  run({ op: 'holdEntry', text: 'Typed' });
  service.autosave({ now: true });
  await until(() => sealed.length === 1);
  assert.equal(at(sealed[0].bytes, 0, 0), 'Typed');
  await until(() => !service.memoryBusy({ path: p }));
  run({ op: 'holdEntry', text: 'Typed on' });
  const got = await unsavedOf(p);
  assert.equal(at(got.bytes, 0, 0), 'Typed on');
  assert.equal(got.key, sealed[0].how.key);
  assert.ok(got.version > sealed[0].how.version, 'newer than the copy sealed before');
  const typed = got.version;
  run({ op: 'cancelEdit' });
  await until(() => forgotten === 1);
  assert.equal(forgotten, 1, 'given up: the sealed copy goes');
  assert.equal(await unsavedOf(p), null);
  run({ op: 'setCell', row: 0, col: 0, value: 'Set' });
  assert.ok((await unsavedOf(p)).version > typed, 'a change counts above any entry');
  assert.deepEqual(fs.existsSync(path.join(home, 'recovery')) ? fs.readdirSync(path.join(home, 'recovery')) : [], [], 'nothing in the clear');
});
