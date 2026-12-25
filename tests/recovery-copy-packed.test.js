// The recovery copy of a large document is packed off the thread the windows are answered on (B252).
// While it is packed the person goes on typing, saves, closes or sets a password: whatever happens, the
// copy that is there is whole, no older than the one before it, and gone when the work was saved or let go.
// And a part added while a save runs, a picture pasted, does not make that save fail (B257).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { SheetView } from '@rutba/sheet-view';
import { OoxmlPackage, buildXlsx } from '@rutba/ooxml';
import { isEncryptedPackage } from '@rutba/office-formats/crypt';

const book = (n = 3000) => buildXlsx({ sheets: [{ name: 'Sheet1', rows: Array.from({ length: n }, (_, i) => [`Item ${i}`, i % 97, i]) }] });
const at = (bytes, row, col) => SheetView.open(Buffer.from(bytes)).calc.getInput('Sheet1', row, col);

function setup({ rows, windowId } = {}) {
  const home = tempDir('rl-packed-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = path.join(home, 'Book.xlsx');
  fs.writeFileSync(file, book(rows));
  const { id } = service.open({ path: file }, windowId === undefined ? undefined : { id: windowId });
  const run = (...ops) => service.apply({ id, ops });
  return {
    file, recoveryDir, service, id, run,
    put: (value, row = 0) => run({ op: 'setCell', row, col: 0, value }),
    pack: () => service.autosaveAsync({ now: true }),
    files: () => (fs.existsSync(recoveryDir) ? fs.readdirSync(recoveryDir).filter((f) => !f.startsWith('index.json')) : []),
    copy() {
      const names = this.files();
      assert.equal(names.length, 1, `one copy, and nothing left beside it: ${names.join(', ')}`);
      assert.deepEqual(service.recoverable().map((e) => e.file), names, 'the list names it');
      return fs.readFileSync(path.join(recoveryDir, names[0]));
    },
    none() {
      assert.deepEqual(this.files(), [], 'no copy is left');
      assert.deepEqual(service.recoverable(), [], 'and none is offered');
    },
  };
}

test('the copy is packed with the event loop turning, and holds the work as it stood when it was begun', async () => {
  const b = setup({ rows: 40000 });
  b.put('First');
  let turns = 0;
  const tick = setInterval(() => { turns += 1; }, 0);
  const packing = b.pack();
  b.put('Later');
  const written = await packing;
  clearInterval(tick);
  assert.ok(turns >= 1, 'the thread was free while the copy was packed');
  assert.equal(written.length, 1);
  assert.equal(at(b.copy(), 0, 0), 'First');
  // What was typed meanwhile is still to be copied, and then nothing is.
  assert.equal((await b.pack()).length, 1);
  assert.equal(at(b.copy(), 0, 0), 'Later');
  assert.deepEqual(await b.pack(), []);
  assert.equal(b.service.meta({ id: b.id }).dirty, true, 'a copy is not a save');
});

test('a save, a close and a closed window while the copy is packed leave no copy behind', async () => {
  for (const go of [(b) => b.service.save({ id: b.id }), (b) => b.service.close({ id: b.id }), (b) => b.service.closeWindow(7)]) {
    for (const before of [false, true]) {
      const b = setup({ windowId: 7 });
      b.put('Unsaved');
      if (before) { await b.pack(); b.put('More'); }
      const packing = b.pack();
      go(b);
      assert.deepEqual(await packing, []);
      b.none();
    }
  }
});

test('a save that runs beside the copy leaves none either, and what is typed after it is copied', async () => {
  const b = setup();
  b.put('Saved');
  const saving = b.service.saveAsync({ id: b.id });
  const packing = b.pack();
  await Promise.all([saving, packing]);
  assert.equal(at(fs.readFileSync(b.file), 0, 0), 'Saved');
  if (b.files().length) assert.equal(at(b.copy(), 0, 0), 'Saved', 'at worst the copy says what the file says');
  b.put('After');
  await b.pack();
  assert.equal(at(b.copy(), 0, 0), 'After');
});

test('a newer copy made at once is not replaced by the one still being packed', async () => {
  const b = setup();
  b.put('Older');
  const packing = b.pack();
  b.put('Newer');
  assert.equal(b.service.autosave({ now: true }).length, 1);
  assert.deepEqual(await packing, []);
  assert.equal(at(b.copy(), 0, 0), 'Newer');
});

test('a window lost while its copy is packed leaves its newest work to be offered', async () => {
  const b = setup({ windowId: 7 });
  b.put('Older');
  const packing = b.pack();
  b.put('Newer');
  assert.deepEqual(b.service.leaveWindow(7), [b.id]);
  await packing;
  assert.equal(at(b.copy(), 0, 0), 'Newer');
});

test('when the copy cannot be written the last good one stays, and the next pass writes it', async () => {
  const b = setup();
  b.put('Good');
  await b.pack();
  const [name] = b.files();
  // A folder where the new copy would be written.
  const blocked = path.join(b.recoveryDir, `${name}.${process.pid}.packing`);
  fs.mkdirSync(blocked);
  b.put('Next');
  assert.deepEqual(await b.pack(), []);
  fs.rmdirSync(blocked);
  assert.equal(at(b.copy(), 0, 0), 'Good');
  assert.equal((await b.pack()).length, 1);
  assert.equal(at(b.copy(), 0, 0), 'Next');
});

test('the entry open in a cell is in the copy, and one given up while it is packed is in none', async () => {
  const b = setup();
  b.run({ op: 'select', row: 1, col: 0 }, { op: 'beginEdit' });
  b.run({ op: 'holdEntry', text: 'Half a wor' });
  // Entered while the copy is packed: the words were there when it was begun, so it has them.
  const packing = b.pack();
  b.run({ op: 'updateDraft', text: 'Half a word' }, { op: 'commitEdit', move: 'none' });
  assert.equal((await packing).length, 1);
  assert.equal(at(b.copy(), 1, 0), 'Half a wor');
  await b.pack();
  assert.equal(at(b.copy(), 1, 0), 'Half a word');

  const c = setup();
  c.run({ op: 'select', row: 1, col: 0 }, { op: 'beginEdit' });
  c.run({ op: 'holdEntry', text: 'Taken back' });
  const second = c.pack();
  c.run({ op: 'holdEntry', text: null });
  assert.deepEqual(await second, []);
  c.none();
});

test('a password set while the copy is packed: the copy without it is not written', async () => {
  const b = setup();
  b.put('Private');
  const packing = b.pack();
  b.service.setPassword({ id: b.id, password: 'open1' });
  assert.deepEqual(await packing, []);
  assert.deepEqual(b.files(), []);
  // The next passes wait for the key, then write it under the password.
  const end = Date.now() + 20000;
  while (!(await b.pack()).length && Date.now() < end) await new Promise((r) => setTimeout(r, 50));
  assert.equal(isEncryptedPackage(b.copy()), true);
});

test('half a copy that a stopped Office left is taken away, and the copies the list names stay', async () => {
  const b = setup();
  b.put('Kept');
  b.service.autosave({ now: true });
  const [name] = b.files();
  fs.writeFileSync(path.join(b.recoveryDir, `${name}.${process.pid + 1}.packing`), 'half');
  b.put('Kept too');
  await b.pack();
  assert.equal(at(b.copy(), 0, 0), 'Kept too');
});

test('the half minute\'s timer packs its copies off the thread', () => {
  const main = fs.readFileSync(new URL('../apps/desktop/main/main.js', import.meta.url), 'utf8');
  assert.match(main, /services\.doc\?\.autosaveAsync\?\.\(\)/);
  assert.doesNotMatch(main, /services\.doc\?\.autosave\?\.\(\)/);
});

test('a part added, and one taken out, while a save runs: the save is whole and the next one has the change', async () => {
  const PNG = 'image/png';
  const one = OoxmlPackage.read(book(20000));
  one.addPart('xl/media/before.png', Buffer.from('before'), PNG);
  // Something to compress, after the parts that move.
  const sheet = 'xl/worksheets/sheet1.xml';
  one.write_(sheet, one.text(sheet).replace('Item 1<', () => 'Item one<'));
  const plain = Buffer.from(one.write());
  const saving = one.saveAsync(() => {});
  one.addPart('xl/media/pasted.png', Buffer.from('pasted'), PNG);
  one.addPart('xl/media/pasted2.png', Buffer.from('pasted too'), PNG);
  one.removePart('xl/media/before.png');
  const saved = Buffer.from(await saving);
  assert.ok(plain.equals(saved), 'what was there when the save began, byte for byte');
  const next = OoxmlPackage.read(Buffer.from(await one.saveAsync(() => {})));
  assert.equal(next.read('xl/media/pasted.png').toString(), 'pasted');
  assert.equal(next.has('xl/media/before.png'), false);
});

test('a picture put in a workbook while its Save runs: the Save finishes, and the picture is in the next one', async () => {
  const b = setup({ rows: 20000 });
  b.put('Changed');
  const saving = b.service.saveAsync({ id: b.id });
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  b.run({ op: 'insertPicture', contentType: 'image/png', data: png, widthPx: 10, heightPx: 10 });
  await saving;
  const pictures = () => [...OoxmlPackage.read(fs.readFileSync(b.file)).partNames()].filter((n) => n.startsWith('xl/media/'));
  assert.deepEqual(pictures(), []);
  await b.service.saveAsync({ id: b.id });
  assert.equal(pictures().length, 1);
});
