/**
 * Save As with a name ending .csv saves a CSV (B91). In 2.28.0 the CSV was
 * written as an export, and the window kept the .xlsx name, its path and
 * its unsaved mark, so the save looked as if it had done nothing and the
 * next Save went on to the .xlsx. As in Excel, a workbook saved as a .csv,
 * .tsv or .ods is that file from then on; Data, Export stays a copy.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { readFileSync } from 'node:fs';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { buildXlsx } from '@rutba/ooxml/build';

const doc = createDocumentService({ holdBlob: () => ({ url: 'blob://held' }) });
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-save-as-csv-'));
const book = (name) => {
  const p = path.join(dir, name);
  fs.writeFileSync(p, buildXlsx({ sheets: [{ name: 'Accounts', rows: [['Item', 'Amount'], ['Ink', 2.5], ['Paper', 10]] }] }));
  return doc.open({ path: p });
};

test('Save As .csv writes the CSV and the window has it open from then on', () => {
  const opened = book('accounts.xlsx');
  const target = path.join(dir, 'accounts.csv');
  const saved = doc.save({ id: opened.id, path: target });
  assert.equal(fs.readFileSync(target, 'utf8'), 'Item,Amount\r\nInk,2.5\r\nPaper,10');
  assert.equal(saved.id, opened.id);
  assert.equal(saved.name, 'accounts.csv', 'the window takes the new name');
  assert.equal(saved.path, target);
  assert.equal(saved.dirty, false);
  assert.equal(saved.converted.from, 'csv');
  assert.equal(saved.delimited, undefined, 'the written rows stay in the main process');
  // The next plain Save writes the CSV, not the .xlsx.
  const before = fs.readFileSync(path.join(dir, 'accounts.xlsx'));
  const again = doc.save({ id: opened.id });
  assert.equal(again.path, target);
  assert.deepEqual(fs.readFileSync(path.join(dir, 'accounts.xlsx')), before, 'the .xlsx is left as it was');
  assert.equal(fs.readFileSync(target, 'utf8'), 'Item,Amount\r\nInk,2.5\r\nPaper,10');
});

test('.tsv and .ods likewise; the saved-away-from file is left alone', async () => {
  const opened = book('stock.xlsx');
  const tsv = await doc.saveAsync({ id: opened.id, path: path.join(dir, 'stock.tsv') });
  assert.equal(tsv.name, 'stock.tsv');
  assert.equal(fs.readFileSync(path.join(dir, 'stock.tsv'), 'utf8'), 'Item\tAmount\r\nInk\t2.5\r\nPaper\t10');
  const ods = doc.save({ id: opened.id, path: path.join(dir, 'stock.ods') });
  assert.equal(ods.name, 'stock.ods');
  assert.equal(ods.converted.from, 'ods');
});

test('Data, Export to CSV is a copy: the window keeps its own file', () => {
  const opened = book('copy.xlsx');
  const out = doc.export({ id: opened.id, format: 'csv', path: path.join(dir, 'copy-out.csv') });
  assert.equal(out.delimited, undefined);
  assert.ok(fs.existsSync(path.join(dir, 'copy-out.csv')));
  assert.equal(doc.save({ id: opened.id }).name, 'copy.xlsx', 'Save still writes the .xlsx');
});

test('the window takes what the save says, and a copy made changes nothing in it', () => {
  const src = readFileSync(new URL('../apps/desktop/renderer/apps/sheets.js', import.meta.url), 'utf8');
  // The unsaved mark is the save's own too: set to saved here, words typed while a slow save ran lost it (B210).
  assert.match(src, /if \(saved\.id\) setDoc\(\(d\) => \(\{ \.\.\.d, \.\.\.saved, converted: [^\n]*saved\.converted !== undefined \? saved\.converted : d\.converted/);
});
