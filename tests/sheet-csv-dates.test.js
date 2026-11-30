/**
 * A CSV's dates written day first open as dates where the region writes
 * them so (B95). In 2.28.0 a bank's CSV with 02/12/2026 opened with its
 * dates as text, so a sort by date sorted by the day's number. A column is
 * read as dates where its own fields or the region settle which number is
 * the day, and stays as written where nothing settles it.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { dateOrderOf, delimitedDates } from '../apps/desktop/main/csv-dates.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { SheetView } from '@rutba/sheet-view';

// 46358 is 2 December 2026; 46065 is 12 February 2026.
const DEC_2 = 46358;
const FEB_12 = 46065;
const read = (rows, order) => {
  const found = delimitedDates(rows, { order });
  return rows.map((row, r) => row.map((field, c) => found.at(r, c)?.value ?? field));
};

test('the region\'s own order', () => {
  assert.equal(dateOrderOf('en-GB'), 'dmy');
  assert.equal(dateOrderOf('en-US'), 'mdy');
  assert.equal(dateOrderOf('ja-JP'), 'ymd');
  assert.equal(dateOrderOf('de-DE'), 'dmy');
});

test('day first where the region writes it so, month first where that region does', () => {
  const rows = [['Date', 'Amount'], ['02/12/2026', '-40.00'], ['01/12/2026', '1200']];
  assert.equal(read(rows, 'dmy')[1][0], DEC_2);
  assert.equal(read(rows, 'mdy')[1][0], FEB_12);
});

test('a column that settles it itself, whatever the region', () => {
  const rows = [['Date'], ['02/12/2026'], ['25/11/2026']];
  for (const order of ['dmy', 'mdy', 'ymd', null]) {
    assert.equal(read(rows, order)[1][0], DEC_2, String(order));
  }
  assert.equal(read([['Date'], ['12/25/2026'], ['02/12/2026']], 'dmy')[2][0], FEB_12, 'a 25 in second place: month first');
});

test('never a guess: nothing settles it, or the column disagrees with itself', () => {
  const ambiguous = [['Date'], ['02/12/2026'], ['01/12/2026']];
  assert.deepEqual(read(ambiguous, 'ymd'), ambiguous, 'a region that writes year first does not settle it');
  assert.deepEqual(read(ambiguous, null), ambiguous, 'nor does a region not known');
  const both = [['Date'], ['25/11/2026'], ['11/25/2026']];
  assert.deepEqual(read(both, 'dmy'), both, 'day first and month first in one column');
});

test('no such day stays as written; other fields are left alone', () => {
  const rows = [['Date', 'Ref'], ['31/02/2026', '02/12/26'], ['01/12/2026', 'INV-1']];
  const out = read(rows, 'dmy');
  assert.equal(out[1][0], '31/02/2026');
  assert.equal(out[1][1], '02/12/26', 'two-figure years are not read');
  assert.equal(typeof out[2][0], 'number');
});

test('each date wears the look the file wrote it in', () => {
  const rows = [['Date'], ['02/12/2026'], ['2.12.2026'], ['2-12-2026']];
  const found = delimitedDates(rows, { order: 'dmy' });
  assert.equal(found.at(1, 0).format, 'dd/mm/yyyy');
  assert.equal(found.at(2, 0).format, 'd\\.mm\\.yyyy');
  assert.equal(found.at(3, 0).format, 'd-mm-yyyy');
  const us = delimitedDates([['Date'], ['12/2/2026']], { order: 'mdy' });
  assert.deepEqual(us.at(1, 0), { value: DEC_2, format: 'mm/d/yyyy' }, 'month first: 2 December');
});

test('a bank CSV opens with its dates as dates, and saves as it was', () => {
  const doc = createDocumentService({ holdBlob: () => ({ url: 'blob://held' }) });
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-csv-dates-'));
  // 25/11 settles the column day first, whatever this computer's region.
  const text = 'Date,Description,Amount\r\n02/12/2026,Card,-40.00\r\n25/11/2026,Salary,1200\r\n01/12/2026,Rent,-650\r\n';
  const p = path.join(dir, 'bank.csv');
  fs.writeFileSync(p, text);
  const opened = doc.open({ path: p });
  const out = path.join(dir, 'bank.xlsx');
  doc.save({ id: opened.id, path: out });
  const view = SheetView.open(fs.readFileSync(out));
  assert.equal(view.calc.getValue(view.activeSheet, 1, 0), DEC_2, 'a date, not text');
  assert.equal(view.calc.getValue(view.activeSheet, 2, 0), 46351);
  assert.equal(view.displayValue(1, 0).text, '02/12/2026', 'shown as the file wrote it');
  assert.equal(view.calc.getValue(view.activeSheet, 1, 2), -40, 'amounts are numbers as before');
  assert.deepEqual(doc.saveLosses({ id: opened.id, path: p }).lost, [], 'nothing to warn about: a date is written as it shows');
  doc.save({ id: opened.id, path: p });
  assert.equal(fs.readFileSync(p, 'utf8'), text, 'the same file back');
  fs.rmSync(dir, { recursive: true, force: true });
});

test('a file of hundreds of thousands of rows has its dates read, and its widest row counts (R8)', () => {
  // 2.29.0's first candidate spread every row into Math.max to find the widest, which overflows the
  // stack at about 125,000 rows: such a file did not open at all.
  const rows = Array.from({ length: 300_000 }, (_, i) => [i % 2 ? '02/12/2026' : 'text']);
  rows.push(['13/02/2026', 'x', '25/12/2026']);
  const found = delimitedDates(rows, { order: 'dmy' });
  assert.equal(found.at(1, 0).value, DEC_2);
  assert.equal(found.at(rows.length - 1, 0).value, 46066);
  assert.equal(found.at(rows.length - 1, 2).value, 46381, 'the third field, only in the last row, is read too');
  assert.equal(found.at(0, 0), null);
});
