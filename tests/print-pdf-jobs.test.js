// B9, the rest (2.29.0): the PDF app and Data Files print through Office's own print dialog, as the
// other apps do, and not the system's.
//
// The PDF app drew every page as a picture before the system's dialog could open (a 300-page file
// said "Preparing to print…" with no count and no way to choose a range), and Data Files handed its
// window to the system's dialog. Now each hands the dialog a PDF: the PDF app its pages as they stand,
// made from the file's own pages; Data Files the template as the window draws it. The dialog counts
// it, shows page one, takes a range, copies and printer, and sends it as it sends every other job.
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';
import pdfDocument from '@rutba/pdf/document';
import pdfRead from '@rutba/pdf/reader';
import { tempDir } from './temp-dirs.js';
import { createPrintService } from '../apps/desktop/main/print.js';
import { createPdfService } from '../apps/desktop/main/pdf.js';
import { createMemoryFiles, setMemoryFiles, memoryFiles } from '../apps/desktop/main/memory-files.js';
import { createRequire } from 'node:module';

const { protectPdf } = createRequire(import.meta.url)('../packages/pdf/test/protect-fixture.js');
const { PdfDocument } = pdfDocument;
const { openPdf } = pdfRead;
const HERE = path.dirname(fileURLToPath(import.meta.url));
const read = (rel) => fs.readFileSync(path.join(HERE, '..', rel), 'utf8');

after(() => setMemoryFiles(null));

function pdfOf(pages) {
  const doc = new PdfDocument({ title: 'Invoices', created: '2026-11-30T09:00:00Z' });
  for (let i = 0; i < pages; i++) doc.addPage().text(`Sheet ${i + 1}`, 72, 100, { font: 'Helvetica', size: 12 });
  return doc.toBuffer();
}
const wordsOf = (bytes) => {
  const file = openPdf(new Uint8Array(bytes));
  return Array.from({ length: file.pageCount }, (_, i) => file.pageText(i).trim());
};

/** An Electron that only prints: a PDF job needs no window to be laid out in, only one to print from. */
function printingElectron() {
  const seen = { prints: [], laidOut: 0 };
  class BrowserWindow {
    constructor() {
      this.webContents = {
        on: () => {},
        setWindowOpenHandler: () => {},
        printToPDF: async () => { seen.laidOut += 1; throw new Error('a PDF is not laid out again'); },
        print: (options, done) => { seen.prints.push(options); done(true, ''); },
      };
    }
    async loadFile() {}
    async loadURL() {}
    isDestroyed() { return false; }
    destroy() {}
  }
  return { seen, electron: { BrowserWindow } };
}

test('a PDF a window hands the dialog is counted as it is, with page one for the small picture', async () => {
  const { seen, electron } = printingElectron();
  const print = createPrintService({ docs: {}, electron });
  const got = await print.pageSummary({ pdf: new Uint8Array(pdfOf(3)), name: 'Invoices', preview: true });
  assert.equal(got.kind, 'page');
  assert.equal(got.pages, 3);
  assert.deepEqual(wordsOf(got.first), ['Sheet 1']);
  assert.equal(seen.laidOut, 0, 'nothing laid out a second time');
  await assert.rejects(print.pageSummary({ pdf: new Uint8Array(0), name: 'Nothing' }), /nothing to print/);
});

test('Print sends the PDF straight to the printer chosen, all of it or the pages typed', async () => {
  const { seen, electron } = printingElectron();
  const print = createPrintService({ docs: {}, electron });
  const all = await print.page({ pdf: pdfOf(3), name: 'Invoices', options: { paper: 'A4' }, printer: 'Office Laser', copies: 2, silent: true });
  assert.equal(all.ok, true);
  assert.equal(seen.prints[0].silent, true);
  assert.equal(seen.prints[0].deviceName, 'Office Laser');
  assert.equal(seen.prints[0].copies, 2);

  const dir = tempDir('rl-printpdf-');
  const target = path.join(dir, 'two.pdf');
  const saved = await print.pagePdf({ pdf: pdfOf(3), name: 'Invoices', path: target, pages: [3, 1] });
  assert.equal(saved.pages, 2);
  assert.deepEqual(wordsOf(fs.readFileSync(target)), ['Sheet 3', 'Sheet 1']);
  assert.equal(seen.laidOut, 0);
});

test('a PDF from the Locker is not saved as a PDF outside it, and goes to the printer from memory', async () => {
  const { electron } = printingElectron();
  const print = createPrintService({ docs: {}, electron });
  const dir = tempDir('rl-printpdf-');
  await assert.rejects(print.pagePdf({ pdf: pdfOf(1), locked: true, name: 'Payslip', path: path.join(dir, 'out.pdf') }), (err) => err.code === 'LOCKER_ONLY');
  assert.ok(!fs.existsSync(path.join(dir, 'out.pdf')));
  setMemoryFiles(null);
  await assert.rejects(print.page({ pdf: pdfOf(1), locked: true, name: 'Payslip', printer: 'Office Laser', silent: true }), /in the Locker, and could not be printed without writing it out/);
});

test('the PDF app hands the dialog its pages as they stand, and says when they come from the Locker', async () => {
  const home = tempDir('rl-printpdf-');
  const plain = path.join(home, 'Invoices.pdf');
  fs.writeFileSync(plain, pdfOf(3));
  const pdf = createPdfService({ memoryFiles });
  const opened = await pdf.open({ path: plain });
  // Page three turned and put first, page two taken out: what the window shows is what prints.
  const got = await pdf.printPages({ pages: [{ source: opened.id, page: 2, rotate: 90 }, { source: opened.id, page: 0, rotate: 0 }] });
  assert.equal(got.locked, false);
  assert.deepEqual(wordsOf(got.bytes), ['Sheet 3', 'Sheet 1']);
  await assert.rejects(pdf.printPages({ pages: [] }), /nothing to print/);

  const table = createMemoryFiles({ root: path.join(home, 'mem') });
  setMemoryFiles(table);
  const inLocker = table.add({ name: 'Payslip.pdf', bytes: pdfOf(1), save: async () => {} });
  const held = await pdf.open({ path: inLocker });
  const fromLocker = await pdf.printPages({ pages: [{ source: held.id, page: 0 }] });
  assert.equal(fromLocker.locked, true, 'the print service then keeps it in memory');
  assert.deepEqual(wordsOf(fromLocker.bytes), ['Sheet 1']);
  setMemoryFiles(null);
});

test('a PDF opened with its password prints, and the dialog writes no copy of it without the password (R1)', async () => {
  const home = tempDir('rl-printpdf-');
  const locked = path.join(home, 'Salaries.pdf');
  fs.writeFileSync(locked, protectPdf(pdfOf(2), { kind: 'aes-256', user: 'u1', owner: 'o1' }));
  const pdf = createPdfService({ memoryFiles });
  const opened = await pdf.open({ path: locked });
  assert.equal(opened.locked, true);
  assert.equal((await pdf.unlock({ id: opened.id, password: 'u1' })).locked, false);

  // The whole file as it stands, and pages of it: both handed over readable without the password.
  for (const pages of [[{ source: opened.id, page: 0 }, { source: opened.id, page: 1 }], [{ source: opened.id, page: 1 }]]) {
    const got = await pdf.printPages({ pages });
    assert.equal(got.passwordProtected, true);
    assert.equal(got.locked, false);
    assert.doesNotMatch(Buffer.from(got.bytes).toString('latin1'), /\/Encrypt\s/);
    assert.deepEqual(wordsOf(got.bytes), pages.map((p) => `Sheet ${p.page + 1}`));
  }

  // The dialog counts it, draws page one and sends it; Save as PDF from it is refused, and writes nothing.
  const job = await pdf.printPages({ pages: [{ source: opened.id, page: 0 }, { source: opened.id, page: 1 }] });
  const { seen, electron } = printingElectron();
  const print = createPrintService({ docs: {}, electron });
  const summary = await print.pageSummary({ pdf: job.bytes, name: 'Salaries', preview: true });
  assert.equal(summary.pages, 2);
  assert.deepEqual(wordsOf(summary.first), ['Sheet 1']);
  // Sent from memory (the F1 test below has the detail): the table is there to hold it.
  setMemoryFiles(createMemoryFiles({ root: path.join(home, 'mem-print') }));
  const sent = await print.page({ pdf: job.bytes, passwordProtected: true, name: 'Salaries', printer: 'Office Laser', silent: true, pages: [2] });
  setMemoryFiles(null);
  assert.equal(sent.ok, true);
  assert.equal(seen.prints.length, 1);
  const out = path.join(home, 'copy.pdf');
  await assert.rejects(print.pagePdf({ pdf: job.bytes, passwordProtected: true, name: 'Salaries', path: out }), (err) => err.code === 'PASSWORD_PROTECTED' && err.message === 'This PDF is protected');
  assert.ok(!fs.existsSync(out));

  // A file with an owner password only opens without one: its pages keep their protection, and its copy may be saved, as before.
  const ownerOnly = path.join(home, 'Rules.pdf');
  fs.writeFileSync(ownerOnly, protectPdf(pdfOf(1), { kind: 'aes-256', user: '', owner: 'o1' }));
  const rules = await pdf.open({ path: ownerOnly });
  const kept = await pdf.printPages({ pages: [{ source: rules.id, page: 0 }] });
  assert.equal(kept.passwordProtected, false);
  assert.equal(openPdf(new Uint8Array(kept.bytes)).encrypted, true);

  // From the Locker it is still the Locker's: held in memory and refused as a PDF outside it.
  const table = createMemoryFiles({ root: path.join(home, 'mem') });
  setMemoryFiles(table);
  const inLocker = table.add({ name: 'Payslip.pdf', bytes: protectPdf(pdfOf(1), { kind: 'aes-256', user: 'u1', owner: 'o1' }), save: async () => {} });
  const held = await pdf.open({ path: inLocker });
  await pdf.unlock({ id: held.id, password: 'u1' });
  const fromLocker = await pdf.printPages({ pages: [{ source: held.id, page: 0 }] });
  assert.equal(fromLocker.locked, true);
  await assert.rejects(print.pagePdf({ pdf: fromLocker.bytes, locked: true, passwordProtected: true, name: 'Payslip', path: out }), (err) => err.code === 'LOCKER_ONLY');
  setMemoryFiles(null);

  // The dialog hands the app's word on to the print service with the bytes.
  assert.match(read('apps/desktop/renderer/print.js'), /passwordProtected: Boolean\(got\?\.passwordProtected\)/);
});

test('a file of many pages is read again once to learn whether it needs its password, not once a page (F2)', async () => {
  const home = tempDir('rl-printpdf-');
  const pdf = createPdfService({ memoryFiles });
  const ownerOnly = path.join(home, 'Handbook.pdf');
  fs.writeFileSync(ownerOnly, protectPdf(pdfOf(60), { kind: 'aes-256', user: '', owner: 'o1' }));
  const userToo = path.join(home, 'Salaries.pdf');
  fs.writeFileSync(userToo, protectPdf(pdfOf(3), { kind: 'aes-256', user: 'u1', owner: 'o1' }));
  const handbook = await pdf.open({ path: ownerOnly });
  const salaries = await pdf.open({ path: userToo });
  await pdf.unlock({ id: salaries.id, password: 'u1' });
  const real = pdfRead.openPdf;
  const readings = [];
  pdfRead.openPdf = (bytes, ...rest) => {
    readings.push(Buffer.from(bytes).equals(fs.readFileSync(ownerOnly)) ? 'handbook' : Buffer.from(bytes).equals(fs.readFileSync(userToo)) ? 'salaries' : 'other');
    return real(bytes, ...rest);
  };
  try {
    const every = Array.from({ length: 60 }, (_, page) => ({ source: handbook.id, page }));
    const got = await pdf.printPages({ pages: every });
    assert.equal(got.passwordProtected, false);
    assert.deepEqual(readings.filter((r) => r === 'handbook'), ['handbook'], 'read again once, for 60 pages');
    await pdf.printPages({ pages: every.slice(0, 30) });
    assert.equal(readings.filter((r) => r === 'handbook').length, 1, 'and kept for the next print');
    // Pages of two files: each is asked about once, and one that needs its password makes the job so.
    const mixed = await pdf.printPages({ pages: [...every.slice(0, 5), { source: salaries.id, page: 0 }, { source: salaries.id, page: 2 }, ...every.slice(5, 10)] });
    assert.equal(mixed.passwordProtected, true);
    assert.deepEqual(readings.filter((r) => r === 'salaries'), ['salaries']);
  } finally {
    pdfRead.openPdf = real;
  }
});

test('the unprotected pages of a PDF opened with its password go to the printer from memory, and no file of them is written (F1)', async () => {
  const home = tempDir('rl-printpdf-');
  const file = path.join(home, 'Salaries.pdf');
  fs.writeFileSync(file, protectPdf(pdfOf(3), { kind: 'aes-256', user: 'u1', owner: 'o1' }));
  const pdf = createPdfService({ memoryFiles });
  const opened = await pdf.open({ path: file });
  await pdf.unlock({ id: opened.id, password: 'u1' });
  const job = await pdf.printPages({ pages: [0, 1, 2].map((page) => ({ source: opened.id, page })) });
  assert.equal(job.passwordProtected, true);

  // An Electron that says how each job reached its window, and what job folders the temporary folder held while it printed.
  const jobFolders = () => new Set(fs.readdirSync(os.tmpdir()).filter((n) => n.startsWith('rutba-print-')));
  const before = jobFolders();
  const seen = { files: [], urls: [], printed: [], foldersWhilePrinting: [] };
  class BrowserWindow {
    constructor() {
      this.webContents = {
        on: () => {},
        setWindowOpenHandler: () => {},
        printToPDF: async () => { throw new Error('a PDF is not laid out again'); },
        print: (options, done) => {
          seen.printed.push(options);
          seen.foldersWhilePrinting.push([...jobFolders()].filter((n) => !before.has(n)));
          done(true, '');
        },
      };
    }
    async loadFile(p) { seen.files.push(p); }
    async loadURL(u) {
      seen.urls.push(u);
      // What the window is handed is the job held in the table: the pages, readable, never on the disk.
      const held = memoryFiles().entries().find((e) => e.info?.job);
      assert.ok(held, 'the job is in the table while it prints');
    }
    isDestroyed() { return false; }
    destroy() {}
  }
  const print = createPrintService({ docs: {}, electron: { BrowserWindow } });
  const table = createMemoryFiles({ root: path.join(home, 'mem') });
  setMemoryFiles(table);
  try {
    // The whole file, and a range of it.
    for (const pages of [null, [3, 1]]) {
      const sent = await print.page({ pdf: job.bytes, passwordProtected: true, name: 'Salaries', printer: 'Office Laser', silent: true, pages });
      assert.equal(sent.ok, true, String(pages));
    }
    assert.equal(seen.printed.length, 2);
    assert.deepEqual(seen.files, [], 'no job file loaded');
    assert.equal(seen.urls.length, 2);
    for (const u of seen.urls) assert.match(u, /^rutba:\/\/file\//);
    assert.deepEqual(seen.foldersWhilePrinting, [[], []], 'no job folder in the temporary folder while it printed');
    assert.deepEqual([...jobFolders()].filter((n) => !before.has(n)), [], 'nor after');
    assert.equal(table.entries().filter((e) => e.info?.job).length, 0, 'and the job is gone from the table');
  } finally {
    setMemoryFiles(null);
  }

  // With no table to hold it in, it is not printed at all, rather than written out.
  for (const pages of [null, [2]]) {
    await assert.rejects(print.page({ pdf: job.bytes, passwordProtected: true, name: 'Salaries', printer: 'Office Laser', silent: true, pages }), (err) => err.code === 'PASSWORD_PROTECTED' && err.message === 'This PDF is protected');
  }
  assert.equal(seen.printed.length, 2, 'nothing more printed');
  assert.deepEqual(seen.files, []);
  assert.deepEqual([...jobFolders()].filter((n) => !before.has(n)), [], 'and nothing written to the temporary folder');

  // A PDF with no such word still prints from a job file, as before.
  await print.page({ pdf: pdfOf(1), name: 'Invoices', printer: 'Office Laser', silent: true });
  assert.equal(seen.files.length, 1);
});

test('the PDF app and Data Files open the shared print dialog, and not the system one', () => {
  const app = read('apps/desktop/renderer/apps/pdf/index.js');
  assert.match(app, /import \{ PrintDialog \} from '\.\.\/\.\.\/print\.js';/);
  assert.match(app, /pdf: \(\) => shell\.pdf\.printPages\(/);
  assert.match(app, /<PrintDialog shell=\{shell\} job=\{printing\}/);
  assert.doesNotMatch(app, /shell\.print\.print\(/, 'the system dialog is not opened by Print');
  assert.ok(!fs.existsSync(path.join(HERE, '..', 'apps', 'desktop', 'renderer', 'apps', 'pdf', 'print-draw.js')), 'pages are no longer drawn as pictures to print');

  const base = read('apps/desktop/renderer/apps/base/documents.js');
  assert.match(base, /import \{ PrintDialog \} from '\.\.\/\.\.\/print\.js';/);
  assert.match(base, /<PrintDialog shell=\{shell\} job=\{asking\}/);
  assert.match(base, /pdf: async \(\) => \(await run\(data, \(\) => shell\.print\.toPDF\(/);
  assert.doesNotMatch(base, /shell\.print\.print\(/);

  // The dialog asks a PDF job for its bytes once, hides the paper it cannot change, and sends the bytes.
  const dialog = read('apps/desktop/renderer/print.js');
  assert.match(dialog, /jobPdf\.current \|\|= Promise\.resolve\(\)\.then\(\(\) => now\.pdf\(\)\)/);
  assert.match(dialog, /rw-print-own-paper/);
  assert.match(dialog, /shell\.print\.page\(\{ \.\.\.\(await jobBody\(laid\)\)/);
});
