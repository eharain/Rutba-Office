// Worksheets: PDF chosen in Save As (B214). The list offered it and the save then refused. It is made as File,
// Export makes one, and is a copy: the window keeps its own file and its unsaved mark.
// Run alone with RUTBA_VERIFY_ONLY=sheet-save-pdf.
import fs from 'node:fs';
import path from 'node:path';
import { buildXlsx } from '@rutba/ooxml/build';
import { bookWindow } from './verify-open-words.js';

/** Save As answered with a PDF, and what came of it. */
export async function saveAsPdf(b, { doc, wait, errorsIn }, file, pdf) {
  fs.rmSync(pdf, { force: true });
  const before = fs.readFileSync(file);
  globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: pdf });
  await b.saveAsKey();
  const said = await b.saysSaved(path.basename(pdf));
  if (globalThis.__rutbaCheckDialogAnswers) globalThis.__rutbaCheckDialogAnswers.length = 0; // not left for another check
  await wait(300);
  const head = fs.existsSync(pdf) ? fs.readFileSync(pdf).subarray(0, 5).toString('latin1') : null;
  return { said, head, errors: await errorsIn(b.w), unsaved: await b.unsaved(), own: doc.sessions().find((s) => s.id === b.id)?.path === file, same: before.equals(fs.readFileSync(file)) };
}
export const pdfMade = (r) => r.said && r.head === '%PDF-' && r.errors.length === 0 && r.unsaved && r.own && r.same;

/** @param {object} h the harness: open, check, until, wait, press, typeText, errorsIn, doc */
export async function verifySheetSavePdf(h, { dir }) {
  const { check } = h;
  try {
    const file = path.join(dir, 'save-pdf.xlsx');
    fs.writeFileSync(file, buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept', 5]] }] }));
    const book = await bookWindow(h, file);
    await book.begin('A2', 'Not in the file');
    const got = await saveAsPdf(book, h, file, path.join(dir, 'save-pdf-sheets.pdf'));
    check('sheets: a PDF chosen in Save As is made, and the workbook stays in its own file, unsaved', pdfMade(got), JSON.stringify(got));
  } catch (err) {
    check('sheets: the check of a PDF in Save As ran', false, err.message);
  }
}
