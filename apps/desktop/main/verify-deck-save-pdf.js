// Presentations: PDF chosen in Save As (B214), as in Worksheets (verify-sheet-save-pdf.js).
// Run alone with RUTBA_VERIFY_ONLY=deck-save-pdf.
import fs from 'node:fs';
import path from 'node:path';
import { buildPptx } from '@rutba/presentation';
import { deckWindow } from './verify-open-words.js';
import { pdfMade, saveAsPdf } from './verify-sheet-save-pdf.js';

/** @param {object} h the harness: open, check, until, wait, press, errorsIn, doc */
export async function verifyDeckSavePdf(h, { dir }) {
  const { check } = h;
  try {
    const file = path.join(dir, 'save-pdf.pptx');
    fs.writeFileSync(file, buildPptx({ title: 'Plan', slides: [{ layout: 'title', title: 'Spring' }] }));
    const deck = await deckWindow(h, file);
    await deck.openBox('.sl-hit[data-shape]');
    await deck.type(' sale');
    const got = await saveAsPdf(deck, h, file, path.join(dir, 'save-pdf-slides.pdf'));
    got.words = deck.slide().includes('Spring sale');
    check('presentations: a PDF chosen in Save As is made, and the presentation stays in its own file, unsaved', pdfMade(got) && got.words, JSON.stringify(got));
  } catch (err) {
    check('presentations: the check of a PDF in Save As ran', false, err.message);
  }
}
