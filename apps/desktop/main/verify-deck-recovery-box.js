// Presentations: words still open in a text box, a table's cell or the notes are in the recovery copy (B246).
// A crash with a box half typed left nothing of it. The window tells the service what is typed as it is typed.
// Given up, or put in the presentation and saved, there is no copy left.
// Run alone with RUTBA_VERIFY_ONLY=deck-recovery-box.
import fs from 'node:fs';
import path from 'node:path';
import { buildPptx, Deck } from '@rutba/presentation';
import { deckWindow } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, doc */
export async function verifyDeckRecoveryBox(h, { dir }) {
  const { check, until, wait, doc } = h;
  const file = path.join(dir, 'deck-recovery-box.pptx');
  // The copy a crash now would leave of this presentation, opened as the start screen opens it.
  const copyOf = async () => {
    await wait(700);
    await doc.autosave({ now: true });
    const left = (await doc.recoverable()).find((e) => e.from === file);
    if (!left) return null;
    const s = await doc.recover({ file: left.file });
    try { return JSON.stringify(doc.model({ id: s.id, slide: 0 }).slide); } finally { doc.close({ id: s.id }); }
  };
  try {
    const d = Deck.open(buildPptx({ title: 'Plan', slides: [{ layout: 'title', title: 'Spring', body: ['One'] }] }));
    d.addTable(0, { rows: 2, cols: 2, cells: [['Tea', ''], ['', '']] });
    fs.writeFileSync(file, Buffer.from(await d.save()));
    const deck = await deckWindow(h, file);
    const escape = async () => {
      await deck.js(`document.querySelector('.sl-editor [contenteditable="true"], .sl-editor')?.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), 1`);
      await until(async () => (await deck.boxOpen()) === null, 'the box to close', 4000);
    };

    await deck.openBox('.sl-hit[data-shape]');
    await deck.type(' sale');
    const box = { copy: (await copyOf())?.includes('Spring sale') ?? null, open: await deck.boxOpen(), slide: deck.slide().includes('Spring sale') };
    check('presentations: words still open in a text box are in the recovery copy, and the box stays open', box.copy === true && box.open?.includes('Spring sale') && !box.slide, JSON.stringify(box));
    await deck.type(' week');
    const on = (await copyOf())?.includes('Spring sale week') ?? null;
    check('presentations: what is typed on in that box is in the next copy', on === true, JSON.stringify({ on }));
    await escape();
    await deck.saveKey();
    await deck.saysSaved(path.basename(file));
    const saved = { copy: await copyOf(), slide: deck.slide().includes('Spring sale week') };
    check('presentations: with the box closed and the file saved, no copy is left', saved.copy === null && saved.slide, JSON.stringify(saved).slice(0, 300));

    await deck.openBox('.sl-cell-hit[data-row="0"][data-col="0"]');
    await deck.type(' and cake');
    const cell = (await copyOf())?.includes('Tea and cake') ?? null;
    check('presentations: words still open in a table\'s cell are in the recovery copy', cell === true, JSON.stringify({ cell }));
    await escape();
    await wait(300);
  } catch (err) {
    check('presentations: the checks of an open box in the recovery copy ran', false, err.message);
  }
}
