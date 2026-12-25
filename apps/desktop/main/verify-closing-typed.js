// Words typed while the save on closing is still running (B228). The window took them, the save had its words
// already, and the window closed on them. Now it takes no typing while it saves to close. The disk is slow here
// for as long as the check needs. A save given up lets the typing in again. Worksheets, Documents, Presentations.
// Run alone with RUTBA_VERIFY_ONLY=closing-typed.
import fs from 'node:fs';
import path from 'node:path';
import { buildDocx, buildXlsx } from '@rutba/ooxml/build';
import { buildPptx } from '@rutba/presentation';
import { slowDisk } from './verify-sheet-leave.js';
import { answerClosing, bookWindow, cellOf, deckWindow, onDisk, pageWindow } from './verify-open-words.js';

/** @param {object} h the harness: open, check, until, wait, press, typeText, doc, idle */
export async function verifyClosingTyped(h, { dir }) {
  const { check, until, wait, press, typeText, doc, idle } = h;
  let letGo = null;
  const release = async () => { const go = letGo; letGo = null; await go?.(); };
  const q = answerClosing(0);
  const sheet = {
    name: 'sheets', ending: 'xlsx', open: bookWindow,
    bytes: () => buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept']] }] }),
    type: async (b, text) => { await b.begin(text === 'Before' ? 'A2' : 'A3', text); await press(b.wc, 'Return'); await wait(300); },
    more: async (b, text) => { await typeText(b.wc, text); await press(b.wc, 'Return'); },
    held: (b) => JSON.stringify([b.textOf('A2'), b.textOf('A3')]),
    read: (file) => onDisk(doc, file, (m) => JSON.stringify([cellOf(m, 'A2')?.text ?? '', cellOf(m, 'A3')?.text ?? ''])),
  };
  const word = {
    name: 'word', ending: 'docx', open: pageWindow,
    bytes: () => buildDocx({ paragraphs: ['Kept '] }),
    type: async (b, text) => { await typeText(b.wc, text); await wait(500); },
    more: (b, text) => typeText(b.wc, text),
    held: (b) => b.words(),
    read: (file) => onDisk(doc, file, (m) => JSON.stringify(m.blocks ?? m)),
  };
  const deck = {
    name: 'presentations', ending: 'pptx', open: async (hh, file) => { const b = await deckWindow(hh, file); await b.openBox('.sl-hit[data-shape]'); return b; },
    bytes: () => buildPptx({ title: 'Plan', slides: [{ layout: 'title', title: 'Kept ' }] }),
    type: async (b, text) => { await typeText(b.wc, text); await wait(300); },
    more: (b, text) => typeText(b.wc, text),
    held: async (b) => b.slide() + ((await b.boxOpen()) ?? ''),
    read: (file) => onDisk(doc, file, (m) => JSON.stringify(m.slide), { slide: 0 }),
  };
  try {
    for (const app of [sheet, word, deck]) {
      const file = path.join(dir, `closing-typed.${app.ending}`);
      fs.writeFileSync(file, app.bytes());
      const b = await app.open(h, file);
      await app.type(b, 'Before');
      q.asked = 0;
      const steps = { quiet: await idle(5000) };
      letGo = await slowDisk();
      b.w.close();
      await until(() => q.asked === 1, 'the question', 5000);
      // The answer has to reach the window, and its save the service, before there is anything to wait for.
      await wait(700);
      steps.saving = !(await idle(1500));
      await app.more(b, 'During');
      await wait(500);
      steps.stillSaving = !b.w.isDestroyed() && !(await idle(300));
      const taken = b.w.isDestroyed() ? null : (await app.held(b)).includes('During');
      await release();
      const gone = await until(() => b.w.isDestroyed(), 'the window to close', 10000).then(() => true, () => false);
      await wait(300);
      const words = await app.read(file);
      const got = { ...steps, taken, gone, asked: q.asked, before: words.includes('Before'), during: words.includes('During') };
      check(`${app.name}: words typed while the save on closing runs are not taken and lost: the window takes none, and closes on what the file has`,
        Object.values(steps).every(Boolean) && taken === false && gone && got.before && !got.during && q.asked === 1, JSON.stringify(got));
      if (!gone) { q.response = 1; b.w.close(); await wait(500); q.response = 0; }

      // A new document, Save chosen, and the name given up: the window stays and takes typing.
      const n = await app.open(h, null).catch((err) => ({ failed: err.message }));
      if (n.failed) { check(`${app.name}: after a save on closing is given up, typing goes on`, false, n.failed); continue; }
      await app.type(n, 'Before');
      q.asked = 0;
      if (globalThis.__rutbaCheckDialogAnswers) globalThis.__rutbaCheckDialogAnswers.length = 0;
      globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: null });
      n.w.close();
      await until(() => q.asked === 1, 'the question', 5000);
      await wait(1000);
      const stayed = !n.w.isDestroyed();
      if (stayed) await app.more(n, 'After');
      await wait(600);
      const took = stayed && (await app.held(n)).includes('After');
      check(`${app.name}: after a save on closing is given up, typing goes on`, stayed && took, JSON.stringify({ stayed, took }));
      if (stayed) { q.response = 1; n.w.close(); await wait(500); q.response = 0; }
    }
  } catch (err) {
    check('closing: the checks of typing while a window saves to close ran', false, err.message);
  } finally {
    q.restore();
    await release();
  }
}
