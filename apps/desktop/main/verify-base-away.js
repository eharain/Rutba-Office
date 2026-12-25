// Data Files: a cell half typed in the table view when the person goes to another window (B207). It was saved
// and closed as the window lost the keyboard, half a value written to the record. It stays open now, as in
// Worksheets (B206), and closing the window asks.
// Run alone with RUTBA_VERIFY_ONLY=base-away.
import fs from 'node:fs';
import path from 'node:path';
import { Base } from '@rutba/database';
import { answerClosing } from './verify-open-words.js';
import { raise } from './verify-steady.js';

/** @param {object} h the harness: open, check, until, wait, press, typeText */
export async function verifyBaseAway({ open, check, until, wait, press, typeText }, { dir }) {
  const file = path.join(dir, 'Larkspur away.rbase');
  const q = answerClosing(2);
  const names = () => { const b = Base.open(file); try { return b.rows('Products').map((r) => r.Name); } finally { b.close(); } };
  try {
    for (const s of ['', '-wal', '-shm']) fs.rmSync(file + s, { force: true });
    const b = Base.open(file);
    b.createTable({ name: 'Products', fields: [{ name: 'Name', type: 'text' }, { name: 'Shelf', type: 'text' }] });
    for (const n of ['Milk', 'Bread', 'Tea']) b.insert('Products', { Name: n, Shelf: 'A' });
    b.close();
    const other = await open('sheets', null);
    const start = async () => {
      const w = await open('base', file);
      const js = (code) => w.webContents.executeJavaScript(code);
      await until(() => js(`Boolean(document.querySelector('.bs-tables [data-table="Products"]'))`), 'the database', 8000);
      await js(`document.querySelector('.bs-tables [data-table="Products"]').click(), 1`);
      await until(() => js(`document.querySelectorAll('.bs-body .bs-td[data-field="Name"]').length >= 3`), 'the records', 5000);
      raise(w);
      await until(() => js('document.hasFocus()'), 'the keyboard', 5000);
      const held = () => js(`document.querySelector('.bs-edit')?.value ?? null`);
      const begin = async (row, text) => {
        await js(`[...document.querySelectorAll('.bs-body .bs-td[data-field="Name"]')][${row}].dispatchEvent(new MouseEvent('dblclick', { bubbles: true })), 1`);
        await until(async () => (await held()) !== null, 'the cell to open', 4000);
        await js(`(() => { const e = document.querySelector('.bs-edit'); e.focus(); e.setSelectionRange(e.value.length, e.value.length); return 1; })()`);
        await typeText(w.webContents, text);
      };
      const away = async () => { other.webContents.focus(); await until(() => js('!document.hasFocus()'), 'the window to lose the keyboard', 5000); await wait(600); };
      const back = async () => { raise(w); await until(() => js('document.hasFocus()'), 'the keyboard again', 5000); await wait(200); };
      return { w, js, held, begin, away, back };
    };
    const close = async (d, answer) => {
      q.asked = 0;
      q.response = answer;
      d.w.close();
      await until(() => d.w.isDestroyed() || (answer === 2 && q.asked > 0), 'the window to close or ask', 6000).catch(() => {});
      await wait(500);
      return { gone: d.w.isDestroyed(), asked: q.asked };
    };

    let d = await start();
    await d.begin(0, ' semi');
    await d.away();
    const half = { open: await d.held(), record: names()[0] };
    check('base: a cell half typed stays open while another window is in front, and its record is as it was', half.open === 'Milk semi' && half.record === 'Milk', JSON.stringify(half));
    const stay = await close(d, 2);
    stay.open = stay.gone ? null : await d.held();
    check('base: closing with it open asks, and Cancel leaves it open', !stay.gone && stay.asked === 1 && stay.open === 'Milk semi', JSON.stringify(stay));
    if (!stay.gone) {
      await d.back();
      if ((await d.held()) !== null) await typeText(d.w.webContents, ' skimmed');
      await press(d.w.webContents, 'Return');
      await until(() => names()[0] === 'Milk semi skimmed', 'the record', 4000).catch(() => {});
    }
    check('base: back in the window the typing goes on, and Enter saves it all', names()[0] === 'Milk semi skimmed', JSON.stringify(names()));

    // To another field of the same window, it is still saved at once.
    if (!d.w.isDestroyed()) {
      await d.begin(1, ' rolls');
      await d.js(`(() => { const n = document.querySelector('.bs-body .bs-new input, .bs-body input:not(.bs-edit), input:not(.bs-edit), button'); n?.focus(); return Boolean(n); })()`);
      await until(() => names()[1] === 'Bread rolls', 'the record', 4000).catch(() => {});
      const calm = await close(d, 2);
      check('base: left for another place in the window it is saved, and closing then asks nothing', names()[1] === 'Bread rolls' && calm.gone && calm.asked === 0, JSON.stringify({ names: names(), ...calm }));
    }

    d = await start();
    await d.begin(2, ' leaves');
    await d.away();
    const saved = { ...await close(d, 0), names: names() };
    check('base: Save in that question writes the value and closes', saved.gone && saved.asked === 1 && saved.names[2] === 'Tea leaves', JSON.stringify(saved));
    d = await start();
    await d.begin(2, ' no');
    await d.away();
    const dropped = { ...await close(d, 1), names: names() };
    check('base: Don\'t save there leaves the record as it was', dropped.gone && dropped.asked === 1 && dropped.names[2] === 'Tea leaves', JSON.stringify(dropped));
  } catch (err) {
    check('base: the checks of a cell left half typed ran', false, err.message);
  } finally {
    q.restore();
  }
}
