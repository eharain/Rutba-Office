// The print dialog is the only one (Office 2.27.0): Print sends the job
// straight to the printer chosen in it, on the paper the pages were laid out
// for, and the system's dialog opens only from its own button.
//
// A check run never reaches a printer: the print service lays the job out and
// keeps what the printer would have been told in globalThis.__rutbaPrints,
// answering as sent, or as asked in globalThis.__rutbaPrintAnswers. So this
// reads, in the real windows, what a real printer would be handed.
//
// A document: the dialog names it, draws page one small, counts the sheets
// and opens on the system's default printer; Print sends every sheet there,
// silently, upright on A4. Pages typed are the only ones sent, and what is
// not pages of the print stops Print. A print the printer does not take
// leaves the dialog open and says so; "System dialog" sends the same job
// with the system's dialog asked for. A workbook too wide for upright paper
// goes sideways on Automatic, on the paper chosen, and upright when a person
// says so. On a computer with no printer the dialog says so and only Save as
// PDF can be pressed. A workbook of more than 200 pages has no small picture:
// the dialog shows its count and no empty page beside it (B291).
//
// The paper a print starts on (2.28.0): a workbook whose file names no paper
// opens on the paper last chosen in Worksheets, kept when it is chosen; with
// none kept, on the region's paper; and a workbook whose file names a paper
// opens on that. A check run has no region but the one a check gives it
// (globalThis.__rutbaCheckRegion), and the setting is taken away at the end.
// Run alone with RUTBA_VERIFY_ONLY=print-dialog.

import fs from 'node:fs';
import path from 'node:path';
import { buildDocx, buildXlsx } from '@rutba/ooxml/build';
import { raise } from './verify-steady.js';

/**
 * @param {object} h the harness: open, check, until, wait, press, errorsIn
 * @param {{ dir: string }} args where the files are written
 */
export async function verifyPrintDialog({ open, check, until, wait, press, errorsIn }, { dir }) {
  const ok = (p) => p.then(() => true).catch(() => false);
  const root = path.join(dir, 'print-dialog');
  const sentBefore = (globalThis.__rutbaPrints ||= []).length;
  const sent = () => globalThis.__rutbaPrints.slice(sentBefore);
  try {
    fs.mkdirSync(root, { recursive: true });
    const docName = 'Lease for the shop.docx';
    const docFile = path.join(root, docName);
    fs.writeFileSync(docFile, buildDocx({ styles: true, paragraphs: Array.from({ length: 150 }, (_, i) => ({ text: `Clause ${i + 1}. The tenant keeps the shop in good order and the owner keeps the roof.` })) }));
    const rows = [];
    for (let r = 0; r < 150; r++) {
      const row = [];
      for (let c = 0; c < 13; c++) row.push(r === 0 ? `Month ${c + 1}` : r * 100 + c);
      rows.push(row);
    }
    const bookFile = path.join(root, 'Sales by month.xlsx');
    fs.writeFileSync(bookFile, buildXlsx({ sheets: [{ name: 'Sales', rows }] }));

    const word = await open('word', docFile);
    const tools = (win) => {
      const js = (code) => win.webContents.executeJavaScript(code);
      const q = (sel) => `document.querySelector(${JSON.stringify(sel)})`;
      const PRINT = '.rw-dialog-foot .rw-btn.primary';
      const count = async () => {
        const said = await js(`${q('.rw-print-what .chip')}?.textContent || ''`);
        return { said, numbers: (said.match(/\d+/g) || []).map(Number) };
      };
      return {
        js, q, PRINT, count,
        has: (sel) => js(`Boolean(${q(sel)})`),
        click: (sel) => js(`(${q(sel)}?.click(), 1)`),
        type: (sel, value) => js(`(() => { const n = ${q(sel)}; if (!n) return 0; Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(n, ${JSON.stringify(String(value))}); n.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`),
        /** A list set to one of its values, as a person choosing it does. `find` is the list, as an expression. */
        choose: (find, value) => js(`(() => { const n = ${find}; if (!n) return 0; Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(n, ${JSON.stringify(value)}); n.dispatchEvent(new Event('change', { bubbles: true })); return 1; })()`),
        /** Ctrl+P, and the dialog with its sheets counted. */
        dialog: async () => {
          raise(win);
          await press(win.webContents, 'p', { modifiers: ['control'] });
          const opened = await ok(until(() => js(`Boolean(${q('.rw-print-what')})`), 'the print dialog', 8000));
          await until(async () => (await count()).numbers.length > 0, 'the sheets counted', 25000).catch(() => {});
          return opened;
        },
        closed: () => ok(until(() => js(`!${q('.rw-print-what')}`), 'the dialog to close', 8000)),
        disabled: (sel) => js(`Boolean(${q(sel)}?.disabled)`),
        /**
         * A button once it can be pressed, as a person waits for it: Print and System dialog are greyed
         * until the system has said which printers there are, which takes Windows a moment longer on a
         * busy computer. A press on a greyed button does nothing, and every job after it is counted one short.
         */
        pressable: (sel) => ok(until(() => js(`(() => { const b = ${q(sel)}; return Boolean(b) && !b.disabled; })()`), 'the button to be one that can be pressed', 30000)),
      };
    };
    const w = tools(word);
    const opened = await w.dialog();
    const listed = (await w.js(`window.rutbaOffice.print.printers()`)) || [];

    if (!listed.length) {
      // No printer on this computer: the dialog says so, and only a PDF can be had.
      const none = await w.js(`(() => {
        const s = ${w.q('.rw-print-printer')};
        return { greyed: Boolean(s?.disabled), says: (s?.closest('.rw-field')?.querySelector('.rw-hint')?.textContent || '').trim().length, print: Boolean(${w.q(w.PRINT)}?.disabled), system: Boolean(${w.q('.rw-print-system')}?.disabled),
          pdf: [...document.querySelectorAll('.rw-dialog-foot .rw-btn')].filter((b) => !b.disabled).length };
      })()`);
      check('print dialog: with no printer installed the dialog says so under a greyed list, Print and System dialog cannot be pressed, and Save as PDF and Cancel can',
        opened && none.greyed && none.says > 20 && none.print && none.system && none.pdf === 2, JSON.stringify(none));
      await press(word.webContents, 'Escape');
      return;
    }

    /* ── a document: named, pictured, counted, on the default printer ── */
    const drawn = await ok(until(() => w.js(`${w.q('.rw-print-first canvas')}?.dataset.drawn === 'yes'`), 'page one drawn', 20000));
    const ink = await w.js(`(() => { const c = ${w.q('.rw-print-first canvas')}; if (!c || !c.width) return 0; const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data; let n = 0; for (let i = 0; i < d.length; i += 4) if (d[i] + d[i + 1] + d[i + 2] < 600) n += 1; return n; })()`);
    const named = await w.js(`${w.q('.rw-print-name')}?.textContent || ''`);
    const whole = (await w.count()).numbers[0] || 0;
    // The default as Windows names it, waited for: on a busy computer the quick list comes before it, with none
    // marked, and the dialog moves to the default once it is named (B65). The first in a list with none marked is not it.
    const settledList = (await w.js(`window.rutbaOffice.print.printers({ settle: true })`)) || listed;
    const expected = settledList.find((p) => p.default)?.name || settledList[0].name;
    await until(() => w.js(`(() => { const s = ${w.q('.rw-print-printer')}; return s?.value === ${JSON.stringify(expected)} && s.options[0]?.value === ${JSON.stringify(expected)}; })()`), 'the dialog on the default printer', 30000).catch(() => {});
    const list = await w.js(`(() => { const s = ${w.q('.rw-print-printer')}; return { value: s?.value || '', first: s?.options[0]?.value || '', options: s?.options.length || 0, greyed: Boolean(s?.disabled) }; })()`);
    check('print dialog: a document is named at the top with page one drawn small and its sheets counted, and the list of printers opens on the system default, put first',
      opened && named.includes('Lease for the shop') && drawn && ink > 40 && whole >= 2 && list.options === listed.length && !list.greyed && list.value === expected && list.first === expected,
      JSON.stringify({ opened, named, drawn, ink, whole, list, expected, printers: listed.length }));

    // A printer that is not ready says so under the list once the system has answered; a ready one says nothing.
    const marked = (await w.js(`window.rutbaOffice.print.printers({ states: true })`)) || listed;
    const state = marked.find((p) => p.name === list.value)?.state || '';
    const hinted = () => w.js(`Boolean((${w.q('.rw-print-printer')}?.closest('.rw-field')?.querySelector('.rw-hint')?.textContent || '').trim())`);
    const agrees = await ok(until(async () => (await hinted()) === Boolean(state), 'the list to say what the system says of the printer', 30000));
    check('print dialog: the printer it opens on says under the list that it is not ready when the system says so, and says nothing when it is ready',
      agrees, JSON.stringify({ printer: list.value, state: state || 'ready', hinted: await hinted() }));

    /* ── Print: straight to the printer chosen, every sheet, upright on A4 ── */
    await w.click(w.PRINT);
    const went = await ok(until(() => sent().length === 1 || null, 'the job handed on', 30000));
    const shut = await w.closed();
    const first = sent()[0] || {};
    const saidSent = await w.js(`[...document.querySelectorAll('.rw-toast.good')].map((n) => n.textContent).pop() || ''`);
    check('print dialog: Print sends the document straight to the printer chosen, with no system dialog asked for, every sheet, one copy, upright on A4; the dialog closes and says how many sheets went',
      went && first.silent === true && first.deviceName === expected && first.pageSize === 'A4' && first.landscape === false && first.copies === 1 && first.sheets === whole && shut && saidSent.includes(String(whole)),
      JSON.stringify({ went, job: first, shut, saidSent }));

    /* ── pages typed, copies, a print the printer does not take, and the system's dialog ── */
    await w.dialog();
    await w.type('.rw-print-pages', '999');
    await wait(300);
    const wrong = await w.js(`({ marked: ${w.q('.rw-print-pages')}?.getAttribute('aria-invalid') === 'true', print: Boolean(${w.q(w.PRINT)}?.disabled) })`);
    await w.type('.rw-print-pages', '2');
    await w.type('.rw-dialog input[type="number"]', '3');
    await until(async () => { const n = (await w.count()).numbers; return n.length === 2 && n[0] === 1 && n[1] === whole; }, 'one of the sheets chosen', 6000).catch(() => {});
    const chosen = await w.count();
    globalThis.__rutbaPrintAnswers = [{ ok: false, said: 'Print job failed' }];
    const canPrint = await w.pressable(w.PRINT);
    await w.click(w.PRINT);
    const refusedSent = await ok(until(() => sent().length === 2 || null, 'the second job handed on', 30000));
    const saysWhy = await ok(until(() => w.js(`document.querySelectorAll('.rw-toast.bad').length > 0`), 'the dialog says the printer did not take it', 8000));
    const refusal = await w.js(`[...document.querySelectorAll('.rw-toast.bad')].map((n) => n.textContent).pop() || ''`);
    await wait(400);
    const stayed = await w.has('.rw-print-what');
    const second = sent()[1] || {};
    check('print dialog: what is typed in Pages that is not pages of the print is marked and stops Print; page 2 typed with three copies sends that one sheet three times; a print the printer does not take leaves the dialog open and says so in its own words',
      wrong.marked && wrong.print && chosen.numbers[0] === 1 && chosen.numbers[1] === whole && refusedSent && second.sheets === 1 && second.copies === 3 && second.silent === true && saysWhy && refusal.length > 20 && !refusal.includes('Print job failed') && stayed,
      JSON.stringify({ wrong, chosen: chosen.said, canPrint, job: second, saysWhy, refusal, stayed }));

    await w.pressable('.rw-print-system');
    await w.click('.rw-print-system');
    const thirdSent = await ok(until(() => sent().length === 3 || null, 'the third job handed on', 30000));
    const shutAgain = await w.closed();
    const third = sent()[2] || {};
    check('print dialog: System dialog sends the same job to the same printer with the system\'s own dialog asked for, and that is the only way it is asked for',
      thirdSent && third.silent === false && third.deviceName === expected && third.sheets === 1 && third.copies === 3 && shutAgain && sent().filter((j) => j.silent === false).length === 1,
      JSON.stringify({ job: third, shutAgain }));
    const complaints = (await errorsIn(word)).filter((s) => !refusal || !(s.includes(refusal) || refusal.includes(s)));

    /* ── a workbook too wide for upright paper ── */
    const book = await open('sheets', bookFile);
    const s = tools(book);
    const bookOpened = await s.dialog();
    const PAPER = `[...document.querySelectorAll('.rw-dialog select')].find((n) => [...n.options].some((o) => o.value === 'Letter') && [...n.options].some((o) => o.value === 'A4'))`;
    const way = await s.js(`${s.q('.rw-print-way')}?.value || ''`);
    await s.choose(PAPER, 'Letter');
    await wait(900);
    await until(async () => (await s.count()).numbers.length > 0, 'the sheets counted on Letter', 15000).catch(() => {});
    const canPrintBook = await s.pressable(s.PRINT);
    await s.click(s.PRINT);
    const wideSent = await ok(until(() => sent().length === 4 || null, 'the workbook handed on', 30000));
    await s.closed();
    const wide = sent()[3] || {};
    // Upright because a person says so: the choice stands over the sheet's shape.
    await s.dialog();
    await s.choose(s.q('.rw-print-way'), 'portrait');
    await wait(900);
    await until(async () => (await s.count()).numbers.length > 0, 'the sheets counted upright', 15000).catch(() => {});
    await s.pressable(s.PRINT);
    await s.click(s.PRINT);
    const tallSent = await ok(until(() => sent().length === 5 || null, 'the workbook handed on upright', 30000));
    await s.closed();
    const tall = sent()[4] || {};
    check('print dialog: a workbook too wide for upright paper is on Automatic and goes to the printer sideways, on the paper chosen in the dialog; upright chosen by a person goes upright',
      bookOpened && way === 'auto' && wideSent && wide.silent === true && wide.landscape === true && wide.pageSize === 'Letter' && wide.deviceName === expected && tallSent && tall.landscape === false,
      JSON.stringify({ way, canPrint: canPrintBook, wide, tall }));

    /* ── a workbook too long for the small picture ── */
    const longFile = path.join(root, 'Every sale.xlsx');
    fs.writeFileSync(longFile, buildXlsx({ sheets: [{ name: 'Sales', rows: Array.from({ length: 14000 }, (_, r) => Array.from({ length: 8 }, (_c, c) => (r === 0 ? `Month ${c + 1}` : r * 10 + c))) }] }));
    const long = await open('sheets', longFile);
    const l = tools(long);
    const longOpened = await l.dialog();
    await until(async () => (await l.count()).numbers.length > 0, 'the long workbook counted', 30000).catch(() => {});
    const longPages = (await l.count()).numbers[0] || 0;
    const noEmptyPage = await ok(until(async () => !(await l.has('.rw-print-first')), 'the empty page to go', 5000));
    const stillThere = await l.has('.rw-print-what');
    if (process.env.RUTBA_VERIFY_SHOTS) {
      fs.mkdirSync(process.env.RUTBA_VERIFY_SHOTS, { recursive: true });
      fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_SHOTS, 'print-dialog-long.png'), (await long.webContents.capturePage()).toPNG());
    }
    await press(long.webContents, 'Escape');
    await l.closed();
    check('print dialog: a workbook of more than 200 pages shows its count with no empty page beside it, as no picture of it is made (B291)',
      longOpened && longPages > 200 && noEmptyPage && stillThere, JSON.stringify({ longOpened, longPages, noEmptyPage, stillThere }));

    /* ── the paper a print starts on: the one last chosen in the app, else the region's ── */
    const KEY = 'print.paper.sheets';
    const kept = () => s.js(`window.rutbaOffice.store.get({ key: ${JSON.stringify(KEY)}, fallback: null })`);
    const forget = () => s.js(`window.rutbaOffice.store.delete({ key: ${JSON.stringify(KEY)} }).then(() => 1)`);
    const keptAfterPrint = await kept();
    const plainFile = path.join(root, 'Stock on hand.xlsx');
    fs.writeFileSync(plainFile, buildXlsx({ sheets: [{ name: 'Stock', rows: [['Item', 'Count'], ['Pens', 12], ['Paper', 40]] }] }));
    const plain = await open('sheets', plainFile);
    const p = tools(plain);
    /** The dialog opened on a window, the paper it opened on read, and the dialog left by Escape. */
    const opensOn = async (t, win, then = null) => {
      await t.dialog();
      const paper = await t.js(`${PAPER}?.value || ''`);
      if (then) await then();
      await press(win.webContents, 'Escape');
      await t.closed();
      return paper;
    };
    let onKept = '';
    let onChosen = '';
    let keptAfterChoice = null;
    let onLetterRegion = '';
    let onOtherRegion = '';
    let onFiles = '';
    try {
      // Letter was chosen in the first workbook: a workbook that names no paper opens on it. A5 chosen here
      // is kept though the dialog is left without printing.
      onKept = await opensOn(p, plain, async () => {
        await p.choose(PAPER, 'A5');
        await wait(400);
      });
      keptAfterChoice = await kept();
      onChosen = await opensOn(p, plain);
      // Nothing kept: the region's paper.
      await forget();
      globalThis.__rutbaCheckRegion = 'US';
      onLetterRegion = await opensOn(p, plain);
      globalThis.__rutbaCheckRegion = 'PK';
      onOtherRegion = await opensOn(p, plain);
      // The first workbook was printed on Letter with its settings kept in the file: its own paper stands.
      onFiles = await opensOn(s, book);
    } finally {
      delete globalThis.__rutbaCheckRegion;
      await forget().catch(() => {});
    }
    check('print dialog: a workbook whose file names no paper opens on the paper last chosen in Worksheets, and a paper chosen is kept though nothing is printed; with none kept it opens on the region\'s paper, Letter or A4; a workbook whose file names a paper opens on that',
      keptAfterPrint === 'Letter' && onKept === 'Letter' && keptAfterChoice === 'A5' && onChosen === 'A5' && onLetterRegion === 'Letter' && onOtherRegion === 'A4' && onFiles === 'Letter',
      JSON.stringify({ keptAfterPrint, onKept, keptAfterChoice, onChosen, onLetterRegion, onOtherRegion, onFiles }));

    complaints.push(...(await errorsIn(book)));
    complaints.push(...(await errorsIn(plain)));
    check('print dialog: none of that reported an error beyond the print the check had refused', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('print dialog: the check ran to the end', false, err?.message || String(err));
  } finally {
    delete globalThis.__rutbaPrintAnswers;
  }
}
