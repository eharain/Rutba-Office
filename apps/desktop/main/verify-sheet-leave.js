// Worksheets: an entry half typed when the person goes to another window (B206, 2.30.0).
//
// The cell's editor closed as soon as the window lost the keyboard, so the
// half typed so far was the entry, and what was typed on coming back began a
// new one over it. Here each entry is begun, the keyboard goes to another
// window and comes back, and the rest is typed. An entry left open must not
// be lost with its window either, so workbooks are closed as from the taskbar
// with another window in front, and the question is answered each way. The
// question is the platform's own box; it is answered here and never shown.
//
// The same question after a save that did not put everything in the window's
// file (B210, B211): words typed while a slow save ran, and a PDF, which is a
// copy. The window stays, marked unsaved.
//
// Run alone with RUTBA_VERIFY_ONLY=sheet-leave.
import fs from 'node:fs';
import net from 'node:net';
import path from 'node:path';
import { dialog } from 'electron';
import { buildXlsx } from '@rutba/ooxml/build';
import { isEncryptedPackage } from '@rutba/office-formats/crypt';
import { readsDayFirst } from '@rutba/formula';
import { validationSpec } from '../renderer/apps/sheets/rule-specs.js';
import { raise } from './verify-steady.js';

/**
 * Every file read, file write and compression in this process, kept waiting
 * until the answer is called: a slow disk, for as long as a check needs one.
 * A save runs on the document service's own thread, where nothing here can
 * reach it, but all threads share Node's few workers for such work. Each is
 * given a read of a pipe that says nothing until it is let go.
 */
export async function slowDisk() {
  const workers = Number(process.env.UV_THREADPOOL_SIZE) || 4;
  const name = `\\\\.\\pipe\\rutba-office-slow-${process.pid}-${Date.now()}`;
  const ends = [];
  const server = net.createServer((s) => { s.on('error', () => {}); ends.push(s); });
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(name, resolve); });
  const files = [];
  for (let i = 0; i < workers; i++) files.push(await fs.promises.open(name, 'r+'));
  const reads = files.map((f) => f.read(Buffer.alloc(1), 0, 1, null).catch(() => {}));
  return async () => {
    while (ends.length < workers) await new Promise((resolve) => { setTimeout(resolve, 10); });
    for (const s of ends) s.write('.');
    await Promise.all(reads);
    await Promise.all(files.map((f) => f.close().catch(() => {})));
    for (const s of ends) s.destroy();
    server.close();
  };
}

/**
 * @param {object} h the harness: open, check, until, wait, press, typeText, errorsIn, doc, and idle, which
 *   answers true once the document service owes the windows nothing, or false after the time given
 * @param {{ dir: string }} args where the workbooks are written
 */
export async function verifySheetLeave(h, { dir }) {
  const { open, check, until, wait, press, typeText, errorsIn, doc, idle } = h;
  const realAsk = dialog.showMessageBox;
  const realPick = dialog.showSaveDialog;
  let letGo = null;
  const release = async () => { const go = letGo; letGo = null; await go?.(); };
  let win = null;
  let other = null;
  const write = (name, rows) => {
    const file = path.join(dir, `sheet-leave-${name}.xlsx`);
    fs.writeFileSync(file, buildXlsx({ sheets: [{ name: 'Sheet1', rows }, { name: 'Sheet2', rows: [['Second']] }] }));
    return file;
  };
  // What a file on the disk holds, read by itself and let go again.
  const onDisk = async (file, read) => {
    const s = await doc.open({ path: file });
    try { return read(doc.model({ id: s.id })); } finally { doc.close({ id: s.id }); }
  };
  const cellIn = (model, ref) => model.cells?.find((c) => c.ref === ref) ?? null;

  // A workbook in a window of its own, and what is done to it.
  const workbook = async (file) => {
    const known = new Set(doc.sessions().map((s) => s.id));
    const w = await open('sheets', file);
    const wc = w.webContents;
    const js = (code) => wc.executeJavaScript(code);
    // A new workbook has no file yet: it is the one that was not there before.
    const own = () => doc.sessions().filter((s) => s.kind === 'sheet' && (file ? s.path === file : !s.path && !known.has(s.id))).pop();
    if (!file) await until(() => Boolean(own()), 'the new workbook', 10000);
    const session = own();
    const textOf = (ref) => cellIn(doc.model({ id: session.id }), ref)?.text ?? '';
    const editor = () => js(`(() => { const e = document.querySelector('.sh-editor'); return e ? e.value ?? e.textContent : null; })()`);
    // A press of the mouse in the middle of an element, or `from` pixels from its left edge.
    const clickOn = async (code, { from = null } = {}) => {
      const at = await js(`(() => { const r = (${code})?.getBoundingClientRect(); return r ? { x: Math.round(${from == null ? 'r.left + r.width / 2' : `r.left + ${from}`}), y: Math.round(r.top + r.height / 2) } : null; })()`);
      if (!at) return false;
      for (const type of ['mouseDown', 'mouseUp']) wc.sendInputEvent({ type, ...at, button: 'left', clickCount: 1 });
      await wait(250);
      return true;
    };
    const cell = (ref) => `document.querySelector('.sh-cell[data-ref="${ref}"]')`;
    const pick = async (ref) => {
      // At its start: a long text runs on over the empty cells beside it, and a press there picks the cell it is over.
      if (await clickOn(cell(ref), { from: 12 })) return;
      // An empty cell is not drawn as an element.
      await js(`document.querySelector('.sh').focus(), 1`);
      await doc.apply({ id: session.id, ops: [{ op: 'goToRef', ref }] });
      await js(`document.querySelector('.sh-grid')?.dispatchEvent(new Event('scroll')), 1`);
      await wait(300);
    };
    // To another window and back, as the page sees it: it has no keyboard, then has it again.
    const away = async () => {
      other.webContents.focus();
      await until(() => js(`!document.hasFocus()`), 'the workbook to lose the keyboard', 5000);
      await wait(400);
      return (await editor()) !== null;
    };
    const back = async () => {
      raise(w);
      await until(() => js(`document.hasFocus()`), 'the workbook to have the keyboard again', 5000);
      await wait(200);
    };
    const begin = async (ref, typed, { f2 = false } = {}) => {
      await pick(ref);
      if (f2) await press(wc, 'F2');
      if (typed) await typeText(wc, typed);
      if (f2 || typed) await until(async () => (await editor()) !== null, `the editor on ${ref}`, 5000).catch(() => {});
    };
    raise(w);
    await wait(300);
    return { w, wc, js, textOf, editor, clickOn, cell, away, back, begin };
  };

  try {
    other = await open('sheets', null);
    const main = await workbook(write('entries', [['Name', 'Old words', 1], ['', '', 2], ['', '', 3], ['Here', '', ''], ['There', '', '']]));
    win = main.w;
    const { wc, js, textOf, editor, clickOn, cell, away, back, begin } = main;

    // Left half typed, and finished on coming back.
    const entry = async (ref, first, rest, o) => {
      await begin(ref, first, o);
      const openWhileAway = await away();
      const heldWhileAway = textOf(ref);
      await back();
      await typeText(wc, rest);
      await press(wc, 'Return');
      await wait(300);
      const got = { ref, holds: textOf(ref), openWhileAway, heldWhileAway };
      await press(wc, 'z', { modifiers: ['control'] });
      await wait(300);
      got.undone = textOf(ref);
      await press(wc, 'y', { modifiers: ['control'] });
      await wait(300);
      return got;
    };
    const words = await entry('A2', 'Half of ', 'the words');
    check('sheets: an entry half typed goes on from where it was after a visit to another window', words.holds === 'Half of the words', JSON.stringify(words));
    const sum = await entry('C4', '=sum(c1', ':c3)');
    check('sheets: a formula half typed goes on from where it was after a visit to another window', sum.holds === '6', JSON.stringify(sum));
    const amended = await entry('B1', ' and', ' new', { f2: true });
    check('sheets: a cell being amended with F2 goes on from where it was after a visit to another window', amended.holds === 'Old words and new', JSON.stringify(amended));
    const date = readsDayFirst() ? ['30/1', '1/2026', '30/11/2026'] : ['11/3', '0/2026', '11/30/2026'];
    const day = await entry('A3', date[0], date[1]);
    check('sheets: a date half typed is the date once finished, shown as a date is', day.holds === date[2], JSON.stringify(day));

    // Begun in the formula bar: the cell's editor takes it over from the first letter.
    await begin('B2', '');
    await clickOn(`document.querySelector('.sh-barbox input')`);
    await typeText(wc, 'From the ');
    const barAway = { open: await away(), held: textOf('B2') };
    await back();
    await typeText(wc, 'bar');
    await press(wc, 'Return');
    await wait(300);
    check('sheets: an entry begun in the formula bar goes on from where it was after a visit to another window', textOf('B2') === 'From the bar', JSON.stringify({ ...barAway, holds: textOf('B2') }));

    // What a press elsewhere in its own window makes of an entry, with no visit to another and then after one.
    const pressed = async (ref, says, act, { stays = false, then = null } = {}) => {
      const seen = [];
      for (const visit of [false, true]) {
        const text = visit ? 'after a visit' : 'with no visit';
        await begin(ref, text);
        const begun = (await editor()) === text;
        if (visit) { await away(); await back(); }
        const did = Boolean(await act());
        await wait(300);
        const editorHas = await editor();
        if (stays) { await typeText(wc, ' more'); await press(wc, 'Return'); }
        const more = then ? await then() : {};
        // The save goes to the service and back: wait for it, and say how long it took.
        const from = Date.now();
        const wanted = stays ? `${text} more` : text;
        await until(() => textOf(ref) === wanted, `${ref} saved`, 5000).catch(() => {});
        const savedAfter = Date.now() - from;
        const holds = textOf(ref);
        seen.push({ visit, begun, did, editorHas, holds, savedAfter, ...more, ok: begun && did && (more.ok ?? true) && editorHas === (stays ? text : null) && holds === wanted });
      }
      check(`sheets: ${says}, with no visit to another window and after one`, seen.every((x) => x.ok), JSON.stringify(seen));
    };
    const sheetTab = (name) => `[...document.querySelectorAll('.sh-tab:not(.sh-tab-add)')].find((n) => n.innerText.trim() === '${name}')`;
    const onSheet = (name) => until(() => js(`document.querySelector('.sh-tab.active')?.innerText.trim() === '${name}'`), name, 5000).then(() => true, () => false);
    await pressed('B3', 'an entry is saved by a click on another cell', () => clickOn(cell('A4')));
    await pressed('B4', 'an entry is saved by a click in a box of the ribbon', () => clickOn(`[...document.querySelectorAll('.rw-ribbon input, .rw-ribbon select')].find((n) => !n.disabled && n.getClientRects().length)`), {
      // The box is a list and opens under the press; left open it would take the letters of the next entry.
      then: async () => { await press(wc, 'Escape'); return {}; },
    });
    // The ribbon's buttons and tabs leave the keyboard where it is, so that Bold goes to the words chosen in the entry.
    await pressed('C5', 'an entry stays open through a click on a tab of the ribbon', () => clickOn(`[...document.querySelectorAll('.rw-ribbon .rw-tab')].find((n) => n.getAttribute('aria-selected') === 'false' || !/active|on/.test(n.className))`), { stays: true });
    await pressed('B5', 'an entry is saved by a dialog opening', async () => {
      await press(wc, 'p', { modifiers: ['control'] });
      return until(() => js(`Boolean(document.querySelector('.rw-dialog'))`), 'the Print dialog', 8000).then(() => true, () => false);
    }, { then: async () => {
      await press(wc, 'Escape');
      await until(() => js(`!document.querySelector('.rw-dialog')`), 'the dialog to close', 5000).catch(() => {});
      return {};
    } });
    await pressed('A5', 'an entry is saved in its own sheet by a click on a sheet tab', () => clickOn(sheetTab('Sheet2')), { then: async () => {
      const there = await onSheet('Sheet2');
      const second = textOf('A1');
      await clickOn(sheetTab('Sheet1'));
      return { ok: there && second === 'Second' && await onSheet('Sheet1'), second };
    } });

    const errors = await errorsIn(win);
    check('sheets: no error was reported while entries were left and finished', errors.length === 0, JSON.stringify(errors));

    // Closed as from the taskbar, another window in front, an entry open in a workbook with nothing else unsaved.
    const asked = [];
    let answer = 2;
    dialog.showMessageBox = async (...args) => {
      const said = args.find((a) => a && typeof a === 'object' && 'buttons' in a) || {};
      asked.push(said.message || '');
      return { response: answer, checkboxChecked: false };
    };
    const SAVE = 0;
    const DISCARD = 1;
    const CANCEL = 2;
    // What the window says. Asked of one that closes at that moment, the page never answers, so its closing is an answer too.
    const says = (w) => (w.isDestroyed() ? [] : Promise.race([errorsIn(w), new Promise((done) => { w.once('closed', () => done([])); })]));
    const closeWith = async (book, reply) => {
      asked.length = 0;
      answer = reply;
      book.w.close();
      // Closed, or answered in a way that keeps it: Cancel, or a refusal said in the window.
      await until(async () => book.w.isDestroyed() || (asked.length > 0 && (reply === CANCEL || (reply === SAVE && (await says(book.w)).length > 0))), 'the window to close or stay', 6000).catch(() => {});
      await wait(600);
      return { gone: book.w.isDestroyed(), asked: asked.length };
    };
    const plain = [['Kept', 'Old words'], ['', 5]];

    const saveFile = write('save', plain);
    let book = await workbook(saveFile);
    await book.begin('B1', ' and more', { f2: true });
    await book.away();
    const saved = await closeWith(book, SAVE);
    saved.file = await onDisk(saveFile, (m) => cellIn(m, 'B1')?.text);
    check('sheets: closed from the taskbar with an entry open, it asks, and Save saves the entry with the file', saved.gone && saved.asked === 1 && saved.file === 'Old words and more', JSON.stringify(saved));

    const dropFile = write('drop', plain);
    const before = fs.readFileSync(dropFile);
    book = await workbook(dropFile);
    await book.begin('B1', ' and more', { f2: true });
    await book.away();
    const dropped = await closeWith(book, DISCARD);
    dropped.same = before.equals(fs.readFileSync(dropFile));
    check('sheets: Don\'t save there closes and leaves the file as it was', dropped.gone && dropped.asked === 1 && dropped.same, JSON.stringify(dropped));

    const stayFile = write('stay', plain);
    book = await workbook(stayFile);
    await book.begin('B1', ' and', { f2: true });
    await book.away();
    const stayed = await closeWith(book, CANCEL);
    stayed.editor = stayed.gone ? null : await book.editor();
    if (!stayed.gone) {
      await book.back();
      await typeText(book.wc, ' new');
      await press(book.wc, 'Return');
      await wait(300);
      stayed.holds = book.textOf('B1');
      stayed.after = await closeWith(book, DISCARD);
    }
    check('sheets: Cancel there comes back to the entry still open, and it goes on', !stayed.gone && stayed.asked === 1 && stayed.editor === 'Old words and' && stayed.holds === 'Old words and new', JSON.stringify(stayed));

    const calmFile = write('calm', plain);
    book = await workbook(calmFile);
    await book.begin('B1', '', { f2: true });
    const calmOpen = (await book.editor()) !== null;
    await book.away();
    const calm = await closeWith(book, CANCEL);
    check('sheets: an entry opened and not changed brings no question', calmOpen && calm.gone && calm.asked === 0, JSON.stringify({ calmOpen, ...calm }));
    if (!calm.gone) await closeWith(book, DISCARD);

    // A cell that takes only the words of a list, and an entry that is not one of them.
    const ruleFile = write('rule', plain);
    let s = await doc.open({ path: ruleFile });
    await doc.apply({ id: s.id, ops: [{ op: 'goToRef', ref: 'B1' }, { op: 'validation', spec: validationSpec({ kind: 'list', list: 'Tea, Coffee' }) }] });
    await doc.save({ id: s.id, path: ruleFile });
    doc.close({ id: s.id });
    const ruled = fs.readFileSync(ruleFile);
    book = await workbook(ruleFile);
    await book.begin('B1', 'Milk');
    await book.away();
    const refused = await closeWith(book, SAVE);
    refused.same = ruled.equals(fs.readFileSync(ruleFile));
    refused.said = refused.gone ? null : await errorsIn(book.w);
    refused.holds = refused.gone ? null : book.textOf('B1');
    check('sheets: an entry its cell refuses, met by Save, leaves the window open with the reason said and the file as it was',
      !refused.gone && refused.asked === 1 && refused.same && refused.said?.length === 1 && refused.holds === 'Old words', JSON.stringify(refused));
    if (!refused.gone) await closeWith(book, DISCARD);

    // Words with looks of their own have an editor of their own.
    const richFile = write('rich', plain);
    s = await doc.open({ path: richFile });
    await doc.apply({ id: s.id, ops: [{ op: 'goToRef', ref: 'B1' }, { op: 'beginEdit' }, { op: 'updateDraft', text: 'Old words' }, { op: 'commitEdit', move: 'none', runs: [{ text: 'Old ' }, { text: 'words', bold: true }] }] });
    await doc.save({ id: s.id, path: richFile });
    doc.close({ id: s.id });
    book = await workbook(richFile);
    await book.begin('B1', ' too', { f2: true });
    const richOpen = await book.js(`Boolean(document.querySelector('.sh-rich'))`);
    await book.away();
    const rich = await closeWith(book, SAVE);
    rich.runs = await onDisk(richFile, (m) => (cellIn(m, 'B1')?.runs || []).map((r) => [r.text, Boolean(r.bold)]));
    check('sheets: closed with words that have looks of their own open, it asks, and Save saves the words and their looks',
      richOpen && rich.gone && rich.asked === 1 && JSON.stringify(rich.runs) === JSON.stringify([['Old ', false], ['words too', true]]), JSON.stringify({ richOpen, ...rich }));
    if (!rich.gone) await closeWith(book, DISCARD);

    // Opened and left as they were, they bring no question. A change of looks alone is a change.
    book = await workbook(richFile);
    await book.begin('B1', '', { f2: true });
    const sameOpen = await book.js(`Boolean(document.querySelector('.sh-rich'))`);
    await book.away();
    const same = await closeWith(book, CANCEL);
    check('sheets: words with looks of their own, opened and not changed, bring no question', sameOpen && same.gone && same.asked === 0, JSON.stringify({ sameOpen, ...same }));
    if (!same.gone) await closeWith(book, DISCARD);

    const looksFile = write('looks', plain);
    book = await workbook(looksFile);
    await book.begin('B1', '', { f2: true });
    for (let i = 0; i < 'words'.length; i++) await press(book.wc, 'Left', { modifiers: ['shift'] });
    const bolded = await book.clickOn(`[...document.querySelectorAll('.rw-ribbon .rw-btn')].find((n) => /^Bold\\b/.test(n.title || n.dataset.tip || n.getAttribute('aria-label') || ''))`);
    const looksOpen = await until(() => book.js(`Boolean(document.querySelector('.sh-rich'))`), 'the words made bold', 5000).then(() => true, () => false);
    await book.away();
    await book.back();
    const looks = await closeWith(book, SAVE);
    looks.runs = await onDisk(looksFile, (m) => (cellIn(m, 'B1')?.runs || []).map((r) => [r.text, Boolean(r.bold)]));
    check('sheets: closed after only the looks of some words were changed, it asks, and Save saves the looks',
      bolded && looksOpen && looks.gone && looks.asked === 1 && JSON.stringify(looks.runs) === JSON.stringify([['Old ', false], ['words', true]]), JSON.stringify({ bolded, looksOpen, ...looks }));
    if (!looks.gone) await closeWith(book, DISCARD);

    const saidSaved = (b, name) => until(() => b.js(`[...document.querySelectorAll('.rw-toast')].some((n) => n.textContent.includes(${JSON.stringify(name)}))`), 'the window to say it saved', 8000).then(() => true, () => false);
    const typeInto = async (b, ref, text) => { await b.begin(ref, text); await press(b.wc, 'Return'); await until(() => b.textOf(ref) === text, `${ref} to hold ${text}`, 5000); };

    const slowFile = write('slow', plain);
    book = await workbook(slowFile);
    await typeInto(book, 'A1', 'Before');
    await book.js(`(() => { window.__saveKeys = 0; window.addEventListener('keydown', (e) => { if (e.ctrlKey && e.key.toLowerCase() === 's') window.__saveKeys += 1; }, true); return 1; })()`);
    // The save has taken its words once it waits for a worker, and it is the only thing the window waits for then.
    // Each step is kept, so a failure says which of them did not happen.
    const steps = { quietBefore: await idle(5000) };
    letGo = await slowDisk();
    const untouched = fs.readFileSync(slowFile);
    await press(book.wc, 's', { modifiers: ['control'] });
    steps.keyReachedThePage = await until(() => book.js('window.__saveKeys > 0'), 'Ctrl+S to reach the page', 5000).then(() => true, () => false);
    await wait(500);
    steps.saveBegunAndHeld = !(await idle(1500));
    await typeInto(book, 'A2', 'During');
    steps.stillHeldAfterTyping = !(await idle(300)) && fs.readFileSync(slowFile).equals(untouched);
    await release();
    const slowSaid = await saidSaved(book, path.basename(slowFile));
    await wait(300);
    const slow = { ...steps, ...await closeWith(book, CANCEL) };
    slow.file = await onDisk(slowFile, (m) => [cellIn(m, 'A1')?.text, cellIn(m, 'A2')?.text ?? '']);
    check('sheets: words typed while a slow save ran are still unsaved, and closing asks', Object.values(steps).every(Boolean) && slowSaid && !slow.gone && slow.asked === 1 && slow.file[0] === 'Before' && slow.file[1] !== 'During', JSON.stringify({ slowSaid, ...slow }));
    if (!slow.gone) {
      // Saved again with nothing typed meanwhile, there is nothing to ask.
      await book.back();
      await press(book.wc, 's', { modifiers: ['control'] });
      await until(async () => (await onDisk(slowFile, (m) => cellIn(m, 'A2')?.text)) === 'During', 'the second save', 8000).catch(() => {});
      await wait(600);
      const calmed = await closeWith(book, CANCEL);
      check('sheets: once they are saved too, it closes and asks nothing', calmed.gone && calmed.asked === 0, JSON.stringify(calmed));
      if (!calmed.gone) await closeWith(book, DISCARD);
    } else check('sheets: once they are saved too, it closes and asks nothing', false, 'the window had closed already');

    // A new workbook, an entry open in it, and Save given a PDF for its name. Worksheets offers PDF there and
    // then says it cannot write one, so nothing is made: whatever it says, the work is not in a file yet.
    const pdfFile = path.join(dir, 'sheet-leave-copy.pdf');
    dialog.showSaveDialog = async () => ({ canceled: false, filePath: pdfFile });
    book = await workbook(null);
    await book.begin('A1', 'Only here');
    await book.away();
    const copied = await closeWith(book, SAVE);
    await wait(1200);
    copied.pdf = fs.existsSync(pdfFile);
    copied.gone = book.w.isDestroyed();
    copied.said = copied.gone ? null : await errorsIn(book.w);
    copied.holds = copied.gone ? null : book.textOf('A1');
    copied.again = copied.gone ? null : await closeWith(book, CANCEL);
    check('sheets: Save on closing given a PDF keeps the window, the entry and the unsaved mark',
      !copied.gone && copied.asked === 1 && copied.holds === 'Only here' && !copied.again.gone && copied.again.asked === 1, JSON.stringify(copied));

    // The same window given a workbook's name saves and closes.
    const kept = path.join(dir, 'sheet-leave-kept.xlsx');
    dialog.showSaveDialog = async () => ({ canceled: false, filePath: kept });
    if (copied.gone) check('sheets: given a workbook\'s name there, it saves and closes', false, 'the window had closed already');
    else {
      const last = await closeWith(book, SAVE);
      last.file = fs.existsSync(kept) ? await onDisk(kept, (m) => cellIn(m, 'A1')?.text) : null;
      check('sheets: given a workbook\'s name there, it saves and closes', last.gone && last.asked === 1 && last.file === 'Only here', JSON.stringify(last));
      if (!last.gone) await closeWith(book, DISCARD);
    }

    // A workbook with a password, saved as a format that cannot hold one: told once, its lock gone, and encrypted again as .xlsx.
    const secret = path.join(dir, 'sheet-leave-secret.xlsx');
    fs.writeFileSync(secret, buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Private', 1]] }] }));
    book = await workbook(secret);
    await book.js(`(() => { window.__told = []; new MutationObserver((all) => { for (const m of all) for (const n of m.addedNodes) { const one = n.matches?.('.rw-toast') ? n : n.querySelector?.('.rw-toast'); if (one) window.__told.push(one.textContent.trim()); } }).observe(document.body, { childList: true, subtree: true }); return 1; })()`);
    // A label newer than the lang-en copy Office carries shows as its key's name until that copy is made again.
    const told = async () => (await book.js('window.__told')).filter((s) => /^CSV cannot hold a password\b|^format cannot hold password$/.test(s)).length;
    const shut = (file) => { try { return isEncryptedPackage(fs.readFileSync(file)); } catch { return null; } };
    // What File, Info says of it.
    const lock = async () => {
      await book.js(`document.querySelector('.rw-appmark').click(), 1`);
      await until(() => book.js(`[...document.querySelectorAll('.rw-menu button')].some((n) => n.textContent.trim() === 'Info')`), 'the Info item', 5000).catch(() => {});
      await book.js(`[...document.querySelectorAll('.rw-menu button')].find((n) => n.textContent.trim() === 'Info')?.click(), 1`);
      await until(() => book.js(`Boolean(document.querySelector('.pw-info-encryption'))`), 'Info', 5000).catch(() => {});
      const said = await book.js(`({ aes: document.querySelector('.pw-info-encryption')?.textContent === 'AES-256', notes: document.querySelectorAll('[data-card="protect"] .pw-card-notes li').length })`);
      await book.js(`document.querySelector('.pw-info-close')?.click(), 1`);
      await wait(300);
      return said;
    };
    const saveAs = async (file) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: file });
      await press(book.wc, 's', { modifiers: ['control', 'shift'] });
      await until(() => fs.existsSync(file), path.basename(file), 8000).catch(() => {});
      await saidSaved(book, path.basename(file));
      await wait(500);
    };
    await doc.setPassword({ id: doc.sessions().find((x) => x.path === secret).id, password: 'Tr0ub4dor&3' });
    await press(book.wc, 's', { modifiers: ['control'] });
    await until(() => shut(secret) === true, 'the workbook to be encrypted', 8000).catch(() => {});
    await wait(500);
    const pass = { first: { shut: shut(secret), lock: await lock(), told: await told() } };
    const plainFile = path.join(dir, 'sheet-leave-secret.csv');
    asked.length = 0;
    await saveAs(plainFile);
    pass.csv = { shut: shut(plainFile), told: await told(), asked: asked.length, lock: await lock() };
    await typeInto(book, 'A2', 'More');
    await press(book.wc, 's', { modifiers: ['control'] });
    await until(() => fs.readFileSync(plainFile, 'utf8').includes('More'), 'the .csv saved again', 8000).catch(() => {});
    await wait(500);
    pass.again = { more: fs.readFileSync(plainFile, 'utf8').includes('More'), told: await told() };
    const shutAgain = path.join(dir, 'sheet-leave-secret-2.xlsx');
    await saveAs(shutAgain);
    pass.back = { shut: shut(shutAgain), told: await told(), lock: await lock() };
    check('sheets: a workbook with a password saved as .csv says once that the file has none, and its lock goes',
      pass.first.shut && pass.first.lock.aes && pass.first.lock.notes === 1 && pass.first.told === 0 && pass.csv.shut === false && pass.csv.told === 1 && pass.csv.asked === 0 && !pass.csv.lock.aes && pass.csv.lock.notes === 0 && pass.again.more && pass.again.told === 1, JSON.stringify(pass));
    check('sheets: saved as .xlsx again it is encrypted, and its lock is back', pass.back.shut === true && pass.back.told === 1 && pass.back.lock.aes, JSON.stringify(pass.back));
    await closeWith(book, DISCARD);
  } catch (err) {
    const said = win && !win.isDestroyed() ? await errorsIn(win).catch(() => []) : [];
    check('sheets: the checks of an entry left half typed ran', false, err.message + (said.length ? '. The window said: ' + said.join(' | ') : ''));
  } finally {
    dialog.showMessageBox = realAsk;
    dialog.showSaveDialog = realPick;
    await release();
  }
}
