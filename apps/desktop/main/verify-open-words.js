// What the checks of words still being typed share: a window of Worksheets, Presentations or Documents with a
// file in it, the caret put where a person puts it, and what the file on the disk holds. Used by
// verify-sheet-save-entry, verify-deck-save-words, verify-closing-typed, verify-sheet-recovery-entry, verify-sheet-save-undo and the
// two of Save As given a PDF.
import { dialog } from 'electron';
import { raise } from './verify-steady.js';

/** The question on closing, answered here and never shown. `asked` counts it; `restore` puts the real one back. */
export function answerClosing(response) {
  const real = dialog.showMessageBox;
  const q = { asked: 0, response, restore: () => { dialog.showMessageBox = real; } };
  dialog.showMessageBox = async () => { q.asked += 1; return { response: q.response, checkboxChecked: false }; };
  return q;
}

/** Everything the window says in passing is kept, also what has gone again, and what is said again while it still shows (it counts up, ×2). */
const KEEP_SAID = `(() => {
  window.__said = [];
  new MutationObserver((all) => {
    const said = new Set();
    for (const m of all) for (const n of m.type === 'childList' ? m.addedNodes : [m.target]) {
      const one = (n.nodeType === 1 ? n : n.parentElement)?.closest('.rw-toast') || n.querySelector?.('.rw-toast');
      if (one) said.add(one);
    }
    for (const one of said) window.__said.push(one.textContent.trim());
  }).observe(document.body, { childList: true, characterData: true, subtree: true });
  return 1;
})()`;

/** What a file on the disk holds, read by itself and let go again. */
export async function onDisk(doc, file, read, more = {}) {
  const s = await doc.open({ path: file });
  try { return read(doc.model({ id: s.id, ...more })); } finally { doc.close({ id: s.id }); }
}

const inWindow = async ({ open, until, wait, press, doc }, app, kind, file) => {
  const known = new Set(doc.sessions().map((s) => s.id));
  const w = await open(app, file);
  const wc = w.webContents;
  const js = (code) => wc.executeJavaScript(code);
  const own = () => doc.sessions().filter((s) => s.kind === kind && (file ? s.path === file : !s.path && !known.has(s.id))).pop();
  await until(() => Boolean(own()), 'the document', 10000);
  const id = own().id;
  await js(KEEP_SAID);
  raise(w);
  await wait(300);
  const said = () => js('window.__said');
  return {
    w, wc, js, id, said,
    unsaved: () => js(`Boolean(document.querySelector('.rw-doctitle .dirty'))`),
    saveKey: () => press(wc, 's', { modifiers: ['control'] }),
    saveAsKey: () => press(wc, 's', { modifiers: ['control', 'shift'] }),
    saysSaved: (name) => until(async () => (await said()).some((s) => s.includes(name)), `the window to say it wrote ${name}`, 15000).then(() => true, () => false),
  };
};

export const cellOf = (model, ref) => model.cells?.find((c) => c.ref === ref) ?? null;

/** A workbook. `begin` picks a cell and types in it, and leaves the entry open. */
export async function bookWindow(h, file) {
  const { until, wait, press, typeText, doc } = h;
  const b = await inWindow(h, 'sheets', 'sheet', file);
  const editor = () => b.js(`(() => { const e = document.querySelector('.sh-editor'); return e ? e.value ?? e.textContent : null; })()`);
  const begin = async (ref, typed, { f2 = false } = {}) => {
    await b.js(`document.querySelector('.sh').focus(), 1`);
    await doc.apply({ id: b.id, ops: [{ op: 'goToRef', ref }] });
    // The window takes the picked cell from the service when it next asks for its cells.
    await b.js(`document.querySelector('.sh-grid')?.dispatchEvent(new Event('scroll')), 1`);
    await wait(300);
    if (f2) await press(b.wc, 'F2');
    if (typed) await typeText(b.wc, typed);
    if (f2 || typed) await until(async () => (await editor()) !== null, `the editor on ${ref}`, 5000);
  };
  return { ...b, editor, begin, textOf: (ref) => cellOf(doc.model({ id: b.id }), ref)?.text ?? '' };
}

/** A document with the caret after the words of its first paragraph. */
export async function pageWindow(h, file) {
  const { until, wait, doc } = h;
  const b = await inWindow(h, 'word', 'doc', file);
  await until(() => b.js(`Boolean(document.querySelector('.wd-page [data-block="0"]'))`), 'the page', 8000);
  await b.js(`(() => {
    const page = document.querySelector('.wd-page');
    page.focus();
    const r = document.createRange(); r.selectNodeContents(page.querySelector('[data-block="0"]')); r.collapse(false);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    page.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
    return 1;
  })()`);
  await until(() => b.js(`(() => { const p = document.querySelector('.wd-page'); return Boolean(p && p.isContentEditable && document.activeElement === p); })()`), 'the page to take typing', 6000);
  await wait(300);
  return { ...b, words: () => JSON.stringify(doc.model({ id: b.id }).blocks ?? doc.model({ id: b.id })) };
}

/** A presentation. `openBox` opens a text box or a table's cell and puts the caret after its words. */
export async function deckWindow(h, file) {
  const { until, wait, doc } = h;
  const b = await inWindow(h, 'slides', 'deck', file);
  await until(() => b.js(`Boolean(document.querySelector('.sl-hit[data-shape]'))`), 'the slide', 8000);
  const openBox = async (selector) => {
    await until(() => b.js(`Boolean(document.querySelector(${JSON.stringify(selector)}))`), selector, 5000);
    const fire = (type) => b.js(`(() => { const e = document.querySelector(${JSON.stringify(selector)}); const r = e.getBoundingClientRect(); e.dispatchEvent(new MouseEvent(${JSON.stringify(type)}, { bubbles: true, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2 })); return 1; })()`);
    await fire('mousedown');
    await fire('mouseup');
    await wait(200);
    await fire('dblclick');
    await until(() => b.js(`Boolean(document.querySelector('.sl-editor'))`), 'the box to open', 5000);
    await wait(150);
    await b.js(`(() => { const el = document.querySelector('.sl-editor [contenteditable="true"]') || document.querySelector('.sl-editor'); el.focus(); getSelection().selectAllChildren(el); getSelection().collapseToEnd(); return 1; })()`);
    await wait(100);
  };
  const type = async (text) => { await b.js(`document.execCommand('insertText', false, ${JSON.stringify(text)})`); await wait(150); };
  return { ...b, openBox, type, boxOpen: () => b.js(`document.querySelector('.sl-editor')?.textContent ?? null`), slide: () => JSON.stringify(doc.model({ id: b.id, slide: 0 }).slide) };
}
