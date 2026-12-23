// Copying out of a window. Every copy goes to the shell's clipboard service,
// which reads it back and answers, so "copied" is said only when it is so.
//
// Keys and menus that reach the page as the browser's own copy and cut events
// are taken here: words in a text box, in text being written or on the page.
// An editor that handles its own event (preventDefault) is left to it.

import { t } from '@rutba/office-ui/messages';

/** What is said when the clipboard did not take a copy. */
export const failedWords = () => t('common.copy-did-not');

/** Wait for a copy, then say it was made, or that it was not. */
export async function copyAndSay(toast, write, said, options = { tone: 'good', ms: 2500 }) {
  try {
    await write();
  } catch {
    toast(failedWords(), { tone: 'bad', ms: 6000 });
    return false;
  }
  if (said) toast(said, options);
  return true;
}

/* ── the selection as HTML ────────────────────────────────────────────── */

const LOOKS = ['font-family', 'font-size', 'font-weight', 'font-style', 'text-decoration-line', 'color', 'background-color', 'text-align', 'vertical-align', 'white-space', 'margin-left', 'text-indent'];
const PLAIN = new Set(['', 'normal', 'none', 'start', 'baseline', '0px', 'rgba(0, 0, 0, 0)', 'transparent']);
const KEPT = new Set(['href', 'src', 'alt', 'colspan', 'rowspan', 'width', 'height', 'dir', 'lang', 'start', 'type']);
const PARTS_OF_A_WHOLE = { TBODY: 'table', THEAD: 'table', TFOOT: 'table', TR: 'table', LI: 'ul, ol' };

/**
 * What the range holds, as HTML another program can read: the elements
 * around the words, each with how it looks written on it, and nothing that is
 * not shown or cannot be selected.
 */
export function htmlOfRange(range) {
  const doc = range.startContainer.ownerDocument;
  const view = doc.defaultView;
  let root = range.commonAncestorContainer;
  if (root.nodeType !== 1) root = root.parentElement;
  if (!root) return '';
  const whole = PARTS_OF_A_WHOLE[root.tagName];
  if (whole) root = root.parentElement?.closest(whole) || root;

  const copy = root.cloneNode(true);
  const originals = [root, ...root.querySelectorAll('*')];
  const copies = [copy, ...copy.querySelectorAll('*')];

  // The two ends of the range, found in the copy before anything is taken out.
  const pathTo = (node) => {
    const path = [];
    for (let n = node; n !== root; n = n.parentNode) path.unshift([...n.parentNode.childNodes].indexOf(n));
    return path;
  };
  const inCopy = (path) => path.reduce((n, i) => n.childNodes[i], copy);
  const inside = (node) => node === root || root.contains(node);
  const from = inside(range.startContainer) ? inCopy(pathTo(range.startContainer)) : null;
  const to = inside(range.endContainer) ? inCopy(pathTo(range.endContainer)) : null;

  const base = view.getComputedStyle(doc.body).color;
  const unseen = [];
  originals.forEach((el, i) => {
    const out = copies[i];
    const now = view.getComputedStyle(el);
    if (i && (now.display === 'none' || now.userSelect === 'none')) {
      unseen.push(out);
      return;
    }
    const looks = LOOKS.map((name) => [name, now.getPropertyValue(name)])
      .filter(([name, value]) => !PLAIN.has(value) && !(name === 'color' && value === base));
    for (const { name } of [...out.attributes]) if (!KEPT.has(name)) out.removeAttribute(name);
    if (looks.length) out.setAttribute('style', looks.map(([name, value]) => `${name}:${value}`).join(';'));
  });

  if (to) {
    const after = doc.createRange();
    after.setStart(to, range.endOffset);
    after.setEnd(copy, copy.childNodes.length);
    after.deleteContents();
  }
  if (from) {
    const before = doc.createRange();
    before.setStart(copy, 0);
    before.setEnd(from, range.startOffset);
    before.deleteContents();
  }
  for (const el of unseen) el.remove();
  return copy.outerHTML;
}

/* ── the browser's own copy and cut ───────────────────────────────────── */

/**
 * What is selected, and whether it is still selected: the words, the HTML
 * where the words have any looks, and `same()` for a cut to ask before it
 * takes them out. Null where the browser is left to itself: nothing selected,
 * a password, a box that does not say what is selected in it.
 */
export function selectionNow(doc) {
  const box = doc.activeElement;
  if (box && (box.tagName === 'TEXTAREA' || box.tagName === 'INPUT')) {
    if (box.type === 'password') return null;
    const [a, b] = [box.selectionStart, box.selectionEnd];
    if (a != null && b > a) {
      return {
        text: box.value.slice(a, b),
        html: '',
        editable: !box.readOnly && !box.disabled,
        same: () => doc.activeElement === box && box.selectionStart === a && box.selectionEnd === b,
      };
    }
    return null;
  }
  const sel = doc.getSelection();
  if (!sel || sel.isCollapsed || !sel.rangeCount) return null;
  const range = sel.getRangeAt(0).cloneRange();
  const text = sel.toString();
  if (!text) return null;
  const at = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
  return {
    text,
    html: htmlOfRange(range),
    editable: Boolean(at?.isContentEditable),
    same: () => {
      const s = doc.getSelection();
      if (!s?.rangeCount) return false;
      const r = s.getRangeAt(0);
      return r.startContainer === range.startContainer && r.startOffset === range.startOffset
        && r.endContainer === range.endContainer && r.endOffset === range.endOffset;
    },
  };
}

/** Copy and cut in this window go through the service from here on. Answers the way to stop. */
export function takeCopies(win, { write, failed }) {
  const take = (event) => {
    if (event.defaultPrevented) return;
    const doc = win.document;
    const held = selectionNow(doc);
    if (!held) return;
    event.preventDefault();
    const cut = event.type === 'cut';
    write(held.html ? { text: held.text, html: held.html } : { text: held.text })
      .then(() => {
        // A cut takes the words out only once the clipboard has them.
        if (cut && held.editable && held.same()) doc.execCommand('delete');
      })
      .catch(() => failed());
  };
  win.addEventListener('copy', take);
  win.addEventListener('cut', take);
  return () => {
    win.removeEventListener('copy', take);
    win.removeEventListener('cut', take);
  };
}
