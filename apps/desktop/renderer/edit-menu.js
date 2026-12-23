// Cut, Copy and Paste in menus, and the menu every text box has.
//
// Copy and Cut are the window's own, so from a menu they go the way they do
// from a key: through the clipboard service (copy-out.js), a cut taking the
// words out only once the clipboard has them. Paste reads the same service.

import React, { useEffect, useRef } from 'react';
import { useMenu, prettyKey } from '@rutba/office-ui';
import { t } from '@rutba/office-ui/messages';

/**
 * The three items. Each of `cut`, `copy` and `paste` is what the item does, or
 * null where it cannot act, which greys it.
 */
export function editItems({ cut = null, copy = null, paste = null }) {
  const item = (label, icon, key, run) => ({ label, icon, key: prettyKey(key), disabled: !run, run: run || (() => {}) });
  return [
    item(t('common.cut'), 'cut', 'Mod+X', cut),
    item(t('common.copy'), 'copy', 'Mod+C', copy),
    item(t('common.paste'), 'paste', 'Mod+V', paste),
  ];
}

/** Whether there are words to paste or, where `pictures` can be taken, a picture. */
export async function pasteable(shell, { pictures = false } = {}) {
  try {
    if (await shell.clipboard.readText()) return true;
    return pictures && Boolean(await shell.clipboard.readImage?.());
  } catch {
    return false;
  }
}

/* ── what is under the right-click ────────────────────────────────────── */

const TYPED = new Set(['text', 'search', 'email', 'url', 'tel', 'number', 'password']);

/** The text box under the event, or null. One that cannot be seen takes keys for something drawn over it, and is not one. */
export function textBoxAt(event) {
  const node = event.composedPath?.()[0] || event.target;
  if (!node || node.nodeType !== 1) return null;
  if (node.tagName !== 'TEXTAREA' && !(node.tagName === 'INPUT' && TYPED.has(node.type))) return null;
  const box = node.getBoundingClientRect();
  if (box.width < 4 || box.height < 4 || node.ownerDocument.defaultView.getComputedStyle(node).opacity === '0') return null;
  return node;
}

/** The text being written under the event (a contenteditable and all in it), or null. */
function writingAt(event) {
  let node = event.composedPath?.()[0] || event.target;
  if (node && node.nodeType !== 1) node = node.parentElement;
  if (!node?.isContentEditable) return null;
  while (node.parentElement?.isContentEditable) node = node.parentElement;
  return node;
}

/**
 * The box as it is now: whether anything is selected, whether it takes
 * writing, and `restore()` to give it the keys and its selection back.
 */
function holding(box) {
  const doc = box.ownerDocument;
  if (box.tagName === 'TEXTAREA' || box.tagName === 'INPUT') {
    const [a, b] = [box.selectionStart, box.selectionEnd];
    return {
      box,
      secret: box.type === 'password',
      // A number or email box does not say where its selection is; the page does.
      selected: a != null ? b > a : Boolean(doc.getSelection()?.toString()),
      editable: !box.readOnly && !box.disabled,
      restore: () => {
        if (!box.isConnected) return false;
        box.focus({ preventScroll: true });
        if (a != null) box.setSelectionRange(a, b);
        return true;
      },
    };
  }
  const sel = doc.getSelection();
  const range = sel?.rangeCount && box.contains(sel.anchorNode) && box.contains(sel.focusNode) ? sel.getRangeAt(0).cloneRange() : null;
  return {
    box,
    rich: true,
    secret: false,
    selected: Boolean(range && !range.collapsed),
    editable: true,
    restore: () => {
      if (!box.isConnected) return false;
      box.focus({ preventScroll: true });
      if (range) {
        const s = doc.getSelection();
        s.removeAllRanges();
        s.addRange(range);
      }
      return true;
    },
  };
}

/**
 * Words put in at the selection, as typing them would. An editor that draws its
 * own text takes them as a paste; a plain box takes them from the browser.
 */
export function insertWords(box, text) {
  if (box.isContentEditable) {
    const data = new DataTransfer();
    data.setData('text/plain', text);
    const event = new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true });
    if (!box.dispatchEvent(event)) return;
  }
  box.ownerDocument.execCommand('insertText', false, text);
}

/** Text being written takes the browser's own paste, as from the key; anywhere it cannot, the words. */
async function pasteInto(shell, held) {
  if (!held.restore()) return;
  if (held.rich && (await shell.win.frameAction({ action: 'paste' }).catch(() => null))?.done) return;
  const text = await shell.clipboard.readText();
  if (text && held.restore()) insertWords(held.box, text);
}

/** The items for a text box. A password box offers Paste only. */
export function textBoxItems(shell, held, canPaste) {
  const run = (command) => () => {
    if (held.restore()) held.box.ownerDocument.execCommand(command);
  };
  const paste = canPaste && held.editable ? () => pasteInto(shell, held) : null;
  const items = editItems({
    cut: held.selected && held.editable ? run('cut') : null,
    copy: held.selected ? run('copy') : null,
    paste,
  });
  return held.secret ? items.slice(2) : items;
}

/**
 * The one menu for every text box in a window. A text box's right-click opens
 * it before the screen around the box sees the click; text being written opens
 * it where the editor has no menu of its own.
 */
export function TextMenu({ shell }) {
  const menu = useMenu();
  const open = useRef(menu.open);
  open.current = menu.open;

  useEffect(() => {
    const show = async (event, box) => {
      event.preventDefault();
      const held = holding(box);
      const { clientX, clientY } = event;
      // A message being written takes a picture too.
      const canPaste = held.editable && (await pasteable(shell)
        || (box.classList.contains('ml-rich') && Boolean(await shell.clipboard.readImage().catch(() => null))));
      if (!box.isConnected) return;
      open.current(
        { type: 'contextmenu', clientX, clientY, target: box, currentTarget: null, preventDefault() {}, stopPropagation() {} },
        textBoxItems(shell, held, canPaste),
        // The box keeps the keys while its menu is clicked: a box that is put
        // away when it loses them would be gone before the item acted.
        { keepFocus: true },
      );
    };
    const first = (event) => {
      const box = textBoxAt(event);
      if (!box) return;
      event.stopPropagation();
      show(event, box);
    };
    const last = (event) => {
      if (event.defaultPrevented) return;
      const box = writingAt(event);
      if (box) show(event, box);
    };
    window.addEventListener('contextmenu', first, true);
    window.addEventListener('contextmenu', last);
    return () => {
      window.removeEventListener('contextmenu', first, true);
      window.removeEventListener('contextmenu', last);
    };
  }, [shell]);

  return menu.node;
}
