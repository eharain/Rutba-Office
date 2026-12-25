// The browser's own paste, given a check run's clipboard and not the person's (B203).
//
// A check run has a clipboard of its own (machine-fakes.js), and the suite
// reads that one. The browser does not know of it: a Ctrl+V the page leaves
// alone becomes the browser's paste, which offers the page what is on the
// computer's clipboard. So a check could be answered by whatever the person
// had copied last: with words there, a picture pasted by its keys came as
// words (verify-copy.js).
//
// The key still goes to the browser and the browser still makes its paste of
// it, so a check proves that as it did. What changes is what the paste
// carries: the event is stopped at the window, before anything on the page has
// it, and the page is given one that holds the run's own clipboard, followed
// by what the browser does next when nothing takes it (beforeinput, then the
// words put in). The browser lists the kinds of thing on the computer's
// clipboard to make its event; nothing here or on the page asks it for what
// they hold.
//
// Where the computer's clipboard is the one in use (the machine lane) nothing
// is put in the browser's way.

/** Whether these keys are a paste: Ctrl+V, with Shift or without. */
export const isPaste = (keyCode, modifiers = []) =>
  String(keyCode).toUpperCase() === 'V' && modifiers.some((m) => /^(control|ctrl)$/i.test(m));

/** What the clipboard `adapter` holds, as [{ type, data }], data in base64: each kind once, from the first item that has it. */
export async function partsOf(adapter) {
  const parts = new Map();
  for (const item of await adapter.read()) {
    for (const type of item.types) {
      if (!parts.has(type)) parts.set(type, Buffer.from(await (await item.getType(type)).arrayBuffer()).toString('base64'));
    }
  }
  return [...parts].map(([type, data]) => ({ type, data }));
}

/** The script put on the page: the next pastes there carry `parts`, and only the words when `plain`. */
export const pasteScript = (parts, { plain = false } = {}) => `(() => {
  const parts = ${JSON.stringify(parts).replace(/</g, '\\u003c')}.filter((p) => !${Boolean(plain)} || p.type === 'text/plain');
  const bytes = (p) => Uint8Array.from(atob(p.data), (c) => c.charCodeAt(0));
  const words = (type) => { const p = parts.find((x) => x.type === type); return p ? new TextDecoder().decode(bytes(p)) : ''; };
  const carried = () => {
    const data = new DataTransfer();
    for (const p of parts) {
      if (p.type.startsWith('image/')) data.items.add(new File([bytes(p)], 'image.' + p.type.slice(6), { type: p.type }));
      else data.setData(p.type, words(p.type));
    }
    return data;
  };
  const given = { bubbles: true, cancelable: true, composed: true };
  const paste = (e) => {
    if (!e.isTrusted) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    if (!e.target.dispatchEvent(new ClipboardEvent('paste', { ...given, clipboardData: carried() }))) return;
    const box = document.activeElement;
    if (!box) return;
    if (/^(INPUT|TEXTAREA)$/.test(box.tagName)) { document.execCommand('insertText', false, words('text/plain')); return; }
    if (!box.isContentEditable) return;
    if (!e.target.dispatchEvent(new InputEvent('beforeinput', { ...given, inputType: 'insertFromPaste', dataTransfer: carried() }))) return;
    if (words('text/html')) document.execCommand('insertHTML', false, words('text/html'));
    else document.execCommand('insertText', false, words('text/plain'));
  };
  window.__standInPaste?.();
  window.addEventListener('paste', paste, true);
  window.__standInPaste = () => window.removeEventListener('paste', paste, true);
  return true;
})()`;

/**
 * Before a paste is sent to the page `wc`: whatever the browser makes of it
 * carries what `adapter` holds now. It stays until the next one, so a paste
 * that comes late is not the computer's either. Answers false, with nothing
 * put in the way, when `adapter` is the computer's own clipboard.
 */
export async function standInPaste(wc, adapter, { plain = false } = {}) {
  if (adapter.kind === 'system') return false;
  await wc.executeJavaScript(pasteScript(await partsOf(adapter), { plain }));
  return true;
}
