// The shared Dialog keeps focus as a modal dialog should: Documents' Insert
// Caption, opened from the ribbon, takes focus into itself; Tab and
// Shift+Tab go round inside it and never reach the page behind; Escape
// closes it and focus goes back to the button that opened it. Run alone with
// RUTBA_VERIFY_ONLY=dialogfocus.

import fs from 'node:fs';
import path from 'node:path';
import { buildDocx } from '@rutba/ooxml/build';
import { labelKeyed } from './verify-keys.js';

export async function verifyDialogFocus({ open, check, until, wait, press }, { dir }) {
  const file = path.join(dir, 'dialog-focus.docx');
  try {
    fs.writeFileSync(file, buildDocx({ paragraphs: [{ text: 'A figure goes here.' }, { text: 'After it.' }] }));
    const win = await open('word', file);
    const wc = win.webContents;
    const js = (code) => wc.executeJavaScript(code);
    await until(() => js(`Boolean(document.querySelector('.wd-page [data-block="1"]'))`), 'the page', 8000);
    await js(`(() => { ((list) => list.find((t) => ${labelKeyed("References")}(t)) || list.find((t) => t.textContent.trim() === 'References'))([...document.querySelectorAll('.rw-tab')])?.click(); return 1; })()`);
    await wait(200);
    // The button is focused as a click would leave it, then pressed.
    const pressed = await js(`(() => { const b = ((list) => list.find((n) => ${labelKeyed("Insert Caption")}(n)) || list.find((n) => n.textContent.trim() === 'Insert Caption'))([...document.querySelectorAll('.rw-ribbon .rw-btn')]); if (!b) return 'no button'; b.focus(); b.click(); return 'clicked'; })()`);
    await until(() => js(`Boolean(document.querySelector('.rw-dialog'))`), 'the dialog', 5000).catch(() => {});
    const inside = () => js(`Boolean(document.activeElement && document.querySelector('.rw-dialog')?.contains(document.activeElement))`);
    const focusedIn = await inside();
    check('dialogs: a dialog takes focus into itself when it opens', pressed === 'clicked' && focusedIn, JSON.stringify({ pressed, focusedIn, at: await js(`document.activeElement?.className || document.activeElement?.tagName`) }));

    // Tab all the way round, and Shift+Tab back from the first.
    const count = await js(`[...document.querySelectorAll('.rw-dialog button:not([disabled]), .rw-dialog input:not([disabled]), .rw-dialog select:not([disabled]), .rw-dialog textarea:not([disabled])')].filter((el) => el.getClientRects().length).length`);
    let stayed = true;
    for (let i = 0; i < count + 2; i++) {
      await press(wc, 'Tab');
      if (!(await inside())) { stayed = false; break; }
    }
    await js(`(() => { const all = [...document.querySelectorAll('.rw-dialog button:not([disabled]), .rw-dialog input:not([disabled]), .rw-dialog select:not([disabled]), .rw-dialog textarea:not([disabled])')].filter((el) => el.getClientRects().length); all[0].focus(); return 1; })()`);
    await press(wc, 'Tab', { modifiers: ['shift'] });
    const wrapped = await js(`(() => { const all = [...document.querySelectorAll('.rw-dialog button:not([disabled]), .rw-dialog input:not([disabled]), .rw-dialog select:not([disabled]), .rw-dialog textarea:not([disabled])')].filter((el) => el.getClientRects().length); return document.activeElement === all[all.length - 1]; })()`);
    check('dialogs: Tab and Shift+Tab go round inside the dialog, never into the page behind', count > 1 && stayed && wrapped, JSON.stringify({ count, stayed, wrapped }));

    // Escape closes it, and focus is back on the button that opened it.
    await press(wc, 'Escape');
    const closed = await until(() => js(`!document.querySelector('.rw-dialog')`), 'the dialog closed', 3000).then(() => true).catch(() => false);
    const back = await js(`document.activeElement?.textContent?.trim() === 'Insert Caption'`);
    check('dialogs: Escape closes the dialog and focus goes back to what opened it', closed && back, JSON.stringify({ closed, back, at: await js(`document.activeElement?.tagName + '.' + document.activeElement?.className + ' tabindex=' + document.activeElement?.getAttribute('tabindex')`) }));

    // To one at the keyboard the button shows its ring; to one with the mouse a ring on a control nobody touched
    // looks like a fault (B154): the focus is there all the same, and the ring comes with the next key.
    const ringed = () => js(`(() => { const el = document.activeElement; return { on: el?.textContent?.trim() === 'Insert Caption', ring: Boolean(el?.matches(':focus-visible')) }; })()`);
    const byKey = await ringed();
    await js(`(() => { document.activeElement.click(); return 1; })()`);
    await until(() => js(`Boolean(document.querySelector('.rw-dialog'))`), 'the dialog again', 5000).catch(() => {});
    // Its text field pressed with the mouse; then the dialog closes with the field still holding the focus, as one
    // that closes when its work is done does.
    const at = await js(`(() => { const b = document.querySelector('.rw-dialog input:not([type="checkbox"]):not([type="radio"])'); if (!b) return null; const r = b.getBoundingClientRect(); return { x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2) }; })()`);
    if (at) for (const type of ['mouseMove', 'mouseDown', 'mouseUp']) wc.sendInputEvent({ type, ...at, button: 'left', clickCount: 1 });
    await wait(150);
    const inField = await js(`document.activeElement?.matches('.rw-dialog input')`);
    await js(`[...document.querySelectorAll('.rw-dialog button')].find((n) => n.textContent.trim() === 'Cancel')?.click(), 1`);
    const gone = await until(() => js(`!document.querySelector('.rw-dialog')`), 'the dialog closed again', 3000).then(() => true).catch(() => false);
    const byMouse = await ringed();
    await press(wc, 'Tab');
    await press(wc, 'Tab', { modifiers: ['shift'] });
    const again = await ringed();
    check('dialogs: closed from the keyboard the button it was opened from shows its ring, closed with the mouse it has the focus without one, and the next key shows it',
      byKey.on && byKey.ring && inField && gone && byMouse.on && !byMouse.ring && again.on && again.ring, JSON.stringify({ byKey, at, inField, gone, byMouse, again }));
  } catch (err) {
    check('dialogs: the focus checks ran', false, err?.message || String(err));
  }
}
