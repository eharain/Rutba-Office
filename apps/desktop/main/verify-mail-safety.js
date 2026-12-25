// Mail's Safety switch (owner, 2026-10-20: "let the people see full raw
// message and let them copy URLs and images from mail beside download
// attachments. please keep an extra safety button on top and let this copy
// and download happen when its turned off").
//
// A message arrives with a link, a picture it carries and an archive
// attached. With Safety on, as every message opens: a right-click on the link
// and on the picture offers Open Link but not Copy Link, Copy Picture or Save
// Picture As, and saving the attachment is refused with a word about Safety.
// View source shows the whole message, rebuilt here since the check's account
// has no server, with Copy All and Save as .eml waiting for Safety to be
// off. With Safety off: Copy Link puts the address on the clipboard, Copy
// Picture the picture, Save Picture As writes it, and the source can be
// copied. The next message opens with Safety on again.
//
// Turned off is kept: the message opens with it off from then on. Its sender
// is trusted only where the delivering server's checks vouch for them; a
// safe sender's message they do not vouch for opens with Safety on, and says
// why. Turning it on again forgets the message and offers to stop trusting
// the sender.
// Run alone with RUTBA_VERIFY_ONLY=mail-safety.

import fs from 'node:fs';
import path from 'node:path';
import { clipboard, useClipboard, memoryClipboard, readImage, writeParts } from '@rutba/office-shell/electron/clipboard';
import { labelKeyed } from './verify-keys.js';

// A 24 by 16 red picture.
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAABgAAAAQCAIAAACDRijCAAAAGklEQVR4nGO4o6FBFcQwatCoQaMGjRpEGQIA3r3CEG0ftIUAAAAASUVORK5CYII=';

export async function verifyMailSafety(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const stamp = Date.now();
  const saveTo = path.join(dir, `safety-picture-${stamp}.png`);
  const raw = (n, subject) => [
    'From: Sam <sam@work.example>', 'To: You <you@example.com>', `Subject: ${subject}`, `Date: ${new Date(stamp + n * 60000).toUTCString()}`,
    `Message-ID: <safety-${stamp}-${n}@example.org>`, 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="mix"', '',
    '--mix', 'Content-Type: multipart/related; boundary="rel"', '',
    '--rel', 'Content-Type: text/html; charset=utf-8', '',
    '<html><body style="margin:0"><a href="https://safety.example/report" style="display:block;height:120px;font-size:28px">The quarterly report</a>'
      + '<img src="cid:pic1" width="240" height="160" style="display:block"><p>The rest of the message.</p></body></html>',
    '--rel', 'Content-Type: image/png; name="chart.png"', 'Content-Transfer-Encoding: base64', 'Content-ID: <pic1>', 'Content-Disposition: inline; filename="chart.png"', '', PNG,
    '--rel--',
    '--mix', 'Content-Type: application/zip; name="figures.zip"', 'Content-Transfer-Encoding: base64', 'Content-Disposition: attachment; filename="figures.zip"', '', Buffer.from('PK\u0005\u0006' + '\u0000'.repeat(18), 'latin1').toString('base64'),
    '--mix', 'Content-Type: text/plain; name="notes.txt"', 'Content-Disposition: attachment; filename="notes.txt"', '', 'Some notes.',
    '--mix--', '',
  ].join('\r\n');
  const dialogsAsked = () => globalThis.__rutbaCheckDialogsAsked || 0;
  let win = null;
  // This check's copies go to a clipboard of its own: what Mail does with them
  // is what is looked at, and the computer's clipboard is left alone.
  const was = clipboard();
  useClipboard(memoryClipboard());
  let forget = null;
  try {
    win = await open('mail');
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the seeded account in the sidebar', 8000);
    const accountId = await js(`(async () => (await window.rutbaOffice.mail.accounts())[0]?.id || null)()`);
    const mail = (method, args) => js(`window.rutbaOffice.mail.${method}(${JSON.stringify(args)})`);
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: raw(0, 'Safety: the report') });
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: raw(1, 'Safety: the next one') });
    const folders = await mail('folders', { accountId });
    const inbox = folders.find((f) => /^inbox$/i.test(f.name || f.path))?.name || 'Inbox';
    const openFolder = (name) => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed(name, { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith(${JSON.stringify(name)})))([...document.querySelectorAll('[title="${name}"]')]); if (!f) return 'no folder'; f.click(); return 'opened'; })()`);
    const openRow = (subject) => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(subject)})); if (!r) return 'no row'; r.click(); return 'opened'; })()`);
    const read = async (subject) => {
      await until(async () => (await openFolder(inbox)) === 'opened', 'the inbox', 5000).catch(() => {});
      await until(async () => (await openRow(subject)) === 'opened', `"${subject}" in the list`, 6000).catch(() => {});
      await until(() => js(`(document.querySelector('.ml-head h2')?.textContent || '').includes(${JSON.stringify(subject)})`), `"${subject}" in the reading pane`, 5000).catch(() => {});
      await wait(1200);
    };
    const dbg = win.webContents.debugger;
    if (!dbg.isAttached()) dbg.attach('1.3');
    /** A real right-click in the message frame, `dy` below its top. */
    const rightClick = async (dy) => {
      const at = await js(`(() => { const f = document.querySelector('.ml-body iframe'); if (!f) return null; const r = f.getBoundingClientRect(); return { x: Math.round(r.left + 60), y: Math.round(r.top + ${dy}) }; })()`);
      if (!at) return 'no frame';
      await dbg.sendCommand('Input.dispatchMouseEvent', { type: 'mouseMoved', x: at.x, y: at.y });
      await dbg.sendCommand('Input.dispatchMouseEvent', { type: 'mousePressed', x: at.x, y: at.y, button: 'right', clickCount: 1 });
      await dbg.sendCommand('Input.dispatchMouseEvent', { type: 'mouseReleased', x: at.x, y: at.y, button: 'right', clickCount: 1 });
      return 'clicked';
    };
    const menuItems = () => js(`[...document.querySelectorAll('.rw-menu button')].map((b) => ({ label: b.textContent.trim(), disabled: b.disabled || b.getAttribute('aria-disabled') === 'true' }))`);
    const menuFor = async (dy) => {
      await js(`document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), 1`);
      await wait(150);
      await rightClick(dy);
      await until(() => js(`document.querySelectorAll('.rw-menu button').length > 0`), 'the message menu', 4000).catch(() => {});
      return menuItems();
    };
    const choose = (label) => js(`(() => { const b = ((list) => list.find((n) => ${labelKeyed(label)}(n)) || list.find((n) => n.textContent.trim() === ${JSON.stringify(label)}))([...document.querySelectorAll('.rw-menu button')]); if (!b) return 'no item'; b.click(); return 'chosen'; })()`);
    const item = (items, label) => items.find((i) => i.label === label) || null;

    // Safety on, as the message opens.
    await read('Safety: the report');
    const sw = await js(`(() => { const b = document.querySelector('.ml-safety'); return b ? { on: b.classList.contains('on'), text: b.textContent.trim() } : null; })()`);
    const onLink = await menuFor(60);
    const onPicture = await menuFor(200);
    check('mail safety: a message opens with Safety on at its top, and a right-click on its link or its picture offers Open Link but not Copy Link, Copy Picture or Save Picture As',
      sw?.on === true && item(onLink, 'Open Link') && !item(onLink, 'Open Link').disabled && item(onLink, 'Copy Link')?.disabled === true && item(onLink, 'Turn Safety Off for This Message')
        && item(onPicture, 'Copy Picture')?.disabled === true && item(onPicture, 'Save Picture As…')?.disabled === true,
      JSON.stringify({ sw, onLink, onPicture }));
    await js(`document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), 1`);
    const askedBefore = dialogsAsked();
    const refused = await js(`(async () => {
      const a = [...document.querySelectorAll('.ml-attachment')].find((n) => n.textContent.includes('figures.zip'));
      if (!a) return 'no attachment';
      a.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }));
      await new Promise((r) => setTimeout(r, 400));
      return [...document.querySelectorAll('.rw-toast')].map((t) => t.textContent).join(' | ');
    })()`);
    check('mail safety: saving an attachment waits for Safety to be off, and says so; no save dialog opens',
      /Safety is on/.test(refused) && dialogsAsked() === askedBefore, refused.slice(0, 160));
    const refusedAll = await js(`(async () => {
      const a = document.querySelector('.ml-save-all');
      if (!a) return 'no Save all';
      a.click();
      await new Promise((r) => setTimeout(r, 400));
      return [...document.querySelectorAll('.rw-toast')].map((t) => t.textContent).join(' | ');
    })()`);
    check('mail safety: Save all waits for Safety to be off too; no save dialog opens',
      /Safety is on/.test(refusedAll) && dialogsAsked() === askedBefore, refusedAll.slice(0, 160));

    // View source, with Safety on: shown whole, copying and saving waiting.
    await js(`document.querySelector('.ml-source-btn')?.click(), 1`);
    const shown = await ok(until(() => js(`Boolean(document.querySelector('.ml-source .ml-source-text'))`), 'the source', 15000));
    const source = await js(`(() => { const d = document.querySelector('.ml-source'); return { from: d?.querySelector('.ml-source-note')?.dataset.from, text: (d?.querySelector('.ml-source-text')?.textContent || '').slice(0, 4000), copy: d?.querySelector('.ml-source-copy')?.disabled, save: d?.querySelector('.ml-source-save')?.disabled }; })()`);
    check('mail safety: View source shows the whole message (rebuilt here, and saying so: the check\'s account has no server), with Copy All and Save as .eml waiting for Safety',
      shown && source.from === 'rebuilt' && /Subject: Safety: the report/.test(source.text) && /X-Rutba-Rebuilt:/.test(source.text) && /figures\.zip/.test(source.text) && source.copy === true && source.save === true,
      JSON.stringify({ shown, from: source.from, copy: source.copy, save: source.save, head: source.text.slice(0, 120) }));
    await js(`((list) => list.find((b) => ${labelKeyed("Close")}(b)) || list.find((b) => b.textContent.trim() === 'Close'))([...document.querySelectorAll('.ml-source button')])?.click(), 1`);
    await wait(300);

    // Safety off: the link, the picture and the source can be copied, and the picture saved.
    await js(`document.querySelector('.ml-safety')?.click(), 1`);
    const off = await ok(until(() => js(`document.querySelector('.ml-safety')?.classList.contains('off')`), 'Safety off', 3000));
    await clipboard().writeText('before');
    const toasts = () => js(`[...document.querySelectorAll('.rw-toast')].map((n) => n.textContent).join(' | ')`);
    // The message is drawn afresh as Safety turns off, and a right-click that
    // lands while it is being drawn opens nothing: the right-click is made
    // again until the menu offers the item. The item is then chosen once.
    const offering = async (dy, label) => {
      let items = [];
      for (let n = 0; n < 3; n++) {
        items = await menuFor(dy);
        const found = item(items, label);
        if (found && !found.disabled) break;
      }
      return items;
    };
    const copyTo = async (dy, label, landed) => {
      const offered = await offering(dy, label);
      await choose(label);
      if (await ok(until(landed, `${label} on the clipboard`, 3000))) return { landed: true };
      return { landed: false, offered, toast: await toasts() };
    };
    const link = await copyTo(60, 'Copy Link', async () => (await clipboard().readText()) === 'https://safety.example/report');
    const copiedLink = await clipboard().readText();
    await writeParts({ text: '' });
    const picture = await copyTo(200, 'Copy Picture', async () => !(await readImage()).isEmpty());
    const pictureCopied = picture.landed;
    const size = (await readImage()).getSize();
    if (!Array.isArray(globalThis.__rutbaCheckDialogAnswers)) globalThis.__rutbaCheckDialogAnswers = [];
    globalThis.__rutbaCheckDialogAnswers.push({ kind: 'save', answer: saveTo });
    await menuFor(200);
    await choose('Save Picture As…');
    const saved = await ok(until(() => fs.existsSync(saveTo) && fs.statSync(saveTo).size > 50, 'the picture on disk', 5000));
    const magic = saved ? fs.readFileSync(saveTo).subarray(0, 4).toString('hex') : '';
    await js(`document.querySelector('.ml-source-btn')?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('.ml-source .ml-source-text'))`), 'the source again', 15000).catch(() => {});
    const enabled = await js(`(() => { const d = document.querySelector('.ml-source'); return { copy: d?.querySelector('.ml-source-copy')?.disabled, save: d?.querySelector('.ml-source-save')?.disabled }; })()`);
    await js(`((list) => list.find((b) => ${labelKeyed("Close")}(b)) || list.find((b) => b.textContent.trim() === 'Close'))([...document.querySelectorAll('.ml-source button')])?.click(), 1`);
    check('mail safety: with Safety off, Copy Link puts the address on the clipboard, Copy Picture the picture, Save Picture As writes it as a PNG, and the source can be copied and saved',
      off && copiedLink === 'https://safety.example/report' && pictureCopied && size.width === 24 && size.height === 16 && saved && magic === '89504e47' && enabled.copy === false && enabled.save === false,
      JSON.stringify({ off, copiedLink, link, pictureCopied, picture, size, saved, magic, enabled }));

    // Copy on words selected in the message: the frame's menu, then the words.
    const word = await js(`(() => { const f = document.querySelector('.ml-body iframe'); if (!f) return null; const r = f.getBoundingClientRect(); return { x: Math.round(r.left), y: Math.round(r.top) }; })()`);
    const doubleClick = async (x, y) => {
      for (const clickCount of [1, 2]) {
        await dbg.sendCommand('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', clickCount });
        await dbg.sendCommand('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y, button: 'left', clickCount });
      }
    };
    await clipboard().writeText('before');
    // With nothing selected a right-click on plain words opens no menu, and a
    // double-click made while the source dialogue is still going away selects
    // nothing: the words are double-clicked again until Copy is offered.
    await until(() => js(`!document.querySelector('.ml-source')`), 'the source dialogue gone', 5000).catch(() => {});
    let onWords = [];
    for (let n = 0; n < 3 && !item(onWords, 'Copy'); n++) {
      if (word) await doubleClick(word.x + 60, word.y + 305);
      await wait(300);
      onWords = await menuFor(305);
    }
    await choose('Copy');
    const wordCopied = await ok(until(async () => (await clipboard().readText()) !== 'before', 'the selected word on the clipboard', 3000));
    const copiedWord = (await clipboard().readText()).trim();
    check('mail safety: Copy on words selected in a message puts those words on the clipboard',
      wordCopied && Boolean(item(onWords, 'Copy')) && copiedWord !== '' && 'The rest of the message.'.includes(copiedWord),
      JSON.stringify({ copiedWord, onWords, said: await toasts() }));

    // Saved with Safety off, each attachment carries the mark a browser gives a download, so Windows asks before running it.
    const zoneOf = (p) => { try { return fs.readFileSync(`${p}:Zone.Identifier`, 'utf8'); } catch { return ''; } };
    const oneTo = path.join(dir, `safety-figures-${stamp}.zip`);
    const allDir = path.join(dir, `safety-all-${stamp}`);
    fs.mkdirSync(allDir, { recursive: true });
    globalThis.__rutbaCheckDialogAnswers.push({ kind: 'save', answer: oneTo });
    await js(`(() => { const a = [...document.querySelectorAll('.ml-attachment')].find((n) => n.textContent.includes('figures.zip')); a?.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })); return Boolean(a); })()`);
    const oneSaved = await ok(until(() => fs.existsSync(oneTo) && fs.statSync(oneTo).size > 0, 'the attachment saved', 6000));
    globalThis.__rutbaCheckDialogAnswers.push({ kind: 'open', answer: [allDir] });
    await js(`document.querySelector('.ml-save-all')?.click(), 1`);
    const allSaved = await ok(until(() => fs.readdirSync(allDir).length >= 2, 'Save all', 6000));
    const marks = [oneTo, ...fs.readdirSync(allDir).map((n) => path.join(allDir, n))].map((p) => ({ name: path.basename(p), marked: /ZoneId=3/.test(zoneOf(p)) }));
    check('mail safety: an attachment saved, and every one by Save all, carries the mark of a file from the internet',
      oneSaved && allSaved && marks.length >= 3 && (process.platform !== 'win32' || marks.every((m) => m.marked)), JSON.stringify({ oneSaved, allSaved, marks }));

    // The next message: Safety on again.
    await read('Safety: the next one');
    const next = await js(`document.querySelector('.ml-safety')?.classList.contains('on')`);
    check('mail safety: the next message opens with Safety on again', next === true, String(next));

    const onNow = () => js(`document.querySelector('.ml-safety')?.classList.contains('on')`);
    // Why the line is there, by its own mark: the words are the language pack's.
    const noteNow = () => js(`document.querySelector('.ml-safety-note')?.dataset.why || ''`);
    const press = async () => { await js(`document.querySelector('.ml-safety')?.click(), 1`); await wait(800); };
    const lists = () => mail('junk', { accountId });
    const own = (await lists()).own;
    const setSafe = (safe) => mail('setJunk', own ? { accountId, patch: { safe } } : { patch: { safe } });
    forget = () => setSafe([]);
    // A message delivered with what the server that took it in recorded of its sender.
    const checked = (n, subject, results, server = 'mx.example.com') => mail('deliverTest', { accountId, folder: 'Inbox', server, raw: `Authentication-Results: mx.example.com; ${results}\r\n${raw(n, subject)}` });
    const PASSED = 'spf=pass smtp.mailfrom=sam@work.example; dkim=pass header.d=work.example';

    await read('Safety: the report');
    const keptOff = (await onNow()) === false;
    const afterOff = (await lists()).safe;
    check('mail safety: a message turned off opens with it off again, and a sender no server vouched for is not added to Safe Senders',
      keptOff && !afterOff.includes('sam@work.example'), JSON.stringify({ keptOff, safe: afterOff }));

    const askedOn = dialogsAsked();
    await press();
    await read('Safety: the next one');
    await read('Safety: the report');
    const forgotten = (await onNow()) === true;
    check('mail safety: turned on again, the message is forgotten and opens with Safety on; nothing is asked of a sender not on the list',
      forgotten && dialogsAsked() === askedOn, JSON.stringify({ forgotten, asked: dialogsAsked() - askedOn }));

    await setSafe(['sam@work.example']);
    await read('Safety: the next one');
    const held = { on: await onNow(), note: await noteNow() };
    // The same checks before Mail knows which name its own server signs with: the sender may have written them.
    await checked(40, 'Safety: too early', PASSED, null);
    await read('Safety: too early');
    const early = { on: await onNow(), note: await noteNow() };
    await checked(2, 'Safety: vouched', PASSED);
    await read('Safety: vouched');
    const trusted = { on: await onNow(), note: await noteNow() };
    await checked(3, 'Safety: forged', 'spf=fail smtp.mailfrom=sam@work.example; dmarc=fail header.from=work.example');
    await read('Safety: forged');
    const forged = { on: await onNow(), note: await noteNow() };
    check('mail safety: a safe sender the server vouches for opens with Safety off; one it recorded no check for, one whose checks nobody can yet say the server made, or one that failed, opens with it on and a line says why',
      trusted.on === false && trusted.note === '' && held.on === true && held.note === 'none' && early.on === true && early.note === 'learning' && forged.on === true && forged.note === 'failed',
      JSON.stringify({ trusted, held, early, forged }));

    // Turned on for the vouched one: Stop trusting, answered as a person would.
    await read('Safety: vouched');
    globalThis.__rutbaCheckDialogAnswers.push({ kind: 'message', answer: { response: 0 } });
    const askedStop = dialogsAsked();
    await press();
    const stopped = !(await lists()).safe.includes('sam@work.example');
    const askedOnce = dialogsAsked() === askedStop + 1;
    await read('Safety: forged');
    await read('Safety: vouched');
    const onAgain = (await onNow()) === true;
    check('mail safety: turning Safety on for a safe sender\'s message offers to stop trusting them, and Stop trusting takes them off the list',
      askedOnce && stopped && onAgain, JSON.stringify({ askedOnce, stopped, onAgain }));

    // Turned off on a vouched message: the sender is safe, and a later message opens with it off.
    await press();
    const added = (await lists()).safe.includes('sam@work.example');
    await checked(4, 'Safety: the later one', PASSED);
    await read('Safety: the later one');
    const laterOff = (await onNow()) === false;
    check('mail safety: Safety turned off on a vouched message adds its sender to Safe Senders, and their later message opens with it off',
      added && laterOff, JSON.stringify({ added, laterOff }));

    // A From that carries another address inside its name: shown, trusted and answered is the real one.
    await setSafe(['help@bank.example']);
    await mail('deliverTest', { accountId, folder: 'Inbox', raw: `Authentication-Results: mx.example.com; dmarc=pass\r\n${raw(5, 'Safety: the borrowed name').replace('From: Sam <sam@work.example>', 'From: "Bank <help@bank.example>" <x@other.example>')}` });
    await read('Safety: the borrowed name');
    const chip = await js(`document.querySelector('.ml-head .ml-from .ml-linkchip')?.title || ''`);
    const address = await js(`document.querySelector('.ml-head .ml-addr')?.textContent.trim() || ''`);
    const stillOn = await onNow();
    await js(`document.querySelector('.ml-reply')?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('.ml-to-row input')?.value)`), 'the reply', 5000).catch(() => {});
    const replyTo = await js(`document.querySelector('.ml-to-row input')?.value || ''`);
    check('mail safety: an address written inside the From name is not taken for the sender: the reading pane shows the real one, Safety stays on though the other is a safe sender, and Reply goes to the real one',
      chip === 'x@other.example' && address === '<x@other.example>' && stillOn === true && replyTo === 'x@other.example',
      JSON.stringify({ chip, address, stillOn, replyTo }));
    await js(`((list) => list.find((b) => ${labelKeyed('Discard')}(b)) || list.find((b) => b.textContent.trim() === 'Discard'))([...document.querySelectorAll('button')])?.click(), 1`);
    await until(() => js(`!document.querySelector('.ml-to-row')`), 'the reply closed', 5000).catch(() => {});

    const complaints = (await errorsIn(win)).filter((m) => !/Safety is on/.test(m));
    check('mail safety: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail safety: the check ran to the end', false, err?.message || String(err));
  } finally {
    try { win?.webContents.debugger.detach(); } catch { /* not attached */ }
    // The account is a fixture the other mail checks share: no safe sender left on it.
    await forget?.().catch(() => {});
    useClipboard(was);
    if (Array.isArray(globalThis.__rutbaCheckDialogAnswers)) globalThis.__rutbaCheckDialogAnswers.length = 0;
  }
}
