// Pictures from the web in a message (owner, 2026-12-23: "the image are not
// show even if we click sfatety button to declare email safe").
//
// A picture server on this computer counts what is asked of it. A message
// that is not called safe asks for nothing. Calling it safe shows its
// pictures, but not the hidden ones that only report that it was opened: those
// wait for "show". A safe sender's later message the server vouches for shows
// its pictures as it opens, in the reading pane and in a window of its own; a
// forged one, one in Junk, and anything being written ask for nothing.
// Run alone with RUTBA_VERIFY_ONLY=mail-pictures.

import http from 'node:http';
import { BrowserWindow } from 'electron';
import { labelKeyed } from './verify-keys.js';

// A 24 by 16 red picture.
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAABgAAAAQCAIAAACDRijCAAAAGklEQVR4nGO4o6FBFcQwatCoQaMGjRpEGQIA3r3CEG0ftIUAAAAASUVORK5CYII=', 'base64');

export async function verifyMailPictures(h) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const stamp = Date.now();
  const asked = [];
  const server = http.createServer((req, res) => {
    asked.push(req.url.replace(/^\//, ''));
    res.writeHead(200, { 'content-type': 'image/png', 'content-length': String(PNG.length), 'cache-control': 'no-store' });
    res.end(PNG);
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const from = `http://127.0.0.1:${server.address().port}`;

  const SENDER = 'pat@pictures.example';
  // Each message has a chart to see and hidden pictures that only report: one sized by its attributes, one by its style,
  // one hidden by the message's stylesheet, one by the box around it, and one that says no size but what it is for (S63).
  const raw = (n, name, subject, sender = SENDER) => [
    `From: Pat <${sender}>`, 'To: You <you@example.com>', `Subject: ${subject}`, `Date: ${new Date(stamp + n * 60000).toUTCString()}`,
    `Message-ID: <pictures-${stamp}-${n}@example.org>`, 'MIME-Version: 1.0', 'Content-Type: text/html; charset=utf-8', '',
    `<html><body><p>The figures.</p><img src="${from}/${name}-chart.png" width="240" height="160" style="display:block">`
      + `<img src="${from}/${name}-dot.png" width="1" height="1"><img src="${from}/${name}-spot.png" style="width:1px; height:1px">`
      + `<style>.quiet { display: none }</style><img class="quiet" src="${from}/${name}-sheet.png"><div style="height:0; overflow:hidden"><img src="${from}/${name}-box.png" width="50" height="50"></div>`
      + `<img src="${from}/${name}-seen/open?m=7"></body></html>`,
    '',
  ].join('\r\n');
  const PASSED = `spf=pass smtp.mailfrom=${SENDER}; dkim=pass header.d=pictures.example`;
  const askedFor = (name) => asked.filter((u) => u.startsWith(`${name}-`)).sort();
  const chartOnly = (name) => askedFor(name).join() === `${name}-chart.png`;

  let win = null;
  let other = null;
  let forget = null;
  try {
    win = await open('mail');
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelectorAll('.ml-accounts button').length > 0`), 'the seeded account in the sidebar', 8000);
    const accountId = await js(`(async () => (await window.rutbaOffice.mail.accounts())[0]?.id || null)()`);
    const mail = (method, args) => js(`window.rutbaOffice.mail.${method}(${JSON.stringify(args)})`);
    const deliver = (folder, message, results = null) => mail('deliverTest', { accountId, folder, raw: results ? `Authentication-Results: mx.example.com; ${results}\r\n${message}` : message, ...(results ? { server: 'mx.example.com' } : {}) });
    await deliver('Inbox', raw(0, 'first', 'Pictures: the report'));
    await deliver('Inbox', raw(1, 'other', 'Pictures: from a stranger', 'kim@stranger.example'), 'spf=pass smtp.mailfrom=kim@stranger.example; dkim=pass header.d=stranger.example');
    const folders = await mail('folders', { accountId });
    const inbox = folders.find((f) => /^inbox$/i.test(f.name || f.path))?.name || 'Inbox';
    const openFolder = (name) => js(`(() => { const f = ((list) => list.find((n) => ${labelKeyed(name, { start: true })}(n)) || list.find((n) => n.textContent.trim().startsWith(${JSON.stringify(name)})))([...document.querySelectorAll('[title="${name}"]')]); if (!f) return 'no folder'; f.click(); return 'opened'; })()`);
    const openRow = (subject) => js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes(${JSON.stringify(subject)})); if (!r) return 'no row'; r.click(); return 'opened'; })()`);
    const read = async (subject, folder = inbox) => {
      await until(async () => (await openFolder(folder)) === 'opened', folder, 5000).catch(() => {});
      await until(async () => (await openRow(subject)) === 'opened', `"${subject}" in the list`, 6000).catch(() => {});
      await until(() => js(`(document.querySelector('.ml-head h2')?.textContent || '').includes(${JSON.stringify(subject)})`), `"${subject}" in the reading pane`, 5000).catch(() => {});
      await wait(1500);
    };
    const lists = () => mail('junk', { accountId });
    const own = (await lists()).own;
    const setSafe = (safe) => mail('setJunk', own ? { accountId, patch: { safe } } : { patch: { safe } });
    forget = () => setSafe([]);

    await read('Pictures: the report');
    await read('Pictures: from a stranger');
    await read('Pictures: the report');
    check('mail pictures: a message not called safe asks the web for nothing', asked.length === 0, asked.join(', ') || 'nothing asked');

    await js(`document.querySelector('.ml-safety')?.click(), 1`);
    await ok(until(() => askedFor('first').length > 0, 'the chart asked for', 6000));
    await wait(1500);
    const shownChip = await js(`document.querySelector('.ml-reader .ml-badge.act.warn')?.textContent.trim() || ''`);
    check('mail pictures: calling a message safe shows its pictures, and the hidden ones that report it was opened are not asked for',
      chartOnly('first') && Boolean(shownChip), JSON.stringify({ asked: askedFor('first'), chip: shownChip }));

    await js(`document.querySelector('.ml-reader .ml-badge.act.warn')?.click(), 1`);
    await ok(until(() => askedFor('first').length >= 5, 'the hidden pictures asked for', 6000));
    check('mail pictures: "show" asks for the hidden ones too', ['first-dot.png', 'first-spot.png', 'first-box.png', 'first-seen/open?m=7'].every((u) => askedFor('first').includes(u)), askedFor('first').join(', '));

    // A print takes the pictures the pane shows, those at http: addresses too (S63).
    const printed = await js(`window.rutbaOffice.print.webPictures({ urls: [${JSON.stringify(`${from}/print-chart.png`)}] }).then((r) => Object.keys(r.held || {}), (e) => String(e?.message || e))`);
    check('mail pictures: a picture at an http: address is fetched once for a print', askedFor('print').length === 1 && Array.isArray(printed) && printed.length === 1, JSON.stringify({ printed, asked: askedFor('print') }));

    // The sender is trusted by hand (no server vouched for the first message).
    await setSafe([SENDER]);
    await deliver('Inbox', raw(2, 'vouched', 'Pictures: vouched'), PASSED);
    await deliver('Inbox', raw(3, 'forged', 'Pictures: forged'), `spf=fail smtp.mailfrom=${SENDER}; dmarc=fail header.from=pictures.example`);
    await read('Pictures: vouched');
    await ok(until(() => askedFor('vouched').length > 0, 'the vouched chart', 6000));
    await wait(800);
    await read('Pictures: forged');
    check('mail pictures: a safe sender\'s vouched message shows its pictures as it opens, without the hidden ones; a forged one asks for nothing',
      chartOnly('vouched') && askedFor('forged').length === 0, JSON.stringify({ vouched: askedFor('vouched'), forged: askedFor('forged') }));

    await deliver('Junk', raw(4, 'junked', 'Pictures: in junk'), PASSED);
    await read('Pictures: in junk', 'Junk');
    const junkShown = await js(`(document.querySelector('.ml-head h2')?.textContent || '').includes('Pictures: in junk')`);
    check('mail pictures: a message in Junk asks for nothing, safe sender or not', junkShown && askedFor('junked').length === 0, JSON.stringify({ junkShown, asked: askedFor('junked') }));

    // In a window of its own.
    await deliver('Inbox', raw(5, 'alone', 'Pictures: in its own window'), PASSED);
    await until(async () => (await openFolder(inbox)) === 'opened', 'the inbox', 5000).catch(() => {});
    await wait(800);
    const before = BrowserWindow.getAllWindows();
    await js(`(() => { const r = [...document.querySelectorAll('.ml-row')].find((row) => row.querySelector('.ml-subject')?.textContent.includes('Pictures: in its own window')); r?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })); return Boolean(r); })()`);
    await ok(until(() => BrowserWindow.getAllWindows().some((w) => !before.includes(w) && !w.isDestroyed()), 'the message window', 8000));
    other = BrowserWindow.getAllWindows().find((w) => !before.includes(w) && !w.isDestroyed()) || null;
    await ok(until(() => askedFor('alone').length > 0, 'its chart', 8000));
    await wait(1500);
    check('mail pictures: the message\'s own window follows the same choice', Boolean(other) && chartOnly('alone'), JSON.stringify({ window: Boolean(other), asked: askedFor('alone') }));

    // A reply quotes the message: writing it asks the web for nothing.
    await read('Pictures: from a stranger');
    const askedBefore = asked.length;
    const replied = await js(`(() => { const b = document.querySelector('.ml-reply'); if (!b) return 'no reply'; b.click(); return 'asked'; })()`);
    const writing = await ok(until(() => js(`Boolean(document.querySelector('.ml-compose'))`), 'the reply', 6000));
    await wait(2000);
    check('mail pictures: a reply quoting a message asks the web for nothing', replied === 'asked' && writing && asked.length === askedBefore && askedFor('other').length === 0,
      JSON.stringify({ replied, writing, since: asked.slice(askedBefore) }));

    const complaints = await errorsIn(win);
    check('mail pictures: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('mail pictures: the check ran to the end', false, err?.message || String(err));
  } finally {
    // The account is a fixture the other mail checks share: no safe sender left on it.
    await forget?.().catch(() => {});
    if (other && !other.isDestroyed()) other.destroy();
    server.closeAllConnections?.();
    server.close();
  }
}
