// AI Tools (owner, 2026-10-16: "it should be off unless some one opens it for
// single session or want to keep it always open"; 2026-10-17: "protect it from
// remote connections", "the ui should show indicate that and clicking should
// give a detail who is connected and from").
//
// The app menu's AI Tools opens the window with the tools off and no badge in
// the title bar. Always on asks for a folder first (cancelled, the tools stay
// off), then, with the folder chosen, puts the badge in the title bar. An AI app is then played here: Rutba Office's own program started
// as Node with the tools' entry (mcp/node.js), as the window says to start it,
// spoken to on standard input and output. It makes a document. The badge says
// one app is connected, and the window names it, says it is on this computer,
// and logs its call. Other machines too (2026-10-21, D-2026-10-21-06): a call
// with no key, or from a web page, is refused; with the key it is answered,
// listed with its address and logged; a new key shuts the old one out; back
// to this computer only, nothing listens. Turned off, the next call is
// refused and the badge goes. Then the list itself: each entry has Disconnect,
// which stops that app's tools' process or ends its network session, and Clear
// all ends every one. Run alone with RUTBA_VERIFY_ONLY=ai-tools.

import fs from 'node:fs';
import net from 'node:net';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { app } from 'electron';
import { readMetadata } from '@rutba/imaging/exif';
import { noisyPicture } from './verify-image-edits.js';
import { withCamera } from './verify-exif-samples.js';

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 */
export async function verifyAiTools(h) {
  const { open, check, until, wait, errorsIn } = h;
  const win = await open('home');
  const js = (code) => win.webContents.executeJavaScript(code);
  let child = null;
  const more = [];
  try {
    // The app menu's AI Tools.
    await js(`window.dispatchEvent(new Event('rutba-ai-tools')), 1`);
    await until(() => js(`Boolean(document.querySelector('.ai-mode input:checked'))`), 'AI Tools and its setting', 6000).catch(() => {});
    const first = await js(`({ off: document.querySelector('.ai-mode input[value="off"]')?.checked, badge: Boolean(document.querySelector('.ai-badge')), local: document.querySelector('.ai-local')?.textContent || '' })`);
    check('ai tools: the app menu opens AI Tools with the tools off, no badge in the title bar, and the window saying no other machine can connect',
      first.off === true && first.badge === false && /Nothing listens on the network/.test(first.local), JSON.stringify(first));

    // Always on with no folder yet: the person chooses one first, and cancelling leaves the tools off.
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'open', answer: [] });
    await js(`document.querySelector('.ai-mode input[value="always"]')?.click(), 1`);
    await wait(600);
    const cancelled = await js(`window.rutbaOffice.ai.state().then((s) => ({ mode: s.mode, folders: s.folders.length }))`);
    check('ai tools: turning them on with no folder asks for one first, and cancelling leaves them off with no folder made',
      cancelled.mode === 'off' && cancelled.folders === 0, JSON.stringify(cancelled));
    const chosen = path.join(app.getPath('userData'), 'Chosen for the AI');
    fs.mkdirSync(chosen, { recursive: true });
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'open', answer: [chosen] });
    await js(`document.querySelector('.ai-mode input[value="always"]')?.click(), 1`);
    const on = await until(async () => (await js(`document.querySelector('.ai-mode input[value="always"]')?.checked && Boolean(document.querySelector('.ai-badge'))`)) || null, 'the tools on', 6000).catch(() => false);
    const state = await js(`window.rutbaOffice.ai.state()`);
    const folder = state.folders?.[0] || '';
    check('ai tools: Always on, with the folder the person chose, puts the badge in the title bar',
      Boolean(on) && state.mode === 'always' && folder === chosen && state.folders.length === 1, `${state.mode}; ${folder}`);

    // The lines the window shows: a file that is there, the profile they were copied from, and
    // the word that lines copied before this version should be copied again (D-2026-10-26-02).
    const copied = await js(`(() => { const pre = document.querySelector('.ai-config'); let lines = null; try { lines = JSON.parse(pre?.textContent || '')?.mcpServers?.['rutba-office'] || null; } catch { /* checked below */ } return window.rutbaOffice.profiles.current().then((p) => ({ lines, profile: p.id, again: document.querySelector('.ai-copy-again')?.textContent || '' })); })()`);
    const named = copied.lines?.args?.indexOf('--profile') ?? -1;
    check('ai tools: the lines to copy name a file that is there and this profile, and say that lines copied before should be copied again',
      Boolean(copied.lines) && fs.existsSync(copied.lines.args[0]) && named > 0 && copied.lines.args[named + 1] === copied.profile && /copy these/i.test(copied.again),
      JSON.stringify({ args: copied.lines?.args, profile: copied.profile, again: copied.again }));

    // An AI app, as the window says to start one: its lines alone say where this profile is.
    const { command, args, env } = state.connect;
    child = spawn(command, args, { stdio: ['pipe', 'pipe', 'pipe'], env: { ...process.env, ...env } });
    let out = '';
    const waiting = new Map();
    child.stdout.on('data', (d) => {
      out += d;
      let at;
      while ((at = out.indexOf('\n')) >= 0) {
        const line = out.slice(0, at);
        out = out.slice(at + 1);
        try { const m = JSON.parse(line); waiting.get(m.id)?.(m); } catch { /* not ours */ }
      }
    });
    let id = 0;
    const ask = (method, params) => new Promise((resolve) => {
      const my = ++id;
      const timer = setTimeout(() => resolve(null), 30000);
      waiting.set(my, (m) => { clearTimeout(timer); resolve(m); });
      child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id: my, method, params })}\n`);
    });
    const init = await ask('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'Check client', version: '1.0' } });
    // A photo with a camera's details and a place: the program asks Pictures and Image, each for its own service.
    const photo = withCamera(noisyPicture(480, 320, 3).toJPEG(88));
    fs.writeFileSync(path.join(folder, 'check-photo.jpg'), photo);
    const found = await ask('tools/call', { name: 'find_pictures', arguments: { name: 'check-photo' } });
    const smaller = await ask('tools/call', { name: 'resize_picture', arguments: { path: 'check-photo.jpg', to: 'check-photo-small.jpg', longest_side: 120 } });
    const over = await ask('tools/call', { name: 'convert_picture', arguments: { path: 'check-photo.jpg', to: 'check-photo-small.jpg' } });
    const small = path.join(folder, 'check-photo-small.jpg');
    const smallMeta = fs.existsSync(small) ? readMetadata(fs.readFileSync(small)) : null;
    const said = (r) => r?.result?.content?.[0]?.text || JSON.stringify(r);
    check('ai tools: the tools find a photo in the folder and save a smaller copy as a new file, with the camera\u2019s details and the place left out and said so, the original as it was, and never over a file that is there',
      !found?.result?.isError && /check-photo\.jpg\tJPEG\t480 by 320\t.*holds a place/.test(said(found))
        && !smaller?.result?.isError && /120 by 80 pixels/.test(said(smaller)) && /left out of the copy/.test(said(smaller))
        && smallMeta && !smallMeta.exif?.model && smallMeta.exif?.latitude == null
        && fs.readFileSync(path.join(folder, 'check-photo.jpg')).equals(photo)
        && over?.result?.isError === true && /already exists/.test(said(over)),
      `${said(found).slice(0, 200)} | ${said(smaller).slice(0, 300)} | ${JSON.stringify(smallMeta?.exif || null)} | ${said(over).slice(0, 160)}`);

    const made = await ask('tools/call', { name: 'create_document', arguments: { path: 'from-the-check.docx', title: 'Made by an AI app', blocks: [{ type: 'paragraph', text: 'Through the AI tools.' }] } });
    const file = path.join(folder, 'from-the-check.docx');
    check('ai tools: an AI app starts the tools as the window says, and they make a document in the folder',
      init?.result?.serverInfo?.name === 'rutba-office' && !made?.result?.isError && fs.existsSync(file), `${JSON.stringify(init?.result?.serverInfo)}; ${JSON.stringify(made?.result?.content?.[0]?.text || made)}`);

    // The badge counts it, and the window says who and from where.
    const badge = await until(async () => (await js(`document.querySelector('.ai-badge')?.dataset.connections || '0'`)) === '1' || null, 'the badge to count the app', 12000).then(() => true).catch(() => false);
    await js(`(() => { document.querySelector('.ai-tools-dialog .rw-btn.primary')?.click(); return 1; })()`);
    await wait(300);
    await js(`document.querySelector('.ai-badge')?.click(), 1`);
    const readShown = () => js(`(() => { const li = document.querySelector('.ai-connections li'); return li ? { who: li.querySelector('.ai-conn-who')?.textContent, where: li.querySelector('.ai-conn-where')?.textContent, last: li.querySelector('.ai-conn-last')?.textContent, log: document.querySelector('.ai-log li .ai-log-tool')?.textContent } : null; })()`);
    await until(readShown, 'who is connected', 6000).catch(() => null);
    const shown = await readShown();
    check('ai tools: while an AI app is connected the badge says so, and a click on it names the app, says it is on this computer, and shows its last call and the log',
      badge && shown?.who === 'Check client 1.0' && shown?.where === 'This computer' && /create_document/.test(shown?.last || '') && shown?.log === 'create_document',
      `badge ${badge}; ${JSON.stringify(shown)}`);

    // Other machines too, on a port the system gives the check rather than the usual one.
    await js(`window.rutbaOffice.ai.setReach({ reach: 'local', port: 0 }).then(() => 1)`);
    await js(`document.querySelector('.ai-reach input[value="remote"]')?.click(), 1`);
    const listening = await until(async () => (await js(`window.rutbaOffice.ai.state()`)).remote?.listening || null, 'the tools listening', 8000).then(() => true, () => false);
    const opened = listening ? await js(`window.rutbaOffice.ai.state()`) : null;
    const shownRemote = await js(`({ urls: [...document.querySelectorAll('.ai-urls span')].map((n) => n.textContent), key: document.querySelector('.ai-key')?.textContent || '', warn: document.querySelector('.ai-warn')?.textContent || '' })`);
    const url = `http://127.0.0.1:${opened?.remote?.port}/mcp`;
    const post = (body, headers = {}) => fetch(url, { method: 'POST', headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream', ...headers }, body: JSON.stringify(body) })
      .then(async (r) => ({ status: r.status, session: r.headers.get('mcp-session-id'), body: await r.json().catch(() => null) }), (err) => ({ status: 0, error: err.cause?.code || err.message }));
    const initBody = { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'Network client', version: '2.0' } } };
    const keyless = await post(initBody);
    const fromPage = await post(initBody, { authorization: `Bearer ${opened?.remote?.key}`, origin: 'https://example.com' });
    check('ai tools: other machines too listens with a key the window keeps hidden, says the connection is not encrypted, and refuses a call with no key or from a web page',
      Boolean(opened) && shownRemote.urls.some((u) => /:\d+\/mcp$/.test(u)) && /^\u2022+$/.test(shownRemote.key) && /not encrypted/.test(shownRemote.warn) && keyless.status === 401 && fromPage.status === 403,
      JSON.stringify({ port: opened?.remote?.port, shownRemote, keyless: keyless.status, fromPage: fromPage.status }));

    const auth = { authorization: `Bearer ${opened?.remote?.key}` };
    const netInit = await post(initBody, auth);
    // The same tools inside Rutba Office itself: a sheet of small copies, made away from the windows.
    const netSheet = await post({ jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'make_contact_sheet', arguments: { pictures: ['check-photo.jpg', 'check-photo-small.jpg'], to: 'check-sheet.pdf' } } }, { ...auth, 'mcp-session-id': netInit.session });
    const sheetFile = path.join(folder, 'check-sheet.pdf');
    check('ai tools: asked over the network, Rutba Office itself lays two pictures out as a sheet in a new PDF',
      netSheet.status === 200 && !netSheet.body?.result?.isError && /2 pictures on 1 page/.test(netSheet.body?.result?.content?.[0]?.text || '') && fs.existsSync(sheetFile) && fs.readFileSync(sheetFile).subarray(0, 5).toString('latin1') === '%PDF-',
      JSON.stringify({ status: netSheet.status, text: (netSheet.body?.result?.content?.[0]?.text || JSON.stringify(netSheet.body)).slice(0, 240) }));
    const netCall = await post({ jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'list_folders', arguments: {} } }, { ...auth, 'mcp-session-id': netInit.session });
    await wait(300);
    const listed = await js(`window.rutbaOffice.ai.state().then((s) => ({ conn: s.connections.find((c) => c.client === 'Network client') || null, log: s.log[0] || null }))`);
    check('ai tools: with the key an AI app on the network is answered, listed with its address, and its call logged with where it came from',
      netInit.status === 200 && netInit.body?.result?.serverInfo?.name === 'rutba-office' && Boolean(netInit.session) && netCall.status === 200 && (netCall.body?.result?.content?.[0]?.text || '').includes(folder)
        && listed.conn?.where === '127.0.0.1' && listed.log?.tool === 'list_folders' && listed.log?.where === '127.0.0.1',
      JSON.stringify({ init: netInit.status, call: netCall.status, text: netCall.body?.result?.content?.[0]?.text?.slice(0, 80), listed }));

    // A new key: the old one is refused at once.
    const oldKey = opened?.remote?.key;
    await js(`document.querySelector('.ai-key-new')?.click(), 1`);
    const fresh = await until(async () => { const st = await js(`window.rutbaOffice.ai.state()`); return (st.remote?.key && st.remote.key !== oldKey && st.remote.listening) || null; }, 'a new key', 6000).then(() => true, () => false);
    const renewed = fresh ? await js(`window.rutbaOffice.ai.state()`) : null;
    const portNow = renewed?.remote?.port;
    // At the port it listens on now: the check's is given by the system each time it starts.
    const oldRefused = await fetch(`http://127.0.0.1:${portNow}/mcp`, { method: 'POST', headers: { 'content-type': 'application/json', authorization: `Bearer ${oldKey}` }, body: JSON.stringify(initBody) }).then((r) => r.status, () => 0);
    // This computer only: nothing listens.
    await js(`document.querySelector('.ai-reach input[value="local"]')?.click(), 1`);
    await until(async () => (await js(`window.rutbaOffice.ai.state()`)).reach === 'local' || null, 'this computer only', 5000).catch(() => {});
    // The setting is written before the listener is stopped: asking for the same again answers once that is done.
    await js(`window.rutbaOffice.ai.setReach({ reach: 'local' }).then(() => 1)`).catch(() => {});
    // On a connection of its own: fetch would reuse the one the old key was refused on, and the
    // server closing every connection as it stops resets that one (ECONNRESET), which says nothing
    // about whether anything still listens (the 2.25.1 gate, 13 Nov 2026).
    const closed = !portNow ? 'no port' : await new Promise((resolve) => {
      const sock = net.connect({ port: portNow, host: '127.0.0.1' });
      sock.once('connect', () => { sock.destroy(); resolve('listening'); });
      sock.once('error', (err) => resolve(err.code));
    });
    check('ai tools: a new key shuts the old one out, and with this computer only nothing listens on the network',
      Boolean(renewed) && oldRefused === 401 && closed === 'ECONNREFUSED',
      JSON.stringify({ renewed: Boolean(renewed), oldRefused, closed }));

    // Off: the next call is refused, and the badge goes.
    await js(`document.querySelector('.ai-mode input[value="off"]')?.click(), 1`);
    await until(() => js(`window.rutbaOffice.ai.state().then((s) => s.mode === 'off')`), 'the tools off', 5000).catch(() => {});
    const refused = await ask('tools/call', { name: 'list_folders', arguments: {} });
    const badgeGone = await until(async () => !(await js(`Boolean(document.querySelector('.ai-badge'))`)) || null, 'the badge to go', 8000).then(() => true).catch(() => false);
    check('ai tools: turned off, the next call is refused with how to turn them on, and the badge goes',
      refused?.result?.isError === true && /AI tools are off/.test(refused?.result?.content?.[0]?.text || '') && badgeGone,
      `${JSON.stringify(refused?.result?.content?.[0]?.text || refused).slice(0, 160)}; badge gone ${badgeGone}`);

    child.stdin.end();
    await new Promise((r) => { child.once('exit', r); setTimeout(r, 5000); });
    child = null;
    // The list is asked until the app is off it, with a limit: on a busy computer the news that a
    // process has ended can take longer than any fixed pause.
    const listedNow = async () => (await js(`window.rutbaOffice.ai.state()`)).connections?.length ?? -1;
    await until(async () => (await listedNow()) === 0 || null, 'the app to leave the list', 5000).catch(() => {});
    const left = await listedNow();
    check('ai tools: an AI app that goes is no longer listed as connected', left === 0, `${left} listed`);

    // Disconnect and Clear all, in the window: two apps on this computer and one on the network. A
    // label the installed English pack does not word yet is shown as its key's name, its tip as the key.
    await js(`document.querySelector('.ai-mode input[value="always"]')?.click(), 1`);
    await until(async () => (await js(`window.rutbaOffice.ai.state()`)).mode === 'always' || null, 'the tools on again', 8000).catch(() => {});
    await js(`document.querySelector('.ai-reach input[value="remote"]')?.click(), 1`);
    await until(async () => (await js(`window.rutbaOffice.ai.state()`)).remote?.listening || null, 'listening again', 8000).catch(() => {});
    const again = await js(`window.rutbaOffice.ai.state()`);
    const join = async (name) => {
      const c = spawn(command, args, { stdio: ['pipe', 'pipe', 'pipe'], env: { ...process.env, ...env } });
      more.push(c);
      c.gone = false;
      c.once('exit', () => { c.gone = true; });
      c.stderr.resume();
      const answered = new Promise((resolve) => { c.stdout.once('data', () => resolve(true)); c.once('exit', () => resolve(false)); setTimeout(() => resolve(false), 30000); });
      c.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name, version: '1.0' } } })}\n`);
      await answered;
      return c;
    };
    const one = await join('First app');
    const two = await join('Second app');
    const netUrl = `http://127.0.0.1:${again?.remote?.port}/mcp`;
    const netPost = (body, headers = {}) => fetch(netUrl, { method: 'POST', headers: { 'content-type': 'application/json', authorization: `Bearer ${again?.remote?.key}`, ...headers }, body: JSON.stringify(body) })
      .then(async (r) => ({ status: r.status, session: r.headers.get('mcp-session-id'), body: await r.json().catch(() => null) }), (err) => ({ status: 0, error: err.cause?.code || err.message }));
    const net1 = await netPost(initBody);
    const readList = () => js(`(() => ({ rows: [...document.querySelectorAll('.ai-connections li')].map((li) => ({ who: li.querySelector('.ai-conn-who')?.textContent, end: li.querySelector('.ai-conn-end')?.textContent || '', tip: li.querySelector('.ai-conn-end')?.getAttribute('data-tip') || '' })), all: document.querySelector('.ai-conn-clear')?.textContent || '' }))()`);
    const names = (l) => (l?.rows || []).map((r) => r.who).sort().join(', ');
    const listIs = (want) => until(async () => names(await readList()) === want || null, `the list to be ${want || 'empty'}`, 20000).then(() => true, () => false);
    const all3 = await listIs('First app 1.0, Network client 2.0, Second app 1.0');
    const list = await readList();
    check('ai tools: the list has each app with Disconnect, which says it may connect again while the tools are on, and Clear all under it',
      all3 && list.rows.every((r) => /^disconnect$/i.test(r.end) && /may connect again|^ai-tools-dialog\.end-connection-app$/.test(r.tip)) && list.all === 'Clear all',
      JSON.stringify({ listening: again.remote?.listening, net: net1.status, ...list }));

    // Disconnect ends that one only: its program stops, the others stay.
    const press = (who) => js(`(() => { const li = [...document.querySelectorAll('.ai-connections li')].find((n) => n.querySelector('.ai-conn-who')?.textContent === ${JSON.stringify(who)}); li?.querySelector('.ai-conn-end')?.click(); return Boolean(li); })()`);
    await press('First app 1.0');
    const oneGone = await until(async () => one.gone || null, 'the first app stopped', 20000).then(() => true, () => false);
    const two1 = await listIs('Network client 2.0, Second app 1.0');
    await press('Network client 2.0');
    const netGone = await listIs('Second app 1.0');
    const netAfter = await netPost({ jsonrpc: '2.0', id: 2, method: 'ping' }, { 'mcp-session-id': net1.session });
    check('ai tools: Disconnect stops that app’s tools’ process or ends its network session, and the others stay connected',
      oneGone && two1 && netGone && !two.gone && netAfter.status === 404,
      JSON.stringify({ oneGone, two1, netGone, twoGone: two.gone, netAfter: netAfter.status, list: names(await readList()) }));

    const net2 = await netPost(initBody);
    await listIs('Network client 2.0, Second app 1.0');
    await js(`document.querySelector('.ai-conn-clear')?.click(), 1`);
    const twoGone = await until(async () => two.gone || null, 'the second app stopped', 20000).then(() => true, () => false);
    const empty = await listIs('');
    const net2After = await netPost({ jsonrpc: '2.0', id: 3, method: 'ping' }, { 'mcp-session-id': net2.session });
    const badgeLeft = await until(async () => (await js(`document.querySelector('.ai-badge')?.dataset.connections || '0'`)) === '0' || null, 'the badge to count none', 12000).then(() => true, () => false);
    check('ai tools: Clear all ends every connection, and the badge counts none',
      twoGone && empty && net2After.status === 404 && badgeLeft,
      JSON.stringify({ twoGone, empty, net2After: net2After.status, badgeLeft, list: names(await readList()) }));
    await js(`document.querySelector('.ai-mode input[value="off"]')?.click(), 1`);
    await js(`document.querySelector('.ai-reach input[value="local"]')?.click(), 1`);
    await until(async () => { const st = await js(`window.rutbaOffice.ai.state()`); return (st.mode === 'off' && st.reach === 'local') || null; }, 'off again', 6000).catch(() => {});

    const complaints = await errorsIn(win);
    check('ai tools: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('ai tools: the pass ran', false, err.stack || err.message);
  } finally {
    if (child) child.kill();
    for (const c of more) c.kill();
  }
}
