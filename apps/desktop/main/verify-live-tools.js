// Live Broadcast's AI tools (live_*): an AI app, played as in
// verify-ai-reach.js (Rutba Office's own program run as Node, spoken to on
// standard input and output), against the real Live Broadcast window. Off, it
// is refused; set to Read only, it reads the scenes, sources, sound and saved
// streams and changes nothing; set to Read and prepare, it makes, renames and
// orders a scene, adds a source and ticks a stream. A person then presses Go
// live, to a server on this computer (verify-broadcast-live.js's ingest): the
// tools say it is on air and every change is refused. Two streams are saved
// with marked keys and marked addresses, and neither is in any answer or in
// the log. The setup and the streams are as they were afterwards. Run alone
// with RUTBA_VERIFY_ONLY=live-tools.

import fs from 'node:fs';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { BrowserWindow } from 'electron';
import { buildDocx } from '@rutba/ooxml/build';
import { addItem, emptyStack } from '@rutba/studio/stack';
import { withScreenStandIn } from './verify-recorder.js';
import { seedSetup, restoreSetup, readSetup, CHECK_SOUNDS } from './verify-studio-seed.js';
import { letGoOfStudioWindows } from './verify-let-go.js';
import { startIngest } from './verify-broadcast-live.js';

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args the run's scratch folder
 */
export function verifyLiveTools(h, args) {
  return withScreenStandIn(() => liveToolChecks(h, args));
}

async function liveToolChecks(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const folder = path.join(dir, 'live-tools-recordings');
  const KEYS = ['marked-key-Aq41x', 'marked-key-Bz88k'];
  const PATH_MARK = 'marked-path-77';
  let ingest = null;
  let child = null;
  let js = null;
  let kept = null;
  let win = null;
  try {
    // A window an earlier check left holds what it read then.
    for (const w of BrowserWindow.getAllWindows()) if (!w.isDestroyed() && /app=broadcast\b/.test(w.webContents.getURL())) w.destroy();
    fs.mkdirSync(folder, { recursive: true });
    ingest = await startIngest();
    const docs = ['live-tools-shown', 'live-tools-spare'].map((name) => path.join(dir, `${name}.docx`));
    for (const file of docs) {
      fs.writeFileSync(file, buildDocx({ styles: true, paragraphs: [{ text: 'Read by the Live tools check.' }] }));
      await open('word', file);
    }
    win = await open('broadcast');
    js = (code) => win.webContents.executeJavaScript(code);
    for (const d of await js(`window.rutbaOffice.live.destinations()`)) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`);
    const sources = () => js(`window.rutbaOffice.capture.sources()`);
    await until(async () => (await sources()).filter((x) => x.name.includes('live-tools-')).length >= 2, 'the fixture windows to be there', 10000).catch(() => {});
    const shown = (await sources()).find((x) => x.name.includes('live-tools-shown'));
    let stack = { ...emptyStack(), sounds: CHECK_SOUNDS() };
    stack = addItem(stack, { kind: 'window', ref: shown.id, name: shown.name, on: true }).stack;
    kept = await seedSetup(js, { app: 'broadcast', stack, studio: { size: 720, fps: 30, countdown: 0, folder, liveCopy: false, minimise: false } });
    for (const [i, key] of KEYS.entries()) {
      await js(`window.rutbaOffice.live.saveDestination(${JSON.stringify({ platform: 'custom', url: `rtmp://127.0.0.1:${ingest.port}/${PATH_MARK}`, key, name: `Stream ${'AB'[i]}`, on: false })})`);
    }
    await win.webContents.reload();
    await until(() => js(`Boolean(document.querySelector('.st-canvas')) && Boolean(document.querySelector('.st-livebar'))`), 'the Live Broadcast window', 10000);
    await until(() => js(`document.querySelector('.st-canvas')?.dataset.layers === 'window'`), 'the fixture window in the frame', 25000).catch(() => {});
    const listedOff = await js(`window.rutbaOffice.ai.things().then((r) => r.things.find((x) => x.kind === 'live') || null)`);
    // The tools go on once a folder is chosen for them.
    const given = path.join(dir, 'For the live tools check');
    fs.mkdirSync(given, { recursive: true });
    await js(`window.rutbaOffice.ai.addFolder({ path: ${JSON.stringify(given)} }).then(() => window.rutbaOffice.ai.setMode({ mode: 'always' })).then(() => 1)`);

    // An AI app, as AI Tools says to start one.
    const { command, args, env } = (await js(`window.rutbaOffice.ai.state()`)).connect;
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
      const timer = setTimeout(() => resolve(null), 90000);
      waiting.set(my, (m) => { clearTimeout(timer); resolve(m); });
      child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id: my, method, params })}\n`);
    });
    const answers = [];
    const textOf = (m) => m?.result?.content?.map((c) => c.text).join('\n') || JSON.stringify(m?.error || m);
    const tool = async (name, a = {}) => {
      const m = await ask('tools/call', { name, arguments: a });
      answers.push(textOf(m));
      return { text: textOf(m), refused: !m || Boolean(m.error) || Boolean(m.result?.isError) };
    };
    await ask('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'Live tools check', version: '1.0' } });
    const offered = ((await ask('tools/list', {}))?.result?.tools || []).map((t) => t.name).filter((n) => n.startsWith('live_'));

    const off = await tool('live_state');
    check('live tools: Live Broadcast is Off for the AI tools until chosen, a call then is refused with where its setting is, and no tool goes live or ends a broadcast',
      listedOff?.step === 'off' && listedOff.steps.join() === 'off,read,prepare' && offered.length === 7 && !offered.some((n) => /go|start|stop|end/i.test(n.replace('live_', '')))
        && off.refused && /set to Off.*AI Tools, under Live Broadcast/.test(off.text),
      JSON.stringify({ listedOff, offered, off: off.text }));

    // Read only: everything read, nothing changed.
    await js(`window.rutbaOffice.ai.setStep({ kind: 'live', id: 'live', step: 'read' }).then(() => 1)`);
    const read = await tool('live_state');
    const notYet = await tool('live_make_scene', { name: 'Tools scene' });
    check('live tools: set to read, an AI app is told that it is open and not on air, its scenes, the window in the frame, the sounds and the two streams by name, and may change nothing',
      !read.refused && /^Live Broadcast\topen\non air\tno\n/.test(read.text) && /live-tools-shown/.test(read.text) && /Stream A\tcustom\twide\tnot ticked/.test(read.text) && /Stream B/.test(read.text) && /sounds \(name, level out of 100\)\n(?!none)/.test(read.text)
        && notYet.refused && /set to Read only/i.test(notYet.text),
      JSON.stringify({ read: read.text, notYet: notYet.text }).slice(0, 900));

    // Read and prepare, off air.
    await js(`window.rutbaOffice.ai.setStep({ kind: 'live', id: 'live', step: 'prepare' }).then(() => 1)`);
    const made = await tool('live_make_scene', { name: 'Tools scene' });
    const twice = await tool('live_make_scene', { name: 'tools scene' });
    const renamed = await tool('live_rename_scene', { scene: 'Tools scene', name: 'Tools scene two' });
    const moved = await tool('live_order_scene', { scene: 'Tools scene two', position: 1 });
    const fixed = await tool('live_rename_scene', { scene: 'Back soon', name: 'Mine now' });
    let after = null;
    await until(async () => { after = (await readSetup(js))?.stack; return after?.scenes?.[0]?.name === 'Tools scene two'; }, 'the scene kept', 8000).catch(() => {});
    check('live tools: a scene is made from the frame, renamed and put first, and kept in the setup; a second of the same name and a change to one of Office\'s own are refused',
      !made.refused && twice.refused && !renamed.refused && !moved.refused && /1 Tools scene two/.test(moved.text) && fixed.refused && /Office's own/.test(fixed.text) && after?.scenes?.[0]?.name === 'Tools scene two',
      JSON.stringify({ made: made.text, twice: twice.text, renamed: renamed.text, moved: moved.text, fixed: fixed.text, kept: (after?.scenes || []).map((s) => s.name) }).slice(0, 900));

    const list = await tool('live_sources');
    const row = list.text.split('\n').find((l) => l.includes('live-tools-spare'));
    const added = row ? await tool('live_add_source', { source: row.split('\t')[0] }) : null;
    const withIt = await tool('live_state');
    check('live tools: the windows not yet in Live Broadcast are listed, and the one named is added to it',
      Boolean(row) && !list.text.includes('live-tools-shown') && added && !added.refused && /live-tools-spare/.test(withIt.text),
      JSON.stringify({ list: list.text, added: added?.text, state: withIt.text }).slice(0, 900));

    const chosen = await tool('live_choose_streams', { streams: ['Stream A'] });
    const ticked = await ok(until(() => js(`(() => { const t = [...document.querySelectorAll('.lv-tile[data-id]')].filter((n) => n.dataset.state === 'on'); return t.length === 1; })()`), 'one stream ticked', 8000));
    const go = await js(`({ disabled: document.querySelector('.lv-go')?.disabled, note: document.querySelector('.lv-note')?.textContent })`);
    check('live tools: a stream is ticked by its name, the bar shows it, and nothing has gone live',
      !chosen.refused && ticked && go.disabled === false && ingest.seen.connections.length === 0,
      JSON.stringify({ chosen: chosen.text, ticked, go, connections: ingest.seen.connections.length }));

    // A person presses Go live: from then on the tools only read.
    await js(`document.querySelector('.lv-go')?.click(), 1`);
    const went = await ok(until(() => js(`Boolean(document.querySelector('.lv-end'))`), 'on air', 30000));
    await until(() => (ingest.seen.connections[0]?.video.length || 0) > 10, 'frames at the ingest', 60000).catch(() => {});
    const onAir = await tool('live_state');
    const tries = [
      await tool('live_make_scene', { name: 'On air scene' }),
      await tool('live_rename_scene', { scene: 'Tools scene two', name: 'Changed on air' }),
      await tool('live_order_scene', { scene: 'Tools scene two', position: 2 }),
      await tool('live_add_source', { source: 'live-tools-spare' }),
      await tool('live_choose_streams', { streams: ['Stream B'] }),
    ];
    const stillOne = ingest.seen.connections.length === 1 && ingest.seen.connections[0].key === KEYS[0];
    check('live tools: on air, the tools read that it is on air, the stream\'s state and its speed, and every change is refused saying why',
      went && /on air\tyes/.test(onAir.text) && /Stream A\tcustom\twide\tticked\tlive/.test(onAir.text) && /speed, wide\t\d+ of \d+ kbps/.test(onAir.text) && tries.every((t) => t.refused && /on air/.test(t.text)) && stillOne,
      JSON.stringify({ went, onAir: onAir.text, tries: tries.map((t) => t.text), stillOne }).slice(0, 900));

    await js(`document.querySelector('.lv-end')?.click(), 1`);
    await ok(until(() => js(`Boolean(document.querySelector('.lv-ask .lv-end-now'))`), 'the question', 8000));
    await js(`document.querySelector('.lv-ask .lv-end-now')?.click(), 1`);
    await ok(until(() => js(`Boolean(document.querySelector('.lv-go')) && !document.querySelector('.lv-end')`), 'ended', 15000));

    const log = await js(`window.rutbaOffice.ai.state().then((s) => s.log.slice(0, 40))`);
    const said = `${answers.join('\n')}\n${JSON.stringify(log)}`;
    const leaked = [...KEYS, PATH_MARK, 'rtmp:', '127.0.0.1'].filter((mark) => said.includes(mark));
    check('live tools: no stream key and no server address is in any answer or in the log, which names each tool, Live Broadcast and the step',
      answers.length >= 14 && leaked.length === 0 && ['live_make_scene', 'live_choose_streams'].every((n) => log.some((e) => e.tool === n && e.thing === 'Live Broadcast' && e.step === 'prepare' && e.ok)),
      JSON.stringify({ leaked, answers: answers.length, log: log.slice(0, 4) }).slice(0, 900));

    const complaints = await errorsIn(win);
    check('live tools: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');

    for (const d of await js(`window.rutbaOffice.live.destinations()`)) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`);
  } catch (err) {
    check('live tools: the pass ran', false, err.stack || err.message);
  } finally {
    if (child) {
      child.stdin.end();
      await new Promise((r) => { child.once('exit', r); setTimeout(r, 5000); });
    }
    // As it found them: Live Broadcast Off for the tools, the tools off, the setup put back.
    if (js && win && !win.isDestroyed()) {
      await js(`window.rutbaOffice.ai.setStep({ kind: 'live', id: 'live', step: 'off' }).then(() => window.rutbaOffice.ai.setMode({ mode: 'off' })).then(() => window.rutbaOffice.ai.removeFolder({ path: ${JSON.stringify(path.join(dir, 'For the live tools check'))} })).then(() => 1, () => 1)`).catch(() => {});
      if (kept) await restoreSetup(js, kept).catch(() => {});
    }
    ingest?.server.close();
    for (const s of ingest?.seen.sockets || []) s.destroy();
    letGoOfStudioWindows();
  }
}
