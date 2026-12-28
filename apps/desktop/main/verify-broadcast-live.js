// Live Broadcast → Go Live (owner, 2026-10-19: "stream videos live on youtube and
// facebook etc").
//
// A server on this computer answers as a platform's ingest does (the
// handshake, connect, createStream, publish) and keeps what it is sent. The
// check adds it as a destination in Go Live's box with a test key, adds a
// YouTube destination with no key (left out, and said so), and goes live on
// a Documents window this check opens (shown from the list on the right and
// recorded as the stand-in screen, withScreenStandIn), with the stand-in
// camera and microphone, with the icons on top of the Live panel choosing where
// it goes: the second stream started mid-broadcast, the first stopped while the
// second goes on, and every icon off with the broadcast still open. Take Picture
// still takes one. The ingest is given the metadata, the H.264 and AAC
// configurations and a key frame first, then frames on a steady clock, and
// the copy is recorded on disk at the same time. The connection is cut: the
// destination says it is reconnecting, comes back, and is given the
// configurations again before more frames. End broadcast asks, unpublishes and keeps
// the copy. The key is never handed back to the window, only its last four
// characters. Nothing leaves this computer's loopback.
// Run alone with RUTBA_VERIFY_ONLY=broadcast-live.

import { app } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import net from 'node:net';
import crypto from 'node:crypto';
import { buildDocx } from '@rutba/ooxml/build';
import { probeMedia } from '@rutba/media/probe';
import { ChunkReader, chunkMessage, encodeAmf0, decodeAmf0 } from '@rutba/stream';
import { RtmpPublisher } from '@rutba/stream/rtmp';
import { addItem, emptyStack } from '@rutba/studio/stack';
import { LIVE_LOG } from './live-notes.js';
import { withScreenStandIn } from './verify-recorder.js';
import { GIVE_NOTHING, RECORDING_SAYS, PRESS_AGAIN } from './verify-recorder-app.js';
import { seedSetup, restoreSetup, pictureFirst, FIRST_SCREEN, allWorded, PANEL, IN_PANEL, IN_MORE, CLOSE_MORE, SETUP_OPEN } from './verify-studio-seed.js';
import { drawnAs } from './verify-keys.js';
import { letGoOfStudioWindows } from './verify-let-go.js';

/** A local ingest: answers a publisher as YouTube's does, and keeps what each connection sent. */
export function startIngest() {
  const seen = { connections: [], sockets: new Set(), shut: false }; // shut: hangs up on whoever calls
  const server = net.createServer((sock) => {
    if (seen.shut) { sock.on('error', () => {}); sock.destroy(); return; }
    const conn = { key: null, data: [], video: [], audio: [], commands: [], closedAt: 0, sock };
    seen.connections.push(conn);
    seen.sockets.add(sock);
    sock.on('close', () => { seen.sockets.delete(sock); conn.closedAt = Date.now(); });
    sock.on('error', () => {});
    let stage = 'c0c1';
    let buf = Buffer.alloc(0);
    const reader = new ChunkReader();
    const send = (csid, type, body, streamId = 0) => sock.write(chunkMessage({ csid, type, body, streamId, chunkSize: 128 }));
    sock.on('data', (d) => {
      buf = Buffer.concat([buf, d]);
      if (stage === 'c0c1') {
        if (buf.length < 1537) return;
        sock.write(Buffer.concat([Buffer.from([3]), crypto.randomBytes(1536), buf.subarray(1, 1537)]));
        buf = buf.subarray(1537);
        stage = 'c2';
      }
      if (stage === 'c2') {
        if (buf.length < 1536) return;
        buf = buf.subarray(1536);
        stage = 'chunks';
      }
      if (stage !== 'chunks' || !buf.length) return;
      const messages = reader.push(buf);
      buf = Buffer.alloc(0);
      for (const m of messages) {
        if (m.type === 20) {
          const [name, txn, , ...rest] = decodeAmf0(m.body);
          conn.commands.push(name);
          if (name === 'connect') send(3, 20, encodeAmf0('_result', txn, null, { code: 'NetConnection.Connect.Success' }));
          else if (name === 'createStream') send(3, 20, encodeAmf0('_result', txn, null, 1));
          else if (name === 'publish') { conn.key = rest[0]; conn.publishedAt = Date.now(); send(5, 20, encodeAmf0('onStatus', 0, null, { level: 'status', code: 'NetStream.Publish.Start' }), 1); }
        } else if (m.type === 18) conn.data.push(decodeAmf0(m.body));
        else if (m.type === 9) {
          const kind = m.body[1] === 0 ? 'config' : (m.body[0] >> 4) === 1 ? 'key' : 'inter';
          // Whether the bytes are what a decoder takes: an avcC record (version 1, a profile), or NAL units whose lengths add up exactly.
          let sound = false;
          if (kind === 'config') sound = m.body[5] === 1 && [66, 77, 100].includes(m.body[6]);
          else { let at = 5; let units = 0; while (at + 4 <= m.body.length) { const n = m.body.readUInt32BE(at); at += 4 + n; units += 1; } sound = at === m.body.length && units > 0; }
          conn.video.push({ ts: m.timestamp, kind, size: m.body.length, sound, at: Date.now(), avcc: kind === 'config' ? Buffer.from(m.body) : null });
        } else if (m.type === 8) conn.audio.push({ ts: m.timestamp, size: m.body.length, kind: m.body[1] === 0 ? 'config' : 'frame', sound: m.body[0] === 0xaf && (m.body[1] !== 0 || (m.body[2] >> 3) === 2), sum: sumOf(m.body.subarray(2)) });
      }
    });
  });
  return new Promise((resolve) => server.listen(0, '127.0.0.1', () => resolve({ server, port: server.address().port, seen, cut: () => { for (const s of seen.sockets) s.destroy(); } })));
}

/** A piece of sound by its bytes, the same sum in the page and here, to know it again at the ingest. */
const sumOf = (bytes) => { let n = bytes.length; for (const b of bytes) n = (Math.imul(n, 31) + b) >>> 0; return n; };

/**
 * Put in the page before Go live: writes down what goes in and out of the
 * page's own encoders, and changes nothing. The sound that goes in has the
 * track's stamp, which says when it was heard; a picture says where the
 * picture's clock starts.
 */
const NOTE_SOUND = `(() => {
  const sumOf = ${sumOf};
  const seen = window.__heard = { t0: Infinity, took: [], made: [] };
  const Sound = window.AudioEncoder;
  window.AudioEncoder = class extends Sound {
    constructor(init) {
      super({ ...init, output: (chunk, meta) => {
        const bytes = new Uint8Array(chunk.byteLength);
        chunk.copyTo(bytes);
        seen.made.push({ counted: chunk.timestamp / 1000, sum: sumOf(bytes) });
        init.output(chunk, meta);
      } });
    }
    encode(data) {
      seen.took.push({ stamp: data.timestamp / 1000, length: (data.numberOfFrames * 1000) / data.sampleRate, now: performance.now() });
      super.encode(data);
    }
  };
  const Pictures = window.VideoEncoder;
  window.VideoEncoder = class extends Pictures {
    encode(frame, how) {
      seen.t0 = Math.min(seen.t0, performance.now() - frame.timestamp / 1000);
      super.encode(frame, how);
    }
  };
  return 1;
})()`;

/**
 * For each piece of sound that arrived: when it was heard on the picture's
 * clock, how far the stamp it left with is from that, and how far the
 * encoder's own count would have been. Pieces are known by their bytes; one
 * the stream did not send is passed over. When a piece arrived is not looked
 * at here: that says how busy the computer is, not whether the sound is right.
 */
function heardBeside({ t0, took, made }, arrived) {
  const base = took.reduce((n, x) => Math.min(n, x.now - x.stamp), Infinity) - t0;
  const starts = [];
  let taken = 0;
  for (const x of took) { starts.push(taken); taken += x.length; }
  const first = took[0]?.stamp ?? 0;
  const frames = arrived.filter((x) => x.kind === 'frame');
  // Six the same in a row, or all that are left: quiet pieces can have the same bytes as one another.
  const fits = (i, k) => { for (let n = 0; n < 6 && i + n < frames.length; n += 1) if (made[k + n]?.sum !== frames[i + n].sum) return false; return true; };
  const out = [];
  let k = 0;
  let unknown = 0;
  let j = 0;
  for (let i = 0; i < frames.length; i += 1) {
    let at = made[k]?.sum === frames[i].sum && i > 0 ? k : -1;
    for (let n = k; at < 0 && n < made.length; n += 1) if (fits(i, n)) at = n;
    if (at < 0) { unknown += 1; continue; }
    k = at + 1;
    const counted = made[at].counted - first;
    while (j + 1 < took.length && starts[j + 1] <= counted + 0.5) j += 1;
    const heard = took[j].stamp + (counted - starts[j]) + base;
    out.push({ heard, off: frames[i].ts - heard, byCount: counted + first + base - heard });
  }
  return { pieces: out, unknown };
}
const farthest = (list) => Math.round(list.reduce((n, x) => Math.max(n, Math.abs(x)), 0));

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args the run's scratch folder
 */
export function verifyBroadcastLive(h, args) {
  return withScreenStandIn(() => liveChecks(h, args));
}

async function liveChecks(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const folder = path.join(dir, 'live-recordings');
  const docFile = path.join(dir, 'live-fixture.docx');
  let ingest = null;
  let js = null;
  let kept = null;
  try {
    fs.mkdirSync(folder, { recursive: true });
    ingest = await startIngest();
    fs.writeFileSync(docFile, buildDocx({ styles: true, paragraphs: [{ text: 'Streamed by the Go Live check.' }] }));
    await open('word', docFile);
    const win = await open('broadcast');
    js = (code) => win.webContents.executeJavaScript(code);
    for (const d of await js(`window.rutbaOffice.live.destinations()`)) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`);
    await until(() => js(`window.rutbaOffice.capture.sources().then((l) => l.some((x) => x.name.includes('live-fixture')))`), 'the fixture window to be there', 10000).catch(() => {});
    const source = (await js(`window.rutbaOffice.capture.sources()`)).find((x) => x.name.includes('live-fixture'));
    let stack = { ...emptyStack(), sounds: [{ id: 'mic-1', kind: 'mic', ref: '', name: '', live: true, muted: false, gain: 1 }, { id: 'system-1', kind: 'system', ref: '', name: '', live: false, muted: false, gain: 1 }] };
    stack = addItem(stack, { kind: 'window', ref: source.id, name: source.name, on: false }).stack;
    stack = addItem(stack, { kind: 'camera', ref: '', name: '', on: false, shape: 'circle' }).stack;
    kept = await seedSetup(js, { app: 'broadcast', stack, studio: { size: 720, fps: 30, countdown: 0, folder, liveCopy: true, minimise: false, shot: 'program', shotTimer: 0 } });
    await win.webContents.reload();
    // With no stream it asks where to go live, and three presses are a stream that is on (S59): the platform, Paste, Save.
    // The key is put in its field here: Paste reads the clipboard, which belongs to the person at this computer.
    await until(() => js(`Boolean(document.querySelector('.lv-where-pt[data-platform="youtube"]')) && Boolean(document.querySelector('.st-livebar .lv-bar'))`), 'the question where to go live', 15000).catch(() => {});
    const askedFirst = await js(`({ platforms: document.querySelectorAll('.lv-where-pt').length, scenes: document.querySelectorAll('.st-scene').length, controls: ${FIRST_SCREEN} })`);
    await js(`document.querySelector('.lv-where-pt[data-platform="youtube"]')?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('.lv-form .lv-paste'))`), 'the key asked for', 8000).catch(() => {});
    const keyOnly = await js(`({ at: document.activeElement?.className || '', platforms: document.querySelectorAll('.lv-form .lv-pt').length })`);
    await js(`(() => { const n = document.querySelector('.lv-form .lv-keyfield'); if (!n) return 0; Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(n, 'first-key-5T8w'); n.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`);
    await wait(200);
    await js(`document.querySelector('.lv-form .lv-save')?.click(), 1`);
    const firstOn = await ok(until(() => js(`document.querySelector('.lv-tile')?.dataset.state === 'on' && !document.querySelector('.lv-dialog') && !document.querySelector('.lv-where') && document.querySelector('.lv-go')?.disabled === false`), 'the first stream on', 8000));
    check('broadcast live: with no stream the window asks where to go live; the platform, its key and Save are three presses to a stream that is on, and Go live can be pressed',
      askedFirst.platforms === 10 && askedFirst.scenes === 0 && askedFirst.controls.length <= 16 && allWorded(askedFirst.controls) && keyOnly.platforms === 0 && /lv-keyfield/.test(keyOnly.at) && firstOn,
      JSON.stringify({ askedFirst, keyOnly, firstOn }));
    // The screen that stream leads to, as someone new has it: Show control is off for them, so it is put off for the count and on again after.
    const showControl = async (on) => {
      const pressed = await js(IN_MORE('.st-control input'));
      await ok(until(() => js(`Boolean(document.querySelector('.st-auto')) === ${on}`), 'Show control', 5000));
      await js(CLOSE_MORE);
      await ok(until(() => js(`!document.querySelector('.st-morebox')`), 'More put away', 5000));
      return pressed;
    };
    const putOff = await showControl(false);
    const newScreen = await js(`({ scenes: document.querySelectorAll('.st-scene').length, control: Boolean(document.querySelector('.st-auto')), controls: ${FIRST_SCREEN} })`);
    const putOn = await showControl(true);
    check('broadcast live: with its first stream on, Live Broadcast shows 16 controls or fewer, each with its words',
      newScreen.scenes > 0 && !newScreen.control && newScreen.controls.length > 4 && newScreen.controls.length <= 16 && allWorded(newScreen.controls),
      JSON.stringify({ count: newScreen.controls.length, newScreen, putOff, putOn }));
    for (const d of await js(`window.rutbaOffice.live.destinations()`)) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`);
    await win.webContents.reload();
    await until(() => js(`Boolean(document.querySelector('.st-livebar .lv-bar'))`), 'the Live Broadcast window', 10000);
    await pictureFirst(js, until);
    // The Screen and camera scene up: the fixture window and the camera.
    await until(() => js(`Boolean(document.querySelector('.st-scene[data-scene="screen-camera"]'))`), 'the scenes', 8000).catch(() => {});
    await js(`document.querySelector('.st-scene[data-scene="screen-camera"]')?.click(), 1`);
    await until(() => js(`document.querySelector('.st-canvas')?.dataset.layers === 'window camera'`), 'the program', 25000).catch(() => {});

    // Nothing set up: Go live cannot be pressed and says why. My streams opens a list; Add a stream is its own short screen.
    const capture = async (name) => {
      if (!process.env.RUTBA_VERIFY_CAPTURE) return;
      await wait(900);
      win.webContents.invalidate();
      await wait(700);
      fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, name), (await win.webContents.capturePage()).toPNG());
    };
    const setField = (sel, value) => js(`(() => { const n = document.querySelector(${JSON.stringify(sel)}); if (!n) return 'missing'; Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(n, ${JSON.stringify(value)}); n.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`);
    const click = (sel) => js(`(() => { const n = document.querySelector(${JSON.stringify(sel)}); if (!n) return 'no ' + ${JSON.stringify(sel)}; n.click(); return 1; })()`);
    const seen = (sel, what, ms = 8000) => ok(until(() => js(`Boolean(document.querySelector(${JSON.stringify(sel)}))`), what, ms));
    await seen('.lv-bar', 'the bar', 10000);
    const empty = await js(`(() => { const b = document.querySelector('.lv-go'); return { disabled: b?.disabled, tip: b?.title || b?.dataset.tip, note: document.querySelector('.lv-note')?.textContent, air: document.querySelector('.lv-air')?.textContent, oldButton: getComputedStyle(document.querySelector('.st-golive') || document.body).display === 'none' || !document.querySelector('.st-golive') }; })()`);
    check('broadcast live: with nothing on, Go live cannot be pressed and says "Turn on a stream to go live"',
      empty.disabled && empty.note === 'Turn on a stream to go live' && /Ready/.test(empty.air) && empty.oldButton, JSON.stringify(empty));

    const addStream = async ({ platform = null, url, key, name }) => {
      await click('.lv-add-stream');
      await seen('.lv-form', 'Add a stream');
      if (platform) { await click(`.lv-pt[data-platform="${platform}"]`); await wait(200); }
      if (url) await setField('.lv-form .lv-url', url);
      if (key) await setField('.lv-form .lv-keyfield', key);
      if (name) await setField('.lv-form .lv-name', name);
      await wait(200);
      const state = await js(`document.querySelector('.lv-form .lv-save')?.disabled`);
      await click('.lv-form .lv-save');
      await until(() => js(`Boolean(document.querySelector('.lv-mine')) && !document.querySelector('.lv-form')`), 'back at the list', 8000).catch(() => {});
      return state;
    };
    await click('.lv-cfg');
    const asked = await seen('.lv-mine', 'My streams');
    const url = `rtmp://127.0.0.1:${ingest.port}/live2`;
    await addStream({ platform: 'custom', url, key: 'check-key-7Q4z', name: 'Stream A' });
    await addStream({ platform: 'custom', url, key: 'second-key-9Z2x', name: 'Stream B' });
    await click('.lv-add-stream');
    await seen('.lv-form', 'Add a stream');
    await click('.lv-pt[data-platform="tiktok"]');
    await wait(200);
    const tallSuggested = await js(`document.querySelector('.lv-seg button[data-shape="tall"]')?.getAttribute('aria-checked') === 'true' && Boolean(document.querySelector('.lv-form .lv-url'))`);
    await capture('live-add-stream.png');
    await click('.lv-pt[data-platform="youtube"]');
    await wait(200);
    const noAddressAsked = await js(`!document.querySelector('.lv-form .lv-url') && Boolean(document.querySelector('.lv-more'))`);
    await click('.lv-form .lv-save');
    await until(() => js(`window.rutbaOffice.live.destinations().then((l) => l.some((d) => d.platform === 'youtube'))`), 'YouTube added', 5000).catch(() => {});
    await seen('.lv-mine .lv-dest[data-platform="youtube"] .lv-addkey', 'the Add key button');
    await capture('live-my-streams.png');
    const listed = await js(`window.rutbaOffice.live.destinations()`);
    const shown = await js(`document.querySelector('.lv-dialog')?.textContent || ''`);
    const a = listed.find((d) => d.name === 'Stream A');
    const b = listed.find((d) => d.name === 'Stream B');
    const tile = (d) => `.lv-tile[data-id="${d.id}"]`;
    const tileState = (d) => js(`document.querySelector(${JSON.stringify(tile(d))})?.dataset.state || ''`);
    // Which streams are on is the setup's, and the bar's tiles show it.
    const states = { a: a ? await tileState(a) : '', b: b ? await tileState(b) : '' };
    check('broadcast live: My streams is a list with no addresses or keys showing; each new stream is on from when it has a key, and its key shown only by its last four characters; the one with no key says so and offers Add key; Tall is suggested for TikTok, which asks for its address; YouTube keeps its address out of the way',
      asked && a?.hasKey && a.keyHint === '••••7Q4z' && states.a === 'on' && states.b === 'on' && !JSON.stringify(listed).includes('check-key') && !shown.includes('rtmp:') && !shown.includes('7Q4z') && /Needs a key/.test(shown) && listed.some((d) => d.platform === 'youtube' && !d.hasKey && /youtube\.com/.test(d.url)) && tallSuggested && noAddressAsked,
      JSON.stringify({ asked, tallSuggested, noAddressAsked, states, listed }));
    await click('.lv-done');
    await until(() => js(`!document.querySelector('.lv-mine')`), 'the list closed', 5000).catch(() => {});

    // Turned off during the broadcast: the question is answered.
    const turnOff = async (d) => { await click(`${tile(d)} .lv-tile-go`); await seen('.lv-pressed', 'the question'); await click('.lv-pressed .lv-off-now'); };
    const youtube = listed.find((d) => d.platform === 'youtube');
    await seen(tile(a), 'the icon');
    await click(`${tile(a)} .lv-tile-go`);
    const turnedOff = await ok(until(async () => (await tileState(a)) === 'off', 'A off', 4000));
    await click(`${tile(a)} .lv-tile-go`);
    const turnedOn = await ok(until(async () => (await tileState(a)) === 'on', 'A on', 4000));
    // B waits for its own part, below.
    await click(`${tile(b)} .lv-tile-go`);
    await until(async () => (await tileState(b)) === 'off', 'B off', 4000).catch(() => {});
    await click(`${tile(youtube)} .lv-tile-go`);
    const keyAsked = await seen('.lv-form .lv-keyfield', 'the key screen from the icon');
    await click('.lv-form .lv-cancel');
    await wait(200);
    await click('.lv-mine .lv-done');
    await until(() => js(`!document.querySelector('.lv-dialog')`), 'closed', 5000).catch(() => {});
    const ready = await js(`({ note: document.querySelector('.lv-note')?.textContent, go: document.querySelector('.lv-go')?.disabled, yt: document.querySelector(${JSON.stringify(tile(youtube))})?.dataset.state, word: document.querySelector(${JSON.stringify(tile(youtube))})?.textContent })`);
    await capture('live-bar-ready.png');
    check('broadcast live: an icon turns a stream off and on, Go live can then be pressed, and the bar says where it goes; the stream with no key says so quietly and its icon opens the key screen',
      turnedOff && turnedOn && keyAsked && ready.go === false && /Goes to 1/.test(ready.note) && ready.yt === 'nokey' && ready.word.includes(drawnAs('No key yet')),
      JSON.stringify({ turnedOff, turnedOn, keyAsked, ready }));

    // What the window says in words of the line, this computer and the sound (B196), beside no other: which it says it of.
    const says = () => js(`[...document.querySelectorAll('.lv-says [data-of]')].map((n) => ({ of: n.dataset.of, text: n.textContent }))`);
    const saysOf = (of, there = true, ms = 20000) => ok(until(async () => (await says()).some((x) => x.of === of) === there, `${of} ${there ? 'said' : 'no longer said'}`, ms));
    const NO_SOUND = drawnAs('The broadcast has no sound.');
    const quietBefore = !(await says()).some((x) => x.of === 'sound');
    await click('.st-mic-mute');
    const silentSaid = await saysOf('sound');
    const silentBefore = { quietBefore, silentSaid, words: await says(), canGo: await js(`document.querySelector('.lv-go')?.disabled === false`) };
    await capture('live-no-sound.png');
    await click('.st-mic-mute');
    const soundBefore = await saysOf('sound', false);
    check('broadcast live: with a stream on and every sound off, the window says before Go live that the broadcast has no sound, Go live can still be pressed, and the words go when a sound is on',
      quietBefore && silentSaid && silentBefore.words.some((x) => x.text === NO_SOUND) && silentBefore.canGo && soundBefore, JSON.stringify({ ...silentBefore, soundBefore }));

    // What the picture, its scene and the status line say of being on air: only what is true (B153).
    const airSays = () => js(`({ label: document.querySelector('.st-pane.on-air .st-pane-label')?.textContent, tag: document.querySelector('.st-tag.air')?.textContent, badge: Boolean(document.querySelector('.st-live-badge')), status: document.querySelector('.st-status')?.textContent || '' })`);
    const offAir = (x) => x.label === drawnAs('Showing') && x.tag === drawnAs('SHOWING') && !x.badge && x.status.startsWith(drawnAs('Showing: {name}', { name: '' }).trim()) && !/On air|Live/.test(x.status);
    const airBefore = await airSays();
    // What this check run holds instead of the computer's own power (machine-fakes.js), and whether an update's notice waits.
    const awakeNow = async () => ({ held: globalThis.__rutbaPower.types(), waits: await js(`window.rutbaOffice.update.state().then((u) => u.waits)`) });
    const awakeBefore = await awakeNow();

    // Try it first (S47): the whole way to this computer alone. The stream that is on is not reached, nothing says On air, and it ends with how it went.
    const callsBefore = ingest.seen.connections.length;
    const nobody = drawnAs('Trying: nobody can see this');
    const trialSays = () => js(`({ air: document.querySelector('.lv-air')?.textContent, note: document.querySelector('.lv-note')?.textContent || '', go: Boolean(document.querySelector('.lv-go')), end: Boolean(document.querySelector('.lv-end')), label: document.querySelector('.st-pane .st-pane-label')?.textContent || '', tag: document.querySelector('.st-tag.air')?.textContent || '', badge: Boolean(document.querySelector('.st-live-badge')), status: document.querySelector('.st-status')?.textContent || '' })`);
    await click('.lv-try');
    const trialOn = await ok(until(() => js(`(() => { const b = document.querySelector('.lv-stop-try'); return Boolean(b) && !b.disabled; })()`), 'the trial running', 30000));
    const trialSeen = [];
    for (let i = 0; i < 6; i += 1) { trialSeen.push(await trialSays()); await wait(1000); }
    await capture('live-trying.png');
    const trialStatus = await js('window.rutbaOffice.live.status()');
    // How Go live is the moment it takes Stop trying's place, whatever the pace of this computer.
    await js(`(() => { window.__goAtFirst = null; const o = new MutationObserver(() => { const b = document.querySelector('.lv-go'); if (b) { window.__goAtFirst = b.disabled ? 'waits' : 'ready'; o.disconnect(); } }); o.observe(document.body, { childList: true, subtree: true }); return 1; })()`);
    await click('.lv-stop-try');
    const trialOver = await ok(until(() => js(`Boolean(document.querySelector('.st-air .st-end .st-tried')) && Boolean(document.querySelector('.lv-go'))`), 'how the trial went', 15000));
    const trialCard = await js(`(() => { const c = document.querySelector('.st-air .st-end'); const r = c?.querySelector('.st-tried'); return { head: c?.querySelector('.st-saved-kicker')?.textContent || '', lines: [...(r?.children || [])].map((p) => p.textContent), sound: r?.dataset.sound }; })()`);
    await capture('live-trial-card.png');
    const filesOfTrial = fs.existsSync(folder) ? fs.readdirSync(folder).filter((n) => /\.webm$/.test(n)) : [];
    const plainly = (x) => x.air === nobody && x.status.includes(nobody) && !x.go && !x.end && !x.badge && !/on air|\blive\b/i.test([x.air, x.note, x.label, x.tag, x.status].join(' '));
    check('broadcast live: Try it first runs with nothing sent to the stream that is on, says all the while that nobody can see it and never On air, and ends with how it went: the speed, what was dropped and the sound',
      trialOn && trialSeen.every(plainly) && trialStatus.trying === true && ingest.seen.connections.length === callsBefore && trialOver && trialCard.head.includes(drawnAs('Trial ended')) && trialCard.lines.length === 4 && trialCard.sound === 'heard' && filesOfTrial.length === 0,
      JSON.stringify({ trialOn, calls: ingest.seen.connections.length - callsBefore, odd: trialSeen.find((x) => !plainly(x)) || null, trying: trialStatus.trying, trialOver, trialCard, filesOfTrial }));

    // Live on one of two: the ingest is given the key, the metadata, both configurations and a key frame first, then frames.
    await until(() => js(`(() => { const b = document.querySelector('.lv-go'); return Boolean(b) && !b.disabled; })()`), 'Go live ready', 8000).catch(() => {});
    const goAfterTrial = await js(`({ first: window.__goAtFirst, now: document.querySelector('.lv-go')?.disabled === false })`);
    check('broadcast live: after a trial Go live waits a moment where Stop trying was, so a second press does not start a broadcast, and is then ready',
      goAfterTrial.first === 'waits' && goAfterTrial.now, JSON.stringify(goAfterTrial));

    // The camera switched off under a scene that has one (S78): said over the picture, not in it, and asked about at Go live.
    const layersNow = () => js(`document.querySelector('.st-canvas')?.dataset.layers || ''`);
    const noteOver = () => js(`(() => { const n = document.querySelector('.st-camera-off'); const f = document.querySelector('.st-canvas'); if (!n || !f) return null; const a = n.getBoundingClientRect(); const b = f.getBoundingClientRect(); return { text: n.querySelector('span')?.textContent, inside: a.left >= b.left && a.right <= b.right && a.top >= b.top && a.bottom <= b.bottom, drawn: n.contains(f) || f.contains(n) }; })()`);
    // How the trial went stands over the picture, and the line waits until it is closed.
    await click('.st-again');
    await until(() => js(`!document.querySelector('.st-end')`), 'the trial card closed', 5000);
    const noteBefore = await noteOver();
    await click('.st-camera-toggle');
    const noted = await seen('.st-camera-off', 'the camera said to be off');
    const leftOut = await ok(until(async () => (await layersNow()) === 'window', 'the camera out of the picture', 8000));
    const note = await noteOver();
    await capture('live-camera-off.png');
    await click('.lv-go');
    const cameraAsked = await seen('.lv-ask-camera', 'the question about the camera');
    await capture('live-camera-asked.png');
    const heldBack = ingest.seen.connections.length === callsBefore && await js(`Boolean(document.querySelector('.lv-go')) && !document.querySelector('.lv-end')`);
    await click('.lv-ask-camera .lv-camera-on');
    const camBack = await ok(until(async () => (await layersNow()) === 'window camera', 'the camera back', 15000));
    await wait(1000);
    const notLive = ingest.seen.connections.length === callsBefore && await js(`Boolean(document.querySelector('.lv-go')) && !document.querySelector('.lv-ask') && !document.querySelector('.st-camera-off')`);
    check('broadcast live: with the camera off under a scene that has one, the preview says so with a button, Go live asks first and nothing goes out, and turning the camera on from the question brings it back without going live',
      noteBefore === null && noted && leftOut && note?.text === drawnAs('The camera is off, so this scene is shown without it.') && note.inside && !note.drawn && cameraAsked && heldBack && camBack && notLive,
      JSON.stringify({ noteBefore, noted, leftOut, note, cameraAsked, heldBack, camBack, notLive }));
    await js(NOTE_SOUND);
    await js(GIVE_NOTHING);
    await click('.lv-go');
    const went = await ok(until(async () => (await tileState(a)) === 'live', 'the stream live', 30000));
    const liveSince = Date.now();
    // Until the ingest has been sent the frames the check reads, not a fixed
    // three and a half seconds: beside the gate's other lanes the encoder made
    // 23 pictures and 19 sounds in that time, where the check reads 40 of each.
    const sent = (c, video, audio) => Boolean(c) && c.video.length > video && c.audio.length > audio;
    await until(() => sent(ingest.seen.connections[0], 40, 40), 'the first frames at the ingest', 60000).catch(() => {});
    const c1 = ingest.seen.connections[0] || { video: [], audio: [], data: [] };
    const firstFrame = c1.video.findIndex((v) => v.kind !== 'config');
    const tsUp = c1.video.slice(firstFrame).every((v, i, x) => i === 0 || v.ts >= x[i - 1].ts);
    const keys = c1.video.filter((v) => v.kind === 'key').length;
    const wellFormed = c1.video.every((v) => v.sound) && c1.audio.every((x) => x.sound);
    const recordingCopy = await js(`document.querySelector('.st-status')?.dataset.phase === 'recording'`);
    const badge = await js(`document.querySelector('.st-live-badge')?.textContent || ''`);
    const airDuring = await airSays();
    const awakeDuring = await awakeNow();
    globalThis.__rutbaPower.unplug();
    const saidBattery = await ok(until(() => js(`document.body.textContent.includes(${JSON.stringify(drawnAs('This computer is on its battery. Plug it in if this will take long.'))})`), 'the battery said', 4000));
    globalThis.__rutbaPower.plug();
    // The service takes the pictures; whether viewers see them is its own to say (S81).
    const sendingSaid = { bar: await says(), tile: await js(`document.querySelector(${JSON.stringify(tile(a))})?.textContent || ''`) };
    check('broadcast live: a stream that has just begun is said to be sending, not live, with its name, to look there for whether viewers see it and that the key may be wrong',
      sendingSaid.bar.some((x) => x.of === 'sending' && x.text.startsWith(drawnAs('Sending to {names}. Check there that viewers can see it.', { names: 'Stream A' })) && x.text.includes(drawnAs('Nothing there? The stream key may be old or wrong.'))) && /sending/i.test(sendingSaid.tile),
      JSON.stringify(sendingSaid));
    const barLive = await js(`({ air: document.querySelector('.lv-air')?.textContent, end: document.querySelector('.lv-end')?.textContent, go: Boolean(document.querySelector('.lv-go')), tip: document.querySelector(${JSON.stringify(tile(a))})?.textContent })`);
    await capture('live-bar-live.png');
    check('broadcast live: live on the one stream that is on, the other left alone; the metadata, the H.264 and AAC configurations (well formed: an avcC record, AAC-LC) and a key frame first, every frame whole NAL units, frames on a rising clock, sound alongside, a copy recording, LIVE on the picture and the bar, and the one button is End broadcast',
      went && /LIVE \d+:\d\d/.test(barLive.air) && /End broadcast/.test(barLive.end) && !barLive.go && c1.key === 'check-key-7Q4z' && ingest.seen.connections.length === 1 && c1.data.length === 1 && c1.data[0][2]?.width === 1280 && c1.video[0]?.kind === 'config' && c1.video[firstFrame]?.kind === 'key' && c1.video.length > 40 && keys >= 1 && tsUp && c1.audio[0]?.kind === 'config' && c1.audio.length > 40 && wellFormed && recordingCopy && /LIVE/.test(badge),
      JSON.stringify({ went, wellFormed, key: c1.key === 'check-key-7Q4z', conns: ingest.seen.connections.length, data: c1.data.length, video: c1.video.length, first: c1.video.slice(0, 3).map((v) => v.kind), keys, tsUp, audio: c1.audio.length, recordingCopy, badge, barLive }));

    check('broadcast live: the picture, its scene and the status line say Showing before a stream is live, and On air once one is',
      offAir(airBefore) && airDuring.label === 'On air' && airDuring.tag === 'ON AIR' && airDuring.badge && /On air: /.test(airDuring.status),
      JSON.stringify({ airBefore, airDuring }));

    // The copy that began with it gives nothing: it is said while on air, the broadcast goes on, and Record again starts the copy anew (B266).
    // The notice shows for twelve seconds and comes back each minute: the steps above may have taken longer than the first.
    const toldSilent = await ok(until(() => js(`${RECORDING_SAYS}.notice !== ''`), 'the notice that nothing is recorded', 80000));
    const copySilent = await js(RECORDING_SAYS);
    const sentBefore = c1.video.length;
    const copiesNow = () => fs.readdirSync(folder).filter((n) => /\.webm$/.test(n)).map((n) => ({ name: n, size: fs.statSync(path.join(folder, n)).size }));
    const emptyCopies = copiesNow();
    await js(`window.__silent.give = true, 1`);
    await js(PRESS_AGAIN);
    const copyAgain = await ok(until(() => js(`window.__silent.started === 2 && document.querySelector('.st-status')?.dataset.phase === 'recording'`), 'the copy again', 20000));
    const copyGrows = await ok(until(() => copiesNow().some((f) => f.size > 5000), 'the new copy on the disk', 20000));
    await wait(1500);
    const afterAgain = { state: await tileState(a), conns: ingest.seen.connections.length, closed: Boolean(c1.closedAt), sent: c1.video.length - sentBefore, says: await js(RECORDING_SAYS) };
    // The two notices this step caused are taken off the list the last check reads, once each: any other, or either of them again, still fails it.
    const caused = await js(`(() => {
      const all = window.__badToasts || [];
      const mine = [/^Not recorded yet/, /^The recording could not be kept: the video encoder gave no data/].map((re) => all.findIndex((s) => re.test(s)));
      const texts = mine.map((i) => all[i] || '');
      window.__badToasts = all.filter((s, i) => !mine.includes(i));
      return texts;
    })()`);
    // The empty file is this check's own doing: the copies counted below are those of a recorder that works.
    for (const f of emptyCopies) if (f.size === 0) fs.rmSync(path.join(folder, f.name));
    check('broadcast live: a copy that gives nothing is said while on air and stops nothing; Record again starts the copy anew, the broadcast never interrupted',
      toldSilent && /Record again/.test(copySilent.notice) && copySilent.phase === 'recording' && copySilent.started === 1 && emptyCopies.length === 1 && emptyCopies[0].size === 0 && copyAgain && copyGrows
        && caused.every(Boolean) && afterAgain.state === 'live' && afterAgain.conns === 1 && !afterAgain.closed && afterAgain.sent > 20 && afterAgain.says.notice === '' && afterAgain.says.phase === 'recording',
      JSON.stringify({ toldSilent, copySilent, emptyCopies, copyAgain, copyGrows, caused, afterAgain }));

    // Take Picture while live: a PNG of the program, and the stream goes on.
    const pictures = () => fs.readdirSync(folder).filter((n) => /^Picture .*\.png$/.test(n));
    await js(IN_MORE('.st-shoot'));
    const pictured = await ok(until(() => pictures().length === 1, 'a picture while live', 8000));
    const stillLive = (await tileState(a)) === 'live';
    check('broadcast live: Take Picture takes one while live, and the stream goes on', pictured && stillLive, JSON.stringify({ pictured, stillLive, pictures: pictures() }));

    // The window held up for two and a half seconds: the samples lost meanwhile are a step in the sound's time, so
    // the sound stays with the picture (B195). The encoder's own count would leave it behind for good. Judged by the
    // stamp each piece left with beside when it was heard, from a second in, when the sound's clock has settled. How
    // far the last sound to arrive is behind the last picture is only told: on a busy computer the sound encoder
    // falls behind, and every piece is still stamped right.
    const STAMP_MS = 150;
    const lag = () => Math.round(c1.video.at(-1).ts - c1.audio.at(-1).ts);
    const lagBefore = lag();
    const hadSound = c1.audio.length;
    const heldTo = await js(`(() => { const end = performance.now() + 2500; while (performance.now() < end); return performance.now() - window.__heard.t0; })()`);
    const lagAtOnce = lag();
    let stamps = { pieces: [], unknown: 0 };
    const afterHold = () => stamps.pieces.filter((x) => x.heard > heldTo);
    await until(async () => { stamps = heardBeside(await js('window.__heard'), c1.audio); return afterHold().length >= 60; }, 'sound heard after the window was held up', 40000).catch(() => {});
    const settled = stamps.pieces.filter((x) => x.heard > (stamps.pieces[0]?.heard ?? 0) + 1000);
    const told = {
      pieces: stamps.pieces.length, unknown: stamps.unknown, after: afterHold().length, sinceHold: c1.audio.length - hadSound,
      firstSecond: farthest(stamps.pieces.filter((x) => !settled.includes(x)).map((x) => x.off)), before: farthest(settled.filter((x) => x.heard <= heldTo).map((x) => x.off)), afterwards: farthest(afterHold().map((x) => x.off)),
      farthestAt: Math.round(settled.reduce((n, x) => (Math.abs(x.off) > Math.abs(n?.off ?? 0) ? x : n), null)?.heard - (stamps.pieces[0]?.heard ?? 0)),
      byCount: farthest(afterHold().map((x) => x.byCount)), lagBefore, lagAtOnce, lagAfter: lag(),
    };
    const soundUp = c1.audio.slice(1).every((x, i, l) => i === 0 || x.ts >= l[i - 1].ts);
    // The count must be well out by now, or no sound was lost and nothing was tried.
    check('broadcast live: with the window held up for some seconds and sound lost, each piece of sound still leaves with the time it was heard, on the picture\'s clock, and that time never goes back',
      told.after >= 60 && told.unknown === 0 && farthest(settled.map((x) => x.off)) < STAMP_MS && told.byCount > 600 && soundUp, JSON.stringify({ ...told, soundUp }));

    // The line cut: retrying, then back, with the configurations again first.
    ingest.cut();
    const dropped = await ok(until(async () => (await tileState(a)) === 'retrying', 'retrying', 15000));
    const back = await ok(until(async () => (await tileState(a)) === 'live', 'back live', 30000));
    await until(() => sent(ingest.seen.connections[1], 20, 0), 'the frames after the reconnect', 60000).catch(() => {});
    const c2 = ingest.seen.connections[1] || { video: [], audio: [], data: [] };
    const again = c2.video.findIndex((v) => v.kind !== 'config');
    check('broadcast live: when the line is cut the stream says Retrying, comes back by itself, and is given the configurations and a key frame before more frames',
      dropped && back && c2.data.length === 1 && c2.video[0]?.kind === 'config' && c2.video[again]?.kind === 'key' && c2.audio[0]?.kind === 'config' && c2.video.length > 20,
      JSON.stringify({ dropped, back, data: c2.data.length, first: c2.video.slice(0, 3).map((v) => v.kind), video: c2.video.length, audio: c2.audio.length }));

    // A stream in trouble says what is wrong when it is pressed, with Try again and Turn off, and is not turned off by the
    // press (B152). The server hangs up on every try until Try again, so the stream stays in trouble while it is read.
    const pressed = () => js(`(() => { const d = document.querySelector('.lv-pressed'); return d ? { text: d.textContent, retry: Boolean(d.querySelector('.lv-retry')), off: Boolean(d.querySelector('.lv-off-now')), keep: Boolean(d.querySelector('.lv-keep')) } : null; })()`);
    ingest.seen.shut = true;
    ingest.cut();
    await until(async () => (await tileState(a)) === 'retrying', 'retrying again', 15000).catch(() => {});
    await click(`${tile(a)} .lv-tile-go`);
    await seen('.lv-pressed', 'what is wrong');
    const wrong = await pressed();
    await capture('live-stream-trouble.png');
    const leftOn = await js(`document.querySelector(${JSON.stringify(tile(a))})?.dataset.on === '1'`);
    const triesBefore = ingest.seen.connections.length;
    ingest.seen.shut = false;
    await click('.lv-pressed .lv-retry');
    const mended = await ok(until(async () => (await tileState(a)) === 'live', 'live after Try again', 20000));
    await until(() => sent(ingest.seen.connections[triesBefore], 5, 0), 'the frames after Try again', 60000).catch(() => {});
    check('broadcast live: a stream in trouble, pressed, says by name what is wrong with Try again and Turn off, and stays on; Try again brings it back',
      /Stream A/.test(wrong?.text || '') && /not answering/.test(wrong?.text || '') && wrong.retry && wrong.off && leftOn && mended && !(await pressed()),
      JSON.stringify({ wrong, leftOn, mended }));

    // A slow line: the server stops reading, the queue fills, and the picture's bitrate comes down
    // (owner, 2026-10-20: "lower the quality to keep it upto speed"); the sound is lowered last of all (below).
    for (const sock of ingest.seen.sockets) sock.pause();
    const lowered = await ok(until(() => js(`/lowered to keep up/.test(document.querySelector('.st-live-rate')?.textContent || '')`), 'the bitrate lowered', 30000));
    const rateText = await js(`document.querySelector('.st-live-rate')?.textContent || ''`);
    const lineSaid = await saysOf('line');
    const lineWords = (await says()).find((x) => x.of === 'line')?.text || '';
    await capture('live-line-behind.png');
    for (const sock of ingest.seen.sockets) sock.resume();
    check('broadcast live: when the line cannot keep up, the picture\'s bitrate comes down and the bar says so',
      lowered && /\d+ kb\/s/.test(rateText), rateText.slice(0, 160));
    const lineWell = await saysOf('line', false, 40000);
    // The sound turned off while on air, and this window held up again and again so that it makes too few pictures.
    await click('.st-mic-mute');
    const silentLive = await saysOf('sound');
    await click('.st-mic-mute');
    const soundLive = await saysOf('sound', false);
    await js(`(window.__busy = setInterval(() => { const end = performance.now() + 400; while (performance.now() < end) { /* busy */ } }, 420)), 1`);
    const busySaid = await saysOf('computer', true, 40000);
    await js(`clearInterval(window.__busy), 1`);
    const busyOver = await saysOf('computer', false, 60000);
    check('broadcast live: while live the window says in words, by the stream\'s name, that the line has trouble, that the broadcast has no sound, and that this computer cannot keep up, each only while it is so',
      lineSaid && [drawnAs('Nothing is reaching {names}. The internet line has stopped, and is tried again by itself.', { names: 'Stream A' }), drawnAs('The internet line is too slow for {names}. Some of the picture may be left out.', { names: 'Stream A' })].includes(lineWords) && lineWell && silentLive && soundLive && busySaid && busyOver,
      JSON.stringify({ lineSaid, lineWords, lineWell, silentLive, soundLive, busySaid, busyOver }));
    await wait(1500);

    // The second stream started mid-broadcast: a clean picture from its first frame, and soon.
    const named = (key) => ingest.seen.connections.filter((c) => c.key === key);
    const before = ingest.seen.connections.length;
    await click(`${tile(b)} .lv-tile-go`);
    const joined = await ok(until(async () => (await tileState(b)) === 'live', 'B live', 20000));
    await until(() => { const c = named('second-key-9Z2x')[0]; return sent(c, 20, 20) && c.video.some((v) => v.kind === 'key'); }, 'the second stream\'s frames', 60000).catch(() => {});
    const cB = named('second-key-9Z2x')[0] || { video: [], audio: [], data: [] };
    const bFirst = cB.video.findIndex((v) => v.kind !== 'config');
    const keyAfter = cB.publishedAt && cB.video[bFirst]?.at ? cB.video[bFirst].at - cB.publishedAt : -1;
    const aCarries = await ok(until(() => { const c = named('check-key-7Q4z').at(-1); const n = c.video.length; return new Promise((r) => setTimeout(() => r(c.video.length > n), 800)); }, 'the first stream still carried', 8000));
    // The time it took is in the detail, not the name: a name that changes each run is a new check each run, given a
    // new number (six of them by 12 Nov, 14.0045 the last), and the release refused the numbers file that record wrote.
    check('broadcast live: the second stream, started during the broadcast, is given the metadata and configurations first and starts on a key frame, within two seconds of joining, every frame well formed, and the first keeps going',
      joined && ingest.seen.connections.length === before + 1 && cB.data.length === 1 && cB.video[0]?.kind === 'config' && cB.video[bFirst]?.kind === 'key' && keyAfter >= 0 && keyAfter < 2000 && cB.audio[0]?.kind === 'config' && cB.video.every((v) => v.sound) && aCarries,
      JSON.stringify({ joined, keyAfter, conns: ingest.seen.connections.length, first: cB.video.slice(0, 3).map((v) => v.kind), aCarries }));

    // The first stopped while the second keeps going.
    const cA = named('check-key-7Q4z').at(-1);
    await click(`${tile(a)} .lv-tile-go`);
    await seen('.lv-pressed', 'the question');
    const asks = await pressed();
    await click('.lv-pressed .lv-keep');
    await until(async () => !(await pressed()), 'the question gone', 5000).catch(() => {});
    await wait(500);
    const keptGoing = (await tileState(a)) === 'live' && !cA.closedAt;
    // Wide asks for the whole group, by name. It is named in the bar only beside a tall stream, so one is added, with no key.
    const namedAlone = await js(`Boolean(document.querySelector('.lv-shape'))`);
    await click('.lv-cfg');
    await seen('.lv-mine', 'My streams');
    await addStream({ platform: 'tiktok', url, name: 'Stream T' });
    await click('.lv-mine .lv-done');
    await until(() => js(`!document.querySelector('.lv-dialog')`), 'the list closed', 5000).catch(() => {});
    await seen('.lv-shape[data-shape="wide"]', 'Wide named beside a tall stream');
    await click('.lv-shape[data-shape="wide"]');
    await seen('.lv-pressed', 'the question for the group');
    const asksGroup = await pressed();
    await click('.lv-pressed .lv-keep');
    await until(async () => !(await pressed()), 'the question gone', 5000).catch(() => {});
    const bothOn = (await tileState(a)) === 'live' && (await tileState(b)) === 'live';
    const stillAsked = Date.now() - liveSince > 60000 && (await says()).some((x) => x.of === 'sending' && x.text.includes('Stream A') && x.text.includes('Stream B'));
    await click('.lv-says .lv-seen');
    const answered = await saysOf('sending', false, 5000);
    check('broadcast live: a stream that is going out is asked about before it is turned off, and so is the whole of Wide, by name; Keep going leaves them going',
      asks?.text.includes(drawnAs('Turn off {name}?', { name: 'Stream A' })) && asks.off && !asks.retry && keptGoing && !namedAlone && asksGroup?.text.includes(drawnAs('Turn off the wide streams?')) && asksGroup.text.includes(drawnAs('{names} will stop. The broadcast stays open.', { names: 'Stream A, Stream B' })) && bothOn,
      JSON.stringify({ asks, keptGoing, namedAlone, asksGroup, bothOn }));
    await turnOff(a);
    const aOff = await ok(until(async () => (await tileState(a)) === 'off', 'the first off', 8000));
    const aGone = await ok(until(() => cA.closedAt > 0, 'the first closed', 8000));
    const aUnpublished = cA.commands.includes('FCUnpublish');
    const nB = cB.video.length;
    await wait(1500);
    const bCarries = cB.video.length > nB;
    check('broadcast live: a stream turned off is unpublished and closed, not tried again, and the other keeps going',
      aOff && aGone && aUnpublished && bCarries && (await tileState(b)) === 'live' && ingest.seen.connections.length === before + 1,
      JSON.stringify({ aOff, aGone, aUnpublished, bCarries, conns: ingest.seen.connections.length }));

    // Every icon off: offline, the broadcast still open, the copy still recording; one back on goes out again.
    await turnOff(b);
    const offline = await ok(until(() => js(`document.querySelector('.lv-bar')?.dataset.air === 'offline'`), 'offline', 8000));
    await ok(until(() => cB.closedAt > 0, 'the second closed', 8000));
    const held = await js(`({ air: document.querySelector('.lv-air')?.textContent, end: Boolean(document.querySelector('.lv-end')), note: document.querySelector('.lv-note')?.textContent, rec: document.querySelector('.st-status')?.dataset.phase === 'recording' })`);
    await wait(1200);
    const clockRan = (await js(`document.querySelector('.lv-air')?.textContent`)) !== held.air;
    await capture('live-bar-offline.png');
    check('broadcast live: every icon off is OFFLINE with the broadcast still open, the clock running, the copy still recording, and End broadcast still there',
      offline && /OFFLINE \d+:\d\d/.test(held.air) && held.end && held.rec && /Nothing is going out/.test(held.note) && clockRan,
      JSON.stringify({ offline, held, clockRan }));
    const preCount = ingest.seen.connections.length;
    await click(`${tile(a)} .lv-tile-go`);
    const onAgain = await ok(until(async () => (await tileState(a)) === 'live', 'the first live again', 20000));
    await until(() => ingest.seen.connections.length > preCount && sent(ingest.seen.connections.at(-1), 10, 5), 'the frames again', 40000).catch(() => {});
    const cA2 = ingest.seen.connections.at(-1);
    const aFirst = cA2.video.findIndex((v) => v.kind !== 'config');
    const askedAnew = (await says()).find((x) => x.of === 'sending')?.text || '';
    check('broadcast live: the words to look there stay past the first minute, go once the person says it is seen live, and come back only for the stream turned off and on again',
      stillAsked && answered && askedAnew.includes('Stream A') && !askedAnew.includes('Stream B'), JSON.stringify({ stillAsked, answered, askedAnew }));
    check('broadcast live: an icon turned back on goes out again on a new connection, configurations and a key frame first',
      onAgain && cA2.key === 'check-key-7Q4z' && cA2.video[0]?.kind === 'config' && cA2.video[aFirst]?.kind === 'key',
      JSON.stringify({ onAgain, first: cA2.video.slice(0, 3).map((v) => v.kind) }));

    // A stream removed in My streams while it goes out: asked about, then only that one stops.
    await click(`${tile(b)} .lv-tile-go`);
    await ok(until(async () => (await tileState(b)) === 'live', 'the second live again', 20000));
    const cB2 = ingest.seen.connections.at(-1);
    await click('.lv-cfg');
    await seen(`.lv-mine .lv-dest[data-id="${b.id}"] .lv-more-btn`, 'My streams');
    await click(`.lv-mine .lv-dest[data-id="${b.id}"] .lv-more-btn`);
    await seen('[role="menuitem"]', 'the menu');
    await js(`[...document.querySelectorAll('[role="menuitem"]')].at(-1).click(), 1`);
    const askedRemove = await seen('.lv-removing', 'the question before removing');
    const heldOn = !cB2.closedAt;
    await click('.lv-removing .lv-remove-now');
    const bGone = await ok(until(() => cB2.closedAt > 0, 'the removed one closed', 8000));
    await seen('.lv-mine .lv-done', 'back at the list', 5000);
    await click('.lv-mine .lv-done');
    await wait(1500);
    const aFrames = cA2.video.length;
    await wait(1000);
    const aStays = (await tileState(a)) === 'live' && !cA2.closedAt && cA2.video.length > aFrames;
    check('broadcast live: a live stream removed in My streams is asked about first, then it alone stops and the other keeps going',
      cB2 !== cA2 && askedRemove && heldOn && bGone && aStays && (await tileState(b)) === '',
      JSON.stringify({ askedRemove, heldOn, bGone, aStays, b: await tileState(b) }));

    // Set up while live changes only Next: the picture on air stays as it is, and back on Live what changed waits for Take.
    const layersAir = await js(`document.querySelector('.st-air-canvas')?.dataset.layers`);
    await js(PANEL('setup'));
    await until(() => js(IN_PANEL('setup')), 'Set up while live', 4000).catch(() => {});
    const band = await js(`Boolean(document.querySelector('.st-band.live')) && Boolean(document.querySelector('.st-mirror'))`);
    await js(`document.querySelector('.st-scene[data-scene="camera"]')?.click(), 1`);
    const nextChanged = await ok(until(() => js(`document.querySelector('.st-preview-canvas')?.dataset.layers === 'camera'`), 'Next changed', 8000));
    if (process.env.RUTBA_VERIFY_CAPTURE) { win.webContents.invalidate(); await wait(700); fs.mkdirSync(process.env.RUTBA_VERIFY_CAPTURE, { recursive: true }); fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, 'live-setup-while-live.png'), (await win.webContents.capturePage()).toPNG()); }
    await js(PANEL('main'));
    await until(() => js(IN_PANEL('live')), 'back on Live', 4000).catch(() => {});
    const airHeld = await js(`document.querySelector('.st-air-canvas')?.dataset.layers`);
    const waits = await js(`Boolean(document.querySelector('.st-next-pane')) && Boolean(document.querySelector('.st-take-btn'))`);
    if (process.env.RUTBA_VERIFY_CAPTURE) { win.webContents.invalidate(); await wait(700); fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, 'live-on-air.png'), (await win.webContents.capturePage()).toPNG()); }
    await js(`document.querySelector('.st-take-btn')?.click(), 1`);
    const taken = await ok(until(() => js(`document.querySelector('.st-air-canvas')?.dataset.layers === 'camera'`), 'Take', 4000));
    check('broadcast live: Set up while live changes only Next and says so, the picture on air stays, and back on Live the change waits for Take',
      band && nextChanged && airHeld === layersAir && waits && taken, JSON.stringify({ band, nextChanged, layersAir, airHeld, waits, taken }));

    // A line too poor for the usual lowest picture (S73, S82): what is said of the line is a stand-in, as this computer's
    // own line cannot be made slow evenly; all that follows from it is real. One picture in two, then the lower sound, with
    // none of it left out while its rate changes; the sound comes back first.
    const middle = (list) => [...list].sort((x, y) => x - y)[Math.floor(list.length / 2)] ?? 0;
    const apart = (list) => list.slice(1).map((x, i) => x.ts - list[i].ts);
    const lately = () => {
      const sounds = cA2.audio.filter((x) => x.kind === 'frame').slice(-60);
      return { apart: middle(apart(cA2.video.filter((v) => v.kind !== 'config').slice(-20))), sound: Math.round(sounds.reduce((n, x) => n + x.size, 0) / Math.max(1, sounds.length)) };
    };
    const usual = lately();
    const soundsBefore = cA2.audio.length;
    const { look } = RtmpPublisher.prototype;
    let poor = null;
    let lowSaid = '';
    let soundBack = false;
    try {
      RtmpPublisher.prototype.look = function behind() { return { ...look.call(this), queued: 0.9, stalls: 0, stalled: false, held: 0.9, carriedKbps: 120 }; };
      await ok(until(() => { const x = lately(); return x.apart >= usual.apart * 1.6 && x.sound < usual.sound * 0.85; }, 'fewer pictures and the lower sound', 60000));
      poor = lately();
      lowSaid = await js(`document.querySelector('.st-live-rate')?.textContent || ''`);
      await capture('live-line-very-poor.png');
    } finally {
      RtmpPublisher.prototype.look = look;
    }
    soundBack = await ok(until(() => lately().sound > usual.sound * 0.93, 'the usual sound again', 60000));
    const longest = Math.max(0, ...apart(cA2.audio.slice(soundsBefore).filter((x) => x.kind === 'frame')));
    check('broadcast live: on a line too poor for the usual lowest picture one picture in two goes out, then the sound is lowered, none of it left out, and it comes back once the line is well',
      poor.apart >= usual.apart * 1.6 && poor.sound < usual.sound * 0.85 && soundBack && longest < 60 && (await tileState(a)) === 'live' && !cA2.closedAt,
      JSON.stringify({ usual, poor, lowSaid: lowSaid.slice(0, 80), soundBack, longest, after: lately() }));

    // End broadcast asks first, unpublishes, and keeps the copy.
    await click('.lv-end');
    const askedEnd = await seen('.lv-ask', 'the question');
    await click('.lv-ask .lv-end-now');
    const ended = await ok(until(() => js(`Boolean(document.querySelector('.lv-go')) && !document.querySelector('.lv-end') && /Saved/.test(document.querySelector('.st-status')?.textContent || '')`), 'ended and saved', 15000));
    await wait(500);
    const unpublished = (cA2.commands || []).includes('FCUnpublish');
    const copies = fs.readdirSync(folder).filter((n) => /\.webm$/.test(n));
    const probe = copies.length === 1 ? probeMedia(new Uint8Array(fs.readFileSync(path.join(folder, copies[0]))), { complete: true }) : null;
    check('broadcast live: End broadcast asks first, then unpublishes from the server and keeps the copy recorded meanwhile, picture and sound',
      askedEnd && ended && unpublished && copies.length === 1 && probe?.hasVideo && probe?.hasAudio && probe.duration > 5,
      JSON.stringify({ askedEnd, ended, unpublished, copies, probe: probe ? { v: probe.hasVideo, a: probe.hasAudio, d: probe.duration } : null }));
    // The end card: over the picture, its length and what can be done with the copy, and the scenes still there (S59).
    const card = await js(`(() => { const c = document.querySelector('.st-air .st-end'); return { over: Boolean(c), says: c?.querySelector('.st-saved-kicker')?.textContent || '', buttons: ['st-play', 'st-rename', 'st-edit', 'st-show', 'st-again'].filter((k) => c?.querySelector('.' + k)?.offsetParent), scenes: document.querySelectorAll('.st-scene').length }; })()`);
    await capture('live-end-card.png');
    // How many pictures a second were made of those asked for, beside those dropped (B273).
    // The figures are read from the card itself, and the words must be the label's with those figures in them:
    // a label the English copy does not carry yet is drawn as its name, with no figures.
    const said = await js(`(() => { const w = document.querySelector('.st-air .st-end .st-went'); return w ? { made: Number(w.dataset.made), asked: Number(w.dataset.asked), dropped: Number(w.dataset.dropped), words: w.textContent } : null; })()`);
    const saying = said ? [drawnAs('{made} of {asked} pictures a second were made', said), drawnAs('Pictures dropped: {n}', { n: said.dropped })].join(' · ') : '';
    check('broadcast live: the end card says how many pictures a second were made of those asked for, and how many were dropped',
      Boolean(said) && said.made > 0 && said.made <= said.asked && said.asked <= 30 && said.dropped >= 0 && said.words === saying, JSON.stringify({ said, saying }));
    check('broadcast live: a broadcast that has ended leaves one card over the picture with its length, Play, Rename, Edit in Video, Show in folder and Again, and the scenes stay where they are',
      card.over && card.says.includes(drawnAs('Broadcast ended')) && /\d/.test(card.says) && card.buttons.length === 5 && card.scenes > 0, JSON.stringify(card));
    const airAfter = await airSays();
    const ring = await js(`(() => { const el = document.activeElement; return { at: el?.className || el?.tagName, ring: Boolean(el?.matches(':focus-visible') && !el.matches('input, textarea, select')) }; })()`);
    check('broadcast live: with the broadcast ended no control nobody chose has a ring round it', !ring.ring, JSON.stringify(ring));
    check('broadcast live: with the broadcast ended nothing says On air any more', offAir(airAfter), JSON.stringify(airAfter));

    const awakeAfter = await awakeNow();
    const still = (x) => x.held.length === 0 && x.waits === false;
    check('broadcast live: while on air the computer and its screen are held awake, the battery is said and an update\'s notice waits; all of it is let go when the broadcast ends',
      still(awakeBefore) && awakeDuring.held.join() === 'prevent-display-sleep' && awakeDuring.waits === true && saidBattery && still(awakeAfter),
      JSON.stringify({ awakeBefore, awakeDuring, saidBattery, awakeAfter }));

    // What the broadcast wrote down of itself: who stopped each stream, and no key, name or address (B136).
    const root = app.getPath('userData');
    const log = fs.readdirSync(root, { recursive: true }).map(String).find((n) => path.basename(n) === LIVE_LOG);
    const text = log ? fs.readFileSync(path.join(root, log), 'utf8') : '';
    const lines = text.split('\n').filter(Boolean).map((l) => JSON.parse(l));
    const why = (id) => lines.filter((l) => l.stream === id.slice(0, 8) && l.what === 'left').map((l) => l.why);
    check('broadcast live: what was turned off, dropped and removed is written down with who asked, and holds no key, name or address',
      why(a.id).includes('stream pressed') && why(b.id).includes('stream pressed') && lines.some((l) => l.what === 'dropped') && lines.some((l) => l.what === 'ended' && l.why === 'ended') && lines.at(-1)?.what === 'closed'
        && !/check-key|rtmp|127\.0\.0\.1|Stream [AB]/.test(text),
      JSON.stringify({ log: Boolean(log), n: lines.length, whats: [...new Set(lines.map((l) => l.what))], a: why(a.id), b: why(b.id), last: lines.at(-1)?.what }));

    const inAll = lines.filter((l) => l.what === 'pictures in all' && !l.trying);
    const turned = lines.filter((l) => l.what === 'sound' && !l.trying && l.of === 'microphone').map((l) => l.state);
    check('broadcast live: the log says how many pictures a second were made of those asked for beside those dropped, and when the microphone was turned off and on again',
      inAll.length > 0 && inAll.every((l) => l.made > 0 && l.made <= l.asked && l.seconds >= 5 && l.dropped >= 0) && turned[0] === 'on' && /on,(muted|off),on/.test(turned.join()),
      JSON.stringify({ inAll, turned }));

    // A new session with a setup saved (S80): Go live asks once whether to open it, and opening it starts nothing.
    const callsAtEnd = ingest.seen.connections.length;
    await js(IN_MORE('.st-setup-btn'));
    await seen('.rw-menu [data-key="reset-new-session"]', 'Reset in the Setups menu', 4000);
    await click('.rw-menu [data-key="reset-new-session"]');
    await wait(500);
    await click('.st-confirm-ok');
    const cleanNow = await ok(until(async () => /New session/.test(await js(SETUP_OPEN)), 'a new session', 8000));
    await js(CLOSE_MORE);
    if ((await tileState(a)) === 'off') await click(`${tile(a)} .lv-tile-go`);
    const canGo = await ok(until(() => js(`document.querySelector('.lv-go')?.disabled === false`), 'Go live ready in the new session', 8000));
    await click('.lv-go');
    const setupsAsked = await seen('.lv-ask-setups', 'the question about the setups');
    const setupsOffered = await js(`[...document.querySelectorAll('.lv-ask-setups .lv-ask-list button')].map((n) => n.textContent)`);
    await capture('live-setups-asked.png');
    await click('.lv-ask-setups .lv-ask-list button');
    const openedSetup = await ok(until(async () => !/New session/.test(await js(SETUP_OPEN)), 'the setup opened', 8000));
    await js(CLOSE_MORE);
    await wait(1000);
    const noneWent = ingest.seen.connections.length === callsAtEnd && await js(`!document.querySelector('.lv-end') && !document.querySelector('.lv-ask')`);
    check('broadcast live: Go live from a new session nobody arranged asks whether to open a saved setup, and opening one from the question starts no broadcast',
      cleanNow && canGo && setupsAsked && setupsOffered.length === 1 && openedSetup && noneWent, JSON.stringify({ cleanNow, canGo, setupsAsked, setupsOffered, openedSetup, noneWent }));

    const complaints = await errorsIn(win);
    check('broadcast live: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('broadcast live: the check ran to the end', false, err?.message || String(err));
  } finally {
    if (js) {
      await js(`window.rutbaOffice.live.stop()`).catch(() => {});
      for (const d of (await js(`window.rutbaOffice.live.destinations()`).catch(() => [])) || []) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`).catch(() => {});
      if (kept) await restoreSetup(js, kept).catch(() => {});
    }
    ingest?.cut();
    ingest?.server.close();
    letGoOfStudioWindows();
  }
}
