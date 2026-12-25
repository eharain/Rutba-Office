// Live Broadcast with two streams on a busy computer (B6): the first stream
// stopped once in a gate as the second was turned on, with the processors 27
// to 47 percent busy, and the cause was not found from the code.
//
// This runs the whole path a stream takes, but for the encoders and the
// window's drawing: the window's LiveSession, the icons' rule for a click
// (@rutba/stream/bar), the main process's live service (main/live.js), the
// Broadcast and its RTMP publishers, to a stand-in ingest on this computer's
// loopback that keeps what each connection was sent. Calls between the window
// and the main process keep their order, as Electron's do, with stalls among
// them. Worker threads keep the processors busy and the main thread is held
// up now and then, as a busy computer holds it.
//
// The first stream is on throughout. Its line is first made slow, as the
// gate's check makes it, and then the second stream is turned on and off many
// times, some of them faster than it can connect. The first must keep its one
// connection, never be told to stop, and keep being sent pictures; every
// connection of the second must start with its configurations and a key frame
// and be closed once it is turned off.
//
// Nothing leaves the loopback, nothing is shown and nothing is played.

import test from 'node:test';
import assert from 'node:assert/strict';
import net from 'node:net';
import crypto from 'node:crypto';
import path from 'node:path';
import { Worker } from 'node:worker_threads';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { ChunkReader, chunkMessage, encodeAmf0, decodeAmf0, RtmpPublisher } from '../packages/stream/src/index.js';
import { toggleStream } from '../packages/stream/src/bar.js';
import { createLiveService } from '../apps/desktop/main/live.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/**
 * A stand-in ingest: answers a publisher as a platform does, and keeps what
 * each connection sent and when. `manners` says how it treats a key once it is
 * published: 'slow' reads a little now and then, 'deaf' stops reading for
 * good, 'shuts' closes the connection at once.
 */
function startIngest(manners = {}) {
  const seen = { connections: [] };
  const server = net.createServer((sock) => {
    const conn = { key: null, video: [], audio: [], data: [], commands: [], closedAt: 0, sock };
    seen.connections.push(conn);
    sock.on('close', () => { conn.closedAt = Date.now(); });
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
        if (m.type === 1) reader.chunkSize = m.body.readUInt32BE(0);
        else if (m.type === 20) {
          const [name, txn, , ...rest] = decodeAmf0(m.body);
          conn.commands.push(name);
          if (name === 'connect') send(3, 20, encodeAmf0('_result', txn, null, { code: 'NetConnection.Connect.Success' }));
          else if (name === 'createStream') send(3, 20, encodeAmf0('_result', txn, null, 1));
          else if (name === 'publish') { conn.key = rest[0]; conn.publishedAt = Date.now(); send(5, 20, encodeAmf0('onStatus', 0, null, { level: 'status', code: 'NetStream.Publish.Start' }), 1); treat(sock, manners[conn.key]); }
        } else if (m.type === 18) conn.data.push(m.body.length);
        else if (m.type === 9) conn.video.push({ kind: m.body[1] === 0 ? 'config' : (m.body[0] >> 4) === 1 ? 'key' : 'inter', at: Date.now(), ts: m.timestamp });
        else if (m.type === 8) conn.audio.push({ kind: m.body[1] === 0 ? 'config' : 'frame', at: Date.now() });
      }
    });
  });
  return new Promise((resolve) => server.listen(0, '127.0.0.1', () => resolve({ server, port: server.address().port, seen })));
}

/**
 * The window's LiveSession, bundled with stand-in encoders: the picture is a
 * frame every 33 ms (a key frame every two seconds, or at once when asked),
 * the sound a frame every 21 ms, each configuration sent first, as WebCodecs'
 * encoders give them.
 */
async function loadSession() {
  const out = await esbuild.build({
    entryPoints: [path.join(here, '../apps/desktop/renderer/apps/broadcast/live-session.js')],
    bundle: true,
    format: 'esm',
    platform: 'node',
    write: false,
    logLevel: 'silent',
    plugins: [{
      name: 'stubs',
      setup(b) {
        b.onResolve({ filter: /\/live\.js$/ }, () => ({ path: 'live', namespace: 'stub' }));
        b.onLoad({ filter: /^live$/, namespace: 'stub' }, () => ({
          contents: `export const AUDIO_KBPS = 128;
            const now = () => performance.now();
            export class LiveEncoder {
              static async check(v) { return { video: v, audio: { rates: [128] } }; }
              constructor(o) { this.o = o; this.lastKey = -Infinity; this.n = 0; globalThis.__encoders = (globalThis.__encoders || 0) + 1; }
              async start() {
                const send = (p) => this.o.shell.live.send({ ...p, shape: this.o.shape }).catch(() => {});
                send({ kind: 'video', timestamp: now() - this.o.t0, data: new Uint8Array([1, 0x64, 0, 0x1f, 0xff, 0xe1, 0, 4, 0x67, 0x64, 0, 0x1f, 1, 0, 4, 0x68, 0xee, 0x3c, 0x80]), config: true });
                this.timer = setInterval(() => {
                  const ts = now() - this.o.t0;
                  const key = ts - this.lastKey >= 2000;
                  if (key) this.lastKey = ts;
                  const size = key ? 40000 : 12000;
                  const data = new Uint8Array(4 + size);
                  new DataView(data.buffer).setUint32(0, size);
                  data[4] = key ? 0x65 : 0x41;
                  send({ kind: 'video', timestamp: ts, data, key });
                }, 33);
              }
              askKey() { this.lastKey = -Infinity; }
              setBitrate() {}
              async stop() { clearInterval(this.timer); globalThis.__encoders -= 1; }
            }
            export class LiveSound {
              constructor(o) { this.o = o; }
              start() {
                const send = (p) => this.o.shell.live.send(p).catch(() => {});
                send({ kind: 'audio', timestamp: 0, data: new Uint8Array([0x11, 0x90]), config: true });
                this.timer = setInterval(() => send({ kind: 'audio', timestamp: now() - this.o.t0, data: new Uint8Array(300) }), 21);
              }
              setBitrate() {}
              async stop() { clearInterval(this.timer); }
            }`,
          loader: 'js',
        }));
      },
    }],
  });
  return import(`data:text/javascript;base64,${Buffer.from(out.outputFiles[0].text).toString('base64')}`);
}

/** Settings and a keystore kept in memory, as the main process's stores answer. */
function memoryStores() {
  const settings = new Map();
  const secrets = new Map();
  return {
    settings: { get: (k, f) => (settings.has(k) ? structuredClone(settings.get(k)) : f), set: (k, v) => settings.set(k, structuredClone(v)) },
    secrets: { available: () => true, get: (k) => secrets.get(k) || null, set: (k, v) => secrets.set(k, v), delete: (k) => secrets.delete(k) },
  };
}

/**
 * The window's calls to the main process: answered one after another in the
 * order they were made, as Electron's are, each after the main process gets
 * round to it, with a stall of up to 60 ms now and then. `log` keeps the calls
 * that change the streams, `given` the time each picture reached the main process.
 */
function bridge(service, win, log, given = []) {
  let line = Promise.resolve();
  const call = (name, fn) => (args) => {
    if (name !== 'send') log.push([name, args?.id || '']);
    const run = line.then(async () => {
      await new Promise((r) => setImmediate(r));
      if (Math.random() < 0.02) await sleep(Math.random() * 60);
      if (name === 'send' && args?.kind === 'video' && !args.config) given.push({ at: Date.now() });
      return fn(args);
    });
    line = run.catch(() => {});
    return run;
  };
  return {
    live: {
      start: call('start', (a) => service.start(a, win)),
      startOne: call('startOne', (a) => service.startOne(a)),
      stopOne: call('stopOne', (a) => service.stopOne(a)),
      stop: call('stop', () => service.stop()),
      send: call('send', (p) => service.send(p)),
    },
  };
}

/** How a bad receiver treats a stream it has just taken. */
function treat(sock, manner) {
  if (manner === 'shuts') setTimeout(() => sock.destroy(), 5);
  if (manner === 'deaf' || manner === 'slow') sock.pause();
  if (manner !== 'slow') return;
  const timer = setInterval(() => { sock.resume(); setTimeout(() => sock.pause(), 15); }, 250);
  sock.on('close', () => clearInterval(timer));
}

/** Busy processors: worker threads that spin, and the main thread held up for 20 to 150 ms now and then. */
function busy({ workers = 2 } = {}) {
  const spinning = Array.from({ length: workers }, () => new Worker('for (;;) { Math.sqrt(Math.random()); }', { eval: true }));
  let held = true;
  const hold = () => {
    if (!held) return;
    const until = Date.now() + 20 + Math.random() * 130;
    while (Date.now() < until) { /* the main thread busy */ }
    setTimeout(hold, 100 + Math.random() * 600);
  };
  setTimeout(hold, 200);
  return async () => { held = false; await Promise.all(spinning.map((w) => w.terminate())); };
}

/**
 * The turns this program is given, noted as they come: one every 10 ms, and far fewer when the computer is too busy
 * to run it. `worked` is the processor time its own thread used between two moments, in milliseconds: next to none
 * while it waits for a processor, all of the time when its own code holds it up.
 */
function turnsGiven() {
  const cpu = () => { const { user, system } = process.threadCpuUsage(); return (user + system) / 1000; };
  const at = [];
  const note = () => at.push({ t: Date.now(), cpu: cpu() });
  note();
  const timer = setInterval(note, 10);
  return {
    between: (a, b) => at.filter(({ t }) => t > a && t < b).length,
    worked: (a, b) => {
      const from = at.findLast(({ t }) => t <= a) || at[0];
      const to = at.find(({ t }) => t >= b);
      return (to ? to.cpu : cpu()) - from.cpu;
    },
    stop: () => clearInterval(timer),
  };
}

/**
 * The longest wait between pictures while the program was running. The encoder, the window, the main process and
 * the ingest are all this one program here, and a picture takes it about two turns. A busy computer can leave it
 * without a turn for a second or more, twice over; nothing could be sent then, and it says nothing about the
 * streams (B6). So a wait in which it had four turns or fewer is not counted, unless its own code was at work for
 * a second or more of it: then the program was held up by itself, which is a fault. Every other wait is, whole.
 */
const largestGap = (list, turns) => {
  let gap = 0;
  for (let i = 1; i < list.length; i++) {
    const [a, b] = [list[i - 1].at, list[i].at];
    if (turns.between(a, b) > 4 || turns.worked(a, b) >= 1000) gap = Math.max(gap, b - a);
  }
  return gap;
};

test('the second stream turned on and off many times on a busy computer never stops the first', { timeout: 120000 }, async () => {
  const { LiveSession } = await loadSession();
  const ingest = await startIngest();
  const stores = memoryStores();
  const win = { once() {} };
  let session = null;
  // What the main process tells the window reaches it after the window gets round to it.
  const service = createLiveService({
    stores,
    send: (w, channel, payload) => { if (channel === 'live:status') setImmediate(() => session?.onStatus(payload)); },
    // A smaller queue than a real line's, so the slow line fills it in seconds.
    makePublisher: (o) => new RtmpPublisher({ ...o, maxQueueBytes: 512 * 1024 }),
  });
  const url = `rtmp://127.0.0.1:${ingest.port}/live2`;
  service.saveDestination({ platform: 'custom', name: 'Stream A', url, key: 'key-of-stream-a', shape: 'wide' });
  service.saveDestination({ platform: 'custom', name: 'Stream B', url, key: 'key-of-stream-b', shape: 'wide' });
  const streams = service.destinations();
  const [a, b] = streams.map((d) => d.id);
  const calls = [];
  const given = [];
  const shell = bridge(service, win, calls, given);
  const stopLoad = busy();
  const running = turnsGiven();
  const named = (key) => ingest.seen.connections.filter((c) => c.key === key);
  try {
    // A on, then Go live, as a person turns its icon on and presses Go live.
    let on = toggleStream([], streams, a);
    session = new LiveSession({ shell, media: {}, program: { canvas: { width: 1280, height: 720 } }, fps: 30, kbps: 4500 });
    await session.open({ ids: on, streams });
    const deadline = Date.now() + 15000;
    while (Date.now() < deadline && !(named('key-of-stream-a')[0]?.video.filter((v) => v.kind === 'key').length > 1)) await sleep(50);
    const cA = named('key-of-stream-a')[0];
    assert.ok(cA, 'the first stream connected');

    // The slow line: the ingest stops reading the first stream until the picture's bitrate comes down, then reads again.
    cA.sock.pause();
    const slowUntil = Date.now() + 15000;
    while (Date.now() < slowUntil && !(service.status().rates.wide.kbps < service.status().rates.wide.target)) await sleep(100);
    const lowered = service.status().rates.wide.kbps < service.status().rates.wide.target;
    cA.sock.resume();
    await sleep(1500);
    const fromHere = Date.now();

    // The second stream's icon, clicked on and off 24 times; some offs come before it has connected.
    // Each click is worked out as the bar works it out while live: from what the broadcast was last asked to send.
    // Halfway, the window's own list is put back to nothing, as a list a step behind would be; the clicks go on as before.
    for (let i = 0; i < 24; i++) {
      if (i === 12) on = [];
      on = toggleStream(session.wanted || on, streams, b);
      session.setOn(on, streams).catch(() => {});
      await sleep(i % 4 === 3 ? 5 : 30 + Math.random() * 700);
      on = toggleStream(session.wanted || on, streams, b);
      session.setOn(on, streams).catch(() => {});
      await sleep(30 + Math.random() * 400);
    }
    await session.queue;
    await sleep(2500);
    const upTo = Date.now();

    const status = service.status();
    const aNow = status.destinations.find((d) => d.id === a);
    const bNow = status.destinations.find((d) => d.id === b);
    const aFrames = cA.video.filter((v) => v.at >= fromHere && v.at <= upTo);
    // The pictures the main process was given to send in the same time. On a computer as busy as a whole test
    // run makes it, the stand-in encoder's 33 ms timer fires far less often than 30 times a second (B6, step 10),
    // so the first stream is measured against what there was to send, not against the clock.
    const givenFrames = given.filter((v) => v.at >= fromHere && v.at <= upTo);
    const gap = largestGap([{ at: fromHere }, ...aFrames, { at: upTo }], running);
    const bConns = named('key-of-stream-b');
    // How each connection of the second began: its configuration, then its first picture. One turned off within
    // milliseconds may be closed before its first picture, and has only the configuration.
    const bStarts = bConns.filter((c) => c.video.length).map((c) => [c.video[0].kind, c.video.find((v) => v.kind !== 'config')?.kind || 'none'].join(' '));
    const detail = JSON.stringify({ lowered, aConns: named('key-of-stream-a').length, aClosed: cA.closedAt, aFrames: aFrames.length, given: givenFrames.length, gap, bConns: bConns.length, bOpen: bConns.filter((c) => !c.closedAt).length, bStarts, aNow, bNow, stopA: calls.filter((c) => c[0] === 'stopOne' && c[1] === a).length });

    assert.ok(lowered, `the slow line brought the bitrate down first: ${detail}`);
    assert.deepEqual(session.on, [a], `the first stream is the one on at the end: ${detail}`);
    assert.equal(calls.filter((c) => c[1] === a && c[0] !== 'start').length, 0, `the first stream is never stopped or started again: ${detail}`);
    assert.equal(named('key-of-stream-a').length, 1, `the first stream keeps its one connection: ${detail}`);
    assert.equal(cA.closedAt, 0, `the first stream's connection is never closed: ${detail}`);
    assert.equal(aNow?.state, 'live', `the first stream is live at the end: ${detail}`);
    assert.ok(givenFrames.length >= 20, `there were pictures to send all along: ${detail}`);
    assert.ok(aFrames.length > givenFrames.length * 0.5, `the first stream is sent the pictures there were, all along: ${detail}`);
    assert.ok(gap < 3000, `no long wait between the first stream's pictures: ${detail}`);
    assert.ok(bConns.length >= 6, `the second stream connected again and again: ${detail}`);
    assert.ok(bStarts.every((s) => s === 'config key' || s === 'config none'), `each of the second stream's connections starts with its configuration and a key frame: ${detail}`);
    assert.ok(bStarts.filter((s) => s === 'config key').length >= 6, `most of the second stream's connections were sent pictures: ${detail}`);
    assert.equal(bConns.filter((c) => !c.closedAt).length, 0, `every connection of the second stream is closed once it is off: ${detail}`);
    assert.equal(bNow, undefined, `the second stream is off the broadcast at the end: ${detail}`);
    // Unpublished politely once live (it was sent pictures). One turned off between asking to publish and the
    // server's answer is not live yet, and is closed without it (packages/stream/src/rtmp.js close).
    assert.ok(bConns.filter((c) => c.video.length).every((c) => c.commands.includes('FCUnpublish')), `each connection of the second that went live is unpublished: ${detail}`);
  } finally {
    await session?.end().catch(() => {});
    await stopLoad();
    running.stop();
    for (const c of ingest.seen.connections) c.sock.destroy();
    await new Promise((r) => ingest.server.close(r));
  }
});

test('a slow receiver, one that stops reading and one that closes at once, turned on and off beside it, never stop the first', { timeout: 300000 }, async () => {
  const { LiveSession } = await loadSession();
  const ingest = await startIngest({ 'key-slow': 'slow', 'key-deaf': 'deaf', 'key-shuts': 'shuts' });
  const stores = memoryStores();
  const lines = [];
  let session = null;
  const service = createLiveService({
    stores,
    send: (w, channel, payload) => { if (channel === 'live:status') setImmediate(() => session?.onStatus(payload)); },
    makePublisher: (o) => new RtmpPublisher({ ...o, maxQueueBytes: 512 * 1024 }),
    write: (line) => lines.push(line),
  });
  const url = `rtmp://127.0.0.1:${ingest.port}/live2`;
  for (const key of ['key-first', 'key-slow', 'key-deaf', 'key-shuts']) service.saveDestination({ platform: 'custom', name: key.slice(4), url, key, shape: 'wide' });
  const streams = service.destinations();
  const [first, ...others] = streams.map((d) => d.id);
  const calls = [];
  const given = [];
  // More of both can be asked for by hand: RUTBA_LOAD_TURNS and RUTBA_LOAD_WORKERS.
  const turns = Number(process.env.RUTBA_LOAD_TURNS) || 24;
  const stopLoad = busy({ workers: Number(process.env.RUTBA_LOAD_WORKERS) || 2 });
  const running = turnsGiven();
  const firsts = () => ingest.seen.connections.filter((c) => c.key === 'key-first');
  try {
    session = new LiveSession({ shell: bridge(service, { once() {} }, calls, given), media: {}, program: { canvas: { width: 1280, height: 720 } }, fps: 30, kbps: 4500 });
    await session.open({ ids: [first], streams });
    const deadline = Date.now() + 15000;
    while (Date.now() < deadline && !(firsts()[0]?.video.filter((v) => v.kind === 'key').length > 1)) await sleep(50);
    assert.ok(firsts()[0], 'the first stream connected');
    const fromHere = Date.now();
    for (let i = 0; i < turns; i++) {
      // The window's list comes without the first stream, or with it keyless, now and then (B136).
      const seen = i % 5 === 2 ? streams.slice(1) : i % 5 === 4 ? streams.map((d) => (d.id === first ? { ...d, hasKey: false } : d)) : streams;
      const id = others[Math.floor(Math.random() * others.length)];
      session.setOn(toggleStream(session.wanted, seen, id, { open: true }), seen, { why: 'stream pressed' }).catch(() => {});
      await sleep(i % 4 === 3 ? 5 : 30 + Math.random() * 600);
    }
    await session.queue;
    await sleep(1000);
    const upTo = Date.now();
    const cA = firsts()[0];
    const frames = cA.video.filter((v) => v.at >= fromHere && v.at <= upTo);
    const givenFrames = given.filter((v) => v.at >= fromHere && v.at <= upTo);
    const gap = largestGap([{ at: fromHere }, ...frames, { at: upTo }], running);
    const detail = JSON.stringify({ turns, frames: frames.length, given: givenFrames.length, gap, firsts: firsts().length, all: ingest.seen.connections.length });
    if (process.env.RUTBA_LOAD_TURNS) console.log(detail);
    assert.ok(session.on.includes(first), `the first stream is still on: ${detail}`);
    assert.equal(calls.filter((c) => c[1] === first && c[0] !== 'start').length, 0, `it is never stopped or started again: ${detail}`);
    assert.equal(firsts().length, 1, `it keeps its one connection: ${detail}`);
    assert.equal(cA.closedAt, 0, `which is never closed: ${detail}`);
    assert.ok(frames.length > givenFrames.length * 0.5, `it is sent the pictures there were: ${detail}`);
    assert.ok(givenFrames.length >= 20 && gap < 3000, `all along: ${detail}`);
    // What was written down accounts for every stream's coming and going, and holds no key and no address.
    const text = JSON.stringify(lines);
    assert.ok(lines.some((l) => l.what === 'left' && l.why === 'stream pressed'), 'who asked is written');
    assert.ok(lines.some((l) => l.what === 'dropped'), 'and a line that dropped');
    assert.equal(lines.filter((l) => l.stream === first.slice(0, 8) && l.what !== 'joined' && l.what !== 'live' && !/keep/.test(l.what)).length, 0, 'nothing but its start for the first');
    assert.ok(!/key-(first|slow|deaf|shuts)|rtmp:|live2/.test(text), 'no key and no address');
  } finally {
    await session?.end().catch(() => {});
    await stopLoad();
    running.stop();
    for (const c of ingest.seen.connections) c.sock.destroy();
    await new Promise((r) => ingest.server.close(r));
  }
});
