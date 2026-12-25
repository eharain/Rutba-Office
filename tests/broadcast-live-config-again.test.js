// The picture's configuration is sent again when the encoder gives a new one
// (B6). Set again for a new bitrate, an encoder may describe the picture
// anew; frames read with the old description would not decode, and the
// streams that join later are given the newest one the main process kept.
// Here a stand-in for WebCodecs' VideoEncoder gives the descriptions; nothing
// is encoded or shown.

import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const here = path.dirname(fileURLToPath(import.meta.url));

async function loadLive() {
  const out = await esbuild.build({
    entryPoints: [path.join(here, '../apps/desktop/renderer/apps/broadcast/live.js')],
    bundle: true,
    format: 'esm',
    platform: 'node',
    write: false,
    logLevel: 'silent',
    plugins: [{
      name: 'stubs',
      setup(b) {
        b.onResolve({ filter: /^@rutba\/office-ui$/ }, () => ({ path: 'ui', namespace: 'stub' }));
        b.onLoad({ filter: /^ui$/, namespace: 'stub' }, () => ({ contents: 'export const t = (s) => s;', loader: 'js' }));
      },
    }],
  });
  return import(`data:text/javascript;base64,${Buffer.from(out.outputFiles[0].text).toString('base64')}`);
}

/** A stand-in encoder: each frame is given back at once, with the description of the configuration it was last set to. */
class FakeVideoEncoder {
  static made = [];
  constructor({ output }) { this.output = output; this.state = 'unconfigured'; this.encodeQueueSize = 0; FakeVideoEncoder.made.push(this); }
  configure(config) { this.config = config; this.state = 'configured'; this.fresh = true; }
  encode(frame, { keyFrame }) {
    const description = this.config.description || new Uint8Array([1, 0x64, 0, 0x1f, this.config.bitrate / 1000000]);
    const meta = this.fresh || keyFrame ? { decoderConfig: { description: description.buffer.slice(0) } } : {};
    this.fresh = false;
    this.output({ timestamp: frame.timestamp, byteLength: 4, type: keyFrame ? 'key' : 'delta', copyTo: (d) => d.set([0, 0, 0, 1]) }, meta);
  }
  async flush() {}
  close() { this.state = 'closed'; }
}

test('a configuration is sent once while it stays the same, and again, before the next frame, once it changes', async () => {
  const { LiveEncoder, newConfig } = await loadLive();
  globalThis.VideoEncoder = FakeVideoEncoder;
  globalThis.VideoFrame = class { constructor(cv, { timestamp }) { this.timestamp = timestamp; } close() {} };
  try {
    const sent = [];
    const shell = { live: { send: async (p) => { sent.push(p); return { live: 1 }; } } };
    let draw = null;
    const program = { canvas: { width: 1280, height: 720 }, onFrame: (fn) => { draw = fn; return () => { draw = null; }; } };
    const enc = new LiveEncoder({ shell, program, t0: 0 });
    await enc.start({ video: { config: { codec: 'avc1.64001f', bitrate: 4000000, framerate: 30 }, hardware: false } });
    for (let i = 0; i < 5; i++) draw({});
    enc.askKey();
    for (let i = 0; i < 3; i++) draw({});
    const configs = () => sent.filter((p) => p.config);
    assert.equal(configs().length, 1, 'the same description given again with a key frame is not sent again');
    assert.equal(sent[0].config, true, 'the configuration comes first');

    // A new bitrate: the encoder is set again and describes the picture anew.
    enc.setBitrate(2000);
    const before = sent.length;
    draw({});
    assert.equal(configs().length, 2, 'the changed description is sent');
    assert.equal(sent[before].config, true, 'before the frame made with it');
    assert.deepEqual([...sent[before].data], [1, 0x64, 0, 0x1f, 2]);
    assert.equal(sent[before + 1].key, true, 'and the next frame is a key frame');
    for (let i = 0; i < 4; i++) draw({});
    assert.equal(configs().length, 2, 'and not again while it stays the same');
    await enc.stop();

    assert.equal(newConfig(null, new Uint8Array([1, 2])).length, 2);
    assert.equal(newConfig(new Uint8Array([1, 2]), new Uint8Array([1, 2]).buffer), null);
    assert.deepEqual([...newConfig(new Uint8Array([1, 2]), new DataView(new Uint8Array([9, 1, 3]).buffer, 1))], [1, 3]);
  } finally {
    delete globalThis.VideoEncoder;
    delete globalThis.VideoFrame;
  }
});

test('for a very poor line one picture in two is made, at half the pictures a second, and all of them again after (S73)', async () => {
  const { LiveEncoder } = await loadLive();
  globalThis.VideoEncoder = FakeVideoEncoder;
  globalThis.VideoFrame = class { constructor(cv, { timestamp }) { this.timestamp = timestamp; } close() {} };
  try {
    const sent = [];
    const shell = { live: { send: async (p) => { sent.push(p); return { live: 1 }; } } };
    let draw = null;
    const program = { canvas: { width: 1280, height: 720 }, onFrame: (fn) => { draw = fn; return () => { draw = null; }; } };
    const enc = new LiveEncoder({ shell, program, t0: 0 });
    await enc.start({ video: { config: { codec: 'avc1.64001f', bitrate: 1000000, framerate: 30 }, hardware: false } });
    const made = (n) => { const was = enc.stats.frames; for (let i = 0; i < n; i++) draw({}); return enc.stats.frames - was; };
    assert.equal(made(10), 10);
    enc.setBitrate(1000, 2); // only the pictures change
    assert.equal(enc.video.config.framerate, 15);
    const from = sent.length;
    assert.equal(made(10), 5);
    assert.equal(sent.slice(from).find((p) => !p.config).key, true, 'the first picture made is a key frame');
    assert.equal(enc.stats.dropped, 0, 'left out on purpose is not dropped');
    enc.setBitrate(500, 2);
    assert.equal(enc.video.config.bitrate, 500000);
    enc.setBitrate(1000);
    assert.equal(enc.video.config.framerate, 30);
    assert.equal(made(10), 10);
    await enc.stop();
  } finally {
    delete globalThis.VideoEncoder;
    delete globalThis.VideoFrame;
  }
});

test('the sound goes to another rate, and is described again only when it changed (S82)', async () => {
  const { LiveSound, chooseLiveAudio } = await loadLive();
  const support = [];
  globalThis.AudioEncoder = class {
    static async isConfigSupported(c) { support.push(c.bitrate); return { supported: c.bitrate !== 64000 }; }
    constructor({ output }) { this.output = output; this.state = 'unconfigured'; this.set = []; this.held = 0; }
    configure(c) { assert.equal(this.held, 0, 'emptied before it is set again, or sound is left out'); this.set.push(c.bitrate); this.state = 'configured'; }
    encode(data) {
      this.held += 1;
      // The same description at 128 and 96, and another at 64.
      const description = new Uint8Array(this.set.at(-1) === 64000 ? [0x12, 0x10] : [0x11, 0x90]).buffer;
      this.output({ timestamp: data.timestamp, byteLength: 2, copyTo: (d) => d.set([1, 2]) }, { decoderConfig: { description } });
    }
    async flush() { this.held = 0; }
    close() { this.state = 'closed'; }
  };
  globalThis.AudioData = class { constructor(o) { Object.assign(this, o); } close() {} };
  let give = null;
  globalThis.MediaStreamTrackProcessor = class { constructor() { this.readable = { getReader: () => ({ read: () => new Promise((r) => { give = r; }), cancel: async () => give?.({ done: true }) }) }; } };
  try {
    assert.deepEqual((await chooseLiveAudio()).rates, [128, 96], 'only the rates this computer makes');
    const sent = [];
    const shell = { live: { send: async (p) => { sent.push(p); } } };
    const sound = new LiveSound({ shell, rig: { mix: () => null, silence: () => ({ stop() {} }) }, t0: performance.now() });
    sound.start();
    let n = 0;
    const pieces = async (count) => {
      for (let i = 0; i < count; i++) {
        give({ done: false, value: { timestamp: n * 20000, format: 's16', numberOfFrames: 960, sampleRate: 48000, numberOfChannels: 2, allocationSize: () => 3840, copyTo() {}, close() {} } });
        n += 1;
        await new Promise((r) => setTimeout(r, 0));
      }
    };
    const configs = () => sent.filter((p) => p.config).map((p) => [...p.data]);
    await pieces(110); // the clock holds the first pieces back until it knows the pace
    assert.deepEqual(configs(), [[0x11, 0x90]]);
    sound.setBitrate(96);
    await pieces(3);
    assert.deepEqual(sound.audio.set, [128000, 96000]);
    assert.equal(configs().length, 1, 'the same description is not sent again');
    const before = sent.length;
    sound.setBitrate(64);
    sound.setBitrate(64);
    await pieces(3);
    assert.deepEqual(sound.audio.set, [128000, 96000, 64000]);
    assert.deepEqual(configs(), [[0x11, 0x90], [0x12, 0x10]]);
    assert.equal(sent[before].config, true, 'before the sound made with it');
    assert.equal(sent.filter((p) => !p.config).length, 116, 'and no piece is lost');
    await sound.stop();
  } finally {
    delete globalThis.AudioEncoder;
    delete globalThis.AudioData;
    delete globalThis.MediaStreamTrackProcessor;
  }
});

test('sound lost earlier is not counted a second time when the rate changes: the sound stays with the picture (S82)', async () => {
  const { LiveSound } = await loadLive();
  // As the real one does: what it makes is stamped by counting, from the first piece given after it was emptied.
  globalThis.AudioEncoder = class {
    constructor({ output }) { this.output = output; this.state = 'unconfigured'; this.next = null; }
    configure() { this.state = 'configured'; }
    encode(data) {
      this.next ??= data.timestamp;
      this.output({ timestamp: this.next, byteLength: 2, copyTo: () => {} }, {});
      this.next += 20000;
    }
    async flush() { this.next = null; }
    close() { this.state = 'closed'; }
  };
  const piece = (o) => ({
    format: 'f32-planar', numberOfFrames: 960, sampleRate: 48000, numberOfChannels: 2, ...o,
    allocationSize: () => 960 * 4, copyTo: (to, { planeIndex }) => to.fill(planeIndex + 1), close() {},
  });
  const copies = [];
  globalThis.AudioData = class { constructor(o) { copies.push(o); return piece(o); } };
  let give = null;
  globalThis.MediaStreamTrackProcessor = class { constructor() { this.readable = { getReader: () => ({ read: () => new Promise((r) => { give = r; }), cancel: async () => give?.({ done: true }) }) }; } };
  const { now } = performance;
  let at = 0;
  performance.now = () => at;
  try {
    const sent = [];
    const shell = { live: { send: async (p) => { sent.push(p); } } };
    const sound = new LiveSound({ shell, rig: { mix: () => null, silence: () => ({ stop() {} }) }, t0: 0 });
    sound.start();
    const pieces = async (count) => {
      for (let i = 0; i < count; i++) {
        at += 20;
        give({ done: false, value: piece({ timestamp: 5e6 + at * 1000 }) });
        await new Promise((r) => setImmediate(r));
      }
    };
    const off = () => at - sent.at(-1).timestamp;
    await pieces(110);
    const usual = off();
    at += 8000; // the window was held up, and eight seconds of sound were lost
    await pieces(10);
    assert.ok(Math.abs(off() - usual) <= 2, `with the picture after a loss: ${off()}`);
    for (const kbps of [96, 128]) {
      const from = sent.length;
      sound.setBitrate(kbps);
      await pieces(10);
      const stamps = sent.slice(from - 1).map((p) => p.timestamp);
      assert.ok(stamps.slice(1).every((x, i) => x - stamps[i] >= 18 && x - stamps[i] <= 22), `steady at ${kbps}: ${stamps}`);
      assert.ok(Math.abs(off() - usual) <= 2, `with the picture at ${kbps}: ${off()}`);
    }
    // Only the first piece after each change is given again under the count, whole.
    assert.equal(copies.length, 2);
    assert.deepEqual([copies[0].data.length, copies[0].data[0], copies[0].data.at(-1)], [960 * 4 * 2, 1, 2]);
    await sound.stop();
  } finally {
    performance.now = now;
    delete globalThis.AudioEncoder;
    delete globalThis.AudioData;
    delete globalThis.MediaStreamTrackProcessor;
  }
});
