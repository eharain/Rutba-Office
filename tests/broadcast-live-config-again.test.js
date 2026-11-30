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
