// A network camera that sends H.265 (B10): the reader takes it where no H.264
// is offered, puts its frames back together from the packets RFC 7798 sends
// them in, and names the codec a decoder is configured by from the camera's
// own parameter sets. Whether a computer can show H.265 is the window's to
// find out (net-camera-window.test.js). The camera is the tests' own
// (tests/netcam-server.js) on this computer's loopback.

import test from 'node:test';
import assert from 'node:assert/strict';
import { H265Assembler, hevcInfo, hevcSpropSets, hevcReadable, splitAnnexB, RtspReader } from '../packages/netcam/src/index.js';
import { BitWriter, packetiseHevc, startCamera, makeSps, makePps } from './netcam-server.js';

const nal = (type, body = []) => Buffer.from([type << 1, 1, ...body]);

/** An H.265 sequence parameter set for this size, Main profile at this level, written by the standard's layout. */
function hevcSps({ width, height, level = 93, crop = [0, 0, 0, 0] }) {
  const w = new BitWriter();
  w.u(4, 0).u(3, 0).u(1, 1);
  w.u(2, 0).u(1, 0).u(5, 1).u(32, 0x60000000);
  w.u(8, 0x90);
  for (let i = 0; i < 5; i += 1) w.u(8, 0);
  w.u(8, level);
  w.ue(0).ue(1).ue(width).ue(height);
  if (crop.some(Boolean)) {
    w.u(1, 1);
    for (const c of crop) w.ue(c);
  } else w.u(1, 0);
  return Buffer.from([33 << 1, 1, ...w.bytes()]);
}

const VPS = nal(32, [0x0c, 0x01, 0xff, 0xff, 0x01, 0x60, 0, 0, 3, 0, 0x90, 0, 0, 3, 0, 0, 3, 0, 0x5d]);
const SPS = hevcSps({ width: 1920, height: 1088, crop: [0, 0, 0, 4] });
const PPS = nal(34, [0xc1, 0x72, 0xb4, 0x62, 0x40]);
const slice = (type, size, fill = 0x55) => Buffer.concat([nal(type), Buffer.alloc(size, fill)]);
const IDR = 19;
const CRA = 21;
const TRAIL = 1;
const RASL = 8;

const rtp = (assembler, nals, { timestamp, sequence, aggregate = false }) => {
  const out = [];
  for (const raw of packetiseHevc(nals, { timestamp, sequence, aggregate })) {
    out.push(...assembler.push({ sequence: raw.readUInt16BE(2), timestamp: raw.readUInt32BE(4), marker: Boolean(raw[1] & 0x80), payload: raw.subarray(12) }));
  }
  return out;
};

test('the codec and size an H.265 camera\'s parameter set names', () => {
  assert.deepEqual(hevcInfo(SPS), { codec: 'hev1.1.6.L93.90', width: 1920, height: 1080 });
  assert.deepEqual(hevcInfo(hevcSps({ width: 1280, height: 720, level: 120 })), { codec: 'hev1.1.6.L120.90', width: 1280, height: 720 });
  assert.equal(hevcInfo(PPS), null, 'not a sequence parameter set');
  assert.equal(hevcInfo(SPS.subarray(0, 8)), null, 'too short to name a codec');
  assert.deepEqual(hevcInfo(SPS.subarray(0, 20)), { codec: 'hev1.1.6.L93.90', width: 0, height: 0 }, 'cut short after its level: the name, no size');
});

test('frames are put back together from single, aggregated and cut packets, with the parameter sets in front of each key frame', () => {
  const a = new H265Assembler({ sets: [VPS, SPS, PPS] });
  assert.deepEqual(rtp(a, [slice(TRAIL, 300)], { timestamp: 0, sequence: 1 }), [], 'nothing before the first key frame');
  const [key] = rtp(a, [VPS, SPS, PPS, slice(IDR, 5000)], { timestamp: 3000, sequence: 2, aggregate: true });
  assert.equal(key.key, true);
  assert.deepEqual(key.config, { codec: 'hev1.1.6.L93.90', width: 1920, height: 1080 }, 'the codec rides on the first key frame');
  assert.deepEqual(splitAnnexB(key.data).map((n) => (n[0] >> 1) & 0x3f), [32, 33, 34, IDR]);
  assert.deepEqual(splitAnnexB(key.data)[3], slice(IDR, 5000), 'the cut unit whole again');
  const [delta] = rtp(a, [slice(TRAIL, 800)], { timestamp: 6000, sequence: 20 });
  assert.equal(delta, undefined, 'a gap in the packets: nothing until the next key frame');
  const [next] = rtp(a, [slice(IDR, 400)], { timestamp: 9000, sequence: 21 });
  assert.deepEqual(splitAnnexB(next.data).map((n) => (n[0] >> 1) & 0x3f), [32, 33, 34, IDR], 'the kept sets put in front of a key frame that came without them');
  assert.equal(next.config, undefined, 'the same sets: no new codec told');
  const [inter] = rtp(a, [slice(TRAIL, 200)], { timestamp: 12000, sequence: 22 });
  assert.deepEqual([inter.key, inter.timestamp - next.timestamp], [false, 33333]);

  const none = new H265Assembler();
  assert.deepEqual(rtp(none, [slice(IDR, 100)], { timestamp: 0, sequence: 1 }), [], 'a key frame with no parameter sets known cannot be shown');
});

test('started at a CRA, the pictures that lean on what came before it are left out until the next key frame', () => {
  const a = new H265Assembler({ sets: [VPS, SPS, PPS] });
  assert.equal(rtp(a, [slice(CRA, 600)], { timestamp: 0, sequence: 1 }).length, 1);
  assert.equal(rtp(a, [slice(RASL, 100)], { timestamp: 3000, sequence: 2 }).length, 0, 'RASL after the CRA it started at');
  assert.equal(rtp(a, [slice(TRAIL, 100)], { timestamp: 6000, sequence: 3 }).length, 1);
  assert.equal(rtp(a, [slice(CRA, 600)], { timestamp: 9000, sequence: 4 }).length, 1);
  assert.equal(rtp(a, [slice(RASL, 100)], { timestamp: 12000, sequence: 5 }).length, 1, 'after a CRA it did not start at, they are shown');
});

test('the parameter sets an H.265 camera names in its SDP, and the form that is not read', () => {
  const track = { fmtp: { 'sprop-vps': VPS.toString('base64'), 'sprop-sps': SPS.toString('base64'), 'sprop-pps': `${PPS.toString('base64')},@@` } };
  assert.deepEqual(hevcSpropSets(track), [VPS, SPS, PPS]);
  assert.equal(hevcReadable(track), true);
  assert.equal(hevcReadable({ fmtp: { 'sprop-max-don-diff': '0' } }), true);
  assert.equal(hevcReadable({ fmtp: { 'sprop-max-don-diff': '2' } }), false);
});

test('a camera that sends H.265 only is read as H.265; one that offers H.264 as well is read as H.264', async () => {
  const camera = await startCamera({ codec: 'H265' });
  try {
    const reader = new RtspReader({ url: camera.url, timeoutMs: 3000 });
    const configs = [];
    const units = [];
    reader.on('config', (c) => configs.push(c));
    reader.on('unit', (u) => units.push(u));
    const info = await reader.start();
    assert.equal(info.codec, 'H265');
    camera.send([VPS, SPS, PPS, slice(IDR, 4000)], { timestamp: 0, stap: true });
    camera.send([slice(TRAIL, 500)], { timestamp: 3000 });
    const end = Date.now() + 3000;
    while (units.length < 2 && Date.now() < end) await new Promise((r) => setTimeout(r, 10));
    assert.deepEqual(configs, [{ codec: 'hev1.1.6.L93.90', width: 1920, height: 1080 }]);
    assert.deepEqual(units.map((u) => u.key), [true, false]);
    reader.stop();
  } finally {
    await camera.close();
  }

  const both = await startCamera({ sprop: [makeSps({ width: 640, height: 360 }), makePps()] });
  try {
    const reader = new RtspReader({ url: both.url, timeoutMs: 3000 });
    assert.equal((await reader.start()).codec, 'H264');
    reader.stop();
  } finally {
    await both.close();
  }
});
