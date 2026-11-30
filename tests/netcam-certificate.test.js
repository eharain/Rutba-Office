// A network camera on rtsps with a certificate of its own making (B24): no
// authority on this computer vouches for it, so the reader sends nothing over
// that connection until the person has said yes to that certificate. The
// person is shown whose it is and its fingerprint, and asked once; a yes is
// kept with that camera, for that certificate alone; a camera that shows
// another certificate afterwards is asked about again, and told it changed.
// Nothing is trusted silently, and there is no "trust every certificate".
//
// The camera is the tests' own (tests/netcam-server.js) on this computer's
// loopback, answering on TLS with a certificate made for the run
// (tests/talk-door-stand-in.js); there is no real camera.

import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { RtspReader, checkCertificate } from '../packages/netcam/src/index.js';
import { createNetCameras } from '../apps/desktop/main/net-cameras.js';
import { startCamera, makeSps, makePps, makeSlice } from './netcam-server.js';
import { selfSigned } from './talk-door-stand-in.js';

const SPS = makeSps({ width: 1280, height: 720 });
const PPS = makePps();
/** The fingerprint as the person is shown it: SHA-256, the pairs of hex digits apart by colons. */
const shownAs = (pin) => pin.toUpperCase().match(/../g).join(':');

async function until(check, ms = 5000) {
  const end = Date.now() + ms;
  while (!(await check())) {
    if (Date.now() > end) throw new Error('waited too long');
    await new Promise((r) => setTimeout(r, 10));
  }
}

function fakeStores() {
  const kept = new Map();
  const secret = new Map();
  return {
    kept,
    settings: { get: (k, d) => (kept.has(k) ? structuredClone(kept.get(k)) : d), set: (k, v) => kept.set(k, structuredClone(v)) },
    secrets: { available: () => true, get: (k) => secret.get(k) ?? null, set: (k, v) => secret.set(k, v), delete: (k) => secret.delete(k) },
  };
}

function fakeWindow() {
  const win = new EventEmitter();
  win.isDestroyed = () => false;
  win.webContents = new EventEmitter();
  return win;
}

test('the reader sends nothing to a camera whose certificate it cannot check, and says whose it is and its fingerprint', async () => {
  const own = selfSigned({ names: ['porch-camera'] });
  const camera = await startCamera({ tls: own, sprop: [SPS, PPS], auth: { scheme: 'digest', algorithm: 'MD5', user: 'admin', password: 'right' } });
  try {
    assert.match(camera.url, /^rtsps:/);
    const reader = new RtspReader({ url: camera.url, user: 'admin', password: 'right', timeoutMs: 3000 });
    const err = await reader.start().then(() => null, (e) => e);
    assert.equal(err?.code, 'certificate-unknown');
    assert.equal(err.certificate.fingerprint, shownAs(own.pin), 'the fingerprint of the certificate the camera showed');
    assert.equal(err.certificate.subject, 'porch-camera', 'and whose it is');
    assert.ok(err.certificate.validTo, 'and until when');
    assert.equal(camera.requests.length, 0, 'not even the first question was sent, so no sign-in went to it');

    // Trusted: that certificate, and that alone, is read.
    const trusted = new RtspReader({ url: camera.url, user: 'admin', password: 'right', trusted: shownAs(own.pin), timeoutMs: 3000 });
    const units = [];
    trusted.on('unit', (u) => units.push(u));
    const info = await trusted.start();
    assert.equal(info.codec, 'H264');
    camera.send([SPS, PPS, makeSlice({ key: true, size: 2000 })], { timestamp: 0 });
    await until(() => units.length === 1);
    assert.equal(units[0].key, true, 'the picture comes over the trusted certificate');
    trusted.stop();

    // A fingerprint trusted before that is not the one shown: asked again, and said to have changed.
    const other = selfSigned({ names: ['porch-camera'] });
    const changed = new RtspReader({ url: camera.url, user: 'admin', password: 'right', trusted: shownAs(other.pin), timeoutMs: 3000 });
    const err2 = await changed.start().then(() => null, (e) => e);
    assert.equal(err2?.code, 'certificate-changed');
    assert.equal(err2.certificate.fingerprint, shownAs(own.pin), 'the one shown now, for the person to check');
  } finally {
    await camera.close();
  }
});

test('a certificate this computer can check needs no question; one with nothing to show cannot be trusted', () => {
  assert.equal(checkCertificate({ authorized: true }), null);
  assert.equal(checkCertificate({ authorized: false, getPeerCertificate: () => ({}) })?.code, 'certificate');
  assert.equal(checkCertificate({ authorized: false, getPeerCertificate: () => ({}) }, 'AA')?.code, 'certificate', 'a fingerprint trusted does not pass a certificate with none');
});

test('the person is asked once, a yes is kept for that camera and that certificate only, and a changed one is asked about again', async () => {
  const own = selfSigned({ names: ['porch-camera'] });
  const camera = await startCamera({ tls: own, sprop: [SPS, PPS] });
  const stores = fakeStores();
  const got = [];
  const cameras = createNetCameras({ stores, send: (win, event, payload) => got.push({ win, event, payload }), retrySeconds: [0.05] });
  const states = (win) => got.filter((g) => g.win === win && g.event === 'camera:state').map((g) => g.payload);
  const frames = (win) => got.filter((g) => g.win === win && g.event === 'camera:frame');
  try {
    const { id } = cameras.cameraSave({ url: camera.url, name: 'Porch' }).camera;
    const win = fakeWindow();
    cameras.cameraOpen({ id }, win);
    await until(() => states(win).at(-1)?.status === 'failed');
    const asked = states(win).at(-1);
    assert.equal(asked.code, 'certificate-unknown');
    assert.equal(asked.certificate.fingerprint, shownAs(own.pin));
    assert.equal(camera.requests.length, 0, 'nothing was sent to it');
    await new Promise((r) => setTimeout(r, 300));
    assert.equal(states(win).filter((s) => s.status === 'connecting').length, 1, 'asked once: not tried again by itself');
    const listed = cameras.cameraList().find((c) => c.id === id);
    assert.deepEqual([listed.certificate?.fingerprint, listed.changed, listed.trusted], [shownAs(own.pin), false, undefined], 'its details show the certificate to be asked about');

    // A yes to a fingerprint other than the one shown is not taken.
    const other = selfSigned({ names: ['porch-camera'] });
    assert.deepEqual(cameras.cameraTrust({ id, fingerprint: shownAs(other.pin) }), { ok: false, reason: 'changed' });
    assert.deepEqual(cameras.cameraTrust({ id: 'not-a-camera', fingerprint: shownAs(own.pin) }), { ok: false, reason: 'missing' });
    assert.equal(stores.kept.get('cameras.list')[0].cert, undefined, 'nothing kept');

    // The yes: kept for this camera and this certificate, and the camera read.
    const yes = cameras.cameraTrust({ id, fingerprint: shownAs(own.pin).toLowerCase() });
    assert.equal(yes.ok, true);
    assert.equal(stores.kept.get('cameras.list')[0].cert, shownAs(own.pin), 'the fingerprint kept with that camera');
    assert.equal(yes.cameras.find((c) => c.id === id).trusted, true);
    await until(() => camera.players.size === 1);
    camera.send([SPS, PPS, makeSlice({ key: true, size: 2000 })], { timestamp: 0 });
    await until(() => states(win).at(-1)?.status === 'live');
    assert.equal(frames(win).length, 1);
    assert.equal(cameras.cameraTrust({ id, fingerprint: shownAs(own.pin) }).ok, false, 'there is nothing to say yes to while it is read');

    // The camera is given another certificate: the next connection is not read, and the person told it changed.
    const next = selfSigned({ names: ['porch-camera'] });
    camera.setCertificate(next);
    camera.cut();
    await until(() => states(win).at(-1)?.code === 'certificate-changed');
    const changed = states(win).at(-1);
    assert.equal(changed.status, 'failed');
    assert.equal(changed.certificate.fingerprint, shownAs(next.pin), 'the new one, for the person to check');
    assert.equal(stores.kept.get('cameras.list')[0].cert, shownAs(own.pin), 'the old yes is not moved to the new certificate');
    assert.equal(cameras.cameraList().find((c) => c.id === id).changed, true);

    // Another address is another camera: what was trusted is not carried to it.
    cameras.cameraSave({ id, url: camera.url.replace('/stream1', '/stream2') });
    assert.equal(stores.kept.get('cameras.list')[0].cert, undefined);
  } finally {
    cameras.closeCameras();
    await camera.close();
  }
});
