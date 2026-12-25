// A call between two whose line is lost or poor (Office 2.31, S87;
// renderer/apps/talk/call.js): it is joined again by itself with the same
// keys, it goes on when only the introducer let go of it, and with an Office
// that knows nothing of this it ends as it always did. Run on a stand-in for
// WebRTC, the introducer played by a few lines that keep its rules.

import test from 'node:test';
import assert from 'node:assert/strict';
import { fakeRtc } from './talk-fake-rtc.js';
import { Call, carriedAgain, safetyCode } from '../apps/desktop/renderer/apps/talk/call.js';
import { carriedAgain as carriedAgainMain } from '../apps/desktop/main/talk-conversations.js';

const ID = 'c0123456789abcdef01234567';
const settle = async () => { for (let i = 0; i < 40; i++) await null; await new Promise((r) => { setImmediate(r); }); };

/** Two people in a call. `old`: the other end is an Office that puts no line of its own in a set-up and heeds no update. */
async function inCall({ old = false } = {}) {
  const rtc = fakeRtc({ prints: true });
  Object.defineProperty(globalThis, 'navigator', { value: { mediaDevices: { getUserMedia: rtc.getUserMedia } }, configurable: true, writable: true });
  globalThis.RTCPeerConnection = rtc.PeerConnection;
  globalThis.MediaStream = rtc.MediaStream;
  const ends = {};
  const hub = { down: false, live: new Set(), log: [] };
  const plain = (m) => (old && m.sdp ? { ...m, sdp: m.sdp.replace(/^a=x-rutba.*\r\n/gm, '') } : m);
  // As a real one: a message is passed on, and nobody waits for what the other side does with it.
  const from = (me) => async (m) => {
    if (hub.down) throw new Error('Talk is not connected.');
    const to = ends[me === 'A' ? 'B' : 'A'];
    hub.log.push(`${me} ${m.type}${m.kind ? ` ${m.kind}` : ''}`);
    if (m.type === 'call.offer') {
      assert.match(m.callId, /^[\w-]{8,64}$/, 'an id the introducer takes');
      assert.ok(!hub.live.has(m.callId), 'and never one it carries');
      hub.live.add(m.callId);
      if (carriedAgain(m.callId)) hub.taken = to.resume({ callId: m.callId, from: { id: me }, sdp: m.sdp });
      else { ends.B = make('B', { callId: m.callId, outgoing: false }); ends.B.offer = plain(m); }
    } else if (!hub.live.has(m.callId)) { if (m.type !== 'call.end') ends[me].letGoOf(); } else if (m.type === 'call.answer') to.answered(plain(m).sdp);
    else if (m.type === 'call.update') { if (!old) to.update(m); } else if (m.type === 'call.candidate') to.candidate(m.candidate);
    else if (m.type === 'call.end') { hub.live.delete(m.callId); if (to.callId === m.callId) to.end(m.reason, { tell: false }); }
  };
  const make = (me, o) => new Call({ shell: { talk: { callSetup: async () => ({ iceServers: [] }), send: from(me) } }, peer: { id: me === 'A' ? 'B' : 'A', name: '' }, video: true, onChange: () => {}, there: () => !hub.down, ...o });
  ends.A = make('A', { callId: ID, outgoing: true });
  await ends.A.place();
  await ends.B.answer(ends.B.offer);
  await settle();
  assert.deepEqual([ends.A.state, ends.B.state], ['connected', 'connected']);
  const both = (what) => { for (const k of ['A', 'B']) ends[k].pc[what](); };
  return { rtc, hub, both, a: ends.A, b: ends.B, done: () => { for (const c of [ends.A, ends.B]) c.end('hung-up', { tell: false }); } };
}

test('a call whose line is lost is joined again by itself, over the same connection and with the same code', async () => {
  const { rtc, hub, both, a, b, done } = await inCall();
  const code = a.code;
  assert.ok(code && code === b.code);
  hub.log.length = 0;
  both('quiet');
  await settle();
  assert.deepEqual([a.state, a.lineNow(), hub.log.length], ['connected', '', 0], 'a short gap closes by itself and is not shown');
  both('fail');
  await settle();
  assert.deepEqual(hub.log, ['A call.update offer', 'B call.update answer'], 'only the caller asks');
  assert.equal(a.pc.restarts, 1, 'for a new way');
  assert.deepEqual([a.state, b.state, a.lineNow(), b.lineNow()], ['connected', 'connected', '', '']);
  assert.equal(rtc.pcs.length, 2, 'no new connection, so no new keys');
  assert.equal(await safetyCode(a.pc.localDescription.sdp, a.pc.remoteDescription.sdp), code);
  done();
});

test('while it is being joined again the screen says so, and when nothing comes of it the call ends', async () => {
  const { rtc, both, a, b, done } = await inCall();
  rtc.line.opens = false;
  both('fail');
  await settle();
  assert.deepEqual([a.lineNow(), b.lineNow()], ['again', 'again']);
  await a.tick(Date.now() + 46000);
  assert.deepEqual([a.state, a.reason, b.state], ['ended', 'failed', 'ended']);
  done();
});

test('an answer to an asking before the last one is not heeded', async () => {
  const { rtc, both, a, done } = await inCall();
  rtc.line.opens = false;
  both('fail');
  await settle();
  a.waiting = true;
  a.asked = 2;
  const had = a.pc.remoteDescription;
  await a.update({ kind: 'answer', sdp: had.sdp.replace(/rejoin:\d+/, 'rejoin:1') });
  assert.equal(a.pc.remoteDescription, had);
  done();
});

test('a set-up with other keys is not taken for this call', async () => {
  const { a, b, done } = await inCall();
  const other = 'offer:1\r\na=fingerprint:sha-256 EE:EE\r\na=x-rutba-rejoin:1\r\n';
  const had = b.pc.remoteDescription;
  await b.update({ kind: 'offer', sdp: other });
  assert.equal(b.pc.remoteDescription, had);
  const real = a.pc.localDescription.sdp;
  assert.equal(b.resume({ callId: `${ID}-again-1`, from: { id: 'A' }, sdp: other }), false);
  assert.equal(b.resume({ callId: `${ID}-again-1`, from: { id: 'C' }, sdp: real }), false, 'from somebody else');
  assert.equal(b.resume({ callId: 'cffffffffffffffffffffffff-again-1', from: { id: 'A' }, sdp: real }), false, 'another call');
  assert.equal(b.resume({ callId: ID, from: { id: 'A' }, sdp: real }), false);
  assert.equal(b.callId, ID);
  done();
});

test('the introducer lets go of the call: it goes on, and is carried again without a ring', async () => {
  const { hub, a, b, done } = await inCall();
  hub.live.clear();
  assert.ok(a.letGoOf() && b.letGoOf());
  assert.deepEqual([a.state, b.state], ['connected', 'connected']);
  await a.tick();
  await settle();
  assert.equal(hub.taken, true);
  assert.deepEqual([a.callId, b.callId, a.alone, b.alone], [`${ID}-again-1`, `${ID}-again-1`, false, false]);
  assert.equal(a.pc.restarts, 0, 'the line was never lost, so the way is left as it is');
  // A second time goes on from the first name.
  hub.live.clear();
  a.letGoOf(); b.letGoOf();
  await a.tick(Date.now() + 13000);
  await settle();
  assert.equal(b.callId, `${ID}-again-2`);
  done();
});

test('line and introducer lost together: asked once the introducer is there again', async () => {
  const { hub, both, a, b, done } = await inCall();
  hub.down = true;
  hub.live.clear();
  a.letGoOf(); b.letGoOf();
  both('fail');
  await a.tick(Date.now() + 5000);
  assert.deepEqual([a.state, a.lineNow(), a.asked], ['connected', 'again', 0]);
  hub.down = false;
  await a.tick(Date.now() + 9000);
  await settle();
  assert.deepEqual([a.lineNow(), b.lineNow(), b.callId, a.pc.restarts], ['', '', `${ID}-again-1`, 1]);
  done();
});

test('the other side is told when this side\'s picture is held back, and when it is sent again', async () => {
  const { hub, a, b, done } = await inCall();
  const figures = (room, lost = 0) => { a.pc.figures = [{ type: 'candidate-pair', nominated: true, availableOutgoingBitrate: room * 1000 }, { type: 'remote-inbound-rtp', fractionLost: lost, timestamp: performance.timeOrigin + performance.now() }]; };
  figures(60, 0.1);
  hub.log.length = 0;
  let at = Date.now();
  for (let i = 0; i < 6; i++) await a.tick(at += 1000);
  await settle();
  assert.deepEqual([a.lineNow(), b.theirsHeld, b.state], ['held', true, 'connected']);
  figures(1000);
  for (let i = 0; i < 14; i++) await a.tick(at += 1000);
  await settle();
  assert.equal(b.theirsHeld, false);
  assert.equal(hub.log.length, 2, 'said once each');
  done();
});

test('the other side hung up while nothing could say so: the call ends', async () => {
  const { a, done } = await inCall();
  a.pc.getSenders = () => [{ transport: { state: 'closed' } }];
  await a.tick();
  assert.deepEqual([a.state, a.reason], ['ended', 'hung-up']);
  done();
});

test('with an Office that does not know of this, a lost call ends as it always did, and it is asked nothing', async () => {
  const { hub, a, b, done } = await inCall({ old: true });
  assert.equal(a.knows, false);
  assert.equal(a.letGoOf(), false);
  hub.log.length = 0;
  a.pc.quiet();
  assert.equal(a.state, 'connected');
  a.pc.fail();
  await settle();
  assert.deepEqual([a.state, a.reason, b.state], ['ended', 'failed', 'ended']);
  assert.deepEqual(hub.log, ['A call.end']);
  done();
});

test('a call carried again is known by its name, the same in the window and behind it', () => {
  for (const [id, yes] of [[ID, false], [`${ID}-again-1`, true], [`${ID}-again-12`, true], [`${ID}-again-`, false], ['', false], [null, false]]) {
    assert.equal(carriedAgain(id), yes, String(id));
    assert.equal(carriedAgainMain(id), yes, String(id));
  }
});
