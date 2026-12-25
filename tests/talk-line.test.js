// What a call does when the line is poor (Office 2.31, S87): the rules in
// renderer/meeting/line.js driven with plain figures, and one connection
// watched by them (line-watch.js) on a stand-in for WebRTC. The sound comes
// first: the picture stops before the voice suffers, and comes back.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readLine, Steady, poorly, PictureRule, Rejoin, whoseLine, BOTH, NARROW } from '../apps/desktop/renderer/meeting/line.js';
import { LineWatch } from '../apps/desktop/renderer/meeting/line-watch.js';
import { fakeRtc } from './talk-fake-rtc.js';

const GOOD = { room: 1000, lost: 0 };
/** The rule asked once a second for so many seconds: when it first said other than it did. */
function run(rule, figures, from, secs) {
  const first = rule.sending;
  for (let s = 0; s <= secs; s++) if (rule.next(figures, from + s * 1000) !== first) return s;
  return null;
}

test('the figures are read out of what a connection tells about itself', () => {
  const report = (got, missed) => [
    { type: 'candidate-pair', nominated: false, availableOutgoingBitrate: 9e6 },
    { type: 'candidate-pair', nominated: true, availableOutgoingBitrate: 250400 },
    { type: 'remote-inbound-rtp', fractionLost: 0.02, age: 500 },
    { type: 'remote-inbound-rtp', fractionLost: 0.1, age: 900 },
    { type: 'inbound-rtp', kind: 'audio', packetsReceived: got, packetsLost: missed },
    { type: 'inbound-rtp', kind: 'video', packetsReceived: 999, packetsLost: 999 },
  ];
  const one = readLine(report(100, 0));
  assert.deepEqual(one, { room: 250, lost: 0.1, heard: 0, got: 100, missed: 0 });
  const two = readLine(report(190, 10), one);
  assert.equal(two.heard, 0.1, 'only what went missing since the last look, and only of the voice');
  assert.deepEqual(readLine([]), { room: null, lost: 0, heard: 0, got: 0, missed: 0 });
  // A report from before the line changed says nothing about now.
  assert.equal(readLine([{ type: 'remote-inbound-rtp', fractionLost: 0.5, age: 9000 }]).lost, 0);
});

test('something has to last before it counts, and to be over for a while before it stops counting', () => {
  const s = new Steady(3000, 6000);
  assert.equal(s.next(true, 0), false);
  assert.equal(s.next(false, 1000), false);
  assert.equal(s.next(true, 2000), false, 'counted anew after a good moment');
  assert.equal(s.next(true, 5000), true);
  assert.equal(s.next(false, 6000), true);
  assert.equal(s.next(false, 12000), false);
  assert.equal(poorly().value, false);
});

test('the picture stops when the line cannot carry it beside the voice, and not for a moment of that', () => {
  assert.equal(run(new PictureRule(), GOOD, 0, 60), null);
  assert.equal(run(new PictureRule(), { room: BOTH - 1, lost: 0.05 }, 0, 60), 3);
  assert.equal(run(new PictureRule(), { room: BOTH, lost: 0.05 }, 0, 60), null);
  assert.equal(run(new PictureRule(), { room: 60, lost: 0 }, 0, 60), null, 'narrow, but everything gets through: a small picture is better than none');
  assert.equal(run(new PictureRule(), { room: NARROW - 1, lost: 0.08 }, 0, 60), 3, 'narrow and losing: the picture is in the way');
  assert.equal(run(new PictureRule(), { room: 900, lost: 0.2 }, 0, 60), null, 'a wide line that loses: stopping the picture would not help');
  assert.equal(run(new PictureRule(), { room: null, lost: 0.2 }, 0, 60), null, 'nothing known of the room');
  const rule = new PictureRule();
  rule.next({ room: 50, lost: 0.1 }, 0);
  rule.next(GOOD, 2000);
  assert.equal(rule.next({ room: 50, lost: 0.1 }, 3000), true, 'a good moment starts the count again');
});

test('the picture is tried again once the voice gets through, later each time that was too soon', () => {
  const rule = new PictureRule();
  const bad = { room: 60, lost: 0.1 };
  let at = 0;
  const waits = [];
  for (let i = 0; i < 6; i++) {
    at += run(rule, bad, at, 10) * 1000;
    assert.equal(rule.next({ room: null, lost: 0.06 }, at), false, 'not while the voice is still losing');
    const s = run(rule, { room: null, lost: 0 }, at + 1000, 200);
    waits.push(s);
    at += 1000 + s * 1000;
  }
  assert.deepEqual(waits, [12, 24, 48, 96, 120, 120]);
  // Good for long enough after coming back: the next stop is a new one.
  assert.equal(run(rule, GOOD, at, 40), null);
  at += 41000;
  at += run(rule, bad, at, 10) * 1000;
  assert.equal(run(rule, { room: null, lost: 0 }, at + 1000, 200), 12);
});

test('while the picture is only being tried again, the first words lost end it', () => {
  const back = () => {
    const rule = new PictureRule();
    let at = run(rule, { room: 60, lost: 0.1 }, 0, 10) * 1000 + 1000;
    at += run(rule, { room: null, lost: 0 }, at, 60) * 1000;
    return { rule, at };
  };
  const a = back();
  assert.equal(a.rule.next({ room: 84, lost: 0 }, a.at + 1000), true, 'the room is not known at once');
  assert.equal(a.rule.next({ room: 84, lost: 0.06 }, a.at + 2000), false);
  const b = back();
  assert.equal(b.rule.next({ room: 900, lost: 0.06 }, b.at + 1000), true, 'a wide line that loses: the picture is not what is in the way');
  assert.equal(b.rule.next(GOOD, b.at + 2000), true);
});

test('a lost connection: waited for, asked about, and given up', () => {
  const r = new Rejoin(0, { wait: 2000, every: 12000, most: 45000 });
  const said = [];
  for (let s = 0; s <= 46; s++) { const step = r.next(s * 1000); if (step !== said.at(-1)?.[1]) said.push([s, step]); }
  assert.deepEqual(said, [[0, 'wait'], [2, 'ask'], [3, 'asked'], [14, 'ask'], [15, 'asked'], [26, 'ask'], [27, 'asked'], [38, 'ask'], [39, 'asked'], [45, 'over']]);
  assert.equal(new Rejoin(0).next(0, { failed: true }), 'ask', 'a connection that has given up is not waited for');
  const cut = new Rejoin(0);
  assert.equal(cut.next(3000, { able: false }), 'asked', 'nobody to ask yet');
  assert.equal(cut.next(4000), 'ask', 'and at once when there is');
  cut.unsent(4000);
  assert.equal(cut.next(5000), 'asked');
  assert.equal(cut.next(6000), 'ask', 'an asking that went nowhere is tried again in a moment');
});

test('whose line is poor', () => {
  const p = (id, mine, theirs) => ({ id, mine, theirs });
  const say = (...people) => { const w = whoseLine(people); return [w.mine, [...w.theirs]]; };
  assert.deepEqual(say(), [false, []]);
  assert.deepEqual(say(p('b', false, false)), [false, []]);
  assert.deepEqual(say(p('b', true, false)), [true, []]);
  assert.deepEqual(say(p('b', false, true)), [false, ['b']]);
  assert.deepEqual(say(p('b', false, true), p('c', false, false)), [false, ['b']]);
  assert.deepEqual(say(p('b', false, true), p('c', false, true)), [true, []], 'everyone at once: this side');
  assert.deepEqual(say(p('b', true, false), p('c', true, false), p('d', false, false)), [true, []]);
  assert.deepEqual(say(p('b', true, false), p('c', false, false)), [false, ['b']], 'one of several: the way to that one');
});

/** A connection that is up and sends a picture, with its figures to set. */
async function watched() {
  const pc = new (fakeRtc().PeerConnection)({});
  pc.addTransceiver('audio');
  const video = pc.addTransceiver('video');
  video.sender.track = { kind: 'video' };
  pc.connectionState = 'connected';
  const watch = new LineWatch(pc);
  let at = 0;
  const go = async (secs, { room = 1000, lost = 0 } = {}) => {
    for (let i = 0; i < secs; i++) {
      at += 1000;
      pc.figures = [{ type: 'candidate-pair', nominated: true, availableOutgoingBitrate: room * 1000 }, { type: 'remote-inbound-rtp', fractionLost: lost, timestamp: performance.timeOrigin + performance.now() }];
      await watch.look(at);
    }
  };
  return { pc, watch, video, go, now: () => at, sent: () => video.sender.parameters.encodings[0].active };
}

test('a watched connection holds its own picture back, the sound left as it is, and sends it on later', async () => {
  const { pc, watch, go, sent } = await watched();
  await go(5);
  assert.deepEqual([sent(), watch.held, watch.mine], [true, false, false]);
  await go(5, { room: 70, lost: 0.2 });
  assert.deepEqual([sent(), watch.held, watch.mine], [false, true, true]);
  assert.equal(pc.getTransceivers()[0].sender.parameters.encodings[0].active, true, 'the sound is never held');
  await go(14);
  assert.deepEqual([sent(), watch.held], [true, false]);
});

test('a camera turned off while its picture is held starts anew when it is turned on', async () => {
  const { watch, video, go, sent } = await watched();
  await go(5, { room: 70, lost: 0.2 });
  assert.equal(sent(), false);
  video.sender.track = null;
  await go(1);
  assert.deepEqual([sent(), watch.held], [true, false]);
});

test('after a line was lost and is back, what went missing meanwhile is not held against it', async () => {
  const { watch, go, now } = await watched();
  await go(5, { lost: 0.5 });
  assert.equal(watch.mine, true);
  watch.again(now());
  assert.equal(watch.mine, false);
  await go(6, { lost: 0.5 });
  assert.equal(watch.mine, false, 'the last report still speaks of the gap');
  await go(6, { lost: 0.5 });
  assert.equal(watch.mine, true, 'but one that goes on losing is poor');
});

test('a connection that tells nothing about itself is left alone', async () => {
  const watch = new LineWatch({ connectionState: 'connected' });
  assert.equal(await watch.look(1000), false);
  const broken = new LineWatch({ connectionState: 'connected', getStats: async () => { throw new Error('closed'); } });
  assert.equal(await broken.look(1000), false);
});

test('a picture given a limit keeps to it from the next look, the sound left as it is, and lets go of it again', async () => {
  const { pc, watch, video, go, sent } = await watched();
  const kept = () => { const [e] = video.sender.parameters.encodings; return e.maxBitrate ?? null; };
  await go(1);
  assert.equal(kept(), null);
  watch.limit = 100;
  await go(1);
  assert.equal(kept(), 100000);
  assert.equal(pc.getTransceivers()[0].sender.parameters.encodings[0].maxBitrate, undefined, 'the sound has no limit');
  // Stopped and sent on by the line's own rule, it is still kept to.
  await go(5, { room: 70, lost: 0.2 });
  assert.deepEqual([sent(), kept()], [false, 100000]);
  watch.limit = null;
  await go(14);
  assert.deepEqual([sent(), kept()], [true, null]);
});

test('a limit the connection would not take is tried again at the next look', async () => {
  const { watch, video, go } = await watched();
  const take = video.sender.setParameters;
  video.sender.setParameters = async () => { throw new Error('not now'); };
  watch.limit = 100;
  await go(1);
  assert.equal(video.sender.parameters.encodings[0].maxBitrate, undefined);
  video.sender.setParameters = take;
  await go(1);
  assert.equal(video.sender.parameters.encodings[0].maxBitrate, 100000);
});
