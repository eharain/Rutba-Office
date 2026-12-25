// The guests of a Live Broadcast or Recorder window
// (apps/desktop/renderer/studio/guest-session.js, Office 2.27.0): the small
// Talk meeting the window holds. What it holds to: the meeting is set up to
// be streamed live or to be recorded, and no other is ever held; this
// computer's seat is the programme, with no microphone or camera asked for;
// someone who comes in is never put on the frame by it; and everyone is told
// when it is on air, each whether they are in the picture. Run on stand-ins
// for Talk's service, for WebRTC and for the window.

import test from 'node:test';
import assert from 'node:assert/strict';
import { GuestSession } from '../apps/desktop/renderer/studio/guest-session.js';
import { emptyStack, normaliseStack, addItem, applyScene } from '../packages/studio/src/stack.js';
import { GUEST, SEATS, GUEST_SCENES, withGuests, seatsShown } from '../packages/studio/src/guests.js';
import { fakeRtc } from './talk-fake-rtc.js';

const ID = 'live-AAAAAAAAAAAAAAAAAAAA';
const AMIRA = { id: 'u-a', name: 'Amira Khan' };
const BEN = { id: 'u-ben', name: 'Ben Ortiz' };
const CARA = { id: 'u-cara', name: 'Cara Lund' };
const DAN = { id: 'u-dan', name: 'Dan Moyo' };
const EVE = { id: 'u-eve', name: 'Eve Park' };
const ONLINE = { phase: 'online', me: AMIRA, contacts: [BEN, CARA, DAN, EVE] };
const meetingOf = (more = {}) => ({ id: ID, name: 'Live broadcast with Amira', starter: AMIRA, at: null, live: true, recorded: false, locked: false, link: `https://introducer.example/m/${ID}`, most: 4, people: [], ...more });

function base() {
  let s = emptyStack();
  ({ stack: s } = addItem(s, { kind: 'screen', ref: 'screen:1', name: 'Screen 1' }));
  ({ stack: s } = addItem(s, { kind: 'camera', ref: 'cam-a', name: 'USB camera' }));
  return s;
}
const scene = (s, n) => applyScene(s, s.scenes.find((sc) => sc.key === GUEST_SCENES[n - 1]));

/** Talk's service as a window sees it, answering as `answers` says; every call is noted. */
function fakeShell(answers = {}) {
  const calls = [];
  const talk = {};
  for (const name of ['meetCreate', 'meetJoin', 'meetLeave', 'meetInvite', 'meetRemove', 'meetEnd', 'send', 'callSetup']) {
    talk[name] = async (args) => {
      calls.push({ name, args });
      if (answers[name]) return answers[name](args);
      if (name === 'callSetup') return { iceServers: [] };
      if (name === 'meetCreate') return { meeting: meetingOf({ live: Boolean(args.live), recorded: Boolean(args.recorded) }) };
      if (name === 'meetJoin') return { meeting: meetingOf() };
      if (name === 'meetInvite') return { told: args.invite.length };
      return {};
    };
  }
  return { shell: { talk }, calls, of: (name) => calls.filter((c) => c.name === name).map((c) => c.args) };
}

/**
 * A studio window standing in, with its guest session. A change the session
 * asks for is taken at once; the frames come back to the session at once
 * too, or, with `win.late`, only when the test says `push()`, as a window
 * that has not drawn again yet.
 */
function studioOf({ how = 'live', answers = {}, stack = base(), talk = ONLINE } = {}) {
  const rtc = fakeRtc();
  const { shell, calls, of } = fakeShell(answers);
  const win = { stack, air: null, onAir: false, copy: false, taping: false, late: false, changes: 0 };
  const said = [];
  const guests = { seats: {}, people: [], synced: 0, set(seats, people) { this.seats = seats; this.people = people; }, sync() { this.synced += 1; } };
  const fed = [];
  let session = null;
  const push = () => session.sync({ stack: win.stack, airStack: win.air || win.stack, onAir: win.onAir, copy: win.copy, taping: win.taping });
  session = new GuestSession({
    shell,
    how,
    guests,
    rtc,
    feed: async () => { const f = { audio: new rtc.Track('audio'), video: new rtc.Track('video') }; fed.push(f); return f; },
    change: (fn) => {
      win.stack = normaliseStack(fn(win.stack));
      if (win.air) win.air = normaliseStack(fn(win.air));
      win.changes += 1;
      if (!win.late) push();
    },
    say: (what, d) => said.push([what, what === 'came' || what === 'went' ? d.name : d.why]),
  });
  session.setTalk(talk);
  push();
  const settle = async () => { for (let i = 0; i < 6; i++) { await session.room?.mesh?.line; await new Promise((r) => setImmediate(r)); } };
  /** Someone comes into the meeting and connects; answers what their computer hears from this one. */
  const comes = async (person) => {
    session.handle({ type: 'meet.person', id: ID, event: 'joined', person });
    const theirs = new rtc.PeerConnection({});
    const line = theirs.createDataChannel('call');
    const heard = [];
    line.onmessage = (e) => heard.push(JSON.parse(e.data));
    session.handle({ type: 'meet.signal', id: ID, from: person.id, data: { kind: 'offer', sdp: `offer:${theirs.n}` } });
    await settle();
    const answer = of('send').filter((m) => m.to === person.id && m.data.kind === 'answer').pop();
    await theirs.setRemoteDescription({ type: 'answer', sdp: answer.data.sdp });
    await settle();
    return { heard, line, pc: theirs, bye: () => line.send(JSON.stringify({ t: 'bye' })), air: () => heard.filter((m) => m.t === 'air').pop() || null, airs: () => heard.filter((m) => m.t === 'air').length };
  };
  /** Someone leaves on purpose: their goodbye arrives, their end is closed, the introducer says so. `lost`: only the introducer lost them. */
  const goes = async (person, { lost = false } = {}) => {
    const line = session.room?.mesh?.peers.get(person.id)?.channel;
    if (!lost) line?.onmessage?.({ data: '{"t":"bye"}' });
    session.handle({ type: 'meet.person', id: ID, event: 'left', person });
    await settle();
  };
  return { session, shell, calls, of, win, said, guests, fed, rtc, push, settle, comes, goes };
}

test('asking contacts in sets a meeting up for what the window does and holds it, the programme as this seat', async () => {
  const live = studioOf();
  assert.deepEqual(await live.session.invite(['u-ben', 'u-ben', 'u-cara'], { name: 'Live broadcast with Amira' }), { ok: true, meeting: meetingOf() });
  assert.deepEqual(live.of('meetCreate'), [{ name: 'Live broadcast with Amira', live: true, recorded: false, invite: ['u-ben', 'u-cara'], now: true }]);
  assert.deepEqual(live.of('meetJoin'), [{ id: ID }]);
  assert.equal(live.rtc.asked.length, 0, 'no microphone and no camera is asked for');
  assert.equal(live.fed.length, 1, 'the programme is this seat');
  assert.equal(live.session.room.state, 'in');
  // The three seats and their scenes are there, and nobody is on the frame.
  assert.deepEqual(live.win.stack.items.filter((it) => it.kind === GUEST).map((it) => it.ref).sort(), [...SEATS]);
  assert.deepEqual(live.win.stack.scenes.map((sc) => sc.key).filter((k) => GUEST_SCENES.includes(k)), [...GUEST_SCENES]);
  assert.deepEqual(seatsShown(live.win.stack), []);
  // More are asked into the meeting there is.
  assert.deepEqual(await live.session.invite(['u-dan']), { ok: true, told: 1 });
  assert.deepEqual(live.of('meetInvite'), [{ id: ID, invite: ['u-dan'] }]);
  assert.equal(live.of('meetCreate').length, 1);

  const rec = studioOf({ how: 'record', answers: { meetJoin: () => ({ meeting: meetingOf({ live: false, recorded: true }) }) } });
  assert.equal((await rec.session.invite(['u-ben'], { name: 'Recording with Amira' })).ok, true);
  assert.deepEqual(rec.of('meetCreate'), [{ name: 'Recording with Amira', live: false, recorded: true, invite: ['u-ben'], now: true }]);

  assert.deepEqual(await live.session.invite([]), { error: 'nobody' });
});

test('a meeting not set up for it, or someone else\'s, is never held, and nothing is asked of Talk while it is not connected', async () => {
  const plain = studioOf({ answers: { meetJoin: () => ({ meeting: meetingOf({ live: false }) }) } });
  assert.deepEqual(await plain.session.hold(ID), { error: 'not-live' });
  assert.deepEqual(plain.of('meetLeave'), [{ id: ID }]);
  assert.equal(plain.session.room, null);
  assert.deepEqual(plain.win.stack, base(), 'the setup is left as it was');

  const rec = studioOf({ how: 'record' });
  assert.deepEqual(await rec.session.hold(ID), { error: 'not-recorded' }, 'a meeting to be streamed is not one to be recorded');
  assert.equal(rec.session.room, null);

  const theirs = studioOf({ answers: { meetJoin: () => ({ meeting: meetingOf({ starter: BEN }) }) } });
  assert.deepEqual(await theirs.session.hold(ID), { error: 'not-yours' });
  assert.deepEqual(theirs.of('meetLeave'), [{ id: ID }]);

  const refused = studioOf({ answers: { meetJoin: () => ({ error: 'no-meeting' }) } });
  assert.deepEqual(await refused.session.hold(ID), { error: 'no-meeting' });
  assert.equal(refused.session.room, null);
  assert.deepEqual(refused.said, [], 'the refusal is what is said, once, by whoever asked');

  const off = studioOf({ talk: { phase: 'connecting', me: AMIRA, contacts: [] } });
  assert.deepEqual(await off.session.invite(['u-ben']), { error: 'offline' });
  assert.deepEqual(await off.session.hold(ID), { error: 'offline' });
  assert.equal(off.calls.length, 0);
});

test('someone who comes in takes a seat off air, and everyone is told when it is on air and who is in the picture', async () => {
  const { session, win, said, guests, push, comes } = studioOf();
  await session.hold(ID);
  const ben = await comes(BEN);
  assert.deepEqual(session.seats, { 'seat-1': BEN });
  assert.deepEqual(guests.seats, { 'seat-1': BEN });
  assert.deepEqual(said, [['came', 'Ben Ortiz']]);
  assert.equal(session.where('u-ben'), 'off-air');
  assert.deepEqual(ben.air(), { t: 'air', on: false, you: false, how: 'live' });

  // On air with Ben not in the scene: he is told it is on air, and that he is not in it.
  win.onAir = true;
  push();
  assert.deepEqual(ben.air(), { t: 'air', on: true, you: false, how: 'live' });
  assert.equal(session.where('u-ben'), 'off-air');
  const cara = await comes(CARA);
  assert.deepEqual(session.seats, { 'seat-1': BEN, 'seat-2': CARA });
  assert.deepEqual(cara.air(), { t: 'air', on: true, you: false, how: 'live' }, 'told as she connects');

  // The scene for one guest shows the first to come.
  win.stack = scene(win.stack, 1);
  push();
  assert.deepEqual(ben.air(), { t: 'air', on: true, you: true, how: 'live' });
  assert.deepEqual(cara.air(), { t: 'air', on: true, you: false, how: 'live' });
  assert.deepEqual([session.where('u-ben'), session.where('u-cara')], ['on-air', 'off-air']);
  assert.deepEqual(session.shown(), ['u-ben']);

  // Said once per change, not at every look.
  const before = ben.airs();
  push();
  push();
  assert.equal(ben.airs(), before);

  // What is held on air is what counts, not what is being arranged.
  win.air = win.stack;
  win.stack = scene(win.stack, 2);
  push();
  assert.deepEqual(cara.air().you, false, 'Cara is in the arrangement, not yet on air');
  win.air = null;
  push();
  assert.deepEqual(cara.air().you, true);

  win.onAir = false;
  push();
  assert.deepEqual(ben.air(), { t: 'air', on: false, you: false, how: 'live' });
  assert.equal(session.where('u-ben'), 'off-air');
});

test('a recording says it is a recording', async () => {
  const { session, win, push, comes } = studioOf({ how: 'record', answers: { meetJoin: () => ({ meeting: meetingOf({ live: false, recorded: true }) }) } });
  await session.hold(ID);
  const ben = await comes(BEN);
  win.stack = scene(win.stack, 1);
  win.onAir = true;
  push();
  assert.deepEqual(ben.air(), { t: 'air', on: true, you: true, how: 'record' });
});

test('a seat that is on the frame is taken off it before anyone sits in it, however often the meeting changes meanwhile', async () => {
  // The scene for three guests is up and on air, with nobody in it yet.
  const ready = scene(withGuests(base()), 3);
  const { session, win, guests, push, comes } = studioOf({ stack: ready });
  win.air = ready;
  win.onAir = true;
  push();
  await session.hold(ID);
  win.late = true;
  win.changes = 0;
  const ben = await comes(BEN);
  // Ben is in the meeting and connected, but the window has not drawn again: he sits nowhere yet.
  assert.deepEqual(session.seats, {});
  assert.deepEqual(guests.seats, {});
  assert.equal(win.changes, 1, 'the seat was taken off the frame once');
  assert.deepEqual(seatsShown(win.stack), ['seat-2', 'seat-3']);
  assert.deepEqual(seatsShown(win.air), ['seat-2', 'seat-3'], 'and off what is held on air');
  session.step();
  session.step();
  assert.deepEqual(guests.seats, {}, 'still nowhere');
  assert.equal(win.changes, 1);

  push();
  assert.deepEqual(session.seats, { 'seat-1': BEN });
  assert.deepEqual(session.shown(), [], 'seated, and not in the picture');
  assert.equal(session.where('u-ben'), 'off-air');
  assert.deepEqual(ben.air(), { t: 'air', on: true, you: false, how: 'live' });
});

test('three seats: a fourth person waits unseated, and takes the seat someone leaves', async () => {
  const { session, said, comes, goes } = studioOf();
  await session.hold(ID);
  await comes(BEN);
  await comes(CARA);
  await comes(DAN);
  await comes(EVE);
  assert.deepEqual(session.seats, { 'seat-1': BEN, 'seat-2': CARA, 'seat-3': DAN });
  assert.equal(session.where('u-eve'), 'unseated');
  assert.equal(session.people().length, 4);
  await goes(CARA);
  assert.deepEqual(session.seats, { 'seat-1': BEN, 'seat-2': EVE, 'seat-3': DAN }, 'the others keep their seats');
  assert.deepEqual(said.filter((s) => s[0] === 'came').map((s) => s[1]), ['Ben Ortiz', 'Cara Lund', 'Dan Moyo', 'Eve Park']);
  // The one who left is named (2.28.0, the screen review), once.
  assert.deepEqual(said.filter((s) => s[0] === 'went'), [['went', 'Cara Lund']]);
});

test('a guest keeps their seat while they are joining again, and it is free once they are given up', async () => {
  const { session, win, said, push, comes, goes, settle } = studioOf();
  await session.hold(ID);
  const ben = await comes(BEN);
  win.stack = scene(win.stack, 1);
  win.onAir = true;
  push();
  // Only their line to the introducer: they are heard and seen as before, on air.
  await goes(BEN, { lost: true });
  assert.deepEqual([session.seats, session.where('u-ben')], [{ 'seat-1': BEN }, 'on-air']);
  // Their end closed as well, as coming in again begins: the seat waits, and so does the scene.
  ben.pc.close();
  await settle();
  assert.deepEqual([session.seats, session.where('u-ben')], [{ 'seat-1': BEN }, 'connecting']);
  await comes(BEN);
  assert.deepEqual([session.seats, session.where('u-ben')], [{ 'seat-1': BEN }, 'on-air']);
  assert.deepEqual(seatsShown(win.stack), ['seat-1']);
  assert.deepEqual(said, [['came', 'Ben Ortiz']], 'nobody is said to have gone or come');
  // Not back in time.
  await goes(BEN, { lost: true });
  session.room.mesh.peers.get('u-ben').pc.fail();
  await session.room.mesh.tick(Date.now() + 31000);
  assert.deepEqual(session.seats, {});
  assert.deepEqual(said.at(-1), ['went', 'Ben Ortiz']);
});

test('someone taken out goes at once; taken out while the introducer had lost them, they are taken out again when they come back', async () => {
  let there = true;
  const { session, said, comes, goes, of, settle } = studioOf({ answers: { meetRemove: () => (there ? {} : { error: 'nobody' }) } });
  await session.hold(ID);
  await comes(BEN);
  await comes(CARA);
  await session.remove('u-ben');
  session.handle({ type: 'meet.person', id: ID, event: 'removed', person: BEN });
  await settle();
  assert.deepEqual(session.seats, { 'seat-2': CARA });
  await goes(CARA, { lost: true });
  there = false;
  assert.deepEqual(await session.remove('u-cara'), {});
  assert.deepEqual(session.seats, {});
  assert.deepEqual(said.filter((s) => s[0] === 'went'), [], 'taking out needs no telling');
  there = true;
  session.handle({ type: 'meet.person', id: ID, event: 'joined', person: CARA });
  assert.deepEqual(of('meetRemove').map((m) => m.who), ['u-ben', 'u-cara', 'u-cara']);
  assert.deepEqual(session.seats, {}, 'and take no seat meanwhile');
});

test('the person who holds it mutes, takes out and ends; leaving lets the meeting go on, and its code goes with it to Talk', async () => {
  const a = studioOf();
  await a.session.hold(ID);
  const ben = await a.comes(BEN);
  assert.equal(a.session.mute('u-ben'), true);
  assert.ok(ben.heard.some((m) => m.t === 'mute'));
  await a.session.remove('u-ben');
  assert.deepEqual(a.of('meetRemove'), [{ id: ID, who: 'u-ben' }]);
  assert.deepEqual(await a.session.end(), {});
  assert.deepEqual(a.of('meetEnd'), [{ id: ID }]);
  assert.equal(a.session.room, null);
  assert.deepEqual(a.session.seats, {});
  assert.deepEqual(a.guests.seats, {});
  assert.deepEqual(a.said, [['came', 'Ben Ortiz']], 'ending it oneself needs no telling');
  assert.deepEqual(await a.session.end(), { error: 'no-meeting' });

  const b = studioOf();
  await b.session.hold(ID);
  await b.comes(BEN);
  assert.equal(b.session.leave(), ID);
  assert.deepEqual(b.of('meetLeave'), [{ id: ID }]);
  assert.equal(b.of('meetEnd').length, 0, 'the meeting goes on for the others');
  assert.equal(b.session.room, null);
  assert.deepEqual(b.guests.seats, {});
  assert.equal(b.session.leave(), null);

  // Ended from elsewhere: the person is told.
  const c = studioOf();
  await c.session.hold(ID);
  await c.comes(BEN);
  c.session.handle({ type: 'meet.ended', id: ID, by: AMIRA });
  assert.equal(c.session.room, null);
  assert.deepEqual(c.said, [['came', 'Ben Ortiz'], ['gone', 'ended']]);
  assert.deepEqual(c.guests.seats, {});
  // What is said of some other meeting is nothing to this window.
  c.session.handle({ type: 'meet.ended', id: 'meet-ZZZZZZZZZZZZZZZZZZZZ' });
  c.session.handle({ type: 'conv.message', id: ID });
});

test('the connection made again keeps everyone in their seat, and they are told again what is on air', async () => {
  let people = [];
  const { session, win, said, push, comes, settle, rtc, of } = studioOf({ answers: { meetJoin: () => ({ meeting: meetingOf({ people }) }) } });
  await session.hold(ID);
  await comes(BEN);
  win.stack = scene(win.stack, 1);
  win.onAir = true;
  push();
  assert.deepEqual(session.shown(), ['u-ben']);

  people = [BEN];
  session.handle({ type: 'welcome' });
  await settle();
  assert.equal(session.room.state, 'in');
  assert.equal(of('meetJoin').length, 2);
  assert.deepEqual(session.seats, { 'seat-1': BEN });
  assert.deepEqual(seatsShown(win.stack), ['seat-1'], 'the scene is as it was');
  assert.deepEqual(said, [['came', 'Ben Ortiz']], 'nobody is announced twice');
  assert.equal(session.where('u-ben'), 'connecting');

  // Ben's computer answers the new offer: he hears again that he is on air.
  const theirs = new rtc.PeerConnection({});
  theirs.createDataChannel('x');
  session.handle({ type: 'meet.signal', id: ID, from: 'u-ben', data: { kind: 'answer', sdp: `answer:${theirs.n}` } });
  await settle();
  const mine = [...session.room.mesh.peers.values()][0];
  assert.ok(mine.channel.sent.map((d) => JSON.parse(d)).some((m) => m.t === 'air' && m.on && m.you), JSON.stringify(mine.channel.sent));
  assert.equal(session.where('u-ben'), 'on-air');
});

test('another setup opened while guests are here is given the seats, and a window with no meeting is left alone', async () => {
  const { session, win, push, comes } = studioOf();
  push();
  assert.deepEqual(win.stack, base(), 'no seats until there is a meeting');
  await session.hold(ID);
  await comes(BEN);
  win.stack = base();
  push();
  assert.deepEqual(win.stack.items.filter((it) => it.kind === GUEST).length, 3);
  assert.deepEqual(session.seats, { 'seat-1': BEN });
  assert.equal(session.where('u-ben'), 'off-air');
});

/* ── a copy of a broadcast is a recording (2.27.0, the screen review) ── */

test('with a copy kept, Live Broadcast\'s own meeting is set up to be recorded as well, so both are said at the door', async () => {
  const kept = studioOf({ answers: { meetJoin: () => ({ meeting: meetingOf({ recorded: true }) }) } });
  kept.win.copy = true;
  kept.push();
  assert.equal((await kept.session.invite(['u-ben'], { name: 'Live broadcast with Amira' })).ok, true);
  assert.deepEqual(kept.of('meetCreate'), [{ name: 'Live broadcast with Amira', live: true, recorded: true, invite: ['u-ben'], now: true }]);
  assert.equal(kept.session.copyBarred, false, 'its people were told: the copy is kept');

  // Asked in while the copy is already running, whatever the switch says by then.
  const running = studioOf({ answers: { meetJoin: () => ({ meeting: meetingOf({ recorded: true }) }) } });
  running.win.taping = true;
  running.push();
  await running.session.invite(['u-ben']);
  assert.equal(running.of('meetCreate')[0].recorded, true);

  // The Recorder's is as it was, and "Keep a copy" means nothing there.
  const rec = studioOf({ how: 'record', answers: { meetJoin: () => ({ meeting: meetingOf({ live: false, recorded: true }) }) } });
  rec.win.copy = true;
  rec.push();
  await rec.session.invite(['u-ben']);
  assert.deepEqual([rec.of('meetCreate')[0].live, rec.of('meetCreate')[0].recorded], [false, true]);
  assert.equal(rec.session.copy, false);
  assert.equal(rec.session.copyBarred, false);
});

test('no copy is kept while Live Broadcast holds a meeting set up to be streamed only, from the moment it starts coming in', async () => {
  let let_in;
  const waits = new Promise((r) => { let_in = r; });
  const it = studioOf({ answers: { meetJoin: async () => { await waits; return { meeting: meetingOf() }; } } });
  it.win.copy = true;
  it.push();
  assert.equal(it.session.copyBarred, false, 'no meeting: the copy is the person\'s own to keep');
  const held = it.session.hold(ID);
  assert.equal(it.session.copyBarred, true, 'coming in, and not yet known how it was set up: no copy');
  let_in();
  assert.deepEqual((await held).meeting, meetingOf());
  assert.equal(it.session.copyBarred, true);
  await it.comes(BEN);
  assert.equal(it.session.copyBarred, true);
  it.session.leave();
  assert.equal(it.session.copyBarred, false, 'out of the meeting: the copy can be kept again');
});

test('while a copy is being kept, a meeting set up to be streamed only is not taken in; one set up for both is', async () => {
  const it = studioOf();
  it.win.taping = true;
  it.push();
  assert.deepEqual(await it.session.hold(ID), { error: 'copy-kept' });
  assert.deepEqual(it.of('meetLeave'), [{ id: ID }], 'this window is out of it again');
  assert.equal(it.session.room, null);
  assert.deepEqual(it.win.stack, base(), 'no seats were made');
  assert.deepEqual(it.said, [], 'the refusal is what is said');

  // The recording began while the answer was on its way: refused all the same.
  let let_in;
  const waits = new Promise((r) => { let_in = r; });
  const late = studioOf({ answers: { meetJoin: async () => { await waits; return { meeting: meetingOf() }; } } });
  const held = late.session.hold(ID);
  late.win.taping = true;
  late.session.look({ stack: late.win.stack, airStack: late.win.stack, onAir: true, taping: true });
  let_in();
  assert.deepEqual(await held, { error: 'copy-kept' });

  const both = studioOf({ answers: { meetJoin: () => ({ meeting: meetingOf({ recorded: true }) }) } });
  both.win.taping = true;
  both.push();
  assert.deepEqual((await both.session.hold(ID)).meeting, meetingOf({ recorded: true }));
  assert.equal(both.session.copyBarred, false);
});

test('whether a meeting fits the window is looked at before going in, so nobody in it sees the window come and go (B14)', async () => {
  const peekOf = (x, meeting) => { x.shell.talk.meetPeek = async (a) => { x.calls.push({ name: 'meetPeek', args: a }); return { meeting }; }; return x; };
  const plain = peekOf(studioOf(), meetingOf({ live: false }));
  assert.deepEqual(await plain.session.hold(ID), { error: 'not-live' });
  assert.deepEqual(plain.calls.map((c) => c.name), ['meetPeek'], 'never joined, so never left');
  const theirs = peekOf(studioOf(), meetingOf({ starter: BEN }));
  assert.deepEqual(await theirs.session.hold(ID), { error: 'not-yours' });
  assert.deepEqual(theirs.of('meetJoin'), []);
  const taped = peekOf(studioOf(), meetingOf());
  taped.win.taping = true;
  taped.push();
  assert.deepEqual(await taped.session.hold(ID), { error: 'copy-kept' });
  assert.deepEqual(taped.of('meetJoin'), []);
  const fits = peekOf(studioOf(), meetingOf());
  assert.deepEqual((await fits.session.hold(ID)).meeting, meetingOf());
  assert.equal(fits.calls[0].name, 'meetPeek');
  assert.equal(fits.of('meetJoin').length, 1, 'looked at, then joined');
  const blind = studioOf();
  blind.shell.talk.meetPeek = async () => { throw new Error('offline'); };
  assert.deepEqual((await blind.session.hold(ID)).meeting, meetingOf(), 'not looked at: checked once in, as before');
});

test('the picture sent to the guests keeps to its limit, for who is here, who comes later and a connection made again', async () => {
  const it = studioOf();
  await it.session.hold(ID);
  await it.comes(BEN);
  const mesh = () => it.session.room.mesh;
  const kept = (who) => mesh().peers.get(who.id).pc.getTransceivers().map((tr) => [tr.receiver.track.kind, tr.sender.parameters.encodings[0].maxBitrate ?? null]);
  /** One look at each line, as the meeting takes one every second. */
  const look = async () => { for (const p of mesh().peers.values()) { p.pc.connectionState = 'connected'; p.pc.onconnectionstatechange?.(); p.pc.figures = []; } await mesh().tick(); };
  await look();
  assert.deepEqual(kept(BEN).filter(([, most]) => most !== null), []);
  // At once, with nobody coming or going to bring it along.
  it.session.fit(100);
  assert.equal(mesh().limit, 100);
  await it.comes(CARA);
  await look();
  for (const who of [BEN, CARA]) assert.deepEqual(kept(who).filter(([, most]) => most !== null), [['video', 100000]], who.name);
  it.session.fit(null);
  await look();
  for (const who of [BEN, CARA]) assert.deepEqual(kept(who).filter(([, most]) => most !== null), [], who.name);
  // A meeting come into while a broadcast is already on air.
  it.session.leave();
  await it.settle();
  it.session.fit(100);
  await it.session.hold(ID);
  assert.equal(mesh().limit, 100);
});
