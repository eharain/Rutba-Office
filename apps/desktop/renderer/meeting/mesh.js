// A small group call: up to four, each computer connected straight to each
// other (WebRTC), or through a relay when two of them cannot be. Sound and
// picture are encrypted end to end between each pair by WebRTC itself, and so
// is the line beside them that carries what the people of the call tell each
// other: who is muted, whose hand is up, what is written. None of it passes
// through a server of ours except, for a pair that needs it, through the
// relay, which cannot read it.
//
// Built once, for a small meeting in Talk first, and with nothing of Talk's
// screen in it, so Live Broadcast and the Recorder can use it for guests:
// whoever uses it says how a set-up reaches one person (`signal`) and hands
// in what arrives from one (`signalled`). The rule that makes the set-up
// simple: whoever comes in offers to everyone already there, and those there
// wait for the offer.
//
// As in a call (call.js), both ends of each pair always carry an audio and a
// video line, a line without a camera sending nothing, so the camera or a
// shared screen can come and go without the set-up being made again.
//
// A seat can also be given its sound and picture (`provide`) in place of a
// microphone and a camera: Live Broadcast and the Recorder sit in the call
// that way, sending the programme so the guests can follow it. Whoever may
// (the person who set the meeting up) tells the others when the call is on
// air or being recorded, and each of them whether they are in the picture.

import { deviceFault } from './devices.js';
import { Rejoin, whoseLine } from './line.js';
import { LineWatch } from './line-watch.js';

/** A call carried between the computers themselves holds this many (D-2026-10-20-11). */
export const MESH_MOST = 4;
/** What one written message holds. */
export const SAY_MOST = 2000;

/**
 * What travels between two computers of the call beside sound and picture,
 * checked as it arrives: anything else is dropped.
 *   { t: 'state', muted, camera, sharing, hand }   how that person is right now
 *   { t: 'say', id, text }                          something written to everyone
 *   { t: 'mute' }                                   a request to mute, honoured only from whoever may ask
 *   { t: 'air', on, you, how }                      on air or being recorded (how: 'live' | 'record'), and whether
 *                                                   the one told is in the picture; heeded only from whoever may say
 */
export function readWire(data) {
  let m;
  try { m = JSON.parse(String(data)); } catch { return null; }
  if (!m || typeof m !== 'object') return null;
  if (m.t === 'state') return { t: 'state', muted: m.muted === true, camera: m.camera === true, sharing: m.sharing === true, hand: m.hand === true };
  if (m.t === 'say') {
    const text = typeof m.text === 'string' ? m.text.slice(0, SAY_MOST) : '';
    return text.trim() && typeof m.id === 'string' && m.id && m.id.length <= 64 ? { t: 'say', id: m.id, text } : null;
  }
  if (m.t === 'mute') return { t: 'mute' };
  if (m.t === 'bye') return { t: 'bye' };
  if (m.t === 'air') return { t: 'air', on: m.on === true, you: m.on === true && m.you === true, how: m.how === 'record' ? 'record' : 'live' };
  return null;
}

/** Not on air, not recorded: how every call starts, and what it goes back to when whoever said otherwise is gone. */
export const OFF_AIR = Object.freeze({ on: false, you: false, how: null });

const sayId = () => `s${Array.from(crypto.getRandomValues(new Uint8Array(9)), (b) => b.toString(16).padStart(2, '0')).join('')}`;
const browserRtc = () => ({
  PeerConnection: globalThis.RTCPeerConnection,
  MediaStream: globalThis.MediaStream,
  getUserMedia: (c) => navigator.mediaDevices.getUserMedia(c),
});

/** A connection to one of several is made anew altogether, so a gap is given longer to close by itself than in a call between two. */
const RELINK = { wait: 6000, every: 12000, most: 60000 };
/** Asked for this lately, a connection is not made anew once more because the other side asks as well. */
const JUST_ASKED = 5000;
/**
 * Someone the introducer lost while a place is kept for them (away): how long
 * they are waited for once nothing is reached of them, and how long when
 * their end was closed, which is what leaving does, and also what coming back
 * in begins with.
 */
export const AWAY = { most: 30000, closed: 5000 };

export class Mesh {
  /**
   * @param {object} o
   * @param {string} o.me this person's id
   * @param {() => Promise<{ iceServers: object[], offerRelay?: object|null }>} o.setup what a connection is made with: the relays, and this person's own to offer the other side
   * @param {(to: string, data: object) => void} o.signal a set-up handed to whatever passes it to one person
   * @param {(mesh: Mesh) => void} [o.onChange] something a screen shows has changed
   * @param {(from: string, text: string, id: string) => void} [o.onSay] something written by someone else
   * @param {(from: string) => boolean} [o.mayMute] whether a request to mute from this person is honoured
   * @param {() => void} [o.onMuted] this person was muted by such a request
   * @param {(from: string) => boolean} [o.mayAir] whether this person's word that the call is on air or recorded is heeded
   * @param {object} [o.rtc] the browser's WebRTC, or a stand-in (the checks hand in their own)
   */
  constructor({ me, setup, signal, onChange = null, onSay = null, mayMute = () => false, onMuted = null, mayAir = () => false, rtc = null }) {
    Object.assign(this, { me, setup, signal, onChange, onSay, mayMute, onMuted, mayAir });
    this.rtc = rtc || browserRtc();
    /** id -> { id, name, pc, channel, stream, state, connected, failed, pending, watch } */
    this.peers = new Map();
    /** Connections that were up and were lost, being joined again: id -> Rejoin. */
    this.lost = new Map();
    /** People the introducer no longer has, whose place is kept: id -> until when, or null while they are still reached. */
    this.waits = new Map();
    /** How often each person came in. */
    this.entries = new Map();
    this.clock = null;
    /** People known to be in the call who have not offered yet: id -> name. */
    this.names = new Map();
    this.mic = null;
    this.camera = null;
    this.screen = null;
    /** Why there is no microphone, or no camera when one was asked for: 'none' (the computer has none), 'blocked' (it could not be used), or null. A screen says it in words. */
    this.micFault = null;
    this.cameraFault = null;
    this.muted = false;
    this.hand = false;
    this.closed = false;
    /** Whether this seat's sound and picture were given to it (provide) rather than taken from a microphone and a camera. */
    this.given = false;
    /** The most the picture to each of the others may take, in kb/s, or null for no limit (fit). */
    this.limit = null;
    /** What this person was told: whether the call is on air or recorded, and whether they are in the picture. */
    this.air = OFF_AIR;
    this.airFrom = null;
    /** What this person tells the others, when it is theirs to say: { on, how, shown: Set of ids } or null. */
    this.airing = null;
    // One thing at a time: a set-up is never handled before the one that came ahead of it.
    this.line = Promise.resolve();
  }

  changed() { if (!this.closed) this.onChange?.(this); }
  later(work) {
    this.line = this.line.then(() => (this.closed ? undefined : work())).catch(() => {});
    return this.line;
  }

  /**
   * This person's microphone, and their camera if they start with it. Without
   * a microphone they listen, and `micFault` says why there is none. `muted`
   * starts them muted. `camera` is a camera already open (the picture they
   * looked at before coming in), used in place of opening one.
   */
  async start({ video = false, muted = false, camera = null } = {}) {
    await this.openMic();
    // Closed while the microphone was asked for (the person gave up coming in): nothing stays open.
    if (this.closed) { this.letGo(camera); return; }
    if (muted && this.mic) { this.muted = true; this.mic.enabled = false; }
    if (camera && camera.readyState !== 'ended') this.camera = camera;
    else if (video) await this.openCamera();
    if (this.closed) { this.letGo(); return; }
    this.changed();
  }

  /** What a closed call still holds, or was handed, stopped. */
  letGo(...more) {
    for (const tr of [this.mic, this.camera, this.screen, ...more]) { try { tr?.stop(); } catch { /* stopped */ } }
    this.mic = null;
    this.camera = null;
    this.screen = null;
  }

  async openMic() {
    this.micFault = null;
    try {
      this.mic = (await this.rtc.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true }, video: false })).getAudioTracks()[0] || null;
      if (!this.mic) this.micFault = 'none';
    } catch (err) {
      this.mic = null;
      this.micFault = deviceFault(err);
    }
    if (!this.mic) this.muted = true;
  }

  /** The microphone tried again after it could not be used: whether it is there now, and on. */
  async retryMic() {
    if (this.given || this.closed) return Boolean(this.mic);
    if (!this.mic) {
      await this.openMic();
      if (this.closed) { try { this.mic?.stop(); } catch { /* stopped */ } this.mic = null; return false; }
      if (this.mic) {
        this.muted = false;
        for (const p of this.peers.values()) this.attach(p);
      }
    }
    this.tellAll();
    return Boolean(this.mic);
  }

  /**
   * This seat's sound and picture, given: the programme of a broadcast or a
   * recording, which the others see as a screen being shown. The tracks are
   * this call's to stop when it closes, so hand in copies.
   */
  provide({ audio = null, video = null } = {}) {
    if (this.closed) { this.letGo(audio, video); return; }
    this.given = true;
    this.mic = audio;
    this.screen = video;
    this.muted = !audio;
    for (const p of this.peers.values()) this.attach(p);
    this.tellAll();
  }

  /** The picture to each of the others kept to this many kb/s from the next look on, or null: as much as the line takes. */
  fit(limit = null) { this.limit = limit; }

  async openCamera() {
    this.cameraFault = null;
    try {
      this.camera = (await this.rtc.getUserMedia({ video: { width: { ideal: 960 }, height: { ideal: 540 } }, audio: false })).getVideoTracks()[0] || null;
      if (!this.camera) this.cameraFault = 'none';
    } catch (err) {
      this.camera = null;
      this.cameraFault = deviceFault(err);
    }
  }

  /** How this person is right now, as the others are told. */
  mine() { return { muted: this.muted || !this.mic, camera: Boolean(this.camera), sharing: Boolean(this.screen), hand: this.hand }; }

  /** The others, as a screen lists them. */
  people() {
    const { theirs } = this.whose();
    return [...this.peers.values()].map((p) => ({ id: p.id, name: p.name, stream: p.stream, connected: p.connected, failed: p.failed, line: (this.lost.has(p.id) || this.waits.has(p.id)) && !p.connected ? 'again' : theirs.has(p.id) ? 'poor' : '', quiet: Boolean(p.quiet), ...p.state }));
  }

  /** Whose line is poor, as far as this seat can tell (line.js). */
  whose() { return whoseLine([...this.peers.values()].filter((p) => p.connected && p.watch).map((p) => ({ id: p.id, mine: p.watch.mine, theirs: p.watch.theirs }))); }
  /** Whether this person's own line is poor. */
  get poor() { return this.whose().mine; }

  /** Once a second: each line looked at, and the lost ones joined again. */
  async tick(at = Date.now()) {
    for (const peer of [...this.peers.values()]) {
      if (this.closed) return;
      if (this.waits.has(peer.id) && !this.wait(peer, at)) continue;
      const lost = this.lost.get(peer.id);
      if (lost) { this.rejoin(peer, lost.next(at, { failed: !peer.connected })); continue; }
      if (!peer.watch || !peer.connected) continue;
      const held = peer.watch.held;
      peer.watch.limit = this.limit;
      if (!(await peer.watch.look(at)) || this.peers.get(peer.id) !== peer) continue;
      // Their screen shows this person's face, not the last picture that got through.
      if (peer.watch.held !== held) this.tell(peer);
      this.changed();
    }
  }

  /**
   * Someone the introducer says left, whose place is kept (a guest's seat in
   * a broadcast). Their line to the introducer going reads the same there as
   * their leaving, so what is heard from them directly decides: who said
   * goodbye is gone at once; who is still reached stays, sound and picture;
   * anyone else is waited for a little, and is then gone.
   */
  away(id, at = Date.now()) {
    const peer = this.peers.get(id);
    if (!peer || peer.bye) return this.drop(id);
    // Nothing can be asked of them through the introducer meanwhile.
    this.lost.delete(id);
    this.waits.set(id, null);
    this.wait(peer, at);
    this.changed();
    return null;
  }

  /** Whether someone waited for is still reached. Nothing of them past their time: they are gone. */
  wait(peer, at) {
    if (!peer.hung && peer.pc.connectionState === 'connected') { this.waits.set(peer.id, null); return true; }
    const till = this.waits.get(peer.id) || Infinity;
    const next = Math.min(till, at + (peer.hung ? AWAY.closed : AWAY.most));
    this.waits.set(peer.id, next);
    if (peer.connected) { peer.connected = false; this.changed(); }
    if (at >= next) this.out(peer.id);
    return false;
  }

  /** One step of joining a lost connection again. Of the two, the one whose id sorts first offers, as in redial. */
  rejoin(peer, step) {
    if (step === 'over') { this.lost.delete(peer.id); peer.connected = false; peer.failed = true; this.changed(); return; }
    if (step !== 'ask') return;
    peer.connected = false;
    peer.failed = false;
    this.changed();
    if (this.me < peer.id) this.call({ id: peer.id, name: peer.name });
    else this.signal(peer.id, { kind: 'again' });
  }

  /** The two lines of a pair, given this side's tracks. */
  attach(peer) {
    for (const tr of peer.pc.getTransceivers()) {
      const kind = tr.receiver?.track?.kind;
      if (kind === 'audio') { Promise.resolve(tr.sender.replaceTrack(this.mic)).catch(() => {}); tr.direction = 'sendrecv'; }
      if (kind === 'video') { Promise.resolve(tr.sender.replaceTrack(this.screen || this.camera)).catch(() => {}); tr.direction = 'sendrecv'; }
    }
  }

  /** The connection to one person, made new. */
  async link(person, extraRelay = null) {
    // Made anew, it is still the same person: their name and how they were stay on the screen until they say otherwise.
    // They are among the people all the while: nothing is taken away before what takes its place can be put there.
    const setup = await this.setup();
    const before = this.peers.get(person.id);
    this.unlink(person.id);
    this.waits.delete(person.id);
    const pc = new this.rtc.PeerConnection({ iceServers: [...(setup.iceServers || []), ...(extraRelay?.urls?.length ? [extraRelay] : [])] });
    const peer = { id: person.id, name: person.name || this.names.get(person.id) || before?.name || '', pc, channel: null, stream: new this.rtc.MediaStream(), state: before?.state || { muted: false, camera: false, sharing: false, hand: false }, connected: false, failed: false, pending: [] };
    this.names.delete(person.id);
    this.peers.set(peer.id, peer);
    pc.onicecandidate = (e) => { if (this.peers.get(peer.id) === peer) this.signal(peer.id, { kind: 'candidate', candidate: e.candidate ? (e.candidate.toJSON?.() ?? e.candidate) : null }); };
    pc.ontrack = (e) => {
      if (!peer.stream.getTracks().includes(e.track)) peer.stream.addTrack(e.track);
      this.changed();
    };
    pc.onconnectionstatechange = () => {
      if (this.peers.get(peer.id) !== peer) return;
      if (pc.connectionState === 'connected') {
        peer.connected = true;
        peer.failed = false;
        peer.quiet = false;
        // Back by itself after a gap: what went missing in it is not held against the line now.
        if (peer.watch) peer.watch.again();
        else peer.watch = new LineWatch(pc);
        this.lost.delete(peer.id);
      } else if (pc.connectionState === 'failed') {
        // One that was up is joined again by itself; one that never was says so, and is tried again by hand.
        if (this.waits.has(peer.id)) { this.wait(peer, Date.now()); return; }
        if (peer.connected && !this.lost.has(peer.id)) this.lost.set(peer.id, new Rejoin(Date.now(), RELINK));
        peer.connected = false;
        peer.failed = !this.lost.has(peer.id);
        if (!peer.failed) this.rejoin(peer, this.lost.get(peer.id).next(Date.now(), { failed: true }));
      } else {
        if (pc.connectionState !== 'disconnected' || !peer.connected) return;
        // Nothing comes in from them now. It may close by itself; until then what is on a screen of them is old.
        peer.quiet = true;
        if (!this.waits.has(peer.id) && !this.lost.has(peer.id)) this.lost.set(peer.id, new Rejoin(Date.now(), RELINK));
      }
      this.changed();
    };
    if (!this.clock) { this.clock = setInterval(() => this.tick(), 1000); this.clock.unref?.(); }
    pc.ondatachannel = (e) => this.wire(peer, e.channel);
    return { peer, offerRelay: setup.offerRelay || null };
  }

  /** The line beside sound and picture, for one pair. */
  wire(peer, channel) {
    peer.channel = channel;
    const tell = () => { if (this.peers.get(peer.id) === peer) this.tell(peer); };
    channel.onopen = tell;
    // Their end was closed: they left, or are coming in again.
    channel.onclose = () => {
      if (this.peers.get(peer.id) !== peer) return;
      peer.hung = true;
      peer.quiet = true;
      if (this.waits.has(peer.id)) this.wait(peer, Date.now());
      this.changed();
    };
    channel.onmessage = (e) => {
      if (this.peers.get(peer.id) !== peer) return;
      const m = readWire(e.data);
      if (!m) return;
      if (m.t === 'state') { peer.state = { muted: m.muted, camera: m.camera, sharing: m.sharing, hand: m.hand }; this.changed(); }
      else if (m.t === 'say') this.onSay?.(peer.id, m.text, m.id);
      else if (m.t === 'bye') { peer.bye = true; if (this.waits.has(peer.id)) this.drop(peer.id); }
      else if (m.t === 'mute' && this.mayMute(peer.id) && !this.muted) { this.setMuted(true); this.onMuted?.(); }
      else if (m.t === 'air' && this.mayAir(peer.id)) { this.air = { on: m.on, you: m.you, how: m.on ? m.how : null }; this.airFrom = m.on ? peer.id : null; this.changed(); }
    };
    if (channel.readyState === 'open') tell();
  }

  to(peer, m) {
    if (peer.channel?.readyState !== 'open') return false;
    try { peer.channel.send(JSON.stringify(m)); return true; } catch { return false; }
  }
  tell(peer) {
    // A picture held back for their line is not sent to them, whatever the others get.
    this.to(peer, { t: 'state', ...this.mine(), ...(peer.watch?.held ? { camera: false, sharing: false } : {}) });
    if (this.airing) this.to(peer, { t: 'air', on: this.airing.on, you: this.airing.on && this.airing.shown.has(peer.id), how: this.airing.how });
  }
  tellAll() { for (const p of this.peers.values()) this.tell(p); this.changed(); }

  /** Someone already in the call when this person came in: offered to. */
  call(person) {
    if (!person?.id || person.id === this.me) return this.line;
    // Known to be there from this moment, connected or not yet: whoever lists the people sees them at once.
    this.names.set(person.id, person.name || '');
    return this.later(async () => {
      const { peer, offerRelay } = await this.link(person);
      peer.pc.addTransceiver('audio', { direction: 'sendrecv' });
      peer.pc.addTransceiver('video', { direction: 'sendrecv' });
      this.wire(peer, peer.pc.createDataChannel('call'));
      this.attach(peer);
      await peer.pc.setLocalDescription(await peer.pc.createOffer());
      this.signal(peer.id, { kind: 'offer', sdp: peer.pc.localDescription.sdp, ...(offerRelay ? { relay: offerRelay } : {}) });
      this.changed();
    });
  }

  /**
   * The connection to one person made anew after it failed. Of the two, the
   * one whose id sorts first offers and the other asks them to, so both
   * pressing "Try again" at once never meet half way. Answers whether
   * anything was tried.
   */
  redial(id, { wait = 20000 } = {}) {
    const peer = this.peers.get(id);
    if (!peer || peer.connected) return false;
    this.lost.delete(id);
    peer.failed = false;
    this.changed();
    if (this.me < id) { this.call({ id, name: peer.name }); return true; }
    this.signal(id, { kind: 'again' });
    // Nothing came of asking: it failed again, and says so.
    const timer = setTimeout(() => { if (this.peers.get(id) === peer && !peer.connected) { peer.failed = true; this.changed(); } }, wait);
    timer.unref?.();
    return true;
  }

  /** Someone who came in after this person: their offer is waited for. */
  expect(person) {
    if (!person?.id || person.id === this.me) return;
    // Back, after a place was kept for them: what is left of the old connection goes.
    if (this.waits.delete(person.id)) this.unlink(person.id);
    this.entries.set(person.id, (this.entries.get(person.id) || 0) + 1);
    this.names.set(person.id, person.name || '');
    this.changed();
  }

  /** A set-up from one person: their offer, their answer, or a way to reach them. */
  signalled(from, data) {
    if (!from || from === this.me || !data || typeof data !== 'object') return this.line;
    return this.later(async () => {
      if (data.kind === 'offer' && typeof data.sdp === 'string') {
        const { peer } = await this.link({ id: from }, data.relay && typeof data.relay === 'object' ? data.relay : null);
        await peer.pc.setRemoteDescription({ type: 'offer', sdp: data.sdp });
        this.attach(peer);
        await this.flush(peer);
        await peer.pc.setLocalDescription(await peer.pc.createAnswer());
        this.signal(from, { kind: 'answer', sdp: peer.pc.localDescription.sdp });
        this.changed();
        return;
      }
      const peer = this.peers.get(from);
      if (!peer) return;
      if (data.kind === 'again') {
        // They could not reach this computer and ask for the connection to be made anew. Not awaited: it takes its turn after this.
        if (this.me > from || (peer.connected && (!peer.pc || peer.pc.connectionState === 'connected'))) return;
        const lost = this.lost.get(from);
        if (lost?.askedAt && Date.now() - lost.askedAt < JUST_ASKED) return;
        if (lost) lost.askedAt = Date.now();
        this.call({ id: from, name: peer.name });
        return;
      }
      if (data.kind === 'answer' && typeof data.sdp === 'string') {
        await peer.pc.setRemoteDescription({ type: 'answer', sdp: data.sdp });
        await this.flush(peer);
        this.changed();
      } else if (data.kind === 'candidate') {
        if (!peer.pc.remoteDescription) peer.pending.push(data.candidate || null);
        else await Promise.resolve(peer.pc.addIceCandidate(data.candidate || null)).catch(() => {});
      }
    });
  }

  async flush(peer) {
    for (const c of peer.pending.splice(0)) await Promise.resolve(peer.pc.addIceCandidate(c)).catch(() => {});
  }

  unlink(id) {
    const peer = this.peers.get(id);
    if (!peer) return false;
    this.peers.delete(id);
    // Whoever said the call was on air is gone: it is not on air until they say so again.
    if (this.airFrom === id) { this.air = OFF_AIR; this.airFrom = null; }
    try { peer.channel?.close(); } catch { /* closed */ }
    try { peer.pc.close(); } catch { /* closed */ }
    return true;
  }

  /** Someone gone from the call. */
  drop(id) {
    // Said to have left and to have come in again in one go (they changed computers): only the old connection goes.
    const n = this.entries.get(id);
    return this.later(() => this.out(id, this.entries.get(id) !== n));
  }

  out(id, back = false) {
    const known = !back && this.names.delete(id);
    this.lost.delete(id);
    this.waits.delete(id);
    if (this.unlink(id) || known) this.changed();
  }

  /** Told to the others by someone leaving on purpose, so nobody waits for them to come back. */
  bye() { for (const p of this.peers.values()) this.to(p, { t: 'bye' }); }

  setMuted(on) {
    this.muted = Boolean(on) || !this.mic;
    if (this.mic) this.mic.enabled = !this.muted;
    this.tellAll();
  }

  async setCamera(on) {
    if (on && !this.camera) await this.openCamera();
    else if (!on && this.camera) { this.camera.stop(); this.camera = null; }
    if (!on) this.cameraFault = null;
    for (const p of this.peers.values()) this.attach(p);
    this.tellAll();
  }

  /** A screen or window shown in place of the camera, and the camera back when it stops. */
  share(stream) {
    this.screen?.stop();
    this.screen = stream ? stream.getVideoTracks()[0] || null : null;
    if (this.screen) this.screen.onended = () => this.share(null);
    for (const p of this.peers.values()) this.attach(p);
    this.tellAll();
  }

  /**
   * The others told whether the call is on air ('live') or being recorded
   * ('record'), and each whether they are in the picture (`shown`, their
   * ids). Their computers heed it only from whoever may say so; someone who
   * comes in later is told as they connect.
   */
  setAir({ on = false, how = 'live', shown = [] } = {}) {
    this.airing = { on: Boolean(on), how: how === 'record' ? 'record' : 'live', shown: new Set(shown) };
    this.tellAll();
  }

  setHand(on) {
    this.hand = Boolean(on);
    this.tellAll();
  }

  /** Something written to everyone in the call: { id, text, to } with how many it went to, or null for nothing to say. */
  say(text) {
    const words = String(text || '').slice(0, SAY_MOST);
    if (!words.trim()) return null;
    const id = sayId();
    let to = 0;
    for (const p of this.peers.values()) if (this.to(p, { t: 'say', id, text: words })) to += 1;
    return { id, text: words, to };
  }

  /** One person asked to mute. Their computer honours it only from whoever may ask. */
  askMute(id) {
    const peer = this.peers.get(id);
    return peer ? this.to(peer, { t: 'mute' }) : false;
  }

  /** Out of the call: every connection closed, the microphone and camera let go. */
  close() {
    if (this.closed) return;
    this.closed = true;
    clearInterval(this.clock);
    this.lost.clear();
    this.waits.clear();
    for (const id of [...this.peers.keys()]) this.unlink(id);
    this.names.clear();
    this.air = OFF_AIR;
    this.airFrom = null;
    for (const tr of [this.mic, this.camera, this.screen]) { try { tr?.stop(); } catch { /* stopped */ } }
    this.mic = null;
    this.camera = null;
    this.screen = null;
  }
}
