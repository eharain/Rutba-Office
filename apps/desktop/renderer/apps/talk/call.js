// One call: the two computers connected straight to each other (WebRTC),
// or through a relay when they cannot be. The introducer passes the set-up
// between them (the offer, the answer, the connection candidates) and
// nothing else; the voice and the picture are encrypted end to end by
// WebRTC itself, whichever way they travel.
//
// Both ends always carry an audio and a video line, a line without a camera
// sending nothing, so the camera or a shared screen can come and go
// mid-call without the set-up being made again.
//
// On a poor line the voice comes first (meeting/line.js), and a line that is
// lost is joined again by itself: the caller asks the other side to find a
// way anew for the same connection, so its keys, and with them the safety
// code, stay as they were. Where the introducer let go of the call as well,
// having lost one of the two, the caller has it carried again under the same
// name with a number after it, which the other side takes without ringing.
// Each side says in its set-up that it knows all this; with an Office that
// does not, a lost call ends as it always did.

import { Rejoin } from '../../meeting/line.js';
import { LineWatch } from '../../meeting/line-watch.js';

/** What a connection is known by: the fingerprints of its keys, in one order. */
const printsOf = (sdp) => [...new Set([...String(sdp || '').matchAll(/a=fingerprint:\S+ ([0-9A-F:]+)/gi)].map((m) => m[1].toUpperCase()))].sort().join('|');

/** A set-up with a line of our own at its end, which WebRTC passes over: this side can join a lost call again, and which asking this is or answers. */
const withRejoin = (sdp, n = 0) => `${sdp}a=x-rutba-rejoin:${n}\r\n`;
/** The number on that line, or null for an Office that does not know of it. */
const rejoinOf = (sdp) => { const m = /^a=x-rutba-rejoin:(\d{1,6})\s*$/m.exec(String(sdp || '')); return m ? Number(m[1]) : null; };

/**
 * Whether this side's picture is held back for the line, said to the other
 * side the way a set-up is, since only this side knows: a shared document
 * nobody scrolls sends nothing new either.
 */
const heldLine = (held) => `a=x-rutba-picture:${held ? 'held' : 'sent'}\r\n`;
const heldOf = (sdp) => /^a=x-rutba-picture:(held|sent)\s*$/.exec(String(sdp || ''))?.[1] || null;

/** What a call carried again has after its name. */
const AGAIN = /-again-\d+$/;
/** The name a call was first made under, whichever time it is being carried. */
const firstName = (callId) => String(callId || '').replace(AGAIN, '');
/** Whether a call coming in is one already made being carried again: it never rings. */
export const carriedAgain = (callId) => AGAIN.test(String(callId || ''));
/** How long before the introducer is asked again to carry a call it let go of. */
const CARRY_EVERY = 12000;

/** The safety code both people see: the same digits only when nobody sits between them. */
export async function safetyCode(localSdp, remoteSdp) {
  const prints = [localSdp, remoteSdp].map((sdp) => (/a=fingerprint:\S+ ([0-9A-F:]+)/i.exec(String(sdp || ''))?.[1] || '').toUpperCase());
  if (prints.some((p) => !p)) return '';
  const data = new TextEncoder().encode(prints.sort().join('|'));
  const hash = new Uint8Array(await crypto.subtle.digest('SHA-256', data));
  // Twelve digits in three groups of four, read out loud or compared on screen.
  let n = 0n;
  for (let i = 0; i < 8; i++) n = (n << 8n) | BigInt(hash[i]);
  const digits = (n % 1000000000000n).toString().padStart(12, '0');
  return `${digits.slice(0, 4)} ${digits.slice(4, 8)} ${digits.slice(8)}`;
}

export class Call {
  /**
   * @param {object} o
   * @param {object} o.shell
   * @param {string} o.callId
   * @param {{ id, name }} o.peer
   * @param {boolean} o.video whether this side starts with its camera
   * @param {boolean} o.outgoing
   * @param {(call: Call) => void} o.onChange
   * @param {() => boolean} [o.there] whether the introducer could bring the other person a call now
   */
  constructor({ shell, callId, peer, video, outgoing, onChange, there = () => true }) {
    Object.assign(this, { shell, callId, peer, video, outgoing, onChange, there });
    this.state = outgoing ? 'calling' : 'ringing';
    this.pc = null;
    this.mic = null;
    this.camera = null;
    this.screen = null;
    this.remote = new MediaStream();
    this.pending = [];
    this.muted = false;
    this.code = '';
    this.reason = '';
    this.startedAt = 0;
    /** The line was lost and is being joined again; the call itself goes on. */
    this.rejoining = false;
    this.lost = null;
    /** Whether the other side can join a lost call again, and the number of this side's last asking, and whether it is unanswered. */
    this.knows = false;
    this.asked = 0;
    this.waiting = false;
    /** The introducer no longer carries this call: what goes on goes on without it until it is carried again. */
    this.alone = false;
    this.carryAt = 0;
    this.watch = null;
    /** Whether the other side holds its picture back, by what it last said, and what this side last said of its own. */
    this.theirsHeld = false;
    this.toldHeld = false;
    this.clock = null;
    this.setUp = Promise.resolve();
  }

  changed() { this.onChange?.(this); }

  async media(video) {
    this.mic = (await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true }, video: false })).getAudioTracks()[0] || null;
    if (video) {
      try {
        this.camera = (await navigator.mediaDevices.getUserMedia({ video: { width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false })).getVideoTracks()[0] || null;
      } catch {
        this.camera = null;
      }
    }
  }

  async connection(extraRelay = null) {
    const setup = await this.shell.talk.callSetup();
    const iceServers = [...setup.iceServers, ...(extraRelay?.urls?.length ? [extraRelay] : [])];
    const pc = new RTCPeerConnection({ iceServers });
    this.pc = pc;
    pc.onicecandidate = (e) => {
      this.shell.talk.send({ type: 'call.candidate', callId: this.callId, candidate: e.candidate ? e.candidate.toJSON() : null }).catch(() => {});
    };
    pc.ontrack = (e) => {
      if (!this.remote.getTracks().includes(e.track)) this.remote.addTrack(e.track);
      this.changed();
    };
    pc.onconnectionstatechange = async () => {
      if (pc.connectionState === 'connected' && this.state !== 'connected') {
        this.state = 'connected';
        this.startedAt = Date.now();
        this.watch = new LineWatch(pc);
        this.clock = setInterval(() => this.tick(), 1000);
        this.clock.unref?.();
        this.code = await safetyCode(pc.localDescription?.sdp, pc.remoteDescription?.sdp);
        this.changed();
      } else if (pc.connectionState === 'connected') {
        if (this.lost) this.watch.again();
        this.lost = null;
        this.rejoining = false;
        this.changed();
      } else if (this.state === 'connected' && this.knows && ['disconnected', 'failed'].includes(pc.connectionState)) {
        this.lost ||= new Rejoin(Date.now());
        this.tick();
      } else if (pc.connectionState === 'failed') {
        this.end('failed');
      }
    };
    return { pc, offerRelay: setup.offerRelay };
  }

  /** Once a second while the call is on: the line looked at, or the lost one joined again. */
  async tick(at = Date.now()) {
    if (this.state !== 'connected') return;
    // The other side closed the connection itself, which only it can: it hung up, and no message could say so.
    if (this.pc.getSenders?.()[0]?.transport?.state === 'closed') { this.end('hung-up'); return; }
    const able = !this.alone || this.there();
    if (!this.lost) {
      if (this.alone && this.knows && this.outgoing && able && at - this.carryAt >= CARRY_EVERY) { this.carryAt = at; await this.ask(); }
      if (await this.watch.look(at)) this.changed();
      this.tellHeld();
      return;
    }
    const step = this.lost.next(at, { failed: this.pc.connectionState === 'failed', able });
    if (step === 'over') { this.end('failed'); return; }
    if (step === 'wait') return;
    if (!this.rejoining) { this.rejoining = true; this.changed(); }
    if (step === 'ask' && this.outgoing) await this.ask();
  }

  /** The caller asks for a new way to the other side, for this same connection. Of the two only the caller asks, so they never ask each other at once. */
  ask() {
    this.setUp = this.setUp.then(async () => {
      if (this.state !== 'connected') return;
      if (this.lost) this.pc.restartIce();
      this.asked += 1;
      this.waiting = true;
      if (this.alone) {
        // One already asked for under the last number and never answered is let go of first.
        if (carriedAgain(this.callId)) await this.shell.talk.send({ type: 'call.end', callId: this.callId, reason: 'failed' });
        this.callId = `${firstName(this.callId)}-again-${this.asked}`;
      }
      await this.pc.setLocalDescription(await this.pc.createOffer());
      const sdp = withRejoin(this.pc.localDescription.sdp, this.asked);
      await this.shell.talk.send(this.alone
        ? { type: 'call.offer', to: this.peer.id, callId: this.callId, sdp, video: this.video }
        : { type: 'call.update', callId: this.callId, kind: 'offer', sdp });
    }).catch(() => { this.lost?.unsent(Date.now()); });
    return this.setUp;
  }

  /** The other side told once when this side's picture is held back or sent on, so its screen shows a face and not the last picture that came. */
  tellHeld() {
    const held = this.watch.held;
    if (held === this.toldHeld || !this.knows || this.alone || this.state !== 'connected') return;
    this.toldHeld = held;
    this.shell.talk.send({ type: 'call.update', callId: this.callId, kind: 'answer', sdp: heldLine(held) }).catch(() => { this.toldHeld = !held; });
  }

  /** Whether this is the very connection the call was made with, at the other end: anything else is not heeded. */
  same(sdp) { return this.state === 'connected' && printsOf(sdp) !== '' && printsOf(sdp) === printsOf(this.pc.remoteDescription?.sdp); }

  /** What the other side says about joining again. */
  update({ kind, sdp }) {
    const held = heldOf(sdp);
    if (held) { this.theirsHeld = held === 'held'; this.changed(); return this.setUp; }
    this.setUp = this.setUp.then(async () => {
      if (!this.same(sdp)) return;
      if (kind === 'offer' && !this.outgoing) await this.shell.talk.send({ type: 'call.update', callId: this.callId, kind: 'answer', sdp: await this.again(sdp) });
      else if (kind === 'answer') await this.found(sdp);
    }).catch(() => {});
    return this.setUp;
  }

  /** The called side's answer to an asking. */
  async again(sdp) {
    await this.pc.setRemoteDescription({ type: 'offer', sdp });
    await this.pc.setLocalDescription(await this.pc.createAnswer());
    return withRejoin(this.pc.localDescription.sdp, rejoinOf(sdp) ?? 0);
  }

  /** The caller hears the answer: only the one to its last asking fits. */
  async found(sdp) {
    if (!this.waiting || rejoinOf(sdp) !== this.asked) return;
    await this.pc.setRemoteDescription({ type: 'answer', sdp });
    this.waiting = false;
    this.alone = false;
    await this.flush();
  }

  /** A call coming in that is this one, carried again: taken without a word. Answers whether it was. */
  resume({ callId, from, sdp }) {
    if (this.outgoing || from?.id !== this.peer.id || !carriedAgain(callId) || firstName(callId) !== firstName(this.callId) || !this.same(sdp)) return false;
    this.callId = callId;
    this.alone = false;
    this.setUp = this.setUp.then(async () => {
      if (this.same(sdp)) await this.shell.talk.send({ type: 'call.answer', callId, sdp: await this.again(sdp) });
    }).catch(() => {});
    return true;
  }

  /**
   * The introducer let go of the call, as it does when one side's connection
   * to it drops, or could not carry it again just now. The two are connected
   * without it, so the call goes on. Answers whether it does.
   */
  letGoOf() {
    if (this.state !== 'connected' || !this.knows) return false;
    // Nobody to answer the last asking any more: the next one goes the other way, and soon.
    if (!this.alone) { this.alone = true; this.lost?.unsent(Date.now()); }
    return true;
  }

  /** The line as a screen shows it: 'again' (being joined again), 'held' (this side's, and its picture is not sent), 'mine' or 'theirs' (whose is poor), or ''. */
  lineNow() {
    if (this.state !== 'connected') return '';
    if (this.rejoining) return 'again';
    if (this.watch?.held) return 'held';
    return this.watch?.mine ? 'mine' : this.watch?.theirs ? 'theirs' : '';
  }

  /** The two lines, audio and video, given this side's tracks. */
  attach() {
    for (const t of this.pc.getTransceivers()) {
      const kind = t.receiver.track?.kind;
      if (kind === 'audio') { t.sender.replaceTrack(this.mic).catch(() => {}); t.direction = 'sendrecv'; }
      if (kind === 'video') { t.sender.replaceTrack(this.screen || this.camera).catch(() => {}); t.direction = 'sendrecv'; }
    }
  }

  /** Calling: the offer goes out with this side's relay offered, if it has one of its own. */
  async place() {
    await this.media(this.video);
    const { pc, offerRelay } = await this.connection();
    pc.addTransceiver('audio', { direction: 'sendrecv' });
    pc.addTransceiver('video', { direction: 'sendrecv' });
    this.attach();
    await pc.setLocalDescription(await pc.createOffer());
    const sent = await this.shell.talk.send({ type: 'call.offer', to: this.peer.id, callId: this.callId, sdp: withRejoin(pc.localDescription.sdp), video: this.video, relay: offerRelay || undefined });
    this.changed();
    return sent;
  }

  /** Answering: the caller's offer, this side's lines, and the answer back. */
  async answer({ sdp, relay = null, video }) {
    this.video = Boolean(video);
    this.knows = rejoinOf(sdp) !== null;
    this.state = 'connecting';
    this.changed();
    await this.media(this.video);
    const { pc } = await this.connection(relay);
    await pc.setRemoteDescription({ type: 'offer', sdp });
    this.attach();
    await this.flush();
    await pc.setLocalDescription(await pc.createAnswer());
    await this.shell.talk.send({ type: 'call.answer', callId: this.callId, sdp: withRejoin(pc.localDescription.sdp) });
  }

  async answered(sdp) {
    // The answer to the call being carried again.
    if (this.state === 'connected') { await this.update({ kind: 'answer', sdp }); return; }
    this.knows = rejoinOf(sdp) !== null;
    this.state = 'connecting';
    await this.pc.setRemoteDescription({ type: 'answer', sdp });
    await this.flush();
    this.changed();
  }

  async candidate(c) {
    if (!this.pc || !this.pc.remoteDescription || this.waiting) { this.pending.push(c); return; }
    await this.pc.addIceCandidate(c || null).catch(() => {});
  }

  async flush() {
    const list = this.pending.splice(0);
    for (const c of list) await this.pc.addIceCandidate(c || null).catch(() => {});
  }

  setMuted(on) {
    this.muted = on;
    if (this.mic) this.mic.enabled = !on;
    this.changed();
  }

  async setCamera(on) {
    if (on && !this.camera) {
      try {
        this.camera = (await navigator.mediaDevices.getUserMedia({ video: { width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false })).getVideoTracks()[0] || null;
      } catch {
        this.camera = null;
      }
    } else if (!on && this.camera) {
      this.camera.stop();
      this.camera = null;
    }
    this.video = Boolean(this.camera);
    if (this.pc) this.attach();
    this.changed();
  }

  /** A screen or window shared in place of the camera, and the camera back when it stops. */
  async share(stream) {
    this.screen?.stop();
    this.screen = stream ? stream.getVideoTracks()[0] || null : null;
    if (this.screen) this.screen.onended = () => this.share(null);
    if (this.pc) this.attach();
    this.changed();
  }

  /** Hang up, decline or let go: tells the other side unless it was the other side that ended it. */
  end(reason = 'hung-up', { tell = true } = {}) {
    if (this.state === 'ended') return;
    const was = this.state;
    this.state = 'ended';
    this.reason = reason;
    clearInterval(this.clock);
    this.rejoining = false;
    if (tell) {
      const type = was === 'ringing' && !this.outgoing ? 'call.decline' : 'call.end';
      this.shell.talk.send({ type, callId: this.callId, reason }).catch(() => {});
    }
    for (const t of [this.mic, this.camera, this.screen]) t?.stop();
    try { this.pc?.close(); } catch { /* closed */ }
    this.changed();
  }
}
