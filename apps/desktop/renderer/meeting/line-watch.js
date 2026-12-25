// One connection looked at once a second: its figures read, the rules in
// line.js asked, and the picture held back or sent on as they say. Used by a
// call between two (apps/talk/call.js) and for each pair of a small meeting
// (mesh.js). Whoever makes one calls look(); it keeps no clock of its own.

import { LOST, BOTH, REPORT_LASTS, PictureRule, poorly, readLine } from './line.js';

/** The sender of a connection's picture, or null. */
const pictureSender = (pc) => pc.getTransceivers?.().find((t) => t.receiver?.track?.kind === 'video')?.sender || null;

export class LineWatch {
  /** @param {RTCPeerConnection} pc */
  constructor(pc) {
    this.pc = pc;
    this.rule = new PictureRule();
    this.read = null;
    this.out = poorly();
    this.in = poorly();
    /** Whether this side's picture is held back because the line cannot carry it. */
    this.held = false;
    this.joinedAt = null;
    /** The most the picture may take, in kb/s, or null for no limit; and what it keeps to now. */
    this.limit = null;
    this.kept = null;
  }

  /** The line was lost and is back: what went missing meanwhile says nothing about how it is now. */
  again(at = Date.now()) {
    this.joinedAt = at;
    this.out = poorly();
    this.in = poorly();
  }

  /** Whether what this side sends gets through badly, and whether the other side's voice does. */
  get mine() { return this.held || this.out.value; }
  get theirs() { return this.in.value; }

  /** Looked at now: true when something a screen shows has changed. */
  async look(at) {
    if (typeof this.pc.getStats !== 'function' || this.pc.connectionState !== 'connected') return false;
    let read;
    try {
      const report = await this.pc.getStats();
      const now = globalThis.performance ? performance.timeOrigin + performance.now() : at;
      read = readLine([...report.values()].map((s) => (s.type === 'remote-inbound-rtp' ? { type: s.type, fractionLost: s.fractionLost, age: Math.max(0, now - s.timestamp) } : s)), this.read);
    } catch { return false; }
    if (this.joinedAt !== null && at - this.joinedAt < REPORT_LASTS) { read.lost = 0; read.heard = 0; }
    const was = `${this.mine}${this.theirs}${this.held}`;
    this.read = read;
    const sender = pictureSender(this.pc);
    // With no picture to send the line's room is not measured, and nothing is there to hold.
    if (sender?.track) await this.hold(sender, !this.rule.next(read, at));
    else if (this.held) { this.rule = new PictureRule(); await this.hold(sender, false); }
    if (sender?.track) await this.fit(sender);
    const narrow = Boolean(sender?.track) && !this.held && read.room !== null && read.room < BOTH;
    this.out.next(narrow || read.lost >= LOST, at);
    this.in.next(read.heard >= LOST, at);
    return was !== `${this.mine}${this.theirs}${this.held}`;
  }

  /** The picture kept to the limit given, or let go of it. */
  async fit(sender) {
    if (this.limit === this.kept) return;
    const limit = this.limit;
    try {
      const p = sender.getParameters();
      if (!p.encodings?.length) return;
      const [e] = p.encodings;
      if (limit) e.maxBitrate = limit * 1000; else delete e.maxBitrate;
      await sender.setParameters(p);
      this.kept = limit;
    } catch { /* tried again at the next look */ }
  }

  /** The picture stopped or sent on, with nothing set up anew: the line for it stays, empty. */
  async hold(sender, on) {
    if (on === this.held) return;
    try {
      const p = sender.getParameters();
      if (!p.encodings?.length) return;
      p.encodings[0].active = !on;
      await sender.setParameters(p);
      this.held = on;
    } catch { /* tried again at the next look */ }
  }
}
