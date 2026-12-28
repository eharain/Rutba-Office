// What waits for one stream's line, bounded by time.
//
// A line stalls: Wi-Fi drops for two seconds, an upload fills. What was made
// meanwhile used to wait in the socket, up to 4 MB of it (7 seconds of a usual
// picture), and all of it left at once when the line came back. A platform
// calls that sending faster than realtime, and marks the stream down (B195).
//
// So the pieces wait here, not in the socket, which is given only what the line
// takes, and three things hold:
//
//  - No picture waits longer than `limitMs`. Older ones go, up to the next key
//    frame. The sound may wait a little longer (`soundMs`), so that on a slow line
//    the pictures make room and the voice has no break in it (S82): it is what the
//    RTMP specification gives as its example, dropping video so that audio comes in
//    time. All of it still leaves in the order of its time stamps, as RTMP asks:
//    sound is never sent ahead of a picture that waits. When the line has stood
//    still, and until what waited is made up, the two go together: there is a
//    break in both either way, and sound kept longer would hold up the pictures.
//    That is for a line that stops and is then well. One that stops again before
//    it has caught up, or is still full a moment after it moves, is a slow line
//    with stops in it, and there the voice comes first: it keeps its longer wait,
//    and the pictures make room for it as on any slow line.
//  - What did wait is sent a little faster than it was made (`pace`), never all
//    at once. A stall shorter than the limit costs the viewer nothing.
//  - A line that takes nothing at all is seen (`stoppedMs`), for the publisher
//    to close and join again.
//
// Time is handed in, so the tests need not wait for it.

const LOW_WATER = 64 * 1024; // the socket is given no more than this beyond the piece it is on
const SLICE = 16 * 1024; // written in slices, so that a slow line is seen moving
const SLACK_MS = 100; // how far ahead of the pace a line that was idle may start
const LONGEST_STEP_MS = 100; // a jump in the time stamps is not that much to send
const SOUND_LONGER_MS = 1000; // how much longer than a picture sound may wait
const STALL_MS = 500; // a line that takes nothing for this long has stalled
const STILL_FULL_MS = 300; // a line this long full after it moves again is slow: a good one has made room by then

export class LineQueue {
  /**
   * @param {object} o
   * @param {(slice: Buffer, done: () => void) => void} o.write  gives the socket bytes; `done` when it has let them go
   * @param {() => void} [o.onWantKey]  every waiting picture was dropped and the line moves: a key frame is needed now
   * @param {number} [o.limitMs]  the longest a picture waits
   * @param {number} [o.soundMs]  the longest sound waits on a line that is only slow
   * @param {number} [o.pace]  how much faster than it was made what has waited goes out
   * @param {number} [o.maxBytes]  a bound on what is held, whatever its age
   * @param {() => number} [o.now]
   */
  constructor({ write, onWantKey = () => {}, limitMs = 2000, soundMs = limitMs + SOUND_LONGER_MS, pace = 1.3, maxBytes = 4 * 1024 * 1024, now = () => performance.now() }) {
    this.writeFn = write;
    this.onWantKey = onWantKey;
    this.limitMs = limitMs;
    this.soundMs = soundMs;
    this.pace = pace;
    this.maxBytes = maxBytes;
    this.now = now;
    this.items = [];
    this.bytes = 0; // waiting here
    this.inFlight = 0; // given to the socket and not yet gone
    this.dropped = 0; // pictures
    this.droppedSound = 0;
    this.waitingForKey = true;
    this.wantKey = false;
    // The pace of each kind: { credit, at, stamp }. Sound that comes late, behind the pictures, is paced as well.
    this.paces = { video: { credit: SLACK_MS, at: now(), stamp: null }, audio: { credit: SLACK_MS, at: now(), stamp: null } };
    this.began = false; // the first key frame has come
    this.progressAt = now();
    this.stalled = false;
    this.behind = false; // the line stood still, and what waited is not made up yet
    this.slow = false; // and it is no good line that stopped once, but a slow one with stops in it
    this.fullSince = null; // when it moved again, while it has been full ever since
    this.stoppedMs = 0;
    this.seenAt = now();
    this.timer = null;
    this.closed = false;
    this.fresh();
  }

  fresh() {
    this.lookAt = this.now();
    this.look0 = { dropped: this.dropped, waitedMs: 0, carried: 0, each: [], stalls: 0, heldMs: 0, stalled: this.stalled };
  }

  /** One piece: { kind: 'video' | 'audio' | 'other', stamp, key, config, body: Buffer }. Whether it was taken. */
  push(item) {
    if (this.closed) return false;
    if (item.kind === 'video' && !item.config) {
      if (this.waitingForKey && !item.key) { this.dropped += 1; return false; }
      this.waitingForKey = false;
      // The pictures before the first key frame are no fault of the line's.
      if (!this.began) { this.began = true; this.look0.dropped = this.dropped; }
    }
    this.items.push({ ...item, at: this.now() });
    this.bytes += item.body.length;
    this.pump();
    return true;
  }

  /** How long the oldest piece has waited. */
  waitedMs() {
    return this.items.length ? this.now() - this.items[0].at : 0;
  }

  /** What is too old goes: sound by its age, pictures up to a key frame that is not, or all of them. */
  trim() {
    if (!this.items.length) return;
    const over = this.bytes > this.maxBytes;
    const tooOld = this.now() - this.limitMs;
    if (!over && this.items[0].at >= tooOld) return;
    const picture = (x) => x.kind === 'video' && !x.config;
    if (over || this.items.some((x) => picture(x) && x.at < tooOld)) {
      const from = over ? -1 : this.items.findIndex((x) => picture(x) && x.key && x.at >= tooOld);
      const had = this.items.length;
      this.items = this.items.filter((x, i) => !picture(x) || (from >= 0 && i >= from));
      this.dropped += had - this.items.length;
      if (from < 0) { this.waitingForKey = true; this.wantKey = true; }
    }
    const had = this.items.length;
    // After a stop the sound goes with the pictures: kept, it would hold up the first new picture. Not on a slow line.
    const oldest = this.behind && !this.slow ? tooOld : this.now() - this.soundMs;
    this.items = this.items.filter((x) => x.kind !== 'audio' || x.config || x.at >= oldest);
    this.droppedSound += had - this.items.length;
    this.bytes = this.items.reduce((n, x) => n + x.body.length, 0);
  }

  /** Give the socket what the line has room for, at the pace. */
  pump() {
    if (this.closed) return;
    this.note();
    if (this.behind && !this.stalled && this.waitedMs() < this.limitMs / 4) { this.behind = false; this.slow = false; this.fullSince = null; }
    if (this.fullSince != null && this.now() - this.fullSince >= STILL_FULL_MS) { this.slow = true; this.fullSince = null; }
    this.trim();
    while (this.inFlight < LOW_WATER) {
      if (this.wantKey) {
        this.wantKey = false;
        if (this.waitingForKey) this.onWantKey();
      }
      if (!this.items.length) { this.fullSince = null; return; }
      const p = this.items[0].config ? null : this.paces[this.items[0].kind];
      if (p) {
        const t = this.now();
        p.credit = Math.min(SLACK_MS, p.credit + (t - p.at) * this.pace);
        p.at = t;
        if (p.credit < 0) {
          this.fullSince = null; // the pace holds it, not the line
          if (!this.timer) {
            this.timer = setTimeout(() => { this.timer = null; this.pump(); }, Math.max(1, Math.ceil(-p.credit / this.pace)));
            this.timer.unref?.();
          }
          return;
        }
      }
      const item = this.items.shift();
      this.bytes -= item.body.length;
      if (p) {
        if (p.stamp != null) p.credit -= Math.min(LONGEST_STEP_MS, Math.max(0, item.stamp - p.stamp));
        p.stamp = item.stamp;
      }
      this.give(item.body);
    }
  }

  give(body) {
    if (!this.inFlight) this.progressAt = this.now();
    this.inFlight += body.length;
    for (let at = 0; at < body.length; at += SLICE) {
      const slice = body.subarray(at, at + SLICE);
      this.writeFn(slice, () => this.gone(slice.length));
    }
  }

  /** The socket has let some bytes go: the line moves. */
  gone(n) {
    this.inFlight -= n;
    this.look0.carried += n;
    const second = Math.floor((this.now() - this.lookAt) / 1000);
    this.look0.each[second] = (this.look0.each[second] || 0) + n;
    this.progressAt = this.now();
    if (this.stalled) this.fullSince ??= this.now();
    this.stalled = false;
    this.stoppedMs = 0;
    this.pump();
  }

  /**
   * Looked at often: the longest wait, how much of the time the line itself
   * held things up, and whether it has stopped. Time in which this program was
   * itself held up counts for little, so a frozen computer is not taken for a
   * stopped line.
   */
  note() {
    const t = this.now();
    const step = Math.min(t - this.seenAt, 1000);
    this.seenAt = t;
    this.look0.waitedMs = Math.max(this.look0.waitedMs, this.waitedMs());
    if (this.inFlight >= LOW_WATER && this.items.length) this.look0.heldMs += step;
    if (!this.inFlight) { this.stoppedMs = 0; return; }
    if (t - this.progressAt < STALL_MS) return;
    this.stoppedMs += step;
    if (this.stalled || this.stoppedMs < STALL_MS) return;
    if (this.behind) this.slow = true; // stopped again before the last stop was made up
    this.stalled = true;
    this.behind = true;
    this.look0.stalled = true;
    this.look0.stalls += 1;
  }

  /**
   * How the line did since the last look: { dropped, queued (the longest wait
   * against the limit), stalls (how many began), stalled (whether it stood still
   * for any of it), held (the part of the time the
   * line, and not the pace, held things up), behind (a stop is still being made
   * up), carriedKbps, each (the same for
   * each second of the look), stoppedMs }.
   */
  look() {
    this.note();
    const { dropped, waitedMs, carried, each, stalls, stalled, heldMs } = this.look0;
    const ms = Math.max(1, this.now() - this.lookAt);
    const seconds = Array(Math.max(1, Math.round(ms / 1000))).fill(0);
    each.forEach((n, i) => { seconds[Math.min(i, seconds.length - 1)] += n; });
    const out = {
      dropped: this.began ? this.dropped - dropped : 0,
      queued: waitedMs / this.limitMs,
      stalls,
      stalled,
      held: Math.min(1, heldMs / ms),
      behind: this.behind,
      carriedKbps: Math.round((carried * 8) / ms),
      each: seconds.map((n) => Math.round((n * 8) / 1000)),
      stoppedMs: Math.round(this.stoppedMs),
    };
    this.fresh();
    return out;
  }

  close() {
    this.closed = true;
    clearTimeout(this.timer);
    this.items = [];
    this.bytes = 0;
  }
}
