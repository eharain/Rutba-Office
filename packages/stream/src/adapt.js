// Go Live keeps up with the upload (owner, 2026-10-20: "how do the system
// cater for slower connections and drop frames of voice and videos and lower
// the quality to keep it upto speed").
//
// Every few seconds the destinations say how they did since the last look
// (line-queue.js): pictures dropped, how long things waited, whether the line
// stalled, and how much it carried. Two kinds of trouble are told apart (B195):
//
//  - A line too slow for the picture is given what it was seen to carry, less a
//    margin, at the first look that shows it, not a quarter at a time while
//    seconds pile up.
//  - A line that stalls and comes back lowers it a quarter for each stall, and
//    not below half: a smaller picture does not mend a stall, but it is made up
//    sooner. Waiting that is only the making up of a stall lowers nothing.
//
// When every destination has kept up for a while, it goes
// back up a tenth at a time, never above what was asked for. The sound
// is never touched: a stream is still watchable on a poor picture, not on a
// broken voice. One encoder feeds every destination, so the slowest sets it.

const AUDIO_KBPS = 128; // the sound's share of what a line carries

export class BitrateGovernor {
  /**
   * @param {object} o
   * @param {number} o.target the bitrate asked for, kb/s
   * @param {number} [o.floor] the lowest it goes, kb/s (a quarter of the target, at least 300)
   * @param {number} [o.recoverMs] how long every destination keeps up before it goes up again
   * @param {number} [o.start] the bitrate to begin at, when the upload is known to be small (upload.js)
   */
  constructor({ target, floor = Math.max(300, Math.round(target * 0.25)), recoverMs = 10000, start = target }) {
    this.target = target;
    this.floor = Math.min(floor, target);
    this.recoverMs = recoverMs;
    this.kbps = Math.min(target, Math.max(this.floor, Math.round(start)));
    this.calmSince = null;
  }

  /**
   * One look at the destinations: [{ dropped, queued, stalls, stalled, held, carriedKbps }],
   * each as LineQueue.look() says it. Answers the bitrate to encode at now.
   */
  tick(destinations, now = Date.now()) {
    let next = this.kbps;
    let calm = true;
    for (const { dropped = 0, queued = 0, stalls = 0, stalled = false, held = 1, carriedKbps = null } of destinations) {
      if (stalls) {
        calm = false;
        next = Math.min(next, Math.max(this.floor, this.target * 0.5, this.kbps * 0.75));
      } else if (dropped > 0 || queued > 0.25) {
        calm = false;
        // Held up by the line and not by the pace, and moving all the while: what it
        // carried is what it can carry. A look with a stall in it says nothing of that.
        if (stalled || (held < 0.5 && !dropped)) continue;
        next = Math.min(next, carriedKbps == null || held < 0.5 ? this.kbps * 0.75 : carriedKbps * 0.85 - AUDIO_KBPS);
      }
    }
    if (!calm) {
      this.kbps = Math.min(this.kbps, Math.max(this.floor, Math.round(next)));
      this.calmSince = now;
      return this.kbps;
    }
    if (this.calmSince == null) this.calmSince = now;
    if (this.kbps < this.target && now - this.calmSince >= this.recoverMs) {
      this.kbps = Math.min(this.target, Math.round(this.kbps * 1.1));
      this.calmSince = now;
    }
    return this.kbps;
  }

  /** Whether the picture is below what was asked for, and so says so to the person streaming. */
  get lowered() {
    return this.kbps < this.target;
  }
}
