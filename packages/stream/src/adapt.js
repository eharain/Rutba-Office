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
//    sooner. Waiting that is only the making up of a stall lowers nothing, nor do
//    pictures let go then to make room for the sound: they are the stall's.
//
// When every destination has kept up for a while, it goes
// back up a tenth at a time, never above what was asked for. One encoder feeds
// every destination, so the slowest sets it.
//
// A very poor line is still behind at the lowest rate, and stays seconds late
// (S73). Then comes a last step: half as low again, and fewer pictures a second
// with it, so that each is still worth looking at. All the pictures are back
// once the usual lowest rate has been carried for a calm while.
//
// The sound is touched last and put back first (S82): a stream is still
// watchable on a poor picture, not on a broken voice. Only when the picture can
// go no lower and the line is still behind does it go down a rate, and nothing
// of the picture goes up again before the sound is back.

const AUDIO_KBPS = 128; // the sound's share of what a line carries
/** Still behind after this many looks at the lowest there is: time for what waited from before to have gone. */
const STILL_BEHIND = 3;
/** The pictures a second of the last step, or as near as leaving out whole pictures comes. */
const FEWER_FPS = 15;

export class BitrateGovernor {
  /**
   * @param {object} o
   * @param {number} o.target the bitrate asked for, kb/s
   * @param {number} [o.floor] the lowest it goes, kb/s (a quarter of the target, at least 300)
   * @param {number} [o.last] the lowest of the last step, kb/s; left out, there is no last step
   * @param {number} [o.fps] the pictures a second asked for
   * @param {number} [o.recoverMs] how long every destination keeps up before it goes up again
   * @param {number} [o.start] the bitrate to begin at, when the upload is known to be small (upload.js)
   */
  constructor({ target, floor = Math.max(300, Math.round(target * 0.25)), last = 0, fps = 30, recoverMs = 10000, start = target }) {
    this.target = target;
    this.floor = Math.min(floor, target);
    const fewer = Math.max(1, Math.round(fps / FEWER_FPS));
    // The two come together: with no pictures to leave out, the usual lowest rate is the lowest there is.
    this.last = last > 0 && fewer > 1 ? Math.min(last, this.floor) : this.floor;
    this.fewer = this.last < this.floor ? fewer : 1;
    this.recoverMs = recoverMs;
    this.kbps = Math.min(target, Math.max(this.floor, Math.round(start)));
    this.calmSince = null;
    this.atLast = false;
    this.behind = 0; // looks in a row at the lowest rate, and still behind
    this.trouble = ''; // the last look's: 'line' when it is too slow, 'stall', or nothing
  }

  /** One picture in how many is made: 1 is all of them. */
  get every() {
    return this.atLast ? this.fewer : 1;
  }

  /** Whether the picture can go no lower. */
  get lowest() {
    return this.kbps <= this.last;
  }

  /**
   * One look at the destinations: [{ dropped, queued, stalls, stalled, held, behind, carriedKbps }],
   * each as LineQueue.look() says it. Answers the bitrate to encode at now.
   * `soundKbps` is what the sound is sent at; with `hold` nothing goes up, as the sound comes first.
   */
  tick(destinations, now = Date.now(), { soundKbps = AUDIO_KBPS, hold = false } = {}) {
    let next = this.kbps;
    let calm = true;
    let slow = false;
    const floor = this.atLast ? this.last : this.floor;
    for (const { dropped = 0, queued = 0, stalls = 0, stalled = false, held = 1, behind = false, carriedKbps = null } of destinations) {
      if (stalls) {
        calm = false;
        next = Math.min(next, Math.max(floor, this.target * 0.5, this.kbps * 0.75));
      } else if (dropped > 0 || queued > 0.25) {
        calm = false;
        // Held up by the line and not by the pace, and moving all the while: what it
        // carried is what it can carry. A look with a stall in it says nothing of that,
        // nor do pictures let go while a stall is made up at the pace.
        if (stalled || (held < 0.5 && (!dropped || behind))) continue;
        slow = true;
        next = Math.min(next, carriedKbps == null || held < 0.5 ? this.kbps * 0.75 : carriedKbps * 0.85 - soundKbps);
      }
    }
    this.trouble = slow ? 'line' : calm ? '' : 'stall';
    if (!calm) {
      this.behind = slow && this.kbps <= this.floor ? this.behind + 1 : 0;
      if (!this.atLast && this.fewer > 1 && this.behind >= STILL_BEHIND) this.atLast = true;
      this.kbps = Math.min(this.kbps, Math.max(this.atLast ? this.last : this.floor, Math.round(next)));
      this.calmSince = now;
      return this.kbps;
    }
    this.behind = 0;
    if (this.calmSince == null || hold) this.calmSince = now;
    if (now - this.calmSince >= this.recoverMs) {
      // The same rate with all the pictures sends no more than it did with fewer, so they come back by themselves first.
      if (this.atLast && this.kbps >= Math.min(this.floor, this.target)) this.atLast = false;
      else if (this.kbps < this.target) this.kbps = Math.min(this.target, this.atLast ? this.floor : Infinity, Math.round(this.kbps * 1.1));
      else return this.kbps;
      this.calmSince = now;
    }
    return this.kbps;
  }

  /** Whether the picture is below what was asked for, and so says so to the person streaming. */
  get lowered() {
    return this.kbps < this.target;
  }
}

/** The one sound every picture shares: down a rate only when a picture can go no lower and its line is still behind, and up first. */
export class SoundGovernor {
  /**
   * @param {object} o
   * @param {number[]} o.rates  the rates the encoder makes, kb/s, the usual one first and each lower than the last
   * @param {number} [o.recoverMs]  how long every line keeps up before it goes up again
   */
  constructor({ rates, recoverMs = 10000 }) {
    this.rates = rates;
    this.recoverMs = recoverMs;
    this.at = 0;
    this.behind = 0;
    this.calmSince = null;
  }

  get kbps() { return this.rates[this.at]; }

  get target() { return this.rates[0]; }

  get lowered() { return this.at > 0; }

  /** After the pictures' own look, with the governors of the pictures going out. Answers the rate to encode at now. */
  tick(pictures, now = Date.now()) {
    const calm = pictures.every((g) => !g.trouble);
    this.behind = pictures.some((g) => g.lowest && g.trouble === 'line') ? this.behind + 1 : 0;
    if (!calm || this.calmSince == null) this.calmSince = now;
    if (this.behind >= STILL_BEHIND && this.at < this.rates.length - 1) {
      this.at += 1;
      this.behind = 0;
    } else if (calm && this.at && now - this.calmSince >= this.recoverMs) {
      this.at -= 1;
      this.calmSince = now;
    }
    return this.kbps;
  }
}
