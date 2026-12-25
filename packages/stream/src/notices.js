// What the window says in plain words while a broadcast runs, and before it
// (B196): that the line is behind or has stopped, that this computer cannot
// keep up, and that the broadcast has no sound. No React and no window, so the
// rules are tested in Node.
//
// Nothing here stops anything: a broadcast without sound is allowed.
//
// It is looked at about once a second. Each notice comes only when its trouble
// has lasted, and goes only when all has been well for some seconds, so it does
// not come and go while a line or a computer is on the edge.

/** Trouble has to last this long before it is said, and be over this long before it is taken away. */
const SAY_MS = { line: 0, computer: 5000, sound: 2000 };
const CLEAR_MS = { line: 4000, computer: 6000, sound: 0 };
/** Under this much of the pictures asked for, the computer is not keeping up; above the second it is again. */
const TOO_FEW = 0.7;
const ENOUGH = 0.85;
/** Sound that is on and gives nothing at all for this long is said too: an unplugged microphone gives no error. */
export const QUIET_MS = 20000;
/** Quieter than any microphone that is really open. */
export const NOTHING = 1e-5;

/** One notice: said once it has lasted, held until it has been over for some time. */
class Held {
  constructor(say, clear) { this.say = say; this.clear = clear; this.reset(); }

  reset() { this.shown = null; this.badSince = null; this.goodSince = null; }

  look(value, now) {
    if (value) {
      this.goodSince = null;
      this.badSince ??= now;
      if (this.shown || now - this.badSince >= this.say) this.shown = value;
    } else {
      this.badSince = null;
      this.goodSince ??= now;
      if (now - this.goodSince >= this.clear) this.shown = null;
    }
    return this.shown;
  }
}

/** The streams whose line is in trouble, the worst first: { how: 'stopped' | 'behind', ids } or null. */
export function lineTrouble(destinations = []) {
  const stopped = destinations.filter((d) => d.state === 'reconnecting' || (d.state === 'live' && d.line === 'stopped'));
  if (stopped.length) return { how: 'stopped', ids: stopped.map((d) => d.id) };
  const behind = destinations.filter((d) => d.state === 'live' && d.line === 'behind');
  return behind.length ? { how: 'behind', ids: behind.map((d) => d.id) } : null;
}

export class LiveNotices {
  constructor() {
    this.line = new Held(SAY_MS.line, CLEAR_MS.line);
    this.computer = new Held(SAY_MS.computer, CLEAR_MS.computer);
    this.sound = new Held(SAY_MS.sound, CLEAR_MS.sound);
    this.counts = new Map();
    this.slow = false;
    this.heardAt = null;
  }

  /**
   * The share of the pictures asked for that were made since the last look, of
   * the encoder that made fewest; null when it cannot be said yet. One told to
   * make fewer for a poor line (`every`) is measured by what it was told (S73).
   */
  made(encoders, fps, now) {
    let least = null;
    const seen = new Set();
    for (const { shape, frames, every = 1 } of encoders) {
      seen.add(shape);
      const was = this.counts.get(shape);
      this.counts.set(shape, { frames, every, at: now });
      // One that has just started, or started again, or been told otherwise, is not judged on its first look.
      if (!was || was.every !== every || frames < was.frames || now <= was.at || !(fps > 0)) continue;
      const share = (frames - was.frames) / (((fps / every) * (now - was.at)) / 1000);
      least = least == null ? share : Math.min(least, share);
    }
    for (const shape of [...this.counts.keys()]) if (!seen.has(shape)) this.counts.delete(shape);
    return least;
  }

  /**
   * @param {object} o
   * @param {number} o.now  milliseconds
   * @param {boolean} o.open  whether the broadcast is open
   * @param {Array<{ id: string, state: string, line?: string }>} [o.destinations]
   * @param {Array<{ shape: string, frames: number, every?: number }>} [o.encoders]  pictures made so far, by shape, and one in how many is asked for
   * @param {number} [o.fps]
   * @param {boolean} o.heard  whether any sound is on
   * @param {number} [o.level]  how loud what is sent is just now
   * @returns {{ line: { how: string, ids: string[] } | null, computer: boolean, sound: 'none' | 'quiet' | null }}
   */
  look({ now, open, destinations = [], encoders = [], fps = 0, heard, level = 1 }) {
    if (!open) { this.line.reset(); this.computer.reset(); this.counts.clear(); this.slow = false; }
    const share = open ? this.made(encoders, fps, now) : null;
    if (share != null) this.slow = this.slow ? share < ENOUGH : share < TOO_FEW;
    else if (!encoders.length) this.slow = false;
    if (this.heardAt == null || !heard || level > NOTHING) this.heardAt = now;
    const quiet = now - this.heardAt >= QUIET_MS;
    return {
      line: open ? this.line.look(lineTrouble(destinations), now) : null,
      computer: open ? Boolean(this.computer.look(this.slow, now)) : false,
      sound: this.sound.look(!heard ? 'none' : quiet ? 'quiet' : null, now),
    };
  }
}
