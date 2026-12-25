// The rate a broadcast starts at, from the upload as it was last seen (S74).
//
// A test before Go live would have to send somewhere. A platform takes nothing
// but the stream itself, with the key, and that may put it on show; any other
// server is one the person never set up. So nothing is sent: the lines of the
// last broadcast are the test. When one had more given to it than it took, what
// all of them carried together is what the upload could do.
//
// The next broadcast starts at 70% of that, shared among its streams, and goes
// up from there by itself (adapt.js) when the line has room. What was seen is
// good for half a day: a line is not the same tomorrow, nor in another place.
// It is kept on this computer and sent nowhere.
//
// Rules only: no timer, no network. Time is handed in.

export const START_SHARE = 0.7;
export const SEEN_FOR_MS = 12 * 60 * 60 * 1000;
/** Every line keeping up this long at the full rate: the upload has room, and what was seen before is forgotten. */
const WELL_MS = 60000;

export class UploadSeen {
  constructor() {
    this.kbps = null; // what the upload could carry, when it was too little
    this.wellFrom = null;
    this.well = false;
  }

  /**
   * One look at every live line, each as LineQueue.look() says it; `lowered`,
   * whether any picture is below the rate asked for.
   */
  look(lines, { lowered = false, now = Date.now() } = {}) {
    if (!lines.length) { this.wellFrom = null; return; }
    const total = lines.reduce((n, l) => n + (l.carriedKbps || 0), 0);
    // A stall says that the line stopped, not how much it takes.
    const full = lines.some((l) => !l.stalled && l.held >= 0.5 && (l.dropped > 0 || l.queued > 0.25));
    if (full) { if (total > 0) { this.kbps = total; this.well = false; } } else if (this.kbps != null && total > this.kbps) this.kbps = total;
    if (full || lowered || lines.some((l) => l.stalls || l.stalled || l.dropped)) { this.wellFrom = null; return; }
    this.wellFrom ??= now;
    if (now - this.wellFrom >= WELL_MS) { this.well = true; this.kbps = null; }
  }

  /** What to keep at the end: { kbps, at }, null to forget what was kept, or undefined to leave it as it is. */
  keep(now = Date.now()) {
    if (this.kbps != null) return { kbps: Math.round(this.kbps), at: now };
    return this.well ? null : undefined;
  }
}

/**
 * The part of the rate asked for that a broadcast starts at, 0 to 1.
 * @param {{ kbps: number, at: number }|null} seen  what was kept
 * @param {number[]} streams  the picture's rate asked for, one for each stream about to start
 * @param {{ audioKbps?: number, now?: number }} [o]
 */
export function startShare(seen, streams, { audioKbps = 128, now = Date.now() } = {}) {
  const kbps = Number(seen?.kbps);
  const age = now - Number(seen?.at);
  if (!(kbps > 0) || !(age >= 0 && age <= SEEN_FOR_MS) || !streams.length) return 1;
  const pictures = streams.reduce((n, k) => n + k, 0);
  if (!(pictures > 0) || !Number.isFinite(pictures)) return 1;
  // The sound starts at its usual rate (adapt.js lowers it last), so the pictures get what it leaves.
  return Math.max(0, Math.min(1, (kbps * START_SHARE - audioKbps * streams.length) / pictures));
}
