// When each piece of the live sound was heard, on the picture's clock (B195).
//
// The sound encoder stamps what it makes by counting samples, whatever stamps
// it is given. Samples are lost when the window is held up, and a sound device
// runs a little faster or slower than the computer's clock, so a count started
// once and never looked at again leaves the sound seconds from the picture. The
// track's own stamps say when each piece was really heard. So the count is held
// to them: a small difference is taken up a little at a time, which nobody
// hears, and lost samples are a step forward. The time never goes back.
// Milliseconds throughout. Pure, no DOM; under test.

const LOST_MS = 40; // a step this large is samples lost, not the unevenness of the stamps
const EASE = 0.02; // the part of a small difference taken up with each piece
const BACK_MS = 2; // and the most of it backwards

export class SoundClock {
  constructor() {
    this.first = null; // the first piece's own stamp: the encoder counts from it
    this.base = Infinity; // from the track's clock to the picture's: the piece that came soonest says it best
    this.heard = 0; // milliseconds of samples taken in
    this.shift = 0; // what to add to the count now
    this.marks = []; // { at, shift }: from this place in the count
    this.last = -1;
    this.lost = 0;
  }

  /** A piece read from the track: its own stamp, its length, and the picture's clock now. */
  piece({ stamp, length, now }) {
    this.first ??= stamp;
    this.base = Math.min(this.base, now - stamp);
    const off = stamp + this.base - (this.heard + this.shift);
    if (!this.marks.length) this.shift += off;
    else if (off > LOST_MS) { this.shift += off; this.lost += off; } else this.shift += Math.max(-BACK_MS, off * EASE);
    this.marks.push({ at: this.heard, shift: this.shift });
    this.heard += length;
  }

  /** The picture's clock for what the encoder made, from the stamp it counted. */
  time(counted) {
    const at = counted - (this.first ?? 0);
    while (this.marks.length > 1 && this.marks[1].at <= at + 0.5) this.marks.shift();
    this.last = Math.max(this.last + 1, Math.round(at + (this.marks[0]?.shift ?? 0)), 0);
    return this.last;
  }
}
