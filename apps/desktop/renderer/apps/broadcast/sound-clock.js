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
const WAITED_MS = 4; // a piece that took this long to come was not already waiting
const HELD_LEAST = 50; // half a second of pieces, for one of them to have come through promptly
const HELD_MOST = 100; // the pieces the reader keeps (a second)

export class SoundClock {
  constructor() {
    this.first = null; // the first piece's own stamp: the encoder counts from it
    this.base = Infinity; // from the track's clock to the picture's: the piece that came soonest says it best
    this.heard = 0; // milliseconds of samples taken in
    this.shift = 0; // what to add to the count now
    this.marks = []; // { at, shift }: from this place in the count
    this.last = -1;
    this.lost = 0;
    this.held = []; // the first pieces, until the clocks are known
    this.waited = false; // whether one of them had to be waited for
    this.known = false;
  }

  /**
   * The first pieces, held for half a second and until one had to be waited
   * for. Going live is when the window is busiest: pieces wait to be read, or
   * come late themselves, and seem to have been heard as late as they were
   * read. The one that came soonest says it truly, so the more there are the
   * better. Answers the pieces that can be taken in now, in order.
   */
  begin(piece, waited) {
    if (this.known) return [piece];
    this.base = Math.min(this.base, piece.now - piece.stamp);
    this.held.push(piece);
    this.waited ||= this.held.length > 1 && waited >= WAITED_MS;
    if (this.held.length < (this.waited ? HELD_LEAST : HELD_MOST)) return [];
    this.known = true;
    return this.held.splice(0);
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

  /** Where the encoder's count has come to: an encoder that was emptied counts on from here, not from the track's stamp. */
  get counted() {
    return (this.first ?? 0) + this.heard;
  }

  /** The picture's clock for what the encoder made, from the stamp it counted. */
  time(counted) {
    const at = counted - (this.first ?? 0);
    while (this.marks.length > 1 && this.marks[1].at <= at + 0.5) this.marks.shift();
    this.last = Math.max(this.last + 1, Math.round(at + (this.marks[0]?.shift ?? 0)), 0);
    return this.last;
  }
}
