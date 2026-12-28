// How many pictures a second were made of those asked for (B273). A picture the
// computer never drew is dropped by nobody, so the count of dropped pictures
// says nothing of it: a broadcast can go out at half its pictures with none
// dropped. Counted beside each other, the two agree with the words that say the
// computer cannot keep up. No React and no window, so it is tested in Node.

/** Under this much counted, nothing is said: a start or an end is not a rate. */
export const ENOUGH_MS = 5000;

const tenth = (n) => Math.round(n * 10) / 10;

export class PictureCount {
  constructor() { this.shapes = new Map(); }

  /**
   * One look at a picture's encoder.
   * @param {string} shape
   * @param {{ frames: number, fps: number, every?: number, now: number }} o
   *   `frames` made so far; one in `every` is asked for from here on (S73); `now` in milliseconds
   */
  look(shape, { frames, fps, every = 1, now }) {
    const c = this.shapes.get(shape) || { made: 0, asked: 0, ms: 0, was: null };
    this.shapes.set(shape, c);
    const { was } = c;
    c.was = { frames, every, now };
    // The first look, and one after the encoder began again, only say where to count from.
    if (!was || frames < was.frames || now <= was.now || !(fps > 0)) return;
    c.made += frames - was.frames;
    c.asked += ((fps / was.every) * (now - was.now)) / 1000;
    c.ms += now - was.now;
  }

  /** No pictures are asked for just now: the time until the next look is not counted. */
  rest(shape) {
    const c = this.shapes.get(shape);
    if (c) c.was = null;
  }

  /** What was made of a picture, by the second: { made, asked, seconds }, or null with too little counted. */
  of(shape) {
    const c = this.shapes.get(shape);
    if (!c || c.ms < ENOUGH_MS) return null;
    const seconds = c.ms / 1000;
    return { made: tenth(Math.min(c.made, c.asked) / seconds), asked: tenth(c.asked / seconds), seconds: Math.round(seconds) };
  }

  /** The picture that did worst, as `of` says it, with its shape. */
  worst() {
    const all = [...this.shapes.keys()].map((shape) => ({ shape, ...this.of(shape) })).filter((x) => x.asked);
    return all.sort((a, b) => a.made / a.asked - b.made / b.asked)[0] || null;
  }

  /** Counted anew from the last look on. */
  again(shape) {
    const c = this.shapes.get(shape);
    if (c) Object.assign(c, { made: 0, asked: 0, ms: 0 });
  }
}
