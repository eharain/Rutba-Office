// Lines read aloud, kept once they are made (S94). A line's voice took this
// computer's time to make, on a slow one longer than the line itself, and it
// was made again at every reading: with Read again while live, that load came
// back on the air every few minutes. Now a line is made once and kept until
// its words, its voice or its speed change, and Read the lines, hearing one
// line, Read again and the words typed to say all take it from here.
//
// A line whose words, voice or speed changed is a different line, so nothing
// has to be thrown away when they do: the old one is simply not asked for any
// more, and goes when there is no more room. What is held has a limit, ten
// minutes of speech (about 58 MB at the voices' 24,000 samples a second); the
// lines not used for longest go first.

/** The most that is held, in samples: ten minutes at 24,000 a second. */
export const MOST_HELD = 10 * 60 * 24000;

export const lineKey = ({ text, voice, speed = 1 }) => `${voice}|${speed}|${text}`;

export class MadeLines {
  /**
   * @param {object} o
   * @param {(line: { text: string, voice: string, speed: number, language?: string }) => Promise<{ samples: Float32Array, rate: number, seconds: number }>} o.make
   * @param {number} [o.most]  the most samples held
   */
  constructor({ make, most = MOST_HELD }) {
    this.make = make;
    this.most = most;
    // In the order they were last used, the longest ago first.
    this.kept = new Map();
    this.making = new Map();
    this.held = 0;
  }

  /** Whether the line is made and kept. Looking does not count as using it. */
  has(line) { return this.kept.has(lineKey(line)); }

  /** The line's sound: the one kept, the one being made now, or made. One that fails is not kept. */
  get(line) {
    const key = lineKey(line);
    const had = this.kept.get(key);
    if (had) {
      this.kept.delete(key);
      this.kept.set(key, had);
      return Promise.resolve(had);
    }
    const going = this.making.get(key);
    if (going) return going;
    const made = Promise.resolve(this.make(line)).then((sound) => { this.keep(key, sound); return sound; }).finally(() => this.making.delete(key));
    this.making.set(key, made);
    return made;
  }

  keep(key, sound) {
    const size = sound?.samples?.length || 0;
    // A line with no sound in it is asked for again, and one longer than all the room is not held.
    if (!size || size > this.most) return;
    this.kept.set(key, sound);
    this.held += size;
    for (const [old, s] of this.kept) {
      if (this.held <= this.most) break;
      this.kept.delete(old);
      this.held -= s.samples.length;
    }
  }

  /**
   * Makes the lines not yet made, one at a time, before they are needed.
   * Stops when `alive` says so, or when the lines asked for fill all the room:
   * going on would throw away the first of them.
   * @param {object[]} lines
   * @param {{ alive?: () => boolean, onLine?: (i: number) => void }} [o]
   * @returns {Promise<number>} how many of the lines are made now
   */
  async ahead(lines, { alive = () => true, onLine } = {}) {
    const seen = new Set();
    let room = this.most;
    for (let i = 0; i < lines.length && alive(); i++) {
      const key = lineKey(lines[i]);
      if (seen.has(key)) continue;
      seen.add(key);
      if (!this.kept.has(key)) onLine?.(i);
      room -= (await this.get(lines[i])).samples.length;
      if (room <= 0) break;
    }
    return this.ready(lines);
  }

  /** How many of these lines are made and kept. */
  ready(lines) { return lines.filter((l) => this.has(l)).length; }
}
