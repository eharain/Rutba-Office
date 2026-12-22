// The order a window's calls are done in.
//
// On the desktop a window's calls arrive as they were made. Over a network two
// requests can overtake each other, and an answer can be lost after the work
// was done; letters typed fast would land out of order, or twice. So a page
// numbers its calls: each starts after the one before it has started, and one
// asked again gets the answer it had. A call without a number is done as it
// comes.
//
// Answers can overtake each other too, and an older picture of a document put
// up after a newer one hides the letters typed last. So each answer says which
// calls were finished before it, and the page hands them on in that order.

import { refuse } from './errors.js';

// Long enough for an overtaken request, and short, for each that waits holds one of the browser's few connections.
const WAIT_MS = 2000;
const KEPT_MOST = 128;

/** The number a request carries, and the last one whose answer the page has: `X-Office-Turn: 12 heard 9`. */
export function turnOf(req) {
  const said = req.headers['x-office-turn'];
  if (said === undefined) return { turn: null, heard: 0 };
  const m = /^(\d{1,12}) heard (\d{1,12})$/.exec(String(said));
  if (!m || Number(m[1]) < 1) refuse('bad-request', 'The request could not be read.');
  return { turn: Number(m[1]), heard: Number(m[2]) };
}

export class Turns {
  constructor({ waitMs = WAIT_MS } = {}) {
    this.waitMs = waitMs;
    this.next = 1;
    this.done = new Map(); // turn -> the promise of its answer
    this.before = new Map(); // turn -> the turns finished before it whose answers the page had not said it has
    this.early = new Map(); // turn -> what to run when it comes up
  }

  /** The page has every answer up to this one: they need not be kept. */
  heard(turn) {
    for (const n of this.done.keys()) if (n <= turn) this.#forget(n);
  }

  #forget(turn) {
    this.done.delete(turn);
    this.before.delete(turn);
  }

  /** What a finished call's answer has to wait for in the page. */
  after(turn) {
    return this.before.get(turn) || [];
  }

  answerTo(turn) {
    if (turn === null || turn >= this.next) return null;
    return this.done.get(turn) || refuse('conflict', 'That was done, and its answer is no longer kept. Open the file again.');
  }

  /** `run` in its turn, and its answer. */
  async take(turn, run) {
    if (turn === null) return run();
    if (turn > this.next) {
      if (this.early.size >= KEPT_MOST) refuse('early', 'Something asked before this has not arrived.');
      await new Promise((resolve, reject) => {
        const late = setTimeout(() => {
          this.early.delete(turn);
          try { refuse('early', 'Something asked before this has not arrived.'); } catch (err) { reject(err); }
        }, this.waitMs);
        this.early.get(turn)?.();
        this.early.set(turn, () => {
          clearTimeout(late);
          resolve();
        });
      });
    }
    // Asked twice at once: the first to get here did it.
    const already = this.answerTo(turn);
    if (already) return already;
    // The run begins before the next in line is let go, so the order holds.
    const answer = Promise.resolve().then(run).finally(() => { if (this.done.has(turn)) this.before.set(turn, [...this.before.keys()]); });
    answer.catch(() => {});
    this.done.set(turn, answer);
    if (this.done.size > KEPT_MOST) this.#forget(this.done.keys().next().value);
    this.next = turn + 1;
    const after = this.early.get(this.next);
    this.early.delete(this.next);
    after?.();
    return answer;
  }
}
