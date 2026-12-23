// The order a window's calls are done in.
//
// On the desktop a window's calls arrive as they were made. Over a network two
// requests can overtake each other, and an answer can be lost after the work
// was done; letters typed fast would land out of order, or twice. So a page
// numbers its calls: each starts after the one before it has started, and one
// asked again gets the answer it had. A call without a number is done as it
// comes.
//
// A call can also be refused on its way, by a proxy that finds it too large. The
// page gives it up and names it in the calls after it, and nothing waits for it
// any more. Should it arrive after all it is not done: the person was told so.
//
// Answers can overtake each other too, and an older picture of a document put
// up after a newer one hides the letters typed last. So each answer says which
// calls were finished before it, and the page hands them on in that order.

import { refuse } from './errors.js';

// Long enough for an overtaken request, and short, for each that waits holds one of the browser's few connections.
const WAIT_MS = 2000;
const KEPT_MOST = 128;

/**
 * The number a request carries, the last one up to which the page has every answer, and those before it
 * that the page has given up: `X-Office-Turn: 12 heard 9 without 11`.
 */
export function turnOf(req) {
  const said = req.headers['x-office-turn'];
  if (said === undefined) return { turn: null, heard: 0, without: [] };
  const m = /^(\d{1,12}) heard (\d{1,12})(?: without (\d{1,12}(?: \d{1,12})*))?$/.exec(String(said));
  if (!m || Number(m[1]) < 1) refuse('bad-request', 'The request could not be read.');
  return { turn: Number(m[1]), heard: Number(m[2]), without: m[3] ? m[3].split(' ').map(Number) : [] };
}

export class Turns {
  constructor({ waitMs = WAIT_MS } = {}) {
    this.waitMs = waitMs;
    this.next = 1;
    this.done = new Map(); // turn -> the promise of its answer
    this.before = new Map(); // turn -> the turns finished before it whose answers the page had not said it has
    this.early = new Map(); // turn -> what to run when it comes up
    this.missing = new Set(); // turns the page has given up, still to come up
  }

  /** The page has every answer up to `turn`: they need not be kept. Those in `without` it has given up: they are not waited for. */
  heard(turn, without = []) {
    for (const n of this.done.keys()) if (n <= turn) this.#forget(n);
    // One too far ahead to be kept is named again: no call after it is answered before it is passed over.
    for (const n of without) if (n >= this.next && n < this.next + KEPT_MOST) this.missing.add(n);
    this.#onward();
  }

  /** Passes over what was given up, and lets the next go when it is here already. One given up that waits here finds its turn gone. */
  #onward() {
    this.#letGo(this.next);
    while (this.missing.delete(this.next)) {
      this.next += 1;
      this.#letGo(this.next);
    }
  }

  #letGo(turn) {
    const go = this.early.get(turn);
    this.early.delete(turn);
    go?.();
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
    this.#onward();
    return answer;
  }
}
