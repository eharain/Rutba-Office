// Whether this window's tab is in front, for an export made online.
//
// A browser gives a tab that is not in front next to no time: ten seconds of
// film were not made in a minute with the tab hidden, and thirty seconds with
// it in front made a minute of film. So an export waits while its tab is
// hidden and goes on when it is back, and the time it waited is not counted
// against an encoder as time it sent nothing. On the computer a window is
// never held back like this, and there is no such clock (`frontOf` is null).

import { online } from '../../place.js';

export const cancelled = () => new DOMException('Export cancelled', 'AbortError');

/** A clock that stands still while the page is hidden, and a wait until it is not. */
export class FrontClock {
  constructor({ page = globalThis.document, now = () => performance.now(), onHidden = null, onFront = null } = {}) {
    this.page = page;
    this.clock = now;
    this.away = 0;
    this.since = null;
    /** How many times the page has been hidden. */
    this.times = 0;
    this.waiting = new Set();
    this.now = this.now.bind(this);
    this.change = () => {
      if (this.hidden === (this.since !== null)) return;
      if (this.hidden) {
        this.since = this.clock();
        this.times += 1;
        onHidden?.();
        return;
      }
      this.away += this.clock() - this.since;
      this.since = null;
      for (const go of [...this.waiting]) go();
      onFront?.();
    };
    page.addEventListener('visibilitychange', this.change);
    this.change();
  }

  get hidden() { return this.page.visibilityState === 'hidden'; }

  /** The time the page has been in front, in milliseconds. */
  now() { return (this.since ?? this.clock()) - this.away; }

  /** Answers at once in front, and when the page is back in front otherwise; a cancel ends the wait. */
  async hold(signal = null) {
    while (this.hidden) {
      if (signal?.aborted) throw cancelled();
      await new Promise((resolve) => {
        const go = () => {
          this.waiting.delete(go);
          signal?.removeEventListener('abort', go);
          resolve();
        };
        this.waiting.add(go);
        signal?.addEventListener('abort', go);
      });
    }
    if (signal?.aborted) throw cancelled();
  }

  close() { this.page.removeEventListener('visibilitychange', this.change); }
}

export const frontOf = (options) => (online ? new FrontClock(options) : null);

/**
 * `work`, made again when it failed and the page was hidden while it ran: a
 * browser takes the encoder and the decoder away from a page that stays
 * hidden, and that is no fault of either. Each further go needs the page to
 * have been hidden again, so a real fault is still said the first time.
 */
export async function whileInFront(front, signal, work, { onBack = null } = {}) {
  for (let go = 0; ; go += 1) {
    const seen = front?.hidden ? front.times - 1 : front?.times;
    try {
      return await work(go);
    } catch (err) {
      if (!front || front.times === seen || err?.name === 'AbortError' || signal?.aborted || err?.code === 'no-space') throw err;
      await front.hold(signal);
      onBack?.(err);
    }
  }
}

/**
 * `work(signal)` for a recording, which runs in real time and cannot wait:
 * stopped with `reason()` as soon as the page is hidden, nothing written.
 */
export async function onlyInFront(front, signal, work, reason) {
  if (!front) return work(signal);
  const stop = new AbortController();
  const end = () => stop.abort();
  const look = () => { if (front.hidden) end(); };
  signal?.addEventListener('abort', end);
  front.page.addEventListener('visibilitychange', look);
  const seen = front.times;
  const left = () => front.times !== seen || front.hidden;
  try {
    if (signal?.aborted) end();
    look();
    const made = await work(stop.signal);
    if (!left()) return made;
  } catch (err) {
    if (signal?.aborted || !left()) throw err;
  } finally {
    signal?.removeEventListener('abort', end);
    front.page.removeEventListener('visibilitychange', look);
  }
  if (signal?.aborted) throw cancelled();
  throw Object.assign(new Error(reason()), { code: 'HIDDEN' });
}
