// Several web addresses in one web page source, shown one at a time (S86), and
// a source that goes to the next by itself (S84). Nothing here draws or opens
// anything: WebSources (web-source.js) keeps the pages, and asks here.
//
// Next goes through a page that says it holds several items first, and to the
// next address after its last. The list goes round, so a shop can leave it to
// turn for hours. An address that does not answer is passed over.

import { MAX_ADDRESS, MAX_ADDRESSES } from '@rutba/studio/stack';

/** The addresses of a web page source, in their order: one, or its list. */
export const addressesOf = (item) => (item.refs?.length > 1 ? item.refs : item.ref ? [item.ref] : []);

/** Whether an address may be a source: https, or this computer's own in the checks. */
export const mayShow = (url, allowLoopback = false) => {
  let u;
  try { u = new URL(url); } catch { return false; }
  return url.length <= MAX_ADDRESS && ((u.protocol === 'https:' && url.startsWith('https://')) || (allowLoopback && url.startsWith('http://127.0.0.1')));
};

/** What was pasted, one address on a line, as addresses: { urls, refused }, none twice. */
export function readAddresses(text, { allowLoopback = false, have = [] } = {}) {
  const urls = [];
  const refused = [];
  for (const line of String(text || '').split(/\s+/)) {
    // The start of one still being typed is not one that is wrong.
    if ('https://'.startsWith(line)) continue;
    if (!mayShow(line, allowLoopback)) refused.push(line);
    else if (!urls.includes(line) && !have.includes(line)) urls.push(line);
  }
  return { urls: urls.slice(0, Math.max(0, MAX_ADDRESSES - have.length)), refused };
}

/** A web address by its site and page. What follows a ? is left out: it may hold a key. */
export function addressName(url) {
  try {
    const u = new URL(url);
    return `${u.hostname}${u.pathname === '/' ? '' : u.pathname}`.slice(0, 120);
  } catch {
    return '';
  }
}

/** The address after (or before) `from`, going round, passing over those `bad` says do not answer; null when there is no other. */
export function addressAfter(list, from, dir, bad = () => false) {
  const at = Math.max(0, list.indexOf(from));
  for (let n = 1; n < list.length; n++) {
    const url = list[(((at + dir * n) % list.length) + list.length) % list.length];
    if (!bad(url)) return url;
  }
  return null;
}

/** Whether a page that reports its items still has one that way before the next address. */
export function hasMoreInside(state, dir) {
  if (!state?.reported || !(state.count > 1)) return false;
  return dir > 0 ? state.index < state.count - 1 : state.index > 0;
}

/** The list with one address moved by a place, or taken out: the change to the source. */
export function movedAddress(item, url, by) {
  const refs = [...addressesOf(item)];
  const from = refs.indexOf(url);
  const to = from + by;
  if (from < 0 || to < 0 || to >= refs.length) return {};
  refs.splice(to, 0, refs.splice(from, 1)[0]);
  return { refs };
}

export function withoutAddress(item, url) {
  const refs = addressesOf(item).filter((u) => u !== url);
  // The last one is not taken out here: the source itself is deleted for that.
  return refs.length ? { refs, ref: refs[0] } : {};
}

/** After a scene leaves, how long its page is left as it is: the scene may still be fading out. */
export const LEFT_MS = 1000;

/**
 * The sources that turn by themselves. Told what is on air at each change:
 *
 * - "each time it comes on air" turns the page once it has gone off, so that the
 *   next one is loaded and drawn before the scene comes round again. The first
 *   time it is on air it shows where it stands.
 * - every so many seconds turns it while it is on air, counted from when it came
 *   on or from the last turn by hand.
 *
 * Back soon covers the frame without changing what is on it: nothing turns under it.
 */
export class WebTurns {
  /** @param {{ next: (item) => void, setTimer?, clearTimer? }} o */
  constructor({ next, setTimer = (fn, ms) => setTimeout(fn, ms), clearTimer = (id) => clearTimeout(id) }) {
    this.next = next;
    this.setTimer = setTimer;
    this.clearTimer = clearTimer;
    // item id -> { item, on, timer, left }
    this.seen = new Map();
  }

  /** What is on air now: the stack's items and whether its picture is on. */
  update(stack) {
    const covered = stack.video !== undefined && stack.video !== 'on';
    const here = new Set();
    for (const item of stack.items) {
      if (item.kind !== 'web' || !item.turn || !item.live) continue;
      here.add(item.id);
      const was = this.seen.get(item.id) || { on: false, timer: null, left: false };
      const seen = { ...was, item };
      this.seen.set(item.id, seen);
      if (was.item && was.item.turn !== item.turn) this.stop(seen);
      if (item.turn === 'scene') {
        if (covered) continue;
        if (seen.on && !item.on) {
          seen.left = true;
          seen.timer = this.setTimer(() => this.leave(item.id), LEFT_MS);
        } else if (!seen.on && item.on && seen.left) this.leave(item.id);
        seen.on = item.on;
        continue;
      }
      seen.on = item.on && !covered;
      if (!seen.on) this.stop(seen);
      else if (seen.timer === null) this.count(seen);
    }
    for (const [id, seen] of this.seen) if (!here.has(id)) { this.stop(seen); this.seen.delete(id); }
  }

  leave(id) {
    const seen = this.seen.get(id);
    if (!seen?.left) return;
    this.stop(seen);
    this.next(seen.item);
  }

  count(seen) {
    const { id } = seen.item;
    seen.timer = this.setTimer(() => {
      const now = this.seen.get(id);
      if (!now?.on || !(now.item.turn > 0)) return;
      this.count(now);
      this.next(now.item);
    }, seen.item.turn * 1000);
  }

  /** Turned by hand: the seconds are counted from here. */
  touched(id) {
    const seen = this.seen.get(id);
    if (!seen || !(seen.item.turn > 0) || !seen.on) return;
    this.stop(seen);
    this.count(seen);
  }

  stop(seen) {
    if (seen.timer !== null) this.clearTimer(seen.timer);
    seen.timer = null;
    seen.left = false;
  }

  dispose() {
    for (const seen of this.seen.values()) this.stop(seen);
    this.seen.clear();
  }
}
