// The window's half of a web page source (main/web-source.js renders the page
// out of sight): a canvas per page, painted from the pictures the main process
// sends, which the program draws from as it draws a camera.
//
// A picture comes shared from the graphics card, whole, and is drawn there. On a
// computer that cannot share it, only the part of a page that changed comes
// across as pixels, so the canvas is kept and painted over. Those pixels arrive
// BGRA and premultiplied, as Chromium keeps them, and a canvas wants RGBA and
// straight: a page with a transparent background (?bg=none) keys over the camera
// properly because of that.
//
// A page is laid out at 1920 × 1080, or 1080 × 1920 for the tall picture, as the
// store's show pages expect.
//
// A source may hold several addresses, shown one at a time (S86). Which one it
// shows is kept here and not in the setup, as a page's own place is. The one
// shown and the one after it are open; the rest are opened one at a time, once,
// to know which of them answer. A change is made when the page to come has been
// drawn, so the one before it stays until then.

import { WebTurns, addressAfter, addressName, addressesOf, hasMoreInside } from './web-list.js';

/** A page still loading after this long is taken as one that does not answer, while there is another to show. */
const SLOW_MS = 20000;
/** An address of a list that did not answer is tried again after this long. */
const AGAIN_MS = 60000;
/** How long a page may take to turn to its first or last item before it is shown as it is. */
const TURN_MS = 1000;

const WIDE = { width: 1920, height: 1080 };
const TALL = { width: 1080, height: 1920 };

/** The page's own loop option, so the strip knows whether it greys at the ends. */
export function pageLoops(url) {
  try {
    return /^(1|true|yes|on)$/i.test(new URL(url).searchParams.get('loop') || '');
  } catch {
    return false;
  }
}

/** BGRA premultiplied, in place, to RGBA straight. */
export function toStraightRgba(px) {
  // A pixel at a time where it can be: most of a page has no see-through part.
  const whole = px.byteOffset % 4 === 0 ? new Uint32Array(px.buffer, px.byteOffset, px.length >> 2) : null;
  for (let i = 0; i < px.length; i += 4) {
    const a = px[i + 3];
    if (whole && (a === 255 || a === 0)) {
      const v = whole[i >> 2];
      whole[i >> 2] = (v & 0xff00ff00) | ((v & 0xff) << 16) | ((v >>> 16) & 0xff);
      continue;
    }
    const b = px[i];
    if (a === 255 || a === 0) {
      px[i] = px[i + 2];
      px[i + 2] = b;
      continue;
    }
    px[i] = Math.min(255, Math.round((px[i + 2] * 255) / a));
    px[i + 1] = Math.min(255, Math.round((px[i + 1] * 255) / a));
    px[i + 2] = Math.min(255, Math.round((b * 255) / a));
  }
  return px;
}

const idFor = (url, tall) => `${url}${tall ? '#tall' : ''}`;

export class WebSources {
  /** @param {{ shell, onChange?: () => void }} o */
  constructor({ shell, onChange = null }) {
    this.shell = shell;
    this.onChange = onChange;
    this.tall = false;
    this.tallUsers = 0;
    this.items = [];
    // address#shape -> { canvas, ctx, state }
    this.pages = new Map();
    // item id -> the address it shows, and the one it is going to: { to, dir }
    this.at = new Map();
    this.lists = new Map();
    this.going = new Map();
    // item id -> its sound as turned on or off in the strip; item id -> which way it went last
    this.sounds = new Map();
    this.ways = new Map();
    // address of a list -> { ok, when, name }: whether it answered
    this.answers = new Map();
    this.watch = null;
    this.turns = new WebTurns({ next: (item) => this.next(item, 'next', { round: true }) });
    this.offFrame = shell.on('web:frame', (f) => this.frame(f));
    this.offTexture = shell.onTexture?.((picture, f) => this.texture(picture, f));
    this.offState = shell.on('web:state', (s) => this.state(s));
  }

  changed() { this.onChange?.(); }

  /** Whether the tall picture is being made: a page is then laid out tall as well. */
  setTall(on) {
    this.tallUsers = Math.max(0, this.tallUsers + (on ? 1 : -1));
    const want = this.tallUsers > 0;
    if (this.tall === want) return;
    this.tall = want;
    this.sync(this.items);
  }

  /** What is on air, told at each change: a source set to turn by itself goes on from it. */
  onAir(stack) { this.turns.update(stack); }

  /** The address a source shows now: its only one, or the one its list stands at. */
  refOf(item) {
    const list = addressesOf(item);
    return list.length > 1 ? this.at.get(item.id) || list[0] : list[0];
  }

  /**
   * Where a source stands, brought up to date with its addresses: at the first of a new one. When the address shown
   * is taken out of a list, it stays until another of them is drawn.
   */
  stand(item) {
    const list = addressesOf(item);
    const at = this.at.get(item.id);
    const before = this.lists.get(item.id);
    this.lists.set(item.id, list);
    if (at && list.includes(at)) return;
    if (at && list.length > 1 && before?.some((u) => list.includes(u))) {
      if (!list.includes(this.going.get(item.id)?.to)) this.going.set(item.id, { to: list.find((u) => !this.silent(u)) || list[0], dir: 1 });
      return;
    }
    this.at.set(item.id, list[0]);
    this.going.delete(item.id);
  }

  /** Whether an address is one of a list. A source with one address is never judged here: its page stays as it says it is. */
  inList(url) { return this.items.some((it) => it.kind === 'web' && it.refs?.includes(url)); }

  /** Whether an address of a list is known not to answer. */
  silent(url) { return this.answers.get(url)?.ok === false; }

  /** The address loaded ahead for a source: the one it is going to, else the one after the way it last went. */
  aheadOf(item) {
    const list = addressesOf(item);
    const going = this.going.get(item.id);
    if (going && list.includes(going.to)) return going.to;
    return addressAfter(list, this.refOf(item), this.ways.get(item.id) || 1, (u) => this.silent(u));
  }

  /** The next address nobody has tried, or that is due another try: one at a time, so a long list asks little of the computer. */
  toTry(items) {
    const now = Date.now();
    for (const it of items) {
      const list = addressesOf(it);
      if (list.length < 2) continue;
      const url = list.find((u) => { const a = this.answers.get(u); return !a || (!a.ok && now - a.when > AGAIN_MS); });
      if (url) return url;
    }
    return null;
  }

  /** Opens the pages the started items need and lets go of the rest. */
  sync(items) {
    this.items = items;
    const want = new Map();
    const add = (url, tall, sound) => {
      const id = idFor(url, tall);
      want.set(id, { url, sound: Boolean(sound || want.get(id)?.sound), ...(tall ? TALL : WIDE) });
    };
    const started = items.filter((it) => it.kind === 'web' && it.live && it.ref);
    for (const it of started) {
      this.stand(it);
      const url = this.refOf(it);
      add(url, false, this.sounds.get(it.id) ?? it.sound);
      if (this.tall) add(url, true, false);
    }
    for (const it of started) {
      const url = this.aheadOf(it);
      if (!url) continue;
      add(url, false, false);
      if (this.tall) add(url, true, false);
    }
    const trying = this.toTry(started);
    if (trying) add(trying, false, false);
    for (const map of [this.at, this.lists, this.going, this.sounds, this.ways]) for (const id of [...map.keys()]) if (!started.some((it) => it.id === id)) map.delete(id);
    const lists = started.some((it) => addressesOf(it).length > 1);
    if (lists && !this.watch) this.watch = setInterval(() => this.look(), 5000);
    else if (!lists && this.watch) { clearInterval(this.watch); this.watch = null; }
    for (const [id] of this.pages) {
      if (want.has(id)) continue;
      this.pages.delete(id);
      this.shell.capture.webClose({ id }).catch(() => {});
    }
    for (const [id, p] of want) {
      const open = this.pages.get(id);
      if (open) {
        // A page that comes on, or goes off, takes its source's sound with it.
        if (open.state.sound !== p.sound) { open.state = { ...open.state, sound: p.sound }; this.shell.capture.webSound({ id, on: p.sound }).catch(() => {}); }
        continue;
      }
      const canvas = document.createElement('canvas');
      canvas.width = p.width;
      canvas.height = p.height;
      const page = { canvas, ctx: canvas.getContext('2d'), url: p.url, painted: false, since: Date.now(), state: { status: 'loading', reported: false, index: 0, count: 0, title: '', loop: pageLoops(p.url), sound: p.sound } };
      this.pages.set(id, page);
      this.shell.capture.webOpen({ id, url: p.url, width: p.width, height: p.height, sound: p.sound, loop: page.state.loop }).catch((err) => {
        page.state = { ...page.state, status: 'unavailable', error: err?.message || String(err) };
        this.answered(page);
        this.changed();
      });
    }
    this.changed();
  }

  /** The page's picture shared from the graphics card: the whole of it, with what it lets show through. */
  texture(picture, { id }) {
    const page = this.pages.get(id);
    if (!page) return;
    page.ctx.globalCompositeOperation = 'copy';
    page.ctx.drawImage(picture, 0, 0);
    page.ctx.globalCompositeOperation = 'source-over';
    this.drawn(page);
  }

  /** The part of the page that changed, as pixels; the next comes once this one is drawn. */
  frame({ id, x, y, w, h, bytes }) {
    const page = this.pages.get(id);
    if (!page) return;
    const px = new Uint8ClampedArray(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    toStraightRgba(px);
    page.ctx.putImageData(new ImageData(px, w, h), x, y);
    this.drawn(page);
    this.shell.capture.webDrawn({ id }).catch(() => {});
  }

  /** A page of a list has loaded, or has not: known from here on, and the sources go on from it. */
  answered(page) {
    const { status, name } = page.state;
    if (status === 'loading' || !this.inList(page.url)) return;
    const was = this.answers.get(page.url);
    const ok = status === 'ready';
    this.answers.set(page.url, { ok, when: Date.now(), name: name || was?.name || '' });
    if (was?.ok === ok && ok) return;
    if (was?.ok !== ok) this.settle();
    this.sync(this.items);
  }

  /** Every few seconds while there is a list: a page that never loads is passed over, and a silent one is tried again. */
  look() {
    for (const page of [...this.pages.values()]) {
      if (page.state.status !== 'loading' || Date.now() - page.since < SLOW_MS || !this.inList(page.url)) continue;
      page.state = { ...page.state, status: 'unavailable' };
      this.answered(page);
    }
    if (this.toTry(this.items.filter((it) => it.kind === 'web' && it.live))) this.sync(this.items);
  }

  /** Whether an address is loaded and drawn, in every shape it is needed in. */
  isDrawn(url) {
    return [idFor(url, false), ...(this.tall ? [idFor(url, true)] : [])].every((id) => { const p = this.pages.get(id); return p?.painted && p.state.status === 'ready'; });
  }

  /**
   * Whether a page that holds several items stands at the end it is come to from: its first, or its last on the way back.
   * It is asked for that before it is shown, and shown as it is should it not do so in a moment.
   */
  isTurnedTo(going) {
    const page = this.pages.get(idFor(going.to, false));
    const { reported, count, index } = page.state;
    if (going.asked) return Date.now() - going.asked >= TURN_MS || (index === going.end && !page.stale);
    going.end = going.dir > 0 ? 0 : count - 1;
    if (!reported || !(count > 1) || index === going.end) return true;
    going.asked = Date.now();
    for (const id of [idFor(going.to, false), idFor(going.to, true)]) if (this.pages.has(id)) this.shell.capture.webFlip({ id, verb: going.dir > 0 ? 'first' : 'last' }).catch(() => {});
    setTimeout(() => { if (this.settle()) this.sync(this.items); }, TURN_MS);
    return false;
  }

  /** The changes that can be made now are made: to a page that is drawn, past one that does not answer. */
  settle() {
    let moved = false;
    for (const it of this.items) {
      const list = addressesOf(it);
      if (it.kind !== 'web' || !it.live || list.length < 2) continue;
      const now = this.refOf(it);
      // The one shown has stopped answering: on to the next, as if Next was pressed.
      if (this.silent(now) && !this.going.has(it.id)) {
        const to = addressAfter(list, now, 1, (u) => this.silent(u));
        if (to) this.going.set(it.id, { to, dir: 1 });
      }
      let going = this.going.get(it.id);
      if (!going) continue;
      if (!list.includes(going.to) || this.silent(going.to)) {
        const to = addressAfter(list, going.to, going.dir, (u) => this.silent(u));
        if (!to || to === now) { this.going.delete(it.id); continue; }
        going = { to, dir: going.dir };
        this.going.set(it.id, going);
      }
      if (!this.isDrawn(going.to) || !this.isTurnedTo(going)) continue;
      this.at.set(it.id, going.to);
      this.going.delete(it.id);
      moved = true;
    }
    return moved;
  }

  /**
   * Next or Previous, as the strip, a clicker or the source's own turning press it: through the items of a page that
   * holds several, then to the next address. `round` takes a page with one address back to its first item after its last.
   */
  next(item, verb = 'next', { round = false } = {}) {
    const dir = verb === 'previous' ? -1 : 1;
    if (!round) this.turns.touched(item.id);
    const list = addressesOf(item);
    const state = this.stateOf(item);
    if (list.length < 2) {
      const last = round && state?.reported && !state.loop && state.count > 0 && state.index >= state.count - 1;
      return this.flip(item, last ? 'first' : verb);
    }
    const going = this.going.get(item.id);
    if (!going && !this.silent(this.refOf(item)) && hasMoreInside(state, dir)) return this.flip(item, verb);
    const to = addressAfter(list, going?.to || this.refOf(item), dir, (u) => this.silent(u));
    if (!to) return Promise.resolve();
    this.ways.set(item.id, dir);
    if (to === this.refOf(item)) this.going.delete(item.id); else this.going.set(item.id, { to, dir });
    this.settle();
    this.sync(this.items);
    return Promise.resolve();
  }

  /**
   * Where a source's addresses stand: { at, count, name, others, addresses: [{ url, name, silent, now }] }.
   * `others` is whether there is another address to go to.
   */
  listOf(item) {
    const list = addressesOf(item);
    const now = this.refOf(item);
    const name = (url) => this.answers.get(url)?.name || addressName(url);
    return {
      at: list.indexOf(now),
      count: list.length,
      name: name(now),
      others: addressAfter(list, now, 1, (u) => this.silent(u)) !== null,
      addresses: list.map((url) => ({ url, name: name(url), silent: this.silent(url), now: url === now })),
    };
  }

  drawn(page) {
    page.canvas.dataUrl = null;
    const first = !page.painted;
    const turned = page.stale;
    // The list's small picture is made when the window draws: once more after a flip's frame has come.
    if (!page.painted || page.stale) { page.painted = true; page.stale = false; this.changed(); }
    if ((first || turned) && this.going.size && this.settle()) this.sync(this.items);
  }

  state({ id, ...s }) {
    const page = this.pages.get(id);
    if (!page) return;
    const { sound } = page.state;
    // The sound is this side's to say: one told from before a change is not taken back.
    page.state = { ...page.state, ...s, sound };
    page.stale = true;
    this.answered(page);
    if (this.going.size && this.settle()) this.sync(this.items);
    this.changed();
  }

  page(item) {
    const ref = this.refOf(item);
    return this.pages.get(idFor(ref, Boolean(item.tall))) || this.pages.get(idFor(ref, false)) || null;
  }

  /** The canvas an item is drawn from, or null before its first frame or while the page does not answer. */
  drawable(item) {
    const page = this.page(item);
    return page?.painted ? page.canvas : null;
  }

  /** ready, loading, unavailable, or off for an item stopped. */
  statusOf(item) {
    const page = this.page(item);
    return page ? page.state.status : 'off';
  }

  /** What the page last reported: { reported, index, count, title, picture, pictures, loop, status }, or null. */
  stateOf(item) {
    return this.page(item)?.state || null;
  }

  /** A flip: the page and its tall layout together, since one page is on air in both. */
  async flip(item, verb, index) {
    const ref = this.refOf(item);
    const ids = [idFor(ref, false), ...(this.tall ? [idFor(ref, true)] : [])];
    for (const id of ids) if (this.pages.has(id)) await this.shell.capture.webFlip({ id, verb, index }).catch(() => {});
  }

  /** The page's own sound on or off. */
  sound(item, on) {
    const page = this.page(item);
    this.sounds.set(item.id, Boolean(on));
    if (page) page.state = { ...page.state, sound: Boolean(on) };
    this.shell.capture.webSound({ id: idFor(this.refOf(item), false), on }).catch(() => {});
  }

  dispose() {
    this.offFrame?.();
    this.offTexture?.();
    this.offState?.();
    this.turns.dispose();
    clearInterval(this.watch);
    for (const id of this.pages.keys()) this.shell.capture.webClose({ id }).catch(() => {});
    this.pages.clear();
  }
}
