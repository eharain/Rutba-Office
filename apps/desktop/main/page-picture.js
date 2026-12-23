// A web page source's picture on its way to the studio window (web-source.js).
//
// One picture is on its way at a time, and only the newest waits behind it. A
// window that is busy misses pictures of the page and never falls behind it:
// before this a page that moved all over sent more than a window could draw,
// and the program stopped (B188).
//
// Shared, the picture is a texture on the graphics card, handed over whole. As
// pixels, it is the part that changed since the last one the window drew.

/** How long a picture sent as pixels is waited for, in ms: a window that never answers is sent the next one all the same. */
export const DRAWN_MS = 1000;
/** Hand-overs of a texture that may fail, with none ever having come through, before the page is painted as pixels instead. */
export const FAILURES = 6;
/** How long after a hand-over that failed it is tried again, in ms. */
const AGAIN_MS = 100;

/** The smallest rectangle that holds both. */
export function unionOf(a, b) {
  if (!a) return b;
  const x = Math.min(a.x, b.x);
  const y = Math.min(a.y, b.y);
  return { x, y, width: Math.max(a.x + a.width, b.x + b.width) - x, height: Math.max(a.y + a.height, b.y + b.height) - y };
}

/**
 * A texture, let go of when nobody holds it any more: the newest of a page is
 * held to be shown again, and each hand-over holds it until the window has
 * drawn. Chromium has only a few to paint with.
 */
function heldTexture(texture) {
  let holders = 1;
  return { info: texture.textureInfo, hold: () => { holders += 1; }, drop: () => { holders -= 1; if (holders === 0) texture.release(); } };
}

/**
 * The picture of a page whose texture is shared.
 *
 * @param {object} o
 * @param {(info: object, done: () => void) => Promise<void>} o.send  hands the texture to the window and resolves when it has
 *   it; `done` is called when nobody uses it any more, and not at all when `send` throws before it answers
 * @param {() => boolean} o.ready  whether the page may be shown now
 * @param {() => void} o.onCannot  none came through: this computer cannot share them
 */
export class SharedPicture {
  /** Whether one ever reached a window: a failure after that is the window's, not this computer's. */
  static proven = false;

  constructor({ send, ready = () => true, onCannot = () => {} }) {
    Object.assign(this, { send, ready, onCannot });
    this.newest = null;
    this.unsent = false;
    this.sending = false;
    this.failures = 0;
    this.timer = null;
    this.closed = false;
  }

  /** A picture the page painted: it replaces the one that waited. */
  painted(texture) {
    if (this.closed) { texture.release(); return; }
    this.newest?.drop();
    this.newest = heldTexture(texture);
    this.unsent = true;
    this.next();
  }

  /** The page's picture once more. */
  again() {
    this.unsent = Boolean(this.newest);
    this.next();
  }

  /** What was painted is not to be shown any more. */
  forget() {
    this.newest?.drop();
    this.newest = null;
    this.unsent = false;
  }

  close() {
    this.closed = true;
    clearTimeout(this.timer);
    this.forget();
  }

  async next() {
    if (this.closed || this.sending || !this.unsent || !this.ready()) return;
    clearTimeout(this.timer);
    const picture = this.newest;
    this.sending = true;
    this.unsent = false;
    let failed = false;
    picture.hold();
    try {
      const going = this.send(picture.info, picture.drop);
      try { await going; } catch { failed = true; }
    } catch {
      picture.drop();
      failed = true;
    }
    this.sending = false;
    if (!failed) { SharedPicture.proven = true; this.failures = 0; }
    if (this.closed) return;
    if (!failed) { this.next(); return; }
    // The window is loading, closing or held up, and gets the newest again; or this computer cannot do it.
    this.failures += 1;
    if (!SharedPicture.proven && this.failures >= FAILURES) { this.onCannot(); return; }
    if (this.newest) this.unsent = true;
    this.timer = setTimeout(() => this.next(), AGAIN_MS);
  }
}

/**
 * The picture of a page sent as pixels.
 *
 * @param {object} o
 * @param {(picture: object) => void} o.send  sends { x, y, w, h, bytes } to the window, which answers with drawn()
 */
export class PixelPicture {
  constructor({ send }) {
    this.send = send;
    this.changed = null;
    this.sending = false;
    this.timer = null;
    this.closed = false;
  }

  /** What the page painted: the whole of it as it is now, and the part that changed. */
  painted(image, area) {
    if (this.closed) return;
    this.changed = { image, area: unionOf(this.changed?.area, area) };
    this.next();
  }

  /** The window has drawn the last one. */
  drawn() {
    clearTimeout(this.timer);
    this.sending = false;
    this.next();
  }

  close() {
    this.closed = true;
    clearTimeout(this.timer);
    this.changed = null;
  }

  next() {
    if (this.closed || this.sending || !this.changed) return;
    const { image, area } = this.changed;
    this.changed = null;
    // A rectangle can come with no picture in it, while the page is being resized or closed.
    const piece = image.crop(area);
    const bytes = piece.toBitmap();
    if (!bytes.length) return;
    const { width: w, height: h } = piece.getSize();
    this.sending = true;
    this.timer = setTimeout(() => this.drawn(), DRAWN_MS);
    this.send({ x: area.x, y: area.y, w, h, bytes: bytes.length === bytes.buffer.byteLength ? new Uint8Array(bytes.buffer) : new Uint8Array(bytes) });
  }
}
