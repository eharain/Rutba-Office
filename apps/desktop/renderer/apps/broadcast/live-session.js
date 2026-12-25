// One broadcast as a window runs it: the encoders for the shapes in use, the
// one sound, and which streams are on.
//
// Go live opens the broadcast with the streams that are on; the icons change
// that while it runs (setOn), each stream joining or leaving alone. The first
// stream of a shape starts that shape's encoder, and the last to go stops it,
// so with one shape on only one encoder runs. End broadcast ends the lot.
//
// The changes are made one after another, each from where the last one left
// the streams (B6): a click that comes while the last is still being made
// waits for it, so two changes never work from the same starting list and
// undo each other.
//
// Try it first (S47) is the same session opened with `trying`: the wide picture
// and the sound, encoded and sent as they would be, to a receiver on this
// computer in place of the streams (main/live.js).
//
// `wanted` is the list the last change asked for, set the moment it is asked.
// While the broadcast is open, an icon's click is worked out from it, not from
// the window's own list (B6): what the window holds can fall behind or be put
// back by something else, and a click worked out from a list without the
// first stream would stop it.

import { shapeOf, shapesOn, onChanges } from '@rutba/stream/bar';
import { LiveEncoder, LiveSound, AUDIO_KBPS } from './live.js';
import { within } from './within.js';

const SHAPES = ['wide', 'tall'];
/** The longest the end waits for each of its steps, so that the streams are always closed (B235). */
const STEP_MS = 4000;

export class LiveSession {
  /**
   * @param {object} o
   * @param {object} o.shell
   * @param {object} o.media  the studio's media: what the sound comes from
   * @param {object} o.program  the wide picture's Program
   * @param {number} o.fps
   * @param {number} o.kbps  the bitrate each picture is asked for
   * @param {(() => object|null)} [o.makeTall]  a tall picture's Program, made when the first tall stream is on
   */
  constructor({ shell, media, program, fps, kbps, makeTall = null }) {
    this.shell = shell;
    this.media = media;
    this.program = program;
    this.fps = fps;
    this.kbps = kbps;
    this.makeTall = makeTall;
    this.encoders = new Map();
    this.sound = null;
    this.t0 = 0;
    this.on = [];
    this.wanted = [];
    this.streams = [];
    // Each stream's shape as it was last known, so a list that came short later stops no encoder (B136).
    this.shapes = new Map();
    // What each picture is to be made at now, as the broadcast last said: an encoder that starts begins there (S74).
    this.rates = {};
    this.tallProgram = null;
    this.queue = Promise.resolve();
    this.ended = false;
  }

  /** The streams there are, and each one's shape kept. */
  know(streams) {
    this.streams = streams;
    for (const d of streams) this.shapes.set(d.id, shapeOf(d));
  }

  /** What is written down of a change (main/live.js): what asked for it, the list asked for, and the lists the window had. */
  how(why, ids, held) {
    return { why, asked: ids, held, listed: this.streams.map((d) => d.id), keyless: this.streams.filter((d) => !d.hasKey).map((d) => d.id) };
  }

  /** What each picture is, for the metadata its streams get first. */
  videoFor(shape) {
    const canvas = this.programFor(shape)?.canvas;
    if (!canvas) return null;
    return { width: canvas.width, height: canvas.height, fps: this.fps, kbps: this.kbps };
  }

  programFor(shape) {
    if (shape === 'wide') return this.program;
    if (!this.tallProgram) this.tallProgram = this.makeTall?.() || null;
    return this.tallProgram;
  }

  /** Check what this computer can encode, then open: throws a sentence when it cannot. With `trying`, to this computer alone. */
  async open({ ids = [], streams = [], trying = false }) {
    this.know(streams);
    this.on = [...ids];
    this.wanted = [...ids];
    // Asked first, so a computer that cannot encode says so before anything connects.
    const { audio } = await LiveEncoder.check(this.videoFor('wide'));
    if (this.ended) return { skipped: [] };
    this.t0 = performance.now();
    const shapes = trying ? ['wide'] : shapesOn(streams, ids);
    const started = await this.shell.live.start({
      ids,
      video: this.videoFor('wide'),
      tall: this.makeTall && !trying ? this.videoFor('tall') : null,
      audio: { kbps: AUDIO_KBPS, sampleRate: 48000, channels: 2, rates: audio.rates },
      ...(trying ? { trying } : {}),
    });
    this.rates = started?.rates || {};
    // Ended while it started (the window closed): nothing more starts, and the streams close.
    if (this.ended) { await this.shell.live.stop().catch(() => {}); return started; }
    this.sound = new LiveSound({ shell: this.shell, rig: this.media, t0: this.t0 });
    this.sound.start();
    for (const shape of shapes) await this.ensure(shape);
    return started;
  }

  /** The encoder for a shape, started if it was not running. */
  async ensure(shape) {
    if (this.encoders.has(shape)) return this.encoders.get(shape);
    const program = this.programFor(shape);
    if (!program) return null;
    program.attach?.();
    const video = this.videoFor(shape);
    const checked = await LiveEncoder.check(video);
    if (this.ended) { program.detach?.(); return null; }
    const enc = new LiveEncoder({ shell: this.shell, program, shape, t0: this.t0 });
    await enc.start({ video: checked.video });
    // Ended while it was starting: it stops as well, and is not left running.
    if (this.ended) { await enc.stop().catch(() => {}); program.detach?.(); return null; }
    this.encoders.set(shape, enc);
    enc.setBitrate(this.rates[shape]?.kbps, this.rates[shape]?.every);
    return enc;
  }

  async retire(shape) {
    const enc = this.encoders.get(shape);
    if (!enc) return;
    this.encoders.delete(shape);
    await enc.stop();
    this.programFor(shape)?.detach?.();
  }

  /**
   * The icons changed: each stream that changed joins or leaves, and the encoders follow. After any change
   * still being made. `why` and `held` (the window's own list) are only written down.
   */
  setOn(ids, streams, { why, held } = {}) {
    this.wanted = [...ids];
    const run = this.queue.then(() => this.applyOn(ids, streams, { why, held }));
    this.queue = run.catch(() => {});
    return run;
  }

  async applyOn(ids, streams, { why, held } = {}) {
    if (this.ended) return;
    const { start, stop } = onChanges(this.on, ids);
    this.on = [...ids];
    this.know(streams);
    const how = this.how(why, ids, held);
    for (const id of stop) await this.shell.live.stopOne({ id, how });
    // By each stream's own shape as last known: a list without a stream that stays on must not stop its pictures.
    const shapes = SHAPES.filter((shape) => ids.some((id) => this.shapes.get(id) === shape));
    for (const shape of SHAPES) {
      if (shapes.includes(shape)) await this.ensure(shape);
      else await this.retire(shape);
    }
    if (this.ended) return;
    for (const id of start) await this.shell.live.startOne({ id, how });
  }

  /**
   * A stream started again: its key changed, or Try again was pressed. After any
   * change still being made, and not at all when that change turned it off.
   */
  restart(id) {
    const run = this.queue.then(async () => {
      if (this.ended || !this.on.includes(id)) return;
      const how = this.how('started again', this.on);
      await this.shell.live.stopOne({ id, how });
      if (this.ended) return;
      await this.shell.live.startOne({ id, how });
    });
    this.queue = run.catch(() => {});
    return run;
  }

  /** What the broadcast said: the bitrates to follow, the sound's too, and any shape a late joiner is waiting on. */
  onStatus({ rates = {}, keyFor = [], sound = null } = {}) {
    this.rates = rates;
    for (const [shape, enc] of this.encoders) if (rates[shape]?.kbps) enc.setBitrate(rates[shape].kbps, rates[shape].every);
    if (sound?.kbps) this.sound?.setBitrate(sound.kbps);
    for (const shape of keyFor) this.encoders.get(shape)?.askKey();
  }

  /** The end: encoders and sound stopped, every stream closed. Gives back what the broadcast said at its end, with `tried` after a trial. */
  async end() {
    this.ended = true;
    // The sound first (B235): once End is pressed nobody is heard, whatever the pictures' encoders do.
    const { sound } = this;
    this.sound = null;
    if (sound) await within(sound.stop(), STEP_MS);
    // A change still being made finishes (it stops at the next step), so nothing it starts is left behind.
    await within(this.queue, STEP_MS);
    await within(Promise.all([...this.encoders.keys()].map((shape) => this.retire(shape).catch(() => {}))), STEP_MS);
    return this.shell.live.stop().catch(() => null);
  }
}
