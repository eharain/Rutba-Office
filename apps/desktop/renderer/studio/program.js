// The Recorder's program: the one picture made live from the studio's stack,
// and the file it is recorded to.
//
// A Program draws the stack on a canvas on a timer (not on animation frames,
// which stop while the window is minimised; windows are made with background
// throttling off, so the timer keeps time): the shown items bottom first,
// each its clip of its source in its box and shape, a title as a band. The
// first line's Video switch draws black, or the placeholder, instead. The
// canvas's own stream is the picture recorded, with the studio's one sound
// output, and the same canvas is what a stream is encoded from. The stack can
// change while it records: the next frame is drawn the new way.
//
// The recording is one WebM written in pieces as it goes, as the recorder's
// takes are, so a recording a crash cut short still plays. With the picture
// off it is the sound alone, in a sound file.

import { OUTPUT_SIZES, coverCrop, containRect } from '@rutba/studio/compositor';
import { drawOrder } from '@rutba/studio/stack';
import { wrapForBand, TYPED_LINE, lettersTyped, rowsTyped } from '@rutba/studio/spoken';
import { createClock, createChunkWriter, videoBitrate, nothingYet, AUDIO_BITRATE, LEAST_BYTES } from '@rutba/studio/recorder';
import { START_BYTES, startPlays } from './start-plays.js';
import { voiceType, openProgramRecorder, keyFrames } from '../recording/session.js';
import { t } from '@rutba/office-ui';

/** A take as it is told to the window that asked: everything but its recorder. */
const takeOut = ({ rec, ...rest }) => rest;

const FONT = '"Segoe UI", "Segoe UI Variable", system-ui, sans-serif';

/**
 * Where typed words being said are shown (D-2026-11-16-01): a band across the
 * foot of the frame, over every source, so it is on air whatever the stack
 * (Live's preview and air alike) and on the tall copy too. Shares of the frame.
 */
const TYPED_BOX = { x: 0.04, y: 0.8, w: 0.92, h: 0.13 };
const TYPED_BOX_TALL = { x: 0.05, y: 0.8, w: 0.9, h: 0.09 };

/** Hebrew, Arabic and Urdu letters: a line drawn right to left. */
const RTL_TEXT = /[\u0590-\u08FF\uFB50-\uFDFF\uFE70-\uFEFC]/;

/** How long Stop waits for the recorders to say they have stopped. A busy computer takes a second or two. */
const STOP_WITHIN_MS = 15000;

/** The frames a source has given so far, where the system counts them. */
const givenBy = (rec) => { try { return rec.stream.getVideoTracks()[0]?.stats?.deliveredFrames || 0; } catch { return 0; } };

/** The container the program is recorded in. */
export function programType() {
  const R = typeof MediaRecorder !== 'undefined' ? MediaRecorder : null;
  for (const k of ['video/webm;codecs=vp9,opus', 'video/webm;codecs=vp8,opus', 'video/webm']) {
    if (R?.isTypeSupported?.(k)) return k;
  }
  return 'video/webm';
}

function roundRect(ctx, x, y, w, h, r) {
  const k = Math.max(0, Math.min(r, w / 2, h / 2));
  ctx.beginPath();
  ctx.moveTo(x + k, y);
  ctx.arcTo(x + w, y, x + w, y + h, k);
  ctx.arcTo(x + w, y + h, x, y + h, k);
  ctx.arcTo(x, y + h, x, y, k);
  ctx.arcTo(x, y, x + w, y, k);
  ctx.closePath();
}

export class Program {
  /** @param {{ media, canvas: HTMLCanvasElement, accent?: string }} o */
  constructor({ media, canvas, accent = '#e03b4c' }) {
    this.media = media;
    this.canvas = canvas;
    this.ctx = canvas.getContext('2d');
    this.accent = accent;
    this.settings = {};
    this.stack = null;
    this.timer = null;
    this.fps = 30;
    this.frames = 0;
    this.recording = null;
    this.listeners = new Set();
    this.track = null;
    this.onTick = null;
    // A fade under way: the last frame before the shot changed, faded out over the new one.
    this.fade = null;
  }

  /** The settings the next frame is drawn with (size, frame rate, quality). */
  set(settings) {
    this.settings = settings;
    const size = OUTPUT_SIZES[settings.size] || OUTPUT_SIZES[1080];
    if (this.canvas.width !== size.width || this.canvas.height !== size.height) {
      // The size is fixed while it records: a file's frames keep one size.
      if (!this.recording) { this.canvas.width = size.width; this.canvas.height = size.height; }
    }
    if (settings.fps !== this.fps) { this.fps = settings.fps; if (this.timer) this.start(); }
  }

  /**
   * The stack the next frame is drawn from. With `fade`, a shot's change
   * (milliseconds): the frame as it is now stays over the new one and fades
   * out, as a vision mixer's dissolve does.
   */
  setStack(stack, { fade = 0 } = {}) {
    if (fade > 0 && this.frames > 0 && this.stack && stack !== this.stack) {
      const was = this.fade?.still || document.createElement('canvas');
      was.width = this.canvas.width;
      was.height = this.canvas.height;
      was.getContext('2d').drawImage(this.canvas, 0, 0);
      this.fade = { still: was, from: performance.now(), ms: fade };
    }
    this.stack = stack;
    this.onStack?.(stack, { fade });
  }

  start() {
    clearInterval(this.timer);
    this.timer = setInterval(() => this.draw(), Math.round(1000 / this.fps));
  }

  stopDrawing() {
    clearInterval(this.timer);
    this.timer = null;
  }

  onFrame(fn) {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  }

  /** One item, its drawing state put back, and false when its source throws. */
  drawSafely(it, W, H) {
    const { ctx } = this;
    ctx.save();
    try {
      return this.drawItem(it, W, H);
    } catch {
      return false;
    } finally {
      ctx.restore();
    }
  }

  /** One item: its clip of its source, in its box, in its shape, mirrored when it is. */
  drawItem(it, W, H) {
    const { ctx } = this;
    const box = { x: it.box.x * W, y: it.box.y * H, w: it.box.w * W, h: it.box.h * H };
    if (it.kind === 'title') return this.drawTitle(it, box);
    const d = this.media.drawable(it);
    if (!d) return false;
    const sw = d.videoWidth || d.naturalWidth || d.width;
    const sh = d.videoHeight || d.naturalHeight || d.height;
    if (!sw || !sh) return false;
    const c = it.crop || { x: 0, y: 0, w: 1, h: 1 };
    const part = { sx: c.x * sw, sy: c.y * sh, sw: c.w * sw, sh: c.h * sh };
    ctx.save();
    if (it.shape === 'circle') {
      ctx.beginPath();
      ctx.ellipse(box.x + box.w / 2, box.y + box.h / 2, box.w / 2, box.h / 2, 0, 0, Math.PI * 2);
      ctx.clip();
    } else if (it.shape === 'rounded') {
      roundRect(ctx, box.x, box.y, box.w, box.h, Math.min(box.w, box.h) * 0.06);
      ctx.clip();
    }
    // A rectangle shows the whole of its clip; a circle or a rounded box is filled by it.
    let dest;
    let src = part;
    if (it.shape === 'rect') {
      dest = containRect(part.sw, part.sh, box);
    } else {
      const k = coverCrop(part.sw, part.sh, box);
      src = { sx: part.sx + k.sx, sy: part.sy + k.sy, sw: k.sw, sh: k.sh };
      dest = box;
    }
    if (it.mirror) {
      ctx.translate(dest.x * 2 + dest.w, 0);
      ctx.scale(-1, 1);
    }
    try {
      ctx.drawImage(d, src.sx, src.sy, src.sw, src.sh, dest.x, dest.y, dest.w, dest.h);
    } finally {
      ctx.restore();
    }
    // A ring round a shaped picture over another, so it reads as a window onto it.
    if (it.shape !== 'rect' && !(it.box.w >= 0.999 && it.box.h >= 0.999)) {
      ctx.save();
      ctx.lineWidth = Math.max(2, W * 0.002);
      ctx.strokeStyle = 'rgba(255,255,255,0.85)';
      if (it.shape === 'circle') { ctx.beginPath(); ctx.ellipse(box.x + box.w / 2, box.y + box.h / 2, box.w / 2, box.h / 2, 0, 0, Math.PI * 2); ctx.stroke(); }
      else { roundRect(ctx, box.x, box.y, box.w, box.h, Math.min(box.w, box.h) * 0.06); ctx.stroke(); }
      ctx.restore();
    }
    return true;
  }

  /** A title: its band, an accent on its edge, its two lines. Answers whether there was anything to draw. */
  drawTitle(it, box) {
    const spoken = this.media.spokenLine?.(it.id);
    if (spoken) return this.drawSpokenLine(it, box, spoken);
    if (!it.text && !it.subtitle) return false;
    const { ctx } = this;
    ctx.save();
    if (it.shape !== 'rect') { roundRect(ctx, box.x, box.y, box.w, box.h, it.shape === 'circle' ? box.h / 2 : box.h * 0.12); ctx.clip(); }
    ctx.fillStyle = 'rgba(12,14,20,0.82)';
    ctx.fillRect(box.x, box.y, box.w, box.h);
    ctx.fillStyle = this.accent;
    ctx.fillRect(box.x, box.y, Math.max(4, box.w * 0.017), box.h);
    const pad = box.x + Math.max(10, box.w * 0.048);
    const big = Math.round(box.h * 0.34);
    const small = Math.round(box.h * 0.22);
    ctx.fillStyle = '#ffffff';
    ctx.textBaseline = 'alphabetic';
    ctx.font = `700 ${big}px ${FONT}`;
    // With no line under it, the title sits in the middle of its band.
    ctx.fillText(it.text || '', pad, it.subtitle ? box.y + box.h * 0.46 : box.y + box.h * 0.5 + big * 0.36, box.w * 0.9);
    ctx.fillStyle = 'rgba(255,255,255,0.78)';
    ctx.font = `500 ${small}px ${FONT}`;
    ctx.fillText(it.subtitle || '', pad, box.y + box.h * 0.8, box.w * 0.9);
    ctx.restore();
    return true;
  }

  /**
   * A title's band showing the line being read (spoken-run.js) in place of
   * its own words: on one line when it fits, else on two, right to left for
   * Urdu and Arabic. A row still too wide for the band (a line of capitals,
   * a tall frame, a long link, a script written without spaces) makes the
   * words smaller until every row fits, down to a floor; only a row too wide
   * even at the floor is narrowed to the band by fillText's width.
   * By the typewriter (S20) only the first `shown` letters are drawn, where
   * the whole line will stand, so nothing moves as they come.
   */
  drawSpokenLine(it, box, line, shown = null) {
    const { ctx } = this;
    ctx.save();
    if (it.shape !== 'rect') { roundRect(ctx, box.x, box.y, box.w, box.h, it.shape === 'circle' ? box.h / 2 : box.h * 0.12); ctx.clip(); }
    ctx.fillStyle = 'rgba(12,14,20,0.82)';
    ctx.fillRect(box.x, box.y, box.w, box.h);
    ctx.fillStyle = this.accent;
    ctx.fillRect(box.x, box.y, Math.max(4, box.w * 0.017), box.h);
    const pad = Math.max(10, box.w * 0.048);
    const room = box.w - pad * 2;
    const rtl = RTL_TEXT.test(line);
    ctx.direction = rtl ? 'rtl' : 'ltr';
    ctx.textAlign = rtl ? 'right' : 'left';
    const x = rtl ? box.x + box.w - pad : box.x + pad;
    ctx.fillStyle = '#ffffff';
    ctx.textBaseline = 'alphabetic';
    const fit = this.bandFit(line, box, room);
    const { size } = fit;
    const rows = shown == null ? fit.rows : rowsTyped(fit.rows, shown);
    ctx.font = `600 ${size}px ${FONT}`;
    if (rows.length > 1) {
      ctx.fillText(rows[0], x, box.y + box.h * 0.44, room);
      ctx.fillText(rows[1] || '', x, box.y + box.h * 0.8, room);
    } else {
      ctx.fillText(rows[0] || '', x, box.y + box.h * 0.5 + size * 0.36, room);
    }
    ctx.restore();
    return true;
  }

  /**
   * A band's words, their size and rows: one row at 30% of the band's height
   * when it fits, else two at 25%; then smaller while any row is too wide,
   * down to a floor of 10% (at least 10 px). Kept for the last few lines and
   * band sizes, since a band is drawn every frame and measuring a long line
   * takes hundreds of measures.
   */
  bandFit(line, box, room) {
    const key = `${Math.round(box.w)}x${Math.round(box.h)}|${line}`;
    this.bandFits ||= new Map();
    const kept = this.bandFits.get(key);
    if (kept) return kept;
    const { ctx } = this;
    const at = (n) => { ctx.font = `600 ${n}px ${FONT}`; return wrapForBand(line, (s) => room >= ctx.measureText(s).width); };
    let size = Math.round(box.h * 0.3);
    let rows = at(size);
    if (rows.length > 1) {
      size = Math.round(box.h * 0.25);
      rows = at(size);
    }
    const least = Math.max(10, Math.round(box.h * 0.1));
    while (size > least && rows.some((r) => ctx.measureText(r).width > room)) {
      size -= 1;
      rows = at(size);
    }
    const fit = { size, rows };
    if (this.bandFits.size >= 8) this.bandFits.delete(this.bandFits.keys().next().value);
    this.bandFits.set(key, fit);
    return fit;
  }

  /** The placeholder: the person's picture over the frame, or a card with its words. */
  drawPlaceholder(stack, W, H) {
    const { ctx } = this;
    if (stack.placeholder) this.media.loadImage(stack.placeholder);
    const pic = stack.placeholder ? this.media.drawable({ kind: 'picture', path: stack.placeholder }) : null;
    if (pic) {
      const r = containRect(pic.naturalWidth, pic.naturalHeight, { x: 0, y: 0, w: W, h: H });
      ctx.fillStyle = '#000';
      ctx.fillRect(0, 0, W, H);
      ctx.drawImage(pic, r.x, r.y, r.w, r.h);
      return;
    }
    const g = ctx.createLinearGradient(0, 0, W, H);
    g.addColorStop(0, '#1d2230');
    g.addColorStop(1, '#0d1018');
    ctx.fillStyle = g;
    ctx.fillRect(0, 0, W, H);
    ctx.save();
    ctx.fillStyle = '#ffffff';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.font = `700 ${Math.round(H * 0.085)}px ${FONT}`;
    ctx.fillText(stack.placeholderText || t('studio.back-soon'), W / 2, H * 0.47, W * 0.86);
    ctx.fillStyle = this.accent;
    ctx.fillRect(W / 2 - W * 0.05, H * 0.56, W * 0.1, Math.max(4, H * 0.006));
    ctx.restore();
  }

  /** One frame. */
  draw() {
    // A source that throws (a picture let go, a camera that failed) never stops the frame (B17):
    // the typed words being said are drawn whatever happens to the pictures under them.
    try { this.onTick?.(); } catch { /* the next tick tries again */ }
    const { ctx, canvas } = this;
    const W = canvas.width;
    const H = canvas.height;
    const stack = this.stack;
    const drawn = [];
    if (!stack || stack.video === 'off') {
      ctx.fillStyle = '#000';
      ctx.fillRect(0, 0, W, H);
    } else if (stack.video === 'placeholder') {
      this.drawPlaceholder(stack, W, H);
    } else {
      ctx.fillStyle = '#000';
      ctx.fillRect(0, 0, W, H);
      for (const it of drawOrder(stack)) if (!(stack.cameraOff && it.kind === 'camera') && this.drawSafely(it, W, H)) drawn.push(it);
    }
    if (this.fade) {
      const left = 1 - (performance.now() - this.fade.from) / this.fade.ms;
      if (left > 0) {
        ctx.save();
        ctx.globalAlpha = left;
        ctx.drawImage(this.fade.still, 0, 0, W, H);
        ctx.restore();
      } else {
        this.fade.done = true;
      }
    }
    // Typed words being said, over all of it; not on a frame turned off.
    const typed = stack?.video === 'off' ? null : this.media.spokenLine?.(TYPED_LINE);
    // By the typewriter (S20) its letters come in at their pace, with the voice when it is read aloud.
    const typing = typed ? this.media.spokenTyping?.(TYPED_LINE) : null;
    const shown = typing ? lettersTyped(typed, typing, (performance.now() - typing.at) / 1000) : null;
    if (typed) {
      const b = H > W ? TYPED_BOX_TALL : TYPED_BOX;
      this.drawSpokenLine({ shape: 'rect' }, { x: b.x * W, y: b.y * H, w: b.w * W, h: b.h * H }, typed, shown);
    }
    canvas.dataset.typed = typed ? '1' : '0';
    // The letters drawn so far, for a check to watch them come in: the whole line's count when shown whole.
    canvas.dataset.typedLetters = typed ? String(shown ?? [...typed].length) : '0';
    canvas.dataset.fading = this.fade && !this.fade.done ? '1' : '0';
    if (this.fade?.done) this.fade = null;
    this.frames += 1;
    // What was drawn, for the checks: how many frames, and the items drawn bottom first, by kind and by id.
    canvas.dataset.frames = String(this.frames);
    canvas.dataset.video = stack?.video || 'on';
    canvas.dataset.layers = drawn.map((it) => it.kind).join(' ');
    canvas.dataset.ids = drawn.map((it) => it.id).join(' ');
    this.track?.requestFrame?.();
    for (const fn of this.listeners) fn(canvas);
  }

  /** The program as a stream: the canvas's picture, with the rig's sound mixed in. */
  stream({ sound = true } = {}) {
    if (!this.track || this.track.readyState === 'ended') {
      const s = this.canvas.captureStream(0);
      this.track = s.getVideoTracks()[0];
    }
    const tracks = [this.track];
    tracks.push(sound ? this.media.mix() : this.media.silence());
    return { stream: new MediaStream(tracks), heard: sound && this.media.heard() };
  }

  /**
   * A still picture as PNG bytes: the program as it was last drawn, or one
   * item at its source's own size, through its clip, mirrored as it is
   * shown. Answers { bytes, width, height }, or null when there is nothing
   * to take yet.
   */
  async snapshot(item = null) {
    let canvas = this.canvas;
    if (item && item.kind !== 'title') {
      const d = this.media.drawable(item);
      const w = d?.videoWidth || d?.naturalWidth || d?.width;
      const h = d?.videoHeight || d?.naturalHeight || d?.height;
      if (!w || !h) return null;
      const c = item.crop || { x: 0, y: 0, w: 1, h: 1 };
      const sx = Math.round(c.x * w);
      const sy = Math.round(c.y * h);
      const sw = Math.max(1, Math.min(w - sx, Math.round(c.w * w)));
      const sh = Math.max(1, Math.min(h - sy, Math.round(c.h * h)));
      canvas = document.createElement('canvas');
      canvas.width = sw;
      canvas.height = sh;
      const ctx = canvas.getContext('2d');
      if (item.mirror) { ctx.translate(sw, 0); ctx.scale(-1, 1); }
      ctx.drawImage(d, sx, sy, sw, sh, 0, 0, sw, sh);
    } else if (!this.frames) {
      return null;
    }
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    if (!blob) return null;
    return { bytes: new Uint8Array(await blob.arrayBuffer()), width: canvas.width, height: canvas.height };
  }

  /**
   * Start recording: the program to `path` (picture and sound, or with `soundOnly` the sound alone),
   * and `takes` (takes.js), each source's file, all on one clock. `path` null: the takes alone.
   * Answers when it has begun.
   */
  async record({ shell, path = null, soundOnly = false, type: wanted = null, takes = [] }) {
    const part = (rec, file) => {
      const writer = createChunkWriter({ append: (bytes) => shell.fs.append({ path: file, bytes }), onFail: (err) => this.onWriteFailed?.(err) });
      const made = { rec, writer, got: 0, from: givenBy(rec), start: [] };
      rec.ondataavailable = (e) => {
        if (!e.data?.size) return;
        // The start is kept to be tried when it is over (B265).
        if (made.got < START_BYTES) made.start.push(e.data);
        made.got += e.data.size;
        writer.push(e.data);
      };
      return Object.assign(made, { stopped: new Promise((resolve) => rec.addEventListener('stop', resolve, { once: true })) });
    };
    let main = null;
    let heard = false;
    let type = null;
    if (path) {
      let rec;
      if (soundOnly) {
        ({ type } = voiceType());
        heard = this.media.heard();
        const stream = new MediaStream([this.media.mix()]);
        try { rec = new MediaRecorder(stream, { mimeType: type, audioBitsPerSecond: AUDIO_BITRATE }); } catch { rec = new MediaRecorder(stream); }
      } else {
        type = wanted || programType();
        const made = this.stream();
        heard = made.heard;
        const bits = videoBitrate({ width: this.canvas.width, height: this.canvas.height, fps: this.fps, quality: this.settings.quality });
        // In the type asked for, or the next of its container this machine makes (a slide's MP4: avc3, then avc1).
        // An MP4 none of whose types is taken fails the recording in plain words, never WebM in the slide's .mp4.
        try {
          ({ rec, type } = openProgramRecorder(made.stream, type, { videoBitsPerSecond: bits, audioBitsPerSecond: AUDIO_BITRATE, ...keyFrames(this.fps) }));
        } catch (err) {
          throw new Error(t('video.export.system-cannot-record'), { cause: err });
        }
      }
      main = part(rec, path);
    }
    const side = takes.map((k) => Object.assign(part(k.rec, k.path), { take: k }));
    const parts = [...(main ? [main] : []), ...side];
    const clock = createClock();
    // One tick for all: every recorder started before any piece is handed over.
    for (const p of parts) p.rec.start(1000);
    clock.start(performance.now());
    this.recording = { parts, main, side, clock, path, heard, type, soundOnly, spoke: this.media?.spoken || 0, from: this.frames };
    return this.recording;
  }

  /**
   * Whether a recording has sound: heard when Record was pressed, or a voice
   * said into the output since (words typed and said after Record), with the
   * sound recorded.
   */
  heardIn(r) {
    if (r.heard) return true;
    return Boolean(r.main) && (this.media?.spoken || 0) > r.spoke;
  }

  get elapsed() { return this.recording ? this.recording.clock.elapsed(performance.now()) : 0; }

  get paused() { return Boolean(this.recording?.clock.paused); }

  /**
   * Whether the recording now running has given nothing, for longer than a
   * good one ever takes to begin (nothingYet): what Stop would say was not
   * kept, told while it can still be started again. Stops nothing itself.
   */
  get nothingYet() {
    const r = this.recording;
    if (!r || r.clock.paused) return false;
    const ms = this.elapsed;
    if (r.main) return nothingYet({ ms, bytes: r.main.got, frames: r.soundOnly ? null : this.frames - r.from });
    // The sources alone: lost only when none of them gave anything, as at Stop.
    return nothingYet({ ms, bytes: Math.max(0, ...r.side.map((p) => p.got)), frames: Math.max(0, ...r.side.map((p) => givenBy(p.rec) - p.from)), still: true });
  }

  pause() {
    const r = this.recording;
    if (!r || r.clock.paused) return;
    for (const p of r.parts) if (p.rec.state === 'recording') p.rec.pause();
    r.clock.pause(performance.now());
    r.heldAt = this.frames;
  }

  resume() {
    const r = this.recording;
    if (!r || !r.clock.paused) return;
    for (const p of r.parts) if (p.rec.state === 'paused') p.rec.resume();
    r.clock.resume(performance.now());
    // Frames drawn while it was held were not given to it.
    r.from += this.frames - r.heldAt;
  }

  /** What has been recorded so far, as the takes it will be: for the window that asked to keep a copy. */
  takesSoFar() {
    const r = this.recording;
    if (!r) return [];
    const duration = this.elapsed / 1000;
    if (!r.side.length) return [{ role: 'screen', path: r.path, contentType: r.type.split(';')[0], carrier: true, hasAudio: this.heardIn(r), width: this.canvas.width, height: this.canvas.height, duration, written: r.main.writer.written }];
    return r.side.map((p) => ({ ...takeOut(p.take), duration, written: p.writer.written }));
  }

  startPlays(pieces, type) { return startPlays(pieces, type); }

  /** Stop: every piece written, or what came before the limit. Answers { path, written, seconds, heard, type, takes }, or throws why it could not be kept. */
  async stop() {
    const r = this.recording;
    if (!r) return null;
    const seconds = this.elapsed / 1000;
    for (const p of r.parts) if (p.rec.state !== 'inactive') { try { p.rec.stop(); } catch { /* stopped */ } }
    // A recorder that never says it has stopped is not waited for past the limit (B236). What it gave until
    // then is the recording, its end may be cut short, and nothing it gives later is written behind it.
    let timer;
    const over = new Promise((resolve) => { timer = setTimeout(resolve, this.stopWithin ?? STOP_WITHIN_MS); });
    const late = new Set(r.parts);
    await Promise.race([Promise.all(r.parts.map((p) => p.stopped.then(() => late.delete(p)))), over]);
    clearTimeout(timer);
    for (const p of late) p.rec.ondataavailable = null;
    let failed = late.size ? new Error(t('studio.program.recorder-did-not')) : null;
    let written = 0;
    let anything = 0;
    const takes = [];
    const whole = [];
    for (const p of r.parts) {
      const done = await p.writer.done();
      if (done.failed) failed = done.failed;
      const got = done.written < LEAST_BYTES ? 0 : done.written;
      anything += got;
      if (p === r.main) written = got;
      else takes.push({ ...takeOut(p.take), duration: seconds, written: done.written });
      if (got && p.start?.length) whole.push(p);
    }
    // A recorder that stopped as it should and gave nothing, or a byte or two: no player opens the file, and it is never said to be saved.
    if (!failed && !(r.main ? written : anything)) failed = new Error(r.soundOnly || anything ? t('studio.program.recorder-did-not') : t('slides.export-video.video-encoder-gave'));
    // A file no player opens is kept, and is said to be that and not saved (B265). Nobody able to tell is no complaint.
    const opens = await Promise.all(whole.map((p) => this.startPlays(p.start, p.rec.mimeType || r.type).catch(() => null)));
    const unplayable = whole.filter((p, i) => opens[i] === false).map((p) => (p === r.main ? r.path : p.take.path));
    const heard = this.heardIn(r);
    this.recording = null;
    // What reached the disk before it stopped taking more is a recording, up to there.
    if (failed && !anything) throw new Error(t('studio.program.recording-could-not', { reason: failed.message || String(failed) }));
    return { path: r.path, written, seconds, heard, soundOnly: r.soundOnly, type: r.type, takes, unplayable, failed: failed ? failed.message || String(failed) : null };
  }

  dispose() {
    this.stopDrawing();
    for (const p of this.recording?.parts || []) { try { p.rec.stop(); } catch { /* stopped */ } }
    try { this.track?.stop(); } catch { /* ended */ }
    this.listeners.clear();
  }
}
