// One broadcast: every stream going out, each joining and leaving on its own.
//
// A broadcast is open from Go live until End broadcast, whether or not anything
// is going out in between: turning every stream off leaves it open, and turning
// one back on sends to it again (owner, 8 Nov: "the icons disabling all
// destinations sets all offline but the exclusive button should provide
// eventual control").
//
// It carries one picture per shape, wide and tall, each from its own encoder at
// its own bitrate, and one sound shared by both. The same bytes go to every
// stream of a shape. The metadata and the two configurations are kept, so a
// stream that joins late, or comes back after its line dropped, is given them
// first and then waits for a key frame, and the encoder is asked for one at
// once rather than leaving it to the next of its two-second ones. A stream that
// drops is tried again, after 2, 4, 8, 15 and then 30 seconds. One the server
// refused is said once and not tried again.
//
// Node only, and no Electron: main/live.js holds the keys and the window.

import { videoBody, audioBody, metadataBody } from './flv.js';
import { BitrateGovernor, SoundGovernor } from './adapt.js';
import { UploadSeen } from './upload.js';
import { PictureCount } from './pictures.js';

// No picture given for a shape this long, with a stream of it live, is worth a note.
const NO_PICTURES_MS = 6000;
// A line that takes nothing for this long is said to have stopped.
const STOPPED_MS = 1500;
const GOOD_LOOKS = 4;
// What a line in trouble let through each second is written down in notes of this many seconds at most (S82).
const LINE_SECONDS = 30;
// A stream live for this long was well: if it drops later, the waits start again from the shortest.
const WELL_MS = 60000;
// How many pictures a second were made is counted by the minute, and written when the share of them has moved by this much (B273).
const COUNT_SECONDS = 60;
const SHARE_MOVED = 0.1;
const BACKOFF_MS = [2000, 4000, 8000, 15000, 30000];

export const STREAM_SHAPES = ['wide', 'tall'];

function shapeFrom(video, audio, startAt) {
  const asked = Number(video.kbps) || 4500;
  // The last step (S73) is half the usual lowest rate: under 200 kb/s there is no picture to speak of.
  const governor = new BitrateGovernor({ target: asked, last: Math.max(200, Math.round(asked * 0.125)), fps: video.fps || 30, start: asked * startAt });
  return {
    meta: metadataBody({ width: video.width, height: video.height, fps: video.fps, videoKbps: video.kbps, audioKbps: audio.kbps, sampleRate: audio.sampleRate || 48000, channels: audio.channels || 2 }),
    videoConfig: null,
    asked,
    fps: video.fps || 30,
    governor,
    kbps: governor.kbps,
    pictures: 0,
    pictureAt: 0,
    without: false,
  };
}

export class Broadcast {
  /**
   * @param {object} o
   * @param {{ width, height, fps, kbps }} o.video  the wide picture
   * @param {{ width, height, fps, kbps }} [o.tall]  the tall picture, when one can go out
   * @param {{ kbps, sampleRate, channels, rates?: number[] }} [o.audio]  `rates`: those this computer's encoder makes,
   *   the usual one first, for a line too poor for the lowest picture (S82). Left out, the sound keeps its one rate.
   * @param {(o: { url, key }) => import('./rtmp.js').RtmpPublisher} o.makePublisher
   * @param {(status: object) => void} [o.onChange]  told whenever anything a window shows has changed
   * @param {(what: string, more: object) => void} [o.onNote]  told what each stream did, to be written down
   *   (B136). A server's own words may be in `detail`: whoever writes them takes out what is private.
   * @param {number[]} [o.backoffMs]  the waits before a dropped stream is tried again
   * @param {number} [o.tickMs]  how often the slowest line is looked at
   * @param {number} [o.startAt]  the part of each picture's rate to begin at, 0 to 1 (upload.js)
   */
  constructor({ video = {}, tall = null, audio = {}, makePublisher, onChange = () => {}, onNote = () => {}, backoffMs = BACKOFF_MS, tickMs = 2000, startAt = 1 }) {
    this.running = true;
    this.makePublisher = makePublisher;
    this.onChange = onChange;
    this.onNote = onNote;
    this.backoffMs = backoffMs;
    this.dest = new Map();
    this.shapes = new Map([['wide', shapeFrom(video, audio, startAt)]]);
    if (tall) this.shapes.set('tall', shapeFrom(tall, audio, startAt));
    this.upload = new UploadSeen();
    this.audioConfig = null;
    this.sound = new SoundGovernor({ rates: audio.rates?.length ? audio.rates : [audio.kbps || 128] });
    this.minute = new PictureCount();
    this.whole = new PictureCount();
    this.shares = new Map();
    this.last = 0;
    this.keyFor = new Set();
    this.ticker = setInterval(() => this.tick(), tickMs);
    this.ticker.unref?.();
    this.note('opened', { shapes: [...this.shapes.keys()] });
  }

  /** Something that happened, told to whoever writes it down. It never stops the broadcast. */
  note(what, more = {}) {
    try { this.onNote(what, more); } catch { /* a note is best effort */ }
  }

  /** What a stream has sent and let go, over every connection it has had: the closed ones' count and the present one's (B249). */
  totals(s) {
    return {
      bytes: s.bytes + (s.pub?.sent || 0),
      dropped: s.dropped + (s.pub?.dropped || 0),
      droppedSound: s.droppedSound + (s.pub?.droppedSound || 0),
    };
  }

  /** What is written of a stream: which, how it was, and what its lines have carried since it joined. */
  about(s) {
    return { id: s.id, shape: s.shape, state: s.state, ...this.totals(s), queued: s.pub?.queuedBytes || 0, tries: s.reconnects };
  }

  /** Each shape's rate: { wide: { kbps, target, every? }, tall: ... }; with `every`, one picture in that many is made. */
  rates() {
    const out = {};
    for (const [name, sh] of this.shapes) out[name] = { kbps: sh.kbps, target: sh.governor.target, ...(sh.governor.every > 1 ? { every: sh.governor.every } : {}) };
    return out;
  }

  /** What the windows are shown. */
  status() {
    const rates = this.rates();
    return {
      live: this.running,
      destinations: [...this.dest.values()].map((s) => ({
        id: s.id,
        name: s.name,
        shape: s.shape,
        state: s.state,
        detail: s.detail,
        refused: Boolean(s.refused),
        ...this.totals(s),
        since: s.since,
        reconnects: s.reconnects,
        line: s.line,
      })),
      rates,
      sound: { kbps: this.sound.kbps, target: this.sound.target },
      kbps: rates.wide?.kbps || 0,
      target: rates.wide?.target || 0,
    };
  }

  /** Told to the window: the status, and which shapes' encoders should make a key frame now. */
  tell() {
    const status = this.status();
    if (this.keyFor.size) { status.keyFor = [...this.keyFor]; this.keyFor.clear(); }
    this.onChange(status);
  }

  /** A stream's slowest allowance within its shape: a platform's ceiling lowers the encoder's. */
  applyCeiling(shape) {
    const sh = this.shapes.get(shape);
    if (!sh) return;
    let cap = sh.asked;
    for (const s of this.dest.values()) if (s.shape === shape && s.maxKbps) cap = Math.min(cap, s.maxKbps);
    sh.governor.target = cap;
    sh.governor.kbps = Math.min(sh.governor.kbps, cap);
    sh.kbps = sh.governor.kbps;
  }

  /**
   * A stream joins: { id, name, url, key, shape, maxKbps }. One already there
   * and still trying is left as it is; one that was refused starts afresh.
   */
  add({ id, name, url, key, shape = 'wide', maxKbps = 0 }) {
    if (!this.running) throw new Error('The broadcast has ended.');
    const was = this.dest.get(id);
    if (was && !was.stopped) return was;
    if (was) this.dest.delete(id);
    const s = {
      id, name, url, key,
      // A broadcast opened with no tall picture sends a tall stream the wide one rather than nothing.
      shape: this.shapes.has(shape) ? shape : 'wide',
      maxKbps,
      state: 'waiting', detail: '', refused: false, pub: null, bytes: 0, dropped: 0, droppedSound: 0, since: 0, reconnects: 0, stopped: false, retry: null, tries: 0, line: '', liveAt: 0, each: [], from: { dropped: 0, droppedSound: 0 },
    };
    this.dest.set(id, s);
    this.note('joined', { id, shape: s.shape, on: this.dest.size });
    this.applyCeiling(s.shape);
    this.connect(s);
    this.tell();
    return s;
  }

  /** A stream leaves: its connection closed, nothing tried again, the others untouched. `how` is what asked for it, for the note. */
  remove(id, how = {}) {
    const s = this.dest.get(id);
    if (!s) return false;
    this.lineBySecond(s);
    this.note('left', { ...this.about(s), ...how });
    this.dest.delete(id);
    s.stopped = true;
    clearTimeout(s.retry);
    s.pub?.close('stopped');
    this.applyCeiling(s.shape);
    this.tell();
    return true;
  }

  /** Bring one stream's publisher up, and give it what it needs before frames. */
  async connect(s) {
    if (!this.running || s.stopped) return;
    s.state = s.reconnects ? 'reconnecting' : 'connecting';
    s.detail = '';
    this.tell();
    let pub;
    try {
      pub = this.makePublisher({ url: s.url, key: s.key });
    } catch (err) {
      s.state = 'error';
      s.detail = err.message;
      this.note('no connection made', { ...this.about(s), detail: s.detail });
      this.tell();
      return;
    }
    s.pub = pub;
    s.line = '';
    s.goodLooks = 0;
    pub.on('error', (err) => { s.detail = err.message; });
    // Its waiting pictures were too old to send: the next one has to be a key frame.
    pub.on('wantkey', () => { if (s.pub === pub && s.state === 'live') { this.keyFor.add(s.shape); this.tell(); } });
    pub.on('close', () => {
      if (s.pub !== pub) return;
      this.lineBySecond(s);
      const was = this.about(s);
      s.bytes += pub.sent;
      s.dropped += pub.dropped;
      s.droppedSound += pub.droppedSound || 0;
      s.pub = null;
      if (!this.running || s.stopped) return;
      // Dropped while live: try again, waiting longer each time.
      if (s.liveAt && Date.now() - s.liveAt >= WELL_MS) s.tries = 0;
      s.liveAt = 0;
      const wait = this.backoffMs[Math.min(s.tries, this.backoffMs.length - 1)];
      s.tries += 1;
      s.reconnects += 1;
      s.line = '';
      s.state = 'reconnecting';
      s.detail = s.detail || 'The connection dropped.';
      this.note('dropped', { ...was, detail: s.detail, waitMs: wait });
      this.tell();
      s.retry = setTimeout(() => this.connect(s), wait);
    });
    try {
      await pub.start();
      if (!this.running || s.stopped) { pub.close(); return; }
      const sh = this.shapes.get(s.shape);
      s.state = 'live';
      s.detail = '';
      s.since = s.since || Date.now();
      s.liveAt = Date.now();
      this.note('live', this.about(s));
      pub.sendMetadata(sh.meta);
      if (sh.videoConfig) pub.sendVideo(sh.videoConfig, this.last, { config: true });
      if (this.audioConfig) pub.sendAudio(this.audioConfig, this.last, { config: true });
      // It waits for a key frame before any picture: ask for one now.
      this.keyFor.add(s.shape);
      this.tell();
    } catch (err) {
      // A refused key is said once and not tried again; anything else is tried again by the close above.
      s.detail = err.message;
      if (/refused/.test(err.message)) {
        s.stopped = true;
        s.refused = true;
        clearTimeout(s.retry);
        s.state = 'error';
        this.note('refused', { ...this.about(s), detail: s.detail });
        this.applyCeiling(s.shape);
        this.tell();
      }
    }
  }

  /** One encoded piece: { kind, shape, timestamp (ms), data, key, config }. A configuration is kept for those who join later. */
  send({ kind, shape = 'wide', timestamp = 0, data, key = false, config = false } = {}) {
    if (!this.running || !data) return { live: 0 };
    const bytes = Buffer.from(data.buffer ? new Uint8Array(data.buffer, data.byteOffset, data.byteLength) : data);
    this.last = Math.max(this.last, Math.round(timestamp));
    let live = 0;
    if (kind === 'video') {
      const sh = this.shapes.get(shape);
      if (!sh) return { live: 0 };
      const body = videoBody({ data: bytes, key, config });
      if (config) sh.videoConfig = body;
      else { sh.pictures += 1; sh.pictureAt = Date.now(); }
      for (const s of this.dest.values()) if (s.shape === shape && s.pub?.state === 'live' && s.pub.sendVideo(body, timestamp, { config })) live += 1;
    } else if (kind === 'audio') {
      const body = audioBody({ data: bytes, config });
      if (config) this.audioConfig = body;
      for (const s of this.dest.values()) if (s.pub?.state === 'live' && s.pub.sendAudio(body, timestamp, { config })) live += 1;
    }
    return { live };
  }

  /** The pictures given for a shape, counted while a stream of it is live; the log is told the first minute and each that differs (B273). */
  countPictures(shape, sh, live) {
    for (const count of [this.minute, this.whole]) {
      if (live) count.look(shape, { frames: sh.pictures, fps: sh.fps, every: sh.governor.every, now: Date.now() });
      else count.rest(shape);
    }
    const seen = this.minute.of(shape);
    if (!seen || seen.seconds < COUNT_SECONDS) return;
    this.minute.again(shape);
    const share = seen.made / seen.asked;
    if (Math.abs(share - (this.shares.get(shape) ?? Infinity)) < SHARE_MOVED) return;
    this.shares.set(shape, share);
    this.note('pictures made', { shape, ...seen, dropped: this.droppedOf(shape) });
  }

  /** The pictures given up on the lines of a shape's streams, so far. */
  droppedOf(shape) {
    return [...this.dest.values()].reduce((n, s) => n + (s.shape === shape ? this.totals(s).dropped : 0), 0);
  }

  /**
   * How a stream's line does, for the window and for the note: 'stopped',
   * 'behind' or nothing. It is well again only after a few good looks, so the
   * words do not come and go (B196). Sound alone is too little to say that a
   * line cannot keep up, so while no pictures are given only 'stopped' is said
   * (B237).
   */
  seeLine(s, look, sh) {
    const bad = look.stoppedMs >= STOPPED_MS ? 'stopped' : !sh.without && (look.dropped || look.stalls || look.queued > 0.25) ? 'behind' : '';
    s.goodLooks = bad ? 0 : (s.goodLooks || 0) + 1;
    const line = bad || (s.goodLooks >= GOOD_LOOKS ? '' : s.line && 'behind');
    if (line === s.line) return;
    const was = s.line;
    s.line = line;
    // The start and the end of it, not every look at it. `dropped` is all of them so far, `lookDropped` this look's
    // own; `held` is the share of the look in which the line, not the pace, held things up (adapt.js goes by both).
    if (line === 'stopped' || !was || !line) this.note(line === 'stopped' ? 'line stopped' : line ? 'cannot keep up' : 'keeping up again', { ...this.about(s), kbps: sh.kbps, carriedKbps: look.carriedKbps, waitedMs: Math.round(look.queued * 2000), held: Math.round((look.held || 0) * 100) / 100, lookDropped: look.dropped });
  }

  /** A look at a line in trouble is kept by the second, the one that showed it and the good ones that end it too. */
  keepSeconds(s, look, was) {
    if (was || s.line) s.each.push(...(look.each || []));
    if (!s.line || s.each.length >= LINE_SECONDS) this.lineBySecond(s);
  }

  /** What a line in trouble let through in each second, in kb/s, with what was let go meanwhile: numbers only (S82). */
  lineBySecond(s) {
    const { dropped, droppedSound } = this.totals(s);
    if (s.each.length) this.note('line by the second', { id: s.id, carriedKbps: s.each, dropped: dropped - s.from.dropped, droppedSound: droppedSound - s.from.droppedSound });
    s.each = [];
    s.from = { dropped, droppedSound };
  }

  /** The picture's bitrate follows each shape's slowest stream (adapt.js), so a slow tall stream leaves wide alone. The sound is every stream's. */
  tick() {
    if (!this.running) return;
    const lines = [];
    const going = [];
    const soundKbps = this.sound.kbps;
    for (const [name, sh] of this.shapes) {
      const seen = [...this.dest.values()].filter((s) => s.shape === name && s.pub?.state === 'live').map((s) => [s, s.pub.look()]);
      const looks = seen.map(([, look]) => look);
      lines.push(...looks);
      if (looks.length) {
        const { every } = sh.governor;
        sh.kbps = sh.governor.tick(looks, Date.now(), { soundKbps, hold: this.sound.lowered });
        going.push(sh.governor);
        if (sh.governor.every !== every) this.note(sh.governor.every > every ? 'fewer pictures' : 'all pictures again', { shape: name, every: sh.governor.every, kbps: sh.kbps });
      }
      this.countPictures(name, sh, looks.length > 0);
      // A stream can be live with nothing to send: an encoder that stopped gives no pictures and says nothing here.
      if (!looks.length) sh.waiting = 0;
      else sh.waiting ||= Date.now();
      const without = Boolean(looks.length) && Date.now() - Math.max(sh.pictureAt, sh.waiting) >= NO_PICTURES_MS;
      if (without !== sh.without) { sh.without = without; if (looks.length) this.note(without ? 'no pictures given' : 'pictures given again', { shape: name, pictures: sh.pictures }); }
      // Last, so a note says the rate this look brought it to, and knows whether pictures go out (B237).
      for (const [s, look] of seen) {
        const was = s.line;
        this.seeLine(s, look, sh);
        this.keepSeconds(s, look, was);
      }
    }
    if (going.length && this.sound.tick(going) !== soundKbps) this.note(this.sound.kbps < soundKbps ? 'sound lowered' : 'sound raised', { kbps: this.sound.kbps });
    this.upload.look(lines, { lowered: [...this.shapes.values()].some((sh) => sh.governor.lowered) });
    this.tell();
  }

  /** The end: every stream closed, nothing tried again. `why` is for the note. */
  close(why = 'closed') {
    if (!this.running) return this.status();
    this.running = false;
    clearInterval(this.ticker);
    for (const shape of this.shapes.keys()) {
      const seen = this.whole.of(shape);
      if (seen) this.note('pictures in all', { shape, ...seen, dropped: this.droppedOf(shape) });
    }
    this.note('ended', { why, on: this.dest.size });
    for (const s of this.dest.values()) {
      this.lineBySecond(s);
      this.note('closed', this.about(s));
      s.stopped = true;
      clearTimeout(s.retry);
      s.pub?.close('stopped');
      s.state = 'ended';
    }
    const out = this.status();
    this.onChange(out);
    return out;
  }
}
