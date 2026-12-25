// Go Live's encoder: the program, as it is drawn, made into H.264 and AAC by
// the platform's own encoders (WebCodecs, on the graphics chip where it has
// one) and sent to the main process a piece at a time, where every
// destination is given the same bytes (main/live.js).
//
// One LiveEncoder makes one picture: the wide one, or the tall one when a tall
// stream is on (live-session.js runs one per shape in use). One LiveSound makes
// the sound both share.
//
// The picture is encoded at a constant bitrate with a key frame every two
// seconds, as YouTube, Facebook and Twitch ask. A frame that comes while the
// encoder is still busy is dropped and counted rather than queued, so the
// stream stays live instead of falling behind. The sound is the program's
// mix (the microphone and the computer's sound), read from its track.

import { t } from '@rutba/office-ui';
import { SoundClock } from './sound-clock.js';
import { within } from './within.js';

const KEY_EVERY_US = 2_000_000;
const AUDIO_KBPS = 128;
/** The sound's rates, the usual one first: the others are for a line too poor for the lowest picture (S82). Windows makes none under 96. */
const SOUND_RATES = [AUDIO_KBPS, 96, 64];
/** The longest an encoder is waited for at its end, before it is closed as it is (B235). */
const LAST_MS = 1500;

/** The H.264 profiles tried, the level each needs for its size and rate. */
function avcCandidates(width, height, fps) {
  const big = width * height > 1280 * 720;
  const fast = fps > 30;
  const level = big ? (fast ? '2a' : '28') : (fast ? '20' : '1f');
  return [`avc1.6400${level}`, `avc1.4d00${level}`, `avc1.4200${level}`, 'avc1.640028', 'avc1.4d0028', 'avc1.42e01f'];
}

/** The picture encoder this computer has for a live stream: { config, hardware } or null. */
export async function chooseLiveVideo({ width, height, fps, kbps }) {
  if (typeof VideoEncoder === 'undefined') return null;
  for (const codec of avcCandidates(width, height, fps)) {
    for (const accel of ['prefer-hardware', 'no-preference']) {
      const config = {
        codec, width, height, framerate: fps, bitrate: kbps * 1000, bitrateMode: 'constant',
        latencyMode: 'realtime', hardwareAcceleration: accel, avc: { format: 'avc' },
      };
      try {
        if ((await VideoEncoder.isConfigSupported(config))?.supported) return { config, hardware: accel === 'prefer-hardware' };
      } catch { /* not this one */ }
    }
  }
  return null;
}

const soundConfig = ({ sampleRate, channels, kbps }) => ({ codec: 'mp4a.40.2', sampleRate, numberOfChannels: channels, bitrate: kbps * 1000, aac: { format: 'aac' } });

/** The sound encoder: AAC, which RTMP's platforms take, with the rates it makes, or null. */
export async function chooseLiveAudio({ sampleRate = 48000, channels = 2 } = {}) {
  if (typeof AudioEncoder === 'undefined') return null;
  const makes = async (kbps) => {
    try {
      return Boolean((await AudioEncoder.isConfigSupported(soundConfig({ sampleRate, channels, kbps })))?.supported);
    } catch {
      return false;
    }
  };
  if (!(await makes(AUDIO_KBPS))) return null;
  const rates = [];
  for (const kbps of SOUND_RATES) if (await makes(kbps)) rates.push(kbps);
  return { config: soundConfig({ sampleRate, channels, kbps: AUDIO_KBPS }), rates };
}

/** What a computer that cannot make the full picture is offered instead. */
export const SMALLER = { size: 720, fps: 30 };

/**
 * Why this computer cannot stream, in words with what to do about it (S48), or
 * null when it can. Asked when a stream is added and at Try it first, and not
 * when the program opens. `smaller` says a smaller picture would work.
 * @param {{ width: number, height: number, fps: number, kbps: number }} video  the picture asked for
 * @param {{ kbps?: number, windows?: boolean, video?: typeof chooseLiveVideo, audio?: typeof chooseLiveAudio }} [o]  the smaller picture's bitrate; how each encoder is asked for
 * @returns {Promise<{ text: string, smaller: boolean }|null>}
 */
export async function whyNotLive({ width, height, fps, kbps }, { kbps: less = kbps, windows = /windows/i.test(globalThis.navigator?.userAgent || ''), video = chooseLiveVideo, audio = chooseLiveAudio } = {}) {
  if (!(await video({ width, height, fps, kbps }))) {
    const small = { width: Math.round((SMALLER.size * 16) / 9), height: SMALLER.size, fps: SMALLER.fps, kbps: less };
    if ((width > small.width || fps > small.fps) && (await video(small))) return { smaller: true, text: t('broadcast.live.computer-cannot-make-live') };
    return { smaller: false, text: windows
      ? t('broadcast.live.computer-cannot-make-h-264')
      : t('broadcast.live.computer-cannot-make-h-264-picture') };
  }
  if (await audio({})) return null;
  return { smaller: false, text: windows
    ? t('broadcast.live.computer-cannot-make-aac')
    : t('broadcast.live.computer-no-aac') };
}

/** The bytes of a configuration the encoder gave, or null when they are the same as those last sent. */
export function newConfig(last, description) {
  const bytes = description instanceof Uint8Array
    ? new Uint8Array(description)
    : ArrayBuffer.isView(description)
      ? new Uint8Array(description.buffer.slice(description.byteOffset, description.byteOffset + description.byteLength))
      : new Uint8Array(description);
  if (last && last.length === bytes.length && last.every((b, i) => b === bytes[i])) return null;
  return bytes;
}

export class LiveEncoder {
  /**
   * @param {{ shell, program, rig?, shape?, t0? }} o
   * `shape` is which picture this is; `t0` the broadcast's clock, shared by
   * every encoder. With `rig`, it also makes the sound (one encoder, one sound).
   */
  constructor({ shell, program, rig = null, shape = 'wide', t0 = null }) {
    this.shell = shell;
    this.program = program;
    this.rig = rig;
    this.shape = shape;
    this.video = null;
    this.reader = null;
    this.off = null;
    this.t0 = t0;
    this.lastKey = -Infinity;
    this.stats = { frames: 0, dropped: 0, bytes: 0, hardware: false };
    this.every = 1; // one picture in how many is made: more than one for a very poor line (S73)
    this.drawn = 0;
    this.running = false;
    this.sentVideoConfig = false;
    this.videoConfigSent = null;
  }

  send(piece) {
    this.stats.bytes += piece.data?.byteLength || 0;
    this.shell.live.send({ ...piece, shape: this.shape }).catch(() => {});
  }

  /** Check what this computer can encode, before anything connects: { video, audio } or a thrown sentence. */
  static async check({ width, height, fps, kbps }) {
    const video = await chooseLiveVideo({ width, height, fps, kbps });
    if (!video) throw new Error(t('broadcast.live.computer-cannot-make-h'));
    const audio = await chooseLiveAudio({});
    if (!audio) throw new Error(t('broadcast.live.computer-cannot-make'));
    return { video, audio };
  }

  /** Start encoding the program. `video` is from check(); answers once the first frame is asked for. */
  async start({ video }) {
    const canvas = this.program.canvas;
    this.running = true;
    if (this.t0 == null) this.t0 = performance.now();
    this.stats.hardware = video.hardware;

    this.video = new VideoEncoder({
      output: (chunk, meta) => {
        // The configuration first, and again whenever the encoder gives a different one (B6): set
        // again for a new bitrate, it may describe the picture anew, and frames read with the old
        // one would not decode. The streams joining later are given the newest.
        const description = meta?.decoderConfig?.description;
        const config = description ? newConfig(this.videoConfigSent, description) : null;
        if (config) {
          this.videoConfigSent = config;
          this.sentVideoConfig = true;
          this.send({ kind: 'video', timestamp: chunk.timestamp / 1000, data: config, config: true });
        }
        const data = new Uint8Array(chunk.byteLength);
        chunk.copyTo(data);
        this.send({ kind: 'video', timestamp: chunk.timestamp / 1000, data, key: chunk.type === 'key' });
      },
      error: (err) => this.failed(err),
    });
    this.config = { ...video.config, width: canvas.width, height: canvas.height };
    this.kbps = Math.round(this.config.bitrate / 1000);
    this.fps = this.config.framerate;
    this.video.configure(this.config);

    this.off = this.program.onFrame((cv) => {
      if (!this.running || this.video.state !== 'configured') return;
      this.drawn += 1;
      if (this.drawn % this.every) return; // left out on purpose, so not counted as dropped
      if (this.video.encodeQueueSize > 2) { this.stats.dropped += 1; return; }
      const ts = Math.round((performance.now() - this.t0) * 1000);
      const keyFrame = ts - this.lastKey >= KEY_EVERY_US;
      if (keyFrame) this.lastKey = ts;
      const frame = new VideoFrame(cv, { timestamp: ts });
      try {
        this.video.encode(frame, { keyFrame });
        this.stats.frames += 1;
      } finally {
        frame.close();
      }
    });

    if (this.rig) {
      this.sound = new LiveSound({ shell: this.shell, rig: this.rig, t0: this.t0 });
      this.sound.start();
    }
  }

  /** A stream has just joined and shows nothing until a key frame: the next frame is one. */
  askKey() {
    this.lastKey = -Infinity;
  }

  /**
   * The picture's bitrate, as the main process says the slowest line can
   * carry (@rutba/stream/adapt), and one picture in how many is made. The
   * encoder is set again, and the next frame is a key frame, so the platforms
   * pick the new rate up cleanly.
   */
  setBitrate(kbps, every = 1) {
    const next = Math.round(Number(kbps) || 0);
    if (!next || (next === this.kbps && every === this.every) || !this.video || this.video.state !== 'configured') return;
    this.kbps = next;
    this.every = every;
    this.config = { ...this.config, bitrate: next * 1000, framerate: this.fps / every };
    try {
      this.video.configure(this.config);
      this.lastKey = -Infinity;
    } catch (err) {
      this.failed(err);
    }
  }

  /** The encoder's error, kept and written down by the main process (B136): a stream it feeds stays live with no pictures. */
  failed(err) {
    this.error = err;
    this.send({ kind: 'fault', of: 'video', message: String(err?.message || err) });
  }

  /** Stop: the frames no longer taken, what is in the encoder let go. */
  async stop() {
    this.running = false;
    this.off?.();
    await this.sound?.stop();
    const enc = this.video;
    if (!enc || enc.state === 'closed') return;
    try { await within(enc.flush(), LAST_MS); } catch { /* closing */ }
    try { enc.close(); } catch { /* closed */ }
  }
}

/** The same sound under another stamp, in milliseconds. */
function soundAt(data, ms) {
  const { format, sampleRate, numberOfFrames, numberOfChannels } = data;
  const planes = format.endsWith('-planar') ? numberOfChannels : 1;
  const size = data.allocationSize({ planeIndex: 0 });
  const bytes = new Uint8Array(size * planes);
  for (let i = 0; i < planes; i++) data.copyTo(bytes.subarray(i * size, (i + 1) * size), { planeIndex: i });
  return new AudioData({ format, sampleRate, numberOfFrames, numberOfChannels, timestamp: Math.round(ms * 1000), data: bytes });
}

/** The program's sound, AAC, on the broadcast's clock: one, whichever pictures are going. */
export class LiveSound {
  /** @param {{ shell, rig, t0: number }} o */
  constructor({ shell, rig, t0 }) {
    this.shell = shell;
    this.rig = rig;
    this.t0 = t0;
    this.audio = null;
    this.reader = null;
    this.running = false;
    this.kbps = AUDIO_KBPS;
    this.configSent = null;
    this.emptied = false; // set again since the last piece went in
    this.stats = { audioFrames: 0, bytes: 0 };
  }

  send(piece) {
    this.stats.bytes += piece.data?.byteLength || 0;
    this.shell.live.send(piece).catch(() => {});
  }

  /** Read the program's track and encode it, until stopped. */
  async start() {
    this.running = true;
    // A copy of the window's one output: stopping it at the end leaves the output for the next broadcast and recording.
    const track = this.rig.mix(['mic', 'system'])?.clone() || this.rig.silence();
    if (!track || typeof MediaStreamTrackProcessor === 'undefined') return;
    this.soundTrack = track;
    // A second of pieces kept (10 ms each): a window held up for less than that loses no sound.
    const processor = new MediaStreamTrackProcessor({ track, maxBufferSize: 100 });
    this.reader = processor.readable.getReader();
    this.clock = new SoundClock();
    for (;;) {
      let got;
      const asked = performance.now();
      try {
        got = await this.reader.read();
      } catch {
        break;
      }
      if (got.done || !this.running) { got.value?.close(); break; }
      const data = got.value;
      if (!this.audio) {
        this.audio = new AudioEncoder({
          output: (chunk, meta) => {
            const description = meta?.decoderConfig?.description;
            // Sent again only when the encoder describes the sound anew, as for the picture.
            const config = description ? newConfig(this.configSent, description) : null;
            if (config) {
              this.send({ kind: 'audio', timestamp: this.configSent ? this.clock.time(chunk.timestamp / 1000) : 0, data: config, config: true });
              this.configSent = config;
            }
            const bytes = new Uint8Array(chunk.byteLength);
            chunk.copyTo(bytes);
            this.send({ kind: 'audio', timestamp: this.clock.time(chunk.timestamp / 1000), data: bytes });
          },
          error: (err) => this.failed(err),
        });
        this.shape = { sampleRate: data.sampleRate, channels: Math.min(2, data.numberOfChannels) };
        this.audio.configure(soundConfig({ ...this.shape, kbps: this.kbps }));
      }
      const now = performance.now();
      for (const piece of this.clock.begin({ data, stamp: data.timestamp / 1000, length: (data.numberOfFrames * 1000) / data.sampleRate, now: now - this.t0 }, now - asked)) {
        try {
          if (this.audio.state === 'configured') this.encode(piece);
        } finally {
          piece.data.close();
        }
      }
    }
    for (const piece of this.clock.held.splice(0)) piece.data.close();
  }

  /**
   * One piece into the encoder. Emptied, the encoder takes up its count at the
   * next piece's stamp, and sound lost before that would be added a second
   * time by the clock: so that one piece is given under the count.
   */
  encode(piece) {
    const again = this.emptied ? soundAt(piece.data, this.clock.counted) : null;
    this.emptied = false;
    this.clock.piece(piece);
    this.audio.encode(again || piece.data);
    again?.close();
    this.stats.audioFrames += 1;
  }

  /** The sound's bitrate, as the main process says (S82): lowered last and put back first. */
  setBitrate(kbps) {
    const next = Math.round(Number(kbps) || 0);
    if (!next || next === this.kbps) return;
    this.kbps = next;
    if (this.audio?.state !== 'configured') return; // not started yet: it starts at this rate
    try {
      // Emptied first: set again with sound still in it, the encoder leaves 60 to 100 ms out. The two
      // are done in the order asked, so nothing waits here.
      this.audio.flush().catch(() => {}); // a fault is told by the encoder's own error
      this.audio.configure(soundConfig({ ...this.shape, kbps: next }));
      this.emptied = true;
    } catch (err) {
      this.failed(err);
    }
  }

  failed(err) {
    this.error = err;
    this.send({ kind: 'fault', of: 'audio', message: String(err?.message || err) });
  }

  async stop() {
    this.running = false;
    // The track first: nothing more is heard from here, whatever the rest does.
    try { this.soundTrack?.stop(); } catch { /* ended */ }
    try { await within(this.reader?.cancel(), LAST_MS); } catch { /* done */ }
    const enc = this.audio;
    if (!enc || enc.state === 'closed') return;
    try { await within(enc.flush(), LAST_MS); } catch { /* closing */ }
    try { enc.close(); } catch { /* closed */ }
  }
}

export { AUDIO_KBPS };
