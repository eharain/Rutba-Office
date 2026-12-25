// A video encoded as fast as it can be painted, into an MP4 of our own.
//
// The caller paints each frame (a canvas, or anything a VideoFrame can be
// made from) and hands over the sound already mixed (an AudioBuffer).
// WebCodecs' VideoEncoder and AudioEncoder encode them, on the graphics
// hardware where the machine has an encoder there, and Mp4Writer writes the
// file through the caller's sink as the samples come. Nothing here plays in
// real time: a minute of video takes as long as its frames take to paint
// and encode, which on a laptop is a fraction of a minute.
//
// Codecs, in order: H.264 (High, then Main, then Baseline, at the level the
// size and rate need), then VP9 in MP4 where H.264 is missing; AAC, then
// Opus. Where none of them is there, `exportSupport` says so and the caller
// records in real time instead (MediaRecorder).

import { Mp4Writer } from './mp4-write.js';

/** The H.264 level, as two hex digits, that a size and rate need. */
export function avcLevel(width, height, fps) {
  const mbs = Math.ceil(width / 16) * Math.ceil(height / 16);
  const rate = mbs * fps;
  // [level, max macroblocks a frame, max macroblocks a second]
  const LEVELS = [[0x1f, 3600, 108000], [0x20, 5120, 216000], [0x28, 8192, 245760], [0x2a, 8704, 522240], [0x32, 22080, 589824], [0x33, 36864, 983040], [0x34, 36864, 2073600]];
  for (const [level, frame, second] of LEVELS) if (mbs <= frame && rate <= second) return level.toString(16).padStart(2, '0');
  return '3c';
}

/** The picture codecs to try for a size and rate, best first. */
export function videoCandidates(width, height, fps) {
  const level = avcLevel(width, height, fps);
  return [`avc1.6400${level}`, `avc1.4d00${level}`, `avc1.4200${level}`, 'vp09.00.40.08'];
}

/** A copy of a description, whatever kind of buffer the encoder gave. */
const bytesOf = (d) => (d == null ? null : ArrayBuffer.isView(d) ? new Uint8Array(d.buffer.slice(d.byteOffset, d.byteOffset + d.byteLength)) : new Uint8Array(d.slice(0)));

const even = (n) => Math.max(2, Math.round(n / 2) * 2);

/**
 * The picture encoder this machine has for a size and rate:
 * { config, codec, hardware } or null. Hardware is asked for first.
 */
export async function chooseVideo({ width, height, fps = 30, bitrate = 8e6, hardware = true, Encoder = globalThis.VideoEncoder, askMs = ASK_MS } = {}) {
  if (typeof Encoder === 'undefined' || !Encoder) return null;
  const w = even(width);
  const h = even(height);
  for (const codec of videoCandidates(w, h, fps)) {
    // Without the hardware it is the processor's encoder, asked for by name: 'no-preference' may hand back the graphics one that just stalled.
    for (const accel of hardware ? ['prefer-hardware', 'no-preference'] : ['prefer-software', 'no-preference']) {
      const config = {
        codec, width: w, height: h, bitrate: Math.round(bitrate), framerate: fps,
        hardwareAcceleration: accel, latencyMode: 'quality', bitrateMode: 'variable',
        ...(codec.startsWith('avc1') ? { avc: { format: 'avc' } } : {}),
      };
      try {
        const res = await withDeadline(Encoder.isConfigSupported(config), askMs, 'video encoder check');
        if (res?.supported) return { config, codec, hardware: accel === 'prefer-hardware' };
      } catch (err) {
        // A machine that does not answer is not asked again for every other choice.
        if (err?.stalled) throw err;
      }
    }
  }
  return null;
}

/** The sound encoder this machine has: { config, codec } or null. AAC first. */
export async function chooseAudio({ sampleRate = 48000, channels = 2, bitrate = 128000, Encoder = globalThis.AudioEncoder, askMs = ASK_MS } = {}) {
  if (typeof Encoder === 'undefined' || !Encoder) return null;
  for (const codec of ['mp4a.40.2', 'opus']) {
    const config = { codec, sampleRate: codec === 'opus' ? 48000 : sampleRate, numberOfChannels: channels, bitrate: Math.round(bitrate) };
    try {
      const res = await withDeadline(Encoder.isConfigSupported(config), askMs, 'sound encoder check');
      if (res?.supported) return { config, codec };
    } catch (err) {
      if (err?.stalled) throw err;
    }
  }
  return null;
}

/** What an export can be here: { video, audio, label } or null when there is no picture encoder. */
export async function exportSupport({ width = 1920, height = 1080, fps = 30, withAudio = true } = {}) {
  const video = await chooseVideo({ width, height, fps });
  if (!video) return null;
  const audio = withAudio ? await chooseAudio({}) : null;
  return { video, audio, videoName: video.codec.startsWith('avc1') ? 'H.264' : 'VP9', audioName: audio ? (audio.codec === 'opus' ? 'Opus' : 'AAC') : null };
}

/** Encode a mixed sound whole: [{ data, timestamp, duration }] in microseconds, and the decoder's description. */
export async function encodeSound(buffer, { config, signal, Encoder = globalThis.AudioEncoder, Data = globalThis.AudioData, stallMs = STALL_MS, now = () => Date.now() } = {}) {
  const chunks = [];
  let description = null;
  let failed = null;
  // The sound encoder has the picture's deadline: owed audio and nothing for
  // `stallMs`, in its queue or its flush, is a stall, not a wait for ever.
  let lastOut = now();
  const stalled = () => now() - lastOut > stallMs;
  const enc = new Encoder({
    output: (chunk, meta) => {
      lastOut = now();
      const data = new Uint8Array(chunk.byteLength);
      chunk.copyTo(data);
      chunks.push({ data, timestamp: chunk.timestamp, duration: chunk.duration || 0 });
      if (meta?.decoderConfig?.description && !description) description = bytesOf(meta.decoderConfig.description);
    },
    error: (err) => { failed = err || new Error('the sound encoder stopped'); },
  });
  enc.configure(config);
  const rate = buffer.sampleRate;
  const channels = Math.min(config.numberOfChannels, buffer.numberOfChannels) || 1;
  const planes = [];
  for (let c = 0; c < config.numberOfChannels; c++) planes.push(buffer.getChannelData(Math.min(c, channels - 1)));
  const per = 1024 * 8;
  for (let at = 0; at < buffer.length; at += per) {
    if (signal?.aborted) break;
    if (failed) break;
    const n = Math.min(per, buffer.length - at);
    const data = new Float32Array(n * planes.length);
    planes.forEach((p, c) => data.set(p.subarray(at, at + n), c * n));
    const ad = new Data({ format: 'f32-planar', sampleRate: rate, numberOfFrames: n, numberOfChannels: planes.length, timestamp: Math.round((at * 1e6) / rate), data });
    if (enc.encodeQueueSize === 0) lastOut = now();
    enc.encode(ad);
    ad.close();
    while (enc.encodeQueueSize > 16 && !signal?.aborted && !failed) {
      await new Promise((r) => setTimeout(r, 1));
      // Still owed after the wait: a timer that came late is not a stall.
      if (enc.encodeQueueSize > 16 && stalled()) { failed = stalledError('sound encoder', now() - lastOut); break; }
    }
  }
  if (!failed && !signal?.aborted) {
    let flushed = false;
    const flushing = enc.flush().then(() => { flushed = true; }, (err) => { failed = failed || err; flushed = true; });
    while (!flushed && !failed && !signal?.aborted) {
      await Promise.race([flushing, new Promise((r) => setTimeout(r, 50))]);
      if (!flushed && stalled()) failed = stalledError('sound encoder', now() - lastOut);
    }
  }
  try { enc.close(); } catch { /* closed */ }
  if (signal?.aborted) throw new DOMException('Export cancelled', 'AbortError');
  if (failed) throw failed;
  return { chunks, description };
}

/** How long an encoder may send nothing while frames are owed before it is taken to have stalled. */
export const STALL_MS = 15000;
/** How long without a chunk before the person is told the encoder is waiting. */
export const STALL_NOTICE_MS = 3000;

/** How long the machine may take to say whether it has an encoder or decoder before it is taken to have stalled. */
export const ASK_MS = 20000;
/** The sound's whole encode may take this, and a second more for each second of sound. */
export const SOUND_MS = 60000;

/**
 * `work` (a promise), or a StalledError naming `what` once `ms` has passed
 * with no answer (B85: a step before the first frame that never ended left
 * the export at "Starting the encoder" with nothing said). The work is not
 * stopped, only no longer waited on.
 */
export function withDeadline(work, ms, what, { setTimer = setTimeout, clearTimer = clearTimeout } = {}) {
  let timer = null;
  const late = new Promise((_, reject) => { timer = setTimer(() => reject(stalledError(what, ms)), ms); });
  return Promise.race([Promise.resolve(work), late]).finally(() => clearTimer(timer));
}

/**
 * How often a long export makes a finished part, in seconds (S30): the
 * encoder is emptied and the file's place marked, so a stall or a stop
 * after it goes on from there and does not start the film again.
 */
export const PART_SECONDS = 10;

/**
 * How far apart a finished film's whole pictures (key frames) stand, in
 * seconds. Each costs many times a frame made from the one before it: five
 * seconds between them and not two made a 1080p film of small text 11%
 * smaller and a still slide 32% to 50% smaller, its likeness to what was
 * drawn at worst 1 dB lower (S93). Divides PART_SECONDS, so parts stay ten seconds.
 * A longer gap makes every seek decode more frames, so it stops here, and a
 * working copy scrubbed on the timeline keeps encodeMovie's two seconds.
 */
export const FILM_KEY_SECONDS = 5;

/** A part made before that this encoder cannot go on from: a different encoder writes a different stream. */
export function notSameError(why) {
  const err = new Error(`the part made before cannot be gone on from: ${why}`);
  err.name = 'NotSameError';
  err.code = 'NOT_SAME_ENCODER';
  return err;
}

const sameBytes = (a, b) => {
  if (a == null || b == null) return a == null && b == null;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
};

/** An encoder that stopped sending frames without saying why. */
export function stalledError(what, ms) {
  const err = new Error(`the ${what} sent nothing for ${Math.round(ms / 1000)} seconds`);
  err.name = 'StalledError';
  err.stalled = true;
  // Which one: a retry on the processor helps the graphics encoder and decoder, not the sound encoder.
  err.what = what;
  return err;
}

/**
 * Paint, encode and write a movie.
 *
 * `paint(index, seconds)` answers the frame to encode (it may be async);
 * `sound` is the mixed AudioBuffer or null; `sink` takes the file (see
 * Mp4Writer). `hardware: false` keeps to the software encoder (a retry after
 * the hardware one failed). Answers { size, duration, frames, seconds (how
 * long it took), video: { codec, hardware }, audio: { codec } | null,
 * resumedFrom (seconds) | null }.
 *
 * Parts (S30): with `partSeconds`, every so many seconds of film, on a key
 * frame, the encoder is emptied and `onPart(part)` is given where the file
 * stands. `resume: part` goes on from such a part: `sink` is the same file
 * cut back to `part.size`, the sound already encoded is used again, and
 * the frames before it are not painted again. An encoder whose stream is
 * not the part's (another codec, or another description: the processor's
 * after the graphics card's) throws a NOT_SAME_ENCODER error before
 * anything is written, and the file is as it was.
 */
export async function encodeMovie({
  sink, width, height, fps = 30, duration, bitrate = 8e6, audioBitrate = 128000,
  paint, sound = null, onProgress, onStall = null, onStep = null, signal, hardware = true, keySeconds = 2,
  partSeconds = 0, onPart = null, resume = null,
  stallMs = STALL_MS, noticeMs = STALL_NOTICE_MS, askMs = ASK_MS, soundMs = SOUND_MS,
  VideoEncoderCtor = globalThis.VideoEncoder, VideoFrameCtor = globalThis.VideoFrame,
  AudioEncoderCtor = globalThis.AudioEncoder, AudioDataCtor = globalThis.AudioData,
  now = () => (globalThis.performance ? performance.now() : Date.now()),
}) {
  const started = now();
  const w = even(width);
  const h = even(height);
  // Each step before the first frame is said as it starts (B85: all of it
  // showed as "Starting the encoder", whichever step it was held at).
  onStep?.('encoder');
  const video = await chooseVideo({ width: w, height: h, fps, bitrate, hardware, Encoder: VideoEncoderCtor, askMs });
  if (!video) {
    const err = new Error('This computer has no video encoder for MP4.');
    err.code = 'NO_ENCODER';
    throw err;
  }
  const frames = Math.max(1, Math.round(duration * fps));
  const resumed = resume && resume.writer && !resume.writer.finished ? resume : null;
  if (resumed) {
    if (resumed.codec !== video.codec) throw notSameError(`it was made with ${resumed.codec}, this encoder writes ${video.codec}`);
    if (resumed.width !== w || resumed.height !== h || resumed.fps !== fps || resumed.frames !== frames) throw notSameError('the film is not the same size or length');
  }
  let audio = null;
  let sounds = null;
  if (resumed) {
    // The sound was encoded whole before the first part: used again as it was.
    audio = resumed.audio;
    sounds = resumed.sounds;
  } else if (sound) {
    onStep?.('sound-encode');
    audio = await chooseAudio({ sampleRate: sound.sampleRate, channels: Math.min(2, sound.numberOfChannels), bitrate: audioBitrate, Encoder: AudioEncoderCtor, askMs });
    // The sound encoder watches its own queue; the whole of it has a deadline too, by the film's length.
    if (audio) sounds = await withDeadline(encodeSound(sound, { config: audio.config, signal, Encoder: AudioEncoderCtor, Data: AudioDataCtor }), soundMs + Math.round(sound.duration || 0) * 1000, 'sound encoder');
  }

  const writer = resumed ? resumed.writer : new Mp4Writer({
    sink,
    video: { codec: video.codec, width: w, height: h },
    audio: audio ? { codec: audio.codec, sampleRate: audio.config.sampleRate, channels: audio.config.numberOfChannels, bitrate: audio.config.bitrate, description: sounds.description } : null,
  });
  onStep?.('file');
  if (resumed) writer.rewind(resumed.mark, sink);
  else await withDeadline(writer.start(), askMs, 'file being written');
  onStep?.('frames');

  const pending = [];
  let failed = null;
  let wake = null;
  const poke = () => { const w2 = wake; wake = null; w2?.(); };
  // The watchdog (review of 11 Nov): a graphics encoder that stops sending
  // chunks without calling `error` left this loop, and flush, waiting for
  // ever. The last chunk's time is kept; owed frames and nothing for
  // `stallMs` is a stall, which the caller answers by starting again on the
  // processor's encoder. `onStall(seconds)` says it is waiting, and null once
  // it is not.
  //
  // The quiet is counted only while the encoder owes chunks, from the later
  // of its last chunk and the frame that began the debt, and leaves out the
  // time spent here painting and writing (review of 11 Nov): a first paint
  // of a deep seek, or a disk that took its time, is not the encoder's stall.
  let lastOut = now();
  let excused = 0;
  let sent = 0;
  let came = 0;
  let noticed = false;
  const own = async (work) => {
    const t = now();
    try { return await work(); } finally { excused += now() - t; }
  };
  const watch = ({ flushing = false } = {}) => {
    // Cancel is heard while the encoder is waited on too, not only between frames.
    if (signal?.aborted) throw new DOMException('Export cancelled', 'AbortError');
    // A flush still open is owed as well, even with every chunk in.
    if (came >= sent && !flushing) return;
    const quiet = now() - lastOut - excused;
    if (quiet > stallMs) throw stalledError(hardware ? 'graphics encoder' : 'encoder', quiet);
    // Said once a second, not once a turn of the loop: the box is drawn again each time.
    if (quiet > noticeMs && Math.floor(quiet / 1000) !== noticed) { noticed = Math.floor(quiet / 1000); onStall?.(noticed); }
  };
  const enc = new VideoEncoderCtor({
    output: (chunk, meta) => {
      came++;
      lastOut = now();
      excused = 0;
      if (noticed !== false) { noticed = false; onStall?.(null); }
      if (meta?.decoderConfig) {
        const description = meta.decoderConfig.description ? bytesOf(meta.decoderConfig.description) : null;
        // Going on from a part: only a stream the part's decoder reads too, else nothing of it is written.
        if (resumed && !sameBytes(description, writer.track('video').description)) {
          failed = failed || notSameError('this encoder describes its stream differently');
          poke();
          return;
        }
        writer.configure('video', { description, colour: meta.decoderConfig.colorSpace || null });
      }
      if (failed?.code === 'NOT_SAME_ENCODER') return;
      const data = new Uint8Array(chunk.byteLength);
      chunk.copyTo(data);
      pending.push({ data, timestamp: chunk.timestamp, duration: chunk.duration || 0, key: chunk.type === 'key' });
      poke();
    },
    error: (err) => { failed = err || new Error('the video encoder stopped'); poke(); },
  });
  enc.addEventListener?.('dequeue', poke);
  enc.configure(video.config);

  let soundAt = resumed ? resumed.soundAt : 0;
  const writeSoundTo = async (us) => {
    if (!sounds) return;
    while (soundAt < sounds.chunks.length && sounds.chunks[soundAt].timestamp <= us) {
      await writer.add('audio', { ...sounds.chunks[soundAt], key: true });
      soundAt++;
    }
  };
  // Sound and picture interleaved in half seconds: when the sound falls
  // behind the picture, the next half second of it goes in at once.
  const drain = async () => {
    while (pending.length) {
      const c = pending.shift();
      if (sounds && soundAt < sounds.chunks.length && sounds.chunks[soundAt].timestamp <= c.timestamp) await writeSoundTo(c.timestamp + 500000);
      await writer.add('video', c);
    }
  };

  const frameUs = 1e6 / fps;
  const keyEvery = Math.max(1, Math.round(keySeconds * fps));
  // A part ends on a key frame, so the next part starts on one: none of its frames needs one before it.
  const partEvery = partSeconds > 0 ? keyEvery * Math.max(1, Math.round(partSeconds / keySeconds)) : 0;
  const start = resumed ? resumed.frame : 0;
  // The flush has the same deadline as the frames: chunks still coming keep it alive, nothing for `stallMs` ends it.
  const flushAll = async () => {
    let flushed = false;
    if (came >= sent) { lastOut = now(); excused = 0; }
    const flushing = enc.flush().then(() => { flushed = true; }, (err) => { failed = failed || err; flushed = true; });
    while (!flushed && !failed) {
      await Promise.race([flushing, new Promise((r) => setTimeout(r, 50))]);
      if (!flushed) watch({ flushing: true });
    }
    if (failed) throw failed;
  };
  // Where the time went, in milliseconds: painting (the caller's decoding
  // included), handing frames to the encoder, writing, and waiting on it.
  const spent = { setup: now() - started, paint: 0, encode: 0, write: 0, wait: 0 };
  try {
    if (resumed) onProgress?.(start / frames);
    for (let i = start; i < frames; i++) {
      if (signal?.aborted) throw new DOMException('Export cancelled', 'AbortError');
      if (failed) throw failed;
      if (partEvery && i > start && i % partEvery === 0) {
        // A part finished: every frame before this one in the file, and where it stands marked.
        const t0 = now();
        await flushAll();
        await own(drain);
        const mark = await own(() => writer.mark());
        await onPart?.({ writer, mark, frame: i, soundAt, sounds, audio, codec: video.codec, hardware: video.hardware, width: w, height: h, fps, frames, size: mark.position, seconds: i / fps });
        spent.write += now() - t0;
      }
      let t = now();
      const source = await own(() => paint(i, i / fps));
      spent.paint += now() - t;
      t = now();
      const frame = new VideoFrameCtor(source, { timestamp: Math.round(i * frameUs), duration: Math.round(frameUs) });
      // A debt begun now is counted from now.
      if (came >= sent) { lastOut = now(); excused = 0; }
      try {
        enc.encode(frame, { keyFrame: i % keyEvery === 0 });
        sent++;
      } finally {
        frame.close();
      }
      spent.encode += now() - t;
      t = now();
      await own(drain);
      spent.write += now() - t;
      t = now();
      // Ten frames in hand keep a graphics encoder busy: three left it waiting (74 frames a second at 1080p here, against 100 to 107 with eight to sixteen).
      while (enc.encodeQueueSize > 10 && !failed) {
        await new Promise((r) => { wake = r; setTimeout(poke, 20); });
        await own(drain);
        if (enc.encodeQueueSize > 0) watch();
      }
      // An encoder that takes frames and sends nothing is heard each frame, not only once its queue backs up.
      watch();
      spent.wait += now() - t;
      onProgress?.((i + 1) / frames);
    }
    await flushAll();
    onStep?.('finish');
    await drain();
    await writeSoundTo(Infinity);
    const out = await writer.finish();
    const total = now() - started;
    const ms = Object.fromEntries(Object.entries(spent).map(([k, v]) => [k, Math.round(v)]));
    ms.finish = Math.round(total - Object.values(spent).reduce((a, b) => a + b, 0));
    return { size: out.size, duration: out.duration, frames, seconds: total / 1000, spent: ms, video: { codec: video.codec, hardware: video.hardware }, audio: audio ? { codec: audio.codec } : null, resumedFrom: resumed ? start / fps : null };
  } finally {
    try { enc.close(); } catch { /* closed */ }
  }
}
