// Export: the project written as a video file, with its sound.
//
// Where this machine has a WebCodecs encoder (H.264, or VP9 where H.264 is
// missing), the export is our own: each frame is painted by the engine as
// soon as the encoder will take it, every clip's frame decoded from its file
// for that instant (@rutba/media/frames), the sound mixed offline, and the
// samples written into an MP4 of our own making (@rutba/media/mp4-write)
// streamed to a scratch file, moved to where it was asked to go when it is
// done. It runs as fast as the machine paints and encodes, on the graphics
// hardware where there is an encoder there, and says how fast.
//
// Where there is none, the engine's renderVideo plays the plan in real time
// into a canvas stream and a MediaRecorder, as before: MP4 where the machine
// records it, WebM otherwise, taking as long as the project runs.
//
// Our own export is made in parts of ten seconds (S30). One that stalls or
// is stopped keeps its scratch file and where its last finished part ends,
// for as long as Rutba Office runs: the next go with the same project and
// the same choices cuts the file back to that part and goes on from there.
// A graphics encoder that stalls is given one more go from the part before
// the processor's encoder is tried, which writes another stream and so
// starts from the beginning.

import React, { useEffect, useMemo, useState } from 'react';
import { Button, Dialog, Field, Input, Select, Progress, t, tn } from '@rutba/office-ui';
import { timecode } from '@rutba/media/timeline';
import { chooseVideo, chooseAudio, encodeMovie, FILM_KEY_SECONDS, PART_SECONDS } from '@rutba/media/export';
import { FrameReader } from '@rutba/media/frames';
import { buildPlan, paintFrame, renderVideo, soundLayers, clipFromSoundLayer, pickMimeType, extensionFor, loadVideo, releaseVideos, videoTimesAt, mixAudioOffline } from '@rutba/studio/host';
import { planPatches, projectMedia, projectDuration, cutToRange, chaptersText } from '@rutba/studio/project';
import { pictureOrAbort, readFrame } from '../../recording/has-picture.js';
import { runStep, soundLevels, figuresPath, filmFigures } from './export-steps.js';
import { exportKey, unfinishedExport, forgetUnfinished, passFromParts } from './export-parts.js';
import { frontOf, onlyInFront, whileInFront } from './front.js';
import { online } from '../../place.js';
import { fileLimit } from './online.js';
import { cutsOf, startingCuts, soundChoices, docForCut, MAX_CUTS, SHORT_SECONDS } from './cuts.js';
import { familiesIn, loadFamilies } from './fonts.js';
import { EXPORT_PRESETS, FIT_SIZES, MEGABYTE, bitrateWords, encodeToFit, fitPlan, megabytes, parseMegabytes, presetById, presetFrame, presetBytes, presetWarnings, presetDoc, projectFrame } from '@rutba/studio/presets';

/** Each destination by name, as the Export box's cards show them. */
export const PRESET_NAMES = () => ({
  project: t('video.export.this-projects'),
  youtube: t('video.export.you-tube'),
  compact: t('common.compact'),
  small: t('common.small'),
  'social-wide': t('video.export.social-wide'),
  'social-square': t('video.export.social-square'),
  vertical: t('common.vertical'),
  email: t('common.email'),
});

/** Where each destination goes, the card's tip. */
export const PRESET_TIPS = () => ({
  project: t('video.export.project'),
  youtube: t('video.export.tube-16-9'),
  compact: t('video.export.compact-1080p-about'),
  small: t('video.export.small-720p-about'),
  'social-wide': t('video.export.linked-x-16'),
  'social-square': t('video.export.linked-x-square'),
  vertical: t('video.export.reels-shorts-tik'),
  email: t('video.export.email-small-mp4'),
});

/** A short word for a destination, put after the project's name in the file's. */
export const PRESET_TAGS = () => ({
  youtube: t('video.export.you-tube'),
  compact: t('common.compact'),
  small: t('common.small'),
  'social-wide': t('video.export.linked-x'),
  'social-square': t('common.square'),
  vertical: t('common.vertical'),
  email: t('common.email'),
});

/** What MediaRecorder writes here, when there is no encoder of our own: { mime, ext, label, fast: false }. */
function recorderFormat() {
  const mime = pickMimeType(true);
  if (!mime) return null;
  const ext = extensionFor(mime);
  return { mime, ext, fast: false, label: ext === 'mp4' ? t('video.export.mp4-video-h') : t('video.export.web-m-video') };
}

let known;
let asking = null;

/**
 * What this machine will write: { mime, ext, label, fast } or null. Asked of
 * the encoders once (they answer asynchronously); `knownFormat` gives the
 * answer once there is one.
 */
export function exportFormat() {
  if (!asking) {
    asking = (async () => {
      const video = await chooseVideo({ width: 1920, height: 1080, fps: 30 }).catch(() => null);
      if (!video) return recorderFormat();
      const audio = await chooseAudio({}).catch(() => null);
      const v = video.codec.startsWith('avc1') ? 'H.264' : 'VP9';
      const a = audio ? (audio.codec === 'opus' ? 'Opus' : 'AAC') : null;
      return {
        mime: 'video/mp4',
        ext: 'mp4',
        fast: true,
        hardware: video.hardware,
        label: a ? t('video.export.mp4-video-video-audio', { video: v, audio: a }) : t('video.export.mp4-video-video', { video: v }),
      };
    })().then((f) => { known = f; return f; }, () => { known = recorderFormat(); return known; });
  }
  return asking;
}

/** The format already found, or undefined while the encoders are still being asked. */
export const knownFormat = () => known;

/** A clip's frames by seeking a <video>: for a file the decoder will not take. */
export class SeekFrames {
  constructor(entry) {
    this.entry = entry;
    this.width = entry.width;
    this.height = entry.height;
  }

  async frameAt(t) {
    const el = this.entry.el;
    const want = Math.max(0, Math.min(t, (el.duration || t) - 0.001));
    if (!this.ready || Math.abs(el.currentTime - want) > 0.0005) {
      await new Promise((resolve) => {
        const done = () => { el.removeEventListener('seeked', done); clearTimeout(timer); resolve(); };
        const timer = setTimeout(done, 3000);
        el.addEventListener('seeked', done);
        try { el.currentTime = want; } catch { done(); }
      });
      this.ready = true;
    }
    return el;
  }

  close() {
    releaseVideos([this.entry]);
  }
}

/** The project's stretch, laid out for where it is going, and what it needs loaded. */
async function prepare(doc, media, { range, preset, relayout, fit, onStep = null }) {
  const source = presetDoc(range ? cutToRange(doc, range.in, range.out) : doc, preset, { relayout, fit });
  const want = projectMedia(source);
  const assets = {};
  await runStep('images', async () => {
    for (const url of want.images) {
      const entry = media.images.get(url) || (await media.image(url).catch(() => null));
      if (entry) assets[url] = entry;
    }
  }, { onStep });
  return { source, want, assets };
}

async function soundClips(plan, media, onStep = null) {
  const clips = [];
  const layers = soundLayers(plan);
  for (const [i, layer] of layers.entries()) {
    const buffer = await runStep('sound', () => media.sound(layer.url).catch(() => null), { onStep, detail: { at: i + 1, of: layers.length } });
    if (buffer) clips.push(clipFromSoundLayer(layer, buffer, plan, { volume: 1, fadeIn: 0, fadeOut: 0 }));
  }
  return clips;
}

/**
 * Our own export: painted, encoded and written as an MP4 to `target`
 * through the shell, faster than the project plays. With `fit` (what
 * fitPlan answered) the file written is read back and, if it is over the
 * limit, encoded again lower, `onAgain` saying so first; the sources are
 * read again from their start, so the second pass costs one more encode and
 * no more. Answers { size, duration, seconds, frames, video: { codec,
 * hardware }, audio, fallbacks, fit }.
 */
/**
 * Every video source opened to be read frame by frame (the decoder, or a
 * <video> sought where the decoder will not take the file): { readers,
 * videos, fallbacks }, filled in as the engine's plan wants them.
 */
async function openReaders(want, media, { hardware = true, onStep = null, readers, videos, front = null }) {
  let fallbacks = 0;
  const bytesByUrl = new Map();
  for (const [i, { key, url }] of want.videos.entries()) {
    try {
      const reader = await runStep('sources', async () => {
        if (!bytesByUrl.has(url)) bytesByUrl.set(url, new Uint8Array(await (await media.blob(url)).arrayBuffer()));
        const read = await FrameReader.open(bytesByUrl.get(url), { hardware, ...(front ? { now: front.now } : {}) });
        if (read) return read;
        fallbacks++;
        return new SeekFrames(await loadVideo(key));
      }, { onStep, detail: { at: i + 1, of: want.videos.length } });
      readers[key] = reader;
      videos[key] = { frame: null, width: reader.width, height: reader.height, url };
    } catch (err) {
      // A machine that stopped answering is a stall, said as one; a source that will not load is a clip that draws nothing.
      if (err?.stalled) throw err;
    }
  }
  return fallbacks;
}

/** Each source's frame for the instant `at`, set on its entry for the engine to draw. */
async function framesAt(plan, readers, videos, at) {
  const times = videoTimesAt(plan, at);
  for (const [key, entry] of Object.entries(videos)) {
    const s = times.get(key);
    entry.frame = s === undefined ? null : await readers[key].frameAt(s);
  }
}

function closeReaders(readers) {
  for (const r of Object.values(readers)) {
    try { r.close(); } catch { /* already closed */ }
  }
}

/** The mixed sound's channels, for its figures (export-steps.js soundLevels). */
const channelsOf = (buffer) => Array.from({ length: buffer.numberOfChannels }, (_, c) => buffer.getChannelData(c));

/**
 * Stills of the project, each the frame the film shows at a time (S15, S39):
 * painted as Export paints it, for the same destination, and written as a
 * PNG or a JPEG. `files` gives each time its file. Answers [{ at, file,
 * size }], in the order asked.
 */
export async function renderStills(doc, media, shell, { stills, quality = 'high', range = null, preset = 'project', relayout = null, onStep = null }) {
  const { source, want, assets } = await prepare(doc, media, { range, preset, relayout, onStep });
  const readers = {};
  const videos = {};
  try {
    await openReaders(want, media, { onStep, readers, videos });
    const canvas = document.createElement('canvas');
    const plan = buildPlan({ canvas, images: [], options: { ...source.options, quality }, layerPatches: planPatches(source), videos, assets });
    const ctx = canvas.getContext('2d');
    const made = [];
    for (const [i, { at, file, kind }] of stills.entries()) {
      await runStep('still', async () => {
        const when = Math.max(0, Math.min(Number(at), Math.max(0, plan.duration - 1 / (plan.fps || 30))));
        await framesAt(plan, readers, videos, when);
        paintFrame(ctx, plan, when);
        const type = kind === 'jpg' ? 'image/jpeg' : 'image/png';
        const blob = await new Promise((resolve) => canvas.toBlob(resolve, type, 0.92));
        if (!blob) throw new Error(`The frame at ${at} seconds could not be made into a picture.`);
        const bytes = new Uint8Array(await blob.arrayBuffer());
        await shell.fs.write({ path: file, bytes });
        made.push({ at: when, file, size: bytes.length, width: plan.W, height: plan.H });
      }, { onStep, detail: { at: i + 1, of: stills.length } });
    }
    return made;
  } finally {
    closeReaders(readers);
  }
}

async function exportMp4(doc, media, shell, target, { quality, range, preset, relayout, fit = null, onAgain = null, onProgress, onStall = null, onStep = null, onResume = null, signal, hardware = true, fresh = false, front = null }) {
  const { source, want, assets } = await prepare(doc, media, { range, preset, relayout, fit, onStep });
  const docKey = exportKey(doc);
  // A new go from the beginning, asked for: the part kept is let go of.
  if (fresh) await forgetUnfinished(shell);
  const readers = {};
  const videos = {};
  let temp = null;
  let kept = false;
  try {
    const fallbacks = await openReaders(want, media, { hardware, onStep, readers, videos, front });
    const canvas = document.createElement('canvas');
    const plan = buildPlan({ canvas, images: [], options: { ...source.options, quality }, layerPatches: planPatches(source), videos, assets });
    const ctx = canvas.getContext('2d');
    const clips = await soundClips(plan, media, onStep);
    const sound = clips.length ? await runStep('mix', () => mixAudioOffline({ clips }, plan), { onStep }) : null;
    if (signal?.aborted) throw new DOMException('Export cancelled', 'AbortError');

    let decoding = 0;
    const paint = async (i, at) => {
      // Online a hidden tab is given next to no time: the next frame waits until it is back in front.
      await front?.hold(signal);
      const t = performance.now();
      await framesAt(plan, readers, videos, at);
      decoding += performance.now() - t;
      paintFrame(ctx, plan, at);
      return canvas;
    };
    const audioBitrate = Number(plan.opts?.audioBitrate) > 0 ? Math.round(Number(plan.opts.audioBitrate)) : 128000;
    // One pass to a scratch file: answers the movie, its size as read back from the file written.
    // The same film stopped part way before goes on from its last finished part, in the file it was writing (S30).
    const pass = async (bitrate) => {
      // Every setting the file is made with is in the key: a part made with others is never gone on from.
      const key = exportKey({ source, quality, bitrate, audioBitrate, keySeconds: FILM_KEY_SECONDS, W: plan.W, H: plan.H, fps: plan.fps, duration: plan.duration });
      const was = temp;
      temp = null;
      const made = await passFromParts(shell, {
        key, docKey, of: plan.duration, was, onResume,
        encode: ({ sink, resume, onPart }) => encodeMovie({ ...(front ? { now: front.now } : {}), sink, width: plan.W, height: plan.H, fps: plan.fps, duration: plan.duration, bitrate, audioBitrate, paint, sound, onProgress, onStall, onStep: (name) => onStep?.(name, null), signal, hardware, keySeconds: FILM_KEY_SECONDS, partSeconds: PART_SECONDS, resume, onPart }),
      });
      temp = made.temp;
      const written = await shell.fs.stat({ path: temp }).catch(() => null);
      return { ...made.movie, size: written?.size ?? made.movie.size };
    };
    let fitted = null;
    let out;
    if (fit) {
      // The checks set this to make the first pass come out over, to prove the second.
      const first = Math.round(fit.video * (Number(globalThis.__rutbaCheckFitOver) || 1));
      fitted = await encodeToFit({ fit, encode: pass, onAgain, first });
      out = fitted.out;
    } else {
      out = await pass(plan.bitrate);
    }
    // Online this is the upload to My files, which takes as long as the person's line does, so it has no deadline there.
    const at = await runStep('keep', () => shell.fs.keepTemp({ path: temp, to: target }), { onStep, ...(online ? { ms: 0 } : {}) });
    kept = true;
    // How each source was read: decoded frame by frame, or sought in a <video> where the decoder would not take it.
    const sources = Object.entries(readers).map(([key, r]) => ({ key: key.split(/[\\/]/).pop(), how: r instanceof SeekFrames ? 'seek' : 'frames', decoded: r.decoded ?? null, restarts: r.restarts ?? null, failed: r.failed ? String(r.failed.message || r.failed) : null }));
    // The figures a script checks the film by (S27): its frame, and the sound's length and level.
    const frame = { width: plan.W, height: plan.H, fps: plan.fps };
    const heard = sound ? { seconds: sound.duration, ...soundLevels(channelsOf(sound)) } : null;
    return { ...out, path: at?.path || target, frame, heard, spent: { ...out.spent, decode: Math.round(decoding) }, fallbacks, sources, fit: fitted ? { limit: fit.limit, tries: fitted.tries, over: fitted.over } : null };
  } finally {
    closeReaders(readers);
    if (temp && !kept) shell.fs.dropTemp({ path: temp }).catch(() => {});
  }
}

/** The real-time export through MediaRecorder: bytes, for the window to write. */
async function recordProject(doc, media, { quality, range, preset, relayout, fit = null, onProgress, signal }) {
  const { source, want, assets } = await prepare(doc, media, { range, preset, relayout, fit });
  const canvas = document.createElement('canvas');
  // A canvas that belongs to the page, off to one side, so the engine's
  // capture is of a live document.
  canvas.className = 'vd-export-canvas';
  document.body.appendChild(canvas);
  const videos = {};
  try {
    for (const { key } of want.videos) {
      try {
        videos[key] = await loadVideo(key);
      } catch {
        /* a source that will not load is a clip that draws nothing */
      }
    }
    const plan = buildPlan({ canvas, images: [], options: { ...source.options, quality }, layerPatches: planPatches(source), videos, assets });
    const clips = await soundClips(plan, media);
    const out = await renderVideo({ canvas, plan, audio: clips.length ? { clips } : null, onProgress, signal });
    // The Blob as recorded: looked at as it is, and made into bytes only to be written.
    return { blob: out.blob, duration: out.duration };
  } finally {
    releaseVideos(Object.values(videos));
    canvas.remove();
  }
}

/**
 * Export a project to `target`: our own MP4 where `format.fast`, a
 * recording otherwise. `media` is the window's library (its Blobs are
 * reused); `onProgress(0..1)`; `signal` cancels. Answers { size, seconds,
 * fast, hardware, codec }.
 */
export async function exportProject(doc, media, shell, target, { onHidden = null, onFront = null, ...options }) {
  const front = frontOf({ onHidden, onFront });
  try {
    return await makeFilm(doc, media, shell, target, { ...options, front });
  } finally {
    front?.close();
  }
}

async function makeFilm(doc, media, shell, target, { format, front, ...options }) {
  const started = performance.now();
  // The faces the titles and captions name, loaded before the first frame is drawn (S37).
  await loadFamilies(familiesIn(doc));
  if (format?.fast) {
    let out;
    const fast = (opts) => whileInFront(front, options.signal, (go) => exportMp4(doc, media, shell, target, { ...opts, front, ...(go ? { fresh: false } : {}) }));
    // Whether a second go may help: not for a cancel, nor for a stall a second go would meet again.
    const againHelps = (err) => {
      if (err?.name === 'AbortError' || options.signal?.aborted) return false;
      // The sound is encoded on the processor already: a second go would stall the same way.
      if (err?.what === 'sound encoder') return false;
      // So would a step that is not the graphics encoder's or decoder's: reading, mixing, moving the file (B85).
      if (err?.stalled && !['graphics encoder', 'decoder'].includes(err?.what)) return false;
      return err?.code !== 'NO_ENCODER';
    };
    try {
      out = await fast(options);
    } catch (first) {
      let err = first;
      if (!againHelps(err)) throw err;
      // A graphics encoder that stalled after a part was made: once more on
      // it, a new one, from the end of that part (S30, B50), and the box says so.
      const at = unfinishedExport(doc);
      if (err?.stalled && err?.what === 'graphics encoder' && at) {
        options.onFromPart?.({ ...at, reason: err?.message || String(err) });
        try {
          out = await fast({ ...options, fresh: false });
        } catch (second) {
          if (!againHelps(second)) throw second;
          err = second;
        }
      }
      if (!out) {
        // A graphics encoder that gave up part way, or stalled (sent nothing for
        // fifteen seconds): once more on the processor, and the box says why.
        options.onSoftware?.({ stalled: Boolean(err?.stalled), decoder: err?.what === 'decoder', reason: err?.message || String(err) });
        out = await fast({ ...options, fresh: false, hardware: false });
      }
    }
    return { path: out.path, size: out.size, seconds: (performance.now() - started) / 1000, duration: out.duration, fast: true, hardware: out.video.hardware, codec: out.video.codec, audio: out.audio?.codec || null, fallbacks: out.fallbacks, spent: out.spent, sources: out.sources, fit: out.fit, frame: out.frame, heard: out.heard, resumedFrom: out.resumedFrom ?? null };
  }
  // A recording plays through in real time, so a second go takes as long as the first.
  // Each is looked at before it is kept: one with the sound and no picture (a
  // recorder slow to come up on a busy machine, as 09.0275 found for the deck's
  // export) is made again once, onNoPicture saying so first, and if the second
  // has none either nothing is written: the error's code is NO_PICTURE.
  // Cancelled while it is looked at, nothing is written either (an AbortError).
  // It plays as it records, so online it cannot wait for a hidden tab: it is stopped, and the reason said.
  const record = (opts) => onlyInFront(front, options.signal, (signal) => pictureOrAbort(
    (again) => {
      if (again) options.onNoPicture?.();
      return recordProject(doc, media, { ...opts, signal });
    },
    (made) => readFrame(made.blob, made.blob.type || 'video/webm', { cancelled: () => Boolean(signal?.aborted) }),
    { cancelled: () => Boolean(signal?.aborted) },
  ), () => t('video.export.tab-hidden-stopped'));
  let fitted = null;
  let out;
  if (options.fit) {
    fitted = await encodeToFit({
      fit: options.fit,
      onAgain: options.onAgain,
      encode: async (video) => {
        const made = await record({ ...options, fit: { ...options.fit, video } });
        return { ...made, size: made.blob.size };
      },
    });
    out = fitted.out;
  } else {
    out = await record(options);
  }
  const at = await keepRecording(shell, target, out.blob);
  return { path: at, size: out.blob.size, seconds: (performance.now() - started) / 1000, duration: out.duration, fast: false, fit: fitted ? { limit: options.fit.limit, tries: fitted.tries, over: fitted.over } : null };
}

/** A recording put where it was asked to go. Online it goes by way of the scratch file, so one too large for My files is saved to the computer and not lost. */
async function keepRecording(shell, target, blob) {
  if (!online) {
    await shell.fs.write({ path: target, bytes: new Uint8Array(await blob.arrayBuffer()) });
    return target;
  }
  const { path } = await shell.fs.temp({ ext: 'webm' });
  try {
    const piece = 8 * MEGABYTE;
    for (let at = 0; at < blob.size; at += piece) await shell.fs.append({ path, bytes: new Uint8Array(await blob.slice(at, at + piece).arrayBuffer()) });
    return (await shell.fs.keepTemp({ path, to: target })).path || target;
  } catch (err) {
    await shell.fs.dropTemp({ path }).catch(() => {});
    throw err;
  }
}

/**
 * What goes beside a film once it is made: the markers as a chapters list
 * for the site it goes to (S2), and its figures for a script to check it by
 * (S27). Either may fail without the film failing. Answers { chapters,
 * figures }: each file's whole path, or null.
 */
export async function writeBesideFilm(doc, shell, target, out, { range = null } = {}) {
  const stem = target.replace(/\.[^.\\/]+$/, '');
  const encode = (s) => new TextEncoder().encode(s);
  let chapters = null;
  const list = chaptersText(doc, { from: range ? range.in : 0, to: range ? range.out : Infinity, first: t('common.start'), unnamed: (n) => t('video.chapter-n', { n }) });
  if (list) {
    try {
      await shell.fs.write({ path: `${stem}.chapters.txt`, bytes: encode(list) });
      chapters = `${stem}.chapters.txt`;
    } catch { /* the film is made; the list is only beside it */ }
  }
  let figures = null;
  // The figures are for a script that drives the window, and none does online.
  if (online) return { chapters, figures };
  try {
    const written = await shell.fs.stat({ path: target }).catch(() => null);
    const file = figuresPath(target);
    await shell.fs.write({ path: file, bytes: encode(`${JSON.stringify(filmFigures({ film: target, out, size: written?.size ?? out.size }), null, 2)}\n`) });
    figures = file;
  } catch { /* the same */ }
  return { chapters, figures };
}

/** The format, once the encoders have answered. */
function useExportFormat() {
  const [format, setFormat] = useState(knownFormat);
  useEffect(() => {
    let live = true;
    if (format === undefined) exportFormat().then((f) => { if (live) setFormat(f); });
    return () => { live = false; };
  }, [format]);
  return format;
}

const SHAPE_WORDS = () => ({ landscape: t('common.wide-2'), square: t('video.export.square'), vertical: t('video.export.tall') });
const QUALITY_WORDS = () => ({ high: t('common.high'), medium: t('common.medium'), low: t('common.low') });

/** The warning triangle beside a picture too thin to watch. */
const WarnMark = () => (
  <svg width="16" height="16" viewBox="0 0 24 24" aria-hidden="true">
    <path d="M12 3l10 18H2z M12 10v5M12 17.5v.5" fill="none" stroke="currentColor" strokeWidth="2" strokeLinejoin="round" strokeLinecap="round" />
  </svg>
);

/** The little mark on what is new in this release. */
const NewMark = () => <i className="vd-export-new">{t('video.new')}</i>;

/**
 * The destinations as cards: each with its size for this project, its frame
 * and what it costs. A radio group: the arrows move through it, one Tab
 * stop, and the choice is on `data-value` for whoever reads it.
 */
function PresetCards({ doc, preset, onChoose, length, quality, sound, fit }) {
  const names = PRESET_NAMES();
  const tips = PRESET_TIPS();
  const shapes = SHAPE_WORDS();
  const ownFrame = projectFrame(doc);
  const ownFps = Number(doc.options?.fps) || 30;
  const move = (e, at) => {
    const step = { ArrowRight: 1, ArrowDown: 2, ArrowLeft: -1, ArrowUp: -2 }[e.key];
    if (!step) return;
    e.preventDefault();
    const next = EXPORT_PRESETS[(at + step + EXPORT_PRESETS.length) % EXPORT_PRESETS.length];
    onChoose(next.id);
    e.currentTarget.parentElement.querySelector(`[data-preset="${next.id}"]`)?.focus();
  };
  return (
    <div className="vd-export-cards vd-export-preset" role="radiogroup" aria-label={t('video.export.made-for')} data-value={preset}>
      {EXPORT_PRESETS.map((x, i) => {
        const own = x.id === 'project';
        const lowered = x.id === preset && fit?.short ? fit.frame : null;
        const frame = lowered || (own ? ownFrame : presetFrame(x, doc.options?.aspect));
        const fps = own ? ownFps : x.fps;
        const bytes = lowered
          ? fit.estimate
          : presetBytes(x, length, own ? { quality, frame, fps, sound } : { sound });
        const on = x.id === preset;
        const fresh = x.id === 'compact' || x.id === 'small';
        const line = t('video.export.width-height-shape', { width: frame.width, height: frame.height, shape: shapes[frame.aspect], fps });
        const extra = fresh && !lowered ? t('video.export.about-rate', { rate: bitrateWords(x.bitrate) }) : own ? QUALITY_WORDS()[quality] : null;
        return (
          <button
            key={x.id}
            type="button"
            role="radio"
            aria-checked={on}
            tabIndex={on ? 0 : -1}
            className="vd-export-card"
            data-preset={x.id}
            data-tip={tips[x.id]}
            onClick={() => onChoose(x.id)}
            onKeyDown={(e) => move(e, i)}
          >
            <span className="vd-export-card-top">
              <span className="vd-export-card-name">{names[x.id]}{fresh ? <NewMark /> : null}</span>
              <span className="vd-export-card-size" data-bytes={bytes || 0}>{bytes ? t('video.export.about-size', { size: megabytes(bytes) }) : ''}</span>
            </span>
            <small className={`vd-export-card-detail${on ? ' vd-export-frame' : ''}`} data-width={frame.width} data-height={frame.height}>
              {extra ? `${line} · ${extra}` : line}
            </small>
          </button>
        );
      })}
    </div>
  );
}

/** Fit under a size: the chips, a size typed, what it comes to, and the warning when the picture would be too thin. */
/**
 * A cover picture saved with the film (S39): a frame of it at a chosen time,
 * as a JPEG or a PNG, beside it as <film>.cover.jpg (or .png).
 */
function CoverBox({ cover, setCover, length }) {
  const most = Math.max(0, Math.floor(length * 10) / 10);
  return (
    <div className="vd-export-fit vd-export-cover">
      <label className="vd-export-fit-on">
        <input type="checkbox" className="vd-export-cover-on" checked={cover.on} onChange={(e) => setCover({ ...cover, on: e.target.checked })} />
        {t('video.export.save-cover-picture')}<NewMark />
      </label>
      {cover.on ? (
        <div className="vd-export-chips">
          <label className="vd-export-typed">
            {t('video.export.at-in-seconds')}
            <Input className="rw-input vd-export-cover-at" type="number" min={0} max={most} step={0.1} value={cover.at} onChange={(e) => setCover({ ...cover, at: e.target.value })} />
          </label>
          <Select value={cover.kind} className="rw-select vd-export-cover-kind" aria-label={t('common.kind')} onChange={(e) => setCover({ ...cover, kind: e.target.value })}>
            <option value="jpg">{t('video.export.a-jpeg-picture')}</option>
            <option value="png">{t('video.export.a-png-picture')}</option>
          </Select>
        </div>
      ) : null}
    </div>
  );
}

/** The cover the dialog asks for, its time on the film's own clock; null when none is. */
export function coverAsked(cover, length) {
  if (!cover?.on) return null;
  const at = Number(cover.at);
  return { at: Number.isFinite(at) ? Math.max(0, Math.min(at, Math.max(0, length))) : 0, kind: cover.kind === 'png' ? 'png' : 'jpg' };
}

function FitBox({ on, setOn, size, setSize, typed, setTyped, fit, onUseShort, onKeepFrame, length }) {
  const typing = typed.trim() !== '';
  const seconds = Math.max(0, length);
  return (
    <div className="vd-export-fit">
      <label className="vd-export-fit-on">
        <input type="checkbox" className="vd-export-fit-box" checked={on} onChange={(e) => setOn(e.target.checked)} />
        {t('video.export.fit-under-size')}<NewMark />
      </label>
      {on ? (
        <>
          <div className="vd-export-chips" role="group" aria-label={t('video.export.fit-under')}>
            {FIT_SIZES.map((mb) => (
              <button
                key={mb}
                type="button"
                className="vd-export-chip"
                data-mb={mb}
                aria-pressed={!typing && size === mb}
                onClick={() => { setSize(mb); setTyped(''); }}
              >
                {t('video.export.n-mb', { n: mb })}
              </button>
            ))}
            <label className="vd-export-typed">
              {t('video.export.or')}
              <Input className="rw-input vd-export-size" aria-label={t('video.export.size-in-mb')} placeholder={t('video.export.mb')} inputMode="decimal" value={typed} onChange={(e) => setTyped(e.target.value)} />
            </label>
          </div>
          {!fit ? (
            <div className="vd-export-aim">{typing ? t('video.export.type-size-mb') : seconds <= 0 ? t('video.export.nothing-export-yet') : null}</div>
          ) : fit.tooSmall ? (
            <div className="vd-export-too-low vd-export-too-small">
              <WarnMark />
              <span>{t('video.export.size-leaves-no', { size: megabytes(fit.limit), length: timecode(seconds) })}</span>
            </div>
          ) : (
            <>
              <div className="vd-export-aim" data-video={fit.video} data-audio={fit.audio} data-capped={fit.capped ? '1' : '0'}>
                {fit.capped
                  ? t('video.export.choice-already-comes', { size: megabytes(fit.estimate), limit: megabytes(fit.limit) })
                  : t('video.export.aims-about-size', { size: megabytes(fit.estimate), rate: bitrateWords(fit.video), limit: megabytes(fit.limit) })}
                {fit.short ? <> <button type="button" className="vd-export-link" onClick={onKeepFrame}>{t('video.export.keep-full')}</button></> : null}
              </div>
              {fit.poor ? (
                <div className="vd-export-too-low" role="alert">
                  <WarnMark />
                  <span>
                    {t('video.export.limit-would-get', { limit: megabytes(fit.limit), rate: bitrateWords(fit.video), lines: Math.min(fit.frame.width, fit.frame.height) })}
                    {' '}
                    {fit.suggest
                      ? <button type="button" className="vd-export-link vd-export-use-short" onClick={() => onUseShort(fit.suggest)}>{t('video.export.use-lines-instead', { lines: fit.suggest })}</button>
                      : t('video.export.ask-larger-size')}
                  </span>
                </div>
              ) : null}
            </>
          )}
        </>
      ) : null}
    </div>
  );
}

/**
 * Several cuts in one Export (S40): a row each, its name, where it is going,
 * its sound and how much of the film, written one after another beside the
 * file named, each as "<film> (<cut>)".
 */
function CutsBox({ doc, cuts, setCuts }) {
  const names = PRESET_NAMES();
  const sounds = soundChoices(doc);
  const change = (i, c) => setCuts(cuts.map((x, j) => (j === i ? { ...x, ...c } : x)));
  return (
    <div className="vd-export-fit vd-export-cuts">
      <ol className="vd-export-cut-list">
        {cuts.map((cut, i) => {
          const made = docForCut(doc, cut);
          const known = sounds.some((s) => s.value === cut.sound);
          return (
            <li key={i} className="vd-export-cut" data-sound={cut.sound} data-preset={cut.preset} data-length={made.length.toFixed(1)}>
              <Input className="rw-input vd-export-cut-name" aria-label={t('video.export.name-cut')} value={cut.name} onChange={(e) => change(i, { name: e.target.value })} />
              <Select value={cut.preset} className="rw-select vd-export-cut-preset" aria-label={t('video.export.made-for')} onChange={(e) => change(i, { preset: e.target.value })}>
                {EXPORT_PRESETS.map((x) => <option key={x.id} value={x.id}>{names[x.id]}</option>)}
              </Select>
              <Select value={cut.sound} className="rw-select vd-export-cut-sound" aria-label={t('common.sound')} onChange={(e) => change(i, { sound: e.target.value })}>
                {sounds.map((s) => <option key={s.value} value={s.value}>{s.label}</option>)}
                {known ? null : <option value={cut.sound}>{t('video.export.voice-no-clip')}</option>}
              </Select>
              <span className="vd-export-cut-length">
                <Select value={cut.length} className="rw-select vd-export-cut-how" aria-label={t('common.what-to-export')} onChange={(e) => change(i, { length: e.target.value })}>
                  <option value="all">{t('video.export.the-whole-project')}</option>
                  <option value="range" disabled={!doc.range}>{t('video.export.point-out-point')}</option>
                  <option value="first">{t('video.export.the-first-seconds')}</option>
                </Select>
                {cut.length === 'first' ? (
                  <Input className="rw-input vd-export-cut-seconds" type="number" min={1} step={1} aria-label={t('video.export.at-in-seconds')} value={cut.seconds} onChange={(e) => change(i, { seconds: e.target.value })} />
                ) : null}
              </span>
              <span className="vd-export-cut-time">{timecode(made.length)}</span>
              <Button icon="close" className="vd-export-cut-remove" title={t('video.export.take-cut-away')} aria-label={t('video.export.take-cut-away')} onClick={() => setCuts(cuts.filter((_, j) => j !== i))} />
            </li>
          );
        })}
      </ol>
      <div className="vd-export-chips">
        <Button icon="plus" className="vd-export-cut-add" label={t('video.export.add-a-cut')} disabled={cuts.length >= MAX_CUTS} onClick={() => setCuts([...cuts, { name: t('video.cut-n', { n: cuts.length + 1 }), preset: 'project', sound: 'all', length: 'all', seconds: SHORT_SECONDS }])} />
        <Button className="vd-export-cut-usual" label={t('video.export.the-usual-cuts')} title={t('video.export.silent-each-voice')} onClick={() => setCuts(startingCuts(doc))} />
      </div>
      <div className="rw-hint">{t('video.export.each-cut-written')}</div>
    </div>
  );
}

/** The cuts the dialog would write, as kept: each with a name, the seconds a number. */
/** A cut with nothing in it: its stretch of the film is no time at all. */
function cutIsEmpty(doc, cut) {
  return !(docForCut(doc, cut).length > 0);
}

export function cutsAsked(cuts) {
  return cuts.map((c, i) => ({ ...c, name: String(c.name || '').trim() || t('video.cut-n', { n: i + 1 }), seconds: Number(c.seconds) > 0 ? Number(c.seconds) : SHORT_SECONDS }));
}

/** File → Export: where it is going, each choice's size, Fit under a size, the format and how much of the project. */
export function ExportDialog({ doc, onClose, onExport, initialPreset = 'project', coverAt = 0 }) {
  const format = useExportFormat();
  const [quality, setQuality] = useState('high');
  const [which, setWhich] = useState(doc.range ? 'range' : 'all');
  const [preset, setPreset] = useState(presetById(initialPreset).id);
  const [fitOn, setFitOn] = useState(false);
  const [fitSize, setFitSize] = useState(FIT_SIZES[0]);
  const [typed, setTyped] = useState('');
  const [short, setShort] = useState(0);
  // The cover starts at the playhead, on the film's own clock (S39).
  const [cover, setCover] = useState(() => ({ on: false, kind: 'jpg', at: String(Math.round(Math.max(0, coverAt - (doc.range ? doc.range.in : 0)) * 10) / 10) }));
  const length = which === 'range' && doc.range ? doc.range.out - doc.range.in : projectDuration(doc);
  const p = presetById(preset);
  const own = p.id === 'project';
  const sound = doc.patches.some((x) => x.type === 'sound' && x.visible !== false);
  const limit = typed.trim() !== '' ? parseMegabytes(typed) : fitSize * MEGABYTE;
  const fit = fitOn && limit > 0 && length > 0
    ? fitPlan(p, length, { bytes: limit, quality, frame: own ? projectFrame(doc) : presetFrame(p, doc.options?.aspect), fps: own ? Number(doc.options?.fps) || 30 : p.fps, aspect: doc.options?.aspect || 'landscape', sound, short })
    : null;
  const choose = (id) => { setPreset(id); setShort(0); };
  const warnings = presetWarnings(p, length);
  // Online: how long a film My files has room for, with these choices.
  const perSecond = online ? (fit && !fit.tooSmall ? fit.video + fit.audio : (presetBytes(p, 60, { quality, frame: own ? projectFrame(doc) : null, fps: own ? Number(doc.options?.fps) || 30 : null, sound }) || 0) * 8 / 60) : 0;
  const cannot = !format || length <= 0 || (fitOn && (!fit || fit.tooSmall));
  // The last export of this project stopped part way (S30): the same choices go on from there, unless asked not to.
  const stopped = useMemo(() => (format?.fast ? unfinishedExport(doc) : null), [doc, format]);
  const [fresh, setFresh] = useState(false);
  // Several cuts (S40): those the project keeps, or the usual ones to start.
  const [several, setSeveral] = useState(() => cutsOf(doc).length > 0);
  const [cuts, setCuts] = useState(() => (cutsOf(doc).length ? cutsOf(doc) : startingCuts(doc)));
  const asked = several ? cutsAsked(cuts) : null;
  const noCut = several && (!asked.length || asked.every((c) => cutIsEmpty(doc, c)));
  return (
    <Dialog
      title={t('video.export-video')}
      onClose={onClose}
      width={720}
      className="vd-export-dialog"
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button
            primary
            className="vd-export-go"
            label={several ? tn(asked.length, 'video.export.export-count-cut') : t('common.export')}
            disabled={several ? !format || noCut : cannot}
            onClick={() => (several
              ? onExport({ quality, format, cuts: asked, cover: coverAsked(cover, projectDuration(doc)) })
              : onExport({ quality, range: which === 'range' ? doc.range : null, format, preset, fit: fit ? { limit: fit.limit, video: fit.video, audio: fit.audio, short: fit.short, frame: fit.frame } : null, cover: coverAsked(cover, length), fresh: Boolean(stopped && fresh) }))}
          />
        </>
      }
    >
      <label className="vd-export-fit-on vd-export-several">
        <input type="checkbox" className="vd-export-several-on" checked={several} onChange={(e) => setSeveral(e.target.checked)} />
        {t('video.export.several-cuts-one')}<NewMark />
      </label>
      {several ? <CutsBox doc={doc} cuts={cuts} setCuts={setCuts} /> : (
        <>
          <div className="vd-export-section">
            <span className="vd-export-label">{t('video.export.made-for')}</span>
            <PresetCards doc={doc} preset={preset} onChoose={choose} length={length} quality={quality} sound={sound} fit={fit} />
            {warnings.includes('long') ? <div className="vd-export-warn">{t('video.export.longer-minutes-minutes', { minutes: Math.round(p.maxSeconds / 60) })}</div> : null}
            {warnings.includes('big') ? <div className="vd-export-warn">{t('video.export.larger-most-email')}</div> : null}
          </div>
          <FitBox on={fitOn} setOn={setFitOn} size={fitSize} setSize={setFitSize} typed={typed} setTyped={setTyped} fit={fit} onUseShort={setShort} onKeepFrame={() => setShort(0)} length={length} />
        </>
      )}
      <CoverBox cover={cover} setCover={setCover} length={several ? projectDuration(doc) : length} />
      <div className={`vd-export-row${own ? ' three' : ''}`}>
        {own ? (
          <Field label={t('common.quality')}>
            <Select value={quality} className="rw-select vd-export-quality" onChange={(e) => setQuality(e.target.value)}>
              <option value="high">{t('common.high')}</option>
              <option value="medium">{t('common.medium')}</option>
              <option value="low">{t('video.export.low-smaller-file')}</option>
            </Select>
          </Field>
        ) : null}
        <Field label={t('common.format')}>
          <div className="vd-export-format" data-fast={format?.fast ? '1' : '0'}>
            {format === undefined ? t('video.export.finding-computers') : format ? format.label : t('video.export.system-cannot-record')}
          </div>
        </Field>
        {several ? null : (
          <Field label={t('common.what-to-export')}>
            <Select value={which} onChange={(e) => setWhich(e.target.value)}>
              <option value="all">{t('video.export.the-whole-project')}</option>
              <option value="range" disabled={!doc.range}>{t('video.export.point-out-point')}</option>
            </Select>
          </Field>
        )}
      </div>
      {stopped && !several ? (
        <div className="vd-export-stopped" data-at={stopped.at}>
          <div className="rw-hint">{t('video.export.last-export-project', { at: timecode(stopped.at), of: timecode(stopped.of) })}</div>
          <label className="vd-export-fresh">
            <input type="checkbox" checked={fresh} onChange={(e) => setFresh(e.target.checked)} />
            <span>{t('video.export.start-again-beginning')}</span>
          </label>
        </div>
      ) : null}
      <div className="rw-hint">
        {format?.fast
          ? (format.hardware
            ? t('video.export.export-writes-video-fast', { length: timecode(length) })
            : t('video.export.export-writes-video', { length: timecode(length) }))
          : t('video.export.export-plays-project', { length: timecode(length) })}
      </div>
      {online ? (
        <>
          <div className="rw-hint vd-export-front">{t('video.export.keep-tab-front')}</div>
          {perSecond > 0 && !several ? <div className="rw-hint vd-export-room">{t('video.export.room-my-files', { length: timecode((fileLimit() * 8) / perSecond) })}</div> : null}
        </>
      ) : null}
    </Dialog>
  );
}

/** What an export is doing at a step, in words; null for the frames, which show their speed. */
export function stepWords(step, at = null, of = null) {
  const counted = at && of > 1;
  switch (step) {
    case 'images': return t('video.export.reading-the');
    case 'sources': return counted ? t('video.export.reading-video', { at, of }) : t('video.export.reading-the-video');
    case 'sound': return counted ? t('video.export.reading-sound', { at, of }) : t('video.export.reading-the-sound');
    case 'mix': return t('video.export.mixing-the-sound');
    case 'encoder': return t('video.export.starting-the');
    case 'sound-encode': return t('video.export.encoding-the-sound');
    case 'file': return t('video.export.opening-file-write');
    case 'finish': return t('video.export.finishing-the-file');
    case 'keep': return t('video.export.moving-film-place');
    default: return null;
  }
}

/** The progress of an export, with Cancel: how far, and for our own export how fast and how long is left. */
export function ExportProgress({ progress, total, fast, since = null, from = 0, note = null, stalled = null, software = false, step = null, stepAt = null, stepOf = null, cut = null, hidden = false, onCancel }) {
  const elapsed = since != null ? (performance.now() - since) / 1000 : 0;
  const done = progress * total;
  const speed = fast && elapsed > 1 && progress > from ? ((progress - from) * total) / elapsed : 0;
  const left = speed > 0 ? Math.max(0, (total - done) / speed) : null;
  // Before the first frame, the step it is at, not "Starting the encoder" for all of them (B85).
  const stepLine = stepWords(step, stepAt, stepOf);
  return (
    <Dialog title={t('video.export.exporting')} onClose={onCancel} width={380} className="vd-export-busy" actions={<Button label={t('common.cancel')} onClick={onCancel} />}>
      {cut ? <div className="vd-export-cut-line" data-at={cut.at} data-of={cut.of}>{t('video.export.cut-name', cut)}</div> : null}
      <div className="vd-export-line">
        {fast ? t('video.export.encoding-done-total', { done: timecode(done), total: timecode(total) }) : t('video.export.recording-done-total', { done: timecode(done), total: timecode(total) })}
      </div>
      <Progress value={progress} />
      {online ? <div className="rw-hint vd-export-front" data-hidden={hidden ? '1' : '0'}>{hidden ? t('video.export.tab-hidden-waiting') : t('video.export.keep-tab-front')}</div> : null}
      {note ? <div className="vd-export-again">{note}</div> : null}
      {fast && stalled ? (
        <div className="vd-export-stalled" data-stalled={stalled}>{software
            ? t('video.export.stalled-encoder-sent', { seconds: stalled })
            : t('video.export.stalled-encoder-sent-nothing', { seconds: stalled })}</div>
      ) : fast ? (
        <div className="vd-export-speed" data-speed={speed ? speed.toFixed(2) : ''} data-step={step || ''}>
          {speed && step !== 'finish' && step !== 'keep' ? t('video.export.speed-fast-plays', { speed: speed.toFixed(1), left: timecode(left) }) : stepLine || t('video.export.starting-the')}
        </div>
      ) : null}
    </Dialog>
  );
}
