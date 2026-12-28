// The studio's media: every screen, window and camera the stack names, open
// while one of its items is started, and every sound, through one graph.
//
// A source is captured once however many items show it (a screen whole and a
// clip of it are two items of one capture). An item stopped lets its source
// go when no other item still holds it, and keeps the last picture it gave as
// a still, drawn in its place (owner, 2026-11-02: "should have stop, start
// toggle buttons as well").
//
// Sound goes through one AudioContext: each microphone and the computer's
// sound into its own gain (its level and its mute) and analyser (its meter),
// all into one output that recordings and streams take their sound from. The
// output is made once, so a recording keeps its sound while sounds are
// started, stopped and muted under it. With Sound off nothing reaches it; with
// Music, the placeholder music does instead of the sounds.
//
// Guests from Talk (guest-source.js) are mixed after that output: what is
// recorded and streamed (`sent`) is this computer's own sounds and the
// guests on air, and what the guests are sent back is this computer's own
// sounds alone.

import { openCameraPatiently, closeCamera, cameraTrouble } from '../recording/camera.js';
import { openWhileWanted, framelessWaitMs, reopenLimit } from '../recording/camera-retry.js';
import { capSize } from '@rutba/studio/recorder';
import { t } from '@rutba/office-ui';
import { WebSources } from './web-source.js';
import { NetCameras } from './net-camera.js';
import { netCameraTrouble } from './net-camera-words.js';
import { GuestSources } from './guest-source.js';

/** What is left of a microphone's level while a voice reads over it by itself: half, about 6 dB down. */
const MIC_LOWERED = 0.5;
/** How long a camera has run before its stopping is a new trouble and not the last one again. */
const STEADY_MS = 60000;

const stopAll = (stream) => { for (const k of stream?.getTracks() || []) { try { k.stop(); } catch { /* ended */ } } };

/** Where the playing video elements are kept: in the page, a pixel, unseen (a video outside the page was not always given a still window's frames). */
function shelf() {
  let el = document.getElementById('st-sources-shelf');
  if (!el) {
    el = document.createElement('div');
    el.id = 'st-sources-shelf';
    el.setAttribute('aria-hidden', 'true');
    el.style.cssText = 'position:fixed;left:0;top:0;width:1px;height:1px;overflow:hidden;opacity:0;pointer-events:none;';
    document.body.appendChild(el);
  }
  return el;
}

function playing(stream) {
  const v = document.createElement('video');
  v.muted = true;
  v.playsInline = true;
  v.autoplay = true;
  v.style.cssText = 'width:1px;height:1px;';
  v.srcObject = stream;
  shelf().appendChild(v);
  v.play().catch(() => {});
  return v;
}

function letGo(v) {
  if (!v) return;
  v.srcObject = null;
  v.remove();
}

/** A video's frame as it is now, on a canvas of its own size, or null. */
function grab(v) {
  if (!v?.videoWidth) return null;
  const c = document.createElement('canvas');
  c.width = v.videoWidth;
  c.height = v.videoHeight;
  c.getContext('2d').drawImage(v, 0, 0);
  return c;
}

/** How loud a sound is just now, 0 to 1. */
function levelOf(analyser, bins) {
  if (!analyser) return 0;
  analyser.getFloatTimeDomainData(bins);
  let sum = 0;
  for (let i = 0; i < bins.length; i++) sum += bins[i] * bins[i];
  return Math.min(1, Math.sqrt(sum / bins.length) * 3.2);
}

/** The key one capture is shared by: its kind and what it is of. */
export const sourceKey = (item) => `${item.kind === 'window' ? 'screen' : item.kind}:${item.ref}`;

/** The capture of a camera with none chosen: whichever one the computer gives. */
const ANY_CAMERA = 'camera:';

/** The key a capture's last picture is kept by: the camera's own once it is known. */
const stillKey = (key, cap) => (cap?.device ? `camera:${cap.device}` : key);

/**
 * The device a track with none chosen came from, as the list names it: { id,
 * name }, or null when it cannot be told. A microphone may answer 'default',
 * which is the computer's choice and not a device: the one behind it is of the
 * same group, and its name ends the default's.
 */
export function startedDevice(kind, track, devices) {
  const { deviceId = '', groupId = '' } = track?.getSettings?.() || {};
  const list = (kind === 'camera' ? devices?.cameras : devices?.mics) || [];
  const label = track?.label || '';
  const same = list.find((d) => d.id === deviceId);
  const group = groupId ? list.filter((d) => d.group === groupId) : [];
  const found = same || group.find((d) => label.endsWith(d.name)) || (group.length === 1 ? group[0] : null) || list.find((d) => label && label.endsWith(d.name)) || null;
  return found?.id ? { id: found.id, name: found.name } : null;
}

export class StudioMedia {
  /** @param {{ shell, onChange?: () => void, onStarted?: (d: { kind: 'camera'|'mic', sound: string, id: string, name: string }) => void }} o */
  constructor({ shell, onChange = null, onStarted = null }) {
    this.shell = shell;
    this.onChange = onChange;
    // Told of the device a camera or microphone with none chosen started with (settle).
    this.onStarted = onStarted;
    this.disposed = false;
    // key -> { stream, video, error, opening, opts }
    this.captures = new Map();
    // key -> canvas: the last picture of a source let go
    this.stills = new Map();
    // path -> { img, url }
    this.images = new Map();
    // sound id -> { stream, src, gain, analyser, kind, ref, device, error }
    this.sounds = new Map();
    this.ctx = null;
    this.out = null;
    this.bins = new Float32Array(1024);
    this.music = null;
    this.mode = 'on';
    this.list = [];
    // Spoken lines (spoken-run.js): a title's id -> the line its band shows now, the line being spoken,
    // and whether a title has lines with their voice on, which counts as heard when Record is pressed.
    this.spokenLines = new Map();
    // A band's line typed in (S20): its id -> { at, lead, cps }, `at` the performance.now() it began.
    this.spokenTypings = new Map();
    this.speaking = null;
    this.spokenReady = false;
    // How many times a voice has reached the output: one said after Record still keeps the sound.
    this.spoken = 0;
    // Web pages, drawn from a canvas each (web-source.js).
    this.web = new WebSources({ shell, onChange: () => this.changed() });
    // Network cameras, drawn from a canvas each (net-camera.js).
    this.cams = new NetCameras({ shell, onChange: () => this.changed() });
    // Guests from Talk, each a picture and a sound (guest-source.js).
    // The computer's own sound takes in a guest's voice played here: it is out of the mix while one is (route).
    this.guests = new GuestSources({
      audio: () => this.audio(), local: () => this.out, air: () => this.sent, onChange: () => this.changed(),
      onPlaying: () => { for (const n of this.sounds.values()) this.route(n); this.changed(); },
    });
  }

  changed() { if (!this.disposed) this.onChange?.(); }

  /**
   * A camera or microphone with none chosen has started: which one it is, told
   * once, so the source keeps it (setup.js keepDevice). Whichever the computer
   * lists first may be another one, and a different one tomorrow.
   */
  async settle(kind, track, sound = null) {
    if (!track || !this.onStarted) return;
    const d = startedDevice(kind, track, await StudioMedia.devices());
    if (!d || this.disposed || track.readyState === 'ended') return;
    if (sound) {
      const n = this.sounds.get(sound);
      if (n?.stream?.getAudioTracks()[0] !== track) return;
      n.device = d.id;
    }
    this.onStarted({ kind, sound, ...d });
  }

  /** The key an item's capture is held by: a camera now known by its id is still the one opened with none chosen. */
  keyOf(item) {
    const key = sourceKey(item);
    if (item.kind === 'camera' && item.ref && !this.captures.has(key) && this.captures.get(ANY_CAMERA)?.device === item.ref) return ANY_CAMERA;
    return key;
  }

  /* ── pictures ──────────────────────────────────────────────────────── */

  /**
   * Opens what the stack's started items need and lets go of the rest.
   * `sources` is the capture list (shell.capture.sources()), for a screen or
   * window's size and stand-in.
   */
  sync(stack, sources, { fps = 30, size = 1080 } = {}) {
    this.list = sources || this.list;
    this.web.sync(stack.items);
    this.cams.sync(stack.items);
    const want = new Map();
    for (const it of stack.items) {
      if (it.kind === 'picture' && it.path) this.loadImage(it.path);
      if (!it.live || !['screen', 'window', 'camera'].includes(it.kind)) continue;
      if (it.kind !== 'camera' && !it.ref) continue;
      want.set(this.keyOf(it), it);
    }
    for (const [key, cap] of this.captures) {
      if (want.has(key)) continue;
      const still = grab(cap.video);
      if (still) this.stills.set(stillKey(key, cap), still);
      this.close(key);
    }
    for (const [key, it] of want) {
      const opts = JSON.stringify([fps, size]);
      const cap = this.captures.get(key);
      if (cap && cap.opts === opts) continue;
      if (cap) this.close(key);
      this.open(sourceKey(it), it, { fps, size, opts });
    }
  }

  async open(key, item, { fps, size, opts, reopened = 0 }) {
    const cap = { stream: null, video: null, error: null, opening: true, opts, reopened, wait: null };
    this.captures.set(key, cap);
    this.changed();
    let stream = null;
    try {
      if (item.kind === 'camera') {
        // A camera that will not start is asked for again while an item still
        // shows it, its trouble shown meanwhile; sync() leaves a capture with
        // the same options alone, so nothing else would ever ask again.
        const wanted = () => this.captures.get(key) === cap && !this.disposed;
        stream = await openWhileWanted(() => openCameraPatiently({ deviceId: item.ref, height: Math.min(1080, size) }), {
          wanted,
          onFail: (err) => { cap.opening = false; cap.error = cameraTrouble(err); this.changed(); },
          onWait: (w) => { cap.wait = w; },
        });
        cap.wait = null;
        if (!stream) return;
        cap.error = null;
      } else {
        const src = this.list.find((s) => s.id === item.ref);
        const cut = src?.display ? capSize(src.display.width, src.display.height, size) : { width: Math.round((size * 16) / 9), height: size };
        stream = await navigator.mediaDevices.getUserMedia({
          audio: false,
          // `capture`: what a source is recorded from when it is not itself (a check run's stand-in screen).
          video: { mandatory: { chromeMediaSource: 'desktop', chromeMediaSourceId: src?.capture || item.ref, maxFrameRate: fps, maxWidth: cut.width, maxHeight: cut.height } },
        });
      }
    } catch (err) {
      if (this.captures.get(key) !== cap) return;
      cap.opening = false;
      cap.error = item.kind === 'camera' ? cameraTrouble(err) : t('studio.media.name-could-not', { name: item.name || t('studio.media.the-screen'), reason: err?.message || String(err) });
      this.changed();
      return;
    }
    if (this.captures.get(key) !== cap || this.disposed) {
      if (item.kind === 'camera') closeCamera(stream); else stopAll(stream);
      return;
    }
    cap.stream = stream;
    cap.camera = item.kind === 'camera';
    cap.video = playing(stream);
    cap.opening = false;
    cap.since = performance.now();
    const track = stream.getVideoTracks()[0];
    if (key === ANY_CAMERA) {
      cap.device = track?.getSettings?.().deviceId || '';
      this.settle('camera', track);
    }
    this.stills.delete(stillKey(key, cap));
    track?.addEventListener('ended', () => {
      if (this.captures.get(key) !== cap) return;
      // The window went away: its last picture stands in, and the capture is not tried again until it is found.
      const still = grab(cap.video);
      if (still) this.stills.set(stillKey(key, cap), still);
      // A camera that goes, as one does with a Remote Desktop session or a driver starting again, is opened again (revive).
      if (cap.camera) cap.lost = performance.now(); else cap.ended = true;
      cap.error = item.kind === 'window' ? t('studio.media.window-closed') : t('studio.media.name-closed-stopped', { name: item.name || t('studio.media.the-screen') });
      this.changed();
    });
    // A camera that is there and sends nothing: its track says so with 'mute', and with 'unmute' when pictures come again.
    if (cap.camera) {
      track?.addEventListener('mute', () => { cap.silentAt ||= performance.now(); });
      track?.addEventListener('unmute', () => { cap.silentAt = 0; });
    }
    cap.video.addEventListener('loadeddata', () => this.changed(), { once: true });
    this.changed();
  }

  close(key) {
    const cap = this.captures.get(key);
    if (!cap) return;
    this.captures.delete(key);
    // A camera waiting to be asked for again is not asked.
    cap.wait?.cancel();
    cap.wait = null;
    letGo(cap.video);
    if (cap.stream) { if (cap.camera) closeCamera(cap.stream); else stopAll(cap.stream); }
    this.changed();
  }

  /**
   * A source that is live but has given no frame for three seconds, opened
   * again: a camera up to five times, each wait longer than the last; a
   * screen or window once. So is a camera that gave pictures and then sent no
   * more (B234); one that has gone is opened again for as long as an item shows it.
   */
  revive(stack, opts) {
    const now = performance.now();
    for (const [key, cap] of [...this.captures]) {
      if (cap.ended || this.captures.get(key) !== cap) continue;
      // One that ran well for a minute before it stopped starts its count again.
      const stoppedAt = cap.lost || cap.silentAt || 0;
      const reopened = stoppedAt - cap.since > STEADY_MS ? 0 : cap.reopened;
      const wait = framelessWaitMs(reopened);
      const frameless = cap.video && !cap.video.videoWidth && cap.since && now - cap.since > wait;
      const silent = cap.silentAt && now - cap.silentAt > wait;
      if (cap.lost ? now - cap.since > wait : (frameless || silent) && reopened < reopenLimit(cap.camera)) {
        const it = stack.items.find((x) => this.keyOf(x) === key);
        if (it) {
          if (silent && !cap.lost) { const still = grab(cap.video); if (still) this.stills.set(stillKey(key, cap), still); }
          this.close(key);
          this.open(sourceKey(it), it, { ...opts, opts: cap.opts, reopened: reopened + 1 });
        }
      } else if (cap.video?.paused) {
        cap.video.play().catch(() => {});
      }
    }
  }

  /** What an item is drawn from: a playing video, a still, a picture, or null. */
  drawable(item) {
    if (item.kind === 'picture') { const im = this.images.get(item.path)?.img; return im?.naturalWidth ? im : null; }
    if (item.kind === 'web') return this.web.statusOf(item) === 'unavailable' ? null : this.web.drawable(item);
    if (item.kind === 'netcam') return this.cams.drawable(item);
    if (item.kind === 'guest') return this.guests.drawable(item);
    const cap = this.captures.get(this.keyOf(item));
    // The video of a camera that has gone is black: its last picture is drawn until it is back.
    if (cap?.video?.videoWidth && !cap.lost) return cap.video;
    return this.stills.get(sourceKey(item)) || null;
  }

  /** The picture's own size, for Place and the clip, or null. */
  sizeOf(item) {
    const d = this.drawable(item);
    if (!d) return null;
    const w = d.videoWidth || d.naturalWidth || d.width;
    const h = d.videoHeight || d.naturalHeight || d.height;
    return w && h ? { w, h } : null;
  }

  /** The live stream of an item's source, for its preview in the list, or null. */
  streamOf(item) { return item.kind === 'guest' ? this.guests.streamOf(item) : this.captures.get(this.keyOf(item))?.stream || null; }

  /** A still of an item's source, as a data URL for its preview when stopped, or null. */
  stillOf(item) {
    const c = item.kind === 'web' ? this.web.drawable(item) : item.kind === 'netcam' ? this.cams.drawable(item) : item.kind === 'guest' ? null : this.stills.get(sourceKey(item));
    if (!c) return null;
    if (!c.dataUrl) {
      const small = document.createElement('canvas');
      const k = Math.min(1, 320 / c.width);
      small.width = Math.round(c.width * k);
      small.height = Math.round(c.height * k);
      small.getContext('2d').drawImage(c, 0, 0, small.width, small.height);
      c.dataUrl = small.toDataURL('image/jpeg', 0.8);
    }
    return c.dataUrl;
  }

  stateOf(item) {
    if (item.kind === 'title') return 'ready';
    if (item.kind === 'picture') return this.images.get(item.path)?.img?.naturalWidth ? 'ready' : 'opening';
    if (item.kind === 'web') return { ready: 'live', loading: 'opening', unavailable: 'error', off: 'off' }[this.web.statusOf(item)] || 'off';
    if (item.kind === 'netcam') return this.cams.rowState(item);
    if (item.kind === 'guest') return this.guests.stateOf(item);
    const cap = this.captures.get(this.keyOf(item));
    if (!cap) return this.stills.has(sourceKey(item)) ? 'stopped' : 'off';
    if (cap.error) return 'error';
    if (cap.opening || !cap.video?.videoWidth) return 'opening';
    return 'live';
  }

  errorOf(item) {
    if (item.kind === 'web') return this.web.statusOf(item) === 'unavailable' ? t('studio.not-available') : null;
    if (item.kind === 'netcam') return netCameraTrouble(this.cams.codeOf(item));
    return this.captures.get(this.keyOf(item))?.error || null;
  }

  /** A picture file read and kept, once per path. */
  loadImage(path) {
    if (this.images.has(path)) return;
    const entry = { img: null, url: null };
    this.images.set(path, entry);
    this.shell.fs.read({ path }).then(({ bytes }) => {
      if (this.disposed) return;
      entry.url = URL.createObjectURL(new Blob([bytes]));
      const img = new Image();
      img.onload = () => { entry.img = img; this.changed(); };
      img.src = entry.url;
    }).catch(() => { entry.error = true; this.changed(); });
  }

  imageUrl(path) { return this.images.get(path)?.url || null; }

  /* ── sound ─────────────────────────────────────────────────────────── */

  audio() {
    if (!this.ctx) {
      const Ctx = window.AudioContext || window.webkitAudioContext;
      this.ctx = new Ctx();
      // Everything this computer makes itself goes into `out`; `sent` is that and the guests on air.
      this.out = this.ctx.createGain();
      this.sent = this.ctx.createMediaStreamDestination();
      this.out.connect(this.sent);
      // A source that is always there, at nothing: the output keeps a live track with no sound in it.
      const hush = this.ctx.createConstantSource();
      hush.offset.value = 0;
      hush.connect(this.out);
      hush.start();
    }
    if (this.ctx.state === 'suspended') this.ctx.resume().catch(() => {});
    return this.ctx;
  }

  /**
   * The sounds as the stack has them: each started one open, its level and
   * mute set; and what reaches the output, by the first line's Sound switch.
   */
  async syncSounds(stack) {
    const ctx = this.audio();
    this.mode = stack.sound;
    this.asked = stack.sounds;
    // A line being spoken follows the Sound switch as the sounds do.
    if (this.speaking) {
      try { this.speaking.gain.disconnect(this.out); } catch { /* not joined */ }
      if (this.mode === 'on') { this.speaking.gain.connect(this.out); this.spoken = (this.spoken || 0) + 1; }
    }
    for (const [id, n] of this.sounds) {
      const s = stack.sounds.find((x) => x.id === id);
      // A microphone now known by its id is still the one opened with none chosen.
      if (!s || !s.live || n.kind !== s.kind || (n.ref !== s.ref && !(n.device && n.device === s.ref))) this.unplug(id);
    }
    for (const s of stack.sounds) {
      if (!s.live) continue;
      let n = this.sounds.get(s.id);
      if (!n) {
        n = { kind: s.kind, ref: s.ref, device: '', system: s.kind === 'system', stream: null, error: null, gain: ctx.createGain(), analyser: ctx.createAnalyser(), src: null, opening: true };
        n.analyser.fftSize = 2048;
        n.gain.connect(n.analyser);
        this.sounds.set(s.id, n);
        this.openSound(s, n);
      }
      n.level = s.muted ? 0 : s.gain;
      n.gain.gain.value = this.levelOut(n);
      this.route(n);
    }
    await this.syncMusic(stack);
    this.changed();
  }

  /** Whether a sound is kept out of the mix for the guests' sake: the computer's own sound, while a guest's voice is played here. */
  shut(n) { return Boolean(n?.system && this.guests.playing); }

  /** The level a sound goes out at: its own, a microphone's halved while lines read by themselves are heard (read-again.js). */
  levelOut(n) { return n.level * (this.micsLowered && n.kind === 'mic' ? MIC_LOWERED : 1); }

  /** The microphones lowered while a voice speaks over them, and put back after; their own levels are kept. */
  lowerMics(on) {
    this.micsLowered = Boolean(on);
    for (const n of this.sounds.values()) if (n.kind === 'mic' && n.level != null) n.gain.gain.setTargetAtTime(this.levelOut(n), this.ctx.currentTime, 0.1);
  }

  route(n) {
    try { n.gain.disconnect(this.out); } catch { /* not joined */ }
    if (this.mode === 'on' && !this.shut(n)) n.gain.connect(this.out);
  }

  async openSound(s, n) {
    let stream = null;
    let error = null;
    try {
      if (s.kind === 'mic') {
        stream = await navigator.mediaDevices.getUserMedia({ audio: s.ref ? { deviceId: { exact: s.ref } } : true, video: false });
      } else {
        // The computer's own sound comes only with getDisplayMedia, which the
        // main process answers with a screen and its loopback.
        const screen = this.list.find((x) => x.kind === 'screen') || this.list[0];
        if (!screen) throw new Error('no screen');
        const { loopback } = await this.shell.capture.choose({ id: screen.id, audio: true });
        stream = await navigator.mediaDevices.getDisplayMedia({ video: { width: { max: 64 }, height: { max: 64 }, frameRate: { max: 1 } }, audio: true });
        for (const v of stream.getVideoTracks()) v.stop();
        if (!loopback || !stream.getAudioTracks().length) { stopAll(stream); stream = null; error = t('studio.media.computer-does-not'); }
      }
    } catch (err) {
      error = s.kind === 'mic' ? (err?.name === 'NotAllowedError' ? t('studio.media.microphone-not-allowed') : t('studio.no-microphone-found')) : t('studio.media.computers-own-sound');
    }
    if (this.sounds.get(s.id) !== n || this.disposed) { stopAll(stream); return; }
    n.opening = false;
    n.error = error;
    n.stream = stream;
    const track = stream?.getAudioTracks()[0];
    if (track) {
      n.src = this.ctx.createMediaStreamSource(new MediaStream([track]));
      n.src.connect(n.gain);
    }
    this.changed();
    if (s.kind === 'mic' && !s.ref) this.settle('mic', track, s.id);
  }

  unplug(id) {
    const n = this.sounds.get(id);
    if (!n) return;
    this.sounds.delete(id);
    try { n.src?.disconnect(); } catch { /* already */ }
    try { n.gain.disconnect(); } catch { /* already */ }
    stopAll(n.stream);
  }

  soundState(id) {
    const n = this.sounds.get(id);
    if (!n) return 'off';
    if (n.error) return 'error';
    if (n.opening) return 'opening';
    // 'held': open, and out of the mix while guests are heard here.
    return this.shut(n) ? 'held' : 'live';
  }

  /** Every sound of the setup as it is now, for the live log: { mode, sounds: [{ kind, state }] } (@rutba/stream/sound-turns). */
  soundsNow() {
    const state = (s) => {
      if (!s.live) return 'off';
      if (s.muted) return 'muted';
      const at = this.soundState(s.id);
      return at === 'live' ? 'on' : at;
    };
    return { mode: this.mode || 'off', sounds: (this.asked || []).map((s) => ({ kind: s.kind, state: state(s) })) };
  }

  soundError(id) { return this.sounds.get(id)?.error || null; }

  /** A meter's reading, 0 to 1: a sound's id, or 'out' for what is recorded. */
  level(id) { return levelOf(this.sounds.get(id)?.analyser, this.bins); }

  /** How loud what is sent is just now, guests and all, 0 to 1: nothing at all is a sound that gives nothing. */
  sentLevel() {
    if (!this.ctx) return 0;
    if (!this.sentMeter) {
      this.sentMeter = this.ctx.createAnalyser();
      this.sentMeter.fftSize = 2048;
      this.ctx.createMediaStreamSource(this.sent.stream).connect(this.sentMeter);
    }
    return levelOf(this.sentMeter, this.bins);
  }

  /**
   * Music while Sound is on Music: the person's own file, played round, or a
   * quiet chord made here when there is none.
   */
  async syncMusic(stack) {
    const want = stack.sound === 'music' ? (stack.music || 'built-in') : null;
    if (this.music?.what === want) return;
    this.stopMusic();
    if (!want) return;
    const ctx = this.audio();
    const gain = ctx.createGain();
    gain.gain.value = 0.35;
    gain.connect(this.out);
    const m = { what: want, gain, nodes: [], el: null, url: null };
    this.music = m;
    if (want === 'built-in') {
      // A soft major chord, slowly breathing, so the stream is not silent.
      const lfo = ctx.createOscillator();
      lfo.frequency.value = 0.1;
      const depth = ctx.createGain();
      depth.gain.value = 0.04;
      lfo.connect(depth);
      depth.connect(gain.gain);
      for (const f of [220, 277.18, 329.63, 440]) {
        const o = ctx.createOscillator();
        o.type = 'sine';
        o.frequency.value = f;
        const g = ctx.createGain();
        g.gain.value = 0.06;
        o.connect(g);
        g.connect(gain);
        o.start();
        m.nodes.push(o, g);
      }
      lfo.start();
      m.nodes.push(lfo, depth);
      return;
    }
    try {
      const { bytes } = await this.shell.fs.read({ path: want });
      if (this.music !== m) return;
      m.url = URL.createObjectURL(new Blob([bytes]));
      const el = new Audio(m.url);
      el.loop = true;
      m.el = el;
      const src = ctx.createMediaElementSource(el);
      src.connect(gain);
      m.nodes.push(src);
      await el.play();
    } catch { /* no music: the output stays quiet */ }
  }

  stopMusic() {
    const m = this.music;
    this.music = null;
    if (!m) return;
    try { m.el?.pause(); } catch { /* stopped */ }
    for (const n of m.nodes) { try { n.stop?.(); } catch { /* stopped */ } try { n.disconnect(); } catch { /* already */ } }
    try { m.gain.disconnect(); } catch { /* already */ }
    if (m.url) URL.revokeObjectURL(m.url);
  }

  /* ── spoken lines (D-2026-11-13-31) ────────────────────────────────── */

  /** The line a title's band shows in place of its own words, or none (null). */
  setSpokenLine(id, text, typing = null) {
    if (text) this.spokenLines.set(id, String(text));
    else this.spokenLines.delete(id);
    // By the typewriter: how its letters come in, from now (spoken.js studioTyping).
    if (text && typing) this.spokenTypings.set(id, { ...typing, at: performance.now() });
    else this.spokenTypings.delete(id);
  }

  spokenLine(id) { return this.spokenLines.get(id) || null; }

  /** How a band's line types in ({ at, lead, cps }), or null when it is shown whole. */
  spokenTyping(id) { return this.spokenTypings.get(id) || null; }

  /**
   * A line's voice into the one output, as the sounds go: heard by the
   * recording and the stream while Sound is on, never sent to the speakers.
   * Answers true when it has played to its end, false when it was stopped.
   */
  speak(samples, rate = 24000) {
    this.stopSpeaking();
    const ctx = this.audio();
    const data = samples instanceof Float32Array ? samples : Float32Array.from(samples || []);
    const buffer = ctx.createBuffer(1, Math.max(1, data.length), rate || 24000);
    buffer.copyToChannel(data, 0);
    const src = ctx.createBufferSource();
    src.buffer = buffer;
    const gain = ctx.createGain();
    src.connect(gain);
    // Counted when it reaches the output: a recording that hears it keeps its sound (Program.heardIn).
    if (this.mode === 'on') { gain.connect(this.out); this.spoken = (this.spoken || 0) + 1; }
    // Heard on this computer too when the person asked to hear it (2.26.1, the owner: "there should be a way
    // for user to hear what is being recorded"). Off unless asked: a microphone near the speakers hears it.
    if (this.hearSpoken) gain.connect(ctx.destination);
    const me = { src, gain, done: null };
    this.speaking = me;
    return new Promise((resolve) => {
      me.done = resolve;
      src.onended = () => {
        try { gain.disconnect(); } catch { /* already */ }
        if (this.speaking === me) this.speaking = null;
        resolve(!me.stopped);
      };
      src.start();
    });
  }

  /** Whether a line's voice also plays on this computer's speakers, from the next line said. */
  setHearSpoken(on) { this.hearSpoken = Boolean(on); }

  stopSpeaking() {
    const me = this.speaking;
    this.speaking = null;
    if (!me) return;
    me.stopped = true;
    try { me.src.stop(); } catch { /* not started or ended */ }
    try { me.gain.disconnect(); } catch { /* already */ }
    me.done?.(false);
  }

  /** Whether anything is heard: a started sound with Sound on, a line being spoken, or music. */
  heard() {
    if (this.mode === 'music') return true;
    if (this.mode !== 'on') return false;
    if (this.speaking || this.spokenReady) return true;
    for (const n of this.sounds.values()) if (n.src && n.gain.gain.value > 0 && !this.shut(n)) return true;
    return this.guests.heard();
  }

  /** The sound recordings and streams take: the one output (the argument is the old rig's, and is not read). */
  mix() {
    this.audio();
    return this.sent.stream.getAudioTracks()[0] || null;
  }

  silence() {
    const ctx = this.audio();
    const src = ctx.createConstantSource();
    src.offset.value = 0;
    const dest = ctx.createMediaStreamDestination();
    src.connect(dest);
    src.start();
    return dest.stream.getAudioTracks()[0] || null;
  }

  /** The microphones there are, and the cameras, by name. */
  static async devices() {
    try {
      const all = await navigator.mediaDevices.enumerateDevices();
      return {
        // Before the first permission the devices have no names, and nothing can be said to be missing.
        labelled: all.every((d) => Boolean(d.label)),
        cameras: all.filter((d) => d.kind === 'videoinput').map((d, i) => ({ id: d.deviceId, name: d.label || t('studio.camera-n', { n: i + 1 }), group: d.groupId || '' })),
        mics: all.filter((d) => d.kind === 'audioinput' && d.deviceId !== 'default' && d.deviceId !== 'communications').map((d, i) => ({ id: d.deviceId, name: d.label || t('studio.media.microphone-n', { n: i + 1 }), group: d.groupId || '' })),
      };
    } catch {
      return { cameras: [], mics: [], labelled: false };
    }
  }

  dispose() {
    this.disposed = true;
    this.stopSpeaking();
    this.spokenLines.clear();
    this.spokenTypings.clear();
    this.web.dispose();
    this.cams.dispose();
    this.guests.dispose();
    for (const key of [...this.captures.keys()]) this.close(key);
    for (const id of [...this.sounds.keys()]) this.unplug(id);
    this.stopMusic();
    for (const e of this.images.values()) if (e.url) URL.revokeObjectURL(e.url);
    this.images.clear();
    try { this.ctx?.close(); } catch { /* closed */ }
    this.ctx = null;
  }
}
