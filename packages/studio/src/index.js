/**
 * @rutba/video — turn a post's still images into a short video with the
 * post text typed over it, using only what a browser engine already ships.
 *
 * Every frame is painted onto a <canvas>; the canvas' captureStream() is fed to
 * a MediaRecorder, with an optional music track muxed in. No ffmpeg, no
 * server-side render farm, and no dependencies of any kind.
 *
 * TWO HOSTS, ONE RENDERER. apps/studio runs this in a page, where the operator
 * scrubs and previews; the render worker (estate workers tier, workers/studio-render) runs it unattended to produce the file.
 * Nothing in here may assume either — so there is no framework, no app config,
 * and above all no hardcoded transport: every caller passes its own
 * `fetchMedia(url) => Promise<Blob>`. That single seam is what lets one file
 * serve both, because the two hosts fetch media in genuinely different ways (a
 * page must go through a same-origin proxy or the canvas is tainted; a worker
 * holds a service credential and can read the media namespace directly).
 *
 * DO NOT COLLAPSE THAT SEAM. It reads like indirection for its own sake right
 * up until the second host exists. It was originally there for an Electron
 * desktop poster, which has since been retired; the pair it serves now is the
 * editor and the render worker, and the reason is the same one it always was.
 *
 * EVERYTHING IS A LAYER. A photo is a layer, the caption is a layer, the logo
 * and the QR are layers — and a sound is a layer too. Every layer carries the
 * same envelope: order (z), timing (start/end on the video's clock), entry and
 * exit (fade / slide / zoom / push, applied around the painter), fractional
 * geometry where it applies, and state (visible, named). Legacy options
 * compile into this stack in compileLayers — options are sugar, layers are
 * truth — which is why every pre-layer recipe keeps rendering identically.
 *
 * WHAT CALLERS MUST KNOW
 * - Rendering is REAL TIME: a 30-second video takes 30 seconds.
 * - The canvas must belong to a live document. Where the document is not being
 *   composited some browser APIs stall, which is why the render loop is driven
 *   by a timer rather than requestAnimationFrame, and why images are decoded
 *   with createImageBitmap rather than HTMLImageElement.decode().
 * - Images MUST arrive as blobs from fetchMedia. Drawing a cross-origin image
 *   taints the canvas and captureStream() then throws SecurityError.
 */

import { soundRate, stretchedBuffer } from './stretch.js';
import { QUALITY_BPP } from './presets.js';
import { warpPixels, quadBounds } from './warp.js';

// ── output shapes ────────────────────────────────────────────────────────────

export const ASPECTS = {
    vertical: { key: 'vertical', label: 'Vertical 9:16', hint: 'Reels · Shorts · TikTok · Status', width: 1080, height: 1920 },
    square: { key: 'square', label: 'Square 1:1', hint: 'Instagram & Facebook feed', width: 1080, height: 1080 },
    landscape: { key: 'landscape', label: 'Landscape 16:9', hint: 'YouTube · LinkedIn · X', width: 1920, height: 1080 },
};

export const THEMES = {
    dark: { key: 'dark', label: 'Dark', bg: '#0d0b14', scrim: 'rgba(8,6,14,0.72)', text: '#ffffff', dim: 'rgba(255,255,255,0.62)', accent: '#ffc107' },
    light: { key: 'light', label: 'Light', bg: '#f4f4f6', scrim: 'rgba(255,255,255,0.86)', text: '#141118', dim: 'rgba(20,17,24,0.6)', accent: '#d6336c' },
};

export const DEFAULTS = {
    aspect: 'vertical',
    theme: 'dark',
    fps: 30,
    secondsPerImage: 3.5,
    fadeSeconds: 0.7,
    charsPerSecond: 16,
    leadInSeconds: 0.8,
    tailSeconds: 1.8,
    maxSeconds: 60,
    kenBurns: true,
    fit: 'blur', // 'blur' = whole image, blurred fill behind · 'cover' = fill the frame, cropped
    // How one image hands over to the next. 'fade' is the legacy crossfade;
    // 'cut' is a hard cut (no overlap at all).
    transition: 'fade', // 'fade' | 'cut' | 'slide' | 'push' | 'zoom'
    // Branded end card: theme background + logo + a line of text, appended to
    // the timeline. 0 = off (and off is what every stored recipe predates).
    outroSeconds: 0,
    outroText: '', // falls back to `footer`
    // The open/close dip to black (white on the light theme).
    edgeFadeSeconds: 0.45,
    showTitle: true,
    titleSeconds: 3.2,
    showProgress: true,
    textPosition: 'bottom', // 'bottom' | 'middle'
    captionStyle: 'box', // 'box' (scrim panel) | 'bare' (shadowed text, no panel)
    fontScale: 1,
    quality: 'high', // 'high' | 'medium' | 'low'
    footer: '',
    // Brand mark, taken from the site settings row for this app.
    showLogo: true,
    logoPosition: 'top-right', // top-left | top-right | bottom-left | bottom-right
    logoScale: 0.16, // fraction of the frame width
    logoOpacity: 0.92,
    // Music. `audioMode` decides where the track comes from; the track itself is
    // handed to renderVideo, not stored here.
    audioMode: 'none', // 'none' | 'pick' | 'random'
    audioTrackId: null, // media-library file id when audioMode === 'pick'
    audioVolume: 0.7,
    audioFadeIn: 1.2,
    audioFadeOut: 1.6,
    audioRandomStart: true, // start a random distance into the track
};


// Throwaway recording that brings the encoder up before the real take starts.
// See primeEncoder.
const PRIME_FRAMES = 8;
const PRIME_SLICE_MS = 100;

const FONT_STACK = '"Segoe UI", system-ui, Roboto, "Helvetica Neue", Arial, sans-serif';

/**
 * A text layer's canvas font: its weight and size, in its own family when it
 * names one (a brand kit's font), the stack after it for any letter the
 * family does not have (Urdu, Arabic and Hindi in a Latin face fall through
 * to a face that has them, so a brand font never draws boxes).
 */
export function fontCss(weight, sizePx, family = '') {
    const name = String(family || '').replace(/["\\]/g, '').trim();
    return `${weight || 600} ${sizePx}px ${name ? `"${name}", ` : ''}${FONT_STACK}`;
}

/**
 * Whether a face is a Nastaliq one, Urdu's own style (S37): its letters climb
 * and fall far further than a Latin face's, so its lines stand further apart.
 */
export const isNastaliq = (family) => /nasta(?:liq|leeq)/i.test(String(family || ''));

/** Lines in a Nastaliq face: nearly twice its size apart, or they touch. */
const NASTALIQ_GAP = 1.9;

/** The space from one line to the next, by the size, for a face: `gap`, or more for a Nastaliq face. */
export const lineGapOf = (family, gap) => (isNastaliq(family) ? Math.max(gap, NASTALIQ_GAP) : gap);

/** A text layer's lines: its words split where they break, one line at least. */
const textLines = (text) => String(text ?? '').split(/\r?\n/);

/** The space from one line of a text layer to the next, by its size. */
const LINE_GAP = 1.25;

// ── capability probing ───────────────────────────────────────────────────────

// H.264 in MP4 first: every platform accepts it, and several reject WebM
// outright. Chrome only grew MP4 recording recently, so WebM stays as the
// fallback rather than the target.
//
// The audio list is separate rather than "the video list plus a codec": a
// container string that names only a video codec can be reported as supported
// and then drop the audio track on the floor, which is how you end up with a
// silent file and no error to explain it.
//
// H.264 as avc3 ahead of avc1: avc3's key frames carry the picture's
// parameter sets, so an encoder that starts again part way (a new size, or
// perhaps another encoder taking over on a busy machine; not reproduced)
// still leaves frames that decode. avc1 keeps only the first set in the header, and the frames after
// such a change do not decode (gate entry L.0002, 14 Nov 2026). avc1 stays
// for a browser without avc3.
const MIME_CANDIDATES = [
    'video/mp4;codecs=avc3.42E01E',
    'video/mp4;codecs=avc3',
    'video/mp4;codecs=avc1.42E01E',
    'video/mp4;codecs=avc1',
    'video/mp4',
    'video/webm;codecs=vp9',
    'video/webm;codecs=vp8',
    'video/webm',
];

const MIME_CANDIDATES_AV = [
    'video/mp4;codecs=avc3.42E01E,mp4a.40.2',
    'video/mp4;codecs=avc3,mp4a.40.2',
    'video/mp4;codecs=avc1.42E01E,mp4a.40.2',
    'video/mp4;codecs=avc1,mp4a.40.2',
    'video/mp4',
    'video/webm;codecs=vp9,opus',
    'video/webm;codecs=vp8,opus',
    'video/webm',
];

export function pickMimeType(withAudio = false, Recorder = typeof MediaRecorder !== 'undefined' ? MediaRecorder : null) {
    if (!Recorder) return null;
    for (const m of (withAudio ? MIME_CANDIDATES_AV : MIME_CANDIDATES)) {
        try { if (Recorder.isTypeSupported(m)) return m; } catch { /* keep looking */ }
    }
    return null;
}

export function extensionFor(mimeType) {
    return /mp4/i.test(mimeType || '') ? 'mp4' : 'webm';
}

/** Why video making is unavailable here, or null when it works. */
export function unsupportedReason() {
    if (typeof document === 'undefined') return null; // SSR — decided in the browser
    if (typeof MediaRecorder === 'undefined') return 'This browser has no MediaRecorder, so it cannot encode video. Use Chrome or Edge.';
    const c = document.createElement('canvas');
    if (typeof c.captureStream !== 'function') return 'This browser cannot capture a canvas as video. Use Chrome or Edge.';
    if (!pickMimeType()) return 'This browser exposes no video codec that MediaRecorder can use. Use Chrome or Edge.';
    return null;
}

// ── media loading ────────────────────────────────────────────────────────────

/** Media items on a post that are actually still images. */
export function imageItems(post) {
    const out = [];
    const push = (m) => {
        if (!m || !m.url) return;
        const isImage = /^image\//i.test(m.mime || '') || /\.(jpe?g|png|webp|gif|avif)(\?|$)/i.test(m.url);
        if (!isImage) return;
        if (out.some((x) => x.id === m.id)) return;
        out.push(m);
    };
    if (post?.cover) push(post.cover);
    (post?.media || []).forEach(push);
    return out;
}

/** True when a media file is a video, by mime or — failing that — by extension.
 *  A KNOWN non-video mime settles it: `.webm` is a container both audio and
 *  video use, so a recorded voice-over would otherwise read as a video. */
export function isVideoFile(m) {
    const mime = m?.mime || '';
    if (/^video\//i.test(mime)) return true;
    if (/^(audio|image|text)\//i.test(mime)) return false;
    return /\.(mp4|mov|webm|m4v)(\?|$)/i.test(m?.url || '');
}

/** True when a post carries a video — attached or sitting in its gallery. */
export function hasVideo(post) {
    return (post?.video || []).length > 0 || (post?.media || []).some(isVideoFile);
}

/** True when a post has stills and nothing that is already a video. */
export function isImageOnly(post) {
    return !hasVideo(post) && imageItems(post).length > 0;
}

/**
 * Load images as blobs through our own proxy so the canvas stays untainted.
 * Returns the ones that loaded plus a list of the ones that didn't — a single
 * dead URL must not sink the whole video.
 */
/**
 * The host's media transport. Set once at startup with configureMediaFetch, or
 * passed per call. Kept as a seam rather than a hardcoded fetch because the two
 * hosts genuinely differ: the editor page has to route through a same-origin
 * proxy to keep the canvas untainted, while a render worker reads the media
 * namespace directly with its own credential.
 */
let _fetchMedia = null;

/** Install the default `fetchMedia(url, { signal }) => Promise<Blob>`. */
export function configureMediaFetch(fn) {
    _fetchMedia = typeof fn === 'function' ? fn : null;
}

function mediaFetcher(override) {
    const fn = override || _fetchMedia;
    if (!fn) {
        throw new Error(
            'video-maker has no media transport. Call configureMediaFetch(fn) at startup, '
            + 'or pass { fetchMedia } to the load call.',
        );
    }
    return fn;
}

/**
 * One image, via the proxy, decoded and ready to draw.
 *
 * createImageBitmap first: it decodes off the main thread and, unlike
 * HTMLImageElement.decode(), does not depend on the document being rendered —
 * decode() can hang indefinitely when the page is not compositing, which would
 * wedge an unattended batch with no error to show for it. The <img> path stays
 * as a fallback for browsers without it, on a timeout for the same reason.
 */
export async function loadImage(url, { signal, timeoutMs = 20000, fetchMedia } = {}) {
    const blob = await mediaFetcher(fetchMedia)(url, { signal });
    const objectUrl = URL.createObjectURL(blob);

    if (typeof createImageBitmap === 'function') {
        try {
            const bmp = await createImageBitmap(blob);
            return { img: bmp, width: bmp.width, height: bmp.height, objectUrl, url };
        } catch { /* fall through to the <img> path */ }
    }

    const img = new Image();
    await new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('timed out decoding the image')), timeoutMs);
        img.onload = () => { clearTimeout(timer); resolve(); };
        img.onerror = () => { clearTimeout(timer); reject(new Error('the browser could not decode this image')); };
        img.src = objectUrl;
    });
    return { img, width: img.naturalWidth, height: img.naturalHeight, objectUrl, url };
}

export async function loadImages(urls, { onProgress, signal, fetchMedia } = {}) {
    const images = [];
    const failures = [];
    for (let i = 0; i < urls.length; i++) {
        if (signal?.aborted) throw new DOMException('Cancelled', 'AbortError');
        const url = urls[i];
        try {
            images.push(await loadImage(url, { signal, fetchMedia }));
        } catch (err) {
            if (err?.name === 'AbortError') throw err;
            failures.push({ url, error: err?.message || String(err) });
        }
        onProgress?.((i + 1) / urls.length);
    }
    return { images, failures };
}

// ── audio ────────────────────────────────────────────────────────────────────

// One context for decoding, previewing and recording. AudioBuffers are bound to
// the context that decoded them, so sharing it keeps a previewed track usable by
// the recorder without a second decode.
let _audioCtx = null;
export function audioContext() {
    if (typeof window === 'undefined') return null;
    const Ctor = window.AudioContext || window.webkitAudioContext;
    if (!Ctor) return null;
    if (!_audioCtx) _audioCtx = new Ctor();
    return _audioCtx;
}

/** Decode a music track through the proxy. Returns an AudioBuffer. */
export async function loadAudioTrack(url, { signal, fetchMedia } = {}) {
    const ctx = audioContext();
    if (!ctx) throw new Error('This browser has no Web Audio support, so music cannot be added.');
    const blob = await mediaFetcher(fetchMedia)(url, { signal });
    const bytes = await blob.arrayBuffer();
    // Callback form as well as promise form: Safari still only implements the
    // callback signature, and returns undefined from the promise one.
    return await new Promise((resolve, reject) => {
        const p = ctx.decodeAudioData(bytes, resolve, reject);
        if (p && typeof p.then === 'function') p.then(resolve, reject);
    });
}

/** True when a media-library file is a music track we can use. Mime decides
 *  when there is one — see isVideoFile for why the extension cannot. */
export function isAudioFile(file) {
    const mime = file?.mime || '';
    if (/^audio\//i.test(mime)) return true;
    if (/^(video|image|text)\//i.test(mime)) return false;
    return /\.(mp3|m4a|aac|wav|ogg|opus|flac|weba)(\?|$)/i.test(file?.url || file?.name || '');
}

/**
 * A video clip, via the same transport as images (blob → object url, so the
 * canvas stays untainted), decoded into a <video> element ready to draw.
 * Muted always — a clip's SOUND is its own sound layer on the same url, so
 * the two are placed and trimmed separately on the timeline.
 */
export async function loadVideo(url, { signal, fetchMedia, timeoutMs = 30000 } = {}) {
    const blob = await mediaFetcher(fetchMedia)(url, { signal });
    const objectUrl = URL.createObjectURL(blob);
    const el = document.createElement('video');
    el.muted = true;
    el.playsInline = true;
    el.preload = 'auto';
    el.src = objectUrl;
    await new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('timed out decoding the video')), timeoutMs);
        el.onloadeddata = () => { clearTimeout(timer); resolve(); };
        el.onerror = () => { clearTimeout(timer); reject(new Error('the browser could not decode this video')); };
    });
    // `img` aliases the element so every drawImage path that takes an entry
    // (insets, cover fits) works for photos and videos alike.
    return { el, img: el, width: el.videoWidth, height: el.videoHeight, duration: el.duration, objectUrl, url };
}

/** Release a plan's video map (or an array of entries). */
export function releaseVideos(videos) {
    const list = Array.isArray(videos) ? videos : Object.values(videos || {});
    for (const v of list) {
        try { v.el.pause(); v.el.removeAttribute('src'); v.el.load(); } catch { /* already gone */ }
        try { URL.revokeObjectURL(v.objectUrl); } catch { /* already gone */ }
    }
}

export function releaseImages(images) {
    (images || []).forEach((i) => {
        try { URL.revokeObjectURL(i.objectUrl); } catch { /* already gone */ }
        // ImageBitmaps hold decoded pixels outside the JS heap; a batch over a
        // few hundred posts leaks steadily without this.
        try { i.img?.close?.(); } catch { /* not a bitmap */ }
    });
}

// ── text layout ──────────────────────────────────────────────────────────────

/**
 * Wrap `text` to `maxWidth` ONCE, up front, recording each line as a slice of
 * the source string. Laying out the full text before any of it is revealed is
 * what stops the lines re-flowing while they type: wrapping the partial text
 * each frame makes every word jump to a new place the moment it completes.
 */
function layoutLines(ctx, text, maxWidth) {
    const src = String(text || '').replace(/\r\n/g, '\n');
    const lines = [];

    const hardSplit = (start, end) => {
        // A single "word" wider than the line (a long URL) — break it by character.
        let s = start;
        for (let i = start + 1; i <= end; i++) {
            if (ctx.measureText(src.slice(s, i)).width > maxWidth && i - 1 > s) {
                lines.push({ start: s, end: i - 1 });
                s = i - 1;
            }
        }
        return s;
    };

    let cursor = 0;
    while (cursor <= src.length) {
        let nl = src.indexOf('\n', cursor);
        const paraEnd = nl === -1 ? src.length : nl;
        const para = src.slice(cursor, paraEnd);

        if (!para.trim()) {
            lines.push({ start: cursor, end: Math.min(paraEnd + 1, src.length) });
        } else {
            const words = [];
            const re = /\S+\s*/g;
            let m;
            while ((m = re.exec(para))) words.push({ start: cursor + m.index, end: cursor + m.index + m[0].length });

            let cur = null;
            for (const w of words) {
                if (!cur) {
                    if (ctx.measureText(src.slice(w.start, w.end).trimEnd()).width > maxWidth) {
                        const rest = hardSplit(w.start, w.end);
                        cur = { start: rest, end: w.end };
                    } else {
                        cur = { start: w.start, end: w.end };
                    }
                    continue;
                }
                const trial = src.slice(cur.start, w.end).trimEnd();
                if (ctx.measureText(trial).width > maxWidth) {
                    lines.push(cur);
                    if (ctx.measureText(src.slice(w.start, w.end).trimEnd()).width > maxWidth) {
                        const rest = hardSplit(w.start, w.end);
                        cur = { start: rest, end: w.end };
                    } else {
                        cur = { start: w.start, end: w.end };
                    }
                } else {
                    cur = { start: cur.start, end: w.end };
                }
            }
            // Swallow the paragraph's newline into the last line so the reveal
            // counter doesn't stall for a frame on an invisible character.
            if (cur) lines.push({ start: cur.start, end: Math.min(paraEnd + 1, src.length) });
        }

        if (nl === -1) break;
        cursor = nl + 1;
    }
    return lines.length ? lines : [{ start: 0, end: 0 }];
}

// ── plan ─────────────────────────────────────────────────────────────────────

/**
 * Everything the painter needs, worked out once: canvas size, fonts, wrapped
 * lines, per-image time slots, total duration.
 *
 * Duration is the longer of "enough time for the images" and "enough time to
 * type the whole text", so the caption always finishes. If the text alone would
 * blow past maxSeconds the typing speeds up to fit rather than getting cut off
 * mid-sentence — `plan.spedUp` says so, and the UI reports it.
 */
export function buildPlan({ canvas, images, title, body, logo, options, layerPatches, context, assets, videos }) {
    const opts = { ...DEFAULTS, ...(options || {}) };
    const aspect = ASPECTS[opts.aspect] || ASPECTS.vertical;
    // An export preset may ask for a frame of its own size (a small one for
    // email); every layer is in fractions of the frame, so it draws the same
    // at any size. Even numbers, as encoders want.
    const frame = opts.frame && Number(opts.frame.width) > 1 && Number(opts.frame.height) > 1 ? opts.frame : null;
    const W = frame ? Math.max(2, Math.round(Number(frame.width) / 2) * 2) : aspect.width;
    const H = frame ? Math.max(2, Math.round(Number(frame.height) / 2) * 2) : aspect.height;
    canvas.width = W;
    canvas.height = H;

    const ctx = canvas.getContext('2d');
    const theme = THEMES[opts.theme] || THEMES.dark;

    const bodySize = Math.round(W * 0.046 * (opts.fontScale || 1));
    const lineHeight = Math.round(bodySize * 1.34);
    const titleSize = Math.round(W * 0.058 * (opts.fontScale || 1));
    const margin = Math.round(W * 0.062);
    const pad = Math.round(W * 0.038);
    const textWidth = W - margin * 2 - pad * 2;

    ctx.font = `500 ${bodySize}px ${FONT_STACK}`;
    const text = String(body || '').trim();
    const lines = layoutLines(ctx, text, textWidth);
    // Urdu/Arabic (and Hebrew) captions lay out right-to-left. Shaping itself
    // comes from the OS text stack; what the painters must flip is the anchor
    // edge and the canvas direction, or punctuation lands on the wrong side.
    const rtl = /[֐-ࣿﭐ-﷿ﹰ-ﻼ]/.test(text);

    const bandFraction = opts.aspect === 'vertical' ? 0.32 : 0.38;
    const maxVisibleLines = Math.max(2, Math.min(9, Math.floor((H * bandFraction - pad * 2) / lineHeight)));

    const count = Math.max(1, images.length);
    // A hard cut is "no overlap at all" — the rest of the slot math needs no
    // other change, which is the point of expressing it through `fade`.
    const fade = count > 1 && opts.transition !== 'cut' ? Math.min(opts.fadeSeconds, opts.secondsPerImage * 0.5) : 0;
    // Per-image durations (the studio's image strip). Uniform when absent —
    // and the uniform case must reduce to the exact legacy arithmetic.
    const per = Array.isArray(opts.perImageSeconds) && opts.perImageSeconds.length === count
        ? opts.perImageSeconds.map((s) => Math.max(0.5, Number(s) || opts.secondsPerImage))
        : null;
    const imagesDuration = per ? per.reduce((a, b) => a + b, 0) : count * opts.secondsPerImage;

    // The outro card is APPENDED to the content: images and typing get the
    // budget that remains under maxSeconds, so the total still honours the cap.
    const outro = Math.max(0, Math.min(Number(opts.outroSeconds) || 0, 6));
    const contentMax = Math.max(3, opts.maxSeconds - outro);

    const totalChars = text.length;
    let cps = Math.max(1, opts.charsPerSecond);
    let needed = opts.leadInSeconds + totalChars / cps + opts.tailSeconds;
    let spedUp = false;
    if (needed > contentMax) {
        const typingWindow = Math.max(1, contentMax - opts.leadInSeconds - opts.tailSeconds);
        cps = totalChars / typingWindow;
        needed = contentMax;
        spedUp = true;
    }
    // A BARE plan is an editor's project (the Video app): no slideshow, no
    // caption, no chrome, and as long as its layers run: the last window's
    // end, not a duration worked out from photos and typing.
    const projectEnd = opts.bare ? layersEnd(layerPatches) : 0;
    const contentDuration = opts.bare
        ? projectEnd
        : Math.max(3, Math.min(contentMax, Math.max(imagesDuration, needed)));
    const duration = opts.bare ? projectEnd : contentDuration + outro;

    // Images stretch to fill whatever duration the text demanded, each taking
    // its share of the usable window (equal shares without per-image seconds —
    // in which case this IS the legacy slot math). The outro's tail is NOT
    // theirs to fill.
    const usable = contentDuration - fade;
    const slot = usable / count;
    const shares = per ? per.map((s) => s / imagesDuration) : null;
    let cum = 0;
    const slots = Array.from({ length: count }, (_, i) => {
        const width = shares ? usable * shares[i] : slot;
        const start = shares ? cum : i * slot;
        cum += width;
        return { start, end: Math.min(contentDuration, start + width + fade) };
    });
    // The last image holds under the outro card's fade-in rather than dropping
    // to a bare background a beat before the card lands.
    if (outro > 0) slots[count - 1].end = duration;

    const bitrate = Number(opts.bitrate) > 0
        ? Math.round(Number(opts.bitrate))
        : Math.round(W * H * opts.fps * (QUALITY_BPP[opts.quality] ?? QUALITY_BPP.high));

    const plan = {
        opts, theme, W, H, fps: opts.fps, duration, bitrate,
        contentDuration, outroSeconds: outro,
        images, slots, fade,
        logo: opts.showLogo ? (logo || null) : null,
        title: String(title || '').trim(),
        text, lines, totalChars, cps, rtl,
        bodySize, lineHeight, titleSize, margin, pad, textWidth, maxVisibleLines,
        spedUp,
        secondsPerImageEffective: slot,
    };

    // Shared geometry the slideshow and gradient painters both need: the band
    // the caption owns, and the stage the photos are fitted into above it.
    plan.captionBandH = Math.round(maxVisibleLines * lineHeight + pad * 2 + margin);
    plan.stageRect = opts.textPosition === 'middle'
        ? { x: margin * 0.4, y: margin * 0.6, w: W - margin * 0.8, h: H - margin * 1.2 }
        : { x: margin * 0.4, y: margin * 0.6, w: W - margin * 0.8, h: H - plan.captionBandH - margin * 0.6 };

    // Render-time data for {token} layers: prices, product names, storefront
    // urls. Supplied fresh by each host, never stored — that is what keeps a
    // "{price}" chip honest when the price changes after the recipe was saved.
    plan.context = context && typeof context === 'object' ? context : {};

    // Pre-loaded bitmaps for appended image layers (a second logo, a
    // watermark), keyed by the url the recipe stores. Loading is the host's
    // job — compile is synchronous and must stay that way.
    plan.assets = assets && typeof assets === 'object' ? assets : {};

    // Pre-loaded <video> entries for video layers (loadVideo), keyed by url.
    // Same contract as assets: hosts load, compile stays synchronous, and a
    // missing entry degrades that layer to not drawing.
    plan.videos = videos && typeof videos === 'object' ? videos : {};

    plan.layers = compileLayers(plan);
    if (Array.isArray(layerPatches) && layerPatches.length) applyLayerPatches(plan, layerPatches);
    return plan;
}

/**
 * Where the last timed layer of a patch list ends: a bare plan's duration.
 * Never shorter than half a second, so an empty project still has a clock.
 */
export function layersEnd(patches) {
    let end = 0;
    for (const p of Array.isArray(patches) ? patches : []) {
        const e = Number(p?.timing?.end);
        if (p && Number.isFinite(e) && e > end) end = e;
    }
    return Math.max(0.5, end);
}

/**
 * Substitute {token} placeholders from plan.context. `missing` is true when a
 * referenced token has no value — the caller hides the layer, because "Rs
 * {price}" on a video is worse than no price chip at all.
 */
function resolveTokens(str, context) {
    let missing = false;
    const text = String(str || '').replace(/\{(\w+)\}/g, (_, key) => {
        const v = context?.[key];
        if (v === undefined || v === null || String(v).trim() === '') { missing = true; return ''; }
        return String(v);
    });
    return { text, missing };
}

/**
 * Apply stored layer customizations to a compiled plan — the persistence
 * format templates and per-post recipes use. Two kinds of entry:
 *
 *   { id: 'logo', visible: false }            — patch a compiled layer by id
 *   { id: 'promo', type: 'text', text: 'SALE',
 *     fx: 0.5, fy: 0.08, sizeFrac: 0.05, ... } — append a new layer
 *
 * Stored geometry is FRACTIONAL (fx/fy/fw of the frame, sizeFrac of the
 * width) so one recipe renders correctly at any aspect; it resolves to pixels
 * here, keeping the painters' compile-time-pixels contract. Color accepts the
 * theme tokens 'text' | 'dim' | 'accent' or any CSS color. Unknown types are
 * kept but skipped by paintFrame, so a recipe from a NEWER renderer degrades
 * to "that layer doesn't draw" instead of breaking the whole video.
 */
export function applyLayerPatches(plan, patches) {
    const { W, H, theme } = plan;
    const themeColor = (c, fallback) => (c === 'text' ? theme.text : c === 'dim' ? theme.dim : c === 'accent' ? theme.accent : (c || fallback));
    // Appended layers land on top of everything already there — the same place
    // the old push-at-the-end put them, now written down as a z.
    const nextZ = () => plan.layers.reduce((m, l) => Math.max(m, l.z || 0), 0) + 10;

    for (const patch of patches) {
        if (!patch || !patch.id) continue;

        // v2 recipes patched the photos as one 'slideshow' layer. The only
        // thing those patches could express was hiding the photos wholesale,
        // so that is what the patch still means — applied to every photo.
        if (patch.id === 'slideshow' && !plan.layers.some((l) => l.id === 'slideshow')) {
            if (patch.visible !== undefined) {
                for (const l of plan.layers) if (l.type === 'photo') l.visible = patch.visible;
            }
            continue;
        }

        const existing = plan.layers.find((l) => l.id === patch.id);

        if (existing) {
            const { id, type, anim, ...rest } = patch;
            Object.assign(existing, rest);
            if (patch.keys !== undefined) existing.keys = sanitizeKeys(patch.keys);
            // The legacy `anim` key is sugar for the envelope now — one
            // mechanism, not two. An explicit enter/exit in the same patch
            // wins over the translation.
            if (anim !== undefined) {
                existing.anim = anim;
                const env = envelopeFromAnim(anim, H);
                if (patch.enter === undefined) existing.enter = env.enter;
                if (patch.exit === undefined) existing.exit = env.exit;
            }
            // Fractional geometry on a patched layer (e.g. a dragged logo or
            // footer) re-resolves against this frame's size.
            if (existing.type === 'image') {
                // A DIFFERENT picture on a compiled image layer — the brand
                // mark swapped for a campaign logo. Object.assign copied the
                // url across but not the bitmap, so re-resolve it here or the
                // layer keeps drawing what it had. An empty url means "back to
                // the compiled source"; an unresolved one hides the layer
                // rather than showing the wrong picture.
                if (patch.url !== undefined) {
                    existing.src = patch.url ? (plan.assets[patch.url] || null) : plan.logo;
                    existing.visible = !!existing.visible && !!existing.src?.img;
                }
                if (patch.crop !== undefined) existing.crop = sanitizeCrop(patch.crop);
                if (patch.fw !== undefined) existing.w = W * patch.fw;
                // A new picture, a new crop or a new zoom all change the drawn
                // ASPECT, so the height follows any of them — not just a resize.
                if (patch.url !== undefined || patch.fw !== undefined || patch.crop !== undefined
                    || patch.zoom !== undefined || patch.panX !== undefined || patch.panY !== undefined) {
                    existing.h = existing.w * srcAspect(existing.src, existing);
                }
                if (patch.fx !== undefined) existing.x = W * patch.fx;
                if (patch.fy !== undefined) existing.y = H * patch.fy;
            } else if (existing.type === 'text') {
                if (patch.fx !== undefined) existing.x = W * patch.fx;
                if (patch.fy !== undefined) existing.y = H * patch.fy;
                if (patch.fontFamily !== undefined) existing.font = fontCss(existing.weight, existing.sizePx || 24, patch.fontFamily);
                if (patch.sizeFrac !== undefined) {
                    // A corner-drag resize on a compiled text layer (the
                    // footer) — the font re-resolves like an appended one's.
                    existing.sizePx = Math.max(10, Math.round(W * patch.sizeFrac));
                    existing.font = fontCss(existing.weight, existing.sizePx, existing.fontFamily);
                }
            } else if (existing.type === 'qr') {
                if (patch.fx !== undefined) existing.x = W * patch.fx;
                if (patch.fy !== undefined) existing.y = H * patch.fy;
                if (patch.fw !== undefined) existing.size = Math.max(60, Math.round(W * patch.fw));
            }
            continue;
        }

        // A registered type compiles itself, with the same tools the built-in
        // branches below use — so an extension layer is fractional, tokened,
        // keyed and z-ordered exactly like a native one rather than almost like
        // one. Checked BEFORE the built-in branches so a type name can never be
        // claimed twice without someone noticing.
        const extDef = LAYER_TYPES.get(patch.type);
        if (extDef?.compile) {
            const compiled = extDef.compile(patch, {
                plan, W, H, theme,
                color: themeColor,
                nextZ,
                keys: sanitizeKeys,
                envelope: (anim) => envelopeFromAnim(anim, H),
                tokens: (text) => resolveTokens(text, plan.context),
                fontStack: FONT_STACK,
            });
            if (compiled) plan.layers.push({ ...compiled, id: patch.id, type: patch.type });
            continue;
        }

        if (patch.type === 'text' && patch.text) {
            const sizePx = Math.max(10, Math.round(W * (patch.sizeFrac || 0.035)));
            const resolved = resolveTokens(patch.text, plan.context);
            const text = resolved.text;
            const env = envelopeFromAnim(patch.anim, H);
            plan.layers.push({
                id: patch.id, type: 'text', text,
                name: patch.name || null,
                // A tokened layer whose data isn't available simply doesn't
                // draw — "Rs " with the price missing must never reach a video.
                visible: patch.visible !== false && !resolved.missing,
                missingToken: resolved.missing,
                timing: patch.timing || null,
                enter: patch.enter || env.enter,
                exit: patch.exit || env.exit,
                z: patch.z ?? nextZ(),
                font: fontCss(patch.weight, sizePx, patch.fontFamily),
                fontFamily: patch.fontFamily || '',
                sizePx,
                color: themeColor(patch.color, theme.text),
                align: patch.align || 'center',
                baseline: patch.baseline || 'top',
                x: W * (patch.fx ?? 0.5),
                y: H * (patch.fy ?? 0.1),
                bg: !!patch.bg || !!patch.pill,
                pillColor: patch.pill === 'accent' ? theme.accent : null,
                anim: patch.anim || 'none',
                rtl: patch.direction === 'rtl'
                    || (patch.direction !== 'ltr' && /[֐-ࣿﭐ-﷿ﹰ-ﻼ]/.test(text)),
                // The source fractions ride along so an editor can round-trip
                // the layer without re-deriving them from pixels.
                fx: patch.fx ?? 0.5, fy: patch.fy ?? 0.1,
                fit: patch.fit === true,
                strike: patch.strike === true,
                sizeFrac: patch.sizeFrac || 0.035,
                weight: patch.weight || 600,
                colorToken: patch.color || 'text',
                direction: patch.direction || 'auto',
                rot: patch.rot || 0,
                keys: sanitizeKeys(patch.keys),
            });
            continue;
        }

        if (patch.type === 'qr') {
            const resolved = resolveTokens(patch.data || '{url}', plan.context);
            const sizePx = Math.max(60, Math.round(W * (patch.fw || 0.22)));
            plan.layers.push({
                id: patch.id, type: 'qr',
                name: patch.name || 'QR code',
                data: resolved.text,
                visible: patch.visible !== false && !resolved.missing && !!resolved.text,
                missingToken: resolved.missing,
                timing: patch.timing || null,
                enter: patch.enter || { kind: 'none', seconds: 0 },
                exit: patch.exit || { kind: 'none', seconds: 0 },
                z: patch.z ?? nextZ(),
                x: W * (patch.fx ?? 0.72), y: H * (patch.fy ?? 0.06),
                size: sizePx,
                fx: patch.fx ?? 0.72, fy: patch.fy ?? 0.06, fw: patch.fw || 0.22,
                rot: patch.rot || 0,
                keys: sanitizeKeys(patch.keys),
            });
            continue;
        }

        // A photo appended a second time — the same picture reappearing later
        // on the clock. It references the loaded image by index, and carries
        // kbIndex so the Ken Burns direction can stay what the original had.
        if (patch.type === 'photo') {
            const idx = Number(patch.index) || 0;
            plan.layers.push({
                id: patch.id, type: 'photo',
                name: patch.name || `Photo ${idx + 1} again`,
                index: idx,
                kbIndex: patch.kbIndex ?? idx,
                visible: patch.visible !== false && !!plan.images[idx],
                timing: patch.timing || null,
                enter: patch.enter || { kind: 'fade', seconds: 0.4 },
                exit: patch.exit || { kind: 'fade', seconds: 0.4 },
                z: patch.z ?? nextZ(),
                // Geometry makes it an INSET (picture-in-picture); without it
                // the copy fills the stage like the original.
                fx: patch.fx, fy: patch.fy, fw: patch.fw, fh: patch.fh,
                kb: patch.kb,
                rot: patch.rot || 0,
                opacity: patch.opacity,
                filter: patch.filter || null,
                crop: sanitizeCrop(patch.crop),
                zoom: patch.zoom, panX: patch.panX, panY: patch.panY,
                keys: sanitizeKeys(patch.keys),
            });
            continue;
        }

        // A second logo / watermark. Its bitmap must already be decoded — the
        // compiled logo covers the common case, anything else arrives through
        // buildPlan({ assets }) keyed by the url the recipe stores.
        if (patch.type === 'image') {
            const src = (patch.src === 'logo' || !patch.url) ? plan.logo : (plan.assets[patch.url] || null);
            const fw = patch.fw || 0.16;
            const w = W * fw;
            const h = src ? w * srcAspect(src, patch) : w;
            plan.layers.push({
                id: patch.id, type: 'image',
                name: patch.name || 'Image',
                src,
                url: patch.url || null,
                visible: patch.visible !== false && !!src?.img,
                timing: patch.timing || null,
                enter: patch.enter || { kind: 'none', seconds: 0 },
                exit: patch.exit || { kind: 'none', seconds: 0 },
                z: patch.z ?? nextZ(),
                x: W * (patch.fx ?? 0.5), y: H * (patch.fy ?? 0.5), w, h,
                opacity: patch.opacity ?? 1,
                filter: patch.filter || null,
                shadow: patch.shadow !== false,
                fx: patch.fx ?? 0.5, fy: patch.fy ?? 0.5, fw,
                rot: patch.rot || 0,
                crop: sanitizeCrop(patch.crop),
                zoom: patch.zoom, panX: patch.panX, panY: patch.panY,
                focusX: focusOf(patch.focusX), focusY: focusOf(patch.focusY),
                keys: sanitizeKeys(patch.keys),
                draggable: true,
            });
            continue;
        }

        // A video clip's VISUAL half. Its audio is a separate sound layer on
        // the same url, so picture and sound trim independently on the
        // timeline. `offset` is where inside the source clip this window
        // starts. Geometry (fx/fy/fw/fh) makes it an inset like a photo;
        // without it the clip covers the frame.
        if (patch.type === 'video') {
            const entry = plan.videos[patch.url] || null;
            plan.layers.push({
                id: patch.id, type: 'video',
                name: patch.name || 'Video',
                url: patch.url || null,
                fileId: patch.fileId ?? null,
                offset: Number(patch.offset) || 0,
                // Faster or slower than recorded: the source read at this many seconds a second.
                speed: Number(patch.speed) > 0 ? Math.max(0.25, Math.min(4, Number(patch.speed))) : 1,
                visible: patch.visible !== false && !!entry,
                timing: patch.timing || null,
                enter: patch.enter || { kind: 'none', seconds: 0 },
                exit: patch.exit || { kind: 'none', seconds: 0 },
                z: patch.z ?? nextZ(),
                fx: patch.fx, fy: patch.fy, fw: patch.fw, fh: patch.fh,
                insetShape: INSET_SHAPES.includes(patch.insetShape) ? patch.insetShape : null,
                rot: patch.rot || 0,
                opacity: patch.opacity,
                filter: patch.filter || null,
                crop: sanitizeCrop(patch.crop),
                zoom: patch.zoom, panX: patch.panX, panY: patch.panY,
                focusX: focusOf(patch.focusX), focusY: focusOf(patch.focusY),
                keys: sanitizeKeys(patch.keys),
            });
            continue;
        }

        // A sound clip. It never paints — the host resolves trackId/url to a
        // decoded buffer and hands renderVideo the clips (see soundLayers /
        // clipFromSoundLayer). enter/exit seconds are its audio fades.
        if (patch.type === 'sound') {
            plan.layers.push({
                id: patch.id, type: 'sound',
                name: patch.name || 'Sound',
                trackId: patch.trackId ?? null,
                url: patch.url || null,
                offset: Number(patch.offset) || 0,
                // Faster or slower than recorded: the source read at this many seconds a second.
                speed: Number(patch.speed) > 0 ? Math.max(0.25, Math.min(4, Number(patch.speed))) : 1,
                // Its pitch moved by this many semitones, and whether a speed leaves the pitch as it was.
                pitch: Math.max(-12, Math.min(12, Number(patch.pitch) || 0)),
                keepPitch: patch.keepPitch !== false,
                volume: patch.volume ?? null, // null = the host's default
                // How this clip meets OTHER audio it overlaps: 'mix' sums
                // (the default), 'duck' dips the rest while it plays, 'solo'
                // silences the rest entirely.
                mix: patch.mix || 'mix',
                loop: !!patch.loop,
                visible: patch.visible !== false,
                timing: patch.timing || null,
                enter: patch.enter || { kind: 'fade', seconds: 0 },
                exit: patch.exit || { kind: 'fade', seconds: 0 },
                z: patch.z ?? nextZ(),
            });
            continue;
        }

        // A second typewriter block with its own text and its own window.
        if (patch.type === 'caption') {
            plan.layers.push({
                id: patch.id, type: 'caption',
                name: patch.name || 'Caption again',
                text: String(patch.text ?? plan.text),
                leadIn: patch.leadIn,
                pace: Number(patch.pace) > 0 ? Number(patch.pace) : undefined,
                reveal: patch.reveal,
                // Its own look, or the video's when unset — one caption line
                // can be the accent-coloured shout over a plain block.
                color: patch.color,
                sizeScale: patch.sizeScale,
                position: patch.position,
                style: patch.style,
                // Its own face (S37), the stack after it for any letter the face lacks.
                fontFamily: typeof patch.fontFamily === 'string' ? patch.fontFamily.replace(/["\\]/g, '').trim().slice(0, 80) : '',
                visible: patch.visible !== false,
                timing: patch.timing || null,
                enter: patch.enter || { kind: 'none', seconds: 0 },
                exit: patch.exit || { kind: 'none', seconds: 0 },
                z: patch.z ?? nextZ(),
            });
            continue;
        }

        // Anything else (a layer type this renderer version doesn't know) is
        // kept for round-tripping; paintFrame skips what it can't paint.
        plan.layers.push({ ...patch, visible: patch.visible !== false, z: patch.z ?? nextZ() });
    }

    // The editor's part of the envelope, for every layer a patch made or
    // touched: the `lane` (track) a timeline draws it on, the `group` that
    // moves a clip's picture and its sound together, and how a picture fills
    // the frame (`fit`, a quarter `turn` and flips) for the layers that
    // draw a whole picture. Lane order is paint order only as far as the
    // patch list says so (see project.js `planPatches`); a stored lane never
    // reorders anything by itself.
    const byId = new Map(plan.layers.map((l) => [l.id, l]));
    for (const patch of patches) {
        const layer = patch && byId.get(patch.id);
        if (!layer) continue;
        if (patch.lane !== undefined) layer.lane = Math.max(0, Math.round(Number(patch.lane) || 0));
        if (patch.group !== undefined) layer.group = patch.group || null;
        // A layers panel's own three, for every type alike (the toolset's
        // types compile the first two already; text and pictures did not):
        // a still opacity and a blend mode, which paintFrame's wrapper owns,
        // and a lock, which only an editor reads.
        if (patch.opacity !== undefined && patch.opacity !== null) layer.opacity = Math.max(0, Math.min(1, Number(patch.opacity) || 0));
        if (patch.blend !== undefined) layer.blend = BLENDS.has(patch.blend) ? patch.blend : null;
        if (patch.locked !== undefined) layer.locked = !!patch.locked;
        // The Image editor's painted pixels (docs/STUDIO.md 7.2, I10 to I14):
        // a revision that changes when a bitmap is painted in place (the
        // painter's caches key on it), a painted mask, and four corners a
        // picture is mapped onto.
        if (patch.rev !== undefined) layer.rev = patch.rev;
        const pm = compilePaintMask(patch.paintMask, plan);
        if (pm) layer.paintMask = pm;
        // A lean by degrees, across and down (the Image editor's Skew, S26),
        // for a layer that is not a picture on four corners: the wrapper owns
        // it beside the turn, so every kind of layer leans without its
        // painter knowing. A picture leans through its corners instead.
        if (patch.skewX !== undefined || patch.skewY !== undefined) {
            const sx = skewDegrees(patch.skewX);
            const sy = skewDegrees(patch.skewY);
            if (sx || sy) { layer.skewX = sx; layer.skewY = sy; } else { delete layer.skewX; delete layer.skewY; }
        }
        if (layer.type === 'image' && Array.isArray(patch.corners) && patch.corners.length === 4
            && patch.corners.every((c) => Array.isArray(c) && Number.isFinite(Number(c[0])) && Number.isFinite(Number(c[1])))) {
            layer.corners = patch.corners.map(([x, y]) => [W * Number(x), H * Number(y)]);
            // The corners carry any turn: the wrapper's rotation would turn it twice.
            layer.rot = 0;
            const b = quadBounds(layer.corners);
            layer.x = b.x; layer.y = b.y; layer.w = b.w; layer.h = b.h;
        }
        if (layer.type === 'video' || layer.type === 'image') {
            if (patch.videoKey !== undefined && layer.type === 'video') {
                layer.videoKey = patch.videoKey || null;
                layer.visible = patch.visible !== false && !!plan.videos[layer.videoKey || layer.url];
            }
            if (FITS.includes(patch.fit)) layer.fit = patch.fit;
            if (patch.turn !== undefined) layer.turn = (((Math.round((Number(patch.turn) || 0) / 90) * 90) % 360) + 360) % 360;
            if (patch.flipX !== undefined) layer.flipX = !!patch.flipX;
            if (patch.flipY !== undefined) layer.flipY = !!patch.flipY;
            // A still that fills the frame like a clip: the whole frame is
            // its box, so a click, a wipe and a rotation all see the frame.
            if (layer.type === 'image' && layer.fit) {
                layer.x = 0; layer.y = 0; layer.w = plan.W; layer.h = plan.H;
                layer.shadow = false;
            }
        }
    }
}

/** How a whole picture fills the frame: cropped to fill it, letterboxed, or letterboxed over a blur of itself. */
export const FITS = ['cover', 'contain', 'blur'];

/** The canvas composite operations a layer may blend with (normal is no blend). */
const BLENDS = new Set(['multiply', 'screen', 'overlay', 'darken', 'lighten', 'color-dodge', 'color-burn', 'hard-light', 'soft-light', 'difference', 'exclusion', 'hue', 'saturation', 'color', 'luminosity']);

/** The <video> entry a clip draws from: its own when two clips of one source overlap. */
const videoEntry = (plan, layer) => plan.videos[layer.videoKey || layer.url] || null;

// ── keyframes ────────────────────────────────────────────────────────────────
// A layer may carry `keys`: { prop: [{ t, v, ease? }, …] } for prop ∈ fx, fy,
// fw, sizeFrac, opacity, rot. Key times are LOCAL to the layer's window
// (t = 0 at timing.start), so retiming the bar carries the motion and a
// duplicate keeps it. Between keys: linear, or the segment's ease ('in' |
// 'out' | 'in-out', stored on the RIGHT key); before the first and after the
// last key the value holds. A property with no keys is the static field — the
// pre-keyframe code path, byte for byte. The envelope owns the window's
// EDGES; keys own the INTERIOR: alpha multiplies, transforms compose.
//
// QR size is deliberately NOT keyable — the matrix re-rasterizes per size and
// an animated QR is unscannable anyway. fx/fy/opacity/rot still work on it.

// zoom/panX/panY are keyable because a push-in is a motion, not a setting:
// keyed across a window they are Ken Burns for any layer that draws a picture,
// including a video clip. The crop rect itself is not keyed — it says which
// part of the source this layer is ABOUT, and that does not change mid-shot.
//
// fh is keyable beside fw so a box with a height of its own (an inset clip, a
// shape, a paragraph) grows and shrinks in its shape; a plan that keys fw
// alone paints as it always did.
const KEYABLE = ['fx', 'fy', 'fw', 'fh', 'sizeFrac', 'opacity', 'rot', 'zoom', 'panX', 'panY', 'focusX', 'focusY'];

/**
 * A layer's `filter` → a canvas filter string, or null when every field is
 * at its default (the common case — and the guard that keeps pre-filter
 * plans byte-identical: ctx.filter is only ever assigned when this is set).
 * blur is in canvas pixels; both hosts paint at the full render size, so
 * the same number means the same softness everywhere.
 */
function filterCss(f) {
    if (!f || typeof f !== 'object') return null;
    const num = (v) => (Number.isFinite(Number(v)) ? Number(v) : null);
    const parts = [];
    const b = num(f.brightness); if (b !== null && b !== 1) parts.push(`brightness(${b})`);
    const c = num(f.contrast); if (c !== null && c !== 1) parts.push(`contrast(${c})`);
    const s = num(f.saturate); if (s !== null && s !== 1) parts.push(`saturate(${s})`);
    const g = num(f.grayscale); if (g !== null && g > 0) parts.push(`grayscale(${Math.min(1, g)})`);
    const sp = num(f.sepia); if (sp !== null && sp > 0) parts.push(`sepia(${Math.min(1, sp)})`);
    const h = num(f.hue); if (h !== null && h !== 0) parts.push(`hue-rotate(${h}deg)`);
    const bl = num(f.blur); if (bl !== null && bl > 0) parts.push(`blur(${bl}px)`);
    return parts.length ? parts.join(' ') : null;
}

function easeP(p, ease) {
    if (ease === 'in') return p * p;
    if (ease === 'out') return 1 - (1 - p) * (1 - p);
    if (ease === 'in-out') return p * p * (3 - 2 * p);
    return p;
}

/** The keyed value at local time t, or null when the list is empty/absent. */
function keyValueAt(list, t) {
    if (!Array.isArray(list) || !list.length) return null;
    if (t <= list[0].t) return list[0].v;
    const last = list[list.length - 1];
    if (t >= last.t) return last.v;
    for (let i = 1; i < list.length; i++) {
        if (t <= list[i].t) {
            const a = list[i - 1];
            const b = list[i];
            return a.v + (b.v - a.v) * easeP((t - a.t) / Math.max(1e-6, b.t - a.t), b.ease);
        }
    }
    return last.v;
}

/** Coerce, sort and strip a stored `keys` map; null when nothing keyable. */
function sanitizeKeys(keys) {
    if (!keys || typeof keys !== 'object') return null;
    const out = {};
    let any = false;
    for (const prop of KEYABLE) {
        const list = keys[prop];
        if (!Array.isArray(list)) continue;
        const ks = list
            .filter((k) => k && Number.isFinite(Number(k.t)) && Number.isFinite(Number(k.v)))
            .map((k) => ({ t: Number(k.t), v: Number(k.v), ...(k.ease ? { ease: k.ease } : {}) }))
            .sort((a, b) => a.t - b.t);
        if (ks.length) { out[prop] = ks; any = true; }
    }
    return any ? out : null;
}

/**
 * Temporarily resolve a keyed layer's geometry at local time t — the painter
 * then reads the same resolved pixel fields it always has. Returns an undo
 * that restores the static fields, so nothing outside this frame sees them.
 */
function applyKeyedGeometry(plan, layer, t) {
    const keys = layer.keys;
    if (!keys) return null;
    const { W, H } = plan;
    const saved = {};
    const set = (field, v) => {
        if (!(field in saved)) saved[field] = layer[field];
        layer[field] = v;
    };
    const kfx = keyValueAt(keys.fx, t);
    const kfy = keyValueAt(keys.fy, t);
    const kfw = keyValueAt(keys.fw, t);
    const kfh = keyValueAt(keys.fh, t);
    const kfrac = keyValueAt(keys.sizeFrac, t);
    // The wrapper turns the layer by its keyed angle whatever stands here;
    // resolving it too lets bounds, grips and a hit test see the turn.
    const krot = keyValueAt(keys.rot, t);
    if (krot !== null) set('rot', krot);

    // The push-in trio needs no derived pixel field — srcRect reads them
    // straight off the layer — so it applies to every type that draws a source.
    const kzoom = keyValueAt(keys.zoom, t);
    const kpx = keyValueAt(keys.panX, t);
    const kpy = keyValueAt(keys.panY, t);
    if (kzoom !== null) set('zoom', kzoom);
    if (kpx !== null) set('panX', kpx);
    if (kpy !== null) set('panY', kpy);
    // Where a picture that fills the frame is cropped to (S5), read by coverPlace.
    const kfox = keyValueAt(keys.focusX, t);
    const kfoy = keyValueAt(keys.focusY, t);
    if (kfox !== null) set('focusX', kfox);
    if (kfoy !== null) set('focusY', kfoy);

    if (layer.type === 'photo' || layer.type === 'video') {
        if (kfx !== null) set('fx', kfx);
        if (kfy !== null) set('fy', kfy);
        if (kfw !== null) set('fw', kfw);
        if (kfh !== null) set('fh', kfh);
    } else {
        if (kfx !== null) { set('fx', kfx); set('x', W * kfx); }
        if (kfy !== null) { set('fy', kfy); set('y', H * kfy); }
        if (layer.type === 'text' && kfrac !== null) {
            const sizePx = Math.max(10, Math.round(W * kfrac));
            set('sizeFrac', kfrac);
            set('sizePx', sizePx);
            set('font', fontCss(layer.weight, sizePx, layer.fontFamily));
        }
        if (layer.type === 'image' && kfw !== null) {
            const w = W * kfw;
            set('fw', kfw);
            set('w', w);
            set('h', w * srcAspect(layer.src, layer));
        }
        // A registered type (a shape, word art, a paragraph, a chart) reads
        // its box and its type size off the layer each time it paints.
        if (LAYER_TYPES.has(layer.type)) {
            if (kfw !== null) set('fw', kfw);
            if (kfh !== null) set('fh', kfh);
            if (kfrac !== null) set('sizeFrac', kfrac);
        }
    }
    return () => { for (const f of Object.keys(saved)) layer[f] = saved[f]; };
}

/**
 * Run `fn` with `layer` resolved at `time` — the editor uses this so
 * hit-testing, bounds and handles track a keyed layer mid-motion.
 */
export function withLayerStateAt(plan, layer, time, fn) {
    const t = layer.timing ? time - layer.timing.start : time;
    const undo = layer.keys ? applyKeyedGeometry(plan, layer, t) : null;
    try { return fn(); } finally { if (undo) undo(); }
}

// ── entry / exit envelope ────────────────────────────────────────────────────
// Every layer carries `enter` and `exit`: { kind, seconds } plus an optional
// `dist` (pixels) for the slides. The envelope is applied AROUND the painter —
// fades scale ctx.globalAlpha, slides translate, zoom scales — so every layer
// type gets entry/exit treatments without its painter knowing. Painters
// therefore MULTIPLY into ctx.globalAlpha rather than assign it.
//
// 'type-on' is the one kind the envelope cannot express: only a text painter
// can reveal per character, so paintText / paintCaption read it themselves.

/** The legacy text-layer `anim` key, translated. One mechanism, not two. */
function envelopeFromAnim(anim, H) {
    if (anim === 'fade') return { enter: { kind: 'fade', seconds: 0.4 }, exit: { kind: 'fade', seconds: 0.4 } };
    if (anim === 'slide-up') return { enter: { kind: 'slide-up', seconds: 0.4, dist: H * 0.02 }, exit: { kind: 'fade', seconds: 0.4 } };
    if (anim === 'type') return { enter: { kind: 'type-on', seconds: 0 }, exit: { kind: 'none', seconds: 0 } };
    return { enter: { kind: 'none', seconds: 0 }, exit: { kind: 'none', seconds: 0 } };
}

/**
 * The transform the envelope imposes at `time`, or null when it is identity —
 * which it is for every layer outside its ramps, so the common frame costs
 * nothing. Slides name the direction of MOTION: 'slide-left' enters from the
 * right edge moving left, and exits off the left edge. 'push' is slide-left
 * that a photo pairs with the next photo's slide-left enter — the incoming one
 * shoves this one out. Distances default to the full frame (a photo crossing
 * it); text compiled from the legacy `anim` carries its own small dist.
 *
 * A wipe uncovers along one side: 'wipe' from the left edge, 'wipe-left' from
 * the right, 'wipe-down' from the top and 'wipe-up' from the bottom, each
 * named for the way its edge travels. 'iris' opens a circle from the middle
 * of the layer. 'grow' and 'spin' work about the layer's OWN middle, where
 * 'zoom' works about the frame's: a small layer grows where it stands.
 */
// How soft a blur-through starts. In canvas pixels at the render size, like
// every other blur here, so it means the same softness at any aspect.
const BLUR_THROUGH_PX = 26;
/** The side a wipe uncovers from, by its kind. */
const WIPE_FROM = { wipe: 'left', 'wipe-left': 'right', 'wipe-down': 'top', 'wipe-up': 'bottom' };
/** How small a layer starts when it grows in, and how far a spin turns, in degrees. */
const GROW_FROM = 0.6;
const SPIN_DEGREES = 90;

function envelopeAt(plan, layer, time) {
    const en = layer.enter;
    const ex = layer.exit;
    if (!en && !ex) return null;
    const start = layer.timing ? layer.timing.start : 0;
    const end = layer.timing ? layer.timing.end : plan.duration;
    let alpha = 1;
    let tx = 0;
    let ty = 0;
    let scale = 1;
    // A wipe is a growing CLIP over the layer's own bounds (null = no clip);
    // blur-through is a softness that resolves. Both are applied by the paint
    // wrapper, like every other envelope effect, so no painter learns them.
    let wipe = null;
    let wipeFrom = 'left';
    let blur = 0;
    // An iris is a growing circle over the layer's own bounds (null = none);
    // `own` and `turn` scale and turn the layer about its own middle.
    let iris = null;
    let own = 1;
    let turn = 0;

    if (en && en.seconds > 0 && en.kind !== 'none' && en.kind !== 'type-on' && time < start + en.seconds) {
        const p = Math.max(0, (time - start) / en.seconds); // 0 → 1 across the ramp
        const out = 1 - p;
        if (en.kind === 'fade') alpha *= p;
        else if (en.kind === 'zoom') { alpha *= p; scale *= 1 + 0.2 * out; }
        else if (en.kind === 'push' || en.kind === 'slide-left') tx += out * (en.dist ?? plan.W); // in from the right
        else if (en.kind === 'slide-right') tx -= out * (en.dist ?? plan.W); // in from the left
        else if (en.kind === 'slide-up') ty += out * (en.dist ?? plan.H); // in from below
        else if (en.kind === 'slide-down') ty -= out * (en.dist ?? plan.H); // in from above
        else if (WIPE_FROM[en.kind]) { wipe = p; wipeFrom = WIPE_FROM[en.kind]; } // uncovers from one side
        else if (en.kind === 'iris') iris = p; // opens from the middle
        else if (en.kind === 'grow') { alpha *= p; own *= GROW_FROM + (1 - GROW_FROM) * p; }
        else if (en.kind === 'spin') { alpha *= p; turn -= out * SPIN_DEGREES; }
        // Alpha resolves faster than the blur so the layer is fully present
        // while it is still soft — a focus pull, not a second fade.
        else if (en.kind === 'blur-through') { alpha *= Math.min(1, p * 1.6); blur = out * BLUR_THROUGH_PX; }
    }

    if (ex && ex.seconds > 0 && ex.kind !== 'none' && ex.kind !== 'type-on') {
        const exitStart = end - ex.seconds;
        if (time > exitStart) {
            const p = Math.min(1, (time - exitStart) / ex.seconds); // 0 → 1 across the ramp
            if (ex.kind === 'fade') alpha *= 1 - p;
            else if (ex.kind === 'zoom') { alpha *= 1 - p; scale *= 1 + 0.2 * p; }
            else if (ex.kind === 'push' || ex.kind === 'slide-left') tx -= p * (ex.dist ?? plan.W); // out to the left
            else if (ex.kind === 'slide-right') tx += p * (ex.dist ?? plan.W); // out to the right
            else if (ex.kind === 'slide-up') ty -= p * (ex.dist ?? plan.H); // out through the top
            else if (ex.kind === 'slide-down') ty += p * (ex.dist ?? plan.H); // out through the bottom
            else if (WIPE_FROM[ex.kind]) { wipe = 1 - p; wipeFrom = WIPE_FROM[ex.kind]; } // covers back to that side
            else if (ex.kind === 'iris') iris = 1 - p; // closes to the middle
            else if (ex.kind === 'grow') { alpha *= 1 - p; own *= 1 - (1 - GROW_FROM) * p; }
            else if (ex.kind === 'spin') { alpha *= 1 - p; turn += p * SPIN_DEGREES; }
            else if (ex.kind === 'blur-through') { alpha *= 1 - p; blur = p * BLUR_THROUGH_PX; }
        }
    }

    if (alpha >= 1 && tx === 0 && ty === 0 && scale === 1 && wipe === null && blur === 0 && iris === null && own === 1 && turn === 0) return null;
    return { alpha, tx, ty, scale, wipe, wipeFrom, blur, iris, own, turn };
}

// ── painting ─────────────────────────────────────────────────────────────────

function roundRect(ctx, x, y, w, h, r) {
    if (typeof ctx.roundRect === 'function') { ctx.beginPath(); ctx.roundRect(x, y, w, h, r); return; }
    const rr = Math.min(r, w / 2, h / 2);
    ctx.beginPath();
    ctx.moveTo(x + rr, y);
    ctx.arcTo(x + w, y, x + w, y + h, rr);
    ctx.arcTo(x + w, y + h, x, y + h, rr);
    ctx.arcTo(x, y + h, x, y, rr);
    ctx.arcTo(x, y, x + w, y, rr);
    ctx.closePath();
}

const clamp01 = (v) => (v < 0 ? 0 : v > 1 ? 1 : v);

/**
 * The rectangle of the SOURCE a layer draws from, in source pixels.
 *
 * Two things compose here, and they answer different questions:
 *
 *   `crop: {x, y, w, h}`   — WHICH PART of the picture this layer uses. Stored
 *                            as fractions of the source, so one recipe holds
 *                            for any aspect and survives a re-encode of the
 *                            same image at another size.
 *   `zoom` + `panX/panY`   — a push-in WITHIN that part. Scalars, so they are
 *                            keyable: zoom 1 → 1.6 across a window is a slow
 *                            push, on a video clip or a sticker, not just the
 *                            photos Ken Burns already moves.
 *
 * Pan is in region-relative coordinates (0..1 of the crop), so panning does
 * not walk out of a crop the author chose. With neither set the result is
 * `whole`, and every caller then makes the SAME five-argument drawImage call
 * the renderer always made — which is what keeps legacy plans byte-identical.
 */
function srcRect(iw, ih, layer) {
    const c = layer && layer.crop ? layer.crop : null;
    const zoom = Math.max(1, Number(layer && layer.zoom) || 1);
    if (!c && zoom === 1) return { sx: 0, sy: 0, sw: iw, sh: ih, whole: true };

    let x = c ? clamp01(c.x ?? 0) : 0;
    let y = c ? clamp01(c.y ?? 0) : 0;
    // A crop running past the edge is clamped rather than rejected: a recipe
    // authored against a wider picture must still draw something.
    let w = Math.max(0.02, Math.min(c ? clamp01(c.w ?? 1) : 1, 1 - x));
    let h = Math.max(0.02, Math.min(c ? clamp01(c.h ?? 1) : 1, 1 - y));

    if (zoom > 1) {
        const zw = w / zoom;
        const zh = h / zoom;
        const px = layer.panX == null ? 0.5 : clamp01(layer.panX);
        const py = layer.panY == null ? 0.5 : clamp01(layer.panY);
        x += Math.max(0, Math.min(w - zw, w * px - zw / 2));
        y += Math.max(0, Math.min(h - zh, h * py - zh / 2));
        w = zw;
        h = zh;
    }
    return { sx: x * iw, sy: y * ih, sw: w * iw, sh: h * ih, whole: false };
}

/** drawImage through a source rect — the 5-arg call when there is no crop. */
function drawSrc(ctx, drawable, s, dx, dy, dw, dh) {
    if (s.whole) ctx.drawImage(drawable, dx, dy, dw, dh);
    else ctx.drawImage(drawable, s.sx, s.sy, s.sw, s.sh, dx, dy, dw, dh);
}

/** A layer's drawn aspect (h/w) once its crop is taken — what compile-time
 *  geometry must use, or a cropped image would keep the whole picture's shape. */
function srcAspect(entry, layer) {
    const s = srcRect(entry?.width || 1, entry?.height || 1, layer);
    return s.sh / Math.max(1, s.sw);
}

/** Keep a stored crop inside the picture, or drop it when it is the whole. */
function sanitizeCrop(crop) {
    if (!crop || typeof crop !== 'object') return null;
    const x = clamp01(Number(crop.x) || 0);
    const y = clamp01(Number(crop.y) || 0);
    const w = Math.max(0.02, Math.min(Number(crop.w) > 0 ? Number(crop.w) : 1, 1 - x));
    const h = Math.max(0.02, Math.min(Number(crop.h) > 0 ? Number(crop.h) : 1, 1 - y));
    if (x === 0 && y === 0 && w === 1 && h === 1) return null;
    return { x, y, w, h };
}

/** A stored focus fraction, or undefined when unset (the picture's middle). */
function focusOf(v) {
    if (v === undefined || v === null || v === '') return undefined;
    const n = Number(v);
    return Number.isFinite(n) ? clamp01(n) : undefined;
}

/**
 * Where a picture cropped to fill a box of bw x bh (drawn c.w x c.h) is put
 * (S5): its focus point (`focusX`, `focusY`, fractions of the part shown)
 * as near the box's middle as the picture allows without uncovering an
 * edge. Unset, the middle: the same place a cover fit always used, so a
 * project without a focus draws as it did.
 */
function coverPlace(bw, bh, c, layer) {
    const fx = layer && layer.focusX != null ? clamp01(Number(layer.focusX)) : 0.5;
    const fy = layer && layer.focusY != null ? clamp01(Number(layer.focusY)) : 0.5;
    const x = fx === 0.5 ? (bw - c.w) / 2 : Math.min(0, Math.max(bw - c.w, bw / 2 - fx * c.w));
    const y = fy === 0.5 ? (bh - c.h) / 2 : Math.min(0, Math.max(bh - c.h, bh / 2 - fy * c.h));
    return { x, y };
}

function coverRect(iw, ih, w, h) {
    const s = Math.max(w / iw, h / ih);
    return { w: iw * s, h: ih * s };
}
function containRect(iw, ih, w, h) {
    const s = Math.min(w / iw, h / ih);
    return { w: iw * s, h: ih * s };
}

// Slow drift + zoom. Alternating direction per image keeps a run of photos from
// looking like one long push-in.
function kenBurns(index, p, enabled) {
    if (!enabled) return { zoom: 1, dx: 0, dy: 0 };
    const inward = index % 2 === 0;
    const zoom = inward ? 1 + 0.10 * p : 1.10 - 0.10 * p;
    const drift = (p - 0.5) * 0.05 * (index % 4 < 2 ? 1 : -1);
    return { zoom, dx: drift, dy: drift * 0.6 };
}

/**
 * The blurred backdrop, rendered once per image and reused every frame.
 * A 46px blur over a full 1080×1920 canvas costs far too much to redo 30 times
 * a second; baked at half size it is a plain drawImage, and nobody can tell —
 * it's a blur. Keyed on the frame size so switching aspect ratio rebuilds it.
 */
function backdropFor(entry, W, H, theme, s) {
    // The crop belongs in the key, not just in the draw: the backdrop is baked
    // per ENTRY, and two layers can show two different parts of one photo. A
    // small map rather than a single slot, so that case bakes twice rather
    // than re-baking a 46px blur on every frame; four is more crops of one
    // picture than a recipe has ever had.
    const cropKey = s && !s.whole
        ? `x${Math.round(s.sx)},${Math.round(s.sy)},${Math.round(s.sw)},${Math.round(s.sh)}` : '';
    const key = `${W}x${H}x${theme.key}${cropKey}`;
    if (!entry._backdrops) entry._backdrops = new Map();
    const hit = entry._backdrops.get(key);
    if (hit) return hit;

    const bw = Math.max(2, Math.round(W / 2));
    const bh = Math.max(2, Math.round(H / 2));
    const off = document.createElement('canvas');
    off.width = bw;
    off.height = bh;
    const octx = off.getContext('2d');
    const { img } = entry;
    const src = s || { sw: entry.width, sh: entry.height, whole: true };
    const c = coverRect(src.sw, src.sh, bw, bh);
    const w = c.w * 1.3;
    const h = c.h * 1.3;
    octx.filter = 'blur(24px) brightness(0.55) saturate(1.2)';
    drawSrc(octx, img, src, (bw - w) / 2, (bh - h) / 2, w, h);
    octx.filter = 'none';
    octx.fillStyle = theme.key === 'light' ? 'rgba(244,244,246,0.35)' : 'rgba(8,6,14,0.25)';
    octx.fillRect(0, 0, bw, bh);

    if (entry._backdrops.size >= 4) entry._backdrops.clear();
    entry._backdrops.set(key, off);
    return off;
}

function drawImageLayer(ctx, plan, entry, index, p, alpha, stageRect, kbOverride, layer) {
    const { img } = entry;
    const { W, H, opts, theme } = plan;
    const kb = kenBurns(index, p, kbOverride ?? opts.kenBurns);
    // The crop narrows what this photo shows; Ken Burns still drifts within it.
    const s = srcRect(entry.width, entry.height, layer);

    ctx.save();
    // Multiplied, not assigned — the entry/exit envelope may already have
    // scaled globalAlpha down before this painter ran.
    ctx.globalAlpha *= alpha;

    if (opts.fit === 'cover') {
        const c = coverRect(s.sw, s.sh, W, H);
        const w = c.w * kb.zoom;
        const h = c.h * kb.zoom;
        // The focal point (0..1 of the source image) is what the crop keeps in
        // frame — a product shot is rarely centered. 0.5/0.5 reproduces the
        // legacy centered crop exactly.
        const f = entry.focal || { fx: 0.5, fy: 0.5 };
        const x = Math.min(0, Math.max(W - w, W / 2 - f.fx * w));
        const y = Math.min(0, Math.max(H - h, H / 2 - f.fy * h));
        drawSrc(ctx, img, s, x + kb.dx * W, y + kb.dy * H, w, h);
    } else {
        // Blurred, darkened cover behind so an off-aspect photo never leaves a
        // dead letterbox — then the whole photo, uncropped, on top of it.
        const backdrop = backdropFor(entry, W, H, theme, s);
        const bw = W * kb.zoom;
        const bh = H * kb.zoom;
        ctx.drawImage(backdrop, (W - bw) / 2, (H - bh) / 2, bw, bh);

        const f = containRect(s.sw, s.sh, stageRect.w, stageRect.h);
        const w = f.w * kb.zoom;
        const h = f.h * kb.zoom;
        const x = stageRect.x + (stageRect.w - w) / 2 + kb.dx * stageRect.w * 0.4;
        const y = stageRect.y + (stageRect.h - h) / 2 + kb.dy * stageRect.h * 0.4;
        ctx.save();
        roundRect(ctx, x, y, w, h, Math.round(W * 0.022));
        ctx.clip();
        drawSrc(ctx, img, s, x, y, w, h);
        ctx.restore();
    }

    ctx.restore();
}

/** Letters over which the panel grows into a new line, so it opens smoothly. */
const GROW_LETTERS = 4;

/**
 * How many lines are in view once `n` letters are shown, as a float (for a
 * panel that grows and scrolls smoothly): line i being typed counts as i
 * lines plus the part of its first few letters shown, so a line fully shown
 * is that many lines and no more (B79). It was the line's index plus how
 * far through it the typing was, read as a count of lines, which made every
 * panel a line taller than its words and scrolled a full two-line caption's
 * first line out of a two-line panel.
 */
export function revealPosition(lines, n) {
    for (let i = 0; i < lines.length; i++) {
        const l = lines[i];
        if (n < l.end || i === lines.length - 1) {
            const span = Math.max(1, Math.min(GROW_LETTERS, l.end - l.start));
            return i + Math.max(0, Math.min(1, (n - l.start) / span));
        }
    }
    return lines.length;
}

// ── layer painters ───────────────────────────────────────────────────────────
// A video is a STACK of layers painted in order; each painter is pure in `t`.
// This is the seam the v2 editor builds on: templates store a stack, the
// editor manipulates plan.layers, and every painter stays oblivious to both.

// Cover-fit `entry` into an arbitrary rect honoring its focal point — the
// inset (picture-in-picture) form of a photo layer.
function drawCoverInRect(ctx, plan, entry, x, y, w, h, layer) {
    const s = srcRect(entry.width, entry.height, layer);
    const c = coverRect(s.sw, s.sh, w, h);
    const f = entry.focal || { fx: 0.5, fy: 0.5 };
    const ix = Math.min(x, Math.max(x + w - c.w, x + w / 2 - f.fx * c.w));
    const iy = Math.min(y, Math.max(y + h - c.h, y + h / 2 - f.fy * c.h));
    ctx.save();
    roundRect(ctx, x, y, w, h, Math.round(plan.W * 0.015));
    ctx.clip();
    drawSrc(ctx, entry.img, s, ix, iy, c.w, c.h);
    ctx.restore();
}

// One photo, one layer. The crossfade that used to live inside a slideshow
// painter is now this layer's `enter` overlapping the previous photo's window
// — the envelope applies it before this runs, so all that is left is the Ken
// Burns drift and the draw itself: the body of the old loop, unchanged.
function paintPhoto(ctx, plan, layer, time) {
    const entry = plan.images[layer.index];
    if (!entry) return;

    // A photo WITH geometry is an inset — a close-up over the wide shot, a
    // side-by-side, a before/after. `fh` is optional: absent, the rect takes
    // the photo's own aspect at `fw` width. No Ken Burns — insets hold still.
    if (layer.fw) {
        const w = plan.W * layer.fw;
        const h = layer.fh ? plan.H * layer.fh : w * srcAspect(entry, layer);
        drawCoverInRect(ctx, plan, entry, plan.W * (layer.fx ?? 0.3), plan.H * (layer.fy ?? 0.3), w, h, layer);
        return;
    }

    const t0 = layer.timing ? layer.timing.start : 0;
    const t1 = layer.timing ? layer.timing.end : plan.duration;
    const local = (time - t0) / Math.max(0.0001, t1 - t0);
    // kbIndex keeps the alternating Ken Burns direction stable when a photo is
    // duplicated or reordered — it is the image's place in the arrangement.
    // `kb` overrides the global slow-zoom for just this photo.
    drawImageLayer(ctx, plan, entry, layer.kbIndex ?? layer.index, local, 1, plan.stageRect, layer.kb, layer);
}

// A video clip's picture. The <video> element is drawn like any bitmap; the
// PLAYBACK is managed outside the painter — renderVideo plays/pauses it in
// real time along the wall clock, and a scrubbing preview seeks it here (the
// current decoded frame draws immediately, the seeked frame lands a beat
// later when the host repaints). Always cover-fit: full frame, or the inset
// rect when the layer carries geometry. No Ken Burns — footage moves itself.
/**
 * A whole picture into the frame, the way an editor's clip fills it: `cover`
 * crops it to fill (the default, and what every clip did before `fit`
 * existed), `contain` letterboxes it on black, and `blur` letterboxes it over
 * a blurred, darkened fill of itself. A quarter `turn` and the flips happen
 * about the frame's centre before the fit, so a phone clip shot sideways is
 * turned and then fitted at its turned shape.
 */
function drawWhole(ctx, plan, layer, entry, drawable) {
    const { W, H } = plan;
    const s = srcRect(entry.width, entry.height, layer);
    const turn = layer.turn || 0;
    const sideways = turn === 90 || turn === 270;
    // The box the picture is fitted into, in the turned frame's own axes.
    const bw = sideways ? H : W;
    const bh = sideways ? W : H;
    ctx.save();
    if (turn || layer.flipX || layer.flipY) {
        ctx.translate(W / 2, H / 2);
        if (turn) ctx.rotate((turn * Math.PI) / 180);
        if (layer.flipX || layer.flipY) ctx.scale(layer.flipX ? -1 : 1, layer.flipY ? -1 : 1);
        ctx.translate(-bw / 2, -bh / 2);
    }
    const fit = layer.fit || 'cover';
    if (fit === 'cover') {
        const c = coverRect(s.sw, s.sh, bw, bh);
        const at = coverPlace(bw, bh, c, layer);
        drawSrc(ctx, drawable, s, at.x, at.y, c.w, c.h);
    } else {
        if (fit === 'blur') {
            const c = coverRect(s.sw, s.sh, bw, bh);
            ctx.save();
            const prior = ctx.filter && ctx.filter !== 'none' ? `${ctx.filter} ` : '';
            ctx.filter = `${prior}blur(${Math.round(W * 0.02)}px) brightness(0.6)`;
            drawSrc(ctx, drawable, s, (bw - c.w * 1.1) / 2, (bh - c.h * 1.1) / 2, c.w * 1.1, c.h * 1.1);
            ctx.restore();
        } else {
            ctx.fillStyle = '#000';
            ctx.fillRect(0, 0, bw, bh);
        }
        const f = containRect(s.sw, s.sh, bw, bh);
        drawSrc(ctx, drawable, s, (bw - f.w) / 2, (bh - f.h) / 2, f.w, f.h);
    }
    ctx.restore();
}

/**
 * A clip as an inset (picture in picture): the camera over a screen
 * recording. `insetShape` cuts it to a circle, a rounded or a square-cornered
 * rectangle (unset: the slight rounding every inset always had), and a flip
 * mirrors it inside its own box, as a camera pointed at oneself is shown.
 */
function drawInset(ctx, plan, entry, x, y, w, h, layer) {
    const shape = layer.insetShape;
    if (layer.fit === 'contain') {
        const s = srcRect(entry.width, entry.height, layer);
        const f = containRect(s.sw, s.sh, w, h);
        const fx = x + (w - f.w) / 2;
        const fy = y + (h - f.h) / 2;
        ctx.save();
        if (shape === 'rounded') {
            roundRect(ctx, fx, fy, f.w, f.h, Math.min(f.w, f.h) * 0.04);
            ctx.clip();
        }
        if (layer.flipX || layer.flipY) {
            ctx.translate(fx + f.w / 2, fy + f.h / 2);
            ctx.scale(layer.flipX ? -1 : 1, layer.flipY ? -1 : 1);
            ctx.translate(-(fx + f.w / 2), -(fy + f.h / 2));
        }
        drawSrc(ctx, entry.img, s, fx, fy, f.w, f.h);
        ctx.restore();
        return;
    }
    if (!shape && !layer.flipX && !layer.flipY) {
        drawCoverInRect(ctx, plan, entry, x, y, w, h, layer);
        return;
    }
    const s = srcRect(entry.width, entry.height, layer);
    const c = coverRect(s.sw, s.sh, w, h);
    ctx.save();
    if (shape === 'circle') {
        ctx.beginPath();
        ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
    } else {
        roundRect(ctx, x, y, w, h, shape === 'rect' ? 0 : shape === 'rounded' ? Math.min(w, h) * 0.14 : Math.round(plan.W * 0.015));
    }
    ctx.clip();
    if (layer.flipX || layer.flipY) {
        ctx.translate(x + w / 2, y + h / 2);
        ctx.scale(layer.flipX ? -1 : 1, layer.flipY ? -1 : 1);
        ctx.translate(-(x + w / 2), -(y + h / 2));
    }
    drawSrc(ctx, entry.img, s, x + (w - c.w) / 2, y + (h - c.h) / 2, c.w, c.h);
    ctx.restore();
}

/** The shapes an inset clip may be cut to. */
export const INSET_SHAPES = ['rect', 'rounded', 'circle'];

/**
 * How a picture (a video layer, or a still on the timeline) is laid on the
 * frame as it stands now: its source size, the part of the source drawn
 * (crop, zoom and pan), the box that part is drawn into and the box it is
 * cut to. Null for a turned picture, or one not loaded.
 */
function pictureGeometry(plan, layer) {
    const entry = layer?.type === 'video' ? videoEntry(plan, layer) : layer?.type === 'image' ? layer.src : null;
    const iw = entry?.width || 0;
    const ih = entry?.height || 0;
    if (!iw || !ih || layer.turn) return null;
    const s = srcRect(iw, ih, layer);
    const { W, H } = plan;
    if (layer.type === 'image' && !layer.fit) {
        if (layer.corners) return null;
        const box = { x: layer.x, y: layer.y, w: layer.w, h: layer.h };
        return { iw, ih, s, box, clip: box };
    }
    if (layer.type === 'video' && layer.fw) {
        const rw = W * layer.fw;
        const rh = layer.fh ? H * layer.fh : rw * (s.sh / Math.max(1, s.sw));
        const rx = W * (layer.fx ?? 0.3);
        const ry = H * (layer.fy ?? 0.3);
        const f = layer.fit === 'contain' ? containRect(s.sw, s.sh, rw, rh) : coverRect(s.sw, s.sh, rw, rh);
        return { iw, ih, s, box: { x: rx + (rw - f.w) / 2, y: ry + (rh - f.h) / 2, w: f.w, h: f.h }, clip: { x: rx, y: ry, w: rw, h: rh } };
    }
    const fit = layer.fit || 'cover';
    const f = fit === 'cover' ? coverRect(s.sw, s.sh, W, H) : containRect(s.sw, s.sh, W, H);
    const at = fit === 'cover' ? coverPlace(W, H, f, layer) : { x: (W - f.w) / 2, y: (H - f.h) / 2 };
    return { iw, ih, s, box: { x: at.x, y: at.y, w: f.w, h: f.h }, clip: { x: 0, y: 0, w: W, h: H } };
}

/**
 * Where a point of a picture's source (fractions of it) is drawn in the
 * frame at `time`: through the layer's crop, its zoom and pan as keyed at
 * that instant, and its fit, as a whole picture or as an inset. A video
 * layer or a still on the timeline. Answers { x, y, scale } in frame pixels
 * (`scale` the frame's pixels to a source pixel), or null when that point is
 * cropped, zoomed or fitted out of sight, or the layer is turned (a
 * recording of a screen never is). What the pointer layer draws by, so a
 * ring stays on its button as the screen zooms, and a highlight on its
 * region (S41).
 */
export function sourcePointToFrame(plan, layer, time, px, py) {
    if (!layer || (layer.type !== 'video' && layer.type !== 'image')) return null;
    return withLayerStateAt(plan, layer, time, () => {
        const g = pictureGeometry(plan, layer);
        if (!g) return null;
        const { iw, ih, s, box, clip } = g;
        const u = (px * iw - s.sx) / s.sw;
        const v = (py * ih - s.sy) / s.sh;
        if (u < -0.001 || u > 1.001 || v < -0.001 || v > 1.001) return null;
        let x = box.x + u * box.w;
        if (layer.flipX) x = box.x + box.w - u * box.w;
        const y = box.y + v * box.h;
        if (x < clip.x - 1 || x > clip.x + clip.w + 1 || y < clip.y - 1 || y > clip.y + clip.h + 1) return null;
        return { x, y, scale: box.w / s.sw };
    });
}

/**
 * The other way: which point of a picture's source (fractions of it) is
 * drawn at frame pixel (x, y) at `time`. Answers { x, y, scale }, or null
 * when no part of the picture is drawn there.
 */
export function frameToSourcePoint(plan, layer, time, x, y) {
    if (!layer || (layer.type !== 'video' && layer.type !== 'image')) return null;
    return withLayerStateAt(plan, layer, time, () => {
        const g = pictureGeometry(plan, layer);
        if (!g) return null;
        const { iw, ih, s, box, clip } = g;
        if (x < clip.x - 1 || x > clip.x + clip.w + 1 || y < clip.y - 1 || y > clip.y + clip.h + 1) return null;
        let u = (x - box.x) / box.w;
        if (layer.flipX) u = 1 - u;
        const v = (y - box.y) / box.h;
        if (u < -0.001 || u > 1.001 || v < -0.001 || v > 1.001) return null;
        return { x: (s.sx + u * s.sw) / iw, y: (s.sy + v * s.sh) / ih, scale: box.w / s.sw };
    });
}

/**
 * A video element's last good frame, kept beside it. While the element
 * seeks (a playing clip caught up with the clock, a paused one following
 * the playhead) it has no frame to give and drew nothing: an export's first
 * half second, as the decoder started late and was sought to catch up, came
 * out black under its titles. The frame held over is drawn instead.
 * Answers the entry to draw from, or null when there is nothing yet.
 */
function frameOf(entry) {
    const el = entry.el;
    if (el.readyState >= 2) {
        if (typeof document !== 'undefined' && el.videoWidth && el.videoHeight) {
            try {
                let held = entry.held;
                if (!held) {
                    held = document.createElement('canvas');
                    Object.defineProperty(entry, 'held', { value: held, enumerable: false, writable: true });
                }
                if (held.width !== el.videoWidth) held.width = el.videoWidth;
                if (held.height !== el.videoHeight) held.height = el.videoHeight;
                if (entry.heldAt !== el.currentTime || entry.heldFor !== el) {
                    held.getContext('2d').drawImage(el, 0, 0, held.width, held.height);
                    entry.heldAt = el.currentTime;
                    entry.heldFor = el;
                }
            } catch { /* the hold is a fallback, not the frame */ }
        }
        return entry;
    }
    if (entry.held && entry.heldFor === el && entry.held.width) return { ...entry, el: entry.held, img: entry.held, width: entry.held.width, height: entry.held.height };
    return null;
}

/**
 * Whether every clip showing at `time` holds the frame for that instant: its
 * decoder ready, not seeking, and within the painter's own 0.08 s of the
 * instant (paintVideo seeks a paused one there). A paint at a new playhead
 * draws the frame the decoder held until its seek lands; this says when the
 * frame painted is the one asked for. A clip whose decoder has not loaded yet
 * is not settled: nothing of it is painted (review of 13 Nov). Clips driven
 * frame by frame (an export) are not waited for here.
 */
export function framesSettledAt(plan, time) {
    for (const layer of plan?.layers || []) {
        if (layer.type !== 'video' || layer.visible === false) continue;
        const w = layer.timing || { start: 0, end: plan.duration };
        if (time < w.start || time > w.end) continue;
        const live = videoEntry(plan, layer);
        if (!live || (!('frame' in live) && !live.el)) return false;
        if ('frame' in live) continue;
        const el = live.el;
        if (el.seeking || el.readyState < 2) return false;
        const want = Math.min(Math.max(0, (layer.offset || 0) + (time - w.start) * (layer.speed || 1)), Math.max(0, (live.duration || 1) - 0.05));
        if (el.paused && Math.abs(el.currentTime - want) > 0.08) return false;
    }
    return true;
}

function paintVideo(ctx, plan, layer, time) {
    const live = videoEntry(plan, layer);
    if (!live) return;
    let entry;
    if ('frame' in live) {
        // Driven frame by frame (an export faster than real time): the host
        // decoded the frame for this instant and put it here, so there is no
        // element to seek or play.
        if (!live.frame) return;
        entry = { ...live, el: live.frame, img: live.frame };
    } else {
        if (!live.el) return;
        // A paused element (the preview) follows the playhead by seeking, first,
        // so the frame it held is what shows until the new one lands; the 0.08 s
        // threshold stops scrubbing from thrashing the decoder.
        const w0 = layer.timing || { start: 0, end: plan.duration };
        // Held to the source's own length: compared unclamped, an instant past the source's end
        // sought again at every paint, and each landing painted again, without end (review of 13 Nov).
        const want = Math.min(Math.max(0, (layer.offset || 0) + (time - w0.start) * (layer.speed || 1)), Math.max(0, (live.duration || 1) - 0.05));
        if (live.el.paused && live.el.readyState >= 2 && Math.abs(live.el.currentTime - want) > 0.08) {
            try {
                live.el.currentTime = want;
            } catch { /* not seekable yet */ }
        }
        entry = frameOf(live);
        if (!entry) return;
    }

    if (layer.fw) {
        const rw = plan.W * layer.fw;
        const rh = layer.fh ? plan.H * layer.fh : rw * srcAspect(entry, layer);
        drawInset(ctx, plan, entry, plan.W * (layer.fx ?? 0.3), plan.H * (layer.fy ?? 0.3), rw, rh, layer);
        return;
    }
    if (layer.fit || layer.turn || layer.flipX || layer.flipY) {
        drawWhole(ctx, plan, layer, entry, entry.el);
        return;
    }
    const s = srcRect(entry.width, entry.height, layer);
    const c = coverRect(s.sw, s.sh, plan.W, plan.H);
    const at = coverPlace(plan.W, plan.H, c, layer);
    drawSrc(ctx, entry.el, s, at.x, at.y, c.w, c.h);
}

// Legibility gradient under the caption band.
function paintGradient(ctx, plan) {
    const { W, H, theme, captionBandH } = plan;
    const g = ctx.createLinearGradient(0, H - captionBandH * 1.5, 0, H);
    g.addColorStop(0, theme.key === 'light' ? 'rgba(244,244,246,0)' : 'rgba(8,6,14,0)');
    g.addColorStop(1, theme.key === 'light' ? 'rgba(244,244,246,0.9)' : 'rgba(8,6,14,0.85)');
    ctx.fillStyle = g;
    ctx.fillRect(0, H - captionBandH * 1.5, W, captionBandH * 1.5);
}

// The typewriter caption. A duplicated caption layer carries its own text and
// its own window; the compiled one uses the plan's, and typing runs on the
// layer's local clock so a retimed caption starts typing when IT starts.
function paintCaption(ctx, plan, layer, time) {
    const { W, H, theme, opts, lineHeight, bodySize, margin, pad, maxVisibleLines } = plan;

    // A caption may carry its OWN look. Every field is optional and falls back
    // to the video-wide option it used to be, so a caption that says nothing
    // resolves to exactly the values this painter always used.
    const scale = Number(layer.sizeScale) > 0 ? Number(layer.sizeScale) : 1;
    const size = scale === 1 ? bodySize : Math.max(10, Math.round(bodySize * scale));
    // Its own face (S37): Urdu in Nastaliq, its lines further apart.
    const family = String(layer.fontFamily || '');
    const stack = family ? `"${family}", ${FONT_STACK}` : FONT_STACK;
    const lh = scale === 1 && !isNastaliq(family) ? lineHeight : Math.round(size * lineGapOf(family, 1.34));
    // How many lines fit in the caption band at THIS size. The band itself is
    // not re-measured: it is what the photos were fitted around at compile
    // time, and one line's size must not move the stage under every photo.
    const maxLines = lh === lineHeight
        ? maxVisibleLines
        : Math.max(1, Math.floor((plan.captionBandH - margin - pad * 2) / lh));
    const position = layer.position || opts.textPosition;
    const style = layer.style || opts.captionStyle || 'box';
    const color = layer.color
        ? (layer.color === 'text' ? theme.text : layer.color === 'dim' ? theme.dim
            : layer.color === 'accent' ? theme.accent : layer.color)
        : theme.text;

    let { lines, totalChars, text, rtl } = plan;
    const ownText = layer.text !== undefined && layer.text !== null && layer.text !== plan.text;
    // Its own words OR its own size means its own wrap — the plan's lines were
    // laid out at the plan's font.
    if (ownText || size !== bodySize || family) {
        text = ownText ? String(layer.text) : plan.text;
        // Wrapping is far too slow to redo per frame; the layout is cached on
        // the layer, keyed so an edited text, a resized frame or a changed
        // caption size re-wraps.
        const key = `${plan.textWidth}|${size}|${family}|${text}`;
        if (layer._layoutKey !== key) {
            ctx.font = `500 ${size}px ${stack}`;
            layer._lines = layoutLines(ctx, text, plan.textWidth);
            layer._layoutKey = key;
        }
        lines = layer._lines;
        totalChars = text.length;
        rtl = /[֐-ࣿﭐ-﷿ﹰ-ﻼ]/.test(text);
    }

    // A split-out caption line carries its own (short) lead-in — the global
    // one is a video opener, not a per-line delay.
    const lead = layer.leadIn ?? opts.leadInSeconds;
    const local = layer.timing ? time - layer.timing.start : time;
    // A line read aloud types at its voice's pace (`pace`, its seconds of
    // typing), so the last letter lands as the voice ends (S19); else at the
    // film's one speed.
    const cps = Number(layer.pace) > 0 ? Math.max(1, text.length / Number(layer.pace)) : plan.cps;
    const revealed = Math.max(0, Math.floor((local - lead) * cps));

    // How the text comes into view — a property of the LAYER. 'type' is the
    // legacy per-character typewriter; 'word' and 'line' ride the same clock
    // but complete their unit the moment it starts; 'all' lands whole.
    const reveal = layer.reveal || 'type';
    let n = Math.min(totalChars, revealed);
    if (reveal === 'all') {
        n = local > lead ? totalChars : 0;
    } else if (reveal === 'word' && n > 0 && n < totalChars) {
        const m = /\s/.exec(text.slice(n));
        n = m ? n + m.index : totalChars;
    } else if (reveal === 'line' && n > 0 && n < totalChars) {
        const line = lines.find((l) => n > l.start && n < l.end);
        if (line) n = Math.min(totalChars, line.end);
    }
    // Karaoke shows the WHOLE line from the start and lights it as it goes —
    // the reader can see what is coming, which is what makes it readable at
    // speed. Everything else about the clock is unchanged, so it retimes and
    // splits exactly like the other reveals.
    const karaoke = reveal === 'karaoke';
    if (karaoke) n = Math.min(totalChars, Math.max(0, revealed));
    const typing = reveal !== 'all' && !karaoke && n < totalChars && local > lead;
    if (n <= 0 && !typing && !karaoke) return;

    ctx.font = `500 ${size}px ${stack}`;
    ctx.textBaseline = 'top';
    ctx.textAlign = rtl ? 'right' : 'left';
    if (rtl) ctx.direction = 'rtl';

    // Karaoke sizes its box for the whole text, not for what has been sung —
    // a box that grew line by line would defeat the point of showing ahead.
    const posF = revealPosition(lines, karaoke ? totalChars : n);
    // As tall as the lines in view, no taller, and never under one line (B79).
    const shownLines = Math.max(1, Math.min(maxLines, posF));
    const boxH = Math.round(shownLines * lh + pad * 2);
    const boxW = W - margin * 2;
    const boxX = margin;
    const boxY = position === 'middle'
        ? Math.round((H - boxH) / 2)
        : Math.round(H - margin - boxH);

    ctx.save();
    if (style !== 'bare') {
        ctx.fillStyle = theme.scrim;
        roundRect(ctx, boxX, boxY, boxW, boxH, Math.round(W * 0.028));
        ctx.fill();
        ctx.strokeStyle = theme.key === 'light' ? 'rgba(0,0,0,0.08)' : 'rgba(255,255,255,0.10)';
        ctx.lineWidth = 2;
        ctx.stroke();
    }

    // Clip so scrolled-off lines vanish at the box edge instead of bleeding —
    // the clip stays in 'bare' mode too, or a long caption scrolls out of its
    // band and over the photos.
    roundRect(ctx, boxX, boxY, boxW, boxH, Math.round(W * 0.028));
    ctx.clip();
    if (style === 'bare') {
        // No panel behind the text, so the text itself has to carry the
        // separation from a busy photo.
        ctx.shadowColor = theme.key === 'light' ? 'rgba(255,255,255,0.85)' : 'rgba(0,0,0,0.75)';
        ctx.shadowBlur = Math.round(W * 0.008);
    }

    // Scrolled only once there are more lines in view than the panel holds: the newest line at its foot.
    const scroll = Math.max(0, posF - maxLines) * lh;
    const textX = rtl ? boxX + boxW - pad : boxX + pad;
    const textTop = boxY + pad - scroll;

    ctx.fillStyle = color;
    let caret = null;
    for (let i = 0; i < lines.length; i++) {
        const l = lines[i];
        if (!karaoke && n < l.start) break; // `<` not `<=`: at n === start the caret has just landed on this line
        const y = textTop + i * lh;
        if (y > boxY + boxH || y + lh < boxY - lh) continue;
        if (karaoke) {
            // The line ahead, dim; then the sung part over it in full colour.
            // Drawn twice rather than measured and split, so the two halves
            // cannot drift apart on a proportional font.
            const whole = text.slice(l.start, l.end).replace(/\s+$/, '');
            if (!whole) continue;
            ctx.globalAlpha *= 0.45;
            ctx.fillText(whole, textX, y);
            ctx.globalAlpha /= 0.45;
            const sung = text.slice(l.start, Math.max(l.start, Math.min(l.end, n))).replace(/\s+$/, '');
            if (sung) {
                ctx.save();
                ctx.beginPath();
                const wSung = ctx.measureText(sung).width;
                ctx.rect(rtl ? textX - wSung : textX, y - lh * 0.2, wSung, lh * 1.2);
                ctx.clip();
                ctx.fillText(whole, textX, y);
                ctx.restore();
            }
            continue;
        }
        const slice = text.slice(l.start, Math.min(l.end, n)).replace(/\s+$/, '');
        if (slice) ctx.fillText(slice, textX, y);
        if (n <= l.end) {
            const advance = ctx.measureText(slice).width + Math.round(size * 0.14);
            caret = { x: rtl ? textX - advance - Math.round(size * 0.09) : textX + advance, y };
        }
    }

    if (typing && caret && (local * 2) % 1 < 0.62) {
        ctx.fillStyle = theme.accent;
        ctx.fillRect(caret.x, caret.y + Math.round(size * 0.12), Math.round(size * 0.09), size);
    }
    ctx.restore();
}

// The opening title card. Its own fades live here; the layer's timing window
// only gates when the painter runs at all.
function paintTitle(ctx, plan, layer, time) {
    const { W, theme, margin, pad } = plan;
    if (!plan.title) return;
    // On the layer's own clock, so a retimed title card fades at ITS edges.
    // With the compiled window {0, titleSeconds} this is the legacy arithmetic.
    const winStart = layer.timing ? layer.timing.start : 0;
    const winLen = layer.timing ? layer.timing.end - winStart : plan.opts.titleSeconds;
    const local = time - winStart;
    const fadeIn = Math.min(1, local / 0.45);
    const fadeOut = Math.min(1, Math.max(0, (winLen - local) / 0.6));
    const a = Math.min(fadeIn, fadeOut);
    ctx.save();
    ctx.globalAlpha *= a;
    ctx.font = `700 ${plan.titleSize}px ${FONT_STACK}`;
    ctx.textBaseline = 'top';
    const titleRtl = plan.rtl;
    ctx.textAlign = titleRtl ? 'right' : 'left';
    if (titleRtl) ctx.direction = 'rtl';
    const tLines = layoutLines(ctx, plan.title, W - margin * 2 - pad * 2).slice(0, 3);
    const boxH = tLines.length * Math.round(plan.titleSize * 1.28) + pad * 1.6;
    ctx.fillStyle = theme.scrim;
    roundRect(ctx, margin, margin, W - margin * 2, boxH, Math.round(W * 0.028));
    ctx.fill();
    ctx.fillStyle = theme.text;
    const titleX = titleRtl ? W - margin - pad : margin + pad;
    tLines.forEach((l, i) => {
        ctx.fillText(plan.title.slice(l.start, l.end).replace(/\s+$/, ''),
            titleX, margin + pad * 0.8 + i * Math.round(plan.titleSize * 1.28));
    });
    ctx.restore();
}

// A static image overlay (the brand mark today; any watermark/sticker later).
// Geometry is resolved to pixels at compile time, so this stays a dumb draw.
function paintImage(ctx, plan, layer) {
    const entry = layer.src;
    if (!entry?.img) return;
    // A still on an editor's timeline fills the frame as a clip does.
    if (layer.fit) {
        drawWhole(ctx, plan, layer, entry, entry.img);
        return;
    }
    if (layer.corners) {
        paintWarped(ctx, plan, layer, entry);
        return;
    }
    ctx.save();
    // Opacity multiplies in paintFrame's wrapper now — one mechanism for
    // every layer type, not a special case here.
    if (layer.shadow) {
        // Most brand marks are transparent PNGs; over a busy photo they vanish
        // without something to lift them off it.
        ctx.shadowColor = 'rgba(0,0,0,0.45)';
        ctx.shadowBlur = Math.round(plan.W * 0.012);
    }
    drawSrc(ctx, entry.img, srcRect(entry.width, entry.height, layer), layer.x, layer.y, layer.w, layer.h);
    ctx.restore();
}

// A text overlay: the compiled footer, and every editor-added text layer.
// Static layers paint exactly as the original footer painter did — that
// identity is load-bearing for the A/B guarantee. Fades and slides are the
// envelope's job now; the one reveal only a text painter can do stays here.
/**
 * How much a text layer that shrinks to fit (`fit`) is scaled so its widest
 * line stays inside the frame, a small margin from the edge it grows toward:
 * 1 when it already fits.
 */
function fitScale(plan, layer, widest) {
    if (!layer.fit || !(widest > 0)) return 1;
    const edge = plan.W * 0.04;
    const room = layer.align === 'center' ? 2 * Math.min(layer.x, plan.W - layer.x) - 2 * edge
        : layer.align === 'right' ? layer.x - edge : plan.W - layer.x - edge;
    return room > 0 && widest > room ? room / widest : 1;
}

function paintText(ctx, plan, layer, time) {
    const winStart = layer.timing ? layer.timing.start : 0;
    const local = time - winStart;

    let text = layer.text;
    if (layer.enter?.kind === 'type-on' || layer.anim === 'type') {
        const cps = Math.max(8, layer.text.length / 1.2);
        text = layer.text.slice(0, Math.max(0, Math.floor(local * cps)));
        if (!text) return;
    }

    ctx.save();
    ctx.font = layer.font;
    ctx.textAlign = layer.align || 'left';
    ctx.textBaseline = layer.baseline || 'top';
    if (layer.rtl) ctx.direction = 'rtl';

    // A caption of two lines (a subtitle file's cue) is two lines: each its
    // own fillText, a line apart, grown away from the edge the layer is
    // anchored on (up from a bottom baseline, so a caption never runs off the
    // foot of the frame). One line paints exactly as it always did.
    const size = layer.sizePx || 24;
    const all = textLines(layer.text);
    const lines = textLines(text);
    const step = Math.round(size * lineGapOf(layer.fontFamily, LINE_GAP));
    const lift = layer.baseline === 'bottom' ? (all.length - 1) * step : layer.baseline === 'middle' ? ((all.length - 1) * step) / 2 : 0;
    const top = layer.y - lift;

    // Words too wide for the frame are drawn smaller, about where they stand (S6).
    const k = layer.fit ? fitScale(plan, layer, Math.max(...all.map((line) => ctx.measureText(line).width))) : 1;
    if (k < 1) {
        ctx.translate(layer.x, layer.y);
        ctx.scale(k, k);
        ctx.translate(-layer.x, -layer.y);
    }

    if (layer.bg) {
        // A pill behind the text — theme scrim, or a solid color (the accent
        // for price chips and stickers). Sized off the FULL text so a type-on
        // reveal doesn't pulse the pill width every frame.
        const w = Math.max(...all.map((line) => ctx.measureText(line).width));
        const padX = Math.round(size * 0.55);
        const padY = Math.round(size * 0.3);
        const x0 = layer.align === 'center' ? layer.x - w / 2 : layer.align === 'right' ? layer.x - w : layer.x;
        const y0 = layer.baseline === 'bottom' ? top - size : layer.baseline === 'middle' ? top - size / 2 : top;
        const h = size + (all.length - 1) * step;
        ctx.fillStyle = layer.pillColor || plan.theme.scrim;
        roundRect(ctx, x0 - padX, y0 - padY, w + padX * 2, h + padY * 2, Math.round(size * 0.6));
        ctx.fill();
    }

    ctx.fillStyle = layer.color;
    if (lines.length === 1) ctx.fillText(text, layer.x, top);
    else lines.forEach((line, i) => { if (line) ctx.fillText(line, layer.x, top + i * step); });
    if (layer.strike) lines.forEach((line, i) => { if (line) strikeLine(ctx, layer, line, top + i * step, size); });
    ctx.restore();
}

/**
 * A line through the words (S38), an old price crossed out: as wide as the
 * words in this font, through the middle of their letters, in their colour.
 */
function strikeLine(ctx, layer, line, y, size) {
    const m = ctx.measureText(line);
    const w = m.width;
    if (!(w > 0)) return;
    const x0 = layer.align === 'center' ? layer.x - w / 2 : layer.align === 'right' ? layer.x - w : layer.x;
    const up = Number(m.actualBoundingBoxAscent);
    const down = Number(m.actualBoundingBoxDescent);
    // The middle of the letters' ink where the font says where it is; else
    // the middle of a figure's height for the line's baseline.
    const mid = Number.isFinite(up) && Number.isFinite(down) && up + down > 0
        ? y + (down - up) / 2
        : layer.baseline === 'bottom' ? y - size * 0.36 : layer.baseline === 'middle' ? y : y + size * 0.56;
    const thick = Math.max(2, Math.round(size * 0.07));
    ctx.fillRect(x0, Math.round(mid - thick / 2), w, thick);
}

// A QR code layer. The matrix renders once to an offscreen canvas (cached on
// the layer, keyed by content+size) with a white field and the mandatory
// 4-module quiet zone; the per-frame cost is one drawImage.
function paintQr(ctx, plan, layer) {
    if (!layer.data) return;
    const key = layer.data + ':' + layer.size;
    if (layer._qrKey !== key) {
        const qr = qrEncode(layer.data);
        if (!qr) { layer._qrKey = key; layer._qr = null; return; }
        const quiet = 4;
        const cells = qr.size + quiet * 2;
        const mod = Math.max(2, Math.floor(layer.size / cells));
        const px = mod * cells;
        const off = document.createElement('canvas');
        off.width = px;
        off.height = px;
        const octx = off.getContext('2d');
        octx.fillStyle = '#ffffff';
        octx.fillRect(0, 0, px, px);
        octx.fillStyle = '#000000';
        for (let y = 0; y < qr.size; y++) {
            for (let x = 0; x < qr.size; x++) {
                if (qr.modules[y * qr.size + x]) octx.fillRect((x + quiet) * mod, (y + quiet) * mod, mod, mod);
            }
        }
        layer._qr = off;
        layer._qrKey = key;
        layer._qrPx = px;
    }
    if (layer._qr) ctx.drawImage(layer._qr, layer.x, layer.y, layer._qrPx, layer._qrPx);
}

/** Dark or light words, whichever reads on a `#rrggbb` card; null for any other colour. */
function wordsOn(colour) {
    const m = /^#([0-9a-f]{6})$/i.exec(String(colour || '').trim());
    if (!m) return null;
    const n = parseInt(m[1], 16);
    const lum = (0.2126 * ((n >> 16) & 255) + 0.7152 * ((n >> 8) & 255) + 0.0722 * (n & 255)) / 255;
    return lum > 0.6 ? '#141118' : '#ffffff';
}

// The branded end card: theme background, logo, a line of text. Fades in over
// the last image so the video ends on brand instead of stopping dead. A card
// from Video may carry its own background colour, logo, a second line and a
// QR code, each drawn only when given (S3, S13).
function paintOutro(ctx, plan, layer, time) {
    const start = layer.timing ? layer.timing.start : plan.duration - plan.outroSeconds;
    const p = Math.max(0, Math.min(1, (time - start) / 0.5));
    if (p <= 0) return;
    const { W, H, theme } = plan;
    const background = layer.background ? String(layer.background) : null;
    const ink = (background && wordsOn(background)) || theme.text;
    const logo = (layer.logo && plan.assets?.[layer.logo]?.img ? plan.assets[layer.logo] : null) || plan.logo;

    ctx.save();
    ctx.globalAlpha *= p;
    ctx.fillStyle = background || theme.bg;
    ctx.fillRect(0, 0, W, H);

    let y = H / 2;
    if (logo?.img) {
        const lw = W * 0.34;
        const lh = lw * (logo.height / Math.max(1, logo.width));
        ctx.drawImage(logo.img, (W - lw) / 2, H / 2 - lh - H * 0.02, lw, lh);
        y = H / 2 + H * 0.03;
    } else {
        y = H / 2 - plan.titleSize;
    }

    const line = layer.text;
    if (line) {
        ctx.font = `700 ${plan.titleSize}px ${FONT_STACK}`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        ctx.fillStyle = ink;
        ctx.fillText(line, W / 2, y);
    }
    const second = String(layer.subtitle || '').trim();
    if (second) {
        const size = Math.round(plan.titleSize * 0.55);
        ctx.font = `500 ${size}px ${FONT_STACK}`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        ctx.fillStyle = ink;
        ctx.fillText(second, W / 2, y + (line ? plan.titleSize * 1.3 : 0));
    }
    // The QR code only once an address is typed: never one made up.
    const address = String(layer.qr || '').trim();
    if (address) {
        const size = Math.round(Math.min(W, H) * 0.2);
        const code = layer._qrLayer || (layer._qrLayer = {});
        // In the lower right corner, clear of the words in the middle.
        code.data = address;
        code.size = size;
        code.x = W - size - Math.round(W * 0.04);
        code.y = H - size - Math.round(H * 0.06);
        paintQr(ctx, plan, code);
    }
    ctx.restore();
}

/** A colour a layer names: the theme's text, dim or accent, or the colour itself. */
const themed = (theme, c, fallback) => (c === 'text' ? theme.text : c === 'dim' ? theme.dim : c === 'accent' ? theme.accent : (c || fallback));

// The bar along the foot. From Video it may carry its own colour, height (a
// share of the frame's) and the times it breaks at (`cuts`, from its markers
// or clips), drawn as pieces with a small gap between (S1).
function paintProgress(ctx, plan, layer, time) {
    const { W, H, theme } = plan;
    const own = Number(layer?.height);
    const h = Math.max(4, Math.round(H * (own > 0 ? Math.min(own, 0.1) : 0.004)));
    const track = theme.key === 'light' ? 'rgba(0,0,0,0.12)' : 'rgba(255,255,255,0.16)';
    const fill = themed(theme, layer?.color, theme.accent);
    // A bar with a window of its own (a clip on an editor's timeline) fills
    // over that window; the compiled one, over the whole video.
    const from = layer?.timing ? layer.timing.start : 0;
    const span = layer?.timing ? Math.max(0.001, layer.timing.end - layer.timing.start) : plan.duration;
    const done = W * Math.max(0, Math.min(1, (time - from) / span));
    const cuts = Array.isArray(layer?.cuts) ? layer.cuts.map((t) => (t - from) / span).filter((f) => f > 0 && f < 1) : [];
    if (!cuts.length) {
        ctx.fillStyle = track;
        ctx.fillRect(0, H - h, W, h);
        ctx.fillStyle = fill;
        ctx.fillRect(0, H - h, done, h);
        return;
    }
    const gap = Math.max(2, W * 0.004);
    const edges = [0, ...cuts, 1];
    const pieces = edges.slice(0, -1).map((f, i) => [f * W + (i ? gap / 2 : 0), edges[i + 1] * W - (i < edges.length - 2 ? gap / 2 : 0)]);
    ctx.fillStyle = track;
    for (const [a, b] of pieces) if (b > a) ctx.fillRect(a, H - h, b - a, h);
    ctx.fillStyle = fill;
    for (const [a, b] of pieces) {
        const end = Math.min(b, done);
        if (end > a) ctx.fillRect(a, H - h, end - a, h);
    }
}

// Open and close on black — a hard cut from frame zero looks like a glitch.
// With a window of its own (a clip on an editor's timeline) the two fades are
// at that window's ends, each `seconds` long.
function paintEdges(ctx, plan, layer, time) {
    const { W, H, theme } = plan;
    const own = layer?.timing || null;
    const length = own ? own.end - own.start : plan.duration;
    const edge = own ? Math.min(Math.max(0, Number(layer.seconds) || 0.45), length / 2) : (plan.opts.edgeFadeSeconds ?? 0.45);
    if (edge <= 0) return;
    const at = own ? time - own.start : time;
    const dip = at < edge ? 1 - at / edge : (at > length - edge ? 1 - (length - at) / edge : 0);
    if (dip > 0) {
        ctx.fillStyle = theme.key === 'light' ? `rgba(255,255,255,${dip})` : `rgba(0,0,0,${dip})`;
        ctx.fillRect(0, 0, W, H);
    }
}

const PAINTERS = {
    photo: paintPhoto,
    video: paintVideo,
    gradient: paintGradient,
    caption: paintCaption,
    title: paintTitle,
    image: paintImage,
    text: paintText,
    qr: paintQr,
    outro: paintOutro,
    progress: paintProgress,
    edges: paintEdges,
};

// ── extension layer types ────────────────────────────────────────────────────

/**
 * Layer types this file does not ship.
 *
 * WHY A REGISTRY AND NOT MORE PAINTERS. This renderer is under an extraction
 * gate: harness/serve.cjs renders 60 frames through it and through the frozen
 * ERP copy in harness/baseline.js and compares them byte for byte. That gate is
 * the proof behind "a migrated ERP template renders identically here", and it
 * keeps meaning something only while the two files can still be diffed by a
 * human.
 *
 * Studio's own toolset — word art, vector shapes, per-pixel adjustments — is
 * therefore NOT inlined here. It lives in wordart.js / shapes.js / adjust.js
 * and arrives through this map. Everything the map adds to the hot loop is
 * guarded on a property no baseline plan carries, so a baseline look takes the
 * branches it always took and the gate stays green while the feature set grows.
 * Adding a tool is a new file, not an edit to this one.
 *
 * A def is `{ paint, compile, bounds?, resizable? }`:
 *   paint(ctx, plan, layer, time)   draws it. Opacity, rotation, filters, blend
 *                                   and mask are applied by the caller — an
 *                                   extension painter touches none of them,
 *                                   exactly like a built-in one.
 *   compile(patch, cx)              stored patch -> compiled layer, using the
 *                                   same fractional-geometry contract every
 *                                   built-in layer uses. Return null to drop it.
 *   bounds(ctx, plan, layer)        selection rectangle; omit to use the
 *                                   fractional box an appended layer has.
 */
const LAYER_TYPES = new Map();

/** The selection box of a layer that stores centred fractional geometry. */
function fractionalBounds(plan, layer) {
    if (!layer || layer.fw === undefined || layer.fw === null) return null;
    const w = plan.W * layer.fw;
    const h = layer.fh ? plan.H * layer.fh : w;
    return { x: plan.W * (layer.fx ?? 0.5) - w / 2, y: plan.H * (layer.fy ?? 0.5) - h / 2, w, h };
}

/**
 * Clip the context to a layer's mask.
 *
 * A mask is stored FRACTIONALLY like everything else, so one recipe masks the
 * same part of the picture at 9:16 and at 1:1. Shapes: 'rect' (with a corner
 * radius), 'ellipse', 'polygon' (fractional point pairs). `invert` keeps the
 * OUTSIDE instead, which is how you punch a hole rather than cut one out — done
 * with an even-odd fill of the full frame plus the shape, because a canvas clip
 * has no inverse.
 *
 * HARD EDGES ONLY, DELIBERATELY. A feathered or gradient mask cannot be a clip
 * at all: it needs the layer painted to its own surface and then multiplied by
 * an alpha ramp. That is a composite, not a clip, so it belongs to the
 * adjustment layer in adjust.js where the offscreen surface already exists —
 * putting a half-working `feather` here would be the kind of almost-right that
 * costs more than the missing feature.
 */
function clipToMask(ctx, plan, layer) {
    const m = layer.mask;
    if (!m || !m.shape) return;
    const { W, H } = plan;
    const x = W * (m.fx ?? 0.5);
    const y = H * (m.fy ?? 0.5);
    const w = W * (m.fw ?? 0.5);
    const h = H * (m.fh ?? (m.fw ?? 0.5));

    ctx.beginPath();
    if (m.invert) {
        // Outer rectangle first; 'evenodd' then treats the shape as a hole.
        ctx.rect(0, 0, W, H);
    }
    if (m.shape === 'ellipse') {
        ctx.ellipse(x, y, w / 2, h / 2, 0, 0, Math.PI * 2);
    } else if (m.shape === 'polygon' && Array.isArray(m.points) && m.points.length > 2) {
        m.points.forEach(([px, py], i) => {
            const ax = W * px;
            const ay = H * py;
            if (i === 0) ctx.moveTo(ax, ay); else ctx.lineTo(ax, ay);
        });
        ctx.closePath();
    } else {
        const r = Math.max(0, Math.min(Math.min(w, h) / 2, W * (m.radius ?? 0)));
        if (r > 0 && typeof ctx.roundRect === 'function') ctx.roundRect(x - w / 2, y - h / 2, w, h, r);
        else ctx.rect(x - w / 2, y - h / 2, w, h);
    }
    ctx.clip(m.invert ? 'evenodd' : 'nonzero');
}

// ── painted masks and warped pictures (the Image editor, I10 and I14) ────────
//
// What clipToMask above leaves out on purpose: a mask PAINTED as a bitmap,
// soft-edged and feathered, multiplies the layer's own alpha. That needs the
// layer on a surface of its own, so a layer with one is drawn there by the
// wrapper (beginMasked), cut by its mask with `destination-in`, and laid on
// the frame with its opacity and blend (endMasked). An adjustment layer's
// surface starts as a copy of the frame so far, which is what it adjusts.

/** A surface to draw on, `w` × `h`: an OffscreenCanvas where there is one. */
function makeSurface(w, h) {
    const s = typeof OffscreenCanvas === 'function' ? new OffscreenCanvas(w, h) : document.createElement('canvas');
    if (s.width !== w) s.width = w;
    if (s.height !== h) s.height = h;
    return s;
}

/** A layer's painted mask, from its patch: its bitmap, its place in plan pixels and how it is read. */
function compilePaintMask(m, plan) {
    if (!m || typeof m !== 'object' || !m.url) return null;
    const { W, H } = plan;
    const num = (v, d) => (Number.isFinite(Number(v)) ? Number(v) : d);
    return {
        src: plan.assets?.[m.url] || null,
        x: W * num(m.fx, 0),
        y: H * num(m.fy, 0),
        w: W * num(m.fw, 1),
        h: H * num(m.fh, 1),
        // What lies beyond the bitmap's edges (after the canvas grew): shown, or hidden.
        outside: m.outside === 0 ? 0 : 1,
        // Stored as a fraction of the canvas's width, like every other length.
        feather: Math.max(0, W * num(m.feather, 0)),
        invert: !!m.invert,
        off: !!m.off,
        rev: m.rev ?? 0,
        // A mask that followed its layer through a turn or a transform lies on four corners.
        corners: Array.isArray(m.corners) && m.corners.length === 4 && m.corners.every((c) => Array.isArray(c) && Number.isFinite(Number(c[0])) && Number.isFinite(Number(c[1])))
            ? m.corners.map(([x, y]) => [W * Number(x), H * Number(y)])
            : null,
    };
}

/**
 * A mask's bitmap laid on its four corners on `g` (the plan's pixels): by a
 * plain transform where the corners make a parallelogram (moved, scaled,
 * turned, skewed), exactly; through the projective warp where they do not
 * (perspective, a distorted corner).
 */
function drawMaskOnCorners(g, img, q, W, H) {
    const iw = img.width || img.naturalWidth || 1;
    const ih = img.height || img.naturalHeight || 1;
    const flat = Math.abs(q[0][0] + q[2][0] - q[1][0] - q[3][0]) < 0.01 && Math.abs(q[0][1] + q[2][1] - q[1][1] - q[3][1]) < 0.01;
    if (flat) {
        g.save();
        g.setTransform((q[1][0] - q[0][0]) / iw, (q[1][1] - q[0][1]) / iw, (q[3][0] - q[0][0]) / ih, (q[3][1] - q[0][1]) / ih, q[0][0], q[0][1]);
        g.drawImage(img, 0, 0, iw, ih);
        g.restore();
        return;
    }
    const b = quadBounds(q);
    const x0 = Math.max(0, Math.floor(b.x));
    const y0 = Math.max(0, Math.floor(b.y));
    const w = Math.min(W, Math.ceil(b.x + b.w)) - x0;
    const h = Math.min(H, Math.ceil(b.y + b.h)) - y0;
    if (w <= 0 || h <= 0) return;
    const src = makeSurface(iw, ih);
    const sc = src.getContext('2d', { willReadFrequently: true });
    sc.drawImage(img, 0, 0);
    const px = sc.getImageData(0, 0, iw, ih);
    const data = warpPixels({ data: px.data, width: iw, height: ih }, q.map(([x, y]) => [x - x0, y - y0]), { width: w, height: h });
    const out = makeSurface(w, h);
    const oc = out.getContext('2d');
    const id = oc.createImageData(w, h);
    id.data.set(data);
    oc.putImageData(id, 0, 0);
    g.drawImage(out, x0, y0);
}

const maskCache = new WeakMap();
const NO_SOURCE = {};

/**
 * The mask a layer is cut by, as an alpha surface the size of the plan:
 * the painted bitmap where it lies, `outside` beyond it, feathered by a
 * blur and inverted when asked. Cached on the bitmap until any of that changes
 * (a window painting the bitmap in place bumps its `version`).
 */
export function paintMaskSurface(plan, pm) {
    const W = Math.max(1, Math.round(plan.W));
    const H = Math.max(1, Math.round(plan.H));
    const owner = pm.src || NO_SOURCE;
    const key = [W, H, pm.x, pm.y, pm.w, pm.h, pm.outside, pm.feather.toFixed(2), pm.invert, pm.rev, owner.version ?? 0, pm.corners ? pm.corners.map((c) => `${c[0].toFixed(2)},${c[1].toFixed(2)}`).join(';') : ''].join('|');
    const cached = maskCache.get(owner);
    if (cached && cached.key === key) return cached.surface;
    // The mask at the plan's size: what lies beyond the bitmap, then the bitmap.
    const flat = makeSurface(W, H);
    const f = flat.getContext('2d');
    f.setTransform(1, 0, 0, 1, 0, 0);
    f.clearRect(0, 0, W, H);
    if (pm.outside) {
        f.fillStyle = '#ffffff';
        f.fillRect(0, 0, W, H);
        if (pm.corners) {
            f.save();
            f.globalCompositeOperation = 'destination-out';
            f.beginPath();
            pm.corners.forEach(([x, y], i) => (i ? f.lineTo(x, y) : f.moveTo(x, y)));
            f.closePath();
            f.fillStyle = '#000000';
            f.fill();
            f.restore();
        } else {
            f.clearRect(pm.x, pm.y, pm.w, pm.h);
        }
    }
    if (pm.src?.img && pm.corners) drawMaskOnCorners(f, pm.src.img, pm.corners, W, H);
    else if (pm.src?.img) f.drawImage(pm.src.img, pm.x, pm.y, pm.w, pm.h);
    else if (!pm.src) {
        // A mask whose bitmap is missing hides nothing.
        f.fillStyle = '#ffffff';
        f.fillRect(0, 0, W, H);
    }
    // Padded by three spreads of the blur with the canvas's own edges held out
    // into it, so a feather softens the mask's edges and never the canvas's.
    const sigma = pm.feather / 2;
    const pad = sigma > 0 ? Math.ceil(sigma * 3) : 0;
    let base = flat;
    if (pad) {
        base = makeSurface(W + 2 * pad, H + 2 * pad);
        const b = base.getContext('2d');
        b.clearRect(0, 0, base.width, base.height);
        b.drawImage(flat, pad, pad);
        b.drawImage(flat, 0, 0, 1, H, 0, pad, pad, H);
        b.drawImage(flat, W - 1, 0, 1, H, pad + W, pad, pad, H);
        b.drawImage(flat, 0, 0, W, 1, pad, 0, W, pad);
        b.drawImage(flat, 0, H - 1, W, 1, pad, pad + H, W, pad);
        b.drawImage(flat, 0, 0, 1, 1, 0, 0, pad, pad);
        b.drawImage(flat, W - 1, 0, 1, 1, pad + W, 0, pad, pad);
        b.drawImage(flat, 0, H - 1, 1, 1, 0, pad + H, pad, pad);
        b.drawImage(flat, W - 1, H - 1, 1, 1, pad + W, pad + H, pad, pad);
    }
    let shaped = base;
    if (sigma > 0) {
        shaped = makeSurface(base.width, base.height);
        const s = shaped.getContext('2d');
        s.filter = `blur(${sigma.toFixed(2)}px)`;
        s.drawImage(base, 0, 0);
        s.filter = 'none';
    }
    const surface = makeSurface(W, H);
    const out = surface.getContext('2d');
    out.setTransform(1, 0, 0, 1, 0, 0);
    out.clearRect(0, 0, W, H);
    if (pm.invert) {
        out.fillStyle = '#ffffff';
        out.fillRect(0, 0, W, H);
        out.globalCompositeOperation = 'destination-out';
    }
    out.drawImage(shaped, -pad, -pad);
    out.globalCompositeOperation = 'source-over';
    maskCache.set(owner, { key, surface });
    return surface;
}

/** Start a masked layer: a clear surface the size of the frame (a copy of it, for an adjustment). */
function beginMasked(ctx, plan, layer) {
    const w = Math.max(1, Math.round(ctx.canvas?.width || plan.W));
    const h = Math.max(1, Math.round(ctx.canvas?.height || plan.H));
    const surface = makeSurface(w, h);
    const g = surface.getContext('2d');
    g.setTransform(1, 0, 0, 1, 0, 0);
    g.clearRect(0, 0, w, h);
    if (layer.type === 'adjust' && ctx.canvas) g.drawImage(ctx.canvas, 0, 0);
    g.save();
    const m = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
    if (m && typeof g.setTransform === 'function') g.setTransform(m);
    return { surface, g, transform: m };
}

/** Finish a masked layer: cut it by its mask (when it has one), then lay it on the frame with the alpha and blend set there. */
function endMasked(ctx, plan, masked, pm) {
    const { surface, g, transform } = masked;
    g.restore();
    if (pm) {
        g.save();
        if (transform) g.setTransform(transform);
        g.globalAlpha = 1;
        g.filter = 'none';
        g.globalCompositeOperation = 'destination-in';
        g.drawImage(paintMaskSurface(plan, pm), 0, 0);
        g.restore();
    }
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.drawImage(surface, 0, 0);
    ctx.restore();
}

// ── a look on one clip (S14) ─────────────────────────────────────────────────
//
// A look (an adjustment layer) put `on` one clip colours that clip's own
// pixels and nothing under it: the clip is painted on a surface of its own,
// as a layer with a painted mask is, the look adjusts that surface where the
// clip stands, and the surface is laid on the frame with the clip's alpha
// and blend. Its shape, turn, fade, wipe and inset corners all come out as
// the clip draws them, because it is the clip's pixels that are changed. The
// layer type does the colouring (its `paintOn`); a look whose clip is not on
// the frame at that instant changes nothing.

/** Where the layer just painted on `g` stands on its surface, in the surface's pixels, as a whole-pixel box; null when off it. */
function paintedRegion(g, plan, layer) {
    const b = layerBounds(g, plan, layer) || { x: 0, y: 0, w: plan.W, h: plan.H };
    const m = typeof g.getTransform === 'function' ? g.getTransform() : null;
    const corners = [[b.x, b.y], [b.x + b.w, b.y], [b.x, b.y + b.h], [b.x + b.w, b.y + b.h]]
        .map(([x, y]) => (m ? [m.a * x + m.c * y + m.e, m.b * x + m.d * y + m.f] : [x, y]));
    const W = g.canvas?.width || plan.W;
    const H = g.canvas?.height || plan.H;
    const x0 = Math.max(0, Math.floor(Math.min(...corners.map((p) => p[0]))));
    const y0 = Math.max(0, Math.floor(Math.min(...corners.map((p) => p[1]))));
    const x1 = Math.min(W, Math.ceil(Math.max(...corners.map((p) => p[0]))));
    const y1 = Math.min(H, Math.ceil(Math.max(...corners.map((p) => p[1]))));
    return x1 > x0 && y1 > y0 ? { x: x0, y: y0, w: x1 - x0, h: y1 - y0 } : null;
}

/** The looks put on a clip, applied to its own surface: each as strong as its opacity, its fades and its keyed opacity make it. */
function paintLooks(g, plan, layer, looks, time) {
    const region = paintedRegion(g, plan, layer);
    if (!region) return;
    for (const look of looks) {
        const local = look.timing ? time - look.timing.start : time;
        const keyed = look.keys ? keyValueAt(look.keys.opacity, local) : null;
        const env = envelopeAt(plan, look, time);
        const strength = Math.max(0, Math.min(1, (look.opacity ?? 1) * (env ? env.alpha : 1) * (keyed ?? 1)));
        if (!(strength > 0)) continue;
        g.save();
        g.setTransform(1, 0, 0, 1, 0, 0);
        LAYER_TYPES.get(look.type).paintOn(g, plan, look, region, strength, time);
        g.restore();
    }
}

/** A layer that is a look on one clip: painted with that clip, not where it stands in the stack. */
const isLookOn = (layer) => Boolean(layer.on) && typeof LAYER_TYPES.get(layer.type)?.paintOn === 'function';

const warpCache = new WeakMap();

/**
 * A picture mapped onto its four corners (free transform, perspective):
 * drawn at about the size it lands so the map does not alias, warped pixel by
 * pixel, and kept until the corners or the picture change.
 */
function paintWarped(ctx, plan, layer, entry) {
    const q = layer.corners;
    const b = quadBounds(q);
    const x0 = Math.floor(b.x);
    const y0 = Math.floor(b.y);
    const w = Math.ceil(b.x + b.w) - x0;
    const h = Math.ceil(b.y + b.h) - y0;
    if (w <= 0 || h <= 0 || w * h > 64e6) return;
    const key = [q.map((p) => `${p[0].toFixed(2)},${p[1].toFixed(2)}`).join(';'), layer.rev ?? 0, entry.version ?? 0].join('|');
    let byLayer = warpCache.get(entry);
    if (!byLayer) { byLayer = new Map(); warpCache.set(entry, byLayer); }
    let hit = byLayer.get(layer.id);
    if (!hit || hit.key !== key) {
        const len = (a, c) => Math.hypot(c[0] - a[0], c[1] - a[1]);
        const across = Math.max(len(q[0], q[1]), len(q[3], q[2]));
        const down = Math.max(len(q[0], q[3]), len(q[1], q[2]));
        const k = Math.min(1, Math.max(across / entry.width, down / entry.height) * 1.25);
        const sw = Math.max(1, Math.round(entry.width * k));
        const sh = Math.max(1, Math.round(entry.height * k));
        const small = makeSurface(sw, sh);
        const sc = small.getContext('2d', { willReadFrequently: true });
        sc.imageSmoothingEnabled = true;
        sc.imageSmoothingQuality = 'high';
        sc.drawImage(entry.img, 0, 0, sw, sh);
        const px = sc.getImageData(0, 0, sw, sh);
        const data = warpPixels({ data: px.data, width: sw, height: sh }, q.map(([x, y]) => [x - x0, y - y0]), { width: w, height: h });
        const surface = makeSurface(w, h);
        const s = surface.getContext('2d');
        const img = s.createImageData(w, h);
        img.data.set(data);
        s.putImageData(img, 0, 0);
        hit = { key, surface };
        byLayer.set(layer.id, hit);
    }
    ctx.save();
    if (layer.shadow) {
        ctx.shadowColor = 'rgba(0,0,0,0.45)';
        ctx.shadowBlur = Math.round(plan.W * 0.012);
    }
    ctx.drawImage(hit.surface, x0, y0);
    ctx.restore();
}

/**
 * Register a layer type. Idempotent by design: a module that registers itself
 * on import has to survive being imported twice (the editor page and the render
 * path are compiled separately), so re-registering a type replaces rather than
 * throws.
 */
export function registerLayerType(type, def) {
    if (!type || typeof type !== 'string') throw new Error('registerLayerType needs a type name');
    if (!def || typeof def.paint !== 'function') throw new Error(`layer type ${type} needs a paint()`);
    LAYER_TYPES.set(type, def);
    return type;
}

/** Which extension types are loaded — for an editor building its Add menu. */
export function registeredLayerTypes() {
    return [...LAYER_TYPES.keys()];
}

/**
 * The default stack, compiled from the legacy options — which is why every
 * pre-layer caller keeps working: options are sugar, layers are truth.
 * Geometry for the static overlays (logo, footer) resolves to pixels HERE,
 * once, so their painters stay trivially dumb and templates can later swap in
 * fractional coordinates at the same spot.
 */
export function compileLayers(plan) {
    const { W, H, opts, margin, pad, lineHeight, maxVisibleLines } = plan;
    const layers = [];
    // An editor's project compiles nothing of its own: every layer it shows
    // is one of its patches.
    if (opts.bare) return layers;

    // One layer per photo. The crossfade that used to live inside the
    // slideshow painter is photo N+1's `enter` overlapping photo N's window —
    // the same windows and the same ramps the old loop computed, written down.
    // The first photo gets no enter and only 'push' gives a photo an exit
    // (everything else is simply covered by the incoming one) — exactly the
    // `i > 0` / `i < n-1` guards the old painter carried.
    const tr = opts.transition || 'fade';
    const ENTER_FOR = { fade: 'fade', slide: 'slide-left', push: 'push', zoom: 'zoom' };
    const enterKind = plan.fade > 0 ? (ENTER_FOR[tr] || 'none') : 'none';
    plan.images.forEach((entry, i) => {
        layers.push({
            id: `photo-${i + 1}`, type: 'photo', name: `Photo ${i + 1}`,
            index: i,
            timing: { start: plan.slots[i].start, end: plan.slots[i].end },
            enter: i > 0 && enterKind !== 'none'
                ? { kind: enterKind, seconds: plan.fade }
                : { kind: 'none', seconds: 0 },
            exit: tr === 'push' && plan.fade > 0 && i < plan.images.length - 1
                ? { kind: 'push', seconds: plan.fade }
                : { kind: 'none', seconds: 0 },
        });
    });

    if (opts.textPosition === 'bottom') layers.push({ id: 'gradient', type: 'gradient', name: 'Caption shade' });
    layers.push({ id: 'caption', type: 'caption', name: 'Caption' });

    if (opts.showTitle && plan.title) {
        layers.push({ id: 'title', type: 'title', name: 'Title card', timing: { start: 0, end: opts.titleSeconds } });
    }

    if (plan.logo?.img) {
        // Anchored to where the caption box sits at its FULL height, not its
        // current one. Tied to the growing box it would creep up the frame as
        // the text typed, which reads as a wobble rather than a watermark.
        const lw = W * Math.max(0.04, Math.min(0.4, opts.logoScale));
        const lh = lw * (plan.logo.height / Math.max(1, plan.logo.width));
        const fullBoxH = maxVisibleLines * lineHeight + pad * 2;
        const captionTopFull = opts.textPosition === 'middle'
            ? (H - fullBoxH) / 2
            : H - margin - fullBoxH;
        const bottomY = Math.max(margin, captionTopFull - margin * 0.45 - lh);
        const pos = opts.logoPosition || 'top-right';
        layers.push({
            id: 'logo', type: 'image', name: 'Logo', src: plan.logo,
            x: pos.endsWith('left') ? margin : W - margin - lw,
            y: pos.startsWith('top') ? margin : bottomY,
            w: lw, h: lh,
            opacity: opts.logoOpacity, shadow: true,
            draggable: true,
        });
    }

    if (opts.footer) {
        const sizePx = Math.round(plan.bodySize * 0.62);
        layers.push({
            id: 'footer', type: 'text', name: 'Footer', text: opts.footer,
            font: `600 ${sizePx}px ${FONT_STACK}`,
            sizePx,
            color: plan.theme.dim, align: 'center', baseline: 'bottom',
            x: W / 2, y: H - Math.round(margin * 0.28),
            draggable: true,
        });
    }

    if (plan.outroSeconds > 0) {
        layers.push({
            id: 'outro', type: 'outro', name: 'Outro card',
            text: String(opts.outroText || opts.footer || '').trim(),
            timing: { start: plan.duration - plan.outroSeconds, end: plan.duration + 1 },
        });
    }
    if (opts.showProgress) layers.push({ id: 'progress', type: 'progress', name: 'Progress bar' });
    layers.push({ id: 'edges', type: 'edges', name: 'Fade in/out' });

    // The universal envelope: every layer leaves compile with the same five
    // things — order, timing, entry/exit, geometry (where it applies), state.
    // z is compile order, so an untouched recipe stacks exactly as it always
    // did; `timing: null` means the whole video, however long it becomes.
    layers.forEach((l, i) => {
        l.z = (i + 1) * 10;
        if (l.visible === undefined) l.visible = true;
        if (l.timing === undefined) l.timing = null;
        if (!l.enter) l.enter = { kind: 'none', seconds: 0 };
        if (!l.exit) l.exit = { kind: 'none', seconds: 0 };
    });

    return layers;
}

// ── QR encoding ──────────────────────────────────────────────────────────────
// A self-contained byte-mode QR encoder (versions 1–10, EC level M, penalty-
// chosen mask). Written here rather than pulled in because this package's
// zero-dependency, single-file contract is what lets the same code run in the
// editor page and in a render worker with no build step — and a QR layer is
// useless if it can't render everywhere the videos do.
// Correctness is proven by round-trip in the harness: painted pixels are
// DECODED with an independent reader and must yield the input string.

const QR_EC_M = {
    // version → [totalDataCodewords, ecPerBlock, [blockDataSizes...]]
    1: [16, 10, [16]],
    2: [28, 16, [28]],
    3: [44, 26, [44]],
    4: [64, 18, [32, 32]],
    5: [86, 24, [43, 43]],
    6: [108, 16, [27, 27, 27, 27]],
    7: [124, 18, [31, 31, 31, 31]],
    8: [154, 22, [38, 38, 39, 39]],
    9: [182, 22, [36, 36, 36, 37, 37]],
    10: [216, 26, [43, 43, 43, 43, 44]],
};
const QR_ALIGN = { 1: [], 2: [6, 18], 3: [6, 22], 4: [6, 26], 5: [6, 30], 6: [6, 34], 7: [6, 22, 38], 8: [6, 24, 42], 9: [6, 26, 46], 10: [6, 28, 50] };

const GF_EXP = new Array(512);
const GF_LOG = new Array(256);
(() => {
    let x = 1;
    for (let i = 0; i < 255; i++) {
        GF_EXP[i] = x;
        GF_LOG[x] = i;
        x <<= 1;
        if (x & 0x100) x ^= 0x11d;
    }
    for (let i = 255; i < 512; i++) GF_EXP[i] = GF_EXP[i - 255];
})();
const gfMul = (a, b) => (a && b ? GF_EXP[GF_LOG[a] + GF_LOG[b]] : 0);

// Reed-Solomon ECC by plain polynomial division. The generator is built
// HIGHEST-degree-first (gen[0] is the leading, monic coefficient) because the
// division loop below aligns gen[0] with the current position — mixing the two
// orderings is the classic way to corrupt every ECC block at ecLen >= 2.
function rsEccDivide(data, ecLen) {
    let gen = [1];
    for (let i = 0; i < ecLen; i++) {
        // gen(x) · (x + α^i), keeping highest-first order
        const next = new Array(gen.length + 1).fill(0);
        for (let j = 0; j < gen.length; j++) {
            next[j] ^= gen[j];
            next[j + 1] ^= gfMul(gen[j], GF_EXP[i]);
        }
        gen = next;
    }
    const buf = [...data, ...new Array(ecLen).fill(0)];
    for (let i = 0; i < data.length; i++) {
        const factor = buf[i];
        if (!factor) continue;
        for (let j = 0; j < gen.length; j++) buf[i + j] ^= gfMul(gen[j], factor);
    }
    return buf.slice(data.length);
}

/**
 * Encode `text` (UTF-8 bytes) as a QR matrix. Returns { size, modules } where
 * modules is a flat Uint8Array (1 = dark), or null when the text is too long
 * for version 10 (216 bytes at EC M) — callers skip the layer rather than
 * render an unscannable code.
 */
export function qrEncode(text) {
    const bytes = [];
    for (const ch of new TextEncoder().encode(String(text))) bytes.push(ch);

    let version = 0;
    for (let v = 1; v <= 10; v++) {
        const cap = QR_EC_M[v][0] - (v >= 10 ? 4 : 3); // mode(4b)+count(8|16b) rounded up
        if (bytes.length <= cap) { version = v; break; }
    }
    if (!version) return null;

    const [dataLen, ecLen, blockSizes] = QR_EC_M[version];
    const countBits = version >= 10 ? 16 : 8;

    // bit stream: mode 0100, count, data, terminator, pad
    const bits = [];
    const push = (val, n) => { for (let i = n - 1; i >= 0; i--) bits.push((val >> i) & 1); };
    push(0b0100, 4);
    push(bytes.length, countBits);
    for (const b of bytes) push(b, 8);
    const capacityBits = dataLen * 8;
    for (let i = 0; i < 4 && bits.length < capacityBits; i++) bits.push(0);
    while (bits.length % 8) bits.push(0);
    const codewords = [];
    for (let i = 0; i < bits.length; i += 8) {
        let b = 0;
        for (let j = 0; j < 8; j++) b = (b << 1) | bits[i + j];
        codewords.push(b);
    }
    const pads = [0xec, 0x11];
    for (let i = 0; codewords.length < dataLen; i++) codewords.push(pads[i % 2]);

    // split into blocks, compute EC, interleave
    const blocks = [];
    let off = 0;
    for (const size of blockSizes) {
        const d = codewords.slice(off, off + size);
        off += size;
        blocks.push({ d, e: rsEccDivide(d, ecLen) });
    }
    const inter = [];
    const maxD = Math.max(...blockSizes);
    for (let i = 0; i < maxD; i++) for (const b of blocks) if (i < b.d.length) inter.push(b.d[i]);
    for (let i = 0; i < ecLen; i++) for (const b of blocks) inter.push(b.e[i]);

    // matrix scaffolding
    const size = 17 + version * 4;
    const modules = new Uint8Array(size * size);
    const reserved = new Uint8Array(size * size);
    const set = (x, y, v) => { modules[y * size + x] = v ? 1 : 0; reserved[y * size + x] = 1; };

    const finder = (cx, cy) => {
        for (let dy = -1; dy <= 7; dy++) for (let dx = -1; dx <= 7; dx++) {
            const x = cx + dx;
            const y = cy + dy;
            if (x < 0 || y < 0 || x >= size || y >= size) continue;
            const inOuter = dx >= 0 && dx <= 6 && dy >= 0 && dy <= 6;
            const onRing = inOuter && (dx === 0 || dx === 6 || dy === 0 || dy === 6);
            const inCore = dx >= 2 && dx <= 4 && dy >= 2 && dy <= 4;
            set(x, y, onRing || inCore);
        }
    };
    finder(0, 0);
    finder(size - 7, 0);
    finder(0, size - 7);

    // alignment patterns (skip any overlapping a finder)
    const centers = QR_ALIGN[version];
    for (const cy of centers) for (const cx of centers) {
        if ((cx <= 8 && cy <= 8) || (cx <= 8 && cy >= size - 9) || (cx >= size - 9 && cy <= 8)) continue;
        for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) {
            set(cx + dx, cy + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1);
        }
    }

    // timing patterns
    for (let i = 8; i < size - 8; i++) {
        if (!reserved[6 * size + i]) set(i, 6, i % 2 === 0);
        if (!reserved[i * size + 6]) set(6, i, i % 2 === 0);
    }

    // reserve format areas (values written after masking)
    for (let i = 0; i < 9; i++) {
        if (i !== 6) { reserved[8 * size + i] = 1; reserved[i * size + 8] = 1; }
    }
    for (let i = 0; i < 8; i++) {
        reserved[8 * size + (size - 1 - i)] = 1;
        reserved[(size - 1 - i) * size + 8] = 1;
    }
    modules[(size - 8) * size + 8] = 1; // the always-dark module
    reserved[(size - 8) * size + 8] = 1;

    // version info (v7+)
    if (version >= 7) {
        let rem = version;
        for (let i = 0; i < 12; i++) rem = (rem << 1) ^ ((rem >> 11) & 1 ? 0x1f25 : 0);
        const info = ((version << 12) | rem) >>> 0;
        for (let i = 0; i < 18; i++) {
            const bit = (info >> i) & 1;
            const a = Math.floor(i / 3);
            const b = (i % 3) + size - 11;
            set(a, b, bit);
            set(b, a, bit);
        }
    }

    // data placement: upward/downward zigzag, right to left, skipping col 6
    const dataBits = [];
    for (const cw of inter) for (let i = 7; i >= 0; i--) dataBits.push((cw >> i) & 1);
    let bitIdx = 0;
    let upward = true;
    for (let col = size - 1; col > 0; col -= 2) {
        if (col === 6) col--;
        for (let i = 0; i < size; i++) {
            const y = upward ? size - 1 - i : i;
            for (const x of [col, col - 1]) {
                if (reserved[y * size + x]) continue;
                modules[y * size + x] = bitIdx < dataBits.length ? dataBits[bitIdx] : 0;
                bitIdx++;
            }
        }
        upward = !upward;
    }

    // mask selection by penalty
    const maskFns = [
        (x, y) => (x + y) % 2 === 0,
        (x, y) => y % 2 === 0,
        (x, y) => x % 3 === 0,
        (x, y) => (x + y) % 3 === 0,
        (x, y) => (Math.floor(y / 2) + Math.floor(x / 3)) % 2 === 0,
        (x, y) => ((x * y) % 2) + ((x * y) % 3) === 0,
        (x, y) => (((x * y) % 2) + ((x * y) % 3)) % 2 === 0,
        (x, y) => (((x + y) % 2) + ((x * y) % 3)) % 2 === 0,
    ];

    const applyMask = (m) => {
        const out = new Uint8Array(modules);
        for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) {
            if (!reserved[y * size + x] && maskFns[m](x, y)) out[y * size + x] ^= 1;
        }
        // format info: EC M = 00, then mask
        let fmt = (0b00 << 3) | m;
        let rem = fmt;
        for (let i = 0; i < 10; i++) rem = (rem << 1) ^ ((rem >> 9) & 1 ? 0x537 : 0);
        const info = (((fmt << 10) | rem) ^ 0x5412) >>> 0;
        const fbit = (i) => (info >> i) & 1;
        for (let i = 0; i < 6; i++) out[8 * size + i] = fbit(14 - i);
        out[8 * size + 7] = fbit(8);
        out[8 * size + 8] = fbit(7);
        out[7 * size + 8] = fbit(6);
        for (let i = 0; i < 6; i++) out[(5 - i) * size + 8] = fbit(5 - i) ? 1 : 0;
        // second copy
        for (let i = 0; i < 7; i++) out[(size - 1 - i) * size + 8] = fbit(14 - i);
        for (let i = 0; i < 8; i++) out[8 * size + (size - 8 + i)] = fbit(7 - i);
        out[(size - 8) * size + 8] = 1; // dark module survives
        return out;
    };

    const penalty = (grid) => {
        let score = 0;
        const at = (x, y) => grid[y * size + x];
        // N1: runs
        for (let pass = 0; pass < 2; pass++) {
            for (let a = 0; a < size; a++) {
                let run = 1;
                let prev = pass ? at(a, 0) : at(0, a);
                for (let b = 1; b < size; b++) {
                    const cur = pass ? at(a, b) : at(b, a);
                    if (cur === prev) run++;
                    else { if (run >= 5) score += 3 + (run - 5); run = 1; prev = cur; }
                }
                if (run >= 5) score += 3 + (run - 5);
            }
        }
        // N2: 2x2 blocks
        for (let y = 0; y < size - 1; y++) for (let x = 0; x < size - 1; x++) {
            const v = at(x, y);
            if (v === at(x + 1, y) && v === at(x, y + 1) && v === at(x + 1, y + 1)) score += 3;
        }
        // N3: finder-like 1011101 with 0000 on a side
        const pat1 = [1, 0, 1, 1, 1, 0, 1, 0, 0, 0, 0];
        const pat2 = [0, 0, 0, 0, 1, 0, 1, 1, 1, 0, 1];
        for (let pass = 0; pass < 2; pass++) {
            for (let a = 0; a < size; a++) for (let b = 0; b <= size - 11; b++) {
                let m1 = true;
                let m2 = true;
                for (let k = 0; k < 11; k++) {
                    const v = pass ? at(a, b + k) : at(b + k, a);
                    if (v !== pat1[k]) m1 = false;
                    if (v !== pat2[k]) m2 = false;
                }
                if (m1) score += 40;
                if (m2) score += 40;
            }
        }
        // N4: dark ratio
        let dark = 0;
        for (const v of grid) dark += v;
        score += Math.floor(Math.abs((dark * 100) / (size * size) - 50) / 5) * 10;
        return score;
    };

    let best = null;
    let bestScore = Infinity;
    for (let m = 0; m < 8; m++) {
        const g = applyMask(m);
        const s = penalty(g);
        if (s < bestScore) { bestScore = s; best = g; }
    }
    return { size, modules: best };
}

// ── editor support ───────────────────────────────────────────────────────────

/**
 * The on-canvas rectangle a layer occupies, for selection outlines and
 * hit-testing. Only movable layer kinds report bounds — the slideshow,
 * caption and chrome layers are configured from the panel, not dragged.
 * Text bounds need a ctx for measureText.
 */
export function layerBounds(ctx, plan, layer) {
    const ext = LAYER_TYPES.get(layer.type);
    if (ext) return ext.bounds ? ext.bounds(ctx, plan, layer) : fractionalBounds(plan, layer);
    if (layer.type === 'image') return { x: layer.x, y: layer.y, w: layer.w, h: layer.h };
    if (layer.type === 'qr') return { x: layer.x, y: layer.y, w: layer._qrPx || layer.size, h: layer._qrPx || layer.size };
    if ((layer.type === 'photo' || layer.type === 'video') && layer.fw) {
        // Only INSET photos/videos report bounds — full-stage ones are
        // configured from their lane and the inspector, not dragged.
        const entry = layer.type === 'photo' ? plan.images[layer.index] : videoEntry(plan, layer);
        const w = plan.W * layer.fw;
        const h = layer.fh ? plan.H * layer.fh : (entry ? w * srcAspect(entry, layer) : w);
        return { x: plan.W * (layer.fx ?? 0.3), y: plan.H * (layer.fy ?? 0.3), w, h };
    }
    if (layer.type === 'photo' || layer.type === 'video') {
        // Full-stage: the whole frame. Bounds exist so a selected cover
        // photo/clip gets corner handles — the first drag carves it into an
        // inset via resizePatch. hitTestLayers still ignores the body (its
        // `movable` gate needs fw), so clicks on the stage don't select it.
        return { x: 0, y: 0, w: plan.W, h: plan.H };
    }
    if (layer.type === 'text') {
        const lines = textLines(layer.text);
        ctx.save();
        ctx.font = layer.font;
        if (layer.rtl) ctx.direction = 'rtl';
        const widest = Math.max(...lines.map((line) => ctx.measureText(line).width));
        ctx.restore();
        const w = widest * fitScale(plan, layer, widest);
        const size = layer.sizePx || 24;
        const step = Math.round(size * lineGapOf(layer.fontFamily, LINE_GAP));
        const extra = (lines.length - 1) * step;
        const lift = layer.baseline === 'bottom' ? extra : layer.baseline === 'middle' ? extra / 2 : 0;
        const x0 = layer.align === 'center' ? layer.x - w / 2 : layer.align === 'right' ? layer.x - w : layer.x;
        const y0 = (layer.baseline === 'bottom' ? layer.y - size : layer.baseline === 'middle' ? layer.y - size / 2 : layer.y) - lift;
        // Padded a little so thin text is still clickable.
        return { x: x0 - 8, y: y0 - 6, w: w + 16, h: Math.round(size * 1.3) + extra + 8 };
    }
    return null;
}

/** Rotate point (x, y) about (cx, cy) by `deg` degrees. */
/** A lean in degrees as kept: a number, held to 80 either way; 0 when there is none. */
function skewDegrees(v) {
    const n = Number(v);
    return Number.isFinite(n) ? Math.round(Math.max(-80, Math.min(80, n)) * 100) / 100 : 0;
}

/**
 * A layer's lean as the tangents the canvas takes: `across` leans its upright
 * sides (the top slides right for a positive angle), `down` its level ones
 * (the right side drops), as the Image editor's skewCorners does for a picture.
 */
function skewTans(layer) {
    return { tx: Math.tan((skewDegrees(layer.skewX) * Math.PI) / 180), ty: Math.tan((skewDegrees(layer.skewY) * Math.PI) / 180) };
}

/**
 * A point (canvas pixels, already turned back) taken back through a layer's
 * lean about the middle of its box `b`, so it can be tested against the
 * upright box. A layer with no lean gives the point as it is.
 */
export function unleanPoint(layer, b, x, y) {
    if (!layer?.skewX && !layer?.skewY) return { x, y };
    const { tx, ty } = skewTans(layer);
    const cx = b.x + b.w / 2;
    const cy = b.y + b.h / 2;
    const dx = x - cx;
    const dy = y - cy;
    const det = 1 + tx * ty;
    return { x: cx + (dx + tx * dy) / det, y: cy + (dy - ty * dx) / det };
}

function rotatePoint(x, y, cx, cy, deg) {
    const a = (deg * Math.PI) / 180;
    const dx = x - cx;
    const dy = y - cy;
    return { x: cx + dx * Math.cos(a) - dy * Math.sin(a), y: cy + dx * Math.sin(a) + dy * Math.cos(a) };
}

/**
 * The topmost movable layer under canvas point (x, y), or null. Iterates in
 * PAINT order (z descending) so what LOOKS frontmost is what a click selects;
 * a rotated layer is tested by un-rotating the pointer into its frame.
 */
export function hitTestLayers(ctx, plan, x, y) {
    const ordered = [...plan.layers].sort((a, b) => (a.z || 0) - (b.z || 0));
    for (let i = ordered.length - 1; i >= 0; i--) {
        const layer = ordered[i];
        if (layer.visible === false) continue;
        const movable = layer.type === 'text' || layer.type === 'image' || layer.type === 'qr'
            || ((layer.type === 'photo' || layer.type === 'video') && layer.fw)
            || LAYER_TYPES.has(layer.type);
        if (!movable) continue;
        const b = layerBounds(ctx, plan, layer);
        if (!b) continue;
        let px = x;
        let py = y;
        if (layer.rot) ({ x: px, y: py } = rotatePoint(x, y, b.x + b.w / 2, b.y + b.h / 2, -layer.rot));
        // A leaned layer is found where it is drawn: the point is taken back through the lean.
        ({ x: px, y: py } = unleanPoint(layer, b, px, py));
        if (px >= b.x && px <= b.x + b.w && py >= b.y && py <= b.y + b.h) return { layer, bounds: b };
    }
    return null;
}

/**
 * The selection instrument: four corner handles plus a rotation stalk, in
 * canvas pixels, rotated with the layer. The editor draws these and feeds
 * pointer hits back through hitTestHandles / resizePatch.
 */
export function layerHandles(ctx, plan, layer) {
    const b = layerBounds(ctx, plan, layer);
    if (!b) return null;
    const cx = b.x + b.w / 2;
    const cy = b.y + b.h / 2;
    const stalk = Math.max(24, Math.round(plan.W * 0.022));
    const pts = [
        { kind: 'nw', x: b.x, y: b.y },
        { kind: 'ne', x: b.x + b.w, y: b.y },
        { kind: 'se', x: b.x + b.w, y: b.y + b.h },
        { kind: 'sw', x: b.x, y: b.y + b.h },
    ];
    // A full-stage photo/clip has corners (they carve an inset) but no
    // rotation stalk — it would sit off-canvas, and rotating a cover fit
    // only exposes the stage's own corners.
    const fullStage = (layer.type === 'photo' || layer.type === 'video') && !layer.fw;
    if (!fullStage) pts.push({ kind: 'rotate', x: cx, y: b.y - stalk });
    if (layer.rot) {
        for (const p of pts) Object.assign(p, rotatePoint(p.x, p.y, cx, cy, layer.rot));
    }
    return { bounds: b, center: { x: cx, y: cy }, handles: pts };
}

/** The handle under (x, y) within `tolerance` canvas pixels, or null. */
export function hitTestHandles(ctx, plan, layer, x, y, tolerance = 16) {
    const h = layerHandles(ctx, plan, layer);
    if (!h) return null;
    for (const p of h.handles) {
        if (Math.hypot(x - p.x, y - p.y) <= tolerance) {
            return { ...p, center: h.center, bounds: h.bounds };
        }
    }
    return null;
}

/**
 * Uniform scale factor for a corner drag. The anchor is the corner OPPOSITE
 * the grabbed one — the reflection of the handle through the centre, which is
 * the same world point whatever the rotation. k is the ratio of the pointer's
 * distance to that anchor now vs at grab time.
 */
export function scaleFromDrag(handleHit, start, current) {
    const anchor = { x: handleHit.center.x * 2 - handleHit.x, y: handleHit.center.y * 2 - handleHit.y };
    const d0 = Math.max(8, Math.hypot(start.x - anchor.x, start.y - anchor.y));
    const d1 = Math.max(8, Math.hypot(current.x - anchor.x, current.y - anchor.y));
    return d1 / d0;
}

/** The new box origin with the corner OPPOSITE the grabbed one held fixed. */
function anchoredOrigin(b0, kind, newW, newH) {
    if (kind === 'se') return { bx: b0.x, by: b0.y }; // anchor nw
    if (kind === 'sw') return { bx: b0.x + b0.w - newW, by: b0.y }; // anchor ne
    if (kind === 'ne') return { bx: b0.x, by: b0.y + b0.h - newH }; // anchor sw
    return { bx: b0.x + b0.w - newW, by: b0.y + b0.h - newH }; // 'nw' → anchor se
}

/**
 * The patch a corner-drag writes: size multiplied by k, position set so the
 * anchor corner stays put. Computed from the BOUNDS, not by mapping the
 * stored point affinely — text bounds carry constant padding and their width
 * comes from font metrics, so the only exact way is to build the target box
 * anchored, then invert the bounds formula back to the stored point. The
 * measurement here mirrors what applyLayerPatches will do with the patch,
 * so the anchor holds to the pixel after the plan rebuilds.
 *
 * A size is held within bounds that suit a video's frame, but a layer already
 * past one (a picture as wide as the canvas) is never sent the other way: asked
 * to be larger, it did shrink to the bound. `free` is for an image editor,
 * where a layer may be as large as asked, past the canvas too (B287).
 */
export function resizePatch(ctx, plan, layer, kind, k, { free = false } = {}) {
    const b0 = layerBounds(ctx, plan, layer);
    if (!b0 || !['nw', 'ne', 'se', 'sw'].includes(kind)) return null;
    const patch = { id: layer.id };

    if (layer.type === 'text') {
        const base = layer.sizeFrac || 0.035;
        const kk = Math.max(Math.min(0.015 / base, 1), free ? k : Math.min(Math.max(0.2 / base, 1), k));
        const newFrac = +(base * kk).toFixed(4);
        const sizePx = Math.max(10, Math.round(plan.W * newFrac));
        ctx.save();
        ctx.font = fontCss(layer.weight, sizePx, layer.fontFamily);
        if (layer.rtl) ctx.direction = 'rtl';
        const tw = Math.max(...textLines(layer.text).map((line) => ctx.measureText(line).width));
        ctx.restore();
        const newW = tw + 16; // the constants in layerBounds' text case
        const newH = Math.round(sizePx * 1.3) + 8;
        const { bx, by } = anchoredOrigin(b0, kind, newW, newH);
        const x0 = bx + 8;
        const yTop = by + 6;
        const xPt = layer.align === 'center' ? x0 + tw / 2 : layer.align === 'right' ? x0 + tw : x0;
        const yPt = layer.baseline === 'bottom' ? yTop + sizePx : layer.baseline === 'middle' ? yTop + sizePx / 2 : yTop;
        patch.sizeFrac = newFrac;
        patch.fx = +(xPt / plan.W).toFixed(4);
        patch.fy = +(yPt / plan.H).toFixed(4);
        return patch;
    }

    // Full-stage photo/clip: the first corner-drag carves the cover fit into
    // an inset. The new box is the stage scaled by k about the OPPOSITE
    // corner; cover-fit fills whatever box results, so both fractions are
    // written explicitly and the grabbed corner tracks the pointer.
    if ((layer.type === 'photo' || layer.type === 'video') && !layer.fw) {
        const kk = Math.max(0.12, Math.min(1, k));
        const newW = b0.w * kk;
        const newH = b0.h * kk;
        const { bx, by } = anchoredOrigin(b0, kind, newW, newH);
        patch.fx = +(bx / plan.W).toFixed(4);
        patch.fy = +(by / plan.H).toFixed(4);
        patch.fw = +(newW / plan.W).toFixed(4);
        patch.fh = +(newH / plan.H).toFixed(4);
        return patch;
    }

    // image / qr / inset photo: top-left anchored boxes with no padding.
    const baseFw = layer.fw ?? (layer.w ? layer.w / plan.W : 0.16);
    const least = free ? Math.max(0.0001, 1 / plan.W) : Math.min(0.03, baseFw);
    const kk = Math.max(least / baseFw, free ? k : Math.min(Math.max(0.9, baseFw) / baseFw, k));
    const newFw = +(baseFw * kk).toFixed(4);
    const scale = newFw / baseFw;
    const { bx, by } = anchoredOrigin(b0, kind, b0.w * scale, b0.h * scale);
    patch.fw = newFw;
    if (layer.fh) patch.fh = +(layer.fh * kk).toFixed(4);
    patch.fx = +(bx / plan.W).toFixed(4);
    patch.fy = +(by / plan.H).toFixed(4);
    return patch;
}

/**
 * Paint the frame at time `t`. Pure: same t always gives the same picture, so
 * the preview scrubber and the recorder share one code path. The frame is the
 * background plus plan.layers painted in z order (ascending — the sort is
 * stable, so equal z keeps compile order); a layer skips when hidden or
 * outside its timing window, and its entry/exit envelope is applied around
 * its painter.
 */
export function paintFrame(ctx, plan, t) {
    const time = Math.max(0, Math.min(plan.duration, t));

    ctx.save();
    // An image editor's canvas can be clear (`background: 'transparent'`),
    // so a trim finds its edges and a PNG keeps them; or one colour. Absent,
    // the theme's ground as it always was.
    const ground = plan.opts?.background;
    if (ground === 'transparent') {
        ctx.clearRect(0, 0, plan.W, plan.H);
    } else {
        ctx.fillStyle = ground || plan.theme.bg;
        ctx.fillRect(0, 0, plan.W, plan.H);
    }

    const ordered = [...plan.layers].sort((a, b) => (a.z || 0) - (b.z || 0));
    // The looks put on one clip at this instant, by the clip's id, in their order (S14).
    const looksOn = new Map();
    for (const layer of ordered) {
        if (!isLookOn(layer) || layer.visible === false) continue;
        if (layer.timing && (time < layer.timing.start || time > layer.timing.end)) continue;
        if (!looksOn.has(layer.on)) looksOn.set(layer.on, []);
        looksOn.get(layer.on).push(layer);
    }

    for (const layer of ordered) {
        if (layer.visible === false) continue;
        if (isLookOn(layer)) continue;
        // Inclusive at the end: the old slideshow held an image through
        // `time <= slot.end`, and the very last frame paints at exactly
        // t === duration — it must still show the last photo.
        if (layer.timing && (time < layer.timing.start || time > layer.timing.end)) continue;
        const painter = PAINTERS[layer.type] || LAYER_TYPES.get(layer.type)?.paint;
        if (!painter) continue;
        ctx.save();
        // A layer with a painted mask is painted on a surface of its own,
        // multiplied there by its mask, and laid on the frame with its
        // opacity and blend; everything else paints straight onto the frame.
        // `g` is where the layer is drawn, `ctx` where its alpha and blend are.
        const pm = layer.paintMask && !layer.paintMask.off ? layer.paintMask : null;
        // A clip with a look on it is painted on a surface of its own too, so the look changes its pixels alone.
        const looks = layer.id != null ? looksOn.get(layer.id) || null : null;
        const masked = pm || looks ? beginMasked(ctx, plan, layer) : null;
        const g = masked ? masked.g : ctx;
        // Keyed geometry resolves FIRST, so the envelope, the rotation and
        // the painter all see this frame's values. Purity holds: same t,
        // same keys, same pixels.
        const localT = layer.timing ? time - layer.timing.start : time;
        const undoKeys = layer.keys ? applyKeyedGeometry(plan, layer, localT) : null;
        const env = envelopeAt(plan, layer, time);
        if (env) {
            if (env.tx || env.ty) g.translate(env.tx, env.ty);
            if (env.scale !== 1) {
                g.translate(plan.W / 2, plan.H / 2);
                g.scale(env.scale, env.scale);
                g.translate(-plan.W / 2, -plan.H / 2);
            }
            if (env.alpha < 1) ctx.globalAlpha = env.alpha;
            // A wipe clips the layer's OWN box, so it uncovers a sticker
            // across the sticker and a photo across the frame. A layer with no
            // bounds (a caption, the chrome) wipes across the frame.
            if (env.wipe !== null && env.wipe !== undefined) {
                const wb = layerBounds(g, plan, layer) || { x: 0, y: 0, w: plan.W, h: plan.H };
                const ww = Math.max(0, wb.w * env.wipe);
                const wh = Math.max(0, wb.h * env.wipe);
                g.beginPath();
                if (env.wipeFrom === 'right') g.rect(wb.x + wb.w - ww, wb.y, ww, wb.h);
                else if (env.wipeFrom === 'top') g.rect(wb.x, wb.y, wb.w, wh);
                else if (env.wipeFrom === 'bottom') g.rect(wb.x, wb.y + wb.h - wh, wb.w, wh);
                else g.rect(wb.x, wb.y, ww, wb.h);
                g.clip();
            }
            // An iris clips the same box to a circle that reaches its corners when whole.
            if (env.iris !== null && env.iris !== undefined) {
                const ib = layerBounds(g, plan, layer) || { x: 0, y: 0, w: plan.W, h: plan.H };
                g.beginPath();
                g.arc(ib.x + ib.w / 2, ib.y + ib.h / 2, Math.max(0, (Math.hypot(ib.w, ib.h) / 2) * env.iris), 0, Math.PI * 2);
                g.clip();
            }
            // Growing and spinning are about the layer's own middle (the frame's, for a layer with no box).
            if ((env.own !== undefined && env.own !== 1) || env.turn) {
                const ob = layerBounds(g, plan, layer) || { x: 0, y: 0, w: plan.W, h: plan.H };
                const ox = ob.x + ob.w / 2;
                const oy = ob.y + ob.h / 2;
                g.translate(ox, oy);
                if (env.turn) g.rotate((env.turn * Math.PI) / 180);
                if (env.own !== 1) g.scale(env.own, env.own);
                g.translate(-ox, -oy);
            }
        }
        // The envelope owns the window's edges; keyed opacity owns the
        // interior. They multiply — one mechanism per job, never fighting.
        const kOpacity = layer.keys ? keyValueAt(layer.keys.opacity, localT) : null;
        if (kOpacity !== null) ctx.globalAlpha *= Math.max(0, Math.min(1, kOpacity));
        // A layer's own still opacity (the inspector slider) multiplies in
        // here for EVERY type — the same one mechanism, painters never touch
        // globalAlpha for it.
        if (layer.opacity != null && layer.opacity !== 1) {
            ctx.globalAlpha *= Math.max(0, Math.min(1, Number(layer.opacity) || 0));
        }
        // Rotation lives here, not in the painters — the same trick as the
        // envelope: rotate about the layer's own centre and every layer type
        // gets it without its painter knowing.
        const kRot = layer.keys ? keyValueAt(layer.keys.rot, localT) : null;
        const rot = kRot !== null ? kRot : layer.rot;
        // A lean (skewX, skewY) is about the same middle, leaned first and then turned.
        const lean = layer.skewX || layer.skewY ? skewTans(layer) : null;
        if (rot || lean) {
            const b = layerBounds(g, plan, layer);
            if (b) {
                const cx = b.x + b.w / 2;
                const cy = b.y + b.h / 2;
                g.translate(cx, cy);
                if (rot) g.rotate((rot * Math.PI) / 180);
                if (lean) g.transform(1, lean.ty, -lean.tx, 1, 0, 0);
                g.translate(-cx, -cy);
            }
        }
        // Picture filters (brightness/contrast/…) wrap the painter the same
        // way — canvas filter state is scoped by the save/restore around it.
        // The layer's own filters and the envelope's blur-through are the same
        // canvas state, so they concatenate rather than overwrite — a tinted
        // photo that blurs in stays tinted while it resolves.
        const flt = filterCss(layer.filter);
        const envBlur = env && env.blur > 0 ? `blur(${env.blur.toFixed(1)}px)` : '';
        const combined = flt && envBlur ? `${flt} ${envBlur}` : (flt || envBlur);
        if (combined) g.filter = combined;
        // Blend mode and mask join filters and rotation as things the WRAPPER
        // owns rather than the painters — so they work identically for a photo,
        // a word-art headline and a shape, and no painter has to know they
        // exist. Both are strictly opt-in: absent means the canvas state is
        // never touched, which is what keeps every existing plan painting the
        // same pixels it painted before they were added.
        if (layer.blend) ctx.globalCompositeOperation = layer.blend;
        if (layer.mask) clipToMask(g, plan, layer);
        painter(g, plan, layer, time);
        if (looks) paintLooks(g, plan, layer, looks, time);
        if (undoKeys) undoKeys();
        if (masked) endMasked(ctx, plan, masked, pm);
        ctx.restore();
    }

    ctx.restore();
}

// ── recording ────────────────────────────────────────────────────────────────

/**
 * Run a throwaway recording before the real one, and throw the result away.
 *
 * The FIRST MediaRecorder in a process pays for bringing the whole pipeline up —
 * the capture track, the GPU path, the H.264 encoder. Frames pushed during that
 * window are dropped on the floor, and the recorder timestamps against the wall
 * clock regardless, so the first video of a session came out visibly thinner
 * than the rest (a third of the bytes) and sometimes completely empty. Warming
 * the CANVAS alone does not fix it; the encoder is what is slow to arrive.
 *
 * Paying that cost against a recorder whose output is discarded means the real
 * take starts against a pipeline that is already running. Best-effort: if any
 * of it throws, the real recording still goes ahead.
 */
async function primeEncoder(plan, mimeType) {
    try {
        // The primer records ITS OWN small canvas, never the real stream. An
        // earlier version primed on the same stream the real recorder then
        // started on — and a track handed from a just-stopped recorder to a new
        // one is itself a race, which occasionally reproduced the exact empty
        // file the primer exists to prevent.
        const c = document.createElement('canvas');
        c.width = 480;
        c.height = 270;
        const cctx = c.getContext('2d');
        const s = c.captureStream(0);
        const track = s.getVideoTracks()[0];
        const push = track && typeof track.requestFrame === 'function' ? () => track.requestFrame() : () => {};

        const primer = new MediaRecorder(s, { mimeType, videoBitsPerSecond: 500000 });
        const done = new Promise((resolve) => { primer.onstop = resolve; primer.onerror = resolve; });
        primer.ondataavailable = () => { /* deliberately discarded */ };
        primer.start(PRIME_SLICE_MS);
        for (let i = 0; i < PRIME_FRAMES; i++) {
            cctx.fillStyle = i % 2 ? '#222' : '#444';
            cctx.fillRect(0, 0, c.width, c.height);
            push();
            await new Promise((r) => setTimeout(r, Math.max(16, 1000 / plan.fps)));
        }
        primer.stop();
        await Promise.race([done, new Promise((r) => setTimeout(r, 1500))]);
        s.getTracks().forEach((t) => t.stop());
    } catch { /* the real recording is what matters */ }
}

/** The sound layers a host must resolve into clips before calling renderVideo. */
export function soundLayers(plan) {
    return plan.layers.filter((l) => l.type === 'sound' && l.visible !== false);
}

/**
 * A renderVideo clip from a sound layer plus the buffer the host decoded for
 * it. `defaults` supplies the studio-level volume/fades that apply when the
 * layer doesn't carry its own.
 */
export function clipFromSoundLayer(layer, buffer, plan, defaults = {}) {
    return {
        buffer,
        start: layer.timing ? layer.timing.start : 0,
        end: layer.timing ? layer.timing.end : plan.duration,
        offset: layer.offset || 0,
        volume: layer.volume ?? defaults.volume,
        fadeIn: layer.enter?.seconds ?? defaults.fadeIn ?? 0,
        fadeOut: layer.exit?.seconds ?? defaults.fadeOut ?? 0,
        mix: layer.mix || 'mix',
        loop: !!layer.loop,
        speed: layer.speed || 1,
        pitch: layer.pitch || 0,
        keepPitch: layer.keepPitch !== false,
    };
}

/**
 * A clip's volume goes to +12 dB, four times as loud, for a quiet recording;
 * above 0 dB the mix is held under full scale by a limiter (mixAudio).
 */
export const MAX_GAIN = 3.981;
/** Gain as decibels, and back: 1 is 0 dB, 0 is silence (-Infinity). */
export const gainToDb = (g) => (g > 0 ? 20 * Math.log10(g) : -Infinity);
export const dbToGain = (db) => (Number.isFinite(db) ? Math.pow(10, db / 20) : 0);

/**
 * A clip's fades as long as they were asked to be (2026-10-16 survey: the
 * mixer used to cap each at a third of the clip without saying so). Only
 * when the two together would be longer than the clip are both shortened,
 * alike, so they meet in the middle; `shortened` says so, for the window.
 */
export function soundFades(fadeIn, fadeOut, dur) {
    let a = Math.max(0, Number(fadeIn) || 0);
    let b = Math.max(0, Number(fadeOut) || 0);
    const d = Math.max(0, Number(dur) || 0);
    const shortened = a + b > d && a + b > 0;
    if (shortened) {
        const k = d / (a + b);
        a *= k;
        b *= k;
    }
    return { fadeIn: a, fadeOut: b, shortened };
}

/**
 * Every accepted `audio` shape, reduced to one list of scheduled clips.
 * The single-bed form ({ buffer, offset, volume, fadeIn, fadeOut }) is the one
 * every stored recipe already uses: it becomes a one-clip array that loops
 * across the whole video — nothing about its output changes.
 */
function normalizeAudioClips(audio, plan) {
    if (!audio) return [];
    const raw = Array.isArray(audio) ? audio
        : Array.isArray(audio.clips) ? audio.clips
            : audio.buffer ? [{ ...audio, loop: audio.loop !== false }] : [];
    const clips = [];
    for (const c of raw) {
        if (!c?.buffer) continue;
        const start = Math.max(0, Math.min(plan.duration, Number(c.start) || 0));
        const end = Math.max(start, Math.min(plan.duration, Number(c.end) || plan.duration));
        const dur = end - start;
        if (dur <= 0.05) continue;
        const speed = Math.max(0.25, Math.min(4, Number(c.speed) || 1));
        const offset = c.buffer.duration > 0 ? (Number(c.offset) || 0) % c.buffer.duration : 0;
        // Faster or slower with the pitch kept, or the pitch moved: the stretch
        // is made first (a loop keeps the plain speed, its pitch going with it).
        const { rate, ratio } = soundRate({ speed, semitones: c.pitch, keepPitch: c.keepPitch !== false });
        const stretch = !c.loop && Math.abs(ratio - 1) > 1e-4;
        clips.push({
            buffer: stretch ? stretchedBuffer(c.buffer, offset, dur * speed, ratio) : c.buffer,
            start,
            dur,
            offset: stretch ? 0 : offset,
            vol: Math.max(0, Math.min(MAX_GAIN, c.volume ?? 0.7)),
            ...(({ fadeIn, fadeOut }) => ({ fadeIn, fadeOut }))(soundFades(c.fadeIn ?? 1.2, c.fadeOut ?? 1.6, dur)),
            mix: c.mix === 'duck' || c.mix === 'solo' ? c.mix : 'mix',
            loop: !!c.loop,
            // The rate the buffer is played at: the speed, or once stretched, the pitch alone.
            speed: c.loop ? speed : rate,
        });
    }
    return clips;
}

/**
 * How overlapping clips meet: a clip whose mix is 'duck' pulls every OTHER
 * clip down to a fifth while it plays (the classic voice-over dip); 'solo'
 * pulls them to silence. Returns one vertex list [{t, v}, …] per clip — the
 * envelope for an EXTRA gain stage — or null where nothing ducks that clip,
 * which is every clip in a plan with no duck/solo anywhere (the gate that
 * keeps legacy audio graphs untouched). Ramps run 0.35s OUTSIDE the ducking
 * window, so the dip is settled by the time the clip speaks.
 */
function duckEnvelopes(clips) {
    const RAMP = 0.35;
    return clips.map((clip, i) => {
        const windows = [];
        for (let j = 0; j < clips.length; j++) {
            if (i === j) continue;
            const d = clips[j];
            if (d.mix !== 'duck' && d.mix !== 'solo') continue;
            windows.push({ s: d.start, e: d.start + d.dur, v: d.mix === 'solo' ? 0 : 0.2 });
        }
        if (!windows.length) return null;
        windows.sort((a, b) => a.s - b.s);
        const merged = [];
        for (const w of windows) {
            const last = merged[merged.length - 1];
            if (last && w.s <= last.e + RAMP * 2) {
                last.e = Math.max(last.e, w.e);
                last.v = Math.min(last.v, w.v);
            } else merged.push({ ...w });
        }
        const pts = [];
        for (const w of merged) {
            pts.push({ t: Math.max(0, w.s - RAMP), v: 1 });
            pts.push({ t: w.s, v: w.v });
            pts.push({ t: w.e, v: w.v });
            pts.push({ t: w.e + RAMP, v: 1 });
        }
        return pts;
    });
}

/** Piecewise-linear value of a duck vertex list at time t (hold outside). */
function envValueAt(pts, t) {
    if (t <= pts[0].t) return pts[0].v;
    for (let i = 1; i < pts.length; i++) {
        if (t <= pts[i].t) {
            const a = pts[i - 1];
            const b = pts[i];
            return a.v + (b.v - a.v) * ((t - a.t) / Math.max(1e-6, b.t - a.t));
        }
    }
    return pts[pts.length - 1].v;
}

/**
 * Where the mix goes: straight to `target`, or, when a clip is turned up
 * above 0 dB, through a limiter first, so the loud clip is loud and the
 * mix still never clips. A mix with every clip at or under 0 dB keeps the
 * exact graph it always had.
 */
function mixOutput(ac, target, clips) {
    if (!clips.some((c) => c.vol > 1) || typeof ac.createDynamicsCompressor !== 'function') return target;
    const limit = ac.createDynamicsCompressor();
    limit.threshold.value = -1;
    limit.knee.value = 0;
    limit.ratio.value = 20;
    limit.attack.value = 0.003;
    limit.release.value = 0.1;
    limit.connect(target);
    return limit;
}

/**
 * Play a plan's audio OUT LOUD, aligned to a preview clock that enters the
 * timeline at `from` seconds. Same clip semantics as renderVideo: the same
 * normalization, one source + gain per clip, the same fade envelope, but
 * into the speakers instead of a recorded stream, and able to join
 * mid-timeline: a clip already underway starts at the right point inside its
 * buffer, at the gain its envelope would have reached by then.
 *
 * `audio` takes every shape renderVideo takes. Returns { stop, level }: stop is idempotent,
 * call it when the preview pauses, scrubs or ends; level is the mix's peak for a meter. Or null when there is
 * nothing to play (no clips, or no AudioContext in this environment).
 */
export function startAudioPreview(audio, plan, from = 0) {
    const clips = normalizeAudioClips(audio, plan);
    if (!clips.length) return null;
    const ac = audioContext();
    if (!ac) return null;
    if (ac.state === 'suspended') { try { ac.resume(); } catch { /* stays silent */ } }

    const master = ac.createGain();
    // The level the window's meter reads, between the mix and its output.
    const analyser = ac.createAnalyser();
    analyser.fftSize = 1024;
    master.connect(analyser);
    analyser.connect(mixOutput(ac, ac.destination, clips));
    const samples = new Float32Array(analyser.fftSize);
    const sources = [];
    // A breath after "now", so ramps written below are never in the past.
    const t0 = ac.currentTime + 0.03;
    const at = (videoT) => t0 + (videoT - from);
    const ducks = duckEnvelopes(clips);

    for (let i = 0; i < clips.length; i++) {
        const clip = clips[i];
        const end = clip.start + clip.dur;
        if (end - from <= 0.05) continue; // already over at this playhead
        const source = ac.createBufferSource();
        source.buffer = clip.buffer;
        source.loop = clip.loop;
        const gain = ac.createGain();
        source.connect(gain);
        if (ducks[i]) {
            // The dip other clips demand of this one — same envelope the
            // render writes, picked up mid-line when joining mid-timeline.
            const duck = ac.createGain();
            gain.connect(duck);
            duck.connect(master);
            duck.gain.setValueAtTime(envValueAt(ducks[i], Math.max(0, from)), t0);
            for (const p of ducks[i]) if (p.t > from) duck.gain.linearRampToValueAtTime(p.v, at(p.t));
        } else {
            gain.connect(master);
        }

        // normalizeAudioClips caps both fades at dur/3, so the breakpoints
        // are always ordered: start ≤ start+fadeIn ≤ holdT ≤ end.
        const holdT = clip.start + Math.max(clip.fadeIn, clip.dur - clip.fadeOut);

        if (from <= clip.start) {
            // Not started yet — schedule exactly what renderVideo schedules.
            gain.gain.setValueAtTime(0, at(clip.start));
            gain.gain.linearRampToValueAtTime(clip.vol, at(clip.start + clip.fadeIn));
            gain.gain.setValueAtTime(clip.vol, at(holdT));
            gain.gain.linearRampToValueAtTime(0, at(end));
            source.playbackRate.value = clip.speed;
            if (clip.loop) source.start(at(clip.start), clip.offset);
            else source.start(at(clip.start), clip.offset, clip.dur * clip.speed);
        } else {
            // Mid-clip: pick up the envelope where it would be.
            const elapsed = from - clip.start;
            const v = elapsed < clip.fadeIn
                ? clip.vol * (elapsed / Math.max(1e-6, clip.fadeIn))
                : elapsed > clip.dur - clip.fadeOut
                    ? clip.vol * ((clip.dur - elapsed) / Math.max(1e-6, clip.fadeOut))
                    : clip.vol;
            gain.gain.setValueAtTime(Math.max(0, Math.min(clip.vol, v)), t0);
            if (elapsed < clip.fadeIn) gain.gain.linearRampToValueAtTime(clip.vol, at(clip.start + clip.fadeIn));
            if (holdT > from) gain.gain.setValueAtTime(clip.vol, at(holdT));
            gain.gain.linearRampToValueAtTime(0, at(end));
            source.playbackRate.value = clip.speed;
            if (clip.loop) {
                source.start(t0, clip.buffer.duration > 0 ? (clip.offset + elapsed * clip.speed) % clip.buffer.duration : 0);
            } else {
                const off = clip.offset + elapsed * clip.speed;
                if (off >= clip.buffer.duration) { try { gain.disconnect(); } catch { /* nothing to hear */ } continue; }
                source.start(t0, off, (clip.dur - elapsed) * clip.speed);
            }
        }
        sources.push(source);
    }
    if (!sources.length) { try { master.disconnect(); } catch { /* nothing scheduled */ } return null; }

    let stopped = false;
    return {
        stop() {
            if (stopped) return;
            stopped = true;
            for (const s of sources) { try { s.stop(); } catch { /* not started or already done */ } }
            try { master.disconnect(); } catch { /* context died */ }
        },
        /** The mix's peak just now, in dBFS (-Infinity for silence), for a meter. */
        level() {
            if (stopped) return -Infinity;
            analyser.getFloatTimeDomainData(samples);
            let peak = 0;
            for (let i = 0; i < samples.length; i++) { const v = Math.abs(samples[i]); if (v > peak) peak = v; }
            return peak > 0 ? 20 * Math.log10(peak) : -Infinity;
        },
    };
}

/**
 * Play a plan's clips in real time at clock `t`: the element under each
 * clip whose window holds `t` plays from the right place in its source, and
 * every other element is paused. Called on every frame of an export and of
 * an editor's live preview.
 *
 * Two clips can share one element (the two halves of a split clip draw from
 * one source), so the element is decided once, by the clip that holds it at
 * `t` (the later-starting one where two overlap) rather than clip by clip,
 * where the half that has ended paused the element the other had just
 * started, on every frame.
 */
export function driveVideoElements(plan, t, { tolerance = 0.3 } = {}) {
    const owner = new Map();
    for (const l of plan.layers) {
        if (l.type !== 'video' || l.visible === false) continue;
        const entry = videoEntry(plan, l);
        if (!entry?.el) continue;
        const w = l.timing || { start: 0, end: plan.duration };
        const held = owner.get(entry.el);
        if (t >= w.start && t <= w.end) {
            if (!held || !held.layer || (held.layer.timing?.start ?? 0) <= w.start) owner.set(entry.el, { layer: l, w });
        } else if (!held) {
            owner.set(entry.el, { layer: null });
        }
    }
    for (const [el, { layer, w }] of owner) {
        if (!layer) {
            if (!el.paused) el.pause();
            continue;
        }
        const target = (layer.offset || 0) + (t - w.start) * (layer.speed || 1);
        if (el.playbackRate !== (layer.speed || 1)) { try { el.playbackRate = layer.speed || 1; } catch { /* not this rate */ } }
        if (el.paused) {
            try { el.currentTime = target; } catch { /* not seekable */ }
            el.play().catch(() => { /* a clip that cannot play just holds its frame */ });
        } else if (Math.abs(el.currentTime - target) > tolerance) {
            try { el.currentTime = target; } catch { /* mid-seek */ }
        }
    }
}

/**
 * Which instant of each decoder's source shows at clock `t`: a Map from a
 * key of `plan.videos` to seconds into its source, for the keys a clip
 * holds at `t` (the later-starting clip where two overlap, as
 * driveVideoElements decides). What an export painted frame by frame asks
 * its decoders for.
 */
export function videoTimesAt(plan, t) {
    const owner = new Map();
    for (const l of plan.layers) {
        if (l.type !== 'video' || l.visible === false) continue;
        const key = l.videoKey || l.url;
        if (!plan.videos[key]) continue;
        const w = l.timing || { start: 0, end: plan.duration };
        if (t < w.start || t > w.end) continue;
        const held = owner.get(key);
        if (!held || (held.timing?.start ?? 0) <= w.start) owner.set(key, l);
    }
    const out = new Map();
    for (const [key, l] of owner) out.set(key, Math.max(0, (l.offset || 0) + (t - (l.timing?.start ?? 0)) * (l.speed || 1)));
    return out;
}

/**
 * The plan's sound mixed as the export hears it, faster than real time: the
 * same clips, fades and ducking renderVideo plays into its recorder, rendered
 * in an OfflineAudioContext. Answers an AudioBuffer as long as the plan, or
 * null when there is nothing to hear (or no Web Audio here).
 */
export async function mixAudioOffline(audio, plan, { sampleRate = 48000, channels = 2 } = {}) {
    const clips = normalizeAudioClips(audio, plan);
    if (!clips.length) return null;
    const Ctor = typeof OfflineAudioContext !== 'undefined' ? OfflineAudioContext : (typeof webkitOfflineAudioContext !== 'undefined' ? webkitOfflineAudioContext : null);
    if (!Ctor) return null;
    const ac = new Ctor(channels, Math.max(1, Math.ceil(plan.duration * sampleRate)), sampleRate);
    const out = mixOutput(ac, ac.destination, clips);
    const ducks = duckEnvelopes(clips);
    clips.forEach((clip, i) => {
        const source = ac.createBufferSource();
        source.buffer = clip.buffer;
        source.loop = clip.loop;
        const gain = ac.createGain();
        source.connect(gain);
        if (ducks[i]) {
            const duck = ac.createGain();
            gain.connect(duck);
            duck.connect(out);
            duck.gain.setValueAtTime(envValueAt(ducks[i], 0), 0);
            for (const p of ducks[i]) if (p.t > 0) duck.gain.linearRampToValueAtTime(p.v, p.t);
        } else {
            gain.connect(out);
        }
        // The same envelope renderVideo writes, from the clip's start.
        const at = clip.start;
        gain.gain.setValueAtTime(0, at);
        gain.gain.linearRampToValueAtTime(clip.vol, at + clip.fadeIn);
        gain.gain.setValueAtTime(clip.vol, at + Math.max(clip.fadeIn, clip.dur - clip.fadeOut));
        gain.gain.linearRampToValueAtTime(0, at + clip.dur);
        source.playbackRate.value = clip.speed;
        if (clip.loop) {
            source.start(at, clip.offset);
            source.stop(at + clip.dur);
        } else {
            source.start(at, clip.offset, clip.dur * clip.speed);
        }
    });
    return ac.startRendering();
}

/** Pause every element a plan's clips draw from: the preview stopped. */
export function pauseVideoElements(plan) {
    for (const v of Object.values(plan?.videos || {})) {
        try { if (v?.el && !v.el.paused) v.el.pause(); } catch { /* gone */ }
    }
}

/**
 * Record `plan` off `canvas` in real time. Resolves to the encoded blob.
 * onProgress gets 0..1; `signal` cancels.
 *
 * `audio` is either the legacy single bed ({ buffer, offset, volume, fadeIn,
 * fadeOut }) or { clips: [...] } — each clip a bed-shaped record plus `start`
 * and `end` on the video's clock. Clips may overlap; each gets its own source
 * and gain envelope into the one recorded stream.
 */
export async function renderVideo({ canvas, plan, audio, onProgress, signal }) {
    const clips = normalizeAudioClips(audio, plan);
    const withAudio = clips.length > 0;
    const mimeType = pickMimeType(withAudio);
    if (!mimeType) throw new Error(unsupportedReason() || 'This browser cannot record video.');

    const ctx = canvas.getContext('2d');

    // ── music ──
    // The track is played into a MediaStreamDestination and its output track
    // joins the canvas track in one stream, so the recorder muxes both into a
    // single file. Looped to cover the video and faded at both ends — a hard cut
    // into and out of music is the tell of an auto-generated clip.
    //
    // resume() FIRST, before anything else exists. It can take over a second on
    // a cold context, and the recorder timestamps the audio track from when it
    // went live: set the graph up early and that whole delay is prepended to the
    // file as silence, which is how a 4.8s plan lands as a 6.2s video.
    let audioNodes = null;
    if (withAudio) {
        const ac = audioContext();
        if (ac.state === 'suspended') { try { await ac.resume(); } catch { /* falls through to the check below */ } }
        audioNodes = { ac };
    }

    // captureStream(0) means "capture only when I say so", and every painted
    // frame is then pushed explicitly with requestFrame().
    //
    // The rate-based form, captureStream(fps), samples the canvas off the
    // compositor — and a hidden or unfocused window barely composites, so it
    // silently drops most of what was painted. That was found the hard way: an
    // offscreen render came out a fraction of the size of the same render in a
    // visible tab. Pushing frames removes the compositor from the path
    // entirely; timestamps still come from the wall clock, which is what the
    // loop below is paced against, so the duration is unaffected.
    //
    // This is the single reason a headless render worker is viable at all, and
    // it is why the render worker (workers/studio-render) must never "simplify" back to captureStream(fps):
    // a worker is by definition a window nobody is looking at, so it would hit
    // this failure on its very first render and the symptom — a short, thin
    // file — looks like an encoder problem rather than a compositor one.
    let canvasStream = canvas.captureStream(0);
    let videoTrack = canvasStream.getVideoTracks()[0];
    const manualFrames = !!videoTrack && typeof videoTrack.requestFrame === 'function';
    if (!manualFrames) {
        // Older engines: fall back to rate-based capture.
        canvasStream.getTracks().forEach((t) => t.stop());
        canvasStream = canvas.captureStream(plan.fps);
        videoTrack = canvasStream.getVideoTracks()[0];
    }
    let framesPushed = 0;
    const pushFrame = manualFrames
        ? () => { framesPushed++; try { videoTrack.requestFrame(); } catch { /* track ended */ } }
        : () => { framesPushed++; };

    const tracks = [...canvasStream.getVideoTracks()];

    if (audioNodes) {
        // One destination, one source + gain per clip — overlapping clips mix
        // by simple summation into the single recorded audio track.
        const { ac } = audioNodes;
        const dest = ac.createMediaStreamDestination();
        const out = mixOutput(ac, dest, clips);
        const ducks = duckEnvelopes(clips);
        const sources = clips.map((clip, i) => {
            const source = ac.createBufferSource();
            source.buffer = clip.buffer;
            source.loop = clip.loop;
            const gain = ac.createGain();
            source.connect(gain);
            // A clip something ducks gets an extra gain stage for the dip —
            // inserted ONLY then, so a plan with no duck/solo anywhere keeps
            // the exact legacy graph.
            let duck = null;
            if (ducks[i]) {
                duck = ac.createGain();
                gain.connect(duck);
                duck.connect(out);
            } else {
                gain.connect(out);
            }
            return { source, gain, duck, pts: ducks[i], clip };
        });
        tracks.push(...dest.stream.getAudioTracks());
        Object.assign(audioNodes, { dest, sources });
    }

    const stream = new MediaStream(tracks);
    const rec = new MediaRecorder(stream, {
        mimeType,
        videoBitsPerSecond: plan.bitrate,
        // Five seconds of frames between whole pictures, never fewer than a recorder's own 100: a smaller file, the same picture (S93).
        videoKeyFrameIntervalCount: Math.max(100, Math.round(plan.fps * 5)),
        ...(withAudio ? { audioBitsPerSecond: Number(plan.opts?.audioBitrate) > 0 ? Math.round(Number(plan.opts.audioBitrate)) : 128000 } : {}),
    });
    const chunks = [];
    rec.ondataavailable = (e) => { if (e.data && e.data.size) chunks.push(e.data); };

    const stopped = new Promise((resolve, reject) => {
        rec.onstop = resolve;
        rec.onerror = (e) => reject(e?.error || new Error('The recorder failed mid-render.'));
    });

    await primeEncoder(plan, mimeType);
    paintFrame(ctx, plan, 0);
    pushFrame();
    rec.start(1000);

    // Music starts in the same tick the recorder does, and every clip is
    // scheduled from that instant — any earlier and the fades drift out of
    // step with the picture by however long the setup above took.
    if (audioNodes) {
        const { ac, sources } = audioNodes;
        const t0a = ac.currentTime;
        for (const { source, gain, duck, pts, clip } of sources) {
            const at = t0a + clip.start;
            gain.gain.setValueAtTime(0, at);
            gain.gain.linearRampToValueAtTime(clip.vol, at + clip.fadeIn);
            gain.gain.setValueAtTime(clip.vol, at + Math.max(clip.fadeIn, clip.dur - clip.fadeOut));
            gain.gain.linearRampToValueAtTime(0, at + clip.dur);
            // The dip other clips demand of this one rides its own stage.
            if (duck && pts) {
                duck.gain.setValueAtTime(envValueAt(pts, 0), t0a);
                for (const p of pts) if (p.t > 0) duck.gain.linearRampToValueAtTime(p.v, t0a + p.t);
            }
            // A looped clip runs until the explicit stop below; a one-shot is
            // bounded here so it can never spill past its window.
            source.playbackRate.value = clip.speed;
            if (clip.loop) source.start(at, clip.offset);
            else source.start(at, clip.offset, clip.dur * clip.speed);
        }
    }

    // Paced by setTimeout, NOT requestAnimationFrame. rAF only fires while the
    // page is actually being composited — in an offscreen or non-rendering
    // context it never ticks at all, and an rAF-driven loop then hangs forever
    // instead of merely stuttering. A timer always fires (throttled to ~1Hz in a
    // backgrounded tab, which freezes the picture but still ends on schedule,
    // because the clock below is wall time and not a frame count).
    // Video layers play in REAL TIME alongside the paint loop: an element
    // starts when the clock enters its window (seeked to its offset), pauses
    // when it leaves, and is nudged back if it drifts — a decoder hiccup then
    // costs one visible jump instead of growing desync.
    const driveVideos = (t) => driveVideoElements(plan, t);

    const frameMs = 1000 / plan.fps;
    const t0 = performance.now();
    let timer = 0;
    let cancelled = false;
    await new Promise((resolve) => {
        const step = () => {
            if (signal?.aborted) { cancelled = true; resolve(); return; }
            const t = (performance.now() - t0) / 1000;
            if (t >= plan.duration) { driveVideos(plan.duration + 1); paintFrame(ctx, plan, plan.duration); pushFrame(); resolve(); return; }
            driveVideos(t);
            paintFrame(ctx, plan, t);
            pushFrame();
            onProgress?.(t / plan.duration);
            // Aim at the next frame boundary rather than "now + frameMs", so a
            // slow frame doesn't push every later one further behind.
            const drift = (performance.now() - t0) - Math.floor((performance.now() - t0) / frameMs) * frameMs;
            timer = setTimeout(step, Math.max(0, frameMs - drift));
        };
        timer = setTimeout(step, 0);
    });
    clearTimeout(timer);

    // End the music the instant the picture does. A canvas track simply stops
    // producing frames when painting stops, but an audio track goes on emitting
    // real-time samples until it is ended — including through the tail wait and
    // the recorder's own finalize — and every one of those samples extends the
    // file. Left running it tacks a second or more of silence onto a video whose
    // content ended on schedule.
    if (audioNodes) {
        for (const s of audioNodes.sources) {
            try { s.source.stop(); } catch { /* already ended */ }
        }
        audioNodes.dest.stream.getAudioTracks().forEach((tr) => tr.stop());
    }

    // The last painted frame needs to reach the encoder before the tap closes.
    await new Promise((r) => setTimeout(r, 260));
    try { rec.stop(); } catch { /* already stopping */ }
    await stopped;
    stream.getTracks().forEach((tr) => tr.stop());
    canvasStream.getTracks().forEach((tr) => tr.stop());
    if (audioNodes) {
        // Disconnect but do NOT close the shared context — it still owns the
        // decoded buffers of every other track in the library.
        for (const s of audioNodes.sources) {
            try { s.source.disconnect(); s.gain.disconnect(); } catch { /* already torn down */ }
        }
    }

    if (cancelled) throw new DOMException('Render cancelled', 'AbortError');

    const blob = new Blob(chunks, { type: mimeType });
    if (!blob.size) throw new Error('The recorder produced an empty file. Keep this tab in the foreground while it renders.');
    onProgress?.(1);
    return {
        blob, mimeType, extension: extensionFor(mimeType), duration: plan.duration,
        hasAudio: withAudio,
        // Frames actually delivered vs asked for. A big shortfall means the host
        // throttled the render loop (a hidden or backgrounded window does this),
        // which shows up as a juddery video rather than an error — so it is
        // reported rather than left for someone to notice in the output.
        frames: framesPushed,
        expectedFrames: Math.round(plan.fps * plan.duration),
    };
}

/** Slug-safe file name for the generated video. */
export function videoFileName(post, extension) {
    const base = String(post?.title || 'social-post')
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '-')
        .replace(/^-+|-+$/g, '')
        .slice(0, 60) || 'social-post';
    return `${base}-video.${extension}`;
}
