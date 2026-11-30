/**
 * A project laid out again for a frame of another shape (S5): the tall 9:16
 * version of a wide film, from the same project, re-laid rather than
 * letterboxed.
 *
 * Every layer is in fractions of the frame, so a project already draws in
 * any shape; what goes wrong is what fractions mean there. A title sized
 * for a frame 1920 wide is small in one 1080 wide, a caption of fifteen
 * words runs off both sides, a box beside the right edge is pushed half out
 * of view, and a screen recording letterboxed in a tall frame is a strip in
 * the middle. So, going from one shape to another:
 *
 *  - a picture that fills the frame is cropped to fill it (cover), cropped
 *    round its focus point (`focusX`, `focusY`: fractions of the part shown,
 *    the middle when unset), so the part that matters stays in view. A clip
 *    with no focus of its own takes one from its recording's clicks, then
 *    the one given for the whole film;
 *  - a box (an inset clip, a picture, a shape, a chart, an icon, a QR code)
 *    keeps its own shape, grows to about the size it had in pixels (no more
 *    than nine tenths of the frame), and keeps its place: as near the same
 *    edge as it was, or in the middle if it was in the middle;
 *  - a title is made larger in the same way, its words wrapped into lines
 *    that fit the frame and shrunk to fit if a word is still too long;
 *  - a caption takes the new shape's place and size, its words wrapped into
 *    short lines of about seven words, and a long one becomes several in a
 *    row, each on screen for its share of the time.
 *
 * Layers over the whole picture (a gradient, the progress bar, the edges,
 * the outro card, an adjustment without a box) and sound are left as they
 * are. Pure: documents in, documents out.
 */

import { clipsOf } from './project.js';
import { captionLook, isCaption } from './captions.js';
import { nextId } from './doc.js';

const SHAPES = { landscape: { w: 16, h: 9 }, square: { w: 1, h: 1 }, vertical: { w: 9, h: 16 } };

/** A frame of `aspect` with its shorter side as 1. */
function unitOf(aspect) {
    const s = SHAPES[aspect] || SHAPES.landscape;
    const m = Math.min(s.w, s.h);
    return { w: s.w / m, h: s.h / m };
}

const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const round4 = (n) => Math.round(n * 10000) / 10000;
const round3 = (n) => Math.round(n * 1000) / 1000;
const num = (v, fallback) => (v === null || v === undefined || v === '' || !Number.isFinite(Number(v)) ? fallback : Number(v));

/** How far a box or a title may grow: no more than this times its old fraction. */
export const MOST_GROWTH = 1.6;
/** The widest a box is made, as a fraction of the frame. */
const MOST_BOX = 0.92;
/** About how wide a letter is, as a fraction of the font's size. */
const LETTER = 0.52;
/** A caption line of no more than this many words, as the films asked. */
export const CAPTION_WORDS = 7;
/** A caption of no more than this many lines at a time. */
const CAPTION_LINES = 2;

// Each type's defaults where the engine has one, so a box with a field unset
// is moved as it is drawn. `at` is what fx/fy name: the box's top left
// corner or its middle. `tall` is a guess at height over width for boxes
// whose height comes from their picture.
const BOXES = {
    video: { at: 'corner', fx: 0.3, fy: 0.3, tall: 9 / 16 },
    image: { at: 'corner', fw: 0.16, fx: 0.5, fy: 0.5, tall: 1 },
    qr: { at: 'corner', fw: 0.22, fx: 0.72, fy: 0.06, tall: 1, square: true },
    shape: { at: 'middle', fw: 0.3, fx: 0.5, fy: 0.5, square: true },
    icon: { at: 'middle', fw: 0.16, fx: 0.5, fy: 0.5, square: true },
    chart: { at: 'middle', fw: 0.7, fh: 0.3, fx: 0.5, fy: 0.5 },
    textblock: { at: 'middle', fw: 0.7, fx: 0.5, fy: 0.5, text: true },
    adjust: { at: 'middle', fx: 0.5, fy: 0.5 },
};

/** Lie over the whole picture whatever its shape: left as they are. */
const OVER_ALL = new Set(['sound', 'gradient', 'progress', 'edges', 'outro', 'caption', 'pointer']);

// ── words into lines ────────────────────────────────────────────────────────

function greedy(words, limit, maxWords) {
    const lines = [];
    let line = [];
    let len = 0;
    for (const w of words) {
        const add = line.length ? len + 1 + w.length : w.length;
        if (line.length && (add > limit || line.length >= maxWords)) {
            lines.push(line);
            line = [w];
            len = w.length;
        } else {
            line.push(w);
            len = add;
        }
    }
    if (line.length) lines.push(line);
    return lines;
}

/**
 * One line of words as lines of no more than `maxChars` letters and
 * `maxWords` words, as even in length as they can be (two lines of six
 * words rather than one of eleven and one of one). A word longer than a
 * line is a line of its own. Answers the lines as arrays of words.
 */
export function wrapWords(text, { maxChars = 32, maxWords = Infinity } = {}) {
    const words = String(text ?? '').split(/\s+/).filter(Boolean);
    if (!words.length) return [];
    const first = greedy(words, maxChars, maxWords);
    if (first.length < 2) return first;
    const total = words.join(' ').length;
    // The shortest limit that still needs no more lines: the lines come out even.
    for (let limit = Math.ceil(total / first.length); limit < maxChars; limit++) {
        const even = greedy(words, limit, maxWords);
        if (even.length <= first.length) return even;
    }
    return first;
}

/** Text wrapped to fit: each line the author wrote kept as a line, long ones broken. */
export function wrapText(text, opts) {
    return String(text ?? '').split(/\r?\n/).map((line) => {
        const lines = wrapWords(line, opts);
        return lines.length ? lines.map((l) => l.join(' ')).join('\n') : line;
    }).join('\n');
}

/** How many letters fit across `room` (a fraction of the frame's width) at a font of `sizeFrac`. */
export function lettersAcross(room, sizeFrac) {
    return Math.max(8, Math.floor(room / (Math.max(0.005, sizeFrac) * LETTER)));
}

/** The width a text layer has to grow into, as a fraction of the frame, from where it is anchored. */
function roomFor(p) {
    const fx = num(p.fx, 0.5);
    const edge = 0.04;
    if (p.align === 'left') return 1 - fx - edge;
    if (p.align === 'right') return fx - edge;
    return 2 * Math.min(fx, 1 - fx) - 2 * edge;
}

// ── a box's place ───────────────────────────────────────────────────────────

/**
 * Where a box of size `s0` at `at0` goes when it is `s1` across: as far
 * along the space it could move in as it was. A box at an edge stays at
 * that edge, one in the middle stays in the middle.
 */
function along(at0, s0, s1, middle) {
    const lo0 = middle ? s0 / 2 : 0;
    const span0 = 1 - s0;
    const t = span0 > 0.001 ? clamp((at0 - lo0) / span0, 0, 1) : 0.5;
    const lo1 = middle ? s1 / 2 : 0;
    return round4(lo1 + t * Math.max(0, 1 - s1));
}

function growthOf(u0, u1) {
    const k = u0.w / u1.w;
    return k > 1 ? Math.min(k, MOST_GROWTH) : k;
}

function reshapeBox(p, kind, u0, u1, grow) {
    const fw0 = num(p.fw, kind.fw ?? null);
    if (fw0 === null) return p;
    // Its height as a fraction of the old frame: its own, or what its width and shape make it.
    const ownH = p.fh !== undefined && p.fh !== null;
    const fh0 = ownH ? num(p.fh, kind.fh ?? 0.3) : kind.fh !== undefined && !kind.square ? kind.fh : (fw0 * u0.w * (kind.tall ?? 1)) / u0.h;
    let fw1 = Math.min(MOST_BOX, fw0 * grow);
    // The same shape in pixels: its height grows as its width does.
    let s = (fw1 * u1.w) / (fw0 * u0.w);
    let fh1 = (fh0 * u0.h * s) / u1.h;
    if (fh1 > MOST_BOX) {
        const back = MOST_BOX / fh1;
        fw1 *= back;
        fh1 = MOST_BOX;
        s *= back;
    }
    const middle = kind.at === 'middle';
    const out = { ...p, fw: round4(fw1) };
    if (ownH || (kind.fh !== undefined && !kind.square)) out.fh = round4(fh1);
    out.fx = along(num(p.fx, kind.fx), fw0, fw1, middle);
    out.fy = along(num(p.fy, kind.fy), fh0, fh1, middle);
    if (kind.text || p.sizeFrac !== undefined) out.sizeFrac = round4(num(p.sizeFrac, 0.035) * (fw1 / fw0));
    if (p.keys) out.keys = reshapeKeys(p.keys, { fw: fw1 / fw0, fh: fh1 / fh0, sizeFrac: fw1 / fw0 }, (v) => along(v, fw0, fw1, middle), (v) => along(v, fh0, fh1, middle));
    return out;
}

/** A layer's keyed moves laid out again as its still fields were. */
function reshapeKeys(keys, scale, mapX, mapY) {
    const out = { ...keys };
    const each = (list, f) => (Array.isArray(list) ? list.map((k) => ({ ...k, v: round4(f(Number(k.v))) })) : list);
    for (const prop of ['fw', 'fh', 'sizeFrac']) if (out[prop] && scale[prop]) out[prop] = each(out[prop], (v) => v * scale[prop]);
    if (out.fx && mapX) out.fx = each(out.fx, mapX);
    if (out.fy && mapY) out.fy = each(out.fy, mapY);
    return out;
}

// ── a picture's focus ───────────────────────────────────────────────────────

const median = (xs) => {
    const s = [...xs].sort((a, b) => a - b);
    return s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2;
};

/**
 * Where a screen recording's pointer was busiest while this clip of it
 * plays: the middle of its clicks (of where the pointer was, when it did
 * not click), as fractions of the part of the picture shown. Null when the
 * recording has no pointer written down for that stretch.
 */
export function focusFromPointer(doc, clip) {
    if (!clip || clip.type !== 'video' || !clip.url) return null;
    const ptr = clipsOf(doc).find((p) => p.type === 'pointer' && p.screenUrl === clip.url
        && (!clip.group || p.group === clip.group));
    if (!ptr) return null;
    const from = Number(clip.offset) || 0;
    const to = from + (clip.timing.end - clip.timing.start) * (Number(clip.speed) > 0 ? Number(clip.speed) : 1);
    const inside = (list) => (Array.isArray(list) ? list.filter((s) => Array.isArray(s) && s[0] >= from && s[0] <= to) : []);
    let pts = inside(ptr.clicks);
    if (!pts.length) pts = inside(ptr.samples);
    if (!pts.length) return null;
    const c = clip.crop || { x: 0, y: 0, w: 1, h: 1 };
    const fx = (median(pts.map((s) => Number(s[1]))) - (c.x || 0)) / (c.w || 1);
    const fy = (median(pts.map((s) => Number(s[2]))) - (c.y || 0)) / (c.h || 1);
    return { x: round3(clamp(fx, 0, 1)), y: round3(clamp(fy, 0, 1)) };
}

/** A picture filling the frame: is this clip one? */
export function fillsWhole(p) {
    if (!p) return false;
    if (p.type === 'video') return !p.fw;
    if (p.type === 'image') return !!p.fit && !p.corners;
    return false;
}

/**
 * A focus point given as text: `x` or `x,y`, fractions (0.8) or percents
 * (80%), across then down. Null when it is not one.
 */
export function parseFocus(text) {
    const parts = String(text ?? '').trim().split(/\s*[,; ]\s*/).filter(Boolean);
    if (!parts.length || parts.length > 2) return null;
    const read = (t) => {
        const pct = /%$/.test(t);
        const n = Number(t.replace(/%$/, ''));
        if (!Number.isFinite(n)) return NaN;
        return pct || n > 1 ? n / 100 : n;
    };
    const x = read(parts[0]);
    const y = parts.length > 1 ? read(parts[1]) : 0.5;
    if (!(x >= 0 && x <= 1 && y >= 0 && y <= 1)) return null;
    return { x: round3(x), y: round3(y) };
}

/** A clip's focus point with a new one put in: `focus` null takes it away. */
export function setFocus(doc, id, focus) {
    return {
        ...doc,
        patches: doc.patches.map((p) => {
            if (p.id !== id) return p;
            const { focusX, focusY, ...rest } = p;
            return focus ? { ...rest, focusX: round3(clamp(focus.x, 0, 1)), focusY: round3(clamp(focus.y, 0, 1)) } : rest;
        }),
    };
}

/** Every picture filling the frame with no focus of its own given `focus` (the command line's --focus). */
export function focusAll(doc, focus) {
    if (!focus || !doc?.patches) return doc;
    return { ...doc, patches: doc.patches.map((p) => (fillsWhole(p) && p.focusX === undefined && p.focusY === undefined ? { ...p, focusX: focus.x, focusY: focus.y } : p)) };
}

function reshapePicture(doc, p, focus) {
    const out = { ...p };
    if (out.fit === 'contain' || out.fit === 'blur') out.fit = 'cover';
    if (out.focusX === undefined && out.focusY === undefined) {
        const f = focusFromPointer(doc, p) || focus;
        if (f) {
            out.focusX = f.x;
            out.focusY = f.y;
        }
    }
    return out;
}

// ── titles and captions ─────────────────────────────────────────────────────

function reshapeTitle(p, grow) {
    const size = round4(num(p.sizeFrac, 0.035) * grow);
    const out = { ...p, sizeFrac: size, fit: true };
    out.text = wrapText(p.text, { maxChars: lettersAcross(roomFor(p), size) });
    if (p.keys) out.keys = reshapeKeys(p.keys, { sizeFrac: grow });
    return out;
}

/**
 * A caption in a frame of `aspect`: where captions sit there and how big,
 * its words in short lines; a caption with more lines than fit at once
 * becomes several, one after another over its time, each for its share of
 * the words. Answers the pieces, the first keeping the caption's id.
 */
export function reshapeCaption(p, aspect, taken, { maxWords = CAPTION_WORDS } = {}) {
    const look = captionLook(aspect);
    const base = { ...p, fy: look.fy, sizeFrac: look.sizeFrac, fit: true };
    const maxChars = lettersAcross(1 - 0.16, look.sizeFrac);
    const lines = String(p.text ?? '').split(/\r?\n/).flatMap((line) => wrapWords(line, { maxChars, maxWords }).map((l) => l.join(' ')));
    if (lines.length <= CAPTION_LINES || p.spoken || !p.timing) return [{ ...base, text: lines.length ? lines.join('\n') : p.text }];
    const pieces = [];
    for (let i = 0; i < lines.length; i += CAPTION_LINES) pieces.push(lines.slice(i, i + CAPTION_LINES).join('\n'));
    const weight = pieces.map((t) => t.replace(/\s+/g, '').length || 1);
    const total = weight.reduce((a, b) => a + b, 0);
    const { start, end } = p.timing;
    const out = [];
    let at = start;
    pieces.forEach((text, i) => {
        const until = i === pieces.length - 1 ? end : round3(at + ((end - start) * weight[i]) / total);
        let id = p.id;
        if (i) {
            id = nextId(taken, 'text');
            taken.patches.push({ id });
        }
        out.push({ ...base, id, text, timing: { start: round3(at), end: until } });
        at = until;
    });
    return out;
}

// ── the whole project ───────────────────────────────────────────────────────

/**
 * The project laid out again for a frame of `to` (landscape, square or
 * vertical) from one of `from`. `focus` ({ x, y }) is where a picture with
 * no focus of its own is cropped round. The frame's own size and shape in
 * `options` are the caller's (presetDoc sets them). The same document when
 * the shapes are the same.
 */
export function reshapeDoc(doc, from, to, { focus = null, maxWords = CAPTION_WORDS } = {}) {
    if (!doc || !Array.isArray(doc.patches) || !SHAPES[to] || (from || 'landscape') === to) return doc;
    const u0 = unitOf(from);
    const u1 = unitOf(to);
    const grow = growthOf(u0, u1);
    const taken = { patches: [...doc.patches] };
    const patches = [];
    for (const p of doc.patches) {
        if (!p || OVER_ALL.has(p.type)) { patches.push(p); continue; }
        if (isCaption(p)) { patches.push(...reshapeCaption(p, to, taken, { maxWords })); continue; }
        if (fillsWhole(p)) { patches.push(reshapePicture(doc, p, focus)); continue; }
        if (p.type === 'text') { patches.push(p.text ? reshapeTitle(p, grow) : p); continue; }
        if (p.type === 'wordart') {
            patches.push({ ...p, sizeFrac: round4(num(p.sizeFrac, 0.09) * grow), ...(p.keys ? { keys: reshapeKeys(p.keys, { sizeFrac: grow }) } : {}) });
            continue;
        }
        const kind = BOXES[p.type];
        if (kind && !(p.type === 'adjust' && p.fw == null && p.fh == null)) { patches.push(reshapeBox(p, kind, u0, u1, grow)); continue; }
        patches.push(p);
    }
    // A caption cut in pieces keeps its lane: the pieces follow one another on it.
    return { ...doc, patches };
}
