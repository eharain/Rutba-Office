/**
 * A ring or a box that points at a part of the picture (S41): the cell, the
 * button or the menu a how-to film is talking about. It comes in at its time
 * (drawn round, pulsing, or simply there), can darken the rest of the frame,
 * and goes at its end, as any clip on the timeline does.
 *
 * It is placed on the frame like a shape, a box centred on its point, in
 * fractions of the frame. When the picture under it is zoomed to it ("Zoom
 * to this") it is pinned to that picture (`on`): where it stands is then
 * where it stands over the picture as the picture is before any zoom, and it
 * is drawn wherever the picture draws that part at each instant, so the ring
 * stays on its cell while the picture zooms in on it and out again.
 *
 * The zoom itself is a timed list on the picture (`autoZoom`, as the
 * automatic zoom of a screen recording keeps it, each { start, end, x, y,
 * level } in the picture's own time and fractions of its source), so a zoom
 * to a region is changed or taken away the same way, on any video clip or
 * still on the timeline.
 *
 * Pure apart from the painter, which draws with a canvas it is handed.
 */

import { registerLayerType, sourcePointToFrame, frameToSourcePoint } from './index.js';
import { clipById, clipsOf } from './project.js';
import { setZooms, ZOOM_LEVEL } from './pointer.js';

/** What a highlight is drawn as. */
export const HIGHLIGHT_KINDS = ['ring', 'box'];

/** How it comes in: drawn round from one point, pulsing all the while it shows, or there at once. */
export const HIGHLIGHT_DRAWS = ['draw', 'pulse', 'none'];

/** Seconds a highlight takes to be drawn round, and each pulse. */
export const DRAW_SECONDS = 0.5;
export const PULSE_SECONDS = 1;

/** The look a new highlight has. */
export const HIGHLIGHT_LOOK = Object.freeze({ color: '#ffd54a', thickness: 0.006, dim: 0, draw: 'draw' });

const num = (v, d) => (Number.isFinite(Number(v)) ? Number(v) : d);
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const round3 = (n) => Math.round(n * 1000) / 1000;

/**
 * A new highlight's fields, before it has an id and a time: a box wider than
 * tall, and a ring with no height of its own, so it is round on whatever
 * frame it is put on (a missing height is the width's, in pixels).
 */
export function newHighlight(kind = 'ring') {
    const k = HIGHLIGHT_KINDS.includes(kind) ? kind : 'ring';
    return k === 'ring'
        ? { type: 'highlight', kind: k, fx: 0.5, fy: 0.5, fw: 0.12, ...HIGHLIGHT_LOOK }
        : { type: 'highlight', kind: k, fx: 0.5, fy: 0.5, fw: 0.22, fh: 0.12, ...HIGHLIGHT_LOOK };
}

function compileHighlight(patch, cx) {
    const { W, H } = cx;
    const kind = HIGHLIGHT_KINDS.includes(patch.kind) ? patch.kind : 'ring';
    const fw = clamp(num(patch.fw, 0.12), 0.005, 2);
    const fh = patch.fh == null ? round3((W * fw) / H) : clamp(num(patch.fh, 0.12), 0.005, 2);
    return {
        name: patch.name || 'Highlight',
        kind,
        visible: patch.visible !== false,
        timing: patch.timing || null,
        enter: patch.enter || { kind: 'none', seconds: 0 },
        exit: patch.exit || { kind: 'none', seconds: 0 },
        z: patch.z == null ? cx.nextZ() : patch.z,
        x: W * num(patch.fx, 0.5),
        y: H * num(patch.fy, 0.5),
        fx: num(patch.fx, 0.5),
        fy: num(patch.fy, 0.5),
        fw, fh,
        color: typeof patch.color === 'string' && patch.color ? patch.color : HIGHLIGHT_LOOK.color,
        thickness: clamp(num(patch.thickness, HIGHLIGHT_LOOK.thickness), 0.001, 0.05),
        dim: clamp(num(patch.dim, 0), 0, 0.85),
        draw: HIGHLIGHT_DRAWS.includes(patch.draw) ? patch.draw : HIGHLIGHT_LOOK.draw,
        on: typeof patch.on === 'string' && patch.on ? patch.on : null,
        rot: 0,
        opacity: patch.opacity == null ? 1 : num(patch.opacity, 1),
        blend: patch.blend || null,
        keys: cx.keys(patch.keys),
    };
}

/** The box it stands in as placed, centred on its point, in frame pixels. */
function placedBox(plan, layer) {
    const w = plan.W * layer.fw;
    const h = plan.H * layer.fh;
    return { x: layer.x - w / 2, y: layer.y - h / 2, w, h };
}

/**
 * Where the highlight is drawn at `time`, in frame pixels: as placed, or,
 * pinned to a picture, wherever the picture draws the part it was placed
 * over (the picture as it is without its zoom). Null when that part is out
 * of sight.
 */
export function highlightBoxAt(plan, layer, time) {
    const placed = placedBox(plan, layer);
    if (!layer.on) return placed;
    const picture = plan.layers.find((l) => l.id === layer.on);
    if (!picture || picture.visible === false) return placed;
    const still = { ...picture, keys: null };
    const cx = placed.x + placed.w / 2;
    const cy = placed.y + placed.h / 2;
    const src = frameToSourcePoint(plan, still, time, cx, cy);
    if (!src) return placed;
    const now = sourcePointToFrame(plan, picture, time, src.x, src.y);
    if (!now) return null;
    const k = now.scale / (src.scale || 1);
    const w = placed.w * k;
    const h = placed.h * k;
    return { x: now.x - w / 2, y: now.y - h / 2, w, h };
}

/** The outline's path: an ellipse in the box, or a box with rounded corners. */
function outline(ctx, kind, b, fresh = true) {
    if (fresh) ctx.beginPath();
    if (kind === 'ring') {
        ctx.moveTo(b.x + b.w, b.y + b.h / 2);
        ctx.ellipse(b.x + b.w / 2, b.y + b.h / 2, Math.max(1, b.w / 2), Math.max(1, b.h / 2), 0, 0, Math.PI * 2);
        return Math.PI * (3 * (b.w + b.h) / 2 - Math.sqrt(((3 * b.w + b.h) / 2) * ((b.w + 3 * b.h) / 2)));
    }
    const r = Math.min(b.w, b.h) * 0.14;
    ctx.moveTo(b.x + b.w / 2, b.y);
    ctx.arcTo(b.x + b.w, b.y, b.x + b.w, b.y + b.h, r);
    ctx.arcTo(b.x + b.w, b.y + b.h, b.x, b.y + b.h, r);
    ctx.arcTo(b.x, b.y + b.h, b.x, b.y, r);
    ctx.arcTo(b.x, b.y, b.x + b.w, b.y, r);
    ctx.closePath();
    return 2 * (b.w + b.h);
}

/** How far it has come in at `local` seconds into its time: 0 to 1. */
export function drawnAt(layer, local) {
    if (layer.draw !== 'draw') return 1;
    return clamp(local / DRAW_SECONDS, 0, 1);
}

function paintHighlight(ctx, plan, layer, time) {
    const b = highlightBoxAt(plan, layer, time);
    if (!b) return;
    const local = time - (layer.timing ? layer.timing.start : 0);
    const p = drawnAt(layer, local);
    const width = Math.max(2, plan.W * layer.thickness);
    ctx.save();
    if (layer.dim > 0) {
        // The rest of the frame darkened, coming in as the outline is drawn.
        ctx.save();
        ctx.globalAlpha *= p;
        ctx.fillStyle = `rgba(0,0,0,${layer.dim})`;
        ctx.beginPath();
        ctx.rect(0, 0, plan.W, plan.H);
        outline(ctx, layer.kind, b, false);
        ctx.fill('evenodd');
        ctx.restore();
    }
    const length = outline(ctx, layer.kind, b);
    if (p < 1) {
        ctx.setLineDash([length * p, length]);
    }
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    // A dark edge under the colour, so it shows on a light screen and a dark one.
    ctx.strokeStyle = 'rgba(0,0,0,0.35)';
    ctx.lineWidth = width + Math.max(2, width * 0.6);
    ctx.stroke();
    ctx.strokeStyle = layer.color;
    ctx.lineWidth = width;
    ctx.stroke();
    if (layer.draw === 'pulse' && local >= 0) {
        // A second outline that grows out of it and fades, once a second.
        const f = (local % PULSE_SECONDS) / PULSE_SECONDS;
        const grow = 1 + 0.3 * f;
        const g = { x: b.x + (b.w - b.w * grow) / 2, y: b.y + (b.h - b.h * grow) / 2, w: b.w * grow, h: b.h * grow };
        ctx.setLineDash([]);
        ctx.globalAlpha *= 1 - f;
        outline(ctx, layer.kind, g);
        ctx.lineWidth = width * 0.8;
        ctx.stroke();
    }
    ctx.restore();
}

export const HIGHLIGHT = registerLayerType('highlight', {
    paint: paintHighlight,
    compile: compileHighlight,
    bounds: (ctx, plan, layer) => placedBox(plan, layer),
});

// ── zooming to a region ─────────────────────────────────────────────────────

const PICTURES = new Set(['video', 'image']);

/**
 * The picture a highlight points into: of the video clips and stills under
 * it, the one showing through most of its time, the top one where two do.
 * Null when none is.
 */
export function pictureUnder(doc, id) {
    const h = clipById(doc, id);
    if (!h?.timing) return null;
    const overlap = (p) => Math.min(p.timing.end, h.timing.end) - Math.max(p.timing.start, h.timing.start);
    const under = clipsOf(doc).filter((p) => PICTURES.has(p.type) && p.timing && overlap(p) > 0 && (p.lane || 0) < (h.lane ?? 1));
    under.sort((a, b) => overlap(b) - overlap(a) || (b.lane || 0) - (a.lane || 0));
    return under[0] || null;
}

/** How close a zoom to a box of `fw` by `fh` of the frame goes: the box about half the frame, within reason. */
export function levelFor(fw, fh) {
    const big = Math.max(Number(fw) || 0, Number(fh) || 0);
    if (!(big > 0)) return ZOOM_LEVEL;
    return clamp(Math.round((0.5 / big) * 10) / 10, 1.2, 4);
}

/** A picture's zooms with one more, kept in time order. */
function withZoom(doc, picture, zoom) {
    const list = [...(picture.autoZoom || [])].filter((z) => z.end <= zoom.start || z.start >= zoom.end);
    list.push(zoom);
    list.sort((a, b) => a.start - b.start);
    return setZooms(doc, picture.id, list);
}

/**
 * Zoom the picture under a highlight in on it over the highlight's time,
 * and pin the highlight to that picture so it stays on its part as the
 * picture zooms. `toSource(pictureId, fx, fy)` answers the point of the
 * picture's source (fractions) drawn at that point of the frame (fractions)
 * as the picture is without its zoom, { x, y, aspect } with the frame's
 * width over its height, or null; the window answers it from the plan it
 * draws with (frameToSourcePoint). Any zoom of that picture the
 * new one crosses is taken away. Answers the document as it was when there
 * is no picture under it, or the highlight is not over the picture.
 */
export function zoomOnHighlight(doc, id, toSource, { level = null } = {}) {
    const h = clipById(doc, id);
    const picture = pictureUnder(doc, id);
    if (!h || !picture) return doc;
    const at = toSource(picture.id, num(h.fx, 0.5), num(h.fy, 0.5));
    if (!at) return doc;
    const start = round3(Math.max(0, h.timing.start - picture.timing.start));
    const end = round3(Math.min(picture.timing.end, h.timing.end) - picture.timing.start);
    if (!(end - start > 0.3)) return doc;
    // A ring with no height of its own is as tall as it is wide, in pixels.
    const fw = num(h.fw, 0.12);
    const fh = h.fh == null ? fw * (Number(at.aspect) > 0 ? Number(at.aspect) : 16 / 9) : num(h.fh, 0.12);
    const zoom = { start, end, x: round3(clamp(at.x, 0, 1)), y: round3(clamp(at.y, 0, 1)), level: level ?? levelFor(fw, fh) };
    const next = withZoom(doc, picture, zoom);
    return { ...next, patches: next.patches.map((p) => (p.id === id ? { ...p, on: picture.id } : p)) };
}

/** Seconds a zoom added by hand lasts. */
export const REGION_ZOOM_SECONDS = 3;

/**
 * A zoom added by hand to a picture at `at` seconds into its own time, on
 * the middle of the picture to begin with, for three seconds or what is left
 * of the clip; one it crosses is taken away.
 */
export function addRegionZoom(doc, pictureId, at, { seconds = REGION_ZOOM_SECONDS, x = 0.5, y = 0.5, level = ZOOM_LEVEL } = {}) {
    const picture = clipById(doc, pictureId);
    if (!picture || !PICTURES.has(picture.type) || !picture.timing) return doc;
    const length = picture.timing.end - picture.timing.start;
    const start = round3(clamp(Number(at) || 0, 0, length));
    const end = round3(Math.min(length, start + seconds));
    // Less than half a second of the clip left: no room for a zoom to come in and go.
    if (!(end - start >= 0.5)) return doc;
    return withZoom(doc, picture, { start, end, x, y, level });
}
