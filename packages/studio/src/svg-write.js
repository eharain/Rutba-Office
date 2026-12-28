/**
 * Shape layers as an SVG file (S91).
 *
 * A shape goes in as a real vector shape when SVG can say all of it: its
 * outline (read from the painter itself, shape-path.js), its fill or its
 * gradient, its outline's colour, width and dashes, its turn, its lean and its
 * opacity. A layer SVG would show differently from us in one program or
 * another (a photo, words in a font, a shadow, a mask, an effect) is handed
 * back to the caller to be drawn, and goes in as a picture in its own place
 * among the others. `svgParts` says which is which before anything is
 * written, so the person can be told; it never leaves a visible layer out.
 *
 * Two kinds of layer change what is under them (a blend, an adjustment), so
 * everything up to the highest of those is one picture.
 *
 * Pure: a compiled plan in, text out. The pictures come from the caller.
 */

import { recordShape } from './shape-path.js';
import { FREEFORM, applyMatrix, layerMatrix, localRings } from './freeform.js';
import { readColour } from './svg-colour.js';

/** The kinds of layer that paint only themselves; any other is taken to change what is under it. */
const SELF_CONTAINED = new Set(['shape', 'image', 'textblock', 'wordart', 'text', 'icon', 'chart']);

const num = (v, d) => (Number.isFinite(Number(v)) && v !== null && v !== '' ? Number(v) : d);
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const say = (n) => String(+Number(n).toFixed(4) || 0);

/** Words as XML holds them: the five marks escaped, and nothing in them that XML 1.0 cannot hold. */
export function xmlText(value) {
    return String(value ?? '')
        // eslint-disable-next-line no-control-regex
        .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
        .replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '')
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

const hasFilter = (f) => Boolean(f && typeof f === 'object' && Object.keys(f).length);
const boxOf = (layer, { width: W, height: H }) => {
    const w = W * (layer.fw == null ? 0.3 : layer.fw);
    return { x: layer.x ?? W * num(layer.fx, 0.5), y: layer.y ?? H * num(layer.fy, 0.5), w, h: layer.fh ? H * layer.fh : w };
};

function coloursOf(layer) {
    const out = [];
    const { fill, stroke } = layer;
    if (fill) {
        if (fill.kind === 'linear' || fill.kind === 'radial' || (fill.kind && fill.kind !== 'solid')) {
            for (const stop of Array.isArray(fill.stops) ? fill.stops : []) out.push(Array.isArray(stop) ? stop[1] : null);
        } else if (fill.color) out.push(fill.color);
    }
    if (stroke && num(stroke.width, 0) > 0 && stroke.color) out.push(stroke.color);
    return out;
}

/**
 * Why a layer goes in as a picture, or null for a shape that stays one.
 * `alone` is for a shape exported by itself: with nothing under it, its blend
 * changes nothing.
 */
export function pictureReason(layer, plan, { alone = false } = {}) {
    if (layer.type !== 'shape') return 'kind';
    if (layer.blend && layer.blend !== 'normal' && !alone) return 'blend';
    if (layer.shadow) return 'shadow';
    if (layer.mask || (layer.paintMask && !layer.paintMask.off)) return 'mask';
    const moves = (e) => Boolean(e?.kind && e.kind !== 'none');
    if (hasFilter(layer.filter) || layer.keys || layer.on || layer.timing || moves(layer.enter) || moves(layer.exit)) return 'effect';
    if ((plan?.layers || []).some((l) => l.on != null && l.on === layer.id && l.visible !== false)) return 'effect';
    if (coloursOf(layer).some((c) => !readColour(c))) return 'colour';
    const { w, h } = boxOf(layer, { width: plan.W, height: plan.H });
    if (!(w > 0 && h > 0)) return 'size';
    const steps = layer.geometry === FREEFORM ? localRings(layer, { width: plan.W, height: plan.H }) : recordShape(layer, w, h).steps;
    return steps.length ? null : 'size';
}

/**
 * The visible layers of a plan from the bottom up, as what the file will hold:
 * `{ kind: 'shape', layer }` or `{ kind: 'picture', ids, ground }`, where
 * neighbours that are pictures share one and `ground` means the canvas's own
 * colour is in it. `only` keeps one layer.
 */
export function svgParts(plan, { only = null } = {}) {
    const all = [...plan.layers].sort((a, b) => (a.z || 0) - (b.z || 0)).filter((l) => l.visible !== false);
    const alone = only != null;
    const shown = all.filter((l) => l.on == null && (!alone || l.id === only));
    let under = -1;
    if (!alone) shown.forEach((l, i) => { if ((l.blend && l.blend !== 'normal') || !SELF_CONTAINED.has(l.type)) under = i; });
    const parts = [];
    shown.forEach((layer, i) => {
        if (i > under && !pictureReason(layer, plan, { alone })) {
            parts.push({ kind: 'shape', layer });
            return;
        }
        // An effect put on one layer goes wherever that layer does.
        const ids = [layer.id, ...all.filter((l) => l.on != null && l.on === layer.id).map((l) => l.id)];
        const last = parts[parts.length - 1];
        if (last?.kind === 'picture') last.ids.push(...ids);
        else parts.push({ kind: 'picture', ids, ground: i === 0 && under >= 0 });
    });
    return parts;
}

// ── one shape ────────────────────────────────────────────────────────────────

const TAU = Math.PI * 2;
const isWhole = (from, to) => Math.abs(to - from) >= TAU - 1e-9;

/** The recorded steps of a shape as SVG path data, moved by (dx, dy). */
function pathData(steps, dx, dy) {
    const out = [];
    let at = null;
    const xy = (x, y) => `${say(x + dx)} ${say(y + dy)}`;
    for (const [name, ...a] of steps) {
        if (name === 'moveTo') { out.push(`M${xy(a[0], a[1])}`); at = [a[0], a[1]]; }
        else if (name === 'lineTo') { out.push(`${at ? 'L' : 'M'}${xy(a[0], a[1])}`); at = [a[0], a[1]]; }
        else if (name === 'quadraticCurveTo') { out.push(`Q${xy(a[0], a[1])} ${xy(a[2], a[3])}`); at = [a[2], a[3]]; }
        else if (name === 'bezierCurveTo') { out.push(`C${xy(a[0], a[1])} ${xy(a[2], a[3])} ${xy(a[4], a[5])}`); at = [a[4], a[5]]; }
        else if (name === 'closePath') out.push('Z');
        else if (name === 'rect') { const [x, y, w, h] = a; out.push(`M${xy(x, y)}L${xy(x + w, y)}L${xy(x + w, y + h)}L${xy(x, y + h)}Z`); at = [x, y]; }
        else if (name === 'roundRect') {
            const [x, y, w, h, r0] = a;
            const r = clamp(num(r0, 0), 0, Math.min(w, h) / 2);
            const arc = (ex, ey) => `A${say(r)} ${say(r)} 0 0 1 ${xy(ex, ey)}`;
            out.push(`M${xy(x + r, y)}L${xy(x + w - r, y)}${arc(x + w, y + r)}L${xy(x + w, y + h - r)}${arc(x + w - r, y + h)}L${xy(x + r, y + h)}${arc(x, y + h - r)}L${xy(x, y + r)}${arc(x + r, y)}Z`);
            at = [x, y];
        } else if (name === 'ellipse') {
            // None of the shapes turns its ellipse or runs one backwards; one that did would have to be drawn.
            const [cx, cy, rx, ry, turn, from, to, back] = a;
            if (turn || back || to < from) return null;
            const p = (t) => [cx + rx * Math.cos(t), cy + ry * Math.sin(t)];
            const end = isWhole(from, to) ? from + TAU : to;
            const [sx, sy] = p(from);
            if (!at || at[0] !== sx || at[1] !== sy) out.push(`${at ? 'L' : 'M'}${xy(sx, sy)}`);
            // An SVG arc cannot be a whole turn, and half a turn is where its two ways round are told apart least well: thirds.
            const parts = Math.max(1, Math.ceil((end - from) / (TAU / 3) - 1e-9));
            for (let i = 1; i <= parts; i++) {
                const [ex, ey] = p(from + ((end - from) * i) / parts);
                out.push(`A${say(rx)} ${say(ry)} 0 0 1 ${xy(ex, ey)}`);
            }
            if (isWhole(from, to)) out.push('Z');
            at = p(end);
        } else return null;
    }
    return out.join('');
}

/** The element that draws a shape's outline: the plainest one SVG has for it. */
function outline(layer, size, dx, dy) {
    const { w, h } = boxOf(layer, size);
    const corner = ([x, y]) => `${say(x + dx)},${say(y + dy)}`;
    if (layer.geometry === FREEFORM) {
        const rings = localRings(layer, size);
        const rule = layer.rule === 'evenodd' ? ' fill-rule="evenodd"' : '';
        if (rings.length === 1) return `<${layer.open ? 'polyline' : 'polygon'} points="${rings[0].map(corner).join(' ')}"${rule}`;
        const d = rings.map((ring) => `M${ring.map(([x, y]) => `${say(x + dx)} ${say(y + dy)}`).join('L')}${layer.open ? '' : 'Z'}`).join('');
        return `<path d="${d}"${rule}`;
    }
    const { steps, rule } = recordShape(layer, w, h);
    if (steps.length === 1) {
        const [name, ...a] = steps[0];
        if (name === 'rect' || name === 'roundRect') {
            const r = name === 'roundRect' ? clamp(num(a[4], 0), 0, Math.min(a[2], a[3]) / 2) : 0;
            return `<rect x="${say(a[0] + dx)}" y="${say(a[1] + dy)}" width="${say(a[2])}" height="${say(a[3])}"${r ? ` rx="${say(r)}" ry="${say(r)}"` : ''}`;
        }
        if (name === 'ellipse' && !a[4] && isWhole(a[5], a[6])) return `<ellipse cx="${say(a[0] + dx)}" cy="${say(a[1] + dy)}" rx="${say(a[2])}" ry="${say(a[3])}"`;
    }
    // A shape with one outline of straight sides is a polygon, to whoever opens the file.
    const sides = steps.filter(([n]) => n !== 'closePath');
    if (steps[steps.length - 1]?.[0] === 'closePath' && sides[0]?.[0] === 'moveTo' && sides.slice(1).every(([n]) => n === 'lineTo') && steps.length === sides.length + 1) {
        return `<polygon points="${sides.map(([, x, y]) => corner([x, y])).join(' ')}"${rule === 'evenodd' ? ' fill-rule="evenodd"' : ''}`;
    }
    const d = pathData(steps, dx, dy);
    return d ? `<path d="${d}"${rule === 'evenodd' ? ' fill-rule="evenodd"' : ''}` : null;
}

/** A gradient as the painter lays it over a w by h box whose middle is (dx, dy). */
function gradient(fill, w, h, dx, dy, id) {
    const given = Array.isArray(fill.stops) && fill.stops.length ? fill.stops : [[0, '#ffffff'], [1, '#888888']];
    const radial = fill.kind === 'radial';
    const stops = given
        .map(([at, colour]) => [clamp(num(at, 0), 0, 1), readColour(colour)])
        .sort((a, b) => a[0] - b[0])
        // The painter's circle of colour starts a twentieth of the way out, with the first colour inside it.
        .map(([at, c]) => `<stop offset="${say(radial ? 0.05 + at * 0.95 : at)}" stop-color="${c.hex}"${c.alpha < 1 ? ` stop-opacity="${say(c.alpha)}"` : ''}/>`)
        .join('');
    if (radial) return `<radialGradient id="${id}" gradientUnits="userSpaceOnUse" cx="${say(dx)}" cy="${say(dy)}" r="${say(Math.max(w, h) / 2)}">${stops}</radialGradient>`;
    const a = (num(fill.angle, 90) * Math.PI) / 180;
    const half = (Math.abs(Math.cos(a)) * w + Math.abs(Math.sin(a)) * h) / 2;
    const ex = Math.cos(a) * half;
    const ey = Math.sin(a) * half;
    return `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${say(dx - ex)}" y1="${say(dy - ey)}" x2="${say(dx + ex)}" y2="${say(dy + ey)}">${stops}</linearGradient>`;
}

const strokePx = (layer, W) => (layer.stroke && num(layer.stroke.width, 0) > 0 ? Math.max(1, num(layer.stroke.width, 0.006) * W) : 0);
const JOINS = ['round', 'miter', 'bevel'];
const CAPS = ['butt', 'round', 'square'];

/** One shape layer as an SVG element; a gradient it needs is added to `defs`. Null when SVG cannot hold it. */
export function shapeElement(layer, size, defs = []) {
    const { x, y, w, h } = boxOf(layer, size);
    const [a, b, c, d] = layerMatrix(layer);
    const turned = Boolean(layer.rot || layer.skewX || layer.skewY);
    // An upright shape is written where it is on the canvas; a turned one about its own middle.
    const [dx, dy] = turned ? [0, 0] : [x, y];
    const el = outline(layer, size, dx, dy);
    if (!el) return null;
    const out = [el];
    const opacity = clamp(num(layer.opacity, 1), 0, 1);
    const paint = (name, colour) => {
        const read = readColour(colour);
        const solid = read.alpha * opacity;
        return ` ${name}="${read.hex}"${solid < 1 ? ` ${name}-opacity="${say(solid)}"` : ''}`;
    };
    const { fill, stroke } = layer;
    if (fill === null) out.push(' fill="none"');
    else if (fill && fill.kind && fill.kind !== 'solid') {
        const id = `fill-${defs.length + 1}`;
        defs.push(gradient(fill, w, h, dx, dy, id));
        out.push(` fill="url(#${id})"${opacity < 1 ? ` fill-opacity="${say(opacity)}"` : ''}`);
    } else out.push(paint('fill', (fill && fill.color) || '#ffc107'));
    const px = strokePx(layer, size.width);
    if (px) {
        const join = JOINS.includes(stroke.join) ? stroke.join : 'round';
        const cap = CAPS.includes(stroke.cap) ? stroke.cap : 'butt';
        out.push(paint('stroke', stroke.color || '#000000'), ` stroke-width="${say(px)}" stroke-linejoin="${join}"`);
        if (join === 'miter') out.push(` stroke-miterlimit="${say(clamp(num(stroke.miter, 4), 1, 100))}"`);
        if (cap !== 'butt') out.push(` stroke-linecap="${cap}"`);
        if (Array.isArray(stroke.dash) && stroke.dash.length) out.push(` stroke-dasharray="${stroke.dash.map((v) => say(Math.max(1, num(v, 4) * size.width))).join(' ')}"`);
    }
    if (turned) {
        const lean = layer.skewX || layer.skewY;
        out.push(lean
            ? ` transform="matrix(${[a, b, c, d].map((n) => String(+n.toFixed(8))).join(' ')} ${say(x)} ${say(y)})"`
            : ` transform="translate(${say(x)} ${say(y)}) rotate(${say(layer.rot)})"`);
    }
    const name = xmlText(layer.name || layer.label || '');
    const tag = /^<(\w+)/.exec(el)[1];
    return `${out.join('')}>${name ? `<title>${name}</title>` : ''}</${tag}>`;
}

/** Where the points of a pointed (miter) outline reach at the corners of `ring`, in the ring's own pixels. */
function miterTips(ring, open, half, limit) {
    const pts = ring.filter((p, i) => !i || p[0] !== ring[i - 1][0] || p[1] !== ring[i - 1][1]);
    const n = pts.length;
    const tips = [];
    for (let i = open ? 1 : 0; i < (open ? n - 1 : n); i++) {
        const [x, y] = pts[i];
        const unit = ([a, b]) => { const d = Math.hypot(a - x, b - y); return d ? [(a - x) / d, (b - y) / d] : [0, 0]; };
        const a = unit(pts[(i + n - 1) % n]);
        const b = unit(pts[(i + 1) % n]);
        // The two sides add up to twice the cosine of half the angle between them, along its middle.
        const mid = [a[0] + b[0], a[1] + b[1]];
        const cos = Math.hypot(...mid) / 2;
        const sin = Math.sqrt(Math.max(0, 1 - cos * cos));
        if (cos < 1e-9 || sin * limit < 1) continue;
        const reach = half / sin / (cos * 2);
        tips.push([x - mid[0] * reach, y - mid[1] * reach]);
    }
    return tips;
}

/** The box a shape layer covers on the canvas, its outline and its turn counted: what a file of that shape alone shows. */
export function shapeExtent(layer, size) {
    const { x, y, w, h } = boxOf(layer, size);
    const half = strokePx(layer, size.width) / 2;
    const kind = layer.geometry || 'rect';
    const limit = layer.stroke?.join === 'miter' && half ? Math.max(1, num(layer.stroke.miter, 4)) : 0;
    // A box's own square corners stay inside half the line's width; other ready-made shapes are not worked out corner by corner.
    const pad = half * Math.max(layer.stroke?.cap === 'square' ? Math.SQRT2 : 1, limit && ![FREEFORM, 'rect', 'ellipse'].includes(kind) ? limit : 1);
    let box = [-w / 2, -h / 2, w / 2, h / 2];
    // Corners pulled past the box, and the tail of a speech bubble, are part of the shape too.
    const points = layer.geometry === FREEFORM
        ? localRings(layer, size).flat()
        : recordShape(layer, w, h).steps.flatMap(([name, ...a]) => (/^(moveTo|lineTo|quadraticCurveTo|bezierCurveTo)$/.test(name) ? Array.from({ length: a.length / 2 }, (_, i) => [a[i * 2], a[i * 2 + 1]]) : []));
    for (const [px, py] of points) box = [Math.min(box[0], px), Math.min(box[1], py), Math.max(box[2], px), Math.max(box[3], py)];
    box = [box[0] - pad, box[1] - pad, box[2] + pad, box[3] + pad];
    if (limit && kind === FREEFORM) {
        for (const [px, py] of localRings(layer, size).flatMap((ring) => miterTips(ring, Boolean(layer.open), half, limit))) box = [Math.min(box[0], px), Math.min(box[1], py), Math.max(box[2], px), Math.max(box[3], py)];
    }
    const m = layerMatrix(layer);
    const ends = [[box[0], box[1]], [box[2], box[1]], [box[2], box[3]], [box[0], box[3]]].map((p) => applyMatrix(m, p));
    const xs = ends.map((p) => p[0] + x);
    const ys = ends.map((p) => p[1] + y);
    const left = Math.min(...xs);
    const top = Math.min(...ys);
    return { x: left, y: top, w: Math.max(...xs) - left, h: Math.max(...ys) - top };
}

// ── the file ─────────────────────────────────────────────────────────────────

/**
 * The SVG text of `parts`, bottom first. A picture part carries `href` (a
 * data: address of a PNG) and where it lies: `x`, `y`, `w`, `h`. `view` is
 * the part of the canvas the file shows, the whole of it when left out, and
 * `ground` a colour for the whole of it.
 */
export function writeSvg(plan, parts, { view = null, ground = null } = {}) {
    const size = { width: plan.W, height: plan.H };
    const box = view || { x: 0, y: 0, w: plan.W, h: plan.H };
    const defs = [];
    const body = [];
    const under = ground ? readColour(ground) : null;
    if (under && under.alpha > 0) body.push(`<rect x="${say(box.x)}" y="${say(box.y)}" width="${say(box.w)}" height="${say(box.h)}" fill="${under.hex}"${under.alpha < 1 ? ` fill-opacity="${say(under.alpha)}"` : ''}/>`);
    for (const part of parts) {
        if (part.kind === 'shape') {
            const el = shapeElement(part.layer, size, defs);
            if (!el) throw new Error('this shape cannot be written as SVG');
            body.push(el);
        } else if (part.href) {
            if (!/^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(part.href)) throw new Error('a picture in an SVG has to be a PNG in the file itself');
            body.push(`<image x="${say(part.x)}" y="${say(part.y)}" width="${say(part.w)}" height="${say(part.h)}" preserveAspectRatio="none" xlink:href="${part.href}"/>`);
        }
    }
    const linked = body.some((el) => el.startsWith('<image')) ? ' xmlns:xlink="http://www.w3.org/1999/xlink"' : '';
    return [
        '<?xml version="1.0" encoding="UTF-8"?>',
        `<svg xmlns="http://www.w3.org/2000/svg"${linked} width="${say(box.w)}" height="${say(box.h)}" viewBox="${say(box.x)} ${say(box.y)} ${say(box.w)} ${say(box.h)}">`,
        ...(defs.length ? [`<defs>${defs.join('')}</defs>`] : []),
        ...body,
        '</svg>',
        '',
    ].join('\n');
}
