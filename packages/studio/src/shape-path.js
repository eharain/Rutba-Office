/**
 * The outline of any shape layer, written down instead of painted.
 *
 * The painter's own path builder draws into a recorder, so what is read here
 * is the shape the picture shows and not a second description of it. Two uses:
 * the corners of a ready-made shape with straight sides, for a person to move
 * one by one (S91), and the path data of every shape for an SVG file.
 */

import { buildPath } from './shapes.js';
import { FREEFORM, boxRings, canvasRings, cleanRings, layerMatrix, localRings, shapeBox, undoMatrix } from './freeform.js';

/** A ready-made shape with more corners than this (a wave is a run of short sides) is not one to edit corner by corner. */
export const MOST_READY_CORNERS = 64;

/** What the painter asks of a canvas for `patch` at w by h: a list of [name, ...numbers], and the fill rule. */
export function recordShape(patch, w, h) {
    const steps = [];
    const note = (name) => (...args) => { steps.push([name, ...args]); };
    const ctx = { beginPath() {} };
    for (const name of ['moveTo', 'lineTo', 'closePath', 'rect', 'roundRect', 'ellipse', 'quadraticCurveTo', 'bezierCurveTo']) ctx[name] = note(name);
    const rule = buildPath(ctx, patch, w, h) || null;
    return { steps, rule };
}

/** The corners of a shape with straight sides only, in pixels from the middle of its box; null for one with a curve in it. */
export function straightRings(patch, size) {
    if (patch.geometry === FREEFORM) {
        const rings = localRings(patch, size);
        return rings.length ? { rings, open: !!patch.open, rule: patch.rule === 'evenodd' ? 'evenodd' : null } : null;
    }
    const { w, h } = shapeBox(patch, size);
    const { steps, rule } = recordShape(patch, w, h);
    const rings = [];
    let count = 0;
    for (const [name, ...a] of steps) {
        if (name === 'moveTo') rings.push([[a[0], a[1]]]);
        else if (name === 'lineTo' && rings.length) rings[rings.length - 1].push([a[0], a[1]]);
        else if (name === 'rect') rings.push([[a[0], a[1]], [a[0] + a[2], a[1]], [a[0] + a[2], a[1] + a[3]], [a[0], a[1] + a[3]]]);
        else if (name !== 'closePath') return null;
    }
    for (const ring of rings) count += ring.length;
    if (!rings.length || count > MOST_READY_CORNERS || rings.some((ring) => ring.length < 3)) return null;
    return { rings, open: false, rule };
}

/** Whether a layer is a shape whose corners can be moved one by one. */
export const hasCorners = (patch, size) => patch?.type === 'shape' && Boolean(straightRings(patch, size));

/** `patch` as a shape with corners of its own, looking just as it did: what a corner edit starts from. */
export function withCorners(patch, size) {
    if (patch.geometry === FREEFORM) return cleanRings(patch.rings) ? patch : null;
    const found = straightRings(patch, size);
    if (!found) return null;
    const { x, y } = shapeBox(patch, size);
    const box = boxRings(found.rings, size, { at: [x, y], layer: patch });
    if (!box) return null;
    return { ...patch, geometry: FREEFORM, ...box, ...(found.rule ? { rule: found.rule } : {}) };
}

/** What changes on the layer when its corners become `rings`, pixels from the middle of the box it has now. */
function changed(patch, size, rings) {
    const { x, y } = shapeBox(patch, size);
    const box = boxRings(rings, size, { at: [x, y], layer: patch });
    return box ? { geometry: FREEFORM, ...box, ...(patch.rule ? { rule: patch.rule } : {}) } : null;
}

/** A point of the canvas as the shape's own pixels, before its turn and its lean. */
function toLocal(patch, size, point) {
    const { x, y } = shapeBox(patch, size);
    return undoMatrix(layerMatrix(patch), [point[0] - x, point[1] - y]);
}

/** The change that puts one corner at `point` on the canvas. No other corner moves. */
export function moveCorner(patch, size, [r, i], point) {
    const p = toLocal(patch, size, point);
    const rings = localRings(patch, size);
    if (!p || !rings[r]?.[i]) return null;
    rings[r][i] = p;
    return changed(patch, size, rings);
}

/** The change that adds a corner at `point` on the side after corner `i`. */
export function addCorner(patch, size, [r, i], point) {
    const p = toLocal(patch, size, point);
    const rings = localRings(patch, size);
    if (!p || !rings[r]?.[i]) return null;
    rings[r].splice(i + 1, 0, p);
    return changed(patch, size, rings);
}

/** The change that takes one corner away; null when only three are left. */
export function removeCorner(patch, size, [r, i]) {
    const rings = localRings(patch, size);
    if (!rings[r]?.[i] || rings[r].length <= 3) return null;
    rings[r].splice(i, 1);
    return changed(patch, size, rings);
}

/** The place on the outline nearest `point`, within `reach` canvas pixels: { at: [ring, corner before it], point }; null when none is that near. */
export function nearestSide(patch, size, point, reach) {
    let best = null;
    canvasRings(patch, size).forEach((ring, r) => {
        ring.forEach((a, i) => {
            if (patch.open && i === ring.length - 1) return;
            const b = ring[(i + 1) % ring.length];
            const dx = b[0] - a[0];
            const dy = b[1] - a[1];
            const len = dx * dx + dy * dy;
            const s = len ? Math.max(0, Math.min(1, ((point[0] - a[0]) * dx + (point[1] - a[1]) * dy) / len)) : 0;
            const on = [a[0] + s * dx, a[1] + s * dy];
            const d = Math.hypot(point[0] - on[0], point[1] - on[1]);
            if (reach >= d && (!best || best.d > d)) best = { at: [r, i], point: on, d };
        });
    });
    return best && { at: best.at, point: best.point };
}
