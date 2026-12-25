/**
 * A drawn polygon: the corners of a `freeform` shape layer.
 *
 * Every other geometry in shapes.js is a recipe (a star knows how many points
 * it has); this one is the corners themselves. They are kept as fractions of
 * the layer's own box, so the box handles stretch the shape, the turn, the
 * lean, the masks and the outline work as on every other shape, and one
 * document draws the same at any size:
 *
 *   geometry: 'freeform'
 *   rings:    [[[u, v], ...], ...]   one list of corners for each outline; a
 *                                    second one inside the first is a hole
 *                                    when `rule` is 'evenodd'
 *   open:     true                   the outline is not joined up at the end
 *   rule:     'evenodd'              how outlines that cross fill
 *
 * The names keep clear of `points` (how many corners a star has) and
 * `corners` (a picture mapped onto four corners), which layers already use.
 *
 * Pure: numbers in, numbers out. No canvas, no document.
 */

export const FREEFORM = 'freeform';

/** The most corners one shape keeps, over all its outlines. */
export const MOST_CORNERS = 5000;

const round6 = (n) => +n.toFixed(6) || 0;
const isPoint = (p) => Array.isArray(p) && p.length >= 2 && Number.isFinite(p[0]) && Number.isFinite(p[1]);

/**
 * The outlines of a shape as they can be drawn, or null when there is nothing
 * to draw: each needs two corners at least, every number has to be one, and
 * the count stays under MOST_CORNERS. A document is a file somebody else may
 * have made, so nothing in it is taken on trust.
 */
export function cleanRings(rings) {
    if (!Array.isArray(rings)) return null;
    const out = [];
    let left = MOST_CORNERS;
    for (const ring of rings) {
        if (!Array.isArray(ring)) continue;
        if (ring.length > left) return null;
        const pts = ring.filter(isPoint).map(([u, v]) => [Math.max(-100, Math.min(100, u)), Math.max(-100, Math.min(100, v))]);
        if (pts.length < 2) continue;
        left -= pts.length;
        out.push(pts);
    }
    return out.length ? out : null;
}

/** How many corners a shape has, over all its outlines. */
export const cornerCount = (rings) => (rings || []).reduce((n, r) => n + r.length, 0);

/**
 * What a layer's turn and lean do to a point measured from its middle, as the
 * frame wrapper in index.js does it: leaned first, then turned. [a, b, c, d]
 * for x' = a x + c y, y' = b x + d y.
 */
export function layerMatrix({ rot = 0, skewX = 0, skewY = 0 } = {}) {
    const r = ((Number(rot) || 0) * Math.PI) / 180;
    const tan = (deg) => Math.tan((Math.max(-80, Math.min(80, Number(deg) || 0)) * Math.PI) / 180);
    const tx = tan(skewX);
    const ty = tan(skewY);
    const cos = Math.cos(r);
    const sin = Math.sin(r);
    return [cos - sin * ty, sin + cos * ty, -tx * cos - sin, -tx * sin + cos];
}

export const applyMatrix = ([a, b, c, d], [x, y]) => [a * x + c * y, b * x + d * y];

/** The point `applyMatrix` came from; null for a matrix that flattens everything. */
export function undoMatrix([a, b, c, d], [x, y]) {
    const det = a * d - b * c;
    return Math.abs(det) < 1e-12 ? null : [(d * x - c * y) / det, (a * y - b * x) / det];
}

/** A shape layer's box in canvas pixels, by the painter's own sizing rule. */
export function shapeBox(patch, { width: W, height: H }) {
    const w = W * (patch.fw == null ? 0.3 : patch.fw);
    return {
        x: W * (patch.fx == null ? 0.5 : patch.fx),
        y: H * (patch.fy == null ? 0.5 : patch.fy),
        w,
        h: patch.fh ? H * patch.fh : w,
    };
}

/** The corners in pixels from the middle of the layer's box, before its turn. */
export function localRings(patch, size) {
    const { w, h } = shapeBox(patch, size);
    return (cleanRings(patch.rings) || []).map((ring) => ring.map(([u, v]) => [(u - 0.5) * w, (v - 0.5) * h]));
}

/** The corners where they are seen on the canvas, in canvas pixels. */
export function canvasRings(patch, size) {
    const box = shapeBox(patch, size);
    const m = layerMatrix(patch);
    return localRings(patch, size).map((ring) => ring.map((p) => {
        const [x, y] = applyMatrix(m, p);
        return [box.x + x, box.y + y];
    }));
}

/**
 * The box that fits a set of corners, and the corners as fractions of it: what
 * a layer keeps. `rings` are measured from `at`, before the turn in `layer`,
 * so a turned shape whose corner is dragged gets its new box without any other
 * corner moving on the canvas. A straight line still gets a box one pixel
 * thick, because a layer with no height is drawn as a square one.
 */
export function boxRings(rings, { width: W, height: H }, { at = [0, 0], layer = {} } = {}) {
    let x0 = Infinity; let y0 = Infinity; let x1 = -Infinity; let y1 = -Infinity;
    for (const ring of rings) {
        for (const [x, y] of ring) {
            x0 = Math.min(x0, x); x1 = Math.max(x1, x);
            y0 = Math.min(y0, y); y1 = Math.max(y1, y);
        }
    }
    if (!Number.isFinite(x0 + x1 + y0 + y1)) return null;
    const cx = (x0 + x1) / 2;
    const cy = (y0 + y1) / 2;
    const w = Math.max(1, x1 - x0);
    const h = Math.max(1, y1 - y0);
    const [mx, my] = applyMatrix(layerMatrix(layer), [cx, cy]);
    return {
        fx: round6((at[0] + mx) / W),
        fy: round6((at[1] + my) / H),
        fw: round6(w / W),
        fh: round6(h / H),
        rings: rings.map((ring) => ring.map(([x, y]) => [round6((x - cx) / w + 0.5), round6((y - cy) / h + 0.5)])),
    };
}

/** `to`, turned about `from` to the nearest 45 degrees: how Shift keeps a side straight while a polygon is drawn. */
export function keptTo45(from, to) {
  const dx = to[0] - from[0];
  const dy = to[1] - from[1];
  const far = Math.hypot(dx, dy);
  if (!far) return [to[0], to[1]];
  const step = Math.round(Math.atan2(dy, dx) / (Math.PI / 4));
  const a = step * (Math.PI / 4);
  // As far along the kept line as the pointer is, so the corner stays beside it.
  const along = dx * Math.cos(a) + dy * Math.sin(a);
  return [from[0] + along * Math.cos(a), from[1] + along * Math.sin(a)];
}

/** Whether every corner lies on one line (to half a pixel): there would be nothing to see. */
function onOneLine(ring) {
  const [a] = ring;
  const far = ring.reduce((b, p) => (Math.hypot(p[0] - a[0], p[1] - a[1]) > Math.hypot(b[0] - a[0], b[1] - a[1]) ? p : b), a);
  const long = Math.hypot(far[0] - a[0], far[1] - a[1]);
  return !long || ring.every((p) => 0.5 > Math.abs((p[0] - a[0]) * (far[1] - a[1]) - (p[1] - a[1]) * (far[0] - a[0])) / long);
}

/**
 * The shape layer of a polygon drawn corner by corner, from the corners in
 * canvas pixels; null when they are fewer than three different ones, or all on
 * one line, which would show nothing.
 */
export function drawnPolygon(points, size) {
  const ring = points.filter((p, i) => !i || Math.hypot(p[0] - points[i - 1][0], p[1] - points[i - 1][1]) > 1e-6);
  while (ring.length > 1 && Math.hypot(ring[0][0] - ring[ring.length - 1][0], ring[0][1] - ring[ring.length - 1][1]) <= 1e-6) ring.pop();
  if (ring.length < 3 || ring.length > MOST_CORNERS || onOneLine(ring)) return null;
  const box = boxRings([ring], size);
  return box ? { type: 'shape', geometry: FREEFORM, ...box } : null;
}
