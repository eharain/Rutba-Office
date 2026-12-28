// The Image editor's drawing geometry, kept apart from the window so it is
// tested without one: the dash patterns of the line types, the pencil's
// smoothing, the curve through a bend, an object's eight handles and its turn
// handle, a box sized from a handle (Shift keeps its shape, Alt sizes from the
// middle), snapping to other objects and to the picture's edges, and finding
// which mark is under the pointer.

import { readColour } from '@rutba/studio/svg-colour';

/**
 * A colour as a colour box shows it: six hex digits. The box has no see-through
 * colours and shows black for one, so it is given the colour without its
 * see-through part; `fallback` for one that is not there at all or not read.
 */
export function plainColour(value, fallback = '#ffffff') {
  const read = readColour(value);
  return read && read.alpha > 0 ? read.hex : fallback;
}

/** The line types every mark and shape outline can take, in the order they are offered. */
export const DASHES = ['solid', 'dash', 'dot', 'dashdot'];
/** The ends a line can have: round, or square (cut off flat where the line ends). */
export const CAPS = ['round', 'square'];
/** Where a line carries arrow heads. */
export const HEADS = ['none', 'start', 'end', 'both'];

/** The canvas's own name for an end. */
export const canvasCap = (cap) => (cap === 'square' ? 'butt' : 'round');

/**
 * The dash pattern for a line type at a width, for setLineDash. A round end
 * reaches half the width past each dash, so the dash is drawn shorter and
 * the gap longer by the width, and a dot is a dash of almost nothing: what
 * is seen is the same length whichever end is chosen.
 */
export function dashPattern(dash, width, cap = 'round') {
  const w = Math.max(1, Number(width) || 1);
  const e = cap === 'square' ? 0 : w;
  const on = (n) => Math.max(0.01, n * w - e);
  const off = (n) => n * w + e;
  if (dash === 'dash') return [on(4), off(2)];
  if (dash === 'dot') return [on(1), off(1)];
  if (dash === 'dashdot') return [on(4), off(2), on(1), off(2)];
  return [];
}

/**
 * A pencil's points smoothed a little: each inner point moved a quarter of
 * the way to the middle of its neighbours, the ends kept, the pen's pressure
 * smoothed with it. `passes` times.
 */
export function smoothPoints(points, passes = 1) {
  let pts = (points || []).map((p) => ({ ...p }));
  for (let n = 0; n < passes && pts.length > 2; n++) {
    const next = [pts[0]];
    for (let i = 1; i < pts.length - 1; i++) {
      const a = pts[i - 1];
      const b = pts[i];
      const c = pts[i + 1];
      const q = { x: (a.x + 2 * b.x + c.x) / 4, y: (a.y + 2 * b.y + c.y) / 4 };
      if (b.p != null) q.p = ((a.p ?? b.p) + 2 * b.p + (c.p ?? b.p)) / 4;
      next.push(q);
    }
    next.push(pts[pts.length - 1]);
    pts = next;
  }
  return pts;
}

/** The control point that makes the curve from `a` to `b` pass through `m` half way along. */
export function controlThrough(a, b, m) {
  return { x: 2 * m.x - (a.x + b.x) / 2, y: 2 * m.y - (a.y + b.y) / 2 };
}

/** The point half way along the curve from `a` to `b` bent by control `c`. */
export function curveMiddle(a, c, b) {
  return { x: (a.x + 2 * c.x + b.x) / 4, y: (a.y + 2 * c.y + b.y) / 4 };
}

/** Points along the curve from `a` to `b` bent by `c`, `n` steps, both ends included. */
export function curvePoints(a, c, b, n = 24) {
  const out = [];
  for (let i = 0; i <= n; i++) {
    const t = i / n;
    const u = 1 - t;
    out.push({ x: u * u * a.x + 2 * u * t * c.x + t * t * b.x, y: u * u * a.y + 2 * u * t * c.y + t * t * b.y });
  }
  return out;
}

/** The three points of an arrow head with its tip at `to`, pointing away from `from`. */
export function headPoints(from, to, size) {
  const angle = Math.atan2(to.y - from.y, to.x - from.x);
  const spread = Math.PI / 7;
  return [
    { x: to.x - size * Math.cos(angle - spread), y: to.y - size * Math.sin(angle - spread) },
    { x: to.x, y: to.y },
    { x: to.x - size * Math.cos(angle + spread), y: to.y - size * Math.sin(angle + spread) },
  ];
}

const turn = (x, y, deg) => {
  const a = (deg * Math.PI) / 180;
  return { x: x * Math.cos(a) - y * Math.sin(a), y: x * Math.sin(a) + y * Math.cos(a) };
};

/** The eight sizing handles and their names, in reading order round the box. */
export const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

const signs = (h) => ({ sx: h.includes('e') ? 1 : h.includes('w') ? -1 : 0, sy: h.includes('s') ? 1 : h.includes('n') ? -1 : 0 });

/**
 * A box's handles on the canvas: eight to size it and one above it to turn
 * it, turned with the box. `box` is { cx, cy, w, h, rot } (rot in degrees);
 * `stalk` is how far above the top edge the turn handle stands.
 */
export function boxHandles(box, { stalk = 24, only = HANDLES } = {}) {
  const at = (lx, ly) => {
    const p = turn(lx, ly, box.rot || 0);
    return { x: box.cx + p.x, y: box.cy + p.y };
  };
  const list = only.map((kind) => {
    const { sx, sy } = signs(kind);
    return { kind, ...at((sx * box.w) / 2, (sy * box.h) / 2) };
  });
  list.push({ kind: 'rotate', ...at(0, -box.h / 2 - stalk) });
  return list;
}

/**
 * The box after a handle is dragged from `start` to `now`, both on the
 * canvas. The side or corner opposite stays where it was, or, with
 * `centre`, the middle does; with `keep`, the box keeps its shape. A turned
 * box is sized along its own sides. It never gets smaller than `min`.
 */
export function resizeBox(box, handle, start, now, { keep = false, centre = false, min = 1 } = {}) {
  const { sx, sy } = signs(handle);
  const d = turn(now.x - start.x, now.y - start.y, -(box.rot || 0));
  const grow = centre ? 2 : 1;
  let w = sx ? box.w + sx * d.x * grow : box.w;
  let h = sy ? box.h + sy * d.y * grow : box.h;
  if (keep && box.w > 0 && box.h > 0) {
    const kw = w / box.w;
    const kh = h / box.h;
    const k = !sy ? kw : !sx ? kh : Math.abs(kw - 1) >= Math.abs(kh - 1) ? kw : kh;
    w = box.w * k;
    h = box.h * k;
  }
  if (keep && box.w > 0 && box.h > 0 && (w < min || h < min)) {
    const k = Math.max(min / box.w, min / box.h);
    w = Math.max(w, box.w * k);
    h = Math.max(h, box.h * k);
  }
  w = Math.max(min, w);
  h = Math.max(min, h);
  if (centre) return { ...box, w, h };
  // The anchor: the middle of the opposite side, or the opposite corner.
  const lx = sx ? -sx * (box.w / 2) + sx * (w / 2) : 0;
  const ly = sy ? -sy * (box.h / 2) + sy * (h / 2) : 0;
  const c = turn(lx, ly, box.rot || 0);
  return { ...box, cx: box.cx + c.x, cy: box.cy + c.y, w, h };
}

/** The upright box that holds a turned one: { x, y, w, h }. */
export function outerBox(box) {
  const a = ((box.rot || 0) * Math.PI) / 180;
  const w = Math.abs(box.w * Math.cos(a)) + Math.abs(box.h * Math.sin(a));
  const h = Math.abs(box.w * Math.sin(a)) + Math.abs(box.h * Math.cos(a));
  return { x: box.cx - w / 2, y: box.cy - h / 2, w, h };
}

/**
 * How far to move so one of `xs` (and one of `ys`) lies on an edge or the
 * middle of a target, if one is within `tol`: { dx, dy, guides }. Targets
 * are upright boxes { x, y, w, h }; the picture itself is one of them.
 */
export function snapLines(xs, ys, targets, tol) {
  let best = { x: null, y: null };
  for (const t of targets) {
    const tx = [t.x, t.x + t.w / 2, t.x + t.w];
    const ty = [t.y, t.y + t.h / 2, t.y + t.h];
    for (const a of xs) for (const b of tx) {
      const d = b - a;
      if (Math.abs(d) <= tol && (best.x == null || Math.abs(d) < Math.abs(best.x.d))) best.x = { d, at: b };
    }
    for (const a of ys) for (const b of ty) {
      const d = b - a;
      if (Math.abs(d) <= tol && (best.y == null || Math.abs(d) < Math.abs(best.y.d))) best.y = { d, at: b };
    }
  }
  const guides = [];
  if (best.x) guides.push({ axis: 'x', at: best.x.at });
  if (best.y) guides.push({ axis: 'y', at: best.y.at });
  return { dx: best.x ? best.x.d : 0, dy: best.y ? best.y.d : 0, guides };
}

/** The lines of an upright box a move snaps by: its edges and its middle. */
export function boxLines(b) {
  return { xs: [b.x, b.x + b.w / 2, b.x + b.w], ys: [b.y, b.y + b.h / 2, b.y + b.h] };
}

/** The lines a handle moves on an upright box: only the sides it drags. */
export function handleLines(b, handle) {
  const { sx, sy } = signs(handle);
  return { xs: sx > 0 ? [b.x + b.w] : sx < 0 ? [b.x] : [], ys: sy > 0 ? [b.y + b.h] : sy < 0 ? [b.y] : [] };
}

/** How far an arrow key moves: one pixel, ten with Shift. Null for any other key. */
export function nudgeOf(key, shift = false) {
  const n = shift ? 10 : 1;
  if (key === 'ArrowLeft') return { dx: -n, dy: 0 };
  if (key === 'ArrowRight') return { dx: n, dy: 0 };
  if (key === 'ArrowUp') return { dx: 0, dy: -n };
  if (key === 'ArrowDown') return { dx: 0, dy: n };
  return null;
}

/** The distance from `p` to the segment from `a` to `b`. */
export function toSegment(p, a, b) {
  const vx = b.x - a.x;
  const vy = b.y - a.y;
  const len = vx * vx + vy * vy;
  const t = len ? Math.max(0, Math.min(1, ((p.x - a.x) * vx + (p.y - a.y) * vy) / len)) : 0;
  return Math.hypot(p.x - (a.x + t * vx), p.y - (a.y + t * vy));
}

/** The line a mark is drawn along, as points: a pencil or pen stroke, a line, a curve, an arrow. */
export function markPath(m) {
  if (m.shape === 'pen' || m.shape === 'pencil') return m.points || [];
  if (m.shape === 'curve') return curvePoints({ x: m.x1, y: m.y1 }, m.ctrl || { x: (m.x1 + m.x2) / 2, y: (m.y1 + m.y2) / 2 }, { x: m.x2, y: m.y2 });
  if (m.shape === 'line' || m.shape === 'arrow') return [{ x: m.x1, y: m.y1 }, { x: m.x2, y: m.y2 }];
  return null;
}

/**
 * Whether the pointer at `p` is on mark `m` (in the same pixels), within
 * `tol` of its line: a line or a stroke near its path, a box or an oval near
 * its edge or anywhere inside when it is filled, a text inside its box.
 */
export function markHit(m, p, tol = 6, textBox = null) {
  const reach = tol + (m.width || 0) / 2;
  const path = markPath(m);
  if (path) {
    if (path.length === 1) return Math.hypot(p.x - path[0].x, p.y - path[0].y) <= reach;
    for (let i = 1; i < path.length; i++) if (toSegment(p, path[i - 1], path[i]) <= reach) return true;
    return false;
  }
  if (m.shape === 'text') {
    const b = textBox || { x: m.x1, y: m.y1, width: m.size * 2, height: m.size * 1.25 };
    return p.x >= b.x - tol && p.x <= b.x + b.width + tol && p.y >= b.y - tol && p.y <= b.y + b.height + tol;
  }
  const x = Math.min(m.x1, m.x2);
  const y = Math.min(m.y1, m.y2);
  const w = Math.abs(m.x2 - m.x1);
  const h = Math.abs(m.y2 - m.y1);
  if (m.shape === 'ellipse') {
    const rx = w / 2;
    const ry = h / 2;
    if (rx < 0.5 || ry < 0.5) return false;
    const nx = (p.x - (x + rx)) / rx;
    const ny = (p.y - (y + ry)) / ry;
    const r = Math.hypot(nx, ny);
    if (m.fill && r <= 1) return true;
    // Near the edge: how far off the ring, in pixels along the nearer radius.
    return Math.abs(r - 1) * Math.min(rx, ry) <= reach;
  }
  const inside = p.x >= x && p.x <= x + w && p.y >= y && p.y <= y + h;
  if (m.fill && inside) return true;
  const near = p.x >= x - reach && p.x <= x + w + reach && p.y >= y - reach && p.y <= y + h + reach;
  if (!near) return false;
  return Math.min(Math.abs(p.x - x), Math.abs(p.x - x - w), Math.abs(p.y - y), Math.abs(p.y - y - h)) <= reach;
}

/** The kinds of layer drawn in a box of their own width and height, centred on their point: sized freely from any handle. */
export const FREE_BOX_TYPES = new Set(['shape', 'chart', 'adjust']);

/** A box in canvas pixels ({ cx, cy, w, h }) as a centred layer's fractions of the canvas. */
export function boxFractions(box, W, H) {
  const r = (v) => Math.round(v * 10000) / 10000;
  return { fx: r(box.cx / W), fy: r(box.cy / H), fw: r(Math.max(1, box.w) / W), fh: r(Math.max(1, box.h) / H) };
}

/**
 * How far a box moved by (dx, dy) must go further to snap: its edges and
 * middle (of the upright box that holds it, when it is turned) onto the
 * targets' within `tol`. Returns { dx, dy, guides } for the whole move.
 */
export function snapMove(box, dx, dy, targets, tol) {
  const o = outerBox({ ...box, cx: box.cx + dx, cy: box.cy + dy });
  const { xs, ys } = boxLines(o);
  const s = snapLines(xs, ys, targets, tol);
  return { dx: dx + s.dx, dy: dy + s.dy, guides: s.guides };
}

/**
 * Where a just-inserted layer goes when it is placed: from `a`, where the
 * press began, to `b`, where it ended. A click (a press that hardly moved,
 * under `click` pixels) keeps the layer's own size and puts its middle where
 * it was clicked; a drag makes the box it drags out. `keep` holds the layer's
 * own shape (the drag decides its size), `centre` drags out from the middle
 * as Alt does. Returns a box by its middle, in the same pixels as `a` and `b`.
 */
export function placedBox(a, b, size, { keep = false, centre = false, click = 4, min = 4 } = {}) {
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  if (Math.hypot(dx, dy) < click) return { cx: a.x, cy: a.y, w: size.w, h: size.h };
  let w = Math.abs(dx) * (centre ? 2 : 1);
  let h = Math.abs(dy) * (centre ? 2 : 1);
  if (keep && size.w > 0 && size.h > 0) {
    const s = Math.max(w / size.w, h / size.h);
    w = size.w * s;
    h = size.h * s;
  }
  w = Math.max(min, w);
  h = Math.max(min, h);
  if (centre) return { cx: a.x, cy: a.y, w, h };
  return { cx: a.x + (Math.sign(dx) || 1) * (w / 2), cy: a.y + (Math.sign(dy) || 1) * (h / 2), w, h };
}

/**
 * Where a text box just inserted goes when it is placed (S26): `box` is
 * what placedBox gave, `size` the box it came in at. A drag sets how wide
 * the box is and where its words start, at the top of what was dragged, and
 * the size of the words stays as it was, as a text box drawn in a slide
 * does; the words wrap to the width. A click keeps its width and puts its
 * middle where it was clicked. Returns the layer's fx, fy and fw.
 *
 * The box is as tall as its words and stands about its middle, so where the
 * words wrap onto more lines at the new width it is taller than it came in:
 * `heightAt(fw)`, the box's height at that width, puts its middle half that
 * below the top of the drag, and its top stays where the drag began.
 */
export function placedTextBox(box, size, { W, H, fw, heightAt = null }) {
  const dragged = Math.abs(box.w - size.w) > 0.5 || Math.abs(box.h - size.h) > 0.5;
  const top = box.cy - box.h / 2;
  const width = dragged ? +(box.w / W).toFixed(4) : fw;
  const tall = dragged && heightAt ? Number(heightAt(width)) : NaN;
  const h = tall > 0 ? tall : size.h;
  return {
    fx: +(box.cx / W).toFixed(4),
    fy: +((dragged ? top + h / 2 : box.cy) / H).toFixed(4),
    fw: width,
  };
}

/**
 * A shape layer's outline as the Layers panel shows it: on or off, its
 * colour, its width in the canvas's pixels and its line type. The engine
 * keeps the width and the dashes as parts of the canvas's width (`W`); the
 * line type is kept beside them so it reads back by name. `ends` is how the
 * corners and the ends are drawn, for an outline that says so (from an SVG).
 */
export function shapeOutline(stroke, W) {
  const on = Boolean(stroke && Number(stroke.width) > 0);
  const px = on ? Math.max(1, Math.round(Number(stroke.width) * W)) : 4;
  const dash = stroke?.kind && DASHES.includes(stroke.kind) ? stroke.kind : (stroke?.dash?.length ? 'dash' : 'solid');
  const ends = Object.fromEntries(['join', 'miter', 'cap'].filter((k) => stroke?.[k] != null).map((k) => [k, stroke[k]]));
  return { on, colour: stroke?.color || '#111111', px, dash, ...(Object.keys(ends).length ? { ends } : {}) };
}

/** The `stroke` a shape layer keeps for an outline, or null for none. */
export function outlineStroke({ on, colour = '#111111', px = 4, dash = 'solid', ends = null }, W) {
  if (!on || !(px > 0) || !(W > 0)) return null;
  const pattern = dashPattern(dash, px, 'square');
  return {
    color: colour,
    width: +(px / W).toFixed(5),
    kind: dash,
    ...ends,
    ...(pattern.length ? { dash: pattern.map((d) => +(d / W).toFixed(5)) } : {}),
  };
}

/** The zoom steps, as parts of the picture's own size (1 is every pixel of it to a pixel of the screen). */
export const ZOOM_LEVELS = [0.1, 0.25, 0.5, 0.75, 1, 1.5, 2, 3, 4, 6, 8, 12, 16];

/**
 * The next zoom from `now` (the scale shown) one step in (`dir` 1) or out
 * (-1): the next level past it, so a picture shown at a fitted 0.37 goes to
 * 0.5 and then 0.75. Returns null for out past the smallest, and the largest
 * level for in past it.
 */
export function zoomStep(now, dir) {
  const eps = 1e-3;
  if (dir > 0) return ZOOM_LEVELS.find((z) => z > now + eps) ?? ZOOM_LEVELS[ZOOM_LEVELS.length - 1];
  for (let i = ZOOM_LEVELS.length - 1; i >= 0; i--) if (ZOOM_LEVELS[i] < now - eps) return ZOOM_LEVELS[i];
  return null;
}

/**
 * The scale a picture `W` by `H` is shown at: fitted to the window (`zoom`
 * null), or the zoom asked for, held where the canvas it is painted on
 * (`dpr` screen pixels to a CSS pixel) stays inside `most` pixels a side.
 */
export function viewScale(zoom, fit, W, H, dpr = 1, most = 8192) {
  if (!zoom) return fit;
  const cap = Math.min(most / Math.max(1, W * dpr), most / Math.max(1, H * dpr));
  return Math.max(0.02, Math.min(zoom, cap));
}

/**
 * Where to scroll so the picture's point under the pointer stays under it
 * after a zoom: `p` that point in the picture's pixels, `scale` the new
 * scale, `origin` where the picture's corner then is within the scrolled
 * content, `client` the pointer within the scrolling box's view.
 */
export function scrollToKeep(p, scale, origin, client) {
  return { left: Math.max(0, Math.round(origin.x + p.x * scale - client.x)), top: Math.max(0, Math.round(origin.y + p.y * scale - client.y)) };
}

/**
 * A box skewed by degrees, as Paint's Resize and Skew does: `across` leans
 * its upright sides (the top slides right, the bottom left, for a positive
 * angle), `down` leans its level ones (the right side drops). Skewed about
 * its middle, so it stays where it was, then turned by `rot` as the layer is.
 * Returns the four corners, top left first, clockwise; held to 80 degrees.
 */
export function skewCorners(b, across = 0, down = 0, rot = 0) {
  const lim = (d) => (Math.max(-80, Math.min(80, Number(d) || 0)) * Math.PI) / 180;
  const tx = Math.tan(lim(across));
  const ty = Math.tan(lim(down));
  const cx = b.x + b.w / 2;
  const cy = b.y + b.h / 2;
  const a = ((Number(rot) || 0) * Math.PI) / 180;
  const cos = Math.cos(a);
  const sin = Math.sin(a);
  return [[b.x, b.y], [b.x + b.w, b.y], [b.x + b.w, b.y + b.h], [b.x, b.y + b.h]].map(([x, y]) => {
    const sx = x - tx * (y - cy);
    const sy = y + ty * (x - cx);
    return [cx + (sx - cx) * cos - (sy - cy) * sin, cy + (sx - cx) * sin + (sy - cy) * cos];
  });
}
