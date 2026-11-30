// Drawing a plan onto a canvas: the picture through the plan's matrix and
// filter, then the marks on top. The preview and the export both come here,
// the preview at the window's scale and the export at full size, so what is
// saved is what was seen.

import { dashPattern, canvasCap, headPoints } from './geometry.js';

/** The picture alone, at `scale` of the result's size; the canvas is sized to it. */
export function drawBase(canvas, image, plan, scale = 1, { readBack = false } = {}) {
  const width = Math.max(1, Math.round(plan.target.width * scale));
  const height = Math.max(1, Math.round(plan.target.height * scale));
  if (canvas.width !== width) canvas.width = width;
  if (canvas.height !== height) canvas.height = height;
  // A canvas read back on every frame keeps its pixels where reading is cheap.
  const ctx = canvas.getContext('2d', readBack ? { willReadFrequently: true } : undefined);
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.clearRect(0, 0, width, height);
  ctx.save();
  ctx.filter = plan.filter || 'none';
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  const m = plan.matrix;
  ctx.setTransform(m[0] * scale, m[1] * scale, m[2] * scale, m[3] * scale, m[4] * scale, m[5] * scale);
  ctx.drawImage(image, 0, 0, plan.source.width, plan.source.height);
  ctx.restore();
  return ctx;
}

/** The arrow's head: a solid point, never dashed. */
function arrowHead(ctx, from, to, size) {
  const [a, b, c] = headPoints(from, to, size);
  ctx.save();
  ctx.setLineDash([]);
  ctx.beginPath();
  ctx.moveTo(a.x, a.y);
  ctx.lineTo(b.x, b.y);
  ctx.lineTo(c.x, c.y);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

/** A line through `points` with its heads: the line stops short of a head, so the head's tip is sharp. */
function headedPath(ctx, points, heads, head) {
  if (points.length < 2) return;
  const pts = points.map((p) => ({ ...p }));
  const trim = (end, next) => {
    const len = Math.hypot(end.x - next.x, end.y - next.y) || 1;
    const back = Math.min(len, head * 0.6);
    end.x -= ((end.x - next.x) / len) * back;
    end.y -= ((end.y - next.y) / len) * back;
  };
  const start = heads === 'start' || heads === 'both';
  const end = heads === 'end' || heads === 'both';
  if (end) trim(pts[pts.length - 1], points[points.length - 2]);
  if (start) trim(pts[0], points[1]);
  ctx.beginPath();
  ctx.moveTo(pts[0].x, pts[0].y);
  for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i].x, pts[i].y);
  ctx.stroke();
  if (end) arrowHead(ctx, points[points.length - 2], points[points.length - 1], head);
  if (start) arrowHead(ctx, points[1], points[0], head);
}

/**
 * A pencil stroke whose points carry the pen's pressure: each piece as wide
 * as the pressure there, the dashes running on from piece to piece.
 */
function pressedPath(ctx, points, width) {
  let along = 0;
  for (let i = 1; i < points.length; i++) {
    const a = points[i - 1];
    const b = points[i];
    ctx.beginPath();
    ctx.lineWidth = Math.max(0.1, width * (0.35 + 0.65 * ((a.p ?? 1) + (b.p ?? 1)) / 2));
    ctx.lineDashOffset = -along;
    ctx.moveTo(a.x, a.y);
    ctx.lineTo(b.x, b.y);
    ctx.stroke();
    along += Math.hypot(b.x - a.x, b.y - a.y);
  }
}

/** A pen stroke through its points, smoothed through the midpoints. */
function penPath(ctx, points) {
  if (!points.length) return;
  ctx.beginPath();
  ctx.moveTo(points[0].x, points[0].y);
  if (points.length === 1) {
    ctx.lineTo(points[0].x + 0.01, points[0].y);
  } else {
    for (let i = 1; i < points.length - 1; i++) {
      const mx = (points[i].x + points[i + 1].x) / 2;
      const my = (points[i].y + points[i + 1].y) / 2;
      ctx.quadraticCurveTo(points[i].x, points[i].y, mx, my);
    }
    const last = points[points.length - 1];
    ctx.lineTo(last.x, last.y);
  }
  ctx.stroke();
}

export const MARK_FONT = '"Segoe UI", system-ui, sans-serif';

/** The faces a text mark can be written in: the name shown, and the stack drawn with. */
export const MARK_FONTS = [
  ['Segoe UI', MARK_FONT],
  ['Arial', 'Arial, "Helvetica Neue", sans-serif'],
  ['Calibri', 'Calibri, Carlito, sans-serif'],
  ['Georgia', 'Georgia, serif'],
  ['Times New Roman', '"Times New Roman", Times, serif'],
  ['Courier New', '"Courier New", Courier, monospace'],
  ['Comic Sans MS', '"Comic Sans MS", "Comic Neue", cursive'],
  ['Impact', 'Impact, "Arial Black", sans-serif'],
];

/** The canvas font of a text mark: its face, size, weight and slant. */
export function markFont(o, size = o.size) {
  const stack = (MARK_FONTS.find(([name]) => name === o.font) || MARK_FONTS[0])[1];
  return `${o.italic ? 'italic ' : ''}${o.bold === false ? 400 : 600} ${size}px ${stack}`;
}

/** The marks, in the source's pixels, drawn through the plan at `scale` (moved by `offset`, where the picture is a layer). */
export function drawMarks(ctx, plan, marks, scale = 1, offset = { x: 0, y: 0 }) {
  const m = plan.matrix;
  for (const o of marks || []) {
    ctx.save();
    ctx.setTransform(m[0] * scale, m[1] * scale, m[2] * scale, m[3] * scale, m[4] * scale + offset.x, m[5] * scale + offset.y);
    ctx.strokeStyle = o.colour || '#e0393e';
    ctx.fillStyle = o.colour || '#e0393e';
    const width = Math.max(0.1, o.width || 1);
    ctx.lineWidth = width;
    ctx.lineCap = canvasCap(o.cap);
    ctx.lineJoin = o.cap === 'square' ? 'miter' : 'round';
    if (o.dash && o.dash !== 'solid') ctx.setLineDash(dashPattern(o.dash, width, o.cap));
    const kind = o.kind || o.shape;
    if (o.shape === 'rect' || o.shape === 'ellipse') {
      const f = o.frame || [1, 0, 0, 1];
      ctx.translate(o.cx, o.cy);
      ctx.transform(f[0], f[1], f[2], f[3], 0, 0);
      ctx.beginPath();
      if (o.shape === 'rect') ctx.rect(-o.w / 2, -o.h / 2, o.w, o.h);
      else ctx.ellipse(0, 0, Math.max(0.1, o.w / 2), Math.max(0.1, o.h / 2), 0, 0, Math.PI * 2);
      // The fill first, in the fill colour, then the outline over it.
      if (o.fill) {
        ctx.fillStyle = o.fill;
        ctx.fill();
      }
      if (o.outline !== false) ctx.stroke();
    } else if (o.shape === 'arrow' && o.points?.length === 2) {
      headedPath(ctx, o.points, o.heads || 'end', o.head || o.width * 4);
    } else if (kind === 'line' || kind === 'curve') {
      headedPath(ctx, o.points || [], o.heads || 'none', o.head || o.width * 4);
    } else if (o.shape === 'pen') {
      const pts = o.points || [];
      if (kind === 'pencil' && pts.length > 1 && pts.some((p) => p.p != null)) pressedPath(ctx, pts, width);
      else penPath(ctx, pts);
    } else if (o.shape === 'text' && o.text) {
      const f = o.frame || [1, 0, 0, 1];
      ctx.translate(o.x, o.y);
      ctx.transform(f[0], f[1], f[2], f[3], 0, 0);
      ctx.font = markFont(o);
      ctx.textBaseline = 'top';
      String(o.text).split('\n').forEach((line, i) => ctx.fillText(line, 0, i * o.size * 1.25));
    }
    ctx.restore();
  }
}
