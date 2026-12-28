// The marks drawn on the picture, as plain data: their box, whether one is
// big enough to keep, a mark moved, fitted to a new box, sized by one of its
// handles or its ends and bend dragged, a line kept to the nearest eighth of
// a turn, and a pencil stroke smoothed. All in the result's pixels, and kept
// apart from the window so they are tested without one.
import { HANDLES, boxHandles, resizeBox, controlThrough, curveMiddle, smoothPoints } from './geometry.js';

export const TOOLS = ['select', 'pencil', 'pen', 'line', 'curve', 'rect', 'ellipse', 'arrow', 'text', 'picker'];
/** The tools that make a line (and so take line types and ends). */
export const LINE_TOOLS = new Set(['pencil', 'pen', 'line', 'curve', 'rect', 'ellipse', 'arrow']);
/** The tools whose line can carry arrow heads. */
export const HEAD_TOOLS = new Set(['line', 'curve', 'arrow']);

export const isStroke = (m) => m.shape === 'pen' || m.shape === 'pencil';
export const isBar = (m) => m.shape === 'line' || m.shape === 'arrow' || m.shape === 'curve';

/** The box round a mark, in the result's pixels. */
export function markBox(m) {
  if (isStroke(m)) {
    const xs = m.points.map((p) => p.x);
    const ys = m.points.map((p) => p.y);
    return { x: Math.min(...xs), y: Math.min(...ys), width: Math.max(...xs) - Math.min(...xs), height: Math.max(...ys) - Math.min(...ys) };
  }
  if (m.shape === 'text') {
    const lines = String(m.text || ' ').split('\n');
    const longest = Math.max(1, ...lines.map((l) => l.length));
    return { x: m.x1, y: m.y1, width: Math.max(m.size * 2, longest * m.size * 0.58), height: lines.length * m.size * 1.25 };
  }
  const xs = [m.x1, m.x2];
  const ys = [m.y1, m.y2];
  if (m.shape === 'curve' && m.ctrl) {
    const mid = curveMiddle({ x: m.x1, y: m.y1 }, m.ctrl, { x: m.x2, y: m.y2 });
    xs.push(mid.x);
    ys.push(mid.y);
  }
  return { x: Math.min(...xs), y: Math.min(...ys), width: Math.max(...xs) - Math.min(...xs), height: Math.max(...ys) - Math.min(...ys) };
}

/** Is the mark big enough to keep? A click with no drag makes nothing. */
export function markIsSomething(m) {
  if (!m) return false;
  if (m.shape === 'text') return String(m.text || '').trim().length > 0;
  if (isStroke(m)) return m.points.length > 1;
  return Math.hypot(m.x2 - m.x1, m.y2 - m.y1) >= 3;
}

/** A mark moved by (dx, dy). */
export function movedMark(m, dx, dy) {
  if (isStroke(m)) return { ...m, points: m.points.map((p) => ({ ...p, x: p.x + dx, y: p.y + dy })) };
  const next = { ...m, x1: m.x1 + dx, y1: m.y1 + dy, x2: (m.x2 ?? m.x1) + dx, y2: (m.y2 ?? m.y1) + dy };
  if (m.ctrl) next.ctrl = { x: m.ctrl.x + dx, y: m.ctrl.y + dy };
  return next;
}

/** A mark fitted from its box `from` into the box `to` (both { x, y, width, height }). */
export function fittedMark(m, from, to) {
  const kx = from.width ? to.width / from.width : 1;
  const ky = from.height ? to.height / from.height : 1;
  const map = (p) => ({ ...p, x: to.x + (p.x - from.x) * kx, y: to.y + (p.y - from.y) * ky });
  if (isStroke(m)) return { ...m, points: m.points.map(map) };
  const a = map({ x: m.x1, y: m.y1 });
  const b = map({ x: m.x2, y: m.y2 });
  const next = { ...m, x1: a.x, y1: a.y, x2: b.x, y2: b.y };
  if (m.ctrl) next.ctrl = map(m.ctrl);
  return next;
}

/** A line's far end with Shift held: kept to the nearest eighth of a turn, as Paint does. */
export function snapAngle(a, b) {
  const len = Math.hypot(b.x - a.x, b.y - a.y);
  const step = Math.PI / 4;
  const ang = Math.round(Math.atan2(b.y - a.y, b.x - a.x) / step) * step;
  return { x: a.x + len * Math.cos(ang), y: a.y + len * Math.sin(ang) };
}

/** A new mark of `tool` begun at `p` in the style chosen. */
export function newMark(tool, p, style, id = Date.now()) {
  const line = { colour: style.colour, width: style.width, dash: style.dash || 'solid', cap: style.cap || 'round' };
  if (tool === 'text') return { id, shape: 'text', x1: p.x, y1: p.y, text: '', colour: style.colour, size: style.size, width: style.width, font: style.font || null, bold: style.bold !== false, italic: Boolean(style.italic) };
  if (tool === 'pen' || tool === 'pencil') {
    const width = tool === 'pencil' ? (style.pencilWidth || 2) : style.width;
    return { id, shape: tool, points: [p], ...line, width };
  }
  const mark = { id, shape: tool, x1: p.x, y1: p.y, x2: p.x, y2: p.y, ...line };
  if (tool === 'rect' || tool === 'ellipse') mark.fill = style.filled ? style.fill : null;
  if (HEAD_TOOLS.has(tool)) mark.heads = style.heads?.[tool] || (tool === 'arrow' ? 'end' : 'none');
  return mark;
}

/** Whether the next press with the Curve tool bends the line just drawn: until it has a bend, by a press or by its middle handle. */
export const bendsNext = (m, tool) => Boolean(m && m.shape === 'curve' && tool === 'curve' && m.from == null && !m.bent && !m.ctrl);

/** The handles a mark being edited shows: its ends and bend for a line, eight round its box for the rest. */
export function markHandles(m) {
  if (m.shape === 'text') return [];
  if (isBar(m)) {
    const list = [['a', m.x1, m.y1], ['b', m.x2, m.y2]];
    if (m.shape === 'curve') {
      const mid = curveMiddle({ x: m.x1, y: m.y1 }, m.ctrl || { x: (m.x1 + m.x2) / 2, y: (m.y1 + m.y2) / 2 }, { x: m.x2, y: m.y2 });
      list.push(['c', mid.x, mid.y]);
    }
    return list;
  }
  const b = markBox(m);
  return boxHandles({ cx: b.x + b.width / 2, cy: b.y + b.height / 2, w: b.width, h: b.height, rot: 0 }, { only: HANDLES })
    .filter((h) => h.kind !== 'rotate')
    .map((h) => [h.kind, h.x, h.y]);
}

/** The mark after handle `handle` is dragged by (dx, dy) from how it was (`from`). */
export function dragHandle(from, handle, dx, dy, { keep = false, centre = false } = {}) {
  if (handle === 'move') return movedMark(from, dx, dy);
  if (handle === 'a') return { ...from, x1: from.x1 + dx, y1: from.y1 + dy };
  if (handle === 'b') return { ...from, x2: from.x2 + dx, y2: from.y2 + dy };
  if (handle === 'c') {
    const a = { x: from.x1, y: from.y1 };
    const b = { x: from.x2, y: from.y2 };
    const mid = curveMiddle(a, from.ctrl || { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 }, b);
    return { ...from, ctrl: controlThrough(a, b, { x: mid.x + dx, y: mid.y + dy }) };
  }
  const b = markBox(from);
  const box = { cx: b.x + b.width / 2, cy: b.y + b.height / 2, w: Math.max(1, b.width), h: Math.max(1, b.height), rot: 0 };
  const next = resizeBox(box, handle, { x: 0, y: 0 }, { x: dx, y: dy }, { keep, centre, min: 2 });
  const to = { x: next.cx - next.w / 2, y: next.cy - next.h / 2, width: next.w, height: next.h };
  if (from.shape === 'rect' || from.shape === 'ellipse') return { ...from, x1: to.x, y1: to.y, x2: to.x + to.width, y2: to.y + to.height };
  return fittedMark(from, { ...b, width: Math.max(1, b.width), height: Math.max(1, b.height) }, to);
}

/** A pencil stroke as it is kept: smoothed a little. */
export function finishedMark(m) {
  if (m && m.shape === 'pencil' && m.points.length > 2) return { ...m, points: smoothPoints(m.points, 2) };
  return m;
}
