// The Image editor's drawing, without a window: the line types' dash
// patterns, the pencil's smoothing, the curve bent through a point, the eight
// handles and the turn handle, a box sized from a handle (Shift keeps its
// shape, Alt sizes from the middle), snapping, arrow-key nudges, finding the
// mark under the pointer, and a mark moved, sized and finished.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  DASHES, CAPS, HEADS, canvasCap, dashPattern, smoothPoints, controlThrough, curveMiddle, curvePoints, headPoints,
  HANDLES, boxHandles, resizeBox, outerBox, snapLines, boxLines, handleLines, nudgeOf, toSegment, markPath, markHit,
  FREE_BOX_TYPES, boxFractions, snapMove, placedBox, placedTextBox, shapeOutline, outlineStroke, ZOOM_LEVELS, zoomStep, viewScale, scrollToKeep, skewCorners, plainColour,
} from '../apps/desktop/renderer/apps/image/geometry.js';
import {
  TOOLS, HEAD_TOOLS, markBox, markIsSomething, movedMark, fittedMark, snapAngle, newMark, markHandles, dragHandle, finishedMark,
} from '../apps/desktop/renderer/apps/image/mark-edit.js';

test('B262: a colour box is given a see-through colour as six digits, never one it shows as black', () => {
  assert.equal(plainColour('rgba(224, 64, 32, 0.4)'), '#e04020');
  assert.equal(plainColour('#2056c880'), '#2056c8');
  assert.equal(plainColour('#2056C8'), '#2056c8');
  assert.equal(plainColour('rgba(0, 0, 0, 0.5)'), '#000000', 'black itself stays black');
  for (const none of [null, '', 'transparent', 'rgba(1, 2, 3, 0)', 'nonsense']) assert.equal(plainColour(none, '#111111'), '#111111', String(none));
  // What the shape keeps is not changed by being shown.
  assert.equal(shapeOutline({ color: 'rgba(224, 64, 32, 0.4)', width: 0.01 }, 600).colour, 'rgba(224, 64, 32, 0.4)');
  const panel = readFileSync(new URL('../apps/desktop/renderer/apps/image/layers-panel.js', import.meta.url), 'utf8');
  const boxes = [...panel.matchAll(/<input type="color" value=\{([^}]*)\}/g)].map((m) => m[1]);
  assert.ok(boxes.length >= 2);
  for (const value of boxes) assert.match(value, /^plainColour\(/, value);
});

test('B262: the tip on Export names SVG', () => {
  const image = readFileSync(new URL('../apps/desktop/renderer/apps/image.js', import.meta.url), 'utf8');
  assert.match(image, /icon="export" label=\{t\('common\.export'\)\} title=\{`\$\{t\('image\.export-png-jpeg'\)\}\\n\$\{t\('image\.formats\.svg-keeps-shapes'\)\}`\}/);
  const css = readFileSync(new URL('../packages/office-ui/src/theme.css', import.meta.url), 'utf8');
  assert.match(css, /\.rw-tip \{[^}]*white-space: pre-line/, 'and it is on a line of its own');
});

const near = (a, b, tol = 1e-6) => Math.abs(a - b) <= tol;
const nearPoint = (p, q, tol = 1e-6) => near(p.x, q.x, tol) && near(p.y, q.y, tol);
const STYLE = { colour: '#123456', width: 4, pencilWidth: 2, size: 24, dash: 'solid', cap: 'round', heads: { line: 'none', curve: 'none', arrow: 'end' }, fill: '#ffffff', filled: false };

test('the line types: four of them, a solid line has no pattern, the rest scale with the width', () => {
  assert.deepEqual(DASHES, ['solid', 'dash', 'dot', 'dashdot']);
  assert.deepEqual(CAPS, ['round', 'square']);
  assert.deepEqual(HEADS, ['none', 'start', 'end', 'both']);
  assert.deepEqual(dashPattern('solid', 4), []);
  assert.deepEqual(dashPattern('nonsense', 4), []);
  // Square ends: what is drawn is what is seen.
  assert.deepEqual(dashPattern('dash', 3, 'square'), [12, 6]);
  assert.deepEqual(dashPattern('dot', 3, 'square'), [3, 3]);
  assert.deepEqual(dashPattern('dashdot', 3, 'square'), [12, 6, 3, 6]);
  // Round ends reach half the width past each dash: the dash is drawn shorter by the width and the gap longer,
  // so a period is the same length either way.
  const round = dashPattern('dash', 3, 'round');
  assert.deepEqual(round, [9, 9]);
  assert.equal(round[0] + round[1], 18);
  // A round dot is a dash of almost nothing: the round ends make the dot.
  const dot = dashPattern('dot', 5, 'round');
  assert.ok(dot[0] > 0 && dot[0] < 0.1, String(dot));
  assert.equal(dot[0] + dot[1], 10.01);
  // A width under one is taken as one, so the pattern never vanishes.
  assert.deepEqual(dashPattern('dash', 0.2, 'square'), [4, 2]);
  assert.equal(canvasCap('square'), 'butt');
  assert.equal(canvasCap('round'), 'round');
  assert.equal(canvasCap(undefined), 'round');
});

test('a pencil stroke is smoothed a little: the ends stay, a zigzag is calmed, the pressure goes with it', () => {
  const zig = [{ x: 0, y: 0, p: 0.2 }, { x: 10, y: 10, p: 1 }, { x: 20, y: 0, p: 0.2 }, { x: 30, y: 10, p: 1 }, { x: 40, y: 0, p: 0.2 }];
  const smooth = smoothPoints(zig, 1);
  assert.equal(smooth.length, zig.length);
  assert.deepEqual(smooth[0], zig[0]);
  assert.deepEqual(smooth[smooth.length - 1], zig[zig.length - 1]);
  // The second point moves half way towards its neighbours' line: 10 to 5.
  assert.ok(nearPoint(smooth[1], { x: 10, y: 5 }));
  assert.ok(near(smooth[1].p, 0.6));
  // The zigzag between the inner points calms; a second pass smooths again.
  const swing = (pts) => Math.abs(pts[2].y - pts[1].y);
  assert.ok(swing(smooth) < swing(zig));
  assert.notDeepEqual(smoothPoints(zig, 2), smooth);
  // Two points, or none, are left as they are; the input is never changed.
  assert.deepEqual(smoothPoints([{ x: 1, y: 2 }, { x: 3, y: 4 }], 3), [{ x: 1, y: 2 }, { x: 3, y: 4 }]);
  assert.deepEqual(smoothPoints([], 2), []);
  assert.equal(zig[1].y, 10);
  // A straight line stays straight.
  const line = [0, 1, 2, 3].map((i) => ({ x: i * 5, y: i * 5 }));
  smoothPoints(line, 2).forEach((p) => assert.ok(near(p.x, p.y)));
});

test('a curve bent by a point passes through that point half way along', () => {
  const a = { x: 0, y: 0 };
  const b = { x: 100, y: 0 };
  const m = { x: 50, y: 40 };
  const c = controlThrough(a, b, m);
  assert.deepEqual(c, { x: 50, y: 80 });
  assert.deepEqual(curveMiddle(a, c, b), m);
  const pts = curvePoints(a, c, b, 24);
  assert.equal(pts.length, 25);
  assert.deepEqual(pts[0], a);
  assert.deepEqual(pts[24], b);
  assert.ok(nearPoint(pts[12], m));
  // Not bent: a straight line.
  curvePoints(a, { x: 50, y: 0 }, b, 4).forEach((p) => assert.equal(p.y, 0));
});

test('an arrow head points along the line, its tip at the end', () => {
  const [l, tip, r] = headPoints({ x: 0, y: 0 }, { x: 100, y: 0 }, 20);
  assert.deepEqual(tip, { x: 100, y: 0 });
  assert.ok(l.x < 100 && r.x < 100);
  assert.ok(near(l.y, -r.y));
  assert.ok(near(Math.hypot(100 - l.x, l.y), 20));
});

test('a box has eight handles round it and a turn handle above, all turned with the box', () => {
  assert.deepEqual(HANDLES, ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']);
  const list = boxHandles({ cx: 50, cy: 40, w: 100, h: 80, rot: 0 }, { stalk: 20 });
  assert.equal(list.length, 9);
  const at = Object.fromEntries(list.map((h) => [h.kind, { x: h.x, y: h.y }]));
  assert.deepEqual(at.nw, { x: 0, y: 0 });
  assert.deepEqual(at.n, { x: 50, y: 0 });
  assert.deepEqual(at.e, { x: 100, y: 40 });
  assert.deepEqual(at.se, { x: 100, y: 80 });
  assert.deepEqual(at.w, { x: 0, y: 40 });
  assert.deepEqual(at.rotate, { x: 50, y: -20 });
  // A quarter turn: the top edge's middle is now on the right.
  const turned = Object.fromEntries(boxHandles({ cx: 0, cy: 0, w: 100, h: 60, rot: 90 }, { stalk: 10 }).map((h) => [h.kind, h]));
  assert.ok(nearPoint(turned.n, { x: 30, y: 0 }));
  assert.ok(nearPoint(turned.rotate, { x: 40, y: 0 }));
  assert.ok(nearPoint(turned.e, { x: 0, y: 50 }));
  // Only some handles, when asked.
  assert.deepEqual(boxHandles({ cx: 0, cy: 0, w: 2, h: 2 }, { only: ['nw', 'se'] }).map((h) => h.kind), ['nw', 'se', 'rotate']);
});

test('a box sized from a handle: the opposite side stays, Shift keeps its shape, Alt sizes it from the middle', () => {
  const box = { cx: 50, cy: 40, w: 100, h: 80, rot: 0 };
  // The right edge dragged 20 to the right: wider, the left edge where it was.
  const e = resizeBox(box, 'e', { x: 100, y: 40 }, { x: 120, y: 45 });
  assert.deepEqual([e.w, e.h], [120, 80]);
  assert.equal(e.cx - e.w / 2, 0);
  assert.equal(e.cy, 40);
  // The top edge dragged up: taller, the bottom edge where it was.
  const n = resizeBox(box, 'n', { x: 50, y: 0 }, { x: 60, y: -20 });
  assert.deepEqual([n.w, n.h], [100, 100]);
  assert.equal(n.cy + n.h / 2, 80);
  // A corner: both ways, the opposite corner kept.
  const se = resizeBox(box, 'se', { x: 100, y: 80 }, { x: 110, y: 120 });
  assert.deepEqual([se.w, se.h], [110, 120]);
  assert.deepEqual([se.cx - se.w / 2, se.cy - se.h / 2], [0, 0]);
  // Shift on a corner: the shape kept, by the larger change.
  const keep = resizeBox(box, 'se', { x: 100, y: 80 }, { x: 110, y: 120 }, { keep: true });
  assert.ok(near(keep.w / keep.h, 100 / 80));
  assert.ok(near(keep.h, 120));
  assert.ok(near(keep.cx - keep.w / 2, 0) && near(keep.cy - keep.h / 2, 0));
  // Shift on an edge: the other side follows.
  const keepEdge = resizeBox(box, 'e', { x: 100, y: 40 }, { x: 150, y: 40 }, { keep: true });
  assert.ok(near(keepEdge.w, 150) && near(keepEdge.h, 120));
  // Alt: the middle stays and the box grows both ways.
  const mid = resizeBox(box, 'e', { x: 100, y: 40 }, { x: 110, y: 40 }, { centre: true });
  assert.deepEqual([mid.cx, mid.cy, mid.w, mid.h], [50, 40, 120, 80]);
  // Never smaller than the least size, even dragged past the far side.
  const tiny = resizeBox(box, 'e', { x: 100, y: 40 }, { x: -300, y: 40 }, { min: 4 });
  assert.equal(tiny.w, 4);
  // A turned box is sized along its own sides: its right edge dragged along its own width.
  const turned = { cx: 0, cy: 0, w: 100, h: 60, rot: 90 };
  const tr = resizeBox(turned, 'e', { x: 0, y: 50 }, { x: 0, y: 70 });
  assert.ok(near(tr.w, 120) && near(tr.h, 60));
  assert.ok(nearPoint({ x: tr.cx, y: tr.cy }, { x: 0, y: 10 }));
});

test('the upright box that holds a turned one', () => {
  const b = outerBox({ cx: 0, cy: 0, w: 100, h: 60, rot: 90 });
  assert.ok(near(b.w, 60) && near(b.h, 100) && near(b.x, -30) && near(b.y, -50));
  const d = outerBox({ cx: 0, cy: 0, w: 10, h: 10, rot: 45 });
  assert.ok(near(d.w, 10 * Math.SQRT2));
});

test('snapping: an edge or a middle near another object\'s, or the picture\'s, is pulled onto it', () => {
  const picture = { x: 0, y: 0, w: 400, h: 300 };
  const other = { x: 200, y: 100, w: 50, h: 50 };
  // A box whose left edge is 3 px past the picture's middle.
  const moving = { x: 203, y: 7, w: 30, h: 20 };
  const { xs, ys } = boxLines(moving);
  const snap = snapLines(xs, ys, [picture, other], 6);
  assert.equal(snap.dx, -3);
  assert.equal(snap.dy, 0, 'its top is 7 px from the top of the picture: too far to snap');
  assert.ok(snap.guides.some((g) => g.axis === 'x' && g.at === 200));
  // Too far: nothing moves, no guide.
  const far = snapLines([120], [130], [{ x: 0, y: 0, w: 10, h: 10 }], 5);
  assert.deepEqual(far, { dx: 0, dy: 0, guides: [] });
  // The nearer of two wins.
  assert.equal(snapLines([98], [], [{ x: 100, y: 0, w: 0, h: 0 }, { x: 97, y: 0, w: 0, h: 0 }], 5).dx, -1);
  // A handle snaps only the sides it drags.
  assert.deepEqual(handleLines({ x: 10, y: 20, w: 30, h: 40 }, 'se'), { xs: [40], ys: [60] });
  assert.deepEqual(handleLines({ x: 10, y: 20, w: 30, h: 40 }, 'n'), { xs: [], ys: [20] });
  assert.deepEqual(handleLines({ x: 10, y: 20, w: 30, h: 40 }, 'w'), { xs: [10], ys: [] });
});

test('arrow keys nudge a pixel, ten with Shift; other keys do not', () => {
  assert.deepEqual(nudgeOf('ArrowLeft'), { dx: -1, dy: 0 });
  assert.deepEqual(nudgeOf('ArrowDown', true), { dx: 0, dy: 10 });
  assert.deepEqual(nudgeOf('ArrowUp'), { dx: 0, dy: -1 });
  assert.deepEqual(nudgeOf('ArrowRight', true), { dx: 10, dy: 0 });
  assert.equal(nudgeOf('a'), null);
});

test('the mark under the pointer: near a line, on a box\'s edge or inside it when filled, inside a text', () => {
  assert.equal(toSegment({ x: 5, y: 3 }, { x: 0, y: 0 }, { x: 10, y: 0 }), 3);
  assert.equal(toSegment({ x: -4, y: 3 }, { x: 0, y: 0 }, { x: 10, y: 0 }), 5);
  const line = { shape: 'line', x1: 0, y1: 0, x2: 100, y2: 0, width: 4 };
  assert.ok(markHit(line, { x: 50, y: 7 }, 6));
  assert.ok(!markHit(line, { x: 50, y: 9 }, 6));
  const curve = { shape: 'curve', x1: 0, y1: 0, x2: 100, y2: 0, ctrl: { x: 50, y: 80 }, width: 2 };
  assert.ok(markHit(curve, { x: 50, y: 40 }, 3));
  assert.ok(!markHit(curve, { x: 50, y: 5 }, 3));
  assert.equal(markPath(curve).length, 25);
  const pen = { shape: 'pencil', points: [{ x: 0, y: 0 }, { x: 10, y: 10 }], width: 2 };
  assert.ok(markHit(pen, { x: 5, y: 5 }, 2));
  const rect = { shape: 'rect', x1: 10, y1: 10, x2: 110, y2: 60, width: 4 };
  assert.ok(markHit(rect, { x: 12, y: 30 }, 6));
  assert.ok(!markHit(rect, { x: 60, y: 35 }, 6), 'the hollow middle of an outline');
  assert.ok(markHit({ ...rect, fill: '#ff0000' }, { x: 60, y: 35 }, 6));
  const oval = { shape: 'ellipse', x1: 0, y1: 0, x2: 100, y2: 50, width: 2 };
  assert.ok(markHit(oval, { x: 100, y: 25 }, 4));
  assert.ok(!markHit(oval, { x: 50, y: 25 }, 4));
  assert.ok(markHit({ ...oval, fill: '#00ff00' }, { x: 50, y: 25 }, 4));
  const text = { shape: 'text', x1: 10, y1: 10, text: 'Hi', size: 20 };
  assert.ok(markHit(text, { x: 20, y: 20 }, 2, { x: 10, y: 10, width: 40, height: 25 }));
  assert.ok(!markHit(text, { x: 80, y: 20 }, 2, { x: 10, y: 10, width: 40, height: 25 }));
});

test('the Draw tools: Select and Pencil first; Line, Curve and Arrow carry heads', () => {
  assert.deepEqual(TOOLS.slice(0, 2), ['select', 'pencil']);
  for (const id of ['line', 'curve', 'rect', 'ellipse', 'arrow', 'text', 'picker', 'pen']) assert.ok(TOOLS.includes(id), id);
  assert.deepEqual([...HEAD_TOOLS].sort(), ['arrow', 'curve', 'line']);
});

test('a new mark takes the style chosen: line type, ends, heads by kind, fill only when asked, a thin pencil', () => {
  const p = { x: 5, y: 6 };
  const line = newMark('line', p, { ...STYLE, dash: 'dot', cap: 'square', heads: { line: 'both' } }, 1);
  assert.deepEqual(line, { id: 1, shape: 'line', x1: 5, y1: 6, x2: 5, y2: 6, colour: '#123456', width: 4, dash: 'dot', cap: 'square', heads: 'both' });
  assert.equal(newMark('arrow', p, { ...STYLE, heads: {} }, 1).heads, 'end');
  assert.equal(newMark('curve', p, { ...STYLE, heads: {} }, 1).heads, 'none');
  assert.equal(newMark('rect', p, STYLE, 1).fill, null);
  assert.equal(newMark('ellipse', p, { ...STYLE, filled: true, fill: '#abcdef' }, 1).fill, '#abcdef');
  assert.equal(newMark('line', p, { ...STYLE, filled: true }, 1).fill, undefined);
  const pencil = newMark('pencil', p, STYLE, 1);
  assert.equal(pencil.width, 2);
  assert.deepEqual(pencil.points, [p]);
  assert.equal(newMark('pen', p, STYLE, 1).width, 4);
  const text = newMark('text', p, { ...STYLE, font: 'Georgia', bold: false, italic: true }, 1);
  assert.deepEqual([text.font, text.bold, text.italic, text.size], ['Georgia', false, true, 24]);
});

test('a mark worth keeping: a drag, not a click; words, not a blank', () => {
  assert.ok(!markIsSomething(null));
  assert.ok(!markIsSomething({ shape: 'rect', x1: 0, y1: 0, x2: 1, y2: 1 }));
  assert.ok(markIsSomething({ shape: 'line', x1: 0, y1: 0, x2: 3, y2: 0 }));
  assert.ok(!markIsSomething({ shape: 'pencil', points: [{ x: 0, y: 0 }] }));
  assert.ok(markIsSomething({ shape: 'pencil', points: [{ x: 0, y: 0 }, { x: 1, y: 0 }] }));
  assert.ok(!markIsSomething({ shape: 'text', text: '  ' }));
  assert.ok(markIsSomething({ shape: 'text', text: 'a' }));
});

test('a line held with Shift keeps to the nearest eighth of a turn, its length kept', () => {
  const s = snapAngle({ x: 0, y: 0 }, { x: 100, y: 8 });
  assert.ok(nearPoint(s, { x: Math.hypot(100, 8), y: 0 }));
  const d = snapAngle({ x: 0, y: 0 }, { x: 50, y: 46 });
  assert.ok(near(d.x, d.y));
  assert.ok(near(Math.hypot(d.x, d.y), Math.hypot(50, 46)));
  const up = snapAngle({ x: 10, y: 10 }, { x: 12, y: -40 });
  assert.ok(near(up.x, 10));
});

test('a mark\'s box, moved, and fitted to a new box', () => {
  const curve = { shape: 'curve', x1: 0, y1: 0, x2: 100, y2: 0, ctrl: { x: 50, y: 80 } };
  // A bent curve's box reaches its middle, not its control point.
  assert.deepEqual(markBox(curve), { x: 0, y: 0, width: 100, height: 40 });
  const moved = movedMark(curve, 5, -5);
  assert.deepEqual([moved.x1, moved.y1, moved.x2, moved.y2, moved.ctrl.x, moved.ctrl.y], [5, -5, 105, -5, 55, 75]);
  const pen = { shape: 'pencil', points: [{ x: 0, y: 0, p: 0.5 }, { x: 10, y: 20, p: 1 }] };
  assert.deepEqual(markBox(pen), { x: 0, y: 0, width: 10, height: 20 });
  const fitted = fittedMark(pen, { x: 0, y: 0, width: 10, height: 20 }, { x: 100, y: 100, width: 20, height: 10 });
  assert.deepEqual(fitted.points, [{ x: 100, y: 100, p: 0.5 }, { x: 120, y: 110, p: 1 }]);
  assert.deepEqual(movedMark(pen, 1, 2).points[1], { x: 11, y: 22, p: 1 });
});

test('a mark\'s handles: eight round a box, an oval or a stroke; two ends on a line; and a bend on a curve', () => {
  assert.deepEqual(markHandles({ shape: 'rect', x1: 0, y1: 0, x2: 10, y2: 10 }).map((h) => h[0]), HANDLES);
  assert.equal(markHandles({ shape: 'pencil', points: [{ x: 0, y: 0 }, { x: 4, y: 4 }] }).length, 8);
  assert.deepEqual(markHandles({ shape: 'arrow', x1: 0, y1: 0, x2: 10, y2: 0 }).map((h) => h[0]), ['a', 'b']);
  assert.deepEqual(markHandles({ shape: 'line', x1: 0, y1: 0, x2: 10, y2: 0 }).map((h) => h[0]), ['a', 'b']);
  const curve = markHandles({ shape: 'curve', x1: 0, y1: 0, x2: 100, y2: 0, ctrl: { x: 50, y: 80 } });
  assert.deepEqual(curve.map((h) => h[0]), ['a', 'b', 'c']);
  assert.deepEqual(curve[2].slice(1), [50, 40]);
  assert.deepEqual(markHandles({ shape: 'text', x1: 0, y1: 0, text: 'a', size: 10 }), []);
});

test('dragging a handle: a corner sizes the box, Shift keeps its shape, Alt from the middle; ends and bend move', () => {
  const rect = { shape: 'rect', x1: 0, y1: 0, x2: 100, y2: 50 };
  assert.deepEqual(dragHandle(rect, 'se', 20, 10), { ...rect, x2: 120, y2: 60 });
  assert.deepEqual(dragHandle(rect, 'w', 10, 99), { ...rect, x1: 10 });
  const keep = dragHandle(rect, 'se', 100, 0, { keep: true });
  assert.deepEqual([keep.x1, keep.y1, keep.x2, keep.y2], [0, 0, 200, 100]);
  const mid = dragHandle(rect, 'e', 10, 0, { centre: true });
  assert.deepEqual([mid.x1, mid.x2], [-10, 110]);
  assert.deepEqual(dragHandle(rect, 'move', 3, 4), { ...rect, x1: 3, y1: 4, x2: 103, y2: 54 });
  const line = { shape: 'line', x1: 0, y1: 0, x2: 10, y2: 0 };
  assert.deepEqual(dragHandle(line, 'a', 1, 2), { ...line, x1: 1, y1: 2 });
  assert.deepEqual(dragHandle(line, 'b', 1, 2), { ...line, x2: 11, y2: 2 });
  // The bend dragged: the curve's middle follows the pointer.
  const curve = { shape: 'curve', x1: 0, y1: 0, x2: 100, y2: 0, ctrl: { x: 50, y: 0 } };
  const bent = dragHandle(curve, 'c', 0, 30);
  assert.deepEqual(curveMiddle({ x: 0, y: 0 }, bent.ctrl, { x: 100, y: 0 }), { x: 50, y: 30 });
  // A stroke is scaled with its box.
  const pen = { shape: 'pencil', points: [{ x: 0, y: 0 }, { x: 10, y: 10 }] };
  assert.deepEqual(dragHandle(pen, 'se', 10, 10).points, [{ x: 0, y: 0 }, { x: 20, y: 20 }]);
});

test('a pencil stroke is smoothed when it is finished; other marks are left alone', () => {
  const zig = { shape: 'pencil', points: [{ x: 0, y: 0 }, { x: 10, y: 10 }, { x: 20, y: 0 }, { x: 30, y: 10 }] };
  const done = finishedMark(zig);
  assert.equal(done.points.length, 4);
  assert.ok(done.points[1].y < 10);
  const pen = { shape: 'pen', points: zig.points };
  assert.equal(finishedMark(pen), pen);
  assert.equal(finishedMark(null), null);
});

test('a layer box in canvas pixels becomes the fractions a studio layer keeps, and back', () => {
  assert.ok(FREE_BOX_TYPES.has('shape') && FREE_BOX_TYPES.has('chart') && !FREE_BOX_TYPES.has('image'));
  assert.deepEqual(boxFractions({ cx: 200, cy: 100, w: 100, h: 50 }, 400, 200), { fx: 0.5, fy: 0.5, fw: 0.25, fh: 0.25 });
  // A box squeezed to nothing keeps a pixel, so it can be found and sized again.
  const thin = boxFractions({ cx: 10, cy: 10, w: 0, h: -5 }, 100, 100);
  assert.equal(thin.fw, 0.01);
  assert.equal(thin.fh, 0.01);
});

test('a layer moved near another snaps to its edge or middle, and lands where it was put when nothing is near', () => {
  const box = { cx: 50, cy: 50, w: 20, h: 20, rot: 0 };
  const targets = [{ x: 100, y: 500, w: 20, h: 20 }];
  // Moved 28 to the right its right edge is at 88; it snaps on to 100 only within the tolerance.
  const far = snapMove(box, 28, 0, targets, 6);
  assert.equal(far.dx, 28);
  assert.deepEqual(far.guides, []);
  const close = snapMove(box, 37, 0, targets, 6);
  assert.equal(close.dx, 40);
  assert.equal(close.dy, 0);
  assert.ok(close.guides.length >= 1);
});

test('a layer just inserted is placed: a click puts its middle there at its own size, a drag makes its box', () => {
  const size = { w: 100, h: 50 };
  // A click (it hardly moved): the size it came in, its middle where it was clicked.
  assert.deepEqual(placedBox({ x: 300, y: 200 }, { x: 301, y: 201 }, size), { cx: 300, cy: 200, w: 100, h: 50 });
  // A drag down and to the right: the box dragged out, from where the press began.
  assert.deepEqual(placedBox({ x: 10, y: 20 }, { x: 70, y: 100 }, size), { cx: 40, cy: 60, w: 60, h: 80 });
  // Dragged up and to the left, the box lies that way from the press.
  assert.deepEqual(placedBox({ x: 100, y: 100 }, { x: 40, y: 60 }, size), { cx: 70, cy: 80, w: 60, h: 40 });
  // Keeping its shape (a picture, an icon, or Shift): the drag decides the size, the shape stays two to one.
  const kept = placedBox({ x: 0, y: 0 }, { x: 60, y: 10 }, size, { keep: true });
  assert.deepEqual(kept, { cx: 30, cy: 15, w: 60, h: 30 });
  // Alt drags it out from its middle.
  assert.deepEqual(placedBox({ x: 50, y: 50 }, { x: 80, y: 60 }, size, { centre: true }), { cx: 50, cy: 50, w: 60, h: 20 });
  // A drag too thin keeps the smallest size.
  assert.equal(placedBox({ x: 0, y: 0 }, { x: 40, y: 1 }, size, { min: 8 }).h, 8);
});

test('a text box just inserted is placed before it is typed in: a drag sets its width and where its words start, a click where its middle goes', () => {
  // A text box 360 wide and 48 high on a 600 by 400 picture, as Insert, Text puts it.
  const size = { w: 360, h: 48 };
  const opts = { W: 600, H: 400, fw: 0.6 };
  // Dragged from (60, 40) to (300, 200): 240 wide, its words from the top of the drag, the size of the words unchanged.
  const dragged = placedTextBox(placedBox({ x: 60, y: 40 }, { x: 300, y: 200 }, size), size, opts);
  assert.deepEqual(dragged, { fx: 0.3, fy: +((40 + 24) / 400).toFixed(4), fw: 0.4 });
  assert.ok(!('sizeFrac' in dragged), 'the words keep their size');
  // A click: as wide as it came, its middle where it was clicked.
  assert.deepEqual(placedTextBox(placedBox({ x: 150, y: 300 }, { x: 151, y: 300 }, size), size, opts), { fx: 0.25, fy: 0.75, fw: 0.6 });
  // A drag wider than tall still sets the width: a text box is never held to its first shape.
  assert.equal(placedTextBox(placedBox({ x: 0, y: 100 }, { x: 540, y: 110 }, size, { min: 8 }), size, opts).fw, 0.9);
});

test('a text box dragged narrower than its words wraps them and still starts at the top of the drag', () => {
  const size = { w: 360, h: 48 };
  // At 240 wide the words take two lines: the box is 96 high, its middle 48 below the top of the drag.
  const asked = [];
  const heightAt = (fw) => { asked.push(fw); return fw < 0.6 ? 96 : 48; };
  const placed = placedTextBox(placedBox({ x: 60, y: 40 }, { x: 300, y: 200 }, size), size, { W: 600, H: 400, fw: 0.6, heightAt });
  assert.deepEqual(placed, { fx: 0.3, fy: +((40 + 48) / 400).toFixed(4), fw: 0.4 });
  assert.deepEqual(asked, [0.4], 'measured at the width it is dragged to');
  // A click keeps its width and its middle where it was clicked; nothing is measured.
  asked.length = 0;
  assert.deepEqual(placedTextBox(placedBox({ x: 150, y: 300 }, { x: 151, y: 300 }, size), size, { W: 600, H: 400, fw: 0.6, heightAt }), { fx: 0.25, fy: 0.75, fw: 0.6 });
  assert.deepEqual(asked, []);
  // No height to be had: the height it came in at, as before.
  assert.equal(placedTextBox(placedBox({ x: 60, y: 40 }, { x: 300, y: 200 }, size), size, { W: 600, H: 400, fw: 0.6, heightAt: () => undefined }).fy, +((40 + 24) / 400).toFixed(4));
});

test('a shape outline: on or off, its width in pixels and its line type, kept as parts of the canvas width', () => {
  assert.equal(outlineStroke({ on: false, px: 4 }, 1000), null);
  const solid = outlineStroke({ on: true, colour: '#ff0000', px: 5, dash: 'solid' }, 1000);
  assert.deepEqual(solid, { color: '#ff0000', width: 0.005, kind: 'solid' });
  const dashed = outlineStroke({ on: true, colour: '#000000', px: 4, dash: 'dash' }, 1000);
  assert.equal(dashed.kind, 'dash');
  assert.deepEqual(dashed.dash, [0.016, 0.008]);
  // Read back as the panel shows it.
  assert.deepEqual(shapeOutline(dashed, 1000), { on: true, colour: '#000000', px: 4, dash: 'dash' });
  assert.deepEqual(shapeOutline(null, 1000), { on: false, colour: '#111111', px: 4, dash: 'solid' });
  // An outline from elsewhere with dashes and no name reads as dashed.
  assert.equal(shapeOutline({ color: '#000', width: 0.01, dash: [0.02, 0.01] }, 1000).dash, 'dash');
});

test('zoom: a step in or out goes to the next level past the scale shown, held to a canvas the screen can paint', () => {
  assert.equal(zoomStep(0.37, 1), 0.5);
  assert.equal(zoomStep(0.5, 1), 0.75);
  assert.equal(zoomStep(1, -1), 0.75);
  assert.equal(zoomStep(0.37, -1), 0.25);
  assert.equal(zoomStep(16, 1), 16);
  assert.equal(zoomStep(0.1, -1), null);
  assert.ok(ZOOM_LEVELS.includes(1));
  // Fitted, the fit; zoomed, the zoom, unless the canvas would be too big to paint.
  assert.equal(viewScale(null, 0.4, 4000, 3000), 0.4);
  assert.equal(viewScale(2, 0.4, 400, 300), 2);
  assert.equal(viewScale(8, 0.4, 4000, 3000, 2), 8192 / 8000);
  // The point under the pointer stays under it: 100 picture pixels in, at twice, is 200 into the content.
  assert.deepEqual(scrollToKeep({ x: 100, y: 50 }, 2, { x: 24, y: 24 }, { x: 150, y: 60 }), { left: 74, top: 64 });
  assert.deepEqual(scrollToKeep({ x: 10, y: 10 }, 1, { x: 0, y: 0 }, { x: 300, y: 300 }), { left: 0, top: 0 });
});

test('skew by degrees: the box leans about its middle, across or down, and none leaves it as it was', () => {
  const b = { x: 0, y: 0, w: 100, h: 100 };
  const flat = skewCorners(b, 0, 0);
  assert.deepEqual(flat, [[0, 0], [100, 0], [100, 100], [0, 100]]);
  // 45 degrees across: the top slides right by half the height, the bottom left by as much.
  const across = skewCorners(b, 45, 0);
  assert.ok(nearPoint({ x: across[0][0], y: across[0][1] }, { x: 50, y: 0 }));
  assert.ok(nearPoint({ x: across[3][0], y: across[3][1] }, { x: -50, y: 100 }));
  // 45 degrees down: the right side drops, the left rises.
  const down = skewCorners(b, 0, 45);
  assert.ok(nearPoint({ x: down[1][0], y: down[1][1] }, { x: 100, y: 50 }));
  assert.ok(nearPoint({ x: down[0][0], y: down[0][1] }, { x: 0, y: -50 }));
  // Held to 80 degrees, so it never runs away to the edge of the world.
  const most = skewCorners(b, 89, 0);
  assert.ok(Math.abs(most[0][0]) < 300);
  // Turned with the layer: a quarter turn of a skewed box keeps its middle.
  const turned = skewCorners(b, 20, 0, 90);
  const mx = turned.reduce((s, p) => s + p[0], 0) / 4;
  const my = turned.reduce((s, p) => s + p[1], 0) / 4;
  assert.ok(near(mx, 50) && near(my, 50));
});
