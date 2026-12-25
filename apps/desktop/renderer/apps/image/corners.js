// The corners of a chosen shape, moved one by one on the picture (S91): a
// corner is dragged, a press on a side adds one there, Delete takes the chosen
// one away, and Esc or Enter finishes. A ready-made shape with straight sides
// (a triangle, a star, an arrow) becomes a drawn polygon with the first change.
// The geometry is the painter's own, in @rutba/studio/shape-path.

import React, { useEffect, useRef, useState } from 'react';
import { t } from '@rutba/office-ui';
import { keptTo45, canvasRings } from '@rutba/studio/freeform';
import { addCorner, moveCorner, nearestSide, removeCorner, withCorners } from '@rutba/studio/shape-path';
import { nudgeOf } from './geometry.js';

/** How near, in screen pixels, a press takes a corner, or adds one to a side. */
const NEAR = 9;
const NEAR_SIDE = 6;
/** With more corners than this only the pointer reaches them: a button for each would slow the window. */
const MOST_BUTTONS = 300;

export function CornerStage({ patch, size, onChange, onDone }) {
  const ref = useRef(null);
  const [width, setWidth] = useState(0);
  const [chosen, setChosen] = useState([0, 0]);
  const [side, setSide] = useState(null);
  const nudged = useRef({ at: 0, key: '' });
  const shape = withCorners(patch, size);
  // What the handlers read: two events can come before the page is drawn again.
  const now = useRef({});
  now.current = { shape, chosen, onChange, onDone };

  useEffect(() => {
    const el = ref.current;
    if (!el) return undefined;
    const measure = () => setWidth(el.clientWidth);
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  const focusCorner = ([r, i]) => {
    setChosen([r, i]);
    requestAnimationFrame(() => (ref.current?.querySelector(`[data-corner="${r}-${i}"]`) || ref.current)?.focus({ preventScroll: true }));
  };
  const put = (change, key) => {
    if (!change) return false;
    now.current.shape = { ...now.current.shape, ...change };
    now.current.onChange(change, key);
    return true;
  };

  useEffect(() => {
    const onKey = (e) => {
      const el = e.target;
      if (el !== document.body && !el.closest?.('.im-corner-stage, [data-role="edit-corners"]')) return;
      if (e.ctrlKey || e.metaKey || e.altKey) return;
      const { shape: s, chosen: at } = now.current;
      const ring = s && canvasRings(s, size)[at[0]];
      if (!ring) return;
      const i = Math.min(at[1], ring.length - 1);
      const nudge = nudgeOf(e.key, e.shiftKey);
      const onButton = Boolean(el.closest?.('[data-role="edit-corners"]'));
      if (e.key === 'Escape' || (e.key === 'Enter' && !onButton)) now.current.onDone();
      else if (e.key === 'Delete' || e.key === 'Backspace') {
        if (put(removeCorner(s, size, [at[0], i]), `corner-delete:${Date.now()}`)) focusCorner([at[0], Math.min(i, ring.length - 2)]);
      } else if (e.key === 'Insert') {
        const b = ring[(i + 1) % ring.length];
        const last = s.open && i === ring.length - 1;
        if (!last && put(addCorner(s, size, [at[0], i], [(ring[i][0] + b[0]) / 2, (ring[i][1] + b[1]) / 2]), `corner-add:${Date.now()}`)) focusCorner([at[0], i + 1]);
      } else if (nudge) {
        const t0 = Date.now();
        // A run of presses close together is one undo step.
        if (t0 - nudged.current.at > 700) nudged.current.key = `corner-nudge:${t0}`;
        nudged.current.at = t0;
        put(moveCorner(s, size, [at[0], i], [ring[i][0] + nudge.dx, ring[i][1] + nudge.dy]), nudged.current.key);
      } else return;
      e.preventDefault();
      e.stopPropagation();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [size.width, size.height]); // eslint-disable-line react-hooks/exhaustive-deps

  const scaleNow = () => ref.current.getBoundingClientRect().width / size.width;
  const toCanvas = (e) => {
    const r = ref.current.getBoundingClientRect();
    return [(e.clientX - r.left) / scaleNow(), (e.clientY - r.top) / scaleNow()];
  };
  const cornerAt = (p) => {
    let best = null;
    canvasRings(now.current.shape, size).forEach((ring, r) => ring.forEach((q, i) => {
      const d = Math.hypot(p[0] - q[0], p[1] - q[1]) * scaleNow();
      if (NEAR >= d && (!best || best.d > d)) best = { at: [r, i], d };
    }));
    return best?.at || null;
  };

  const down = (e) => {
    if (e.button !== 0 || !now.current.shape) return;
    e.preventDefault();
    const at = toCanvas(e);
    const key = `corner:${Date.now()}`;
    let start = now.current.shape;
    let corner = cornerAt(at);
    let begun = false;
    if (!corner) {
      const on = nearestSide(start, size, at, NEAR_SIDE / scaleNow());
      if (!on) { onDone(); return; }
      // The corner added and the drag that carries it on are one step to undo.
      if (!put(addCorner(start, size, on.at, on.point), key)) return;
      start = now.current.shape;
      corner = [on.at[0], on.at[1] + 1];
      setSide(null);
    }
    focusCorner(corner);
    const from = canvasRings(start, size)[corner[0]][corner[1]];
    const move = (ev) => {
      const p = toCanvas(ev);
      const dx = p[0] - at[0];
      const dy = p[1] - at[1];
      if (!begun && 3 > Math.hypot(dx, dy) * scaleNow()) return;
      begun = true;
      const to = [from[0] + dx, from[1] + dy];
      put(moveCorner(start, size, corner, ev.shiftKey ? keptTo45(from, to) : to), key);
    };
    const up = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      window.removeEventListener('pointercancel', up);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
    window.addEventListener('pointercancel', up);
  };

  const hover = (e) => {
    if (e.buttons || !now.current.shape) { setSide(null); return; }
    const p = toCanvas(e);
    setSide(cornerAt(p) ? null : nearestSide(now.current.shape, size, p, NEAR_SIDE / scaleNow())?.point || null);
  };

  if (!shape) return null;
  const k = width ? width / size.width : 1;
  const rings = canvasRings(shape, size);
  const total = rings.reduce((n, r) => n + r.length, 0);
  const outline = rings.map((ring) => `M${ring.map((p) => `${p[0] * k} ${p[1] * k}`).join('L')}${shape.open ? '' : 'Z'}`).join('');
  const isChosen = (r, i) => r === chosen[0] && i === Math.min(chosen[1], rings[r].length - 1);
  let n = 0;
  return (
    <div
      ref={ref}
      className={`im-tool-stage im-corner-stage${side ? ' on-side' : ''}`}
      data-corners={total}
      tabIndex={-1}
      role="group"
      aria-label={t('image.corners.edit-corners')}
      onPointerDown={down}
      onPointerMove={hover}
      onPointerLeave={() => setSide(null)}
    >
      <svg className="im-tool-guides" width="100%" height="100%">
        <path className="im-corner-outline" d={outline} />
        {total > MOST_BUTTONS ? rings.map((ring, r) => ring.map((p, i) => <circle key={`${r}-${i}`} className={isChosen(r, i) ? 'chosen' : undefined} cx={p[0] * k} cy={p[1] * k} r={3} />)) : null}
        {side ? <circle className="im-corner-new" data-role="new-corner" cx={side[0] * k} cy={side[1] * k} r={4} /> : null}
      </svg>
      {total > MOST_BUTTONS ? null : rings.map((ring, r) => ring.map((p, i) => {
        n += 1;
        return (
          <button
            key={`${r}-${i}`}
            type="button"
            className="im-corner"
            data-corner={`${r}-${i}`}
            aria-label={t('image.corners.corner-of', { n, total })}
            aria-current={isChosen(r, i) ? 'true' : undefined}
            style={{ left: p[0] * k, top: p[1] * k }}
            onFocus={() => setChosen([r, i])}
          />
        );
      }))}
    </div>
  );
}

export const CORNER_CSS = `
.im-corner-stage { cursor: default; }
.im-corner-stage.on-side { cursor: copy; }
.im-corner-stage:focus { outline: none; }
.im-corner-outline { fill: none; stroke: var(--accent); stroke-width: 1.5; filter: drop-shadow(0 0 1px #fff); }
.im-corner-stage circle { fill: #fff; stroke: var(--accent); stroke-width: 1.5; }
.im-corner-stage circle.chosen { fill: var(--accent); }
.im-corner-stage .im-corner-new { fill: var(--accent); stroke: #fff; }
.im-corner { position: absolute; width: 11px; height: 11px; margin: -5.5px 0 0 -5.5px; padding: 0; background: #fff; border: 1.5px solid var(--accent); border-radius: 50%; box-shadow: var(--shadow-1); pointer-events: none; }
.im-corner[aria-current] { background: var(--accent); border-color: #fff; }
.im-corner:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
`;
