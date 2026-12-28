// The layers on the canvas (I8): a click picks the layer under the pointer
// (the top one that shows and is not locked), a drag moves it, a corner
// handle resizes it from the opposite corner, and the round handle above it
// turns it (Shift in steps of 15 degrees). Measured on the preview's own plan
// with the engine's tools (layerBounds, layerHandles, resizePatch), so the
// handles sit where the engine paints.
//
// A shape, a chart or an adjustment's region is drawn in a box of its own
// width and height: it has eight handles, sized freely from any of them, and
// Shift keeps its shape. A picture, a text, word art or an icon keeps its
// shape on its four corners. Alt sizes from the middle. A move or a size
// snaps to the other layers' edges and middles and to the canvas's, with a
// guide where it snaps, unless snapping is turned off (or Ctrl is held); the
// arrow keys nudge the chosen layers a pixel at a time (ten with Shift).
//
// A layer just inserted is placed by the next press on the picture: dragged
// out to its place and size, or put where a plain click lands at the size it
// came in. Esc, or a press on the layer itself, leaves it in the middle. A
// text box is placed the same way, its width dragged out, and is then typed
// in (S26).

import React, { useEffect, useRef, useState } from 'react';
import { boxHandles, resizeBox, outerBox, snapLines, snapMove, handleLines, boxFractions, nudgeOf, placedBox, placedTextBox, FREE_BOX_TYPES } from './geometry.js';
import { t } from '@rutba/office-ui';
import { layerBounds, layerHandles, scaleFromDrag, resizePatch, wordArtResize, unleanPoint } from '@rutba/studio/host';
import { resizeCentred, rotationAt } from '@rutba/studio/layers';
import { keepTurnedCorner } from '../../turned-corner.js';

const measure = () => document.createElement('canvas').getContext('2d');

/**
 * Whether a picture layer shows anything at (px, py), its upright plan
 * pixels: a layer painted on, or a picture with see-through parts, is
 * picked where it has paint, as Photoshop's Move picks, not wherever its
 * box reaches. A layer drawn some other way (cropped, warped, filling the
 * frame) answers by its box.
 */
let probe = null;
function showsAt(layer, b, px, py) {
  const img = layer.type === 'image' ? layer.src?.img : null;
  if (!img || layer.crop || (Number(layer.zoom) || 1) > 1 || layer.corners || layer.fit || !b.w || !b.h) return true;
  const iw = layer.src.width || img.naturalWidth || img.width;
  const ih = layer.src.height || img.naturalHeight || img.height;
  if (!iw || !ih) return true;
  try {
    probe = probe || Object.assign(document.createElement('canvas'), { width: 1, height: 1 });
    const g = probe.getContext('2d', { willReadFrequently: true });
    g.clearRect(0, 0, 1, 1);
    const sx = Math.min(iw - 1, Math.max(0, Math.floor(((px - b.x) / b.w) * iw)));
    const sy = Math.min(ih - 1, Math.max(0, Math.floor(((py - b.y) / b.h) * ih)));
    g.drawImage(img, sx, sy, 1, 1, 0, 0, 1, 1);
    return g.getImageData(0, 0, 1, 1).data[3] > 8;
  } catch {
    return true; // a picture that cannot be read back answers by its box
  }
}

/**
 * The topmost layer under (x, y) in plan pixels that shows and can be
 * picked. A layer that fills the frame by itself (a cover photo or clip)
 * is picked only where nothing else is, so a click on a layer above or
 * below it is not taken by it.
 */
export function layerAt(plan, x, y, isLocked) {
  const ctx = measure();
  const ordered = [...plan.layers].sort((a, b) => (b.z || 0) - (a.z || 0));
  let cover = null;
  for (const layer of ordered) {
    if (layer.visible === false || isLocked(layer.id)) continue;
    if (layer.type === 'adjust' && layer.fw == null && layer.fh == null) continue;
    const b = layerBounds(ctx, plan, layer);
    if (!b) continue;
    let px = x;
    let py = y;
    if (layer.rot) {
      const cx = b.x + b.w / 2;
      const cy = b.y + b.h / 2;
      const a = (-layer.rot * Math.PI) / 180;
      px = cx + (x - cx) * Math.cos(a) - (y - cy) * Math.sin(a);
      py = cy + (x - cx) * Math.sin(a) + (y - cy) * Math.cos(a);
    }
    // A leaned shape (Skew, S26) is found where it is drawn.
    ({ x: px, y: py } = unleanPoint(layer, b, px, py));
    if (!(px >= b.x && px <= b.x + b.w && py >= b.y && py <= b.y + b.h)) continue;
    if ((layer.type === 'photo' || layer.type === 'video') && !layer.fw) { cover = cover || layer; continue; }
    if (!showsAt(layer, b, px, py)) continue;
    return layer;
  }
  return cover;
}

/** The patch a corner drag by `k` writes for a layer of any kind, before any turn is allowed for. */
function resizedUpright(plan, layer, start, kind, k) {
  if (layer.type === 'wordart') return { ...wordArtResize(layer, k) };
  if (layer.type === 'text' || layer.type === 'image' || layer.type === 'qr') return resizePatch(measure(), plan, layer, kind, k, { free: true });
  return resizeCentred({ width: plan.W, height: plan.H }, layer, start, kind, k);
}

/**
 * The patch a corner drag by `k` writes. A turned layer is scaled from the
 * corner opposite the grip where that corner stands on the canvas, turned,
 * as an upright one is: the engine's patch holds it in the upright box, so
 * the layer is then moved by however far its turned corner went.
 */
function resized(plan, layer, start, kind, k) {
  return keepTurnedCorner(plan, layer, start, kind, resizedUpright(plan, layer, start, kind, k));
}

/**
 * The patch a corner drag by `k` writes with Alt held: the layer scaled about
 * its middle, which stays where it was. A picture is placed by its top-left
 * corner, a box layer by its middle; a text and word art scale as they do
 * from a corner.
 */
function resizedFromMiddle(plan, layer, b, kind, k) {
  const cx = b.x + b.w / 2;
  const cy = b.y + b.h / 2;
  if (layer.type === 'image' || layer.type === 'qr') {
    const patch = resizePatch(measure(), plan, layer, kind, k, { free: true });
    if (!patch || patch.fw == null) return patch;
    const was = layer.fw ?? (layer.w ? layer.w / plan.W : patch.fw);
    const s = was ? patch.fw / was : 1;
    return { ...patch, fx: +((cx - (b.w * s) / 2) / plan.W).toFixed(4), fy: +((cy - (b.h * s) / 2) / plan.H).toFixed(4) };
  }
  if (layer.type === 'text' || layer.type === 'wordart') return resized(plan, layer, b, kind, k);
  const patch = resizeCentred({ width: plan.W, height: plan.H }, layer, b, kind, k);
  return { ...patch, fx: layer.fx ?? +(cx / plan.W).toFixed(4), fy: layer.fy ?? +(cy / plan.H).toFixed(4) };
}

/** The patch that makes a layer `k` times its size, about its middle: what the Width and Height boxes write for a layer that keeps its shape. */
export function scaledAboutMiddle(plan, layer, b, k) {
  const { id, ...rest } = resizedFromMiddle(plan, layer, b, 'se', k) || {};
  return rest;
}

const EDGES = ['n', 'e', 's', 'w'];
const isEdge = (kind) => EDGES.includes(kind);

export function LayerStage({ plan, cssPerPx, doc, selected, onSelect, isLocked, onBegin, onLive, onOpenText, snap = true, placing = null, onPlaced, onPlacedDone }) {
  const ref = useRef(null);
  const [guides, setGuides] = useState([]);
  const nudged = useRef(0);
  const ctx = measure();
  const primary = selected[selected.length - 1] || null;
  const primaryLayer = primary ? plan?.layers.find((l) => l.id === primary) : null;
  // An adjustment over the whole canvas has nowhere to be moved to: no handles, no box.
  const whole = (l) => l && l.type === 'adjust' && l.fw == null && l.fh == null;
  // A picture on corners of its own (free transform) is reshaped by the Free Transform tool, not these handles.
  const onCorners = Boolean(primary && doc.patches.find((p) => p.id === primary)?.corners);
  const engineHandles = primaryLayer && !isLocked(primary) && primaryLayer.visible !== false && !whole(primaryLayer) && !onCorners ? layerHandles(ctx, plan, primaryLayer) : null;
  // A box layer has a handle on each side too, turned with it.
  const free = Boolean(primaryLayer && FREE_BOX_TYPES.has(primaryLayer.type));
  const handles = engineHandles && free ? {
    ...engineHandles,
    handles: [
      ...engineHandles.handles,
      ...boxHandles({ cx: engineHandles.center.x, cy: engineHandles.center.y, w: engineHandles.bounds.w, h: engineHandles.bounds.h, rot: primaryLayer.rot || 0 }, { only: EDGES })
        .filter((h) => h.kind !== 'rotate'),
    ],
  } : engineHandles;

  /** What a move or a size snaps to: the canvas, and every other layer that shows, as upright boxes. */
  const snapTargets = (skip) => {
    const list = [{ x: 0, y: 0, w: plan.W, h: plan.H }];
    for (const l of plan.layers) {
      if (skip.includes(l.id) || l.visible === false || whole(l)) continue;
      const b = layerBounds(ctx, plan, l);
      if (!b || !b.w || !b.h) continue;
      list.push(l.rot ? outerBox({ cx: b.x + b.w / 2, cy: b.y + b.h / 2, w: b.w, h: b.h, rot: l.rot }) : b);
    }
    return list;
  };

  // Esc leaves a layer being placed where it is (and a text box is then typed in).
  useEffect(() => {
    if (!placing) return undefined;
    const key = (e) => { if (e.key === 'Escape') { e.preventDefault(); onPlaced?.(); onPlacedDone?.(placing); } };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, [placing, onPlaced, onPlacedDone]);

  // The arrow keys nudge the chosen layers; a run of presses close together is one undo step.
  useEffect(() => {
    if (!plan || !selected.length) return undefined;
    const key = (e) => {
      const el = e.target;
      if (e.defaultPrevented || (el && (/^(INPUT|TEXTAREA|SELECT|BUTTON)$/.test(el.tagName) || el.isContentEditable))) return;
      const n = nudgeOf(e.key, e.shiftKey);
      if (!n) return;
      const ids = selected.filter((id) => !isLocked(id) && doc.patches.some((p) => p.id === id));
      if (!ids.length) return;
      e.preventDefault();
      const now = Date.now();
      if (now - nudged.current > 700) onBegin('nudge');
      nudged.current = now;
      // A pixel of the canvas, not of the screen the stage is measured at.
      const W = doc.size?.width || plan.W;
      const H = doc.size?.height || plan.H;
      for (const id of ids) {
        const p = doc.patches.find((x) => x.id === id);
        const l = plan.layers.find((x) => x.id === id);
        onLive(id, {
          fx: +((p.fx ?? l?.fx ?? 0.5) + n.dx / W).toFixed(5),
          fy: +((p.fy ?? l?.fy ?? 0.5) + n.dy / H).toFixed(5),
        });
      }
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, [plan, doc, selected, isLocked, onBegin, onLive]);

  const toPlan = (e) => {
    const r = ref.current.getBoundingClientRect();
    return { x: (e.clientX - r.left) / cssPerPx, y: (e.clientY - r.top) / cssPerPx };
  };

  /**
   * The press that places a layer just inserted: a drag makes its box, a
   * click puts its middle there. A press on its handles or on the layer
   * itself is an ordinary one, and ends the placing as any press does; on
   * a text box it leaves the box where it is to be typed in.
   */
  const place = (e, at) => {
    const id = placing;
    onPlaced?.();
    const layer = plan.layers.find((l) => l.id === id);
    const patch = doc.patches.find((p) => p.id === id);
    const b = layer ? layerBounds(ctx, plan, layer) : null;
    if (!layer || !patch || !b || !b.w || !b.h) return false;
    const tol = 9 / cssPerPx;
    const words = layer.type === 'textblock';
    const self = (handles && primary === id && handles.handles.some((h) => tol >= Math.hypot(at.x - h.x, at.y - h.y)))
      || layerAt(plan, at.x, at.y, isLocked)?.id === id;
    if (self && words) { onPlacedDone?.(id); return true; }
    if (self) return false;
    const freeBox = FREE_BOX_TYPES.has(layer.type) || words;
    const size = { w: b.w, h: b.h };
    const middle = { x: b.x + b.w / 2, y: b.y + b.h / 2 };
    onBegin('place');
    if (!selected.includes(id) || selected.length !== 1) onSelect([id]);
    const apply = (now, ev) => {
      const box = placedBox(at, now, size, { keep: !freeBox || ev.shiftKey, centre: ev.altKey, click: 4 / cssPerPx, min: 8 / cssPerPx });
      let change;
      if (words) change = placedTextBox(box, size, { W: plan.W, H: plan.H, fw: patch.fw ?? layer.fw, heightAt: (fw) => layerBounds(ctx, plan, { ...layer, fw })?.h });
      else if (freeBox) change = boxFractions(box, plan.W, plan.H);
      else {
        const k = box.w / b.w;
        const scaled = Math.abs(k - 1) > 1e-3 ? scaledAboutMiddle(plan, layer, b, k) : {};
        const fx = scaled.fx ?? patch.fx ?? layer.fx ?? 0.5;
        const fy = scaled.fy ?? patch.fy ?? layer.fy ?? 0.5;
        change = { ...scaled, fx: +(fx + (box.cx - middle.x) / plan.W).toFixed(4), fy: +(fy + (box.cy - middle.y) / plan.H).toFixed(4) };
      }
      onLive(id, change);
    };
    const move = (ev) => apply(toPlan(ev), ev);
    const up = (ev) => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      apply(toPlan(ev), ev);
      onPlacedDone?.(id);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    return true;
  };

  const begin = (e) => {
    if (e.button !== 0 || !plan) return;
    e.preventDefault();
    const at = toPlan(e);
    if (placing && place(e, at)) return;
    let mode = null;
    let layer = null;
    let hit = null;
    if (handles) {
      const tol = 9 / cssPerPx;
      hit = handles.handles.find((h) => tol >= Math.hypot(at.x - h.x, at.y - h.y)) || null;
      if (hit) {
        layer = primaryLayer;
        mode = hit.kind === 'rotate' ? 'rotate' : (free || isEdge(hit.kind)) ? 'box' : 'resize';
        if (mode === 'rotate' && layer.type === 'adjust') mode = null;
        hit = { ...hit, center: handles.center, bounds: handles.bounds };
      }
    }
    if (!mode) {
      layer = layerAt(plan, at.x, at.y, isLocked);
      if (!layer) {
        if (!e.shiftKey) onSelect([]);
        return;
      }
      if (e.shiftKey || e.ctrlKey) {
        onSelect(selected.includes(layer.id) ? selected.filter((x) => x !== layer.id) : [...selected, layer.id]);
        return;
      }
      if (!selected.includes(layer.id)) onSelect([layer.id]);
      mode = 'move';
    }
    if (e.detail === 2 && mode === 'move' && (/^(text|textblock|wordart)$/.test(layer.type) || layer.rings)) {
      onOpenText?.(layer.id);
      return;
    }
    const patch = doc.patches.find((p) => p.id === layer.id);
    if (!patch) return;
    const start = { at, patch, layer, plan, bounds: layerBounds(ctx, plan, layer) };
    const targets = snap ? snapTargets(mode === 'move' ? [...new Set([...selected, layer.id])] : [layer.id]) : [];
    const tol = 6 / cssPerPx;
    let begun = false;
    const move = (ev) => {
      const now = toPlan(ev);
      if (!begun) {
        if (Math.hypot(now.x - at.x, now.y - at.y) * cssPerPx < 3) return;
        begun = true;
        onBegin(mode === 'move' ? 'move' : mode === 'rotate' ? 'rotate' : 'resize');
      }
      let change;
      let lines = [];
      const b = start.bounds;
      const box = b ? { cx: b.x + b.w / 2, cy: b.y + b.h / 2, w: b.w, h: b.h, rot: start.layer.rot || 0 } : null;
      if (mode === 'move') {
        let mx = now.x - at.x;
        let my = now.y - at.y;
        if (snap && box && !ev.ctrlKey) {
          const s = snapMove(box, mx, my, targets, tol);
          mx = s.dx;
          my = s.dy;
          lines = s.guides;
        }
        change = { fx: +((start.patch.fx ?? start.layer.fx ?? 0.5) + mx / plan.W).toFixed(4), fy: +((start.patch.fy ?? start.layer.fy ?? 0.5) + my / plan.H).toFixed(4) };
      } else if (mode === 'box' && box) {
        // Any handle of a box layer, or a side of any layer: Shift keeps the shape, Alt sizes from the middle.
        const opts = { keep: ev.shiftKey, centre: ev.altKey, min: 2 };
        let next = resizeBox(box, hit.kind, at, now, opts);
        if (snap && !box.rot && !ev.ctrlKey) {
          const { xs, ys } = handleLines({ x: next.cx - next.w / 2, y: next.cy - next.h / 2, w: next.w, h: next.h }, hit.kind);
          const s = snapLines(xs, ys, targets, tol);
          if (s.dx || s.dy) next = resizeBox(box, hit.kind, at, { x: now.x + s.dx, y: now.y + s.dy }, opts);
          lines = s.guides;
        }
        if (FREE_BOX_TYPES.has(start.layer.type)) change = boxFractions(next, plan.W, plan.H);
        else {
          // A side of a layer that keeps its shape: scaled by how far that side went.
          const k = Math.max(0.05, hit.kind === 'n' || hit.kind === 's' ? next.h / box.h : next.w / box.w);
          const corner = { n: 'ne', e: 'se', s: 'se', w: 'sw' }[hit.kind] || hit.kind;
          const { id, ...rest } = (ev.altKey ? resizedFromMiddle(start.plan, start.layer, b, corner, k) : resized(start.plan, start.layer, b, corner, k)) || {};
          change = rest;
        }
      } else if (mode === 'resize') {
        const k = scaleFromDrag(hit, at, now);
        const { id, ...rest } = (ev.altKey && b ? resizedFromMiddle(start.plan, start.layer, b, hit.kind, k) : resized(start.plan, start.layer, start.bounds, hit.kind, k)) || {};
        change = rest;
      } else {
        change = { rot: rotationAt(hit.center, now, { snap: ev.shiftKey }) };
      }
      setGuides(lines);
      onLive(layer.id, change);
    };
    const up = () => {
      setGuides([]);
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  const boxes = plan ? selected.map((id) => {
    const layer = plan.layers.find((l) => l.id === id);
    const b = layer && layer.visible !== false && !whole(layer) ? layerBounds(ctx, plan, layer) : null;
    return b ? { id, b, rot: layer.rot || 0, locked: isLocked(id) } : null;
  }).filter(Boolean) : [];

  return (
    <div className={`im-stage-layers${placing ? ' placing' : ''}`} ref={ref} onMouseDown={begin} data-selected={selected.join(',')} data-placing={placing || undefined}>
      {placing ? <div className="im-place-hint" role="status">{t('image.stage.drag-picture-put')}</div> : null}
      {boxes.map(({ id, b, rot, locked }) => (
        <div
          key={id}
          className={`im-sel${locked ? ' locked' : ''}`}
          data-sel={id}
          style={{
            left: b.x * cssPerPx,
            top: b.y * cssPerPx,
            width: b.w * cssPerPx,
            height: b.h * cssPerPx,
            transform: rot ? `rotate(${rot}deg)` : undefined,
          }}
        />
      ))}
      {handles ? (
        <>
          {handles.handles.some((h) => h.kind === 'rotate') ? (
            <svg className="im-sel-stalk" style={{ left: 0, top: 0 }} width="100%" height="100%">
              {(() => {
                const r = handles.handles.find((h) => h.kind === 'rotate');
                const cx = handles.center.x;
                const cy = handles.center.y;
                const rot = ((primaryLayer.rot || 0) * Math.PI) / 180;
                // The top edge's middle, turned with the layer.
                const hx = cx + (handles.bounds.h / 2) * Math.sin(rot);
                const hy = cy - (handles.bounds.h / 2) * Math.cos(rot);
                return <line x1={hx * cssPerPx} y1={hy * cssPerPx} x2={r.x * cssPerPx} y2={r.y * cssPerPx} />;
              })()}
            </svg>
          ) : null}
          {handles.handles.map((h) => (
            <span key={h.kind} className={`im-grip g-${h.kind}`} data-grip={h.kind} style={{ left: h.x * cssPerPx, top: h.y * cssPerPx }} />
          ))}
        </>
      ) : null}
      {guides.map((g) => (
        <span
          key={`${g.axis}-${g.at}`}
          className={`im-guide ${g.axis}`}
          data-guide={g.axis}
          style={g.axis === 'x' ? { left: g.at * cssPerPx } : { top: g.at * cssPerPx }}
        />
      ))}
    </div>
  );
}

export const STAGE_CSS = `
.im-stage-layers { position: absolute; inset: 0; cursor: default; line-height: normal; }
.im-sel { position: absolute; box-sizing: border-box; border: 1.5px solid var(--accent); outline: 1px solid rgba(255,255,255,0.75); outline-offset: -3px; pointer-events: none; transform-origin: 50% 50%; }
.im-sel.locked { border-style: dashed; border-color: var(--ink-3); }
.im-sel-stalk { position: absolute; pointer-events: none; overflow: visible; }
.im-sel-stalk line { stroke: var(--accent); stroke-width: 1.5; }
.im-grip { position: absolute; width: 11px; height: 11px; margin: -6px 0 0 -6px; background: #fff; border: 1.5px solid var(--accent); border-radius: 2px; box-shadow: var(--shadow-1); pointer-events: none; box-sizing: border-box; }
.im-grip.g-rotate { border-radius: 50%; width: 13px; height: 13px; margin: -7px 0 0 -7px; background: var(--accent); border-color: #fff; }
.im-grip.g-n, .im-grip.g-s, .im-grip.g-e, .im-grip.g-w { width: 9px; height: 9px; margin: -5px 0 0 -5px; }
.im-guide { position: absolute; pointer-events: none; background: #e0399a; }
.im-stage-layers.placing { cursor: crosshair; }
.im-place-hint { position: absolute; top: 8px; left: 50%; transform: translateX(-50%); max-width: 80%; padding: 4px 10px; border-radius: var(--r-2); background: var(--surface); color: var(--ink-2); border: 1px solid var(--line); box-shadow: var(--shadow-1); font-size: 12px; pointer-events: none; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.im-guide.x { top: 0; bottom: 0; width: 1px; margin-left: -0.5px; }
.im-guide.y { left: 0; right: 0; height: 1px; margin-top: -0.5px; }
`;
