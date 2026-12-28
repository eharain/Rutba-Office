// Draw: the marks made on the picture with the mouse or a pen, and the one
// being made or changed.
//
// A mark is drawn in the result's pixels and stays editable (moved, sized by
// its eight handles, its ends or its bend dragged, its line and colour
// changed) until it is committed (Done, Enter, another mark, another tool);
// then it becomes an operation kept in the source's pixels (pipeline.js
// markToOperation) and takes its place in the edit list, where Undo takes it
// back. A kept mark is picked up again with the Select tool, until the marks
// are flattened.
import React, { useEffect, useRef } from 'react';
import { t } from '@rutba/office-ui';
import { markFont } from './draw.js';
import { controlThrough, nudgeOf } from './geometry.js';
import { markBox, markIsSomething, movedMark, snapAngle, newMark, markHandles, dragHandle, finishedMark, isStroke, isBar, bendsNext } from './mark-edit.js';

export { TOOLS, LINE_TOOLS, HEAD_TOOLS, markBox, markIsSomething, movedMark, fittedMark, snapAngle, newMark, markHandles, dragHandle, finishedMark } from './mark-edit.js';

/**
 * The layer over the picture while a Draw tool or Red eye is chosen: it
 * takes the mouse, makes the mark, and draws the frame and handles of the
 * one being edited. `onPick(p)` finds a kept mark under the pointer for the
 * Select tool; `onColour(p, mods)` takes the colour there for the picker.
 */
export function DrawLayer({ tool, draft, onDraft, onCommit, scale, style, onSpot, spotRadius, onPick, onColour, onRemove, onPointer }) {
  const layer = useRef(null);
  const ring = useRef(null);
  const text = useRef(null);
  // The pen's pressure, from the pointer events that come before each mouse event; 1 for a mouse.
  const pressure = useRef(null);
  const at = (e) => {
    const r = layer.current.getBoundingClientRect();
    return { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale };
  };

  useEffect(() => {
    if (draft?.shape === 'text') text.current?.focus({ preventScroll: true });
  }, [draft?.shape, draft?.id]);

  // Arrow keys nudge the mark being edited, a pixel at a time (ten with Shift); Delete takes a kept one away.
  useEffect(() => {
    if (!draft || draft.shape === 'text') return undefined;
    const key = (e) => {
      if (e.target && /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;
      const n = nudgeOf(e.key, e.shiftKey);
      if (n) {
        e.preventDefault();
        e.stopPropagation();
        onDraft(movedMark(draft, n.dx / scale, n.dy / scale));
      } else if ((e.key === 'Delete' || e.key === 'Backspace') && draft.from != null && onRemove) {
        e.preventDefault();
        e.stopPropagation();
        onRemove();
      }
    };
    window.addEventListener('keydown', key, true);
    return () => window.removeEventListener('keydown', key, true);
  }, [draft, scale, onDraft, onRemove]);

  const follow = (step, end) => {
    const feel = (ev) => { if (ev.pointerType === 'pen') pressure.current = ev.pressure || 0.5; };
    const move = (ev) => step(ev);
    const up = (ev) => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      window.removeEventListener('pointermove', feel, true);
      end?.(ev);
    };
    window.addEventListener('pointermove', feel, true);
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  const bends = bendsNext(draft, tool);

  const withPressure = (p) => (pressure.current != null ? { ...p, p: Math.max(0.05, Math.min(1, pressure.current)) } : p);

  const down = (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const p = at(e);
    if (tool === 'redeye') {
      onSpot({ x: p.x, y: p.y, radius: spotRadius / scale });
      return;
    }
    if (tool === 'picker') {
      onColour?.(p, { shift: e.shiftKey, clientX: e.clientX, clientY: e.clientY });
      return;
    }
    if (tool === 'select') {
      const found = onPick?.(p);
      if (draft) onCommit();
      if (!found) return;
      onDraft(found);
      const from = found;
      follow((ev) => {
        const q = at(ev);
        onDraft(movedMark(from, q.x - p.x, q.y - p.y));
      });
      return;
    }
    // A curve's second press bends it: the curve then passes through the pointer half way along.
    if (bends) {
      const a = { x: draft.x1, y: draft.y1 };
      const b = { x: draft.x2, y: draft.y2 };
      let mark = { ...draft, bent: true, ctrl: controlThrough(a, b, p) };
      onDraft(mark);
      follow((ev) => {
        mark = { ...mark, ctrl: controlThrough(a, b, at(ev)) };
        onDraft(mark);
      });
      return;
    }
    if (draft) onCommit();
    if (tool === 'text') {
      onDraft(newMark('text', p, style));
      return;
    }
    let mark = newMark(tool, (tool === 'pencil' || tool === 'pen') ? withPressure(p) : p, style);
    onDraft(mark);
    follow((ev) => {
      const q = at(ev);
      if (isStroke(mark)) {
        const last = mark.points[mark.points.length - 1];
        if (Math.hypot(q.x - last.x, q.y - last.y) * scale < (mark.shape === 'pencil' ? 1 : 1.5)) return;
        mark = { ...mark, points: [...mark.points, mark.shape === 'pencil' ? withPressure(q) : q] };
      } else if (ev.shiftKey && (mark.shape === 'rect' || mark.shape === 'ellipse')) {
        // Shift keeps it square or round, as in Paint.
        const side = Math.max(Math.abs(q.x - mark.x1), Math.abs(q.y - mark.y1));
        mark = { ...mark, x2: mark.x1 + Math.sign(q.x - mark.x1 || 1) * side, y2: mark.y1 + Math.sign(q.y - mark.y1 || 1) * side };
      } else if (ev.shiftKey && isBar(mark)) {
        // Shift keeps a line level, upright or at forty-five degrees.
        const s = snapAngle({ x: mark.x1, y: mark.y1 }, q);
        mark = { ...mark, x2: s.x, y2: s.y };
      } else {
        mark = { ...mark, x2: q.x, y2: q.y };
      }
      onDraft(mark);
    }, () => {
      pressure.current = null;
      if (!markIsSomething(mark)) onDraft(null);
      else if (mark.shape === 'pencil') onDraft(finishedMark(mark));
    });
  };

  const hover = (e) => {
    if (onPointer && layer.current) onPointer(at(e));
    if (tool !== 'redeye' || !ring.current) return;
    const r = layer.current.getBoundingClientRect();
    ring.current.style.transform = `translate(${e.clientX - r.left - spotRadius}px, ${e.clientY - r.top - spotRadius}px)`;
    ring.current.style.opacity = '1';
  };

  // The frame of the mark being edited: drag it to move, its handles to reshape.
  // Shift keeps its shape, Alt sizes it from the middle. A plain click on the
  // frame of a curve that has its bend finishes it, as the tool's tip says.
  const grab = (e, handle) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const start = at(e);
    const from = draft;
    const finishes = handle === 'move' && tool === 'curve' && from.shape === 'curve' && from.from == null;
    let moved = false;
    follow((ev) => {
      const q = at(ev);
      if (Math.hypot(q.x - start.x, q.y - start.y) * scale >= 3) moved = true;
      if (finishes && !moved) return;
      onDraft(dragHandle(from, handle, q.x - start.x, q.y - start.y, { keep: ev.shiftKey, centre: ev.altKey }));
    }, () => { if (finishes && !moved) onCommit(); });
  };

  const px = (v) => `${v * scale}px`;
  let frame = null;
  if (draft && draft.shape !== 'text') {
    const b = markBox(draft);
    const pad = 6 / scale + (draft.width || 0) / 2;
    const handles = markHandles(draft);
    frame = (
      <>
        <div
          className="im-draft"
          style={{ left: px(b.x - pad), top: px(b.y - pad), width: px(b.width + pad * 2), height: px(b.height + pad * 2) }}
          // A line waiting for its bend lets the press through to the layer, which bends it (B286).
          onMouseDown={bends ? undefined : (e) => grab(e, 'move')}
          data-bends={bends || undefined}
          data-shape={draft.shape}
          data-kept={draft.from != null ? 'true' : undefined}
        />
        {handles.map(([h, x, y]) => (
          <span key={h} className={`im-handle h-${h}`} style={{ left: px(x), top: px(y) }} onMouseDown={(e) => grab(e, h)} data-handle={h} />
        ))}
      </>
    );
  } else if (draft?.shape === 'text') {
    frame = (
      <div className="im-draft text" style={{ left: px(draft.x1), top: px(draft.y1) }} data-shape="text">
        <span className="im-text-grip" onMouseDown={(e) => grab(e, 'move')} data-tip={t('image.marks.move-the-text')} />
        <textarea
          ref={text}
          className="im-text-input"
          value={draft.text}
          rows={Math.max(1, String(draft.text).split('\n').length)}
          placeholder={t('image.marks.type-here')}
          spellCheck={false}
          style={{
            color: draft.colour,
            font: markFont(draft, draft.size * scale),
            lineHeight: 1.25,
            width: `${Math.max(4, ...String(draft.text || '').split('\n').map((l) => l.length + 1)) * draft.size * scale * 0.6}px`,
          }}
          onChange={(e) => onDraft({ ...draft, text: e.target.value })}
          onKeyDown={(e) => {
            if (e.key === 'Escape') { e.preventDefault(); onDraft(null); }
            else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); onCommit(); }
          }}
          onMouseDown={(e) => e.stopPropagation()}
        />
      </div>
    );
  }

  return (
    <div
      ref={layer}
      className={`im-draw tool-${tool}`}
      onMouseDown={down}
      onPointerDown={(e) => { pressure.current = e.pointerType === 'pen' ? (e.pressure || 0.5) : null; }}
      onMouseMove={hover}
      onMouseLeave={() => { if (ring.current) ring.current.style.opacity = '0'; onPointer?.(null); }}
    >
      {tool === 'redeye' ? <span ref={ring} className="im-ring" style={{ width: spotRadius * 2, height: spotRadius * 2 }} /> : null}
      {frame}
    </div>
  );
}
