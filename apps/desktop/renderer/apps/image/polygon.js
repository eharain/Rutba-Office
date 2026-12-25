// The Polygon tool on the picture (S91): a click places a corner; a click on
// the first corner, a double-click or Enter joins them up into one shape layer;
// Backspace (or Ctrl+Z) takes back the last corner, Esc gives the drawing up,
// and Shift keeps the next side to 45 degrees. The corners are only guides
// until the shape is made, so the finished shape is one step to undo.

import React, { useEffect, useRef, useState } from 'react';
import { t } from '@rutba/office-ui';
import { keptTo45, drawnPolygon } from '@rutba/studio/freeform';

/** How near the first corner, in screen pixels, a click joins the shape up. */
const NEAR = 9;

export function PolygonStage({ size, onDone }) {
  const ref = useRef(null);
  const [box, setBox] = useState({ width: 0, height: 0 });
  const [points, setPoints] = useState([]);
  const [hover, setHover] = useState(null);
  // What the key and pointer handlers read: two events can come before the page is drawn again.
  const now = useRef([]);
  const put = (next) => { now.current = next; setPoints(next); };

  useEffect(() => {
    const el = ref.current;
    if (!el) return undefined;
    const measure = () => setBox({ width: el.clientWidth, height: el.clientHeight });
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  const k = box.width ? box.width / size.width : 1;
  const finish = () => {
    const shape = drawnPolygon(now.current, size);
    if (!shape) return; // Fewer than three corners make nothing; the drawing goes on.
    put([]);
    onDone(shape);
  };
  const finishRef = useRef(finish);
  finishRef.current = finish;

  // The drawing's own keys, heard before the window's: only while there is a drawing, and never a key meant for a field, a dialog or another button.
  useEffect(() => {
    const onKey = (e) => {
      if (e.key === 'Shift') { setHover((h) => (h ? { ...h, shift: e.type === 'keydown' } : h)); return; }
      if (e.type !== 'keydown' || !now.current.length) return;
      const el = e.target;
      if (el !== document.body && !el.closest?.('.im-polygon-stage, .im-tool')) return;
      const back = e.key === 'Backspace' || ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'z');
      if (back) put(now.current.slice(0, -1));
      else if (e.key === 'Enter') finishRef.current();
      else if (e.key === 'Escape') put([]);
      else return;
      e.preventDefault();
      e.stopPropagation();
    };
    window.addEventListener('keydown', onKey, true);
    window.addEventListener('keyup', onKey, true);
    return () => { window.removeEventListener('keydown', onKey, true); window.removeEventListener('keyup', onKey, true); };
  }, []);

  const toCanvas = (e) => {
    const r = ref.current.getBoundingClientRect();
    const s = r.width / size.width;
    return [(e.clientX - r.left) / s, (e.clientY - r.top) / s];
  };
  const nearTo = (p, q, reach = NEAR) => Boolean(q) && reach >= Math.hypot(p[0] - q[0], p[1] - q[1]) * (ref.current.getBoundingClientRect().width / size.width);

  const down = (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    ref.current.focus({ preventScroll: true });
    const p = toCanvas(e);
    const list = now.current;
    if (list.length > 2 && nearTo(p, list[0])) { finish(); return; }
    const last = list[list.length - 1];
    const corner = last && e.shiftKey ? keptTo45(last, p) : p;
    // The second press of a double-click is where the first one was: it is no new corner.
    if (last && nearTo(corner, last, 3)) return;
    put([...list, corner]);
  };

  const last = points[points.length - 1];
  const joins = Boolean(hover && points.length > 2 && ref.current && nearTo(hover.p, points[0]));
  const next = last && hover ? (joins ? points[0] : hover.shift ? keptTo45(last, hover.p) : hover.p) : null;
  const pt = (p) => `${p[0] * k},${p[1] * k}`;
  return (
    <div
      ref={ref}
      className="im-tool-stage im-polygon-stage t-polygon"
      data-stage-tool="polygon"
      data-points={points.length}
      tabIndex={0}
      role="group"
      aria-label={t('common.polygon')}
      onPointerDown={down}
      onPointerMove={(e) => setHover({ p: toCanvas(e), shift: e.shiftKey })}
      onPointerLeave={() => setHover(null)}
      onDoubleClick={(e) => { e.preventDefault(); finish(); }}
    >
      <svg className="im-tool-guides" width={box.width} height={box.height}>
        {points.length ? (
          <g className="im-guide-polygon" data-role="polygon-guide">
            {points.length > 1 ? <polyline points={points.map(pt).join(' ')} /> : null}
            {next ? <line className="im-polygon-next" x1={last[0] * k} y1={last[1] * k} x2={next[0] * k} y2={next[1] * k} /> : null}
            {points.map((p, i) => <circle key={i} className={!i && joins ? 'joins' : undefined} data-point={i} cx={p[0] * k} cy={p[1] * k} r={!i && joins ? 7 : 4} />)}
          </g>
        ) : null}
      </svg>
    </div>
  );
}

export const POLYGON_CSS = `
.im-polygon-stage:focus { outline: none; }
.im-polygon-stage:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
.im-guide-polygon polyline, .im-guide-polygon line { fill: none; stroke: var(--accent); stroke-width: 1.5; filter: drop-shadow(0 0 1px #fff); }
.im-guide-polygon .im-polygon-next { stroke-dasharray: 4 4; }
.im-guide-polygon circle { fill: #fff; stroke: var(--accent); stroke-width: 1.5; }
.im-guide-polygon circle.joins { fill: var(--accent); }
`;
