// How much room the scenes under the picture may have (B151). The picture is
// what the person is working on, so it keeps at least half the width of the
// window and the scenes give way first: with their pictures while there is
// room for them, then their names alone, then their names on one row with
// the choices over them and the Text to speech button. With no room even for that the panel
// scrolls, and the picture still keeps its size.
//
// The sum is a plain function, tested in Node (tests/studio-scene-room.test.js);
// a new layout can keep it and give it other heights.

import { useLayoutEffect, useRef, useState } from 'react';

/** The heights the sums use, in px: the scenes with their pictures, their scroll bar when there are more than fit, by name (with room for a scroll bar), and the row over them. */
export const SCENES_FULL = 134;
export const SCENES_BAR = 14;
export const SCENES_NAMES = 44;
export const SCENES_ROW = 36;
export const SCENES_HEAD = 30;
const HEAD_GAP = 8;
/** A scene's card with its picture, and the gap after it (css.js). */
const CARD = 182;

/** The least height of the picture: half the window's width, at 16 by 9. */
export const leastPicture = (windowWidth) => (windowWidth / 2) * (9 / 16);

/**
 * @param {object} p
 * @param {number} p.windowWidth  the window's width
 * @param {number} p.height  the room between the bars, for the picture and all that is under it
 * @param {number} [p.others]  what else is in it: gaps, the picture's label, a flip strip, a list to choose from
 * @param {number} [p.beside]  what has a line of its own only while there is room, and is on the scenes' row otherwise
 * @param {boolean} [p.scrolls]  whether the scenes with their pictures are wider than the panel
 * @param {boolean} [p.head]  whether a row of choices is over the scenes
 * @returns {{ level: 'full' | 'names' | 'row', tight: boolean }}  tight: not even the least fits
 */
export function sceneRoom({ windowWidth, height, others = 0, beside = 0, scrolls = false, head = false }) {
  const room = Math.floor(height - others - leastPicture(windowWidth));
  const over = beside + (head ? SCENES_HEAD + HEAD_GAP : 0);
  if (room >= over + SCENES_FULL + (scrolls ? SCENES_BAR : 0)) return { level: 'full', tight: false };
  if (room >= over + SCENES_NAMES) return { level: 'names', tight: false };
  return { level: 'row', tight: room < SCENES_ROW };
}

/**
 * The room for the scenes of a panel, measured as its window changes.
 * `area` is what holds the scenes and the row over them: all else in the stage
 * is counted as it stands, so the answer does not depend on the last answer.
 * @param {{ label?: number, head?: boolean }} p  label: the height of the picture's own label with its gap
 */
export function useSceneRoom({ label = 0, head = false } = {}) {
  const stage = useRef(null);
  const area = useRef(null);
  const [room, setRoom] = useState({ level: 'full', tight: false });
  const measure = useRef(null);
  measure.current = () => {
    const el = stage.current;
    if (!el) return;
    const css = getComputedStyle(el);
    const gapOf = (c) => parseFloat(c.rowGap) || 0;
    const inFlow = (n) => n.offsetHeight > 0 && getComputedStyle(n).position !== 'absolute';
    let others = label;
    let beside = 0;
    for (const child of el.children) {
      if (child.classList.contains('st-share') || !inFlow(child)) continue;
      others += gapOf(css);
      if (!area.current || !child.contains(area.current)) { others += child.offsetHeight; continue; }
      const gap = gapOf(getComputedStyle(child));
      for (const part of child.children) {
        if (part === area.current || !inFlow(part)) continue;
        if (part.classList.contains('st-typed-closed')) beside += part.offsetHeight + gap;
        else others += part.offsetHeight + gap;
      }
    }
    const scrolls = (area.current?.querySelectorAll('.st-scene').length || 0) * CARD > el.clientWidth;
    const next = sceneRoom({ windowWidth: window.innerWidth, height: el.clientHeight - parseFloat(css.paddingTop) - parseFloat(css.paddingBottom), others, beside, scrolls, head: head && Boolean(area.current) });
    setRoom((was) => (was.level === next.level && was.tight === next.tight ? was : next));
  };
  // After each draw, as what is under the picture comes and goes, and whenever a part of it changes size.
  useLayoutEffect(() => { measure.current(); });
  useLayoutEffect(() => {
    const seen = new ResizeObserver(() => measure.current());
    seen.observe(stage.current);
    for (const child of stage.current.children) if (!child.classList.contains('st-share')) seen.observe(child);
    return () => seen.disconnect();
  }, []);
  return { stage, area, room };
}

export const SCENE_ROOM_CSS = `
/* The picture keeps half the width of the window, and the scenes give way to it (scene-room.js). */
.st-stage[data-room] .st-share { min-height: calc(50vw * 9 / 16); }
.st-stage[data-room] .st-share.duo { min-height: calc(50vw * 9 / 16 + 23px); }
.st-share.duo .st-pane-label { height: 17px; }
@media (max-height: 920px) { .st-stage[data-room] { padding-block: 6px; gap: 6px; } .st-stage[data-room] .st-under-frame { gap: 6px; } }
.st-share.duo .st-pane.on-air { min-width: 50vw; }
.st-stage[data-tight="1"] { overflow-y: auto; }
.st-scenes-area { display: flex; flex-direction: column; gap: 8px; min-width: 0; }
.st-stage:is([data-room="names"], [data-room="row"]) .st-scene { width: auto; max-width: 200px; flex-direction: row; align-items: center; }
.st-stage:is([data-room="names"], [data-room="row"]) .st-thumb { display: contents; }
.st-stage:is([data-room="names"], [data-room="row"]) :is(.st-thumb-canvas, .st-thumb-note, .st-thumb > svg) { display: none; }
.st-stage:is([data-room="names"], [data-room="row"]) :is(.st-tag, .st-lost-mark) { position: static; flex: none; margin-inline-start: 6px; }
.st-stage:is([data-room="names"], [data-room="row"]) .st-scenes { scrollbar-width: thin; }
.st-stage[data-room="row"] .st-under-frame { flex-direction: row; flex-wrap: wrap; align-items: center; }
.st-stage[data-room="row"] .st-under-frame > * { flex: 1 1 100%; min-width: 0; }
.st-stage[data-room="row"] .st-under-frame > .st-typed-closed { flex: none; }
.st-stage[data-room="row"] .st-under-frame > .st-scenes-area { flex: 1 1 0; flex-direction: row; align-items: center; gap: 10px; }
.st-stage[data-room="row"] .st-scenes { flex: 1; padding-block: 1px; }
.st-stage[data-room="row"] .st-scenes-head { flex: none; flex-wrap: nowrap; }
.st-stage[data-room="row"] :is(.st-scenes-label, .st-scenes-hint, .st-click-label, .st-scenes-head .st-dock-gap) { display: none; }
`;
