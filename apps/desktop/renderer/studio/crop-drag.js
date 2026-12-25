// A crop drawn over a source's box, in the wide picture and in the tall one.
//
// The choosing ends only with a crop. A press beside the box, or a drag too
// small to be meant, used to end it without a word, so the person pressed Crop
// again and did not know what went wrong (B216). Now both leave it on: the
// words over the box ("Drag over the part…") are still there, and the next drag
// counts. Pressing Crop again, or choosing another layer, is the way out.

const inBox = (b, p) => p.fx >= b.x && p.fy >= b.y && p.fx <= b.x + b.w && p.fy <= b.y + b.h;
/** The whole box dragged over: no crop to keep, and meant all the same. */
const wholeBox = (b, p, q) => Math.abs(q.fx - p.fx) >= b.w * 0.98 && Math.abs(q.fy - p.fy) >= b.h * 0.98;

/**
 * Follow one drag from the press at `from`.
 *
 * @param {object} o
 * @param {{ x: number, y: number, w: number, h: number }} o.box the source's box, in fractions of the frame
 * @param {{ fx: number, fy: number }} o.from where it was pressed
 * @param {(e: object) => { fx: number, fy: number }} o.at a pointer's place in the frame
 * @param {(d: { a: object, b: object } | null) => void} o.draw the outline as it is drawn; null when it is over
 * @param {(a: object, b: object) => boolean} o.crop makes the crop; false for one too small to be meant
 * @param {() => void} o.done the choosing is over
 * @param {EventTarget} [o.target]
 * @returns {boolean} whether a drag began
 */
export function cropDrag({ box, from, at, draw, crop, done, target = window }) {
  if (!inBox(box, from)) return false;
  draw({ a: from, b: from });
  const move = (e) => draw({ a: from, b: at(e) });
  const up = (e) => {
    target.removeEventListener('pointermove', move);
    target.removeEventListener('pointerup', up);
    draw(null);
    const to = at(e);
    if (crop(from, to) || wholeBox(box, from, to)) done();
  };
  target.addEventListener('pointermove', move);
  target.addEventListener('pointerup', up);
  return true;
}
