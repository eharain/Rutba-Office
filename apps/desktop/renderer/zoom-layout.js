// A zoomed picture on a stage that scrolls (B88), for Pictures and the Image
// editor. Two rules make every edge reachable:
//
// 1. The picture sits in a box the size of what is seen: its zoomed size,
//    with width and height swapped when it is turned a quarter. A turn by
//    CSS transform does not change the space a picture takes, so a turned
//    picture's box alone would leave its ends past what scrolls.
// 2. The box is centred only while it fits. Centred when larger than the
//    stage, it would stick out on both sides, and what sticks out at the top
//    and left cannot be scrolled to; so it sits at the start instead (auto
//    margins in the CSS do this: they share out room left over, never less
//    than none).
//
// Pure: numbers in, numbers out; the stages' CSS follows it.

/** Whether a turn in degrees is a quarter or three quarters. */
export const isQuarterTurn = (degrees) => Math.abs(Math.round((Number(degrees) || 0) / 90)) % 2 === 1;

/**
 * The box a picture of natural size { w, h } takes at `zoom`, turned by
 * `degrees`: { width, height } and where the unturned picture sits in it,
 * { image: { width, height, left, top } }, so that turned about its middle it
 * fills the box exactly.
 */
export function zoomedBox(natural, zoom, degrees = 0) {
  const w = Math.max(0, (Number(natural?.w) || 0) * (Number(zoom) || 0));
  const h = Math.max(0, (Number(natural?.h) || 0) * (Number(zoom) || 0));
  const quarter = isQuarterTurn(degrees);
  const width = quarter ? h : w;
  const height = quarter ? w : h;
  return { width, height, image: { width: w, height: h, left: (width - w) / 2, top: (height - h) / 2 } };
}

/**
 * Along one side of the stage (its `view` length, `pad` inside each end):
 * where a box of `size` starts, and how far the stage then scrolls. Centred
 * when it fits; at the start when it does not, so from 0 to the end all of
 * it can be scrolled to.
 */
export function placeOnStage(size, view, pad = 0) {
  const room = view - 2 * pad - size;
  const start = pad + Math.max(0, room / 2);
  return { start, scroll: Math.max(view, start + size + pad) };
}

/** The bounds of the picture as seen, turned about its middle inside its box: { left, top, right, bottom }. */
export function seenBounds(box, degrees = 0) {
  const { width: w, height: h, left, top } = box.image;
  const cx = left + w / 2;
  const cy = top + h / 2;
  const a = ((Number(degrees) || 0) * Math.PI) / 180;
  const cos = Math.abs(Math.cos(a));
  const sin = Math.abs(Math.sin(a));
  const hw = (w * cos + h * sin) / 2;
  const hh = (w * sin + h * cos) / 2;
  return { left: cx - hw, top: cy - hh, right: cx + hw, bottom: cy + hh };
}
