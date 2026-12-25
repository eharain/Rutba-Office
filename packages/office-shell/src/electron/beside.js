// Where a window opened from another one goes: a message or a draft in a
// window of its own, beside the Mail window it came from.
//
// It used to open exactly on top of that window, and maximised when that was,
// so it looked like Mail itself, and closing it was taken for closing Mail or
// the other way about (B258, owner, 2026-12-25). It opens a step down and
// across instead, on the same screen and wholly inside its work area. Nothing
// here knows a window: sizes and corners in, a size and a corner out.

/** How far each window stands from the last, down and across: a title bar's height, near enough. */
export const STEP = 32;
/** Steps kept free in the work area, so that a few windows in a row can be told apart. */
const ROOM = 4;

/** One direction of the place: a length that leaves room to step, and where the nth step starts. */
function along(start, size, least, areaStart, areaSize) {
  // Never so long that it could not stand off a window filling the screen, even where the least size is.
  const min = Math.min(least, areaSize - STEP);
  const most = Math.max(min, Math.min(size, areaSize - ROOM * STEP));
  const from = Math.min(Math.max(start - areaStart, 0), areaSize);
  // A little shorter, where that is all it takes for the first step to fit; further than that it starts again instead.
  const left = areaSize - from - STEP;
  const length = left >= Math.max(min, most - ROOM * STEP) ? Math.min(most, left) : most;
  const span = areaSize - length + 1;
  return { length, at: (n) => areaStart + ((from + n * STEP) % span), rounds: (n) => Math.floor((from + n * STEP) / span) };
}

/**
 * The place for a window opened from another.
 * @param {object} p
 * @param {{x: number, y: number}} p.from the corner of the window it is opened from
 * @param {{width: number, height: number}} p.size the size wanted
 * @param {{width: number, height: number}} p.least the least size its app is laid out for
 * @param {{x: number, y: number, width: number, height: number}} p.area the work area of that window's screen
 * @param {{x: number, y: number}[]} [p.taken] the corners of the windows already open
 * @returns {{x: number, y: number, width: number, height: number}}
 */
export function besidePlace({ from, size, least, area, taken = [] }) {
  const across = along(from.x, size.width, least.width, area.x, area.width);
  const down = along(from.y, size.height, least.height, area.y, area.height);
  // Started again from the top, the row stands a step further across than the one before.
  const spot = (n) => ({ x: across.at(n + down.rounds(n)), y: down.at(n), width: across.length, height: down.length });
  // The first step with no window's corner on it, so one that was closed or moved away leaves its place free.
  const near = (a, b) => Math.abs(a.x - b.x) < STEP / 2 && Math.abs(a.y - b.y) < STEP / 2;
  for (let n = 1; n <= 4 * (taken.length + 1); n += 1) {
    const at = spot(n);
    if (!near(at, from) && !taken.some((t) => near(t, at))) return at;
  }
  return spot(taken.length + 1);
}
