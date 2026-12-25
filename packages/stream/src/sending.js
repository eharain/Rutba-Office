// Which streams have only just begun to go out (S81).
//
// A stream key tells Office that the service takes the pictures, not that
// anybody can see them: the service opens the broadcast to viewers when it is
// ready, and has been seen to keep one closed for minutes. So for the first
// minute of each stream the window says to look there. A line that drops and
// comes back is not a new stream. No React and no window, so it is tested in
// Node.

/** How long after a stream first goes out the window says to look at the service. */
export const FIRST_MS = 60000;

/**
 * The streams going out that began less than a minute ago.
 * @param {Map<string, number>} since  when each stream first went out; kept by the caller, changed here
 * @param {{ tiles: { id: string, on: boolean, state: string }[], open: boolean, now: number }} p
 * @returns {string[]}
 */
export function justSending(since, { tiles, open, now }) {
  if (!open) { since.clear(); return []; }
  for (const x of tiles) {
    // Turned off by the person: turned on again, it is a new broadcast to the service.
    if (!x.on) since.delete(x.id);
    else if (x.state === 'live' && !since.has(x.id)) since.set(x.id, now);
  }
  return tiles.filter((x) => x.state === 'live' && now - since.get(x.id) < FIRST_MS).map((x) => x.id);
}
