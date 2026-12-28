// Which streams going out nobody has said they have seen (S81).
//
// A stream key tells Office that the service takes the pictures, not that
// anybody can see them: the service opens the broadcast to viewers when it is
// ready, has been seen to keep one closed for minutes, and with an old key may
// show it nowhere the person looks. So the window says to look there, and goes
// on saying it until the person has seen it live or closes the words. A line
// that drops and comes back is not a new stream. No React and no window, so it
// is tested in Node.

/**
 * The streams going out that the person has not answered for.
 * @param {Set<string>} answered  the streams seen live, or whose words were closed; kept by the caller, changed here
 * @param {{ tiles: { id: string, on: boolean, state: string }[], open: boolean }} p
 * @returns {string[]}
 */
export function notSeenLive(answered, { tiles, open }) {
  if (!open) { answered.clear(); return []; }
  // Turned off by the person: turned on again, it is a new broadcast to the service.
  for (const x of tiles) if (!x.on) answered.delete(x.id);
  return tiles.filter((x) => x.state === 'live' && !answered.has(x.id)).map((x) => x.id);
}
