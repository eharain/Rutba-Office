// Which sounds were turned on or off since the last look, for the live log
// (B274): a microphone found off in the middle of a broadcast has to be
// explained afterwards. A sound is its kind and its place among its kind, never
// a device's name. No React and no window, so it is tested in Node.

/** What a sound can be: heard, off, muted, open but held out of the mix, or not opened; `removed` once it is gone. */
export const SOUND_STATES = ['on', 'off', 'muted', 'held', 'error', 'removed'];
/** The Sound switch over them all: `music` is what plays in the Back soon scene. */
export const SWITCH_STATES = ['on', 'off', 'music'];
export const SOUND_KINDS = ['microphone', 'computer', 'all'];

/**
 * @param {Map<string, object>} was  what each was at the last look; kept by the caller, changed here
 * @param {{ mode: string, sounds: { kind: string, state: string }[] }} now
 * @returns {{ of: string, n?: number, state: string, was?: string }[]}  every sound at the first look, then only what changed
 */
export function soundTurns(was, { mode, sounds }) {
  const seen = new Map([['all', { of: 'all', state: SWITCH_STATES.includes(mode) ? mode : 'off' }]]);
  const count = {};
  for (const s of sounds) {
    const of = s.kind === 'mic' ? 'microphone' : 'computer';
    count[of] = (count[of] || 0) + 1;
    seen.set(`${of} ${count[of]}`, { of, n: count[of], state: s.state });
  }
  const turns = [];
  for (const [id, x] of seen) {
    const before = was.get(id);
    // Still opening: what it comes to is said at the next look.
    if (x.state === 'opening' || before?.state === x.state) continue;
    turns.push(before ? { ...x, was: before.state } : x);
    was.set(id, x);
  }
  for (const [id, x] of was) if (!seen.has(id)) { was.delete(id); turns.push({ ...x, state: 'removed', was: x.state }); }
  return turns;
}
