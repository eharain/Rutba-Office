// The window or screen that was picked, looked up in the system's list.
//
// The list is made anew for each lookup, and on a busy computer it can come
// back without a window that is still open. One miss is therefore not taken
// as closed: the list is asked for again, twice at most, with a short wait
// between. Found the first time, nothing waits.
//
// A window can join a call or a meeting while the list is made or during a
// wait, so that is asked again after each, and a window in one is not given.
//
// No Electron in this file: the list is handed in, so this is tested
// without one.

export const ASKS = 3;
export const PAUSE = 250;

const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

/**
 * `list()` gives the system's sources and `withheld(id)` says whether a
 * window is in a call or a meeting. Answers { source, withheld }: the source,
 * or null when it is not in any of the lists or is withheld. What the list
 * throws is passed on.
 */
export async function findSource({ id, list, withheld = () => false, wait = pause }) {
  for (let ask = 1; ; ask++) {
    const source = (await list()).find((s) => s.id === id) || null;
    if (withheld(id)) return { source: null, withheld: true };
    if (source || ask === ASKS) return { source, withheld: false };
    await wait(PAUSE);
    if (withheld(id)) return { source: null, withheld: true };
  }
}
