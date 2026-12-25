// The person's clipboard, kept while the machine lane's checks use it
// (verify-machine.js). What is on it is read before anything is written, and
// put back whatever happens after: the probe that finds the clipboard out of
// reach, a check that throws, a run that ends well.
//
// No Electron here: the clipboard and the item it takes are handed in, so
// tests/clipboard-kept.test.js runs this against a stand-in.

/**
 * What is on the clipboard, its parts read out: an item read() answered reads
 * the clipboard as it is when asked, which by the end holds the checks' own.
 * Null where the clipboard cannot be read, which is not the same as empty.
 */
async function partsOn(clip) {
  try {
    const kept = [];
    for (const item of await clip.read()) {
      const parts = {};
      for (const type of item.types) {
        // A format no longer offered by the program that copied it is left out, and the rest kept.
        try { parts[type] = await item.getType(type); } catch { /* not to be had */ }
      }
      if (item.types.length && !Object.keys(parts).length) return null;
      if (Object.keys(parts).length) kept.push(parts);
    }
    return kept;
  } catch {
    return null;
  }
}

/**
 * Run `run` with the clipboard `clip` in reach, and put back what was on it.
 * Answers 'ran', or why it did not: 'unread' (what is there could not be read,
 * so nothing was written over it) or 'unreachable' (a probe written was never
 * read back). `plain` is the same clipboard with nothing marked, for items
 * that cannot be marked to stay out of the history.
 */
export async function withClipboardKept({ clip, plain = clip, Item, tries = 10, sleep = (ms) => new Promise((r) => { setTimeout(r, ms); }) }, run) {
  let kept = null;
  for (let i = 0; i < tries && !kept; i++) {
    if (i) await sleep(300);
    kept = await partsOn(plain);
  }
  if (!kept) return 'unread';
  try {
    let reachable = false;
    for (let i = 0; i < tries && !reachable; i++) {
      if (i) await sleep(300);
      await clip.writeText(`machine probe ${i}`);
      reachable = (await plain.readText()) === `machine probe ${i}`;
    }
    if (!reachable) return 'unreachable';
    await run();
    return 'ran';
  } finally {
    const items = () => kept.map((parts) => new Item(parts));
    try { if (kept.length) await clip.write(items()).catch(() => plain.write(items())); else await clip.clear(); } catch { /* the clipboard is busy: nothing more to do */ }
  }
}
