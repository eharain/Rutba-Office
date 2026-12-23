// What a broadcast writes down of itself (B136): each stream that joins, goes
// live, drops, is refused or leaves, with what asked for it, so that a stream
// that stopped can be explained afterwards. A stream once stopped as another
// was turned on, and nothing was left to say why.
//
// One line for each happening, as JSON, in live-log.jsonl in the profile's
// folder, on this computer only. A stream is its platform, its shape and the
// start of its id: never its name, its address or its key. Every word that
// came from outside (a server's reason, an encoder's) has any address, and any
// key or server that is kept, taken out first.
//
// Best effort: a note that cannot be written never stops a broadcast.

import fs from 'node:fs';
import path from 'node:path';

export const LIVE_LOG = 'live-log.jsonl';
const MAX_BYTES = 256 * 1024;

/** A stream's id as it is written: enough to tell two apart. */
export const shortId = (id) => String(id ?? '').slice(0, 8);

/** `text` without any address, and without any of `hidden` (the keys and the servers kept). */
export function cleanWords(text, hidden = []) {
  let out = String(text ?? '');
  // The longest first, so a key that begins another is not left with its end showing.
  for (const word of [...new Set(hidden.map(String))].filter((w) => w.length > 2).sort((a, b) => b.length - a.length)) out = out.split(word).join('(hidden)');
  return out.replace(/\S*:\/\/\S*/g, '(address)').replace(/\s+/g, ' ').slice(0, 200);
}

/**
 * @param {{ dir: string, maxBytes?: number }} o
 * @returns {(line: object) => void}
 */
export function createLiveNotes({ dir, maxBytes = MAX_BYTES }) {
  const file = path.join(dir, LIVE_LOG);
  return (line) => {
    try {
      // Kept small: past its size, the newer half stays.
      if (fs.existsSync(file) && fs.statSync(file).size > maxBytes) {
        const lines = fs.readFileSync(file, 'utf8').split('\n').filter(Boolean);
        fs.writeFileSync(file, `${lines.slice(Math.ceil(lines.length / 2)).join('\n')}\n`);
      }
      fs.appendFileSync(file, `${JSON.stringify(line)}\n`);
    } catch {
      /* best effort */
    }
  };
}
