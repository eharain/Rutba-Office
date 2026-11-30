// Where Read Aloud starts (S25): with words selected, at the first selected
// word, and on from there to the end; with nothing selected, where the app
// starts as before. The apps say where their selection begins as
// { piece, offset } (which of the pieces they hand the reader, and how far
// into its text); the reader drops what comes before. One rule for every
// app that reads aloud, so none keeps its own copy.
//
// Pure: no DOM, no speech.

const WORD = /[\p{L}\p{N}\p{M}]/u;
const JOIN = new RegExp(`[\\p{L}\\p{N}\\p{M}'${String.fromCharCode(0x2019)}_-]`, 'u');
const LINE_END = new Set(['\r', '\n', String.fromCharCode(0x2028), String.fromCharCode(0x2029)]);

/** The start of the word at `offset` in `text`: a selection that begins inside a word starts at that word, one in spaces at the next word. */
export function wordStartAt(text, offset) {
  const s = String(text ?? '');
  let k = Math.max(0, Math.min(s.length, Math.floor(Number(offset) || 0)));
  if (k > 0 && k < s.length && WORD.test(s[k]) && JOIN.test(s[k - 1])) {
    while (k > 0 && JOIN.test(s[k - 1])) k -= 1;
  }
  while (k < s.length && /\s/u.test(s[k])) k += 1;
  return k;
}

/**
 * A reading's sentences ({ piece, start, end, text }, offsets into each
 * piece's text) from `from` on: the pieces before it and the sentences of its
 * piece that end before it are left out, and the sentence it falls in starts
 * at its word. No `from` answers them all.
 */
export function itemsFrom(items, from) {
  if (!from || !Number.isInteger(from.piece) || from.piece < 0) return items;
  const offset = Math.max(0, Number(from.offset) || 0);
  const out = [];
  for (const it of items) {
    if (it.piece < from.piece) continue;
    if (it.piece > from.piece || it.start >= offset) { out.push(it); continue; }
    if (it.end <= offset) continue;
    const k = wordStartAt(it.text, offset - it.start);
    if (k >= it.text.length) continue;
    out.push({ ...it, start: it.start + k, text: it.text.slice(k) });
  }
  return out;
}

/**
 * `from` for pieces whose sources are found by `match`: the first piece whose
 * source matches, at `offset`; null when the selection is in no piece read.
 */
export function fromSource(pieces, match, offset = 0) {
  const k = pieces.findIndex((p) => match(p.source || {}));
  return k >= 0 ? { piece: k, offset: Math.max(0, Number(offset) || 0) } : null;
}

/**
 * Where a selection inside `whole` begins, given the selected text and a
 * guess at its place (the browser's selection gives text, not offsets, in
 * some views): the occurrence of `selected` nearest `near`, or -1.
 */
export function offsetOfSelected(whole, selected, near = 0) {
  const s = String(whole ?? '');
  const q = String(selected ?? '').replace(/\s+/g, ' ').trim();
  if (!q) return -1;
  // Spaces in the page and in the selection may differ (line ends, runs of spaces): matched as any run of spaces.
  const re = new RegExp(q.split(' ').map((w) => w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('\\s+'), 'gu');
  let best = -1;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    if (best < 0 || Math.abs(m.index - near) < Math.abs(best - near)) best = m.index;
    if (m[0].length === 0) re.lastIndex += 1;
  }
  return best;
}

/**
 * Which line, of the lines `linesOf` keeps from `text`, the offset falls in:
 * for views read a line at a time (a title's spoken lines), where a selection
 * starts the reading at its line. An offset in a line left out counts as the
 * next line kept.
 */
export function lineIndexAt(text, offset, linesOf) {
  const s = String(text ?? '');
  const k = Math.max(0, Math.min(s.length, Math.floor(Number(offset) || 0)));
  let begin = 0;
  for (let i = k - 1; i >= 0; i--) if (LINE_END.has(s[i])) { begin = i + 1; break; }
  const n = linesOf(s.slice(0, begin)).length;
  return Math.min(n, Math.max(0, linesOf(s).length - 1));
}
