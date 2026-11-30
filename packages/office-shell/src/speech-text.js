// Text as a voice is handed it: the one place every added voice's words pass
// (the main process's speech namespace, engine-host.js) and the reader that
// plays them (read-aloud/reader.js) share these rules, so Read Aloud, the
// Recorder, Live Broadcast and Video say the same words the same way.
//
// Pure: no Electron, no DOM, nothing imported.

/** The most characters one piece handed to the voice holds: a longer sentence is cut at a clause, else at a space. */
export const PART_MOST = 220;

/** The quiet, in seconds, between the pieces of one long sentence joined again. */
export const PART_GAP = 0.12;

// Where a long sentence may be cut, the mark kept with the words before it:
// comma, semicolon, colon, the Arabic comma and semicolon, the ideographic
// comma, a long or short dash between spaces, an ellipsis.
const CLAUSE_END = new RegExp(`[,;:${String.fromCharCode(0x060c, 0x061b, 0x3001, 0x2026)}](?=\\s|$)|\\s[${String.fromCharCode(0x2013, 0x2014)}](?=\\s)`, 'gu');

/** A text's sentences, trimmed, none empty. */
export function sentencesIn(text, language) {
  const s = String(text ?? '');
  if (!s.trim()) return [];
  if (typeof Intl !== 'undefined' && Intl.Segmenter) {
    let seg;
    try { seg = new Intl.Segmenter(language || undefined, { granularity: 'sentence' }); } catch { seg = new Intl.Segmenter(undefined, { granularity: 'sentence' }); }
    return [...seg.segment(s)].map((p) => p.segment.trim()).filter(Boolean);
  }
  return (s.match(/[^.!?۔؟।。]+[.!?۔؟।。]*/gu) || [s]).map((x) => x.trim()).filter(Boolean);
}

/**
 * One sentence as the pieces a voice says one after another: whole when it
 * fits in `most` characters, else cut after the last clause mark that keeps
 * a piece within it, else at the last space, never inside a word (a single
 * word longer than `most` stays whole). Every word is kept, in order.
 */
export function partsOfSentence(sentence, { most = PART_MOST } = {}) {
  let rest = String(sentence ?? '').replace(/\s+/g, ' ').trim();
  const out = [];
  while (rest.length > most) {
    const head = rest.slice(0, most + 1);
    let cut = -1;
    CLAUSE_END.lastIndex = 0;
    for (let m = CLAUSE_END.exec(head); m; m = CLAUSE_END.exec(head)) {
      const end = m.index + m[0].length;
      // A clause of a few letters is not worth a pause of its own.
      if (end >= 12 && end <= most) cut = end;
    }
    if (cut < 0) cut = head.lastIndexOf(' ');
    if (cut <= 0) {
      const space = rest.indexOf(' ', most);
      if (space < 0) break;
      cut = space;
    }
    out.push(rest.slice(0, cut).trim());
    rest = rest.slice(cut).trim();
  }
  if (rest) out.push(rest);
  return out;
}

/** A text of any length as the pieces a voice says: its sentences, each cut as partsOfSentence cuts it. */
export function speakableParts(text, { most = PART_MOST, language } = {}) {
  return sentencesIn(text, language).flatMap((s) => partsOfSentence(s, { most }));
}

/**
 * Pieces' samples joined into one: { samples, rate } each, `gap` seconds of
 * quiet between. Pieces are at one rate (a voice answers at its own); one at
 * another rate is stretched to the first's.
 */
export function joinParts(parts, { gap = PART_GAP } = {}) {
  const list = (parts || []).filter((p) => p && p.samples && p.samples.length);
  if (!list.length) return { samples: new Float32Array(0), rate: Number(parts?.[0]?.rate) || 24000 };
  const rate = Number(list[0].rate) || 24000;
  const fitted = list.map((p) => stretch(p.samples, Number(p.rate) || rate, rate));
  const quiet = Math.round(gap * rate);
  const out = new Float32Array(fitted.reduce((n, s) => n + s.length, 0) + quiet * (fitted.length - 1));
  let at = 0;
  fitted.forEach((s, i) => {
    if (i) at += quiet;
    out.set(s, at);
    at += s.length;
  });
  return { samples: out, rate };
}

function stretch(samples, from, to) {
  const src = samples instanceof Float32Array ? samples : Float32Array.from(samples);
  if (from === to) return src;
  const n = Math.max(1, Math.round((src.length * to) / from));
  const out = new Float32Array(n);
  for (let i = 0; i < n; i++) {
    const x = (i * from) / to;
    const k = Math.floor(x);
    const f = x - k;
    out[i] = (src[k] ?? 0) * (1 - f) + (src[k + 1] ?? src[k] ?? 0) * f;
  }
  return out;
}
