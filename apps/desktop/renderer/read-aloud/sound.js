// How Read Aloud plays an added voice's sound (B96): the quiet a voice puts
// at both ends of what it says trimmed to a short, set length, and the pause
// after each piece set by what follows it, never longer than MAX_PAUSE; and
// how far ahead of the piece playing the reader has sound made, so the next
// is ready when the one before ends.
//
// Pure: no DOM, no speech; samples in, samples out.

/** Below this, a sample is quiet (about -40 dB). */
export const QUIET_LEVEL = 0.01;
/** The quiet kept at each end of a piece's sound, in seconds. */
export const EDGE_QUIET = 0.04;
/** The pause after a piece of a long sentence cut at a clause, in seconds. */
export const CLAUSE_PAUSE = 0.12;
/** The pause between two sentences of one paragraph, in seconds. */
export const SENTENCE_PAUSE = 0.3;
/** The pause between two paragraphs (two pieces of text the app handed over), in seconds. */
export const PARAGRAPH_PAUSE = 0.55;
/** The most any pause the reader puts between sounds may be, in seconds. */
export const MAX_PAUSE = 0.6;
/** A sentence longer than this many characters is handed to the voice cut at its commas and other clause marks, so the first piece is ready sooner. */
export const CLAUSE_AT = 100;
/** How many pieces are made ahead of the one playing. */
export const AHEAD = 3;
/** The most seconds of sound held made ahead, so a long reading never fills memory (about 11 MB at 24 kHz). */
export const AHEAD_MOST_SECONDS = 120;

/** Where the sound starts and ends, past the quiet: { start, end } in samples. */
export function soundEdges(samples, level = QUIET_LEVEL) {
  const s = samples || [];
  let start = 0;
  while (start < s.length && !(Math.abs(s[start]) >= level)) start += 1;
  let end = s.length;
  while (end > start && !(Math.abs(s[end - 1]) >= level)) end -= 1;
  return { start, end };
}

/**
 * Samples with the quiet at both ends cut to `keep` seconds, and `pause`
 * seconds of quiet after (held to MAX_PAUSE). Sound with no sound in it at
 * all is the pause alone. Answers a new Float32Array.
 */
export function trimmedWithPause(samples, rate, { keep = EDGE_QUIET, pause = 0, level = QUIET_LEVEL } = {}) {
  const src = samples instanceof Float32Array ? samples : Float32Array.from(samples || []);
  const r = Number(rate) || 24000;
  const k = Math.round(Math.max(0, keep) * r);
  const { start, end } = soundEdges(src, level);
  const from = Math.max(0, start - k);
  const to = end > start ? Math.min(src.length, end + k) : from;
  const after = Math.round(Math.max(0, Math.min(MAX_PAUSE, Number(pause) || 0)) * r);
  const out = new Float32Array((to - from) + after);
  out.set(src.subarray(from, to), 0);
  return out;
}

/**
 * The pause after part `p` of a reading's parts ({ item, piece } each): a
 * clause's within a sentence, a sentence's within a paragraph, a
 * paragraph's between pieces of text, none after the last.
 */
export function pauseAfter(parts, p) {
  const a = parts[p];
  const b = parts[p + 1];
  if (!a || !b) return 0;
  if (a.item === b.item) return CLAUSE_PAUSE;
  if (a.piece === b.piece) return SENTENCE_PAUSE;
  return PARAGRAPH_PAUSE;
}
