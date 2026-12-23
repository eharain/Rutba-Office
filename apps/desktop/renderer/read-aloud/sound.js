// How Read Aloud plays an added voice's sound (B96): the quiet a voice puts
// at both ends of what it says trimmed to a short, set length, and the pause
// after each piece set by what follows it, never longer than MAX_PAUSE; how
// far ahead of the piece playing the reader has sound made, so the next is
// ready when the one before ends; and, where the voice is made slower than it
// plays, how much is gathered before the reading goes on (B181), so it stops
// seldom and between paragraphs, not at every sentence.
//
// Pure: no DOM, no speech; samples in, samples out.

/** Below this, a sample is quiet (about -40 dB). */
export const QUIET_LEVEL = 0.01;
/** The quiet kept at each end of a piece's sound, in seconds. */
export const EDGE_QUIET = 0.04;
// Each pause is the quiet heard between the two sounds, the quiet kept at their ends counted in it (B181).
/** The pause after a piece of a long sentence cut at a clause, in seconds. */
export const CLAUSE_PAUSE = 0.12;
/** The pause between two sentences of one paragraph, in seconds. */
export const SENTENCE_PAUSE = 0.2;
/** The pause between two paragraphs (two pieces of text the app handed over), in seconds. */
export const PARAGRAPH_PAUSE = 0.35;
/** The most quiet the reader puts between any two sounds, in seconds: the one bound for everything. */
export const MAX_PAUSE = 0.35;
/** A sentence longer than this many characters is handed to the voice cut at its commas and other clause marks, so the first piece is ready sooner. */
export const CLAUSE_AT = 100;
/** The first sentence of a reading is cut at a clause past this many characters: its first sound is the one waited for (B181). */
export const FIRST_CLAUSE_AT = 55;
/** How many pieces are made ahead of the one playing, by a voice that is made faster than it plays. */
export const AHEAD = 3;
/** Made at more than this many seconds of work for a second of sound, a voice is worked on as far ahead as AHEAD_MOST_SECONDS allows. */
export const EASY_WORK = 0.5;
/** The most seconds of sound held made ahead, so a long reading never fills memory (about 11 MB at 24 kHz). */
export const AHEAD_MOST_SECONDS = 120;
/** The longest the reader means to gather for, in seconds: more than this for all that is left, and the voice is slow on this computer. */
export const GATHER_MOST = 8;
/** The most characters handed to a Windows voice as one utterance (Chromium takes 32,767). */
export const UTTERANCE_MOST = 30000;
/** A mark after which a Windows voice goes on by itself after a short pause: no comma is wanted after it. */
const GOES_ON = /[,;:\u060c\u061b\u3001]$/u;

/**
 * Sentences as one utterance for a Windows voice: { text, starts }, where each
 * begins as the voice counts, and only as many as fit in `most` characters
 * (one always).
 *
 * Between two sentences a Windows voice is quiet for about 1.1 seconds, the
 * same whether they are handed over one by one or together, and nothing in
 * its settings changes that. After a comma, or a full stop and a comma, it is
 * quiet for 0.31 to 0.33 (George, Hazel and Susan, B181), says the same
 * words, and says the end of a question no differently, so a comma is what
 * stands between two sentences here. A line end would bring the long quiet
 * back, so each is a space. The voice reads marks written as in a web page
 * (`<`, `&`), so those of the text are written out; it counts each of them as
 * the one character it stands for when it says which word it has come to.
 */
export function asOneUtterance(texts, { most = UTTERANCE_MOST } = {}) {
  let text = '';
  let plain = '';
  const starts = [];
  for (const t of texts) {
    // Half a character (a lone surrogate) is not one the voice can be handed.
    const words = String(t).replace(/\p{Cs}/gu, '').replace(/[\p{Cc}\s]+/gu, ' ').trim();
    const said = words.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const between = !starts.length ? '' : GOES_ON.test(plain) ? ' ' : ', ';
    if (starts.length && text.length + between.length + said.length > most) break;
    plain += between;
    starts.push(plain.length);
    plain += words;
    text += between + said;
  }
  return { text, starts };
}

/** The least sound, in seconds, worth stopping to gather for. */
export const GATHER_LEAST = 8;
/** A wait is ended after this many seconds, once there is anything to play, whatever was planned: a late start is worse than one more stop. */
export const GATHER_LONGEST = 8;
/** Work is counted this much longer than it was measured, for a computer that gets busier. */
export const WORK_MARGIN = 1.1;
/** Characters a voice says in a second at normal speed, before it has been heard. */
export const CHARACTERS_A_SECOND = 15;

/**
 * How long to wait before playing pieces one after another, so that none is
 * waited for in the middle: each { work, seconds }, the work still to do on
 * it and how long it plays, both in seconds. The pieces are made in order,
 * one at a time, while those before them play. 0 or less: start now.
 */
export function gatherNeed(rows) {
  let work = 0;
  let played = 0;
  let need = -Infinity;
  for (const r of rows) {
    work += r.work * WORK_MARGIN;
    need = Math.max(need, work - played);
    played += r.seconds;
  }
  return need;
}

/**
 * What to gather before going on: { end, need }, the last piece of the
 * stretch that will play without a wait and how long to wait for it.
 * Everything, when that takes no longer than `most`; else as far as the last
 * paragraph's end that can be had in that time, else the last sentence's,
 * else the first of either that is worth stopping for (`least` seconds of
 * sound). Each row says what comes `after` it: 'clause', 'sentence' or
 * 'paragraph'.
 */
export function gatherPlan(rows, { most = GATHER_MOST, least = GATHER_LEAST } = {}) {
  let work = 0;
  let played = 0;
  let need = -Infinity;
  let paragraph = null;
  let sentence = null;
  let first = null;
  for (let i = 0; i < rows.length; i++) {
    work += rows[i].work * WORK_MARGIN;
    need = Math.max(need, work - played);
    played += rows[i].seconds;
    if (rows[i].after === 'clause' || played < least) continue;
    const here = { end: i, need };
    first ||= here;
    if (need > most) break;
    if (rows[i].after === 'paragraph') paragraph = here;
    else sentence = here;
  }
  const whole = { end: rows.length - 1, need: gatherNeed(rows) };
  return whole.need <= most ? whole : paragraph || sentence || first || whole;
}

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
 * Samples with the quiet at both ends cut to `keep` seconds, and enough
 * quiet after for `pause` seconds (held to MAX_PAUSE) to be heard before the
 * next sound, the quiet kept at this one's end and the next one's start
 * counted. Samples with no sound in them play as nothing: no pause is added
 * for words nobody hears (B181). Answers a new Float32Array.
 */
export function trimmedWithPause(samples, rate, { keep = EDGE_QUIET, pause = 0, level = QUIET_LEVEL } = {}) {
  const src = samples instanceof Float32Array ? samples : Float32Array.from(samples || []);
  const r = Number(rate) || 24000;
  const k = Math.round(Math.max(0, keep) * r);
  const { start, end } = soundEdges(src, level);
  if (end <= start) return new Float32Array(0);
  const from = Math.max(0, start - k);
  const to = Math.min(src.length, end + k);
  const after = Math.max(0, Math.round(Math.max(0, Math.min(MAX_PAUSE, Number(pause) || 0)) * r) - 2 * k);
  const out = new Float32Array((to - from) + after);
  out.set(src.subarray(from, to), 0);
  return out;
}

/**
 * The pause after part `p` of a reading's parts ({ item, piece } each): a
 * clause's within a sentence, a sentence's within a paragraph, a
 * paragraph's between pieces of text, none after the last (a paragraph's
 * when `more` text is still to come).
 */
export function pauseAfter(parts, p, { more = false } = {}) {
  const a = parts[p];
  const b = parts[p + 1];
  if (!a || (!b && !more)) return 0;
  if (!b) return PARAGRAPH_PAUSE;
  if (a.item === b.item) return CLAUSE_PAUSE;
  if (a.piece === b.piece) return SENTENCE_PAUSE;
  return PARAGRAPH_PAUSE;
}
