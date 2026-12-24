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

// What gives a line something to say (B181). A letter or a number does, and so
// does a mark a voice reads as a word when it stands alone: &, +, %, @, #, =,
// a currency sign, a degree sign, a trade mark, a tick or a face. A rule
// (---, ***, ____, =====), a bullet, a box and characters nobody sees do not,
// even where a Windows voice would say "asterisk" or "black small square".
const LETTER_OR_NUMBER = /[\p{L}\p{N}]/u;
const READ_AS_WORDS = /[&+%@#=\u00d7\u00f7\u00b0\u00a9\u00ae\p{Sc}\p{Extended_Pictographic}]/gu;
const DECORATION = /[\u25a0-\u25ff\u2b1b\u2b1c\u2b1d\u2b1e]/u; // squares, triangles and circles: bullets, not words
/** The most marks a line of marks holds and is still read: more of them is a rule drawn across the page. */
const MARKS_READ_MOST = 3;

/** Has this text anything a voice says? */
export function hasWords(text) {
  const s = String(text ?? '');
  if (LETTER_OR_NUMBER.test(s)) return true;
  const marks = (s.match(READ_AS_WORDS) || []).filter((m) => !DECORATION.test(m));
  if (!marks.length || marks.length > MARKS_READ_MOST) return false;
  return marks.length < 2 || new Set(marks).size > 1;
}

/** A line that begins a list's own line: a bullet or a dash, or a number or one letter with its point or bracket, then a space. */
const LIST_LINE = /^[ \t\u00a0]*(?:[-*+\u00b7\u2013\u2014\u2022\u2023\u2043\u2219\u25a0-\u25ff\u2713\u2714\u27a2\uf0a7\uf0b7]|\(?(?:\p{N}{1,3}|\p{L})[.)])[ \t\u00a0]+\S/u;
/** A line shorter than this, with a capital or a number after it, was ended there by the person (an address), not by the page's edge. */
export const WRAPPED_LINE_LEAST = 40;

/**
 * A paragraph's text with the line ends the page's width made turned into
 * spaces, one character for one, so every offset into it stays right (B181).
 * A line of its own keeps its line end: a list's line, the one after a blank
 * line, and one that follows a line shorter than `short` without going on in
 * small letters (an address). `short` 0 keeps the lists' lines alone.
 */
export function unwrapped(text, { short = WRAPPED_LINE_LEAST } = {}) {
  const s = String(text ?? '').replace(/\r(?=\n)/g, ' ').replace(/[\r\v\u2028\u2029]/g, '\n');
  if (!s.includes('\n')) return s;
  const lines = s.split('\n');
  let out = lines[0];
  for (let i = 1; i < lines.length; i++) {
    const before = lines[i - 1].trim();
    const line = lines[i];
    const own = !before || !line.trim() || LIST_LINE.test(line) || (before.length < short && !/^\s*\p{Ll}/u.test(line));
    out += (own ? '\n' : ' ') + line;
  }
  return out;
}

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
 *
 * With `clause` shorter than `most`, a sentence longer than `clause` is also
 * cut at its clause marks, so its first piece is short and quick to make
 * (Read aloud, B96); a sentence with no clause mark is cut only past `most`.
 */
export function partsOfSentence(sentence, { most = PART_MOST, clause = most } = {}) {
  let rest = String(sentence ?? '').replace(/\s+/g, ' ').trim();
  const out = [];
  while (rest.length > Math.min(clause, most)) {
    const head = rest.slice(0, most + 1);
    let cut = -1;
    let past = -1;
    CLAUSE_END.lastIndex = 0;
    for (let m = CLAUSE_END.exec(head); m; m = CLAUSE_END.exec(head)) {
      const end = m.index + m[0].length;
      // A clause of a few letters, before or after the cut, is not worth a pause of its own.
      if (end < 12 || end > most || rest.length - end < 12) continue;
      if (end <= clause) cut = end;
      else if (past < 0) past = end;
    }
    if (cut < 0) cut = past;
    if (cut < 0 && rest.length <= most) break;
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

// The pronunciation list (S32): words said another way, kept in the profile
// under PRONUNCIATIONS_KEY as [{ word, say, matchCase }]. Applied to the
// words handed to a voice only: what is on the screen is never changed.

/** Where the profile keeps the list. */
export const PRONUNCIATIONS_KEY = 'speech.pronunciations';
/** The most entries kept, and the most characters in a word or in how it is said. */
export const PRONUNCIATIONS_MOST = 2000;
export const PRONUNCIATION_LENGTH_MOST = 200;

const W = /[\p{L}\p{N}\p{M}]/u;
// A mark that joins two words into one token: "BD-252", "216.87", "it's", "a/b", "x_y", "me@here".
const JOINER = new RegExp(`[-.'${String.fromCharCode(0x2019)}_/@&+:]`, 'u');
// A currency sign or the like stuck to a number belongs to it: "£216" is not the word "216".
const STUCK = /[\p{Sc}#%]/u;
const isW = (c) => c !== undefined && W.test(c);
const isDigit = (c) => c !== undefined && /\p{Nd}/u.test(c);

/** The list as it is kept: words and sayings trimmed, empty ones left out, one entry a word (the last wins). */
export function cleanPronunciations(list) {
  const out = new Map();
  for (const e of Array.isArray(list) ? list : []) {
    const word = String(e?.word ?? '').replace(/\s+/g, ' ').trim().slice(0, PRONUNCIATION_LENGTH_MOST);
    const say = String(e?.say ?? '').replace(/\s+/g, ' ').trim().slice(0, PRONUNCIATION_LENGTH_MOST);
    if (!word || !say) continue;
    const matchCase = e?.matchCase === true;
    const key = matchCase ? `=${word}` : `~${word.toLowerCase()}`;
    out.delete(key);
    out.set(key, { word, say, matchCase });
  }
  return [...out.values()].slice(-PRONUNCIATIONS_MOST);
}

/** Whether the word may start at `i` in `s`: not inside or joined to another word, nor stuck to a sign. */
function startsWord(s, i) {
  const a = s[i - 1];
  if (a === undefined) return true;
  if (isW(a) || STUCK.test(a)) return false;
  if (JOINER.test(a) && (isW(s[i - 2]) || STUCK.test(s[i - 2] ?? ''))) return false;
  // A thousands comma: "1,216" is one number.
  if (a === ',' && isDigit(s[i - 2]) && isDigit(s[i])) return false;
  return true;
}

/** Whether the word may end at `j` in `s` (j is the index after its last character). */
function endsWord(s, j) {
  const b = s[j];
  if (b === undefined) return true;
  if (isW(b) || b === '%') return false;
  if (JOINER.test(b) && isW(s[j + 1])) return false;
  if (b === ',' && isDigit(s[j - 1]) && isDigit(s[j + 1])) return false;
  return true;
}

/**
 * The text as the voice is to say it: each word on the list, matched whole
 * (never inside a longer word, nor a part of "BD-252", "216.87" or "£216"),
 * as written when the entry says to match case and in any case otherwise,
 * replaced by how it is said. The longest entry that fits wins; what is put
 * in is not looked at again.
 */
export function applyPronunciations(text, list) {
  const s = String(text ?? '');
  const entries = cleanPronunciations(list);
  if (!entries.length || !s) return s;
  // By first character (lower case), the longest first.
  const byFirst = new Map();
  for (const e of entries) {
    const k = e.word[0].toLowerCase();
    if (!byFirst.has(k)) byFirst.set(k, []);
    byFirst.get(k).push(e);
  }
  for (const l of byFirst.values()) l.sort((x, y) => y.word.length - x.word.length || Number(y.matchCase) - Number(x.matchCase));
  let out = '';
  let i = 0;
  while (i < s.length) {
    const cands = startsWord(s, i) ? byFirst.get(s[i].toLowerCase()) : null;
    let hit = null;
    if (cands) {
      for (const e of cands) {
        const piece = s.slice(i, i + e.word.length);
        const same = e.matchCase ? piece === e.word : piece.toLowerCase() === e.word.toLowerCase();
        if (same && endsWord(s, i + e.word.length)) { hit = e; break; }
      }
    }
    if (hit) {
      out += hit.say;
      i += hit.word.length;
    } else {
      out += s[i];
      i += 1;
    }
  }
  return out;
}

/** The list as a plain file a person can read and edit: a line a word, "word = how it is said". */
export function pronunciationsToText(list) {
  const lines = [
    '# Pronunciations for Rutba Office: one word a line, then = and how it is said.',
    '# A line ending in (match case) is used only where the word is written exactly so.',
  ];
  for (const e of cleanPronunciations(list)) lines.push(`${e.word} = ${e.say}${e.matchCase ? ' (match case)' : ''}`);
  return `${lines.join('\n')}\n`;
}

/** A plain file read back: [{ word, say, matchCase }]; lines starting with # and lines with no = are passed over. */
export function pronunciationsFromText(text) {
  const out = [];
  const s = String(text ?? '');
  for (const raw of (s.charCodeAt(0) === 0xfeff ? s.slice(1) : s).split(/\r\n?|\n/)) {
    const line = raw.trim();
    if (!line || line.startsWith('#')) continue;
    const at = line.indexOf('=');
    if (at <= 0) continue;
    let say = line.slice(at + 1).trim();
    const matchCase = /\(match case\)$/i.test(say);
    if (matchCase) say = say.replace(/\(match case\)$/i, '').trim();
    out.push({ word: line.slice(0, at).trim(), say, matchCase });
  }
  return cleanPronunciations(out);
}

/**
 * What a voice is handed for a text of any length: the list applied, then
 * cut into pieces it says one after another (no piece longer than PART_MOST
 * characters unless one word is). Nothing is cut short or left out.
 */
export function spokenParts(text, { list = [], language, most = PART_MOST } = {}) {
  return speakableParts(applyPronunciations(text, list), { most, language });
}

/**
 * One `say` as the voice is handed it (S32, B98), where the main process
 * serves an added voice: the pronunciation list (`words()`, read at each
 * call) applied, and a long text cut at its sentences and clauses into
 * pieces said one after another by `say` and joined again. So no line is cut
 * short or refused for its length, and no one piece keeps the voice busy for
 * long. A text of one piece goes as it is; an answer the engine marks
 * cancelled is passed back as it is, for the caller to ask again.
 */
export async function sayInParts(say, args, words = () => []) {
  const a = args && typeof args === 'object' ? args : {};
  if (typeof a.text !== 'string') return say(a);
  let list = [];
  try { list = words() || []; } catch { list = []; }
  const parts = spokenParts(a.text, { list, language: a.language });
  if (parts.length <= 1) return say({ ...a, text: parts[0] ?? a.text });
  const outs = [];
  for (const text of parts) {
    const out = await say({ ...a, text });
    if (out?.cancelled) return out;
    outs.push({ samples: out?.samples instanceof Float32Array ? out.samples : new Float32Array(out?.samples || []), rate: out?.rate || 24000, spelt: out?.spelt });
  }
  const joined = joinParts(outs);
  const spelt = outs.flatMap((o) => (Array.isArray(o.spelt) ? o.spelt : []));
  return spelt.length ? { ...joined, spelt } : joined;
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
