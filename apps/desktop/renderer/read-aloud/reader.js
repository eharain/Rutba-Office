// The reader the apps share (C7): it takes pieces of text, each with where it
// came from and its language, splits them into sentences, reads them one by
// one and says which sentence is being read, so the app can highlight it.
//
// It speaks through the system's voices, as Read Aloud did before (the
// Windows voice stays the default), or, when the person has picked an added
// voice, hands each sentence to the speech engine add-on
// (`speech.say`, C6) and plays the samples it answers. Everything about how
// a voice turns words into sound is the engine's: the reader never sees a
// phoneme. When the engine fails, the rest of the session reads with the
// system's voice, and the reader says so once. When nothing on the computer
// reads a sentence's language, the system's voice still tries, and the
// state says which language it is (`unread`), so the bar can say why the
// words sound wrong or are not heard.
//
// A line with nothing to say (a rule, a bullet alone, characters nobody
// sees) is no sentence at all, and a line end the page's width made is a
// space (B181, speech-text.js).
//
// With an added voice (B96), a long sentence is handed over in pieces cut at
// its clauses, the pieces are made one after another AHEAD of the one
// playing (sound.js), the quiet at both ends of each is trimmed to a set
// length and the pause after it is set by what follows, never more than
// MAX_PAUSE. When the next sound is still being made the state says so
// (`preparing`), so the bar shows it instead of falling silent. With the
// system's voice the next sentence is queued behind the one being spoken,
// so the voice goes on to it without waiting for the window. A Windows voice
// is quiet for over a second between two sentences all the same, so it is
// handed them joined (asOneUtterance, sound.js) and the words it says it has
// come to tell which sentence is being read (B181).
//
// The reader measures how fast this computer makes each added voice's sound
// (B181). Faster than it plays, it starts with the first piece ready. Slower,
// it gathers enough first to read on to the end, or to the end of a
// paragraph, without a stop (gatherPlan, sound.js), and when that cannot be
// had in GATHER_MOST seconds the state says so (`slow`), so the bar can offer
// the Windows voice. It never changes the voice by itself for being slow.
// `warm()` has the engine load the voice before it is asked for a word.
//
// It remembers the voice chosen for each language, the speed, and how fast
// each voice was made here, in the profile.

import { msg } from '@rutba/office-ui';
import { PRONUNCIATIONS_KEY, applyPronunciations, hasWords, partsOfSentence, unwrapped } from '@rutba/office-shell/speech-text';
import { needsRuntime } from './runtime-note.js';
import { DEFAULT_VOICE_KEY, voiceFor as chooseVoice, unread } from './voice-choice.js';
import {
  AHEAD, AHEAD_MOST_SECONDS, CHARACTERS_A_SECOND, CLAUSE_AT, EASY_WORK, FIRST_CLAUSE_AT, GATHER_LONGEST, GATHER_MOST,
  SENTENCE_PAUSE, UTTERANCE_MOST, asOneUtterance, gatherNeed, gatherPlan, pauseAfter, soundEdges, trimmedWithPause,
} from './sound.js';
import { itemsFrom } from './start.js';

const VOICES_KEY = 'readAloud.voices';
export { DEFAULT_VOICE_KEY };
const SPEED_KEY = 'readAloud.speed';
/** Where the profile keeps how many seconds of work a second of each added voice's sound took here: { [voice]: seconds }. */
export const WORK_KEY = 'readAloud.work';
/** The engine lets its model go after ten idle minutes: asked to have it ready again a little before that. */
const WARM_FOR_MS = 9 * 60 * 1000;
export const SPEEDS = [0.75, 1, 1.25, 1.5, 1.75, 2];
/** A Windows voice that has said nothing of the words it has come to for this long is handed one sentence at a time, in ms. */
const WORDS_TOLD_MS = 3000;
/** How long the reader waits for sound before the bar says the next sentence is being prepared, in ms. */
export const PREPARING_AFTER_MS = 250;

/** The sentences of a text: { start, end, text } by character offsets, spaces left out. */
export function sentencesOf(text, language) {
  const s = String(text || '');
  const out = [];
  const push = (start, end) => {
    while (start < end && /\s/.test(s[start])) start += 1;
    while (end > start && /\s/.test(s[end - 1])) end -= 1;
    if (end > start) out.push({ start, end, text: s.slice(start, end) });
  };
  if (typeof Intl !== 'undefined' && Intl.Segmenter) {
    let seg;
    try {
      seg = new Intl.Segmenter(language || undefined, { granularity: 'sentence' });
    } catch {
      seg = new Intl.Segmenter(undefined, { granularity: 'sentence' });
    }
    for (const part of seg.segment(s)) push(part.index, part.index + part.segment.length);
    return out;
  }
  const re = /[^.!?۔؟。]+[.!?۔؟。]*/g;
  for (let m = re.exec(s); m; m = re.exec(s)) push(m.index, m.index + m[0].length);
  return out;
}

// The number or letter a list's line begins with, alone: "1.", "(b)". The words after it are the same sentence.
const LIST_NUMBER = /^\(?(?:\p{N}{1,3}|\p{L})[.)]$/u;
// The mark a list's line begins with and the space after it: never said, "asterisk" least of all.
const LIST_MARK = /^[-*+\u00b7\u2013\u2014\u2022\u2023\u2043\u2219\u25a0-\u25ff\u2713\u2714\u27a2\uf0a7\uf0b7][ \t\u00a0]+(?=\S)/u;

/**
 * The sentences of every piece, in order: { piece, source, language, start, end, text }, those with nothing to
 * say left out. A piece's line ends are spaces unless the line is one of its own (`unwrapped`); a piece can say
 * how short a line was ended by hand (`short`), or that every line is its own (`lines`). `base` is the number of
 * the first piece.
 */
export function itemsOf(pieces, base = 0) {
  const items = [];
  pieces.forEach((p, k) => {
    const text = p.lines ? String(p.text || '') : unwrapped(p.text || '', p.short === undefined ? {} : { short: p.short });
    const beginsLine = (at) => { const before = text.slice(Math.max(0, at - 40), at); return at === 0 || /\n\s*$/.test(before) || !text.slice(0, at).trim(); };
    let number = null; // a list's number waiting for its words
    for (const s of sentencesOf(text, p.language)) {
      let { start } = s;
      if (number && !text.slice(number.end, s.start).includes('\n')) start = number.start;
      else if (number) items.push({ piece: base + k, source: p.source, language: p.language || null, ...number });
      number = null;
      const mark = beginsLine(start) ? text.slice(start, s.end).match(LIST_MARK) : null;
      if (mark) start += mark[0].length;
      const said = { start, end: s.end, text: text.slice(start, s.end) };
      if (LIST_NUMBER.test(said.text) && beginsLine(start)) { number = said; continue; }
      if (hasWords(said.text)) items.push({ piece: base + k, source: p.source, language: p.language || null, ...said });
    }
    if (number) items.push({ piece: base + k, source: p.source, language: p.language || null, ...number });
  });
  return items;
}

/**
 * What an added voice is handed for each sentence: [{ item, piece, k, text }], a sentence over CLAUSE_AT in pieces
 * cut at its clauses. With `first`, the first sentence's first piece is cut shorter, so the reading starts sooner.
 * `base` is the number of the first sentence.
 */
export function partsOf(items, { first = false, base = 0 } = {}) {
  const out = [];
  items.forEach((it, i) => {
    let texts = partsOfSentence(it.text, { clause: CLAUSE_AT });
    if (first && i === 0) {
      const head = partsOfSentence(it.text, { clause: FIRST_CLAUSE_AT })[0];
      const rest = it.text.replace(/\s+/g, ' ').trim().slice(head.length);
      if (rest.trim()) texts = [head, ...partsOfSentence(rest, { clause: CLAUSE_AT })];
    }
    texts.forEach((text, k) => out.push({ item: base + i, piece: it.piece, k, text }));
  });
  return out;
}

/** A voice chosen: { kind: 'system', name } or { kind: 'added', id }. */
const sameVoice = (a, b) => a && b && a.kind === b.kind && (a.kind === 'added' ? a.id === b.id : a.name === b.name);

/**
 * @param {object} o
 * @param {object} o.shell          the window's bridge (store, and speech when an engine is added)
 * @param {SpeechSynthesis} [o.synth]
 * @param {() => AudioContext} [o.audio]
 * @param {(state: object) => void} [o.onState]   every change: { playing, paused, preparing, slow, index, count, item, voice, speed, said, unread, runtime }
 * @param {() => number} [o.now]     the time in seconds, to measure the work by
 */
export function createReader({ shell, synth = globalThis.speechSynthesis, audio = () => new AudioContext(), onState = () => {}, now = () => performance.now() / 1000 }) {
  let items = [];
  let parts = [];
  let firstPart = [];
  let index = 0;
  let playing = false;
  let paused = false;
  let preparing = false;
  let speed = 1;
  let voices = {};
  let engineFailed = false;
  let said = null;
  let token = 0;
  let ctx = null;
  let source = null;
  let onSentence = () => {};
  let onEnd = () => {};

  // Sound made ahead (B96): part index -> { promise, samples, rate, seconds, began, failed }. Made one after
  // another, at most AHEAD past the part playing (further by a voice made slowly, B181) and AHEAD_MOST_SECONDS
  // of sound held; `made.clear()` with a new `generation` drops it all on Stop, a new speed, a new voice or a
  // jump to what is not there (what the engine is still making then is let finish and left unused: its cancel
  // would stop every window's speech).
  const made = new Map();
  let generation = 0;
  let warming = Promise.resolve(); // the engine loading the voice: the first words are asked for behind it
  let last = warming;
  let at = 0; // the part playing, or waited for
  let gathered = -1; // the last part of the stretch that was gathered for: up to it, nothing is waited for on purpose
  let planned = false; // that stretch was chosen with this computer's pace known
  const forget = () => { generation += 1; made.clear(); last = warming; gathered = -1; };

  // How fast this computer makes each voice's sound (B181): voice -> { work, characters, fresh }, the seconds of
  // work a second of sound takes and the characters said in one at normal speed. `work` from the profile until
  // measured in this reader (`fresh`).
  const pace = new Map();
  let slow = false;
  let answeredAt = null; // when the engine last answered, in ms: long ago or never, and it loads its model first
  let wake = () => {}; // what waits for sound looks again
  const paceOf = (id) => { if (!pace.has(id)) pace.set(id, { work: null, characters: CHARACTERS_A_SECOND, fresh: false }); return pace.get(id); };
  const loaded = () => answeredAt !== null && Date.now() - answeredAt < WARM_FOR_MS;

  // More text to come while the start is read (a PDF's later pages): asked for by read({ more }).
  let reading = 0;
  let more = false;
  let pieceCount = 0;
  let waitingEnd = 0; // the token of a reading that has said all there is and waits for more
  let waitingSound = 0; // the token of a reading that waits for its sound
  let again = false; // the sound waited for was dropped while paused: the sentence is asked for again on resume

  // Windows voices (B181): those that do not say which word they have come to, and the sentences being spoken as one.
  const wordless = new Set();
  let onWindows = false; // told by the window's state, as the app's own frame has it
  let spoken = null; // { mine, end, queue }

  // The default voice (Voices and languages), and the added voices it is looked for among: read when the
  // reader is made and again each time a reading begins, so a default chosen since is the one used.
  let defaultId = '';
  let addedAll = [];
  let runtime = false; // voices are added and cannot speak here for want of Microsoft's runtime (runtime-note.js)
  // The pronunciation list (S32): an added voice has it applied where its words are said (the main process);
  // the system's voice has it applied here. Read again each time a reading begins.
  let words = [];
  const readDefault = () => Promise.all([
    shell.store?.get({ key: PRONUNCIATIONS_KEY, fallback: [] }).then((v) => { words = Array.isArray(v) ? v : []; }).catch(() => { words = []; }),
    shell.store?.get({ key: DEFAULT_VOICE_KEY, fallback: '' }).then((v) => { defaultId = typeof v === 'string' ? v : ''; }).catch(() => {}),
    Promise.resolve(shell.speech?.voices ? shell.speech.voices() : []).then((v) => { addedAll = Array.isArray(v) ? v.filter((x) => x && x.id) : []; runtime = false; }).catch((err) => { addedAll = []; runtime = needsRuntime(err); }),
  ]);

  const ready = Promise.all([
    readDefault(),
    Promise.resolve(shell.win?.state?.()).then((s) => { onWindows = s?.platform === 'win32'; }).catch(() => {}),
    shell.store?.get({ key: VOICES_KEY, fallback: {} }).then((v) => { voices = v && typeof v === 'object' ? v : {}; }).catch(() => {}),
    shell.store?.get({ key: SPEED_KEY, fallback: 1 }).then((v) => { if (SPEEDS.includes(Number(v))) speed = Number(v); }).catch(() => {}),
    shell.store?.get({ key: WORK_KEY, fallback: {} }).then((v) => {
      for (const [id, work] of Object.entries(v && typeof v === 'object' ? v : {})) if (Number(work) > 0 && !paceOf(id).fresh) paceOf(id).work = Number(work);
    }).catch(() => {}),
  ]);

  const systemVoices = () => {
    try { return synth?.getVoices?.() || []; } catch { return []; }
  };
  const state = () => {
    const item = items[index] || null;
    const voice = voiceFor(item?.language);
    const system = systemVoices();
    return { playing, paused, preparing, slow: slow && voice?.kind === 'added', index, count: items.length, item, voice, speed, said, listed: system.length, unread: unread({ language: item?.language, voice, system }), runtime };
  };
  const tell = () => onState(state());
  // The system lists its voices a moment after they are first asked for: asked for now, and told when they come.
  systemVoices();
  try { synth?.addEventListener?.('voiceschanged', () => { if (items.length) tell(); }); } catch { /* a synth with no events */ }

  /**
   * The voice for a language: the one the person chose for it in the bar (the system's own is a choice too),
   * else the default voice when it reads that language, else the system's own.
   */
  function voiceFor(language) {
    return chooseVoice({ chosen: voices, defaultId, added: addedAll, language, engineFailed });
  }

  /** The voices there are for a language: the system's, then the added ones that read it. */
  async function voicesFor(language) {
    const lang = String(language || '').toLowerCase();
    const base = lang.split('-')[0];
    const system = (synth?.getVoices?.() || [])
      .filter((v) => !lang || String(v.lang).toLowerCase().startsWith(base))
      .map((v) => ({ kind: 'system', name: v.name, label: v.name, language: v.lang }));
    let added = [];
    if (shell.speech?.voices && !engineFailed) {
      try {
        added = (await shell.speech.voices())
          .filter((v) => !lang || [v.language, ...(v.also || [])].some((l) => String(l).toLowerCase().startsWith(base)))
          .map((v) => ({ kind: 'added', id: v.id, label: v.name, language: v.language }));
      } catch {
        added = [];
      }
    }
    return [...system, ...added];
  }

  /** Whether the runtime is there now, looked at when the window comes to the front again; the voice reading stays as it is. */
  async function lookAgain() {
    if (!runtime) return;
    runtime = await shell.speech.voices().then(() => false, needsRuntime);
    if (!runtime) tell();
  }

  function stopSound() {
    token += 1;
    preparing = false;
    try {
      synth?.cancel?.();
    } catch {
      // nothing playing
    }
    try {
      source?.stop();
    } catch {
      // already stopped
    }
    source = null;
  }

  const addedAt = (p) => {
    const part = parts[p];
    const v = part ? voiceFor(items[part.item]?.language) : null;
    return v?.kind === 'added' ? v : null;
  };
  const heldSeconds = () => { let s = 0; for (const e of made.values()) s += e.seconds || 0; return s; };

  /** About how long part `p` plays, in seconds: from its characters until it is made. */
  const guessed = (p, id) => parts[p].text.length / (paceOf(id).characters * speed) + 0.2;

  /** What the engine took to make `entry`, learned from. */
  function learn(id, entry, text, wasLoaded) {
    const took = now() - entry.began;
    const { start, end } = soundEdges(entry.samples);
    entry.played = (end - start) / entry.rate;
    if (entry.played < 0.2) return;
    const known = paceOf(id);
    known.characters = (known.characters + text.length / (entry.played * speed)) / 2;
    const work = took / entry.played;
    // The first answer may have the loading of the model in it, which says nothing of the next: kept only when it is fast all the same.
    if (!wasLoaded && work > 1) return;
    known.work = known.fresh ? (known.work + work) / 2 : work;
    known.fresh = true;
  }

  /** How many parts past the one playing are made: AHEAD, or as much as may be held by a voice that is made slowly. */
  const furthest = (from, id) => ((paceOf(id).work ?? 0) > EASY_WORK ? parts.length : from + AHEAD);

  /** Asks the engine to have `v` loaded; what is asked for next waits behind it, so its time is not taken for that of the first words. */
  async function load(v, how = true) {
    if (loaded()) return;
    try {
      const out = await shell.speech.say({ text: '', voice: v.id, speed, warm: how });
      if (out?.warmed) answeredAt = Date.now();
    } catch { /* the reading itself says what is wrong */ }
  }

  /** Sound for the parts from `from` on, made one after another, within AHEAD_MOST_SECONDS. */
  function fill(from) {
    // The sentence before stays, so a step back is heard at once.
    const keep = Math.min(from, firstPart[Math.max(0, (parts[from]?.item ?? 0) - 1)] ?? from);
    for (const k of made.keys()) if (k < keep) made.delete(k);
    let ahead = 0;
    for (let p = from; p < parts.length; p++) {
      const v = addedAt(p);
      if (!v) return; // a sentence the system's voice reads: made when it is reached
      if (p > furthest(from, v.id)) return;
      if (p > from && (ahead >= AHEAD_MOST_SECONDS || heldSeconds() >= AHEAD_MOST_SECONDS)) return;
      ahead += made.get(p)?.seconds || guessed(p, v.id);
      if (made.has(p)) continue;
      const gen = generation;
      const entry = { seconds: 0 };
      const { text } = parts[p];
      let wasLoaded = false;
      const wanted = () => gen === generation && made.get(p) === entry;
      entry.promise = last.then(() => {
        if (!wanted()) return null;
        entry.began = now();
        wasLoaded = loaded();
        return shell.speech.say({ text, voice: v.id, speed });
      }).then((out) => {
        if (out) answeredAt = Date.now();
        if (!wanted()) return out;
        if (!out) throw new Error('no sound');
        entry.samples = out.samples instanceof Float32Array ? out.samples : new Float32Array(out.samples || []);
        entry.rate = out.rate || 24000;
        entry.seconds = entry.samples.length / entry.rate;
        learn(v.id, entry, text, wasLoaded);
        // What is played frees its room: more is made as it goes.
        queueMicrotask(() => { if (gen === generation) fill(at); });
        return out;
      });
      last = entry.promise.catch(() => {});
      made.set(p, entry);
      entry.promise.then(() => wake(), (err) => { entry.failed = err || new Error('no sound'); wake(); });
    }
  }

  /** The parts from `p` on as gatherPlan takes them: the work left on each and how long it plays, as far as may be held. */
  function rowsFrom(p, to = parts.length - 1) {
    const rows = [];
    let held = 0;
    // Not measured yet: all that is known is how long the one being made has taken, and the rest take no less.
    let atLeast = 0;
    for (const [k, e] of made) {
      const v = !e.samples && !e.failed && e.began !== undefined && loaded() ? addedAt(k) : null;
      const each = v ? (now() - e.began) / guessed(k, v.id) : 0;
      if (each > 1) atLeast = each;
    }
    for (let k = p; k <= to && k < parts.length && held < AHEAD_MOST_SECONDS; k++) {
      const v = addedAt(k);
      if (!v) break;
      const e = made.get(k);
      const pause = pauseAfter(parts, k, { more });
      const seconds = (e?.played ?? guessed(k, v.id)) + pause;
      let work = 0;
      if (!e?.samples && !e?.failed) {
        const spent = e?.began === undefined ? 0 : now() - e.began;
        const each = paceOf(v.id).work ?? atLeast;
        work = Math.max(each * seconds * 0.1, each * seconds - spent);
      }
      const next = parts[k + 1];
      rows.push({ work, seconds, after: !next || next.piece !== parts[k].piece ? 'paragraph' : next.item !== parts[k].item ? 'sentence' : 'clause' });
      held += seconds;
    }
    return rows;
  }

  /**
   * Waits until part `p` can be played: made, and, when the voice is made slower than it plays, enough made after
   * it to read on without a stop to the end of a stretch. False when the reading went elsewhere meanwhile.
   */
  async function soundFor(p, mine) {
    fill(p);
    const entry = made.get(p);
    const known = paceOf(addedAt(p).id);
    // Said while it is waited for, not after: how long the first piece has taken so far can be enough to know.
    const judge = (rows) => {
      const was = slow;
      if (gatherNeed(rows) > GATHER_MOST) slow = true;
      else if ((known.work ?? 1) < 0.8) slow = false;
      if (slow !== was) tell();
    };
    const plan = () => {
      const rows = rowsFrom(p);
      gathered = p + Math.max(0, gatherPlan(rows).end);
      planned = known.work !== null;
      judge(rows);
    };
    if (p <= gathered && planned && entry.samples && !paused) return entry;
    if (p > gathered || !entry.samples) plan();
    // A plan made before anything was measured is made again once it is. A shortage shorter than a pause is not waited for.
    const enough = () => { if (!planned && known.work !== null) plan(); return entry.samples && gatherNeed(rowsFrom(p, gathered)) < SENTENCE_PAUSE; };
    if (enough() && !paused) return entry;
    const began = now();
    waitingSound = mine;
    // Not ready yet: after a moment, the bar says it is being prepared.
    const shown = setTimeout(() => { if (mine === token) { preparing = true; tell(); } }, PREPARING_AFTER_MS);
    try {
      while (mine === token && !entry.failed && made.get(p) === entry) {
        if (!paused && enough()) return entry;
        if (!paused && entry.samples && now() - began > GATHER_LONGEST) {
          // Waited long enough: what there is is played, and the next stop is where it runs out, at a sentence's end if one comes before that.
          const rows = rowsFrom(p, gathered);
          let end = 0;
          let whole = -1;
          for (let k = 0; k < rows.length && (!k || gatherNeed(rows.slice(0, k + 1)) <= 0); k++) {
            end = k;
            if (rows[k].after !== 'clause') whole = k;
          }
          gathered = p + (whole < 0 ? end : whole);
          return entry;
        }
        await new Promise((go) => { const t = setTimeout(go, 200); wake = () => { clearTimeout(t); go(); }; });
        fill(p);
        if (mine === token) judge(rowsFrom(p));
      }
    } finally {
      clearTimeout(shown);
      if (waitingSound === mine) waitingSound = 0;
    }
    if (entry.failed && mine === token) throw entry.failed;
    return null;
  }

  /** What was learned of the voices' speed here, kept for the next reading. */
  function keepPace() {
    const known = Object.fromEntries([...pace].filter(([, v]) => v.work > 0).map(([id, v]) => [id, Math.round(v.work * 100) / 100]));
    if ([...pace.values()].some((v) => v.fresh)) shell.store?.set({ key: WORK_KEY, value: known })?.catch?.(() => {});
  }

  function fellBack(err) {
    engineFailed = true;
    forget();
    if (!said) {
      said = msg('read-aloud.reader.added-voice-stopped');
      tell();
    }
    return err;
  }

  /** Reads sentence `i` from its start. */
  function play(i) {
    if (i >= items.length) { playPart(parts.length); return; }
    playPart(firstPart[i] ?? parts.length);
  }

  /** Goes to sentence `i`: what is made of it and after it is kept, else what was being made is dropped for it. */
  function jump(i) {
    stopSound();
    if (!made.has(firstPart[i] ?? parts.length)) forget();
    gathered = -1;
    play(i);
  }

  /** More pieces after those being read; a reading that waits for them goes on. */
  function append(pieces) {
    const fresh = itemsOf(pieces, pieceCount);
    pieceCount += pieces.length;
    if (!fresh.length) return;
    const base = items.length;
    items = [...items, ...fresh];
    for (const part of partsOf(fresh, { base })) { if (part.k === 0) firstPart[part.item] = parts.length; parts.push(part); }
    tell(); // how many sentences there are now, for the bar, also while the reading is paused
    goOn();
  }

  /** The text there is has grown, or is all there will be: the sound ahead, and a reading that waits at its end. */
  function goOn() {
    if (waitingEnd && waitingEnd === token) { if (!paused) playPart(at); }
    else if (playing && addedAt(at)) fill(at);
    else if (spoken?.mine === token) spoken.queue();
  }

  async function playPart(p) {
    const mine = (token += 1);
    at = p;
    preparing = false;
    waitingEnd = 0;
    again = false;
    if (p >= parts.length && more) {
      // All there is so far is read and more is coming: waited for, not ended.
      waitingEnd = mine;
      playing = true;
      setTimeout(() => { if (mine === token && waitingEnd === mine) { preparing = true; tell(); } }, PREPARING_AFTER_MS);
      return;
    }
    if (p >= parts.length) {
      index = items.length;
      playing = false;
      paused = false;
      keepPace();
      tell();
      onEnd();
      return;
    }
    const part = parts[p];
    const i = part.item;
    const it = items[i];
    playing = true;
    paused = false;
    if (part.k === 0 || index !== i) {
      index = i;
      onSentence(it, i);
    }
    tell();
    const v = voiceFor(it.language);
    if (v?.kind === 'added') {
      try {
        const entry = await soundFor(p, mine);
        if (mine !== token || !entry) return;
        if (preparing) { preparing = false; tell(); }
        const samples = trimmedWithPause(entry.samples, entry.rate, { pause: pauseAfter(parts, p, { more }) });
        ctx ||= audio();
        const buffer = ctx.createBuffer(1, Math.max(1, samples.length), entry.rate);
        buffer.copyToChannel(samples, 0);
        source = ctx.createBufferSource();
        source.buffer = buffer;
        source.connect(ctx.destination);
        source.onended = () => { if (mine === token && !paused) playPart(p + 1); };
        source.start();
        fill(p);
        return;
      } catch (err) {
        if (mine !== token) return;
        preparing = false;
        fellBack(err);
      }
    }
    speakSystem(i, mine);
  }

  /** An utterance for sentence `i` with the system's voice; its end goes on to the next. */
  function utter(i, mine, queued) {
    const it = items[i];
    const v = voiceFor(it.language);
    const u = new SpeechSynthesisUtterance(applyPronunciations(it.text, words));
    const chosen = v?.kind === 'system' ? (synth.getVoices?.() || []).find((x) => x.name === v.name) : null;
    if (chosen) u.voice = chosen;
    if (it.language) u.lang = it.language;
    u.rate = speed;
    u.onend = () => {
      if (mine !== token || paused) return;
      const n = i + 1;
      if (queued.has(n)) {
        // The next is already with the voice, which goes straight on to it.
        at = firstPart[n] ?? parts.length;
        index = n;
        onSentence(items[n], n);
        tell();
        queueAfter(n, mine, queued);
      } else {
        play(n);
      }
    };
    u.onerror = () => { if (mine === token) { playing = false; tell(); } };
    return u;
  }

  /** The system's voice that reads sentence `i`, by name; '' for the system's own choice; null when an added voice reads it. */
  const systemNameAt = (i) => { const v = voiceFor(items[i].language); return v?.kind === 'added' ? null : v?.name || ''; };

  /** The reading has come to sentence `n`, which the system's voice already has. */
  function reached(n) {
    at = firstPart[n] ?? parts.length;
    index = n;
    onSentence(items[n], n);
    tell();
  }

  /**
   * Sentences from `i` on handed to a Windows voice as one utterance, as far as one voice and language reads them.
   * The next such run is queued behind it once its last sentence is reached, so text still arriving is in it.
   */
  function speakRun(i, mine) {
    const name = systemNameAt(i);
    const { language } = items[i];
    const texts = [];
    let length = 0;
    for (let n = i; n < items.length && length < UTTERANCE_MOST && items[n].language === language && systemNameAt(n) === name; n++) {
      texts.push(applyPronunciations(items[n].text, words));
      length += texts[texts.length - 1].length;
    }
    const { text, starts } = asOneUtterance(texts);
    const end = i + starts.length;
    const u = new SpeechSynthesisUtterance(text);
    const chosen = (synth.getVoices?.() || []).find((x) => x.name === name);
    if (chosen) u.voice = chosen;
    if (language) u.lang = language;
    u.rate = speed;
    let n = i;
    let told = false;
    let next = false;
    let watch = null;
    const queue = () => {
      if (next || n < end - 1 || end >= items.length || systemNameAt(end) === null || wordless.has(systemNameAt(end))) return;
      next = true;
      speakRun(end, mine);
    };
    u.onstart = () => {
      if (mine !== token) return;
      spoken = { mine, queue };
      if (index !== i) reached(i);
      queue();
      if (starts.length < 2) return;
      // A voice that never says where it is could not be followed: from this sentence on it has them one by one.
      const look = () => {
        if (mine !== token || told) return;
        if (paused) { watch = setTimeout(look, WORDS_TOLD_MS); return; }
        wordless.add(name);
        jump(index);
      };
      watch = setTimeout(look, WORDS_TOLD_MS);
    };
    u.onboundary = (e) => {
      if (mine !== token || !(e.charIndex >= 0)) return;
      if (!told) { told = true; clearTimeout(watch); }
      let k = n - i;
      while (k + 1 < starts.length && e.charIndex >= starts[k + 1]) k += 1;
      if (i + k === n) return;
      n = i + k;
      reached(n);
      queue();
    };
    u.onend = () => {
      clearTimeout(watch);
      if (mine === token && !paused && !next) play(end);
    };
    u.onerror = () => { clearTimeout(watch); if (mine === token) { playing = false; tell(); } };
    synth.speak(u);
  }

  /** The sentence after `i` handed to the system's voice now, behind `i`, when the system's voice reads it too. */
  function queueAfter(i, mine, queued) {
    const n = i + 1;
    if (n >= items.length || queued.has(n) || voiceFor(items[n].language)?.kind === 'added') return;
    queued.add(n);
    synth.speak(utter(n, mine, queued));
  }

  function speakSystem(i, mine) {
    if (!synth) {
      playing = false;
      said = msg('word.speech-not-available');
      tell();
      return;
    }
    if (onWindows && !wordless.has(systemNameAt(i))) { speakRun(i, mine); return; }
    const queued = new Set([i]);
    synth.speak(utter(i, mine, queued));
    queueAfter(i, mine, queued);
  }

  return {
    ready,
    voicesFor,
    voiceFor,
    state,
    lookAgain,
    /**
     * Reads pieces, [{ text, source, language }], from the first, or `from` ({ piece, offset }: where the
     * person's selection begins, S25) on to the end. `rest` is an async iterable of more pieces ([] each), for
     * text that takes time to fetch: they are read after these, their numbers going on from these.
     */
    async read(pieces, { onSentence: os = () => {}, onEnd: oe = () => {}, from = null, rest = null } = {}) {
      const asked = (reading += 1);
      await ready;
      await readDefault();
      if (asked !== reading) return false; // stopped, or another reading asked for, before this one began
      stopSound();
      slow = false;
      more = Boolean(rest);
      pieceCount = pieces.length;
      items = itemsFrom(itemsOf(pieces), from);
      parts = partsOf(items, { first: true });
      const v = items.length ? voiceFor(items[0].language) : null;
      if (v?.kind === 'added') warming = warming.then(() => load(v));
      forget();
      firstPart = [];
      parts.forEach((p, k) => { if (p.k === 0) firstPart[p.item] = k; });
      index = 0;
      onSentence = os;
      onEnd = oe;
      said = null;
      if (!items.length && !rest) {
        tell();
        oe();
        return false;
      }
      if (rest) {
        (async () => {
          try {
            for await (const batch of rest) {
              if (asked !== reading) return;
              append(batch || []);
            }
          } catch { /* what could be fetched is read */ }
          if (asked !== reading) return;
          more = false;
          goOn();
        })();
      }
      play(0);
      return true;
    },
    /**
     * Has the added voice that reads `language` loaded, for when Read aloud is opened and before a word is asked
     * for (B181): an empty text, which an engine that cannot do this answers at once. Asked for ahead of a
     * reading, the main process does not pass it on while the computer runs on its battery (engine-host.js).
     */
    async warm(language = null) {
      await ready;
      const v = voiceFor(language);
      if (v?.kind !== 'added' || typeof shell.speech?.say !== 'function') return;
      warming = warming.then(() => load(v, 'ahead'));
      await warming;
    },
    pause() {
      if (!playing || paused) return;
      paused = true;
      try { synth?.pause?.(); } catch { /* not speaking */ }
      ctx?.suspend?.().catch?.(() => {});
      tell();
    },
    resume() {
      if (!paused) return;
      paused = false;
      try { synth?.resume?.(); } catch { /* not speaking */ }
      ctx?.resume?.().catch?.(() => {});
      if (again) { stopSound(); play(index); return; }
      if (waitingEnd) goOn();
      wake();
      tell();
    },
    back() { jump(Math.max(0, index - 1)); },
    forward() { jump(Math.min(items.length, index + 1)); },
    stop() {
      reading += 1;
      more = false;
      stopSound();
      forget();
      keepPace();
      playing = false;
      paused = false;
      tell();
    },
    /** Voices and languages, where a voice is added: its own window. */
    voicesWindow() {
      try { shell.win?.create?.({ app: 'home', query: { voices: 1 } })?.catch?.(() => {}); } catch { /* no window to open one from */ }
    },
    /** A new speed, from the sentence being read. */
    async setSpeed(next) {
      if (!SPEEDS.includes(Number(next))) return;
      speed = Number(next);
      again = paused && waitingSound === token;
      forget();
      shell.store?.set({ key: SPEED_KEY, value: speed }).catch?.(() => {});
      if (playing && !paused) { stopSound(); play(index); } else tell();
    },
    /**
     * The voice for a language, from the sentence being read; null for the system's own, which is kept as a
     * choice ({ kind: 'system' }, no name) so that it stands over the default voice.
     */
    async setVoice(language, voice) {
      const key = String(language || '').toLowerCase() || '*';
      const next = voice || { kind: 'system' };
      if (sameVoice(voices[key], next)) return;
      voices = { ...voices, [key]: next };
      if (voice?.kind === 'added') engineFailed = false;
      slow = false;
      again = paused && waitingSound === token;
      forget();
      shell.store?.set({ key: VOICES_KEY, value: voices }).catch?.(() => {});
      if (playing && !paused) { stopSound(); play(index); } else tell();
    },
  };
}
