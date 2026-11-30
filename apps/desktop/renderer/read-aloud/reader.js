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
// With an added voice (B96), a long sentence is handed over in pieces cut at
// its clauses, the pieces are made one after another AHEAD of the one
// playing (sound.js), the quiet at both ends of each is trimmed to a set
// length and the pause after it is set by what follows, never more than
// MAX_PAUSE. When the next sound is still being made the state says so
// (`preparing`), so the bar shows it instead of falling silent. With the
// system's voice the next sentence is queued behind the one being spoken,
// so the voice goes on to it without waiting for the window.
//
// It remembers the voice chosen for each language, and the speed, in the
// profile.

import { msg } from '@rutba/office-ui';
import { PRONUNCIATIONS_KEY, applyPronunciations, partsOfSentence } from '@rutba/office-shell/speech-text';
import { DEFAULT_VOICE_KEY, voiceFor as chooseVoice, unread } from './voice-choice.js';
import { AHEAD, AHEAD_MOST_SECONDS, CLAUSE_AT, pauseAfter, trimmedWithPause } from './sound.js';
import { itemsFrom } from './start.js';

const VOICES_KEY = 'readAloud.voices';
export { DEFAULT_VOICE_KEY };
const SPEED_KEY = 'readAloud.speed';
export const SPEEDS = [0.75, 1, 1.25, 1.5, 1.75, 2];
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

/** The sentences of every piece, in order: { piece, source, language, start, end, text }. */
export function itemsOf(pieces) {
  const items = [];
  pieces.forEach((p, piece) => {
    for (const sentence of sentencesOf(p.text, p.language)) items.push({ piece, source: p.source, language: p.language || null, ...sentence });
  });
  return items;
}

/** What an added voice is handed for each sentence: [{ item, piece, k, text }], a sentence over CLAUSE_AT in pieces cut at its clauses. */
export function partsOf(items) {
  const out = [];
  items.forEach((it, item) => partsOfSentence(it.text, { clause: CLAUSE_AT }).forEach((text, k) => out.push({ item, piece: it.piece, k, text })));
  return out;
}

/** A voice chosen: { kind: 'system', name } or { kind: 'added', id }. */
const sameVoice = (a, b) => a && b && a.kind === b.kind && (a.kind === 'added' ? a.id === b.id : a.name === b.name);

/**
 * @param {object} o
 * @param {object} o.shell          the window's bridge (store, and speech when an engine is added)
 * @param {SpeechSynthesis} [o.synth]
 * @param {() => AudioContext} [o.audio]
 * @param {(state: object) => void} [o.onState]   every change: { playing, paused, preparing, index, count, item, voice, speed, said, unread }
 */
export function createReader({ shell, synth = globalThis.speechSynthesis, audio = () => new AudioContext(), onState = () => {} }) {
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

  // Sound made ahead (B96): part index -> { promise, samples, rate, seconds }. Made one after another, at
  // most AHEAD past the part playing and AHEAD_MOST_SECONDS of sound held; `made.clear()` with a new
  // `generation` drops it all on Stop, a jump, a new speed or a new voice (what the engine is still making
  // then is let finish and left unused: its cancel would stop every window's speech).
  const made = new Map();
  let generation = 0;
  let last = Promise.resolve();
  let at = 0; // the part playing, or waited for
  const forget = () => { generation += 1; made.clear(); last = Promise.resolve(); };

  // The default voice (Voices and languages), and the added voices it is looked for among: read when the
  // reader is made and again each time a reading begins, so a default chosen since is the one used.
  let defaultId = '';
  let addedAll = [];
  // The pronunciation list (S32): an added voice has it applied where its words are said (the main process);
  // the system's voice has it applied here. Read again each time a reading begins.
  let words = [];
  const readDefault = () => Promise.all([
    shell.store?.get({ key: PRONUNCIATIONS_KEY, fallback: [] }).then((v) => { words = Array.isArray(v) ? v : []; }).catch(() => { words = []; }),
    shell.store?.get({ key: DEFAULT_VOICE_KEY, fallback: '' }).then((v) => { defaultId = typeof v === 'string' ? v : ''; }).catch(() => {}),
    Promise.resolve(shell.speech?.voices ? shell.speech.voices() : []).then((v) => { addedAll = Array.isArray(v) ? v.filter((x) => x && x.id) : []; }).catch(() => { addedAll = []; }),
  ]);

  const ready = Promise.all([
    readDefault(),
    shell.store?.get({ key: VOICES_KEY, fallback: {} }).then((v) => { voices = v && typeof v === 'object' ? v : {}; }).catch(() => {}),
    shell.store?.get({ key: SPEED_KEY, fallback: 1 }).then((v) => { if (SPEEDS.includes(Number(v))) speed = Number(v); }).catch(() => {}),
  ]);

  const systemVoices = () => {
    try { return synth?.getVoices?.() || []; } catch { return []; }
  };
  const state = () => {
    const item = items[index] || null;
    const voice = voiceFor(item?.language);
    return { playing, paused, preparing, index, count: items.length, item, voice, speed, said, unread: unread({ language: item?.language, voice, system: systemVoices() }) };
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

  /** Sound for the parts from `from` on, made one after another: AHEAD of it at most, within AHEAD_MOST_SECONDS. */
  function fill(from) {
    for (const k of made.keys()) if (k < from) made.delete(k);
    for (let p = from; p < parts.length && p <= from + AHEAD; p++) {
      if (made.has(p)) continue;
      const v = addedAt(p);
      if (!v) return; // a sentence the system's voice reads: made when it is reached
      if (p > from && heldSeconds() >= AHEAD_MOST_SECONDS) return;
      const gen = generation;
      const entry = { seconds: 0 };
      const { text } = parts[p];
      entry.promise = last.then(() => (gen === generation ? shell.speech.say({ text, voice: v.id, speed }) : null)).then((out) => {
        if (gen !== generation || !out) return out;
        entry.samples = out.samples instanceof Float32Array ? out.samples : new Float32Array(out.samples || []);
        entry.rate = out.rate || 24000;
        entry.seconds = entry.samples.length / entry.rate;
        // What is played frees its room: more is made as it goes.
        queueMicrotask(() => { if (gen === generation) fill(at); });
        return out;
      });
      entry.promise.catch(() => {});
      last = entry.promise.catch(() => {});
      made.set(p, entry);
    }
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

  async function playPart(p) {
    const mine = (token += 1);
    at = p;
    preparing = false;
    if (p >= parts.length) {
      index = items.length;
      playing = false;
      paused = false;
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
        fill(p);
        const entry = made.get(p);
        let shown = null;
        if (!entry?.samples) {
          // Not made yet: after a moment, the bar says it is being prepared.
          shown = setTimeout(() => { if (mine === token && !entry?.samples) { preparing = true; tell(); } }, PREPARING_AFTER_MS);
        }
        const out = await entry.promise;
        clearTimeout(shown);
        if (mine !== token) return;
        if (!entry.samples) throw new Error('no sound');
        if (preparing) { preparing = false; tell(); }
        ctx ||= audio();
        const samples = trimmedWithPause(entry.samples, entry.rate, { pause: pauseAfter(parts, p) });
        const buffer = ctx.createBuffer(1, Math.max(1, samples.length), out?.rate || entry.rate || 24000);
        buffer.copyToChannel(samples, 0);
        source = ctx.createBufferSource();
        source.buffer = buffer;
        source.connect(ctx.destination);
        source.onended = () => { if (mine === token && !paused) { made.delete(p); playPart(p + 1); } };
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
    const queued = new Set([i]);
    synth.speak(utter(i, mine, queued));
    queueAfter(i, mine, queued);
  }

  return {
    ready,
    voicesFor,
    voiceFor,
    state,
    /**
     * Reads pieces, [{ text, source, language }], from the first, or `from` ({ piece, offset }: where the
     * person's selection begins, S25) on to the end.
     */
    async read(pieces, { onSentence: os = () => {}, onEnd: oe = () => {}, from = null } = {}) {
      await ready;
      await readDefault();
      stopSound();
      forget();
      items = itemsFrom(itemsOf(pieces), from);
      parts = partsOf(items);
      firstPart = [];
      parts.forEach((p, k) => { if (p.k === 0) firstPart[p.item] = k; });
      index = 0;
      onSentence = os;
      onEnd = oe;
      said = null;
      if (!items.length) {
        tell();
        oe();
        return false;
      }
      play(0);
      return true;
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
      tell();
    },
    back() {
      stopSound();
      forget();
      play(Math.max(0, index - 1));
    },
    forward() {
      stopSound();
      forget();
      play(Math.min(items.length, index + 1));
    },
    stop() {
      stopSound();
      forget();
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
      forget();
      shell.store?.set({ key: VOICES_KEY, value: voices }).catch?.(() => {});
      if (playing && !paused) { stopSound(); play(index); } else tell();
    },
  };
}
