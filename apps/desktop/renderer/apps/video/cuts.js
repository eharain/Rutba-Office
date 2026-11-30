// Several cuts in one Export (S40): one project made into several films at
// once, as silent, with each voice, tall and short. A sound clip may belong
// to a voice track ("Urdu", "English"): the clips of one voice and those of
// another are the project's alternative voices. A cut is a name, where it
// is going (an Export destination: the tall one is Vertical), the sound
// heard (all of it, none, only what is not a voice, or one voice with the
// rest) and how much of the film (the whole, In to Out, or its first so many
// seconds). The cuts are kept in the project, so the same three builds are
// one Export a day. Each is written beside the first file asked for, its
// name after the film's: "Launch (Urdu).mp4".

import { t } from '@rutba/office-ui/messages';
import { projectDuration } from '@rutba/studio/project';

/** How much of the film a cut is. */
export const CUT_LENGTHS = ['all', 'range', 'first'];

/** The first so many seconds a short cut starts at. */
export const SHORT_SECONDS = 60;

/** The most cuts one Export writes. */
export const MAX_CUTS = 12;

const tidyVoice = (v) => String(v ?? '').replace(/\s+/g, ' ').trim().slice(0, 40);

/** The voice tracks a project's sound clips belong to, in the order they first sound. */
export function voiceTracks(doc) {
  const seen = new Map();
  for (const p of doc?.patches || []) {
    if (p?.type !== 'sound') continue;
    const v = tidyVoice(p.voice);
    if (!v) continue;
    const at = p.timing ? p.timing.start : 0;
    if (!seen.has(v) || at < seen.get(v)) seen.set(v, at);
  }
  return [...seen.entries()].sort((a, b) => a[1] - b[1] || a[0].localeCompare(b[0])).map(([v]) => v);
}

/** A sound clip put in a voice track, or taken out of one (an empty name). */
export function setVoice(doc, ids, voice) {
  const want = new Set(ids);
  // Kept as typed (a space typed between two words stays); tidied where it is read.
  const v = tidyVoice(voice) ? String(voice).slice(0, 40) : '';
  return {
    ...doc,
    patches: doc.patches.map((p) => {
      if (!want.has(p.id) || p.type !== 'sound') return p;
      if (v) return { ...p, voice: v };
      const { voice: _gone, ...rest } = p;
      return rest;
    }),
  };
}

/** The sound clips on the same sound track as `id`: what "the whole track" puts in a voice. */
export function soundOnLane(doc, id) {
  const clip = (doc?.patches || []).find((p) => p.id === id);
  if (!clip || clip.type !== 'sound') return [];
  const lane = Math.round(Number(clip.lane) || 0);
  return doc.patches.filter((p) => p.type === 'sound' && Math.round(Number(p.lane) || 0) === lane).map((p) => p.id);
}

/** The sound a cut may have: { value, label } each. */
export function soundChoices(doc) {
  const voices = voiceTracks(doc);
  const out = [
    { value: 'all', label: voices.length > 1 ? t('video.cuts.all-sound-every') : t('video.cuts.all-the-sound') },
    { value: 'none', label: t('video.cuts.no-sound') },
  ];
  if (voices.length) {
    out.push({ value: 'music', label: t('video.cuts.no-voice-other') });
    for (const v of voices) out.push({ value: `voice:${v}`, label: t('video.cuts.voice-voice-other', { voice: v }) });
  }
  return out;
}

const VALID_SOUND = (s) => s === 'all' || s === 'none' || s === 'music' || (typeof s === 'string' && s.startsWith('voice:') && tidyVoice(s.slice(6)));

/** A cut as kept: anything handed to us made into one, or null. */
export function normaliseCut(raw, i = 0) {
  if (!raw || typeof raw !== 'object') return null;
  const name = String(raw.name ?? '').replace(/\s+/g, ' ').trim().slice(0, 60) || t('video.cut-n', { n: i + 1 });
  const sound = VALID_SOUND(raw.sound) ? (raw.sound.startsWith('voice:') ? `voice:${tidyVoice(raw.sound.slice(6))}` : raw.sound) : 'all';
  const length = CUT_LENGTHS.includes(raw.length) ? raw.length : 'all';
  const seconds = Number(raw.seconds) > 0 ? Math.min(3600, Math.round(Number(raw.seconds) * 10) / 10) : SHORT_SECONDS;
  const preset = typeof raw.preset === 'string' && raw.preset ? raw.preset : 'project';
  return { name, preset, sound, length, seconds };
}

/** A project's cuts, as kept in it. */
export function cutsOf(doc) {
  return (Array.isArray(doc?.cuts) ? doc.cuts : []).map(normaliseCut).filter(Boolean).slice(0, MAX_CUTS);
}

/**
 * The cuts a project starts with when it has none: silent; with each voice
 * (or with its sound, when it has no voice tracks); tall; and a short one,
 * the first minute, tall. Those that cannot differ from another are left
 * out: a project with no sound has no silent cut.
 */
export function startingCuts(doc) {
  const voices = voiceTracks(doc);
  const sound = (doc?.patches || []).some((p) => p.type === 'sound');
  const cuts = [];
  if (sound) cuts.push({ name: t('video.inspector.silent'), preset: 'project', sound: 'none', length: 'all', seconds: SHORT_SECONDS });
  if (voices.length) for (const v of voices) cuts.push({ name: v, preset: 'project', sound: `voice:${v}`, length: 'all', seconds: SHORT_SECONDS });
  else cuts.push({ name: sound ? t('video.cuts.with-sound') : t('common.wide'), preset: 'project', sound: 'all', length: 'all', seconds: SHORT_SECONDS });
  const main = voices.length ? `voice:${voices[0]}` : 'all';
  cuts.push({ name: t('common.tall'), preset: 'vertical', sound: main, length: 'all', seconds: SHORT_SECONDS });
  cuts.push({ name: t('video.cuts.short'), preset: 'vertical', sound: main, length: 'first', seconds: SHORT_SECONDS });
  return cuts.map(normaliseCut);
}

/** A cut's sound: which sound clips are muted for it. */
function soundFor(doc, sound) {
  if (sound === 'all') return doc;
  const voice = sound.startsWith('voice:') ? sound.slice(6) : null;
  const heard = (p) => {
    if (sound === 'none') return false;
    const v = tidyVoice(p.voice);
    if (!v) return true;
    return voice != null && v === voice;
  };
  return { ...doc, patches: doc.patches.map((p) => (p.type === 'sound' && !heard(p) ? { ...p, muted: true } : p)) };
}

/**
 * The project as a cut makes it, and the stretch of it Export writes:
 * { doc, range, length }. `range` is null for the whole film. A cut asked
 * for In to Out in a project with none is the whole film.
 */
export function docForCut(doc, cut) {
  const c = normaliseCut(cut) || normaliseCut({});
  const made = soundFor(doc, c.sound);
  const whole = projectDuration(made);
  let range = null;
  if (c.length === 'range' && doc.range) range = { in: doc.range.in, out: doc.range.out };
  else if (c.length === 'first' && c.seconds < whole) range = { in: 0, out: c.seconds };
  return { doc: made, range, length: range ? range.out - range.in : whole };
}

/** What a file name may not hold, on any system the film goes to. */
const NOT_IN_NAMES = /[\\/:*?"<>|\u0000-\u001f]+/g;

/**
 * Each cut's file, beside the one asked for: "<stem> (<cut>).<ext>", two
 * cuts of the same name told apart by a number.
 */
export function cutTargets(target, cuts, ext) {
  const stem = String(target).replace(/\.[^.\\/]+$/, '');
  const taken = new Set();
  return cuts.map((cut, i) => {
    const name = String(cut.name || '').replace(NOT_IN_NAMES, ' ').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '') || t('video.cut-n', { n: i + 1 });
    let file = `${stem} (${name}).${ext}`;
    for (let n = 2; taken.has(file.toLowerCase()); n++) file = `${stem} (${name} ${n}).${ext}`;
    taken.add(file.toLowerCase());
    return file;
  });
}

/**
 * The cuts a command-line Export asks for (S40): `from` 'project' is the
 * list the project keeps, or the usual cuts when it keeps none, as the
 * Export box starts; 'usual' is the usual cuts whatever it keeps. `names`
 * picks some of that list by name, in the order given. A name the list does
 * not have is bad input, saying the names it does have.
 */
export function cutsForJob(doc, { from = 'project', names = null } = {}) {
  const kept = cutsOf(doc);
  const list = from === 'usual' || !kept.length ? startingCuts(doc) : kept;
  if (!names || !names.length) return list;
  const key = (s) => String(s ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
  return names.map((name) => {
    const found = list.find((c) => key(c.name) === key(name));
    if (!found) throw Object.assign(new Error(`"${name}" is not one of the cuts: ${list.map((c) => c.name).join(', ')}.`), { code: 'BAD_INPUT' });
    return found;
  });
}

/**
 * Each cut written in turn beside `target`, as the window's Export writes
 * them: `make({ cut, doc, range, length, file, at, of })` writes one and
 * answers what it made. A cut with nothing in it, or one that fails, is
 * said and the rest go on; a cancel stops them all. Answers
 * { made: [{ cut, file, out }], failed: [{ cut, reason, error }] }.
 */
export async function exportCuts(doc, cuts, target, ext, { make, say = () => {}, signal = null }) {
  const files = cutTargets(target, cuts, ext);
  const made = [];
  const failed = [];
  for (const [i, cut] of cuts.entries()) {
    if (signal?.aborted) break;
    const { doc: cutDoc, range, length } = docForCut(doc, cut);
    const file = files[i];
    say({ event: 'cut', name: cut.name, at: i + 1, of: cuts.length, file, preset: cut.preset, sound: cut.sound, seconds: Math.round(length * 1000) / 1000 });
    if (!(length > 0)) {
      const reason = t('video.export.nothing-export-yet');
      failed.push({ cut: cut.name, reason });
      say({ event: 'failed', cut: cut.name, reason });
      continue;
    }
    try {
      const out = await make({ cut, doc: cutDoc, range, length, file, at: i + 1, of: cuts.length });
      made.push({ cut: cut.name, file, out });
    } catch (err) {
      if (err?.name === 'AbortError' || signal?.aborted) throw err;
      const reason = String(err?.message || err);
      failed.push({ cut: cut.name, reason, error: err });
      say({ event: 'failed', cut: cut.name, reason });
    }
  }
  return { made, failed };
}
