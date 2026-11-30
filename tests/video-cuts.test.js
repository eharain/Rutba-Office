// Several cuts in one Export (S40): sound clips put in voice tracks, the
// alternative voices of one project; a cut's name, destination, sound (all,
// none, no voice, or one voice with the rest) and length (whole, In to Out,
// the first so many seconds); the usual cuts a project starts with (silent,
// each voice, tall, short); each cut's file beside the one named; and the
// Export box and the window writing each cut in turn.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  voiceTracks, setVoice, soundOnLane, soundChoices, normaliseCut, cutsOf, startingCuts, docForCut, cutTargets, SHORT_SECONDS, MAX_CUTS,
} from '../apps/desktop/renderer/apps/video/cuts.js';
import { emptyProject, planPatches } from '../packages/studio/src/project.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

const sound = (id, lane, start, end, extra = {}) => ({ id, type: 'sound', url: `C:/s/${id}.wav`, lane, timing: { start, end }, ...extra });
function film() {
  return {
    ...emptyProject(),
    patches: [
      { id: 'v1', type: 'video', url: 'C:/v/a.mp4', lane: 0, timing: { start: 0, end: 120 } },
      sound('music', 0, 0, 120),
      sound('ur1', 1, 2, 50, { voice: 'Urdu' }),
      sound('ur2', 1, 60, 110, { voice: 'Urdu' }),
      sound('en1', 2, 1, 55, { voice: 'English' }),
    ],
  };
}
const heard = (doc) => planPatches(doc).filter((p) => p.type === 'sound' && p.visible !== false).map((p) => p.id).sort();

test('voice tracks: named on sound clips, in the order they first sound; set, kept as typed, and taken off', () => {
  const doc = film();
  assert.deepEqual(voiceTracks(doc), ['English', 'Urdu']);
  const typed = setVoice(doc, ['music'], 'Background ');
  assert.equal(typed.patches.find((p) => p.id === 'music').voice, 'Background ', 'a space typed stays while it is typed');
  assert.deepEqual(voiceTracks(typed), ['Background', 'English', 'Urdu']);
  const off = setVoice(doc, ['ur1', 'v1'], '  ');
  assert.equal('voice' in off.patches.find((p) => p.id === 'ur1'), false);
  assert.equal(off.patches.find((p) => p.id === 'v1').voice, undefined, 'only sound clips have a voice');
  assert.deepEqual(soundOnLane(doc, 'ur1'), ['ur1', 'ur2']);
  assert.deepEqual(soundOnLane(doc, 'v1'), []);
});

test('the sound a cut may have: all, none, and with voices, no voice or one voice with the rest', () => {
  assert.deepEqual(soundChoices(film()).map((s) => s.value), ['all', 'none', 'music', 'voice:English', 'voice:Urdu']);
  const plain = { ...emptyProject(), patches: [sound('music', 0, 0, 10)] };
  assert.deepEqual(soundChoices(plain).map((s) => s.value), ['all', 'none']);
});

test('a cut\'s sound: silent mutes every sound clip, a voice mutes the others, the music always stays', () => {
  const doc = film();
  assert.deepEqual(heard(docForCut(doc, { sound: 'all' }).doc), ['en1', 'music', 'ur1', 'ur2']);
  assert.deepEqual(heard(docForCut(doc, { sound: 'none' }).doc), []);
  assert.deepEqual(heard(docForCut(doc, { sound: 'music' }).doc), ['music']);
  assert.deepEqual(heard(docForCut(doc, { sound: 'voice:Urdu' }).doc), ['music', 'ur1', 'ur2']);
  assert.deepEqual(heard(docForCut(doc, { sound: 'voice:English' }).doc), ['en1', 'music']);
  // The project itself is left as it was.
  assert.equal(doc.patches.some((p) => p.muted), false);
});

test('a cut\'s length: the whole film, In to Out, or its first seconds', () => {
  const doc = { ...film(), range: { in: 10, out: 40 } };
  assert.deepEqual(docForCut(doc, { length: 'all' }), { ...docForCut(doc, { length: 'all' }), range: null, length: 120 });
  assert.deepEqual(docForCut(doc, { length: 'range' }).range, { in: 10, out: 40 });
  assert.equal(docForCut(doc, { length: 'range' }).length, 30);
  assert.deepEqual(docForCut(doc, { length: 'first', seconds: 60 }).range, { in: 0, out: 60 });
  assert.equal(docForCut(doc, { length: 'first', seconds: 500 }).range, null, 'longer than the film is the whole film');
  assert.equal(docForCut({ ...doc, range: null }, { length: 'range' }).range, null, 'no In and Out: the whole film');
});

test('a cut as kept: its name, destination, sound and length made sound; at most twelve', () => {
  assert.deepEqual(normaliseCut({ name: '  Urdu   voice ', preset: 'vertical', sound: 'voice: Urdu ', length: 'first', seconds: '45' }), { name: 'Urdu voice', preset: 'vertical', sound: 'voice:Urdu', length: 'first', seconds: 45 });
  assert.deepEqual(normaliseCut({ sound: 'loud', length: 'some', seconds: -1 }, 2), { name: 'Cut 3', preset: 'project', sound: 'all', length: 'all', seconds: SHORT_SECONDS });
  assert.equal(normaliseCut(null), null);
  assert.equal(cutsOf({ cuts: Array.from({ length: 20 }, () => ({})) }).length, MAX_CUTS);
  assert.deepEqual(cutsOf({}), []);
});

test('the usual cuts: silent, each voice, tall and a short first minute; with no voices, with sound', () => {
  const cuts = startingCuts(film());
  assert.deepEqual(cuts.map((c) => [c.name, c.preset, c.sound, c.length]), [
    ['Silent', 'project', 'none', 'all'],
    ['English', 'project', 'voice:English', 'all'],
    ['Urdu', 'project', 'voice:Urdu', 'all'],
    ['Tall', 'vertical', 'voice:English', 'all'],
    ['Short', 'vertical', 'voice:English', 'first'],
  ]);
  const plain = startingCuts({ ...emptyProject(), patches: [sound('music', 0, 0, 10)] });
  assert.deepEqual(plain.map((c) => c.sound), ['none', 'all', 'all', 'all']);
  const mute = startingCuts({ ...emptyProject(), patches: [{ id: 'v', type: 'video', timing: { start: 0, end: 5 } }] });
  assert.equal(mute.some((c) => c.sound === 'none'), false, 'no silent cut of a film with no sound');
});

test('each cut\'s file beside the one named, its name after the film\'s, two of a name told apart', () => {
  assert.deepEqual(cutTargets('D:/films/Launch.mp4', [{ name: 'Urdu' }, { name: 'Tall: 9/16?' }, { name: 'urdu' }, { name: ' ' }], 'mp4'), [
    'D:/films/Launch (Urdu).mp4',
    'D:/films/Launch (Tall 9 16).mp4',
    'D:/films/Launch (urdu 2).mp4',
    'D:/films/Launch (Cut 4).mp4',
  ]);
  assert.deepEqual(cutTargets('C:\\f\\Film', [{ name: 'Silent' }], 'webm'), ['C:\\f\\Film (Silent).webm']);
});

test('wired: the Export box lists the cuts, the window writes each in turn, a voice is set on a sound clip', () => {
  const dialog = read('apps/desktop/renderer/apps/video/export.js');
  assert.match(dialog, /function CutsBox\(/);
  assert.match(dialog, /className="vd-export-several-on"/);
  assert.match(dialog, /onExport\(\{ quality, format, cuts: asked/);
  assert.match(dialog, /cut \? <div className="vd-export-cut-line"/);
  const win = read('apps/desktop/renderer/apps/video/index.js');
  assert.match(win, /if \(cuts\?\.length\) \{\s*await runCuts\(/);
  assert.match(win, /const files = cutTargets\(target, cuts, format\.ext\)/);
  assert.match(win, /exportProject\(cutDoc, media, shell, file, \{ \.\.\.exportWatch\(track\), format, quality, range, preset: cut\.preset/);
  assert.match(win, /writeBesideFilm\(cutDoc, shell, file, out, \{ range \}\)/);
  assert.match(win, /cuts: kept \}\)/, 'the cuts are kept in the project');
  assert.match(win, /cuts: lastExport\.cuts \|\| null/);
  assert.match(read('apps/desktop/renderer/apps/video/inspector.js'), /setVoice\(d, \[sound\.id\], e\.target\.value\)/);
});
