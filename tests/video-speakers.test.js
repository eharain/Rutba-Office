// A speaker for each line in one script (S34): "Name: words" names who says a
// line and the lines after it, each speaker is given a voice, and Text to
// speech reads the whole script in one go, each line in its speaker's voice,
// from the window and from the command line.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  speakerOfLine, scriptLines, speakersOf, castVoice, castLines, castOf, linesToRead,
  placeTypedLines, placeSpokenLines, spokenLayer,
} from '../packages/studio/src/spoken.js';
import { emptyProject, addTitle, clipsOf } from '../packages/studio/src/project.js';
import { parseArgs, readSpeakList } from '../tools/video-render-job.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.join(here, '..');
const voiced = (text, seconds, n, more = {}) => ({ text, seconds, url: `C:/p/Spoken lines/sp1-${n}.wav`, name: `sp1-${n}.wav`, size: 100, ...more });

test('a line names its speaker with a colon; figures, links and long phrases are words', () => {
  assert.deepEqual(speakerOfLine('Amira: Welcome to the shop.'), { speaker: 'Amira', words: 'Welcome to the shop.' });
  assert.deepEqual(speakerOfLine('  Mr. Khan :  Thank you. '), { speaker: 'Mr. Khan', words: 'Thank you.' });
  // Urdu names and the wide colon.
  assert.deepEqual(speakerOfLine('\u0639\u0627\u0645\u0631\u06C1: \u0633\u0644\u0627\u0645'), { speaker: '\u0639\u0627\u0645\u0631\u06C1', words: '\u0633\u0644\u0627\u0645' });
  assert.deepEqual(speakerOfLine('Bilal\uFF1A Hi'), { speaker: 'Bilal', words: 'Hi' });
  // Not names.
  assert.equal(speakerOfLine('Step 2: open the menu').speaker, null);
  assert.equal(speakerOfLine('At 10:30 the shop opens').speaker, null);
  assert.equal(speakerOfLine('https://rutba.io is the site').speaker, null);
  assert.equal(speakerOfLine('This is far too long a name: words').speaker, null);
  assert.equal(speakerOfLine('No name here.').speaker, null);
  assert.equal(speakerOfLine('No name here.').words, 'No name here.');
});

test('a script: a speaker carries on to the lines after it until another name comes', () => {
  const script = [
    'Before anyone speaks.',
    'Amira: Welcome.',
    'Here is the till.',
    '',
    'Bilal:',
    'Thanks, Amira.',
    'amira: You are welcome.',
  ].join('\n');
  const lines = scriptLines(script);
  assert.deepEqual(lines, [
    { text: 'Before anyone speaks.', speaker: null },
    { text: 'Welcome.', speaker: 'Amira' },
    { text: 'Here is the till.', speaker: 'Amira' },
    { text: 'Thanks, Amira.', speaker: 'Bilal' },
    { text: 'You are welcome.', speaker: 'amira' },
  ]);
  // The speakers once each, in the order they first speak, whatever the case.
  assert.deepEqual(speakersOf(lines), ['Amira', 'Bilal']);
  // A long line is said in pieces, each keeping its speaker.
  const long = scriptLines(`Amira: ${'word '.repeat(40).trim()}`);
  assert.ok(long.length > 1);
  assert.ok(long.every((l) => l.speaker === 'Amira'));
  assert.deepEqual(scriptLines(''), []);
});

test('each line is given its speaker\'s voice, else the voice chosen for all', () => {
  const cast = { amira: 'voice-a', Bilal: 'voice-b', Nobody: '' };
  assert.equal(castVoice(cast, 'Amira'), 'voice-a');
  assert.equal(castVoice(cast, 'BILAL'), 'voice-b');
  assert.equal(castVoice(cast, 'Nobody'), null);
  assert.equal(castVoice(cast, null), null);
  assert.equal(castVoice(null, 'Amira'), null);
  const read = castLines([{ text: 'One', speaker: 'Amira' }, { text: 'Two', speaker: null }, { text: 'Three', speaker: 'Zed' }], cast, 'voice-all');
  assert.deepEqual(read.map((l) => l.voice), ['voice-a', 'voice-all', 'voice-all']);
  assert.deepEqual(castLines([{ text: 'x', speaker: null }], {}, null)[0].voice, null);
});

test('one script placed in one go keeps each line\'s speaker and voice; the layer\'s voice stays the one for all', () => {
  const doc = emptyProject();
  const r = placeTypedLines(doc, {
    at: 0,
    voice: 'voice-all',
    lines: [
      voiced('Welcome.', 1, 1, { speaker: 'Amira', voice: 'voice-a' }),
      voiced('Before the till.', 1, 2),
      voiced('Thanks.', 1, 3, { speaker: 'Bilal', voice: 'voice-b' }),
    ],
  });
  assert.ok(r.layer);
  const info = spokenLayer(r.doc, r.layer);
  assert.deepEqual(info.lines.map((l) => l.text.spoken.voice), ['voice-a', 'voice-all', 'voice-b']);
  assert.deepEqual(info.lines.map((l) => l.sound.spoken.voice), ['voice-a', 'voice-all', 'voice-b']);
  assert.deepEqual(info.lines.map((l) => l.text.spoken.speaker || null), ['Amira', null, 'Bilal']);
  assert.equal(info.voice, 'voice-all');
  // The cast as it was read, for reading the layer again.
  assert.deepEqual(castOf(r.doc, r.layer), { Amira: 'voice-a', Bilal: 'voice-b' });
  // Read again: each line keeps its speaker.
  const first = info.lines[0].text.id;
  assert.deepEqual(linesToRead(r.doc, first), [
    { text: 'Welcome.', speaker: 'Amira' },
    { text: 'Before the till.', speaker: null },
    { text: 'Thanks.', speaker: 'Bilal' },
  ]);
  // Read again with new voices, the speakers are still there.
  const again = placeSpokenLines(r.doc, { from: first, voice: 'v2', lines: [
    voiced('Welcome.', 1, 4, { speaker: 'Amira', voice: 'voice-c' }),
    voiced('Before the till.', 1, 5),
    voiced('Thanks.', 1, 6, { speaker: 'Bilal', voice: 'voice-b' }),
  ] });
  assert.deepEqual(castOf(again.doc, r.layer), { Amira: 'voice-c', Bilal: 'voice-b' });
});

test('shown only with no voice still keeps who says each line', () => {
  const r = placeTypedLines(emptyProject(), { at: 0, play: false, lines: [{ text: 'Hello', seconds: 1, speaker: 'Amira' }, { text: 'Hi', seconds: 1 }] });
  const clips = clipsOf(r.doc);
  assert.deepEqual(clips.map((p) => p.spoken.speaker || null), ['Amira', null]);
});

test('a title is read as a script only when asked; else its words have no speaker', () => {
  const t = addTitle(emptyProject(), 'title', { at: 0, text: 'Amira: Hello.\nBilal: Hi.' });
  const id = clipsOf(t.doc)[0].id;
  assert.deepEqual(linesToRead(t.doc, id, { script: true }), [{ text: 'Hello.', speaker: 'Amira' }, { text: 'Hi.', speaker: 'Bilal' }]);
  assert.ok(linesToRead(t.doc, id).every((l) => l.speaker === null));
  assert.deepEqual(linesToRead(t.doc, 'no-such-clip'), []);
});

test('the command line reads a plain-text script, its speakers given voices by --speaker', () => {
  const read = (text) => () => text;
  const script = 'Narrator: The shop opens.\nAmira: Welcome.\nIt is busy today.\nBilal: Thanks.';
  const lines = readSpeakList('script.txt', read(script), { voice: 'v-all', speakers: { amira: 'v-a', Narrator: 'v-n' } });
  assert.deepEqual(lines.map((l) => [l.text, l.speaker || null, l.voice]), [
    ['The shop opens.', 'Narrator', 'v-n'],
    ['Welcome.', 'Amira', 'v-a'],
    ['It is busy today.', 'Amira', 'v-a'],
    ['Thanks.', 'Bilal', 'v-all'],
  ]);
  // A script with no words is refused.
  assert.throws(() => readSpeakList('empty.txt', read('\n  \n')), (err) => err.code === 'BAD_INPUT' && /no lines/.test(err.message));
  // A byte-order mark is no speaker.
  assert.equal(readSpeakList('bom.txt', read('\uFEFFAmira: Hi.'))[0].speaker, 'Amira');
});

test('the command line\'s JSON list may name speakers and give them voices; --speaker wins', () => {
  const read = (obj) => () => JSON.stringify(obj);
  const list = { voice: 'v-all', speakers: { Amira: 'v-file' }, lines: [{ text: 'One', speaker: 'Amira' }, { text: 'Two', speaker: 'Bilal', voice: 'v-own' }, 'Three'] };
  assert.deepEqual(readSpeakList('x.json', read(list)).map((l) => l.voice), ['v-file', 'v-own', 'v-all']);
  assert.deepEqual(readSpeakList('x.json', read(list), { speakers: { amira: 'v-cmd' } }).map((l) => l.voice), ['v-cmd', 'v-own', 'v-all']);
  assert.equal(readSpeakList('x.json', read(list))[0].speaker, 'Amira');
  // JSON is known by its look as well as its name.
  assert.equal(readSpeakList('lines', read(['Hello']))[0].text, 'Hello');
});

test('--speaker is repeatable, a name and a voice, and only for --speak', () => {
  const { job } = parseArgs(['--speak', 'script.txt', '--out-dir', 'voice', '--speaker', 'Amira=Zira', '--speaker=Bilal=en-GB-b', '--voice', 'David'], here);
  assert.deepEqual(job.speak.speakers, { Amira: 'Zira', Bilal: 'en-GB-b' });
  assert.equal(job.speak.voice, 'David');
  const refused = (argv, words) => assert.throws(() => parseArgs(argv, here), (err) => err.code === 'BAD_INPUT' && words.test(err.message), words.source);
  refused(['--speak', 's.txt', '--out-dir', 'v', '--speaker', 'Amira'], /name and a voice/);
  refused(['--speak', 's.txt', '--out-dir', 'v', '--speaker', '=Zira'], /name and a voice/);
  refused(['--speak', 's.txt', '--out-dir', 'v', '--speaker'], /needs a value/);
  refused(['a.rvid', '--export', 'a.mp4', '--speaker', 'Amira=Zira'], /--speaker/);
});

test('the window reads a script a speaker a line and gives each speaker a voice', () => {
  const src = fs.readFileSync(path.join(root, 'apps/desktop/renderer/apps/video/spoken.js'), 'utf8');
  // The tick, the cast fields, and the cast kept on this computer.
  assert.match(src, /function ScriptTick\(/);
  assert.match(src, /function CastFields\(/);
  assert.match(src, /const CAST = 'video\.spokenCast'/);
  // Both the Text to speech box and a title's spoken lines read with the cast.
  assert.ok((src.match(/<ScriptTick /g) || []).length >= 2);
  assert.ok((src.match(/castLines\(/g) || []).length >= 2);
  // Each line's sound is made in its own voice.
  assert.match(src, /voices\.find\(\(x\) => x\.id === item\?\.voice\) \|\| voice/);
  assert.match(src, /linesToRead\(doc, clip\.id, \{ script: asScript \}\)/);
});
