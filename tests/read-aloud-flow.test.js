// Read Aloud with an added voice (B96): sound is made a few pieces ahead of
// the one playing, one after another and no more than the set amount; the
// quiet at both ends is trimmed and the pause after each piece is set and
// never longer than MAX_PAUSE; Stop, a new speed and a new voice drop what was
// made ahead, a jump plays what is there; while sound is not ready the state
// says it is being prepared. Lines with nothing to say, wrapped lines, a voice
// made slower than it plays, text still being fetched and the engine warmed
// (B181) are in read-aloud-pace.test.js. The engine and the audio output are fakes: nothing is played.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { AHEAD, CLAUSE_PAUSE, EDGE_QUIET, MAX_PAUSE, PARAGRAPH_PAUSE, SENTENCE_PAUSE, pauseAfter, soundEdges, trimmedWithPause } from '../apps/desktop/renderer/read-aloud/sound.js';
import { PART_MOST, joinParts, partsOfSentence, speakableParts } from '@rutba/office-shell/speech-text';

const here = path.dirname(fileURLToPath(import.meta.url));
const out = await esbuild.build({
  stdin: { contents: "export { createReader, partsOf, itemsOf, PREPARING_AFTER_MS } from './apps/desktop/renderer/read-aloud/reader.js';", resolveDir: path.join(here, '..'), loader: 'js' },
  bundle: true,
  format: 'esm',
  platform: 'node',
  write: false,
  logLevel: 'silent',
  loader: { '.js': 'jsx', '.css': 'empty' },
  jsx: 'automatic',
  external: ['react', 'react-dom', 'react/jsx-runtime'],
});
const bundled = path.join(here, '..', 'node_modules', `.read-aloud-flow-${process.pid}.mjs`);
fs.writeFileSync(bundled, out.outputFiles[0].text);
let createReader, partsOf, itemsOf, PREPARING_AFTER_MS;
try { ({ createReader, partsOf, itemsOf, PREPARING_AFTER_MS } = await import(`file://${bundled.replace(/\\/g, '/')}`)); } finally { fs.rmSync(bundled, { force: true }); }

const RATE = 1000;
const VOICE = 'voice-test';
const tick = () => new Promise((r) => setTimeout(r, 0));
const until = async (fn, ms = 2000) => { const end = Date.now() + ms; while (!fn()) { if (Date.now() > end) throw new Error('timed out'); await tick(); } };

// A voice that answers when told to: half a second of quiet, a second of sound, half a second of quiet.
function fakeEngine() {
  const asked = [];
  const answer = (i) => {
    const s = new Float32Array(2 * RATE);
    s.fill(0.5, RATE / 2, RATE * 1.5);
    asked[i].resolve({ samples: s, rate: RATE });
  };
  return {
    asked,
    answer,
    answerAll() { asked.forEach((a, i) => { if (!a.done) { a.done = true; answer(i); } }); },
    // An empty text (the reader asking for the voice to be loaded, B181) is answered at once, as the engine does.
    say(req) { return req.text ? new Promise((resolve) => { asked.push({ ...req, resolve }); }) : Promise.resolve({ samples: new Float32Array(0), rate: RATE }); },
  };
}

// An output that plays nothing: it keeps what it was given and ends a sound when told to.
function fakeAudio() {
  const sounds = [];
  return {
    sounds,
    ctx: {
      destination: {},
      createBuffer: (ch, length, rate) => ({ length, rate, data: null, copyToChannel(s) { this.data = s; } }),
      createBufferSource() {
        const node = { connect() {}, stop() { node.stopped = true; }, start() { sounds.push(node); } };
        return node;
      },
      suspend: async () => {},
      resume: async () => {},
    },
    end(k) { sounds[k].onended?.(); },
  };
}

function setUp() {
  const engine = fakeEngine();
  const audio = fakeAudio();
  const states = [];
  const shell = {
    store: { get: async ({ key, fallback }) => (key === 'speech.defaultVoice' ? VOICE : fallback), set: async () => {} },
    speech: { voices: async () => [{ id: VOICE, name: 'Test', language: 'en-US' }], say: (r) => engine.say(r) },
  };
  const reader = createReader({ shell, synth: null, audio: () => audio.ctx, onState: (s) => states.push(s) });
  return { engine, audio, states, reader };
}

const pieces = (n) => [{ text: Array.from({ length: n }, (_, i) => `Sentence number ${i + 1}.`).join(' '), source: {}, language: 'en-US' }];

test('a long sentence is cut at its clauses, every word kept in order, none cut inside a word', () => {
  const s = 'After a long discussion about the risks of a fixed rent when prices in the town were still falling, about what the landlord might accept, and about whether the branch should look for a smaller shop on the high street instead, the team decided to ask for a three year term with a break clause after eighteen months.';
  const parts = partsOfSentence(s);
  assert.ok(parts.length > 1);
  assert.ok(parts.every((p) => p.length <= PART_MOST));
  assert.equal(parts.join(' '), s);
  assert.ok(parts.slice(0, -1).every((p) => /,$/.test(p)), 'cut after a comma where there is one');
  assert.deepEqual(partsOfSentence('Short.'), ['Short.']);
  const long = 'word '.repeat(200).trim();
  assert.equal(partsOfSentence(long).join(' '), long);
  assert.deepEqual(partsOfSentence('x'.repeat(500)), ['x'.repeat(500)], 'one word longer than the most stays whole');
  assert.ok(speakableParts(`${s} ${s}`).length >= 2 * parts.length);
});

test('pieces joined again keep their order with a short quiet between', () => {
  const a = { samples: new Float32Array([1, 1]), rate: 10 };
  const b = { samples: new Float32Array([2]), rate: 10 };
  const j = joinParts([a, b], { gap: 0.2 });
  assert.deepEqual([...j.samples], [1, 1, 0, 0, 2]);
  assert.equal(j.rate, 10);
});

test('quiet at both ends is trimmed to the set length and the pause after is held to the most', () => {
  const s = new Float32Array(3 * RATE);
  s.fill(0.5, RATE, 2 * RATE);
  assert.deepEqual(soundEdges(s), { start: RATE, end: 2 * RATE });
  const keep = Math.round(EDGE_QUIET * RATE);
  const t = trimmedWithPause(s, RATE, { pause: 0.3 });
  // The pause is the quiet heard: the quiet kept at this sound's end and the next one's start are part of it (B181).
  assert.equal(t.length, RATE + 0.3 * RATE);
  assert.equal(trimmedWithPause(s, RATE, { pause: 5 }).length, RATE + MAX_PAUSE * RATE);
  assert.equal(trimmedWithPause(s, RATE).length, RATE + 2 * keep, 'nothing added after the last');
  assert.equal(trimmedWithPause(new Float32Array(RATE), RATE, { pause: 0.2 }).length, 0, 'no sound at all adds no pause of its own (B181)');
  const parts = [{ item: 0, piece: 0 }, { item: 0, piece: 0 }, { item: 1, piece: 0 }, { item: 2, piece: 1 }];
  assert.deepEqual([0, 1, 2, 3].map((p) => pauseAfter(parts, p)), [CLAUSE_PAUSE, SENTENCE_PAUSE, PARAGRAPH_PAUSE, 0]);
  assert.ok([CLAUSE_PAUSE, SENTENCE_PAUSE, PARAGRAPH_PAUSE].every((p) => p <= MAX_PAUSE));
});

test('sound is made ahead one piece after another, never more than AHEAD past the one playing', async () => {
  const { engine, audio, reader } = setUp();
  reader.read(pieces(10));
  await until(() => engine.asked.length === 1);
  await tick();
  assert.equal(engine.asked.length, 1, 'one at a time: the next is asked for when the one before is made');
  for (let k = 0; k < 8; k++) {
    if (engine.asked.length > k && !engine.asked[k].done) { engine.asked[k].done = true; engine.answer(k); }
    await tick(); await tick();
  }
  await until(() => audio.sounds.length === 1);
  assert.equal(engine.asked.length, 1 + AHEAD, 'the one playing and AHEAD more');
  audio.end(0);
  await until(() => audio.sounds.length === 2);
  await until(() => engine.asked.length === 2 + AHEAD);
  assert.equal(audio.sounds.length, 2, 'the next plays at once: it was made ahead');
});

test('the sound played is trimmed and carries the set pause after it', async () => {
  const { engine, audio, reader } = setUp();
  reader.read([{ text: 'One. Two.', source: {}, language: 'en-US' }, { text: 'Three.', source: {}, language: 'en-US' }]);
  await until(() => engine.asked.length >= 1);
  engine.answerAll();
  await until(() => audio.sounds.length === 1);
  const keep = Math.round(EDGE_QUIET * RATE);
  assert.equal(audio.sounds[0].buffer.length, RATE + SENTENCE_PAUSE * RATE);
  engine.answerAll();
  audio.end(0);
  await until(() => audio.sounds.length === 2);
  engine.answerAll();
  assert.equal(audio.sounds[1].buffer.length, RATE + PARAGRAPH_PAUSE * RATE);
  audio.end(1);
  await until(() => audio.sounds.length === 3);
  assert.equal(audio.sounds[2].buffer.length, RATE + 2 * keep, 'nothing after the last');
});

test('while the sound is not ready the state says it is being prepared, and stops saying so when it plays', async () => {
  const { engine, audio, states, reader } = setUp();
  reader.read(pieces(2));
  await until(() => engine.asked.length === 1);
  await new Promise((r) => setTimeout(r, PREPARING_AFTER_MS + 50));
  assert.equal(states[states.length - 1].preparing, true);
  engine.answerAll();
  await until(() => audio.sounds.length === 1);
  assert.equal(states[states.length - 1].preparing, false);
});

test('Stop, a new speed and a new voice drop the sound made ahead', async () => {
  for (const act of ['stop', 'speed', 'voice']) {
    const { engine, audio, reader } = setUp();
    reader.read(pieces(8));
    for (let k = 0; k < 6; k++) { await until(() => engine.asked.length > k || audio.sounds.length > 0); engine.answerAll(); await tick(); }
    await until(() => audio.sounds.length === 1);
    const before = engine.asked.length;
    if (act === 'stop') reader.stop();
    if (act === 'forward') reader.forward();
    if (act === 'back') reader.back();
    if (act === 'speed') await reader.setSpeed(1.5);
    if (act === 'voice') await reader.setVoice('en-US', { kind: 'added', id: 'voice-other' });
    assert.equal(audio.sounds[0].stopped, true, `${act}: the sound playing stops`);
    if (act === 'stop') {
      await tick(); await tick();
      assert.equal(engine.asked.length, before, 'stop: nothing more is asked for');
      continue;
    }
    // The sentence is asked for again: what was made ahead is not played.
    await until(() => engine.asked.length > before);
    const again = engine.asked[before];
    if (act === 'speed') assert.equal(again.speed, 1.5);
    if (act === 'voice') assert.equal(again.voice, 'voice-other');
    engine.answerAll();
    await until(() => audio.sounds.length === 2);
    const late = engine.asked.length;
    // An old answer arriving late changes nothing.
    audio.sounds[0].onended?.();
    await tick();
    assert.equal(audio.sounds.length, 2, `${act}: the sound stopped does not go on`);
    assert.ok(engine.asked.length >= late);
  }
});

test('a long sentence is handed to the voice in pieces, and the sentence is told once', async () => {
  const { engine, audio, reader } = setUp();
  const long = `${'The figures inside it told a longer story than anyone expected, '.repeat(5)}and that was all.`;
  const told = [];
  reader.read([{ text: long, source: {}, language: 'en-US' }], { onSentence: (it, i) => told.push(i) });
  const parts = partsOf(itemsOf([{ text: long, language: 'en-US' }]));
  assert.ok(parts.length > 1);
  for (let k = 0; k < parts.length; k++) {
    await until(() => engine.asked.length > k);
    engine.answerAll();
    await until(() => audio.sounds.length === k + 1);
    audio.end(k);
  }
  assert.deepEqual(engine.asked.map((a) => a.text), parts.map((p) => p.text));
  assert.deepEqual(told, [0]);
});

test('a sentence over the clause length is cut at its commas, at the last one within that length; none without a comma is cut short', () => {
  const s = 'The figures inside it, however, told a longer story than anyone in the office had expected, and the manager asked for a meeting before lunch so that the whole team could look at them together.';
  const parts = partsOf(itemsOf([{ text: s, language: 'en-US' }])).map((p) => p.text);
  assert.deepEqual(parts, [
    'The figures inside it, however, told a longer story than anyone in the office had expected,',
    'and the manager asked for a meeting before lunch so that the whole team could look at them together.',
  ]);
  const plain = 'Sales rose by twelve percent over the three months which was the best result the branch had seen since it opened.';
  assert.deepEqual(partsOf(itemsOf([{ text: plain, language: 'en-US' }])).map((p) => p.text), [plain]);
  const short = 'Sales rose, as hoped.';
  assert.deepEqual(partsOf(itemsOf([{ text: short, language: 'en-US' }])).map((p) => p.text), [short]);
  // A comma a few letters from the end is not cut at.
  const tail = `${'word '.repeat(22)}and that, too.`;
  assert.deepEqual(partsOfSentence(tail, { clause: 100 }), [tail]);
  // The main process's default (no clause length) still cuts only past PART_MOST.
  assert.deepEqual(partsOfSentence(s), [s]);
});
