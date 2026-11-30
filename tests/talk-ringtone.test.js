/**
 * Talk's ringtone and its volume (B14). The review found one ring, at one
 * volume. Settings now offers four rings and a volume from 10 to 200 per
 * cent, kept with Talk's other settings; a call rings in the tone chosen,
 * every Talk sound is made at the volume chosen, and Play lets the person
 * hear one ring of it. These checks read the notes and levels the ringer
 * asks the sound device for: no sound is made, and none was heard.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { SOUNDS, RINGTONES, RINGTONE_NAMES, RING_VOLUME, ringOptions, soundWith, createRinger } from '../apps/desktop/renderer/apps/talk/ring.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

/** A sound device that writes down the notes asked of it: their pitch and their loudest level. */
function device() {
  const notes = [];
  const context = {
    currentTime: 0,
    destination: {},
    resume: () => Promise.resolve(),
    close: () => Promise.resolve(),
    createOscillator() {
      const osc = { type: '', frequency: { value: 0 }, connect() {}, start() {}, stop() {}, onended: null };
      return osc;
    },
    createGain() {
      const g = { gain: { levels: [], setValueAtTime(v) { this.levels.push(v); }, linearRampToValueAtTime(v) { this.levels.push(v); } }, connect() {} };
      return g;
    },
  };
  // Pair each oscillator with the gain made after it, as the ringer makes them.
  const made = [];
  const osc0 = context.createOscillator.bind(context);
  const gain0 = context.createGain.bind(context);
  context.createOscillator = () => { const o = osc0(); made.push({ o }); return o; };
  context.createGain = () => { const g = gain0(); made[made.length - 1].g = g; return g; };
  const heard = () => made.map(({ o, g }) => ({ hz: o.frequency.value, level: Math.max(...g.gain.levels) }));
  return { context, heard, notes };
}

test('the choices as kept: four rings, a volume held from 10 to 200, the usual where nothing or nonsense is kept', () => {
  assert.deepEqual(RINGTONE_NAMES, ['rise', 'bell', 'pulse', 'soft']);
  assert.deepEqual(RINGTONES.rise, SOUNDS.ring.notes, 'the ring Talk always had is the first');
  assert.deepEqual(ringOptions({}), { tone: 'rise', volume: 100 });
  assert.deepEqual(ringOptions({ ringTone: 'bell', ringVolume: 60 }), { tone: 'bell', volume: 60 });
  assert.deepEqual(ringOptions({ ringTone: 'siren', ringVolume: 'loud' }), { tone: 'rise', volume: 100 });
  assert.equal(ringOptions({ ringVolume: 5 }).volume, RING_VOLUME.min);
  assert.equal(ringOptions({ ringVolume: 900 }).volume, RING_VOLUME.max);
});

test('a ring is made in the tone chosen and at the volume chosen, and never louder than 0.6', () => {
  const bell = soundWith('ring', { tone: 'bell', volume: 50 });
  assert.deepEqual(bell.notes, RINGTONES.bell);
  assert.equal(bell.level, SOUNDS.ring.level * 0.5);
  assert.equal(bell.every, SOUNDS.ring.every);
  // The other sounds keep their own notes and take the volume.
  const chime = soundWith('chime', { tone: 'bell', volume: 200 });
  assert.deepEqual(chime.notes, SOUNDS.chime.notes);
  assert.equal(chime.level, SOUNDS.chime.level * 2);
  assert.ok(soundWith('ring', { volume: 200 * 10 }).level <= 0.6);
  assert.deepEqual(soundWith('ring'), { ...SOUNDS.ring }, 'with no choice, the ring as it always was');
});

test('the ringer plays the chosen ring, and a change of tone or volume while it rings starts it again', () => {
  const d = device();
  const timers = [];
  const ringer = createRinger({ makeContext: () => d.context, setTimer: (fn) => { timers.push(fn); return timers.length; }, clearTimer: () => {} });
  assert.equal(ringer.play('ring', { tone: 'pulse', volume: 50 }), true);
  assert.equal(ringer.playing(), 'ring');
  const first = d.heard();
  assert.deepEqual(first.map((n) => n.hz), RINGTONES.pulse.map((n) => n[2]));
  assert.ok(first.every((n) => Math.abs(n.level - SOUNDS.ring.level * 0.5) < 1e-9), 'at half the usual level');
  // Asked again with the same choices, it goes on as it was: nothing more is made.
  ringer.play('ring', { tone: 'pulse', volume: 50 });
  assert.equal(d.heard().length, first.length);
  // The volume changed: it starts again, louder.
  ringer.play('ring', { tone: 'pulse', volume: 150 });
  const again = d.heard().slice(first.length);
  assert.ok(again.length && again.every((n) => Math.abs(n.level - SOUNDS.ring.level * 1.5) < 1e-9));
  ringer.once('chime', { volume: 100 });
  ringer.close();
  assert.equal(ringer.playing(), null);
});

test('Settings offers the ring and its volume, Talk rings with them, and the main side keeps them', () => {
  const settings = read('apps/desktop/renderer/apps/talk/settings.js');
  assert.match(settings, /className="tk-ring-tone"[^>]*onChange=\{\(e\) => set\(\{ ringTone: e\.target\.value \}\)\}/);
  assert.match(settings, /className="tk-ring-volume" min=\{RING_VOLUME\.min\} max=\{RING_VOLUME\.max\}/);
  assert.match(settings, /set\(\{ ringVolume: Number\(e\.target\.value\) \}\)/);
  assert.match(settings, /className="tk-ring-play"[^>]*onClick=\{\(\) => sampler\.once\('ring', ringChoice\)\}/, 'Play makes one ring of it');
  assert.match(settings, /disabled=\{state\.ring === false\}/, 'with sounds off, the choices wait');
  const talk = read('apps/desktop/renderer/apps/talk.js');
  assert.match(talk, /ringer\.play\(sound, \{ tone: ringTone, volume: ringVolume \}\)/);
  assert.match(talk, /ringer\.once\('chime', \{ volume: ringVolume \}\)/);
  const main = read('apps/desktop/main/talk.js');
  assert.match(main, /RING_TONE_KEY = 'talk\.ringTone'/);
  assert.match(main, /ringTone: settings\.get\(RING_TONE_KEY, 'rise'\), ringVolume: settings\.get\(RING_VOLUME_KEY, 100\)/);
  assert.match(main, /if \(RING_TONES\.includes\(ringTone\)\) settings\.set\(RING_TONE_KEY, ringTone\);/, 'only a known ring is kept');
  assert.match(main, /settings\.set\(RING_VOLUME_KEY, Math\.max\(10, Math\.min\(200, Math\.round\(ringVolume\)\)\)\)/);
  assert.match(main, /const RING_TONES = \['rise', 'bell', 'pulse', 'soft'\];/, 'the same four as ring.js');
});
