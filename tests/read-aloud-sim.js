// A reading with an added voice on a clock the test moves (B181): the engine
// takes `work` seconds for a second of sound, one text at a time, the output
// ends each sound when it would have been heard, and the answer is what a
// person would hear and when. Nothing is played and nothing waits for real.

import { mock } from 'node:test';

export const RATE = 1000;
export const VOICE = 'voice-test';
const EDGE = 0.25; // the quiet the pretend voice puts at both ends
const flush = async () => { for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r)); };

/**
 * @param {Function} createReader
 * @param {object} o  work: seconds of work a second of sound, a number or (n) => number; load: seconds the first
 *                    text takes besides; warms: an engine that loads its voice when asked to warm (today's does not); refusesAhead: loading before a reading is not passed on, as on the battery; characters: said in a second; store: what the profile holds
 */
export function pretend(createReader, { work = 1, load = 0, warms = true, refusesAhead = false, characters = 15, store = {}, speech = {}, reader: readerOf = {} } = {}) {
  mock.timers.enable({ apis: ['setTimeout', 'Date'], now: 1e9 });
  const began = Date.now();
  const now = () => (Date.now() - began) / 1000;
  const asked = [];
  const sounds = [];
  const states = [];
  const kept = { 'speech.defaultVoice': VOICE, ...store };
  let engine = Promise.resolve();
  let isLoaded = false;
  const say = (req) => {
    const entry = { ...req, at: now() };
    asked.push(entry);
    engine = engine.then(async () => {
      if (!String(req.text).trim()) {
        if (!req.warm || !warms || (refusesAhead && req.warm === 'ahead')) return { samples: new Float32Array(0), rate: RATE };
        if (!isLoaded) await new Promise((r) => setTimeout(r, load * 1000));
        isLoaded = true;
        return { samples: new Float32Array(0), rate: RATE, warmed: true };
      }
      const seconds = String(req.text).length / characters / (req.speed || 1);
      const each = typeof work === 'function' ? work(asked.indexOf(entry)) : work;
      await new Promise((r) => setTimeout(r, Math.round((each * seconds + (isLoaded ? 0 : load)) * 1000)));
      isLoaded = true;
      entry.made = now();
      const samples = new Float32Array(Math.round((seconds + 2 * EDGE) * RATE));
      samples.fill(0.5, EDGE * RATE, samples.length - EDGE * RATE);
      return { samples, rate: RATE };
    });
    return engine;
  };
  const ctx = {
    destination: {},
    createBuffer: (ch, length, rate) => ({ length, rate, copyToChannel(s) { this.data = s; } }),
    createBufferSource() {
      const node = {
        connect() {},
        stop() { node.stoppedAt ??= now(); },
        start() {
          const d = node.buffer.data;
          let from = 0; while (from < d.length && Math.abs(d[from]) < 0.01) from++;
          let to = d.length; while (to > from && Math.abs(d[to - 1]) < 0.01) to--;
          sounds.push({ node, start: now(), from: now() + from / RATE, to: now() + to / RATE, silent: from >= to });
          setTimeout(() => { if (node.stoppedAt === undefined) node.onended?.(); }, Math.round((d.length / RATE) * 1000));
        },
      };
      return node;
    },
    suspend: async () => {},
    resume: async () => {},
  };
  const shell = {
    store: { get: async ({ key, fallback }) => kept[key] ?? fallback, set: async ({ key, value }) => { kept[key] = value; } },
    speech: { voices: async () => [{ id: VOICE, name: 'Test', language: 'en-US' }], say, ...speech },
  };
  const reader = createReader({ shell, synth: null, audio: () => ctx, onState: (s) => states.push({ ...s, at: now() }), now, ...readerOf });
  return {
    reader, asked, sounds, states, kept, now, say,
    /** Moves the clock on by `seconds`, or until `until()`. */
    async run(seconds, until = () => false) {
      const end = now() + seconds;
      await flush();
      while (now() < end && !until()) { mock.timers.tick(10); await flush(); }
    },
    async toTheEnd(most = 900) { await this.run(most, () => states.length && !states[states.length - 1].playing); },
    /** The quiet heard between one sound and the next, in seconds. */
    gaps: () => sounds.filter((s) => !s.silent).slice(1).map((s, i, all) => Math.round((s.from - (i ? all[i - 1] : sounds.filter((x) => !x.silent)[0]).to) * 100) / 100),
    last: () => states[states.length - 1],
    done() { mock.timers.reset(); },
  };
}
