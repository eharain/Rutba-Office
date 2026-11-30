// The pronunciation list (S32) and long lines (B98): words said another way
// by every voice, matched whole and never inside a code, a price or a longer
// word; the words on the screen untouched; kept as a plain file; and a long
// line said in pieces cut at its clauses, none cut short or refused.

import test from 'node:test';
import assert from 'node:assert/strict';
import {
  PART_MOST, applyPronunciations, cleanPronunciations, pronunciationsFromText, pronunciationsToText, sayInParts, spokenParts,
} from '@rutba/office-shell/speech-text';

const list = [
  { word: 'PMT', say: 'P M T', matchCase: true },
  { word: 'GIF', say: 'jif' },
  { word: '216', say: 'two sixteen' },
  { word: 'BD', say: 'Bangladesh' },
  { word: 'Rutba', say: 'Root ba' },
  { word: 'Rutba Office', say: 'Root ba Office' },
];

test('a word on the list is said its way, matched whole, case as the entry says', () => {
  assert.equal(applyPronunciations('The PMT is due.', list), 'The P M T is due.');
  assert.equal(applyPronunciations('The pmt is due.', list), 'The pmt is due.', 'match case: only as written');
  assert.equal(applyPronunciations('A gif, a GIF and a Gif.', list), 'A jif, a jif and a jif.', 'any case otherwise');
  assert.equal(applyPronunciations('GIFs and PMTs', list), 'GIFs and PMTs', 'never inside a longer word');
  assert.equal(applyPronunciations('(PMT)', list), '(P M T)');
  assert.equal(applyPronunciations('PMT.', list), 'P M T.');
});

test('a code, a price or a number with a mark is not cut into', () => {
  assert.equal(applyPronunciations('It cost £216.87 today.', list), 'It cost £216.87 today.');
  assert.equal(applyPronunciations('Order BD-252 left.', list), 'Order BD-252 left.');
  assert.equal(applyPronunciations('Pay 216.50 or 216% or 1,216 or 216', list), 'Pay 216.50 or 216% or 1,216 or two sixteen');
  assert.equal(applyPronunciations('From BD to the UK.', list), 'From Bangladesh to the UK.');
  assert.equal(applyPronunciations('Room 216-B', list), 'Room 216-B');
  assert.equal(applyPronunciations('see bd@mail.com', list), 'see bd@mail.com');
});

test('the longest entry wins and what is put in is not looked at again', () => {
  assert.equal(applyPronunciations('Rutba Office and Rutba.', list), 'Root ba Office and Root ba.');
  assert.equal(applyPronunciations('GIF', [{ word: 'GIF', say: 'GIF GIF' }]), 'GIF GIF');
  assert.equal(applyPronunciations('Nothing here.', []), 'Nothing here.');
});

test('the list as kept: trimmed, empty entries left out, one entry a word with the last kept', () => {
  const clean = cleanPronunciations([
    { word: '  PMT ', say: ' P M T ' },
    { word: '', say: 'x' },
    { word: 'x', say: '   ' },
    { word: 'pmt', say: 'pee em tee' },
    { word: 'PMT', say: 'exact', matchCase: true },
    null,
  ]);
  assert.deepEqual(clean, [{ word: 'pmt', say: 'pee em tee', matchCase: false }, { word: 'PMT', say: 'exact', matchCase: true }]);
});

test('the list goes out as a plain file and comes back the same', () => {
  const file = pronunciationsToText(list);
  assert.match(file, /^PMT = P M T \(match case\)$/m);
  assert.match(file, /^GIF = jif$/m);
  assert.deepEqual(pronunciationsFromText(file), cleanPronunciations(list));
  const typed = `${String.fromCharCode(0xfeff)}# mine\r\nSQL = sequel\r\nno equals sign here\r\n= nothing\r\nE=mc = e equals m c\r\n`;
  assert.deepEqual(pronunciationsFromText(typed), [{ word: 'SQL', say: 'sequel', matchCase: false }, { word: 'E', say: 'mc = e equals m c', matchCase: false }]);
});

test('a long line is said in pieces cut at its clauses, every word kept', () => {
  const line = `${'The figures inside it, however, told a longer story than anyone in the office had expected; '.repeat(8)}and that was all`;
  const parts = spokenParts(line);
  assert.ok(parts.length >= 4);
  assert.ok(parts.every((p) => p.length <= PART_MOST));
  assert.equal(parts.join(' ').replace(/\s+/g, ' '), line.replace(/\s+/g, ' ').trim());
  const plain = 'word '.repeat(400).trim();
  assert.equal(spokenParts(plain).join(' '), plain, 'no marks at all: cut at spaces, nothing lost');
});

test('the voice is handed the list applied and a long line in pieces, joined again in order', async () => {
  const asked = [];
  const say = async (a) => { asked.push(a); return { samples: new Float32Array([asked.length]), rate: 10, spelt: [a.text.split(' ')[0]] }; };
  const one = await sayInParts(say, { text: 'The PMT is due.', voice: 'v', speed: 1.25 }, () => list);
  assert.deepEqual(asked, [{ text: 'The P M T is due.', voice: 'v', speed: 1.25 }]);
  assert.deepEqual([...one.samples], [1]);
  asked.length = 0;
  const long = `${'A clause that runs on for a while about the PMT, '.repeat(10)}the end.`;
  const out = await sayInParts(say, { text: long, voice: 'v' }, () => list);
  assert.ok(asked.length > 1);
  assert.ok(asked.every((a) => a.text.length <= PART_MOST && a.voice === 'v' && !a.text.includes('PMT')));
  // One sample a piece, a short quiet (0.12 s at 10 a second: one sample) between.
  assert.equal(out.samples.length, asked.length * 2 - 1);
  assert.deepEqual([...out.samples].filter(Boolean), asked.map((_, i) => i + 1));
  assert.equal(out.spelt.length, asked.length);
});

test('a stop in the engine part way is passed back, and a list that cannot be read is no list', async () => {
  let n = 0;
  const say = async (a) => { n += 1; return n === 2 ? { samples: new Float32Array(0), rate: 24000, cancelled: true } : { samples: new Float32Array([1]), rate: 24000 }; };
  const long = 'One clause here that is long enough to cut, '.repeat(12);
  const out = await sayInParts(say, { text: long, voice: 'v' });
  assert.equal(out.cancelled, true);
  assert.equal(n, 2, 'nothing more is asked for once stopped');
  const asked = [];
  await sayInParts(async (a) => { asked.push(a.text); return { samples: new Float32Array(1), rate: 24000 }; }, { text: 'PMT', voice: 'v' }, () => { throw new Error('store gone'); });
  assert.deepEqual(asked, ['PMT']);
  const odd = await sayInParts(async (a) => a, { voice: 'v' });
  assert.deepEqual(odd, { voice: 'v' }, 'no text: handed on as it came');
});
