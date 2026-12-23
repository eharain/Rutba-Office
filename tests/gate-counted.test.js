// A lane that hung, or that counted no check, never reads as a pass (B125 and
// B173): the 2.29.0 gate said "ok 0/0" of an app whose lane had hung and whose
// run again had passed, and a run of window checks that Electron quit partway
// ended with code 0 and no total.
import test from 'node:test';
import assert from 'node:assert/strict';
import { laneVerdict, appPassed, clearedApp, partsToRerun, rerunCleared, floorsNow, belowRecorded } from '../tools/gate.js';
import { mergePieces } from '../tools/gate-plan.js';
import { carry } from '../tools/gate-carry.js';

const HUNG = { ok: false, seconds: 700, sum: { passed: 0, of: 0, failed: ['the run ended before it counted'] }, parts: null, seen: [], hung: { minutes: 10, after: 'mail: a check' } };
const mail = (n) => ({ mail: { passed: n, of: n, failed: [], realFailed: [], passedNames: Array.from({ length: n }, (_, i) => `mail: ${i}`), parts: { 'mail#reading': { of: n, passed: n, failed: [] } } } });

test('a lane that ended with code 0 and wrote no count, or counted nothing, is not a pass', () => {
  assert.equal(laneVerdict({ code: 0, file: null }).ok, false, 'no parts file');
  assert.equal(laneVerdict({ code: 0, file: null, mayBeEmpty: true }).ok, false, 'not even where a lane may be empty: it must say so itself');
  assert.equal(laneVerdict({ code: 0, file: { apps: {} } }).ok, false, 'a file with no check in it');
  assert.equal(laneVerdict({ code: 0, file: { apps: {} }, mayBeEmpty: true }).ok, true);
  assert.equal(laneVerdict({ code: 0, file: { apps: mail(3) } }).ok, true);
  assert.equal(laneVerdict({ code: 1, file: { apps: mail(3) } }).ok, false);
});

test('an app whose lane hung is cleared with the counts of its run again, never with 0', () => {
  const first = mergePieces([HUNG], 'mail', () => []);
  assert.equal(first.of, 0);
  const { ids } = partsToRerun({ mail: first }, { ok: true }).parallel;
  assert.deepEqual(ids, ['mail#*']);
  const again = mail(249);
  assert.equal(rerunCleared(ids, { mail: first }, again).ok, true);
  const v = clearedApp('mail', first, again, ids, [{ id: 'mail#verifyMailSafety', machine: true, because: 'lane' }]);
  assert.equal(v.ok, true);
  assert.equal(`${v.passed}/${v.of}`, '249/249');
  assert.deepEqual(v.reran, ['the run ended before it counted'], 'and the record still says it ran again');
  assert.deepEqual(v.toMachine, ['mail#verifyMailSafety'], 'the hung lane had not said what it left to the machine lane');
  assert.equal(Object.keys(v.parts).length, 1);
  // So the floor holds it, as it holds any app: 249 checks are not the 260 of the release before.
  assert.deepEqual(belowRecorded(floorsNow({}, { apps: { mail: v } }), floorsNow({}, { apps: { mail: { of: 260 } } })), ['mail window checks: 249, down from 260']);
});

test('an app with nothing counted in either run is not cleared', () => {
  const first = mergePieces([HUNG], 'mail', () => []);
  assert.equal(clearedApp('mail', first, null, ['mail#*']).ok, false);
  assert.equal(clearedApp('mail', first, { mail: { passed: 0, of: 0, failed: [], parts: {} } }, ['mail#*']).ok, false);
});

test('an app of which some parts ran again keeps its first counts', () => {
  const first = { ok: false, passed: 248, of: 249, failed: ['mail: x'], failedParts: ['mail#verifyMailLinks'], parts: { 'mail#verifyMailLinks': { of: 8 } }, toMachine: ['mail#a'] };
  const v = clearedApp('mail', first, { mail: { passed: 8, of: 8, failed: [], parts: { 'mail#verifyMailLinks': { of: 8 } } } }, ['mail#verifyMailLinks'], []);
  assert.equal(v.ok, true);
  assert.equal(v.of, 249);
  assert.deepEqual(v.toMachine, ['mail#a']);
});

test('a kept pass that counted nothing is run again by --resume, on the same commit and on a later one', () => {
  assert.equal(appPassed({ ok: true, passed: 0, of: 0 }), false);
  assert.equal(appPassed({ ok: true, passed: 4, of: 4 }), true);
  assert.equal(appPassed({ ok: false, passed: 4, of: 5 }), false);
  assert.equal(appPassed(undefined), false);
  const old = { head: 'a', apps: { mail: { ok: true, passed: 0, of: 0 }, word: { ok: true, passed: 9, of: 9 } }, passes: {} };
  const c = carry(old, { head: 'b', files: [], appsForPath: () => [], apps: ['mail', 'word'] });
  assert.deepEqual(c.kept, ['word']);
  assert.deepEqual(c.again, ['mail']);
});
