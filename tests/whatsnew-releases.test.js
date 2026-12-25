// What's new steps through the releases: their order, both ends, and what a build carries for it (S89).

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { tempDir } from './temp-dirs.js';
import { compareVersions, neighbours, releasesIn } from '../apps/desktop/renderer/whatsnew/releases.js';
import { writeWhatsNew } from '../apps/desktop/build/whatsnew.js';

const releases = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'docs', 'releases');
const json = (...at) => JSON.parse(fs.readFileSync(path.join(...at), 'utf8'));

/** A folder of notes for these names, and a build's folder made from it. */
function built(names, version) {
  const dir = tempDir('rl-notes-');
  const out = tempDir('rl-notes-out-');
  for (const name of names) fs.writeFileSync(path.join(dir, name), `notes of ${name}`);
  writeWhatsNew({ dir, version, out });
  return out;
}

test('releases are in order of their numbers, not their names, and a translation of the notes is not a release', () => {
  const names = ['v2.28.0.md', 'v2.4.0.md', 'v1.29.10.md', 'v1.29.9.md', 'v2.25.0.ur.md', 'v2.25.0.md', 'README.md', 'v2.31.0.md'];
  assert.deepEqual(releasesIn(names, '2.30.0'), ['1.29.9', '1.29.10', '2.4.0', '2.25.0', '2.28.0'], 'and none newer than the one installed');
  assert.ok(compareVersions('2.31.0-dev', '2.31.0') < 0 && compareVersions('2.31.0-dev', '2.30.0') > 0, 'a development build comes before its release');
});

test('Previous is off on the oldest release and Next on the installed one', () => {
  const versions = ['1.1.0', '2.4.0', '2.28.0', '2.30.0'];
  assert.deepEqual(neighbours(versions, '2.30.0', '2.30.0'), { previous: '2.28.0', next: null });
  assert.deepEqual(neighbours(versions, '2.28.0', '2.30.0'), { previous: '2.4.0', next: '2.30.0' });
  assert.deepEqual(neighbours(versions, '1.1.0', '2.30.0'), { previous: null, next: '2.4.0' });
});

test('an installed version without notes is still the last, and steps back', () => {
  const versions = ['2.28.0', '2.29.0'];
  assert.deepEqual(neighbours(versions, '2.30.0', '2.30.0'), { previous: '2.29.0', next: null });
  assert.deepEqual(neighbours(versions, '2.29.0', '2.30.0'), { previous: '2.28.0', next: '2.30.0' });
  assert.deepEqual(neighbours([], '2.30.0', '2.30.0'), { previous: null, next: null });
  assert.deepEqual(neighbours(versions, '', ''), { previous: null, next: null });
});

test('a build carries its own notes in whatsnew.json, and each earlier release\'s in a file of its own', () => {
  const out = built(['v2.4.0.md', 'v2.28.0.md', 'v2.28.0.ur.md', 'v2.30.0.md'], '2.30.0');
  assert.deepEqual(json(out, 'whatsnew.json'), { version: '2.30.0', notes: 'notes of v2.30.0.md', versions: ['2.4.0', '2.28.0', '2.30.0'] });
  assert.deepEqual(fs.readdirSync(path.join(out, 'whatsnew')).sort(), ['2.28.0.json', '2.4.0.json']);
  assert.deepEqual(json(out, 'whatsnew', '2.4.0.json'), { version: '2.4.0', notes: 'notes of v2.4.0.md' });
});

test('a build whose notes are missing says so and keeps the earlier ones; a development build shows the last release\'s', () => {
  const missing = json(built(['v2.28.0.md'], '2.30.0'), 'whatsnew.json');
  assert.deepEqual(missing, { version: '2.30.0', notes: null, versions: ['2.28.0'] });
  assert.equal(json(built(['v2.4.0.md', 'v2.28.0.md'], '2.31.0-dev'), 'whatsnew.json').notes, 'notes of v2.28.0.md');
  assert.equal(json(built(['v2.28.0.md', 'v2.31.0.md'], '2.31.0-dev'), 'whatsnew.json').notes, 'notes of v2.31.0.md');
});

test('every release in docs/releases is in the list', () => {
  const names = fs.readdirSync(releases);
  const all = releasesIn(names, '999.0.0');
  assert.ok(all.length >= 100, `${all.length} releases`);
  assert.equal(all[0], '1.1.0');
  assert.deepEqual(names.filter((n) => !all.includes(n.slice(1, -3)) && !/^v\d+\.\d+\.\d+\.[a-z]{2}\.md$/.test(n)), [], 'and nothing else is left out but translations');
});
