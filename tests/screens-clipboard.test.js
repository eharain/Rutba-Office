// The feature pictures (apps/desktop/main/screen-run.js, npm run screens) press
// Copy Text in Scan. What was on the person's clipboard is never read for it,
// nor written back: a clipboard kept in memory stands in (B219).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

test('the feature pictures use a clipboard kept in memory, before the first of them', () => {
  const source = fs.readFileSync(new URL('../apps/desktop/main/screen-run.js', import.meta.url), 'utf8');
  const run = source.slice(source.indexOf('export async function runFeatureScreens'));
  const standIn = run.indexOf('useClipboard(memoryClipboard());');
  assert.ok(standIn > 0, 'the stand-in is put in place');
  assert.ok(standIn < run.indexOf('await '), 'before anything is opened or pressed');
  assert.doesNotMatch(source, /\b(readText|writeText|readImage|writeImage|readHTML|systemClipboard|putBack)\b/, 'and nothing reaches for the real one');
});
