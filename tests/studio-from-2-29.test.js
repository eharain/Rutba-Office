// What 2.29.0 wrote for Recorder and Live Broadcast opens in this version with nothing
// lost: a setup file saved from it, and the setups and settings its window keeps. The
// three files in fixtures/studio-2-29 were written by 2.29.0's own code, the last being
// what that code reads back from the setup file.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { readSetupFile, normaliseIndex, normaliseSetup, openingSetup, menuOrder, joinSettings, globalSettings, isSaved, firstStart, STORE } from '../packages/studio/src/setup.js';

const at = (name) => new URL(`./fixtures/studio-2-29/${name}`, import.meta.url);
const json = (name) => JSON.parse(fs.readFileSync(at(name), 'utf8'));

/** Every value that was written is there still, by its place; what is new beside it is allowed. */
function holds(now, then, where = '') {
  if (then === null || typeof then !== 'object') { assert.deepEqual(now, then, where); return; }
  if (Array.isArray(then)) assert.equal(now?.length, then.length, `${where} has as many`);
  for (const key of Object.keys(then)) holds(now?.[key], then[key], `${where}.${key}`);
}

test('a setup file saved by 2.29.0 opens with every source, scene, place, sound and setting it held', async () => {
  const { setup, media } = await readSetupFile(new Uint8Array(fs.readFileSync(at('shop-talk.rstudio'))));
  const then = json('file-read-by-2-29.json');
  assert.equal(then.setup.stack.items.length, 7);
  assert.ok(then.setup.stack.scenes.some((s) => s.name === 'Counter'));
  holds(setup, then.setup, 'setup');
  assert.equal(media instanceof Map ? media.size : media.length, then.media.length);
  assert.ok(then.media.length === 1, 'the picture came with it');
});

test('the setups and settings 2.29.0 kept open as they were: the setup that was open, its name, its settings, and the keys of its scenes', () => {
  const kept = json('settings.json');
  const index = normaliseIndex(kept[STORE.index]);
  holds(index, kept[STORE.index], 'index');
  assert.equal(firstStart(index, kept[STORE.global]), false, 'nobody new');
  const setup = normaliseSetup(kept[STORE.setup('shop1')], { app: 'broadcast' });
  holds(setup, kept[STORE.setup('shop1')], 'setup');
  assert.ok(isSaved(setup));
  assert.equal(JSON.stringify(openingSetup(index, 'broadcast')).includes('shop1'), true);
  assert.deepEqual(menuOrder(index).map((x) => x.name), ['Shop talk']);
  const settings = joinSettings(setup.settings, globalSettings(kept[STORE.global]));
  holds(settings, { ...kept[STORE.setup('shop1')].settings, ...kept[STORE.global] }, 'settings');
  assert.equal(settings.showControl, true, 'Next, Take, Cut and Fade, and Auto are not taken from a person who had them');
  // The keys 1 to 9 go by the order of the scenes.
  assert.deepEqual(setup.stack.scenes.map((s) => s.name), kept[STORE.setup('shop1')].stack.scenes.map((s) => s.name));
});
