// A file renamed while a Video window holds it (apps/desktop/renderer/apps/video/renamed.js, B218).

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { withRenamed, renameKeys } from '../apps/desktop/renderer/apps/video/renamed.js';
import { emptyProject, addMedia, projectMedia } from '../packages/studio/src/project.js';
import { EVENTS } from '../packages/office-shell/src/contract.js';

const OLD = 'C:\\Videos\\Rutba recordings\\Recording 25 Dec.mp4';
const NEW = 'C:\\Videos\\Rutba recordings\\Shop tour.mp4';

test('a project goes by the new name of a clip\'s file, sound and all, and the rest is left as it is', () => {
  let doc = addMedia(emptyProject(), { url: OLD, name: 'Recording 25 Dec.mp4', kind: 'video', duration: 8, hasAudio: true, width: 1280, height: 720 });
  doc = doc.doc || doc;
  doc = addMedia(doc, { url: 'C:\\Videos\\other.mp4', name: 'other.mp4', kind: 'video', duration: 3, hasAudio: false, width: 1280, height: 720 });
  doc = doc.doc || doc;
  assert.ok(JSON.stringify(doc).includes(JSON.stringify(OLD).slice(1, -1)));
  const next = withRenamed(doc, OLD, NEW);
  assert.ok(!JSON.stringify(next).includes(JSON.stringify(OLD).slice(1, -1)));
  assert.deepEqual(projectMedia(next).videos.map((x) => x.url).sort(), [NEW, 'C:\\Videos\\other.mp4'].sort());
  assert.equal(next.patches.length, doc.patches.length);
  assert.equal(next.patches.find((p) => p.url.endsWith('other.mp4')), doc.patches.find((p) => p.url.endsWith('other.mp4')));
});

test('a project without the file is the same project, so nothing counts as changed', () => {
  const doc = emptyProject();
  assert.equal(withRenamed(doc, OLD, NEW), doc);
  assert.equal(withRenamed(null, OLD, NEW), null);
});

test('slashes the other way are the same file; words a person wrote are left alone', () => {
  const next = withRenamed({ url: OLD.replace(/\\/g, '/'), text: OLD, sources: { [OLD]: { kind: 'video' } } }, OLD, NEW);
  assert.deepEqual(next, { url: NEW, text: OLD, sources: { [NEW]: { kind: 'video' } } });
});

test('what was read of the file is kept under the new path, each of its decoders too', () => {
  const map = new Map([[OLD, 1], [`${OLD}#1`, 2], [`${OLD}.bak`, 3]]);
  renameKeys(map, OLD, NEW);
  assert.deepEqual([...map], [[NEW, 1], [`${NEW}#1`, 2], [`${OLD}.bak`, 3]]);
});

test('the windows are told of a rename, and Video listens', () => {
  const read = (f) => fs.readFileSync(new URL(`../apps/desktop/${f}`, import.meta.url), 'utf8');
  assert.ok(EVENTS.includes('recent:renamed'));
  assert.match(read('main/main.js'), /broadcast\('recent:renamed', \{ from, to \}\)/);
  assert.match(read('renderer/apps/video/index.js'), /shell\.on\('recent:renamed'/);
});
