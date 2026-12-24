// The map of what each app takes from another (tools/app-map.mjs,
// docs/APP-PACKS.md). Every app is a pack that carries its own code, so no
// file of one app may be imported by another, or by the core: the installer
// cannot be built with one (build/pack-contents.js refuses). The list of the
// ones allowed (tests/fixtures/app-map-edges.json) is therefore empty and
// stays empty, and an engine one app owned now reached by another is noticed
// here rather than found when the installer is built.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { mapImports, edgesOf, EDGES_FIXTURE, ROOT, PACKS } from '../tools/app-map.mjs';
import { VERIFY_APPS, appsForPath } from '../tools/gate.js';
import { SHARED_CHUNKS, SHELL_ALONE, loadMap } from '../tools/gate-map.js';

const allowed = JSON.parse(fs.readFileSync(path.join(ROOT, EDGES_FIXTURE), 'utf8'));
const map = await mapImports();
const now = edgesOf(map);
const HOW = 'Cut it: ask through IPC or an event, or move the shared part into the core.';
const OWNER = 'When the change is meant, run `node tools/app-map.mjs --write-edges` and commit the fixture with it.';

test('every app the windows load is a pack, and every pack is found', () => {
  assert.deepEqual(map.unknownApps, [], 'renderer/index.js loads an app tools/app-map.mjs has no pack for: add it to PACKS');
  for (const p of PACKS) {
    const found = (map.starts.renderer[p.id] || []).length + (map.starts.main[p.id] || []).length;
    assert.ok(found > 0, `${p.name}: no window module or service found for it`);
  }
  // The main process's services the map reads from main.js: the apps' own among them.
  for (const ns of ['mail', 'calendar', 'contacts', 'pdf', 'ocr', 'base', 'talk', 'live', 'ai', 'present']) {
    assert.ok(map.namespaces[ns], `main.js no longer builds the ${ns} namespace where the map looks for it`);
  }
});

test('no new import of one app by another', () => {
  const extra = now.cross.filter((e) => !allowed.cross.includes(e)).map((key) => {
    const e = map.cross.find((c) => `${c.from} -> ${c.to}` === key);
    return `${e.from}:${e.line} imports ${e.to} (${e.fromOwner} to ${e.toOwner})`;
  });
  assert.deepEqual(extra, [], `A new cross-app import. ${HOW}`);
});

test('no import of one app by another is written down as allowed', () => {
  // 2.27.0's first candidates could not be built: the studio's guests imported Talk's meeting room, and the import
  // had been written into the list of the allowed ones, so every check passed and no installer could be made.
  assert.deepEqual(allowed.cross, [], `${EDGES_FIXTURE} allows a cross-app import, and the installer cannot be built with one. ${HOW}`);
});

test('every engine keeps its owner', () => {
  const moved = Object.entries(now.owners)
    .filter(([h, o]) => allowed.owners[h] && allowed.owners[h] !== o)
    .map(([h, o]) => `${h.replace(/^pkg:/, '@rutba/').replace(/^npm:/, '')} was ${allowed.owners[h]}'s and is now ${o}'s (reached by ${map.packages[h].reachedBy.join(', ')})`);
  assert.deepEqual(moved, [], `An engine changed hands. ${HOW} ${OWNER}`);
});

test('the cuts and the wiring the map lists are real imports with their lines', () => {
  assert.ok(map.registration.length > 0);
  for (const e of [...map.cross, ...map.registration]) {
    const text = fs.readFileSync(path.join(ROOT, e.from), 'utf8').split(/\r?\n/);
    assert.ok(e.line > 0 && text[e.line - 1].includes(e.spec), `${e.from}:${e.line} does not name ${e.spec}`);
  }
});

test('the gate\'s map of shared files: every app that imports a file is chosen for it, and what all share runs them all', async () => {
  const gate = await loadMap(ROOT, VERIFY_APPS, map);
  assert.ok(gate.runner.runs.length > 300, `${gate.runner.runs.length} parts and sections read`);
  assert.deepEqual([...new Set(gate.runner.runs.map((r) => r.app))].filter((a) => !VERIFY_APPS.includes(a)), []);
  const missing = [];
  let narrowed = 0;
  for (const [file, by] of gate.used) {
    const chosen = appsForPath(file, gate);
    if (chosen.includes('shell')) continue;
    if (!appsForPath(file).includes('shell')) continue; // an app's own file or an engine: gate-apps.test.js holds those
    narrowed++;
    if (by.sides.has('main') || by.owners.has('core')) missing.push(`${file}: shared, and not every app`);
    for (const app of [...by.owners, ...SHARED_CHUNKS, SHELL_ALONE]) if (!chosen.includes(app)) missing.push(`${file}: ${app}`);
  }
  assert.deepEqual(missing, []);
  assert.ok(narrowed >= 20, `${narrowed} shared files run fewer than every app`);
  for (const f of ['apps/desktop/main/main.js', 'apps/desktop/main/documents.js', 'apps/desktop/renderer/index.js', 'packages/office-ui/src/index.js', 'packages/office-ui/src/catalogues/labels.json', 'packages/office-shell/src/contract.js', 'package.json', 'package-lock.json', 'packages/templates']) assert.deepEqual(appsForPath(f, gate), ['shell'], f);
  // A check file of one app by its name, and of more by who runs it.
  assert.ok(gate.appsFor('apps/desktop/main/verify-talk.js').includes('broadcast'));
});
