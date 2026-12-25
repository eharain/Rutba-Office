// The finer half of the gate's map (tools/gate-map.js): a shared file that only
// some apps use runs the window checks of those apps, and whatever the code
// does not prove still runs every app. The map of the real code is held in
// tests/app-map.test.js, which walks its imports already.
import test from 'node:test';
import assert from 'node:assert/strict';
import { VERIFY_APPS, appsForPath, appsForChanges, wantedForChanged } from '../tools/gate.js';
import { SHELL_ALONE, SHARED_CHUNKS, checkBlocks, checksNamed, readRunner, runnerDiff, checkUsers, importers, opens, makeMap } from '../tools/gate-map.js';

const MAIN = 'apps/desktop/main';
const RUNNER = `${MAIN}/verify-apps.js`;

/** A small runner in the shape of verify-apps.js. */
const RUN = `import { verifyInk } from './verify-ink.js';
import { verifyNotes as notes, verifyReply } from './verify-notes.js';
import { verifyEvery } from './verify-every.js';

async function main() {
  const openIt = async (app) => {
    await open(app);
  };
  await verifyEvery();
  if (only.includes('ink')) {
    await verifyInk();
  }
  // What the pen does.
  await section('word', async () => {
    await verifyInk();
  });
  await part('mail', () => notes({ app: 'mail' }));
  await section('slides', async () => {
    await openIt('slides');
  });
  await section('shell', async () => {
    await start();
  });
}
`;
const CHECKS = () => new Map([
  ['verify-apps.js', RUN],
  ['verify-ink.js', "import { nib } from './verify-nib.js';\nexport const verifyInk = () => open('word');"],
  ['verify-nib.js', 'export const nib = 1;'],
  ['verify-notes.js', "export const verifyNotes = () => open('mail');"],
  ['verify-every.js', 'export const verifyEvery = () => {};'],
  ['verify-lost.js', 'export const verifyLost = () => {};'],
]);
const edge = (...to) => to.map((t) => ({ to: t }));
const R = 'apps/desktop/renderer';
/** An import graph: Word's window, Mail's and the shared window, and the main process. */
const IMPORTS = () => ({
  starts: { renderer: { core: [`${R}/index.js`], word: [`${R}/apps/word.js`], mail: [`${R}/apps/mail.js`] }, main: { core: [`${MAIN}/index.js`] } },
  registration: [{ from: `${R}/index.js`, to: `${R}/apps/word.js` }, { from: `${R}/index.js`, to: `${R}/apps/mail.js` }],
  graphs: {
    renderer: new Map([
      [`${R}/index.js`, edge(`${R}/apps/word.js`, `${R}/apps/mail.js`, `${R}/frame.js`)],
      [`${R}/apps/word.js`, edge(`${R}/pen.js`, `${R}/both.js`, 'packages/doc/src/a.js')],
      [`${R}/apps/mail.js`, edge(`${R}/both.js`)],
      [`${R}/pen.js`, edge(`${R}/pen-deep.js`)],
    ]),
    main: new Map([[`${MAIN}/index.js`, edge('packages/doc/src/a.js', `${R}/frame.js`)]]),
  },
});
const CHUNKS = VERIFY_APPS;
const made = (more = {}) => makeMap({ imports: IMPORTS(), checks: CHECKS(), chunks: CHUNKS, outside: [], ...more });
const sorted = (list) => (list ? [...list].sort() : list);
const always = [...SHARED_CHUNKS, SHELL_ALONE];

test('the runner is read in its parts: which chunk runs which check, and what every chunk runs', () => {
  const b = checkBlocks(RUN);
  assert.deepEqual(b.runs.map((r) => r.app), ['word', 'mail', 'slides', 'shell']);
  assert.match(b.runs[0].text, /What the pen does/, 'the comment above a part goes with it');
  assert.deepEqual([...b.helpers.keys()], ['openIt']);
  assert.equal(b.imports.get('notes'), 'verify-notes.js#verifyNotes');
  assert.match(b.rest, /await verifyEvery\(\)/);
  assert.doesNotMatch(b.rest, /only\.includes/, 'a check run by its own name is no part of a chunk');
  const r = readRunner(RUN);
  assert.deepEqual([...r.everywhere], ['verifyEvery']);
  assert.deepEqual([...r.runs[2].names], ['openIt']);
  const { users } = checkUsers(r, CHECKS());
  assert.deepEqual(users.get('verify-ink.js'), ['word']);
  assert.deepEqual(users.get('verify-nib.js'), ['word'], 'a check another check loads');
  assert.equal(users.get('verify-every.js'), null, 'run by every chunk');
  assert.equal(users.has('verify-lost.js'), false, 'no chunk runs it');
  assert.deepEqual([...checksNamed("import x from './verify-a.js'; run(\"verify-b.mjs\"); // c.js")], ['verify-a.js', 'verify-b.mjs']);
});

test('a change to the runner runs the chunks it changed, and every chunk where the shared part changed', () => {
  const diff = (after, before = RUN) => { const d = runnerDiff(readRunner(before), readRunner(after)); return sorted(d); };
  assert.deepEqual(diff(RUN), []);
  assert.deepEqual(diff(RUN.replace("open(app);\n", "open(app);\n    await settle();\n")), ['slides'], 'a helper: the chunks that use it');
  assert.deepEqual(diff(RUN.replace("await start();", "await start(1);")), [SHELL_ALONE]);
  assert.deepEqual(diff(RUN.replace('verifyNotes as notes', 'verifyReply as notes')), ['mail'], 'an import: the chunks that use it');
  assert.equal(diff(RUN.replace('await verifyEvery();', 'await verifyEvery(1);')), null, 'what every chunk runs');
  assert.equal(diff(RUN.replace(/verifyEvery/g, 'verifyAll')), null);
  // A part added, and a part taken away: the chunk it is in.
  assert.deepEqual(diff(RUN.replace("  await part('mail'", "  await part('talk', () => ring());\n  await part('mail'")), ['talk']);
  assert.deepEqual(diff(RUN, RUN.replace("  await part('mail'", "  await part('talk', () => ring());\n  await part('mail'")), ['talk']);
  // The other chunks in another order: their order is part of the computer's own lane.
  const [head, word, rest] = RUN.split(/(  \/\/ What the pen does\.\n[\s\S]*?\n  \}\);\n)/);
  assert.equal(diff(head + rest.replace(/\}\n$/, `${word}}\n`)), null);
});

test('a window opened by an app\'s name counts, a mention of the word does not', () => {
  for (const text of ["await open('mail')", 'openWindow({ app: "mail" })', "w.app === 'mail'", "load('index.html?app=mail&x=1')", "for (const a of ['mail', 'word']) await open(a);"]) assert.equal(opens('mail', text), true, text);
  for (const text of ["// open('mail')", "check('the mail is kept')", "const kinds = ['mail'];", "open('email')", "'?app=mailer'"]) assert.equal(opens('mail', text), false, text);
});

test('who imports a file: through other files, the registration of the apps aside', () => {
  const by = importers(IMPORTS());
  assert.deepEqual([...by.get(`${R}/pen-deep.js`).owners], ['word']);
  assert.deepEqual(sorted(by.get(`${R}/both.js`).owners), ['mail', 'word']);
  assert.deepEqual([...by.get(`${R}/apps/word.js`).owners], ['word'], 'the shared window only registers it');
  assert.deepEqual(sorted(by.get('packages/doc/src/a.js').sides), ['main', 'renderer']);
});

test('a shared window file runs the apps that import it, the shared chunks and the Shell', () => {
  const map = made();
  assert.deepEqual(sorted(map.appsFor(`${R}/pen-deep.js`)), sorted(['word', ...always]));
  assert.deepEqual(sorted(map.appsFor(`${R}/both.js`)), sorted(['word', 'mail', ...always]));
  // Slides' checks open Mail's window: they go through a file Mail uses.
  const checks = CHECKS();
  checks.set('verify-apps.js', RUN.replace("await openIt('slides');", "await open('mail');"));
  assert.deepEqual(sorted(made({ checks }).appsFor(`${R}/both.js`)), sorted(['word', 'mail', 'slides', ...always]));
});

test('what the code does not prove runs every app', () => {
  const map = made();
  const answer = (file, since) => appsForPath(file, map, since);
  assert.deepEqual(answer(`${R}/frame.js`), ['shell'], 'the shared window imports it');
  assert.deepEqual(answer('packages/doc/src/a.js'), ['shell'], 'the main process imports it');
  assert.deepEqual(answer(`${R}/worker-by-url.js`), ['shell'], 'nothing imports it');
  assert.deepEqual(answer(`${MAIN}/documents.js`), ['shell'], 'a file of the main process');
  assert.deepEqual(answer(`${MAIN}/verify-every.js`), ['shell'], 'a check every chunk runs');
  assert.deepEqual(answer(`${MAIN}/verify-lost.js`), appsForPath(`${MAIN}/verify-lost.js`), 'a check no chunk reaches keeps the answer by name');
  assert.deepEqual(answer('packages/templates'), ['shell']);
  assert.deepEqual(answer('package-lock.json'), ['shell']);
  assert.deepEqual(answer(RUNNER, 'v1'), ['shell'], 'the runner, when the one before cannot be read');
  assert.deepEqual(answer(RUNNER), ['shell'], 'the runner, with no commit to compare with');
  // An app the gate has no chunk for: its files run every app.
  const strange = IMPORTS();
  strange.starts.renderer.paint = [`${R}/pen.js`];
  assert.deepEqual(appsForPath(`${R}/pen.js`, made({ imports: strange })), ['shell']);
  // A runner that was not read right: nothing the checks say is believed.
  for (const text of ['', RUN.replace("part('mail'", "part('post'")]) {
    const checks = CHECKS();
    checks.set('verify-apps.js', text);
    const blind = made({ checks });
    for (const f of [`${R}/pen.js`, `${MAIN}/verify-every.js`, RUNNER]) assert.deepEqual(appsForPath(f, blind, 'v1'), ['shell'], f);
  }
  // No import graph, and no map at all.
  assert.deepEqual(appsForPath(`${R}/pen.js`, made({ imports: null })), ['shell']);
  assert.deepEqual(appsForPath(`${R}/pen.js`, null), ['shell']);
});

test('a check file runs the chunks that run it, and a folder outside the desktop none', () => {
  const map = made({ before: () => RUN.replace('await start();', 'await start(0);'), outside: ['apps/online'] });
  assert.deepEqual(map.appsFor(`${MAIN}/verify-nib.js`), ['word']);
  assert.deepEqual(map.appsFor(RUNNER, 'v1'), [SHELL_ALONE]);
  assert.deepEqual(map.appsFor('apps/online/server.js'), []);
  assert.deepEqual(appsForChanges([RUNNER], map, 'v1'), ['shell'], 'the Shell chunk alone');
  assert.deepEqual(wantedForChanged('v1', [`${R}/pen.js`], map), VERIFY_APPS.filter((a) => a === 'shell' || a === 'word' || SHARED_CHUNKS.includes(a)));
  assert.deepEqual(wantedForChanged('', [`${R}/pen.js`], map), VERIFY_APPS, 'no tag to compare with');
  // A file every app shares beside it: every app.
  assert.deepEqual(appsForChanges([RUNNER, 'package.json'], map, 'v1'), VERIFY_APPS);
});

test('a fixture the checks load is part of the checks that name it', () => {
  const checks = CHECKS();
  checks.set('verify-notes.js', "export const verifyNotes = () => read('tests/fixtures/post.eml');");
  checks.set('verify-every.js', "export const verifyEvery = () => read('tests/fixtures/all.bin');");
  const map = made({ checks });
  assert.deepEqual(map.appsFor('tests/fixtures/post.eml'), ['mail']);
  assert.deepEqual(map.appsFor('tests/fixtures/all.bin'), ['shell']);
  assert.deepEqual(map.appsFor('tests/fixtures/engine-only.bin'), []);
});
