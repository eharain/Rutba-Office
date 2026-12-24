// The English copy Office carries (C15, L9; private design 1.4), as the
// release build checks it (tools/check-english-copy.mjs, run by dist.js):
// no copy, a copy taken unchecked or signed with another key, a changed
// file, a copy that lacks labels or has stale ones, and one that is not at
// this Office's version are all refused; the last passes in a test build that
// asks for it, with its gaps reported. Then the copy this branch carries,
// through the same check.
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import { spawnSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { keyOf, hashOf, codeLabels } from '../packages/office-shell/src/electron/language-packs.js';
import { envelopeOf, fileEntry } from '../tools/make-addon-vectors.mjs';
import { takeLangEn } from '../tools/take-lang-en.mjs';
import { englishCopyFaults, COPY_DIR, EARLIER } from '../tools/check-english-copy.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (file) => JSON.parse(fs.readFileSync(file, 'utf8'));
const OFFICE = read(path.join(ROOT, 'apps', 'desktop', 'package.json')).version;
const CONTRACT = read(path.join(ROOT, 'packages', 'office-shell', 'src', 'addons-contract.json'));

const LABELS = [{ message: 'Close' }, { message: 'Saved {name}' }];
const H = (m) => hashOf(keyOf(m));
const pair = crypto.generateKeyPairSync('ed25519');
const pem = pair.publicKey.export({ type: 'spki', format: 'pem' }).toString();
const contract = { ...CONTRACT, keys: { packages: [pem], release: [] } };

/** A released lang-en, as the packages repository leaves one, into a folder. */
function released(dir, { version = OFFICE, entries = { 'shell.close': { text: 'Close', source: H(LABELS[0]) }, 'shell.saved': { text: 'Saved {name}', source: H(LABELS[1]) } }, key = pair } = {}) {
  const body = `${JSON.stringify(entries, null, 2)}\n`;
  fs.mkdirSync(path.join(dir, 'lang-en'), { recursive: true });
  fs.writeFileSync(path.join(dir, 'lang-en', 'messages.json'), body);
  const manifest = { id: 'lang-en', kind: 'language', format: 2, version, revision: 1, tag: 'en', name: 'English', files: { 'messages.json': fileEntry(body) } };
  fs.writeFileSync(path.join(dir, 'lang-en.pack.json'), JSON.stringify(envelopeOf(manifest, key.privateKey)));
  return dir;
}

test('a release refuses no copy, an unchecked one, another key, a changed file, and gaps at this version', () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-en-copy-'));
  try {
    const check = (dir, more = {}) => englishCopyFaults({ dir, office: OFFICE, contract, labels: LABELS, ...more });
    assert.match(check(path.join(root, 'none')).faults.join(), /there is no English copy/);

    const good = path.join(root, 'good');
    takeLangEn({ from: released(path.join(root, 'r1')), to: good, keys: [pem], labels: LABELS, office: OFFICE });
    assert.deepEqual(check(good), { faults: [], report: null, version: OFFICE });

    const unchecked = path.join(root, 'unchecked');
    takeLangEn({ from: released(path.join(root, 'r2')), to: unchecked, keys: [], unchecked: true, labels: LABELS });
    assert.match(check(unchecked).faults.join(), /without its signature checked/);

    const other = path.join(root, 'other');
    takeLangEn({ from: released(path.join(root, 'r3'), { key: crypto.generateKeyPairSync('ed25519') }), to: other, keys: [], unchecked: true, labels: LABELS });
    assert.match(check(other).faults.join(), /not signed by Rutba/);

    fs.appendFileSync(path.join(good, 'lang-en', 'messages.json'), ' ');
    assert.match(check(good).faults.join(), /changed since it was signed/);

    const lacking = path.join(root, 'lacking');
    takeLangEn({ from: released(path.join(root, 'r4'), { entries: { 'shell.close': { text: 'Close', source: H(LABELS[0]) } } }), to: lacking, keys: [pem], labels: LABELS, office: OFFICE });
    assert.match(check(lacking).faults.join(), /lacks 1 labels the code uses \(first: Saved \{name\}\)/);

    const stale = path.join(root, 'stale');
    takeLangEn({ from: released(path.join(root, 'r5'), { entries: { 'shell.close': { text: 'Close', source: H(LABELS[0]) }, 'shell.saved': { text: 'Saved {name}', source: H(LABELS[1]) }, 'shell.gone': { text: 'Gone', source: H({ message: 'Gone' }) } } }), to: stale, keys: [pem], labels: LABELS, office: OFFICE });
    assert.match(check(stale).faults.join(), /1 entries the code no longer uses \(first: shell\.gone\)/);

    // A copy of another version: refused, and let through by a test build alone, its gaps said.
    const earlier = path.join(root, 'earlier');
    takeLangEn({ from: released(path.join(root, 'r6'), { version: '2.0.0', entries: { 'shell.close': { text: 'Close', source: H(LABELS[0]) } } }), to: earlier, keys: [pem], labels: LABELS, office: '2.0.0' });
    const refused = check(earlier);
    assert.equal(refused.faults.length, 1);
    assert.match(refused.faults[0], /^the copy is lang-en 2\.0\.0 r1, not .*: 1 labels uncovered, 0 stale\. A release carries its own/);
    const r = check(earlier, { earlier: true });
    assert.deepEqual(r.faults, []);
    assert.equal(r.report, `the copy is lang-en 2.0.0 r1, not ${OFFICE}: 1 labels uncovered, 0 stale (a test build, not a release)`);
    // Refused though it covers every label: the version alone is enough.
    const whole = path.join(root, 'whole');
    takeLangEn({ from: released(path.join(root, 'r7'), { version: '2.0.0' }), to: whole, keys: [pem], labels: LABELS, office: '2.0.0' });
    assert.match(check(whole).faults.join(), /0 labels uncovered, 0 stale\. A release carries its own/);
    // What the switch lets through is the version, and nothing else.
    fs.appendFileSync(path.join(earlier, 'lang-en', 'messages.json'), ' ');
    assert.match(check(earlier, { earlier: true }).faults.join(), /changed since it was signed/);
    assert.match(check(lacking, { earlier: true }).faults.join(), /lacks 1 labels/);
    assert.match(check(unchecked, { earlier: true }).faults.join(), /without its signature checked/);
  } finally {
    fs.rmSync(root, { recursive: true, force: true });
  }
});

test('only a build that asks for it lets the last release\'s English stand in, and no release does', () => {
  const at = (f) => fs.readFileSync(path.join(ROOT, f), 'utf8');
  assert.match(at('apps/desktop/build/dist.js'), /'check-english-copy\.mjs'\), \.\.\.process\.argv\.slice\(2\)\.filter\(\(a\) => a === '--earlier-english'\)\]/);
  assert.equal(EARLIER, '--earlier-english');
  for (const f of ['.github/workflows/release.yml', '.github/workflows/candidate.yml', 'package.json', 'apps/desktop/package.json']) assert.doesNotMatch(at(f), /earlier-english/, f);
  const run = spawnSync(process.execPath, [path.join(ROOT, 'tools', 'check-english-copy.mjs'), '--earlier'], { cwd: ROOT, encoding: 'utf8' });
  assert.equal(run.status, 1);
  assert.match(run.stderr, /does not know --earlier:/);
});

// Between the number moving and the new lang-en being taken the last copy is still here: its gaps are said, and the release build refuses it.
test('the copy this branch carries, as a test build checks it', (t) => {
  const labels = codeLabels(read(path.join(ROOT, 'packages', 'office-ui', 'src', 'catalogues', 'labels.json')));
  const r = englishCopyFaults({ dir: COPY_DIR, office: OFFICE, contract: CONTRACT, labels, earlier: true });
  if (!fs.existsSync(path.join(COPY_DIR, 'lang-en.pack.json'))) {
    // Taken at the release step (RELEASING.md): until then the release build refuses, as it must.
    assert.match(r.faults.join(), /there is no English copy/);
    t.diagnostic('no English copy yet: the release build refuses until the released lang-en is taken');
    return;
  }
  assert.deepEqual(r.faults, []);
  if (r.report) t.diagnostic(r.report);
});

test('the command takes a copy with the labels the code uses, read from their definitions (catalogues/labels.json), as a release runs it', () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-en-take-'));
  try {
    // A release of the English this branch carries, signed with a key made here.
    const entries = read(path.join(COPY_DIR, 'lang-en', 'messages.json'));
    const from = released(path.join(root, 'release'), { entries });
    const keys = path.join(root, 'keys.json');
    fs.writeFileSync(keys, JSON.stringify([pem]));
    const to = path.join(root, 'copy');
    const run = spawnSync(process.execPath, [path.join(ROOT, 'tools', 'take-lang-en.mjs'), from, '--keys', keys, '--to', to], { cwd: ROOT, encoding: 'utf8' });
    assert.equal(run.status, 0, run.stderr);
    const used = codeLabels(read(path.join(ROOT, 'packages', 'office-ui', 'src', 'catalogues', 'labels.json'))).length;
    assert.match(run.stdout, new RegExp(`of the ${used} labels the code uses`));
    assert.ok(fs.existsSync(path.join(to, 'lang-en.source.json')), 'taken where --to says, the committed copy untouched');
  } finally {
    fs.rmSync(root, { recursive: true, force: true });
  }
});
