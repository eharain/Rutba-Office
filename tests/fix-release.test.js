/**
 * Starting a fix release (tools/fix-release.js): the last published release
 * and the fix, with nothing else in it. Each test has a small repository of
 * its own in the temporary folder; nothing touches this one or the network.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { readArgs, USAGE, nextPatch, latestPublished, planFix, makeFix, checkFix, moveVersion, moveLock, isReleaseFile } from '../tools/fix-release.js';

const CONTRACT = 'packages/office-shell/src/addons-contract.json';
const json = (v) => `${JSON.stringify(v, null, 2)}\n`;

const temporary = () => fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-fix-'));
const gone = (dir) => fs.rmSync(dir, { recursive: true, force: true, maxRetries: 5 });
let made = null; // the first test's repository, copied for each
test.after(() => { if (made) gone(made.home); });

/** A repository with v2.30.0 tagged, a fix on a branch from it, and later work on main. */
function repository(t) {
  made ||= build();
  const home = temporary();
  t.after(() => gone(home));
  fs.cpSync(made.home, home, { recursive: true });
  return { ...made, ...handsOn(path.join(home, 'office')), home, folder: path.join(home, 'fix') };
}

/** git, a file and a commit in the repository at `root`. */
function handsOn(root) {
  const git = (...args) => execFileSync('git', args, { cwd: root, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
  const write = (file, text, at = root) => {
    fs.mkdirSync(path.dirname(path.join(at, file)), { recursive: true });
    fs.writeFileSync(path.join(at, file), text);
  };
  const commit = (subject, files) => {
    for (const [f, text] of Object.entries(files)) write(f, text);
    git('add', '-A');
    git('commit', '-q', '-m', subject);
    return git('rev-parse', 'HEAD');
  };
  return { root, git, write, commit };
}

/** Made by one `git fast-import`, not commit by commit: git starts slowly on a busy computer. */
function build() {
  const home = temporary();
  const root = path.join(home, 'office');
  fs.mkdirSync(path.join(home, 'no-hooks'));
  fs.mkdirSync(root);
  const { git } = handsOn(root);
  git('init', '-q', '-b', 'main');
  fs.appendFileSync(path.join(root, '.git', 'config'), '[user]\n\tname = Test\n\temail = test@example.invalid\n[core]\n\tautocrlf = false\n\thooksPath = ../no-hooks\n[commit]\n\tgpgsign = false\n');
  let mark = 0;
  const data = (text) => `data ${Buffer.byteLength(text)}\n${text}\n`;
  const commit = (branch, from, subject, files) => {
    mark++;
    return `commit refs/heads/${branch}\nmark :${mark}\ncommitter Test <test@example.invalid> ${1700000000 + mark} +0000\n${data(subject)}${from ? `from :${from}\n` : ''}${Object.entries(files).map(([file, text]) => `M 100644 inline ${file}\n${data(text)}`).join('')}\n`;
  };
  const story = [
    commit('main', 0, 'Release 2.30.0', {
      'package.json': json({ name: 'rutba-office', version: '2.30.0' }),
      'apps/desktop/package.json': json({ name: 'desktop', version: '2.30.0', dependencies: { zip: '1.0.0' } }),
      'package-lock.json': json({ version: '2.30.0', packages: { '': { version: '2.30.0' }, 'apps/desktop': { version: '2.30.0' }, 'node_modules/other': { version: '2.30.0' } } }),
      [CONTRACT]: json({ contract: 1, office: '2.30.0' }),
      'live.js': 'one\ntwo\nthree\n',
      'talk.js': 'a\n',
    }),
    'reset refs/tags/v2.30.0\nfrom :1\n\n',
    commit('fix-live', 1, 'Live: the first half', { 'live.js': 'one\nTWO\nthree\n' }),
    commit('fix-live', 2, 'Live: the second half', { 'live-sound.js': 'x\n' }),
    commit('main', 1, 'A feature for 2.31', { 'talk.js': 'a\nnew\n' }),
    commit('main', 4, 'Talk: a fix to the feature', { 'talk.js': 'a\nNEW\n' }),
    commit('main', 5, 'Slides: a fix on its own', { 'slides.js': 's\n' }),
  ].join('');
  execFileSync('git', ['fast-import', '--quiet'], { cwd: root, input: story, stdio: ['pipe', 'ignore', 'pipe'] });
  git('reset', '-q', '--hard');
  const [first, second, feature, later, small] = git('rev-parse', 'fix-live~1', 'fix-live', 'main~2', 'main~1', 'main').split('\n');
  return { home, first, second, feature, later, small };
}

test('the command line: a fix is named, and a word it does not know stops it', () => {
  assert.deepEqual(readArgs(['fix-live', 'abc', '--make', '--from', 'v2.30.0']), { help: false, make: true, check: false, from: 'v2.30.0', folder: null, fixes: ['fix-live', 'abc'] });
  assert.equal(readArgs(['x', '--help']).help, true);
  assert.equal(readArgs(['--check']).check, true);
  for (const bad of [[], ['--make'], ['x', '--mak'], ['x', '--from'], ['x', '--from', '--make'], ['--check', 'x'], ['--check', '--make']]) assert.throws(() => readArgs(bad), /nothing was made/, bad.join(' '));
  assert.match(USAGE, /--check/);
});

test('the number and the release it starts from', async () => {
  assert.equal(nextPatch('v2.30.0'), '2.30.1');
  assert.equal(nextPatch('v2.30.9'), '2.30.10');
  assert.throws(() => nextPatch('main'), /not a release's tag/);
  assert.equal(await latestPublished(async () => ({ ok: true, json: async () => ({ tag_name: 'v2.30.0' }) })), 'v2.30.0');
  await assert.rejects(latestPublished(async () => ({ ok: false, status: 403 })), /403.*--from/);
  await assert.rejects(latestPublished(async () => { throw new Error('offline'); }), /offline.*--from/);
});

test('what it would hold: every commit of a branch from the release, or the commits named', (t) => {
  const r = repository(t);
  const plan = planFix(r.root, 'v2.30.0', ['fix-live', r.small, r.second]);
  assert.equal(plan.version, '2.30.1');
  assert.deepEqual(plan.commits.map((c) => c.id), [r.first, r.second, r.small], 'oldest first, none twice');
  assert.deepEqual(plan.commits[1].files, ['live-sound.js']);
  // Later work never comes along unseen.
  r.git('checkout', '-q', '-b', 'fix-late', 'main');
  assert.deepEqual(planFix(r.root, 'v2.30.0', ['fix-late']).commits.map((c) => c.id), [r.feature, r.later, r.small], 'and what a branch brings is all listed');
  r.git('checkout', '-q', '--orphan', 'elsewhere');
  r.commit('Elsewhere', { 'e.js': 'e\n' });
  assert.throws(() => planFix(r.root, 'v2.30.0', ['elsewhere']), /was not made from v2\.30\.0/);
  assert.throws(() => planFix(r.root, 'v2.30.0', ['no-such-fix']), /no commit or branch/);
  assert.throws(() => planFix(r.root, 'v2.30.0', [r.git('rev-parse', 'v2.30.0')]), /in v2\.30\.0 already/);
  assert.throws(() => planFix(r.root, 'v2.29.0', [r.small]), /no tag v2\.29\.0/);
  r.git('checkout', '-q', 'fix-live');
  r.git('merge', '-q', '--no-edit', 'main');
  assert.throws(() => planFix(r.root, 'v2.30.0', ['fix-live']), /is a merge/);
  r.git('checkout', '-q', 'main');
  const moved = r.commit('Release 2.31.0', { 'package.json': json({ name: 'rutba-office', version: '2.31.0' }) });
  assert.throws(() => planFix(r.root, 'v2.30.0', [moved]), /moves the version/);
  r.git('tag', 'v2.30.1');
  assert.throws(() => planFix(r.root, 'v2.30.0', [r.small]), /tagged already/);
});

test('it makes the release and the fix alone, with the number moved, and leaves the checkout as it was', (t) => {
  const r = repository(t);
  const before = [r.git('rev-parse', 'HEAD'), r.git('status', '--porcelain')];
  const plan = planFix(r.root, 'v2.30.0', ['fix-live', r.small]);
  makeFix(r.root, plan, r.folder);
  const there = (...args) => execFileSync('git', args, { cwd: r.folder, encoding: 'utf8' }).trim();
  const read = (f) => fs.readFileSync(path.join(r.folder, f), 'utf8');
  assert.equal(there('branch', '--show-current'), 'fix-2.30.1');
  assert.deepEqual(there('diff', '--name-only', 'v2.30.0', 'HEAD').split('\n'), ['live-sound.js', 'live.js', 'slides.js'], 'nothing of the later work');
  assert.equal(read('talk.js'), 'a\n');
  assert.equal(JSON.parse(read('package.json')).version, '2.30.1');
  assert.equal(JSON.parse(read('apps/desktop/package.json')).version, '2.30.1');
  assert.equal(JSON.parse(read(CONTRACT)).office, '2.30.1');
  assert.deepEqual(Object.values(JSON.parse(read('package-lock.json')).packages).map((p) => p.version), ['2.30.1', '2.30.1', '2.30.0']);
  assert.deepEqual([r.git('rev-parse', 'HEAD'), r.git('status', '--porcelain')], before);
  assert.throws(() => makeFix(r.root, plan, r.folder), /there already/);
  assert.throws(() => makeFix(r.root, plan, path.join(r.home, 'again')), /branch fix-2\.30\.1 is there already/);
  // Held to it: first with the number not committed, then as it should be.
  assert.deepEqual(checkFix(r.folder, 'v2.30.0'), { faults: ['4 files are not committed'], fixes: 3 });
  there('commit', '-q', '-am', 'Release 2.30.1: the version');
  assert.deepEqual(checkFix(r.folder, 'v2.30.0'), { faults: [], fixes: 3 });
  // Anything beside the fixes is found: later work, a fix changed on the way, a dependency moved with the number.
  r.write('talk.js', 'a\nnew\n', r.folder);
  there('commit', '-q', '-am', 'One more thing');
  r.write('slides.js', 's\nand more\n', r.folder);
  there('commit', '-q', '-am', `Slides: a fix on its own\n\n(cherry picked from commit ${r.small})`);
  r.write('apps/desktop/package.json', json({ name: 'desktop', version: '2.30.1', dependencies: { zip: '2.0.0' } }), r.folder);
  there('commit', '-q', '-am', 'Release 2.30.1: the version');
  const { faults, fixes } = checkFix(r.folder, 'v2.30.0');
  assert.equal(fixes, 3);
  assert.equal(faults.length, 3, faults.join('\n'));
  assert.match(faults[0], /"One more thing" is not taken from a fix and changes talk\.js$/);
  assert.match(faults[1], new RegExp(`"Slides: a fix on its own" is not the change ${r.small.slice(0, 8)} made$`));
  assert.equal(faults[2], 'apps/desktop/package.json differs from v2.30.0 in more than the version');
  assert.match(checkFix(r.root, 'v2.30.0').faults.join('\n'), /holds no fix/);
});

test('a fix that needs later work stops it, and what it made is gone again', (t) => {
  const r = repository(t);
  const plan = planFix(r.root, 'v2.30.0', [r.small, r.later]);
  assert.throws(() => makeFix(r.root, plan, r.folder), /"Talk: a fix to the feature" does not go onto v2\.30\.0 as it is \(talk\.js\)/);
  assert.equal(fs.existsSync(r.folder), false);
  assert.equal(r.git('branch', '--list', 'fix-2.30.1'), '');
  assert.equal(r.git('worktree', 'list').split('\n').length, 1);
});

test('the version moves in its own places only', () => {
  assert.equal(moveVersion('{ "version": "2.30.0", "needs": "2.30.0" }', 'version', '2.30.0', '2.30.1'), '{ "version": "2.30.1", "needs": "2.30.0" }');
  assert.throws(() => moveVersion('{ "version": "2.29.0" }', 'version', '2.30.0', '2.30.1'), /in 0 places/);
  assert.throws(() => moveLock(json({ version: '2.29.0', packages: {} }), '2.30.0', '2.30.1'), /says 2\.29\.0/);
  // The real files move, and in the number alone.
  const real = (f) => fs.readFileSync(new URL(`../${f}`, import.meta.url), 'utf8');
  const now = JSON.parse(real('package.json')).version;
  const changed = (a, b) => a.split('\n').filter((l, i) => l !== b.split('\n')[i]).length;
  for (const [f, key] of [['package.json', 'version'], ['apps/desktop/package.json', 'version'], [CONTRACT, 'office']]) assert.equal(changed(real(f), moveVersion(real(f), key, now, '99.0.1')), 1, f);
  assert.equal(changed(real('package-lock.json'), moveLock(real('package-lock.json'), now, '99.0.1')), 3);
  assert.equal(isReleaseFile('docs/releases/v2.30.1.md'), true);
  assert.equal(isReleaseFile('apps/desktop/main/main.js'), false);
});
