/**
 * The upgrade test's judgement (tools/upgrade-check.js): which release is the
 * previous one, what the files are called, the profile an older version is
 * started on, when it has run, and whether the newer one kept what it found.
 * The running itself (tools/upgrade-test.js) needs the executables and is
 * run by hand or by .github/workflows/upgrade.yml.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { parseVersion, compareVersions, previousRelease, newestRelease, assetName, seedProfile, olderHasRun, judgeUpgrade, profileFiles, goneFromProfile, judgeInstallRace, judgeRegistration, judgeLayout, judgeStaleUserEntry, documentsOpened } from '../tools/upgrade-check.js';

test('versions compare as numbers, a pre-release before its release', () => {
  assert.equal(parseVersion('v2.0.0').text, '2.0.0');
  assert.equal(parseVersion('nonsense'), null);
  assert.equal(compareVersions('1.51.0', '2.0.0'), -1);
  assert.equal(compareVersions('1.10.0', '1.9.3'), 1, 'not as text');
  assert.equal(compareVersions('2.0.0-beta.1', '2.0.0'), -1);
  assert.equal(compareVersions('v2.0.0', '2.0.0'), 0);
});

test('the previous release is the newest published one older than the target, drafts left out', () => {
  const releases = [
    { tag_name: 'v2.1.0', draft: true },
    { tag_name: 'v2.0.0', draft: false },
    { tag_name: 'v1.51.0', draft: false },
    { tag_name: 'v1.9.0', draft: false },
    { tag_name: 'not-a-version', draft: false },
  ];
  assert.equal(previousRelease(releases, '2.1.0').tag_name, 'v2.0.0');
  assert.equal(previousRelease(releases, '2.0.0').tag_name, 'v1.51.0');
  assert.equal(previousRelease(releases, '1.9.0'), null);
  assert.equal(newestRelease(releases).tag_name, 'v2.0.0', 'a draft is nobody\'s newest');
});

test('the files are named as electron-builder.config.cjs names them', () => {
  assert.equal(assetName('v2.0.0', 'portable'), 'Rutba-Office-2.0.0-portable.exe');
  assert.equal(assetName('2.0.0', 'installer'), 'Rutba-Office-2.0.0-win-x64.exe');
  assert.throws(() => assetName('2.0.0', 'dmg'));
});

const profile = () => fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-upgrade-test-'));

test('the seeded profile has settings, a marker and a recent document, with updates and the notice board off', () => {
  const dir = profile();
  try {
    const seeded = seedProfile(dir, { document: 'C:\\docs\\a.docx', token: 'abc' });
    const settings = JSON.parse(fs.readFileSync(path.join(dir, 'settings.json'), 'utf8'));
    assert.equal(settings['upgradeTest.marker'], 'abc');
    assert.equal(settings['updates.automatic'], false, 'the older version must not fetch an update while under test');
    assert.equal(settings['announcements.enabled'], false);
    assert.deepEqual(seeded.settings, settings);
    assert.equal(JSON.parse(fs.readFileSync(path.join(dir, 'recent.json'), 'utf8'))[0].path, 'C:\\docs\\a.docx');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('the older version has run once it records itself as the version that ran last, and opened its document when asked to', () => {
  const dir = profile();
  try {
    seedProfile(dir, { document: path.join(dir, 'a.docx'), token: 't' });
    assert.equal(olderHasRun(dir, '1.51.0'), false);
    const settings = JSON.parse(fs.readFileSync(path.join(dir, 'settings.json'), 'utf8'));
    fs.writeFileSync(path.join(dir, 'settings.json'), JSON.stringify({ ...settings, 'updates.lastRun': '1.51.0' }));
    assert.equal(olderHasRun(dir, 'v1.51.0'), true);
    assert.equal(olderHasRun(dir, '1.51.0', { document: path.join(dir, 'b.docx') }), false);
    assert.equal(olderHasRun(dir, '1.51.0', { document: path.join(dir, 'a.docx') }), true);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

const seeded = { settings: { theme: 'dark', 'upgradeTest.marker': 'abc' }, document: path.resolve('docs/a.docx') };
const good = () => ({
  version: '2.0.0',
  settings: { theme: 'dark', 'upgradeTest.marker': 'abc', 'updates.lastRun': '2.0.0', 'updates.arrived': { from: '1.51.0', to: '2.0.0', seen: false } },
  recent: [{ path: path.resolve('docs/a.docx') }],
  feed: { ok: true, version: '2.0.0', files: [{ url: 'Rutba-Office-2.0.0-win-x64.exe', sha512: 'x', size: 1 }] },
});

test('an upgrade that kept everything is proven, with the evidence said', () => {
  const v = judgeUpgrade({ from: 'v1.51.0', to: '2.0.0', seeded, report: good() });
  assert.deepEqual(v.failures, []);
  assert.equal(v.ok, true);
  assert.ok(v.evidence.some((e) => /arrival is recorded, 1\.51\.0 to 2\.0\.0/.test(e)));
  assert.ok(v.evidence.some((e) => /updater read the feed: 2\.0\.0/.test(e)));
});

test('each thing an upgrade can lose is a failure of its own', () => {
  const lost = (change, pattern, opts = {}) => {
    const report = good();
    change(report);
    const v = judgeUpgrade({ from: '1.51.0', to: '2.0.0', seeded, report, ...opts });
    assert.equal(v.ok, false);
    assert.ok(v.failures.some((f) => pattern.test(f)), v.failures.join(' | '));
  };
  lost((r) => { r.version = '1.51.0'; }, /says it is 1\.51\.0/);
  lost((r) => { delete r.settings.theme; }, /setting theme was "dark"/);
  lost((r) => { delete r.settings['upgradeTest.marker']; }, /upgradeTest\.marker/);
  lost((r) => { r.settings['updates.arrived'] = null; }, /arrival is null/);
  lost((r) => { r.recent = []; }, /recent list lost/);
  lost((r) => { r.feed = { ok: false, error: 'net::ERR_INTERNET_DISCONNECTED' }; }, /did not read the feed: net::ERR/);
  assert.equal(judgeUpgrade({ from: '1.51.0', to: '2.0.0', seeded, report: { ...good(), feed: null }, feed: false }).ok, true, '--no-feed leaves the feed out');
  assert.deepEqual(judgeUpgrade({ from: '1.51.0', to: '2.0.0', seeded, report: null }).failures, ['the newer version wrote no report']);
});

test('an update that meets the app still closing must install once the app has closed', () => {
  const base = { race: 'close', limitSeconds: 300, from: '1.51.0', to: '2.0.0', closedAfter: 3.2 };
  const ok = judgeInstallRace({ ...base, exit: 0, seconds: 9, copies: ['2.0.0 user'] });
  assert.equal(ok.ok, true, ok.failures.join(' | '));
  assert.ok(ok.evidence.some((e) => /closed 3\.2 s after it started/.test(e)));
  const error2 = judgeInstallRace({ ...base, exit: 2, seconds: 4, copies: ['1.51.0 user'] });
  assert.deepEqual(error2.failures, ['the installer ended with 2 while the app was closing', 'the registry has 1.51.0 user, not one copy of 2.0.0']);
  assert.match(judgeInstallRace({ ...base, exit: 'timeout', seconds: 300, copies: [] }).failures[0], /still running after 300 s/);
  assert.match(judgeInstallRace({ ...base, exit: 0, seconds: 9, copies: ['2.0.0 user', '1.51.0 machine'] }).failures[0], /not one copy of 2\.0\.0/);
});

test('an update that meets the app left open closes it itself and installs, as the installer has since 2.1.0', () => {
  const base = { race: 'never-close', limitSeconds: 180, from: '2.0.0', to: '2.1.0' };
  // As the first run on a runner found it: 13 s, the copy ended, one 2.1.0.
  const clean = judgeInstallRace({ ...base, exit: 0, seconds: 13, copies: ['2.1.0 user'], appEnded: true });
  assert.equal(clean.ok, true, clean.failures.join(' | '));
  assert.match(judgeInstallRace({ ...base, exit: 'timeout', seconds: 180, copies: ['2.0.0 user'] }).failures[0], /hung: still running after 180 s/);
  assert.match(judgeInstallRace({ ...base, exit: 2, seconds: 17, copies: ['2.0.0 user'] }).failures.join(' | '), /ended with 2: the copy left open was not closed for it/, 'the 1.51 to 2.0 failure');
  assert.match(judgeInstallRace({ ...base, exit: 0, seconds: 1, copies: ['2.1.0 user'], appEnded: true }).failures[0], /without waiting 5 s/);
  assert.match(judgeInstallRace({ ...base, exit: 0, seconds: 13, copies: ['2.1.0 user'], appEnded: false }).failures[0], /still running when the installer finished/);
  assert.match(judgeInstallRace({ ...base, exit: 0, seconds: 13, copies: ['2.1.0 user', '2.0.0 machine'], appEnded: true }).failures[0], /not one copy of 2\.1\.0/);
  assert.throws(() => judgeInstallRace({ ...base, race: 'sometimes', exit: 0, seconds: 1, copies: [] }));
});

test('from 2.25.0 the newer copy must have shown its first window and drawn it', () => {
  const seen = (window) => judgeUpgrade({ from: '2.24.0', to: '2.25.0', seeded, report: { ...good(), version: '2.25.0', settings: { ...good().settings, 'updates.lastRun': '2.25.0' }, window } }).failures.filter((f) => /first window/.test(f));
  assert.deepEqual(seen({ visible: true, drawn: true }), []);
  assert.equal(seen({ visible: false, drawn: true }).length, 1);
  assert.equal(seen({ visible: true, drawn: false }).length, 1);
  assert.equal(seen(undefined).length, 1);
});

test('from 2.26.0 the newer copy must show a process the engine starts held, from the archive', () => {
  const at = (engineChild, packaged = true) => judgeUpgrade({ from: '2.25.1', to: '2.26.0', seeded, report: { ...good(), version: '2.26.0', packaged, window: { visible: true, drawn: true }, settings: { ...good().settings, 'updates.lastRun': '2.26.0', 'updates.arrived': { from: '2.25.1', to: '2.26.0' } }, engineChild } });
  const asar = 'C:\\Users\\x\\AppData\\Local\\Programs\\Rutba Office\\resources\\app.asar\\node_modules\\@rutba\\office-shell\\src\\electron\\pack-resolve-child.js';
  const held = { bootstrap: asar, fromArchive: true, first: 'engine', above: 'Cannot import only-above: an add-on imports only what it carries in its own folder', error: null };
  const ok = at(held);
  assert.deepEqual(ok.failures, []);
  assert.ok(ok.evidence.some((e) => /held to its folder, started by pack-resolve-child\.js/.test(e)));
  const engine = (v) => v.failures.filter((f) => /speech engine starts/.test(f));
  assert.equal(engine(at(undefined)).length, 1, 'no answer is a failure');
  assert.equal(engine(at({ ...held, above: 'above' })).length, 1, 'the import from above let through');
  assert.equal(engine(at({ ...held, first: null, error: 'the check process ended (1) without answering' })).length, 1, 'the child did not start');
  assert.equal(engine(at({ ...held, fromArchive: false })).length, 1, 'a packaged copy that started it from elsewhere');
  assert.deepEqual(engine(at({ ...held, fromArchive: false }, false)), [], 'an unpacked run from the source has no archive');
  // A candidate is asked as its release will be.
  const rc = (engineChild) => judgeUpgrade({ from: '2.25.1', to: '2.26.0-rc.1', seeded, report: { ...good(), version: '2.26.0-rc.1', packaged: true, window: { visible: true, drawn: true }, settings: { ...good().settings, 'updates.lastRun': '2.26.0-rc.1', 'updates.arrived': { from: '2.25.1', to: '2.26.0-rc.1' } }, engineChild } });
  assert.equal(engine(rc(undefined)).length, 1, 'a 2.26.0 candidate without the answer fails');
  assert.deepEqual(rc(held).failures, []);
  assert.deepEqual(engine(judgeUpgrade({ from: '2.24.0', to: '2.25.0', seeded, report: { ...good(), version: '2.25.0', window: { visible: true, drawn: true }, settings: { ...good().settings, 'updates.lastRun': '2.25.0', 'updates.arrived': { from: '2.24.0', to: '2.25.0' } } } })), [], 'not asked of 2.25');
});

const MACHINE = 'C:\\Program Files\\Rutba Office';
const USER = 'C:\\Users\\x\\AppData\\Local\\Programs\\Rutba Office';
const machineEntry = { scope: 'machine', version: '2.26.0', installLocation: MACHINE, works: true };

test('after an install the entry says the version installed, in the scope installed, names its folder, and none is left in the other scope', () => {
  const ok = judgeRegistration({ to: '2.26.0', scope: 'machine', entries: [machineEntry] });
  assert.deepEqual(ok.failures, []);
  assert.ok(ok.evidence.some((e) => /names its folder, C:\\Program Files\\Rutba Office/.test(e)));
  const failed = (scope, entries, pattern, to = '2.26.0') => {
    const v = judgeRegistration({ to, scope, entries });
    assert.equal(v.ok, false);
    assert.ok(v.failures.some((f) => pattern.test(f)), v.failures.join(' | '));
  };
  // The owner's PC as the PM read it: a per-user 2.26.0 copy, its entry still 2.18.0 with no InstallLocation.
  failed('user', [{ scope: 'user', version: '2.18.0', installLocation: '', works: false }], /says 2\.18\.0, not 2\.26\.0/);
  failed('user', [{ scope: 'user', version: '2.18.0', installLocation: '', works: false }], /names no folder/);
  failed('machine', [{ ...machineEntry, installLocation: USER, works: false }], /names .*Programs\\Rutba Office, which holds no working copy/);
  failed('machine', [], /no entry for machine/);
  failed('machine', [machineEntry, { scope: 'user', version: '2.18.0', installLocation: '', works: false }], /an entry is left for user: 2\.18\.0 \(user, no InstallLocation\)/);
  failed('machine', [machineEntry, machineEntry], /2 entries for machine/);
  // Before 2.26.0 the installer wrote no InstallLocation: not asked of it.
  assert.equal(judgeRegistration({ to: '2.25.0', scope: 'user', entries: [{ scope: 'user', version: '2.25.0', installLocation: '', works: false }] }).ok, true);
  assert.equal(judgeRegistration({ to: '2.26.0-rc.1', scope: 'user', entries: [{ scope: 'user', version: '2.26.0-rc.1', installLocation: '', works: false }] }).ok, false, 'a candidate is asked as its release');
});

test('the owner\'s 2.26.0 fault: beside a stale per-user entry the copy stays for all users, no husk, and the pin opens Documents', () => {
  const whole = { dir: MACHINE, scope: 'machine', exe: true, asar: true };
  const good = {
    to: '2.26.0',
    entries: [machineEntry],
    machineDir: MACHINE,
    folders: [whole, { dir: USER, scope: 'user', exe: false, asar: false }],
    link: { target: `${MACHINE}\\Rutba Office.exe`, arguments: '--app=word', exe: true, asar: true },
    titles: ['Rutba Documents'],
  };
  const ok = judgeStaleUserEntry(good);
  assert.deepEqual(ok.failures, []);
  assert.ok(ok.evidence.some((e) => /cold click on the pin opened Rutba Documents/.test(e)));
  const failed = (change, pattern) => {
    const v = judgeStaleUserEntry({ ...good, ...change });
    assert.equal(v.ok, false);
    assert.ok(v.failures.some((f) => pattern.test(f)), v.failures.join(' | '));
  };
  // What 2.26.0 did: went per-user and left the program alone in Program Files, which the pin started.
  const husk = { dir: MACHINE, scope: 'machine', exe: true, asar: false };
  const asItWas = {
    entries: [{ scope: 'user', version: '2.26.0', installLocation: USER, works: true }],
    folders: [husk, { dir: USER, scope: 'user', exe: true, asar: true }],
    link: { ...good.link, asar: false },
    titles: [],
  };
  const fault = judgeStaleUserEntry({ ...good, ...asItWas });
  assert.equal(fault.ok, false);
  for (const pattern of [/no entry for machine/, /an entry is left for user/, /no working copy for all users/, /a husk .*Program Files\\Rutba Office/, /the pin starts a husk/, /opened no Documents window \(no window\)/]) {
    assert.ok(fault.failures.some((f) => pattern.test(f)), `${pattern}: ${fault.failures.join(' | ')}`);
  }
  failed({ link: { target: `${MACHINE}\\Rutba Office.exe`, arguments: '--app=word', exe: false, asar: false } }, /the pin's target is gone/);
  failed({ link: { ...good.link, arguments: '' } }, /lost its --app=word/);
  failed({ titles: ['Rutba Office'] }, /opened no Documents window \(Rutba Office\)/);
  assert.equal(documentsOpened(['Rutba Word']), true, 'the title before 1.29.0');
  assert.equal(documentsOpened(['Error']), false);
});

test('every layout an install can meet keeps the kind of copy there was and its folder, with one copy left and the pin whole', () => {
  const CUSTOM = 'C:\\Users\\x\\AppData\\Local\\Rutba Office Test Folder\\Rutba Office';
  const pin = (dir) => ({ target: `${dir}\\Rutba Office.exe`, arguments: '--app=word', exe: true, asar: true });
  const layout = (scope, dir, more = []) => ({
    to: '2.26.0',
    scope,
    dir,
    entries: [{ scope, version: '2.26.0', installLocation: dir, works: true }],
    folders: [{ dir, scope, exe: true, asar: true }, ...more],
    link: pin(dir),
    titles: ['Rutba Documents'],
  });
  const empty = (dir, scope) => ({ dir, scope, exe: false, asar: false });
  // Per-user, all users, a custom folder, both kinds (all users kept) and a husk made whole: each passes as it should end.
  for (const good of [layout('user', USER, [empty(MACHINE, 'machine')]), layout('machine', MACHINE, [empty(USER, 'user')]), layout('user', CUSTOM, [empty(USER, 'user'), empty(MACHINE, 'machine')])]) {
    assert.deepEqual(judgeLayout(good).failures, [], `${good.scope} in ${good.dir}`);
  }
  const failed = (v, pattern) => {
    assert.equal(v.ok, false);
    assert.ok(v.failures.some((f) => pattern.test(f)), `${pattern}: ${v.failures.join(' | ')}`);
  };
  // A custom folder given up for the default one.
  const custom = layout('user', CUSTOM);
  failed(judgeLayout({ ...custom, entries: [{ scope: 'user', version: '2.26.0', installLocation: USER, works: true }], folders: [{ dir: USER, scope: 'user', exe: true, asar: true }, empty(CUSTOM, 'user')], link: pin(USER) }), /its folder moved: .*Programs\\Rutba Office, not .*Test Folder/);
  failed(judgeLayout({ ...custom, folders: [empty(CUSTOM, 'user')] }), /no working copy for this person in .*Test Folder/);
  // Both kinds left in place, or the per-user copy moved under all users: two copies.
  failed(judgeLayout(layout('machine', MACHINE, [{ dir: USER, scope: 'user', exe: true, asar: true }])), /a second copy is left: .*Programs\\Rutba Office \(user\)/);
  // A per-user copy over an all-users one that the install changed to all users.
  const moved = layout('user', USER);
  failed(judgeLayout({ ...moved, entries: [{ ...machineEntry }], folders: [empty(USER, 'user'), { dir: MACHINE, scope: 'machine', exe: true, asar: true }] }), /no entry for user/);
  // A husk beside the copy kept, left where it was.
  failed(judgeLayout(layout('user', USER, [{ dir: MACHINE, scope: 'machine', exe: true, asar: false }])), /a husk .*Program Files\\Rutba Office/);
  // An update that is not elevated, with only a husk left for all users: per-user, the husk left where it is said to stay.
  const unelevated = layout('user', USER, [{ dir: MACHINE, scope: 'machine', exe: true, asar: false }]);
  const leftOk = judgeLayout({ ...unelevated, husksLeft: [MACHINE] });
  assert.deepEqual(leftOk.failures, []);
  assert.ok(leftOk.evidence.some((e) => /husk in C:\\Program Files\\Rutba Office is left, as an install that is not elevated must leave it/.test(e)));
  failed(judgeLayout({ ...unelevated, husksLeft: [CUSTOM] }), /a husk .*Program Files\\Rutba Office/);
  // A helper of the older copy left running from its program through the update (the owner's PC): ended, or caught.
  assert.deepEqual(judgeLayout({ ...layout('machine', MACHINE), held: { ended: true } }).failures, []);
  failed(judgeLayout({ ...layout('machine', MACHINE), held: { ended: false } }), /helper left running from the older program is still running/);
  // Before 2.26.0 the entry named no folder: its folder is not asked.
  const older = layout('machine', MACHINE);
  assert.deepEqual(judgeLayout({ ...older, to: '2.25.0', entries: [{ scope: 'machine', version: '2.25.0', installLocation: '', works: false }] }).failures, []);
});

test('a report from before 2.25.0 is not asked about a window it could not see', () => {
  assert.deepEqual(judgeUpgrade({ from: '1.51.0', to: '2.0.0', seeded, report: good() }).failures.filter((f) => /first window/.test(f)), []);
});

test('an upgrade that takes away what the older copy left is caught; the browser engine\'s folders and locks are not', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-upgrade-profile-'));
  try {
    fs.mkdirSync(path.join(dir, 'mail', 'one'), { recursive: true });
    fs.mkdirSync(path.join(dir, 'Cache'));
    fs.mkdirSync(path.join(dir, 'GPUPersistentCache', 'DawnGraphiteCache', 'Q2URJCNG'), { recursive: true });
    fs.writeFileSync(path.join(dir, 'GPUPersistentCache', 'DawnGraphiteCache', 'Q2URJCNG', 'cache.db'), 'x');
    // Only at the top of the profile, where Chromium keeps it: a folder of that name in a person's own is theirs.
    fs.mkdirSync(path.join(dir, 'mail', 'GPUPersistentCache'));
    fs.writeFileSync(path.join(dir, 'mail', 'GPUPersistentCache', 'index'), 'x');
    fs.writeFileSync(path.join(dir, 'settings.json'), '{}');
    fs.writeFileSync(path.join(dir, 'mail', 'one', 'index'), 'x');
    fs.writeFileSync(path.join(dir, 'Cache', 'data_0'), 'x');
    fs.writeFileSync(path.join(dir, 'mail', 'one', 'a.lock'), 'x');
    const before = profileFiles(dir);
    assert.deepEqual(before, ['mail/GPUPersistentCache/index', 'mail/one/a.lock', 'mail/one/index', 'settings.json']);
    fs.rmSync(path.join(dir, 'mail', 'one', 'a.lock'));
    assert.deepEqual(goneFromProfile(before, profileFiles(dir)), []);
    fs.rmSync(path.join(dir, 'mail', 'one', 'index'));
    assert.deepEqual(goneFromProfile(before, profileFiles(dir)), ['mail/one/index']);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
