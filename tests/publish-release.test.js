/**
 * Publishing a release (tools/publish-release.js): made as a draft, every
 * file uploaded, the update feed read back from the release and held to the
 * files, and only then published. A stand-in for GitHub here records what
 * was asked of it; nothing touches the network.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { releaseAssets, parseFeed, checkFeed, sha512Of, publishRelease, gateProblem, exceptionOf, EXCEPTIONS, gateRecordOf, renote, packagesFeedProblems, PACKAGES_KEYS, readArgs, USAGE } from '../tools/publish-release.js';
import { FEED_WORDS } from '../packages/office-shell/src/electron/addons-compat.js';
import { canonical } from '../packages/office-shell/src/electron/packs.js';

const TAG = 'v2.1.0';
const INSTALLER = 'Rutba-Office-2.1.0-win-x64.exe';
const PORTABLE = 'Rutba-Office-2.1.0-portable.exe';

/** A build directory as `npm run dist:win` leaves it, with this version's files and an older one's. */
function buildDir({ feedFor = null, feedVersion = '2.1.0', blockmap = true, feed = true } = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-publish-'));
  const installer = Buffer.from('the installer of 2.1.0, a stand-in for a hundred megabytes');
  fs.writeFileSync(path.join(dir, INSTALLER), installer);
  fs.writeFileSync(path.join(dir, PORTABLE), Buffer.from('the portable executable'));
  if (blockmap) fs.writeFileSync(path.join(dir, `${INSTALLER}.blockmap`), Buffer.from('blockmap'));
  fs.writeFileSync(path.join(dir, 'Rutba-Office-2.0.0-win-x64.exe'), Buffer.from('last version'));
  fs.writeFileSync(path.join(dir, 'builder-debug.yml'), 'x');
  const described = feedFor ?? installer;
  const sha = sha512Of(described);
  if (feed) {
    fs.writeFileSync(
      path.join(dir, 'latest.yml'),
      `version: ${feedVersion}\nfiles:\n  - url: ${INSTALLER}\n    sha512: ${sha}\n    size: ${described.length}\npath: ${INSTALLER}\nsha512: ${sha}\nreleaseDate: '2026-10-15T11:10:26.493Z'\n`
    );
  }
  return dir;
}

/** GitHub, as far as publishing goes, in memory. `failUpload` names a file whose upload fails once. */
function fakeGitHub({ releases = [], failUpload = null } = {}) {
  const calls = [];
  let nextId = 100;
  const state = { releases: releases.map((r) => ({ assets: [], ...r })) };
  const find = (release) => state.releases.find((r) => r.id === release.id);
  const client = {
    listReleases: async () => {
      calls.push('list');
      return state.releases.map(({ assets, ...r }) => r);
    },
    createRelease: async (body) => {
      calls.push(`create draft=${body.draft} prerelease=${body.prerelease}`);
      const r = { id: nextId++, ...body, html_url: `https://github.com/r/${body.tag_name}`, upload_url: 'https://uploads/x{?name}', assets: [] };
      state.releases.push(r);
      return r;
    },
    listAssets: async (release) => find(release).assets.map(({ bytes, ...a }) => a),
    deleteAsset: async (release, asset) => {
      calls.push(`delete ${asset.name}`);
      find(release).assets = find(release).assets.filter((a) => a.id !== asset.id);
    },
    uploadAsset: async (release, name, file) => {
      if (failUpload === name) {
        failUpload = null;
        calls.push(`upload ${name} FAILED`);
        throw new Error('POST upload → 502 Bad Gateway');
      }
      calls.push(`upload ${name}`);
      const bytes = fs.readFileSync(file);
      find(release).assets.push({ id: nextId++, name, size: bytes.length, state: 'uploaded', bytes, digest: `sha256:${crypto.createHash('sha256').update(bytes).digest('hex')}` });
    },
    downloadAsset: async (release, asset) => {
      calls.push(`download ${asset.name}`);
      return find(release).assets.find((a) => a.id === asset.id).bytes;
    },
    updateRelease: async (release, body) => {
      calls.push(`update draft=${body.draft} tag=${body.tag_name}`);
      Object.assign(find(release), body);
      const { assets, ...r } = find(release);
      return r;
    },
  };
  return { client, calls, state };
}

const quiet = () => {};

test('the files of this version go up, the update feeds last, nothing of an older version and no build log', () => {
  const names = ['latest.yml', INSTALLER, `${INSTALLER}.blockmap`, PORTABLE, 'Rutba-Office-2.0.0-win-x64.exe', 'builder-debug.yml', 'builder-effective-config.yaml', 'win-unpacked', 'Rutba-Office-2.1.0-x86_64.AppImage', 'latest-linux.yml', 'Rutba-Office-2.1.0-sbom.cdx.json', 'Rutba-Office-2.0.0-sbom.cdx.json'];
  assert.deepEqual(releaseAssets(names, TAG), ['Rutba-Office-2.1.0-portable.exe', 'Rutba-Office-2.1.0-sbom.cdx.json','Rutba-Office-2.1.0-win-x64.exe', 'Rutba-Office-2.1.0-win-x64.exe.blockmap', 'Rutba-Office-2.1.0-x86_64.AppImage', 'latest-linux.yml', 'latest.yml']);
});

test("each app's pack of this version goes up, for Add or remove apps to fetch", () => {
  const names = ['latest.yml', INSTALLER, 'Rutba-Office-2.1.0-mail.pack', 'Rutba-Office-2.1.0-word.pack', 'Rutba-Office-2.0.0-mail.pack'];
  assert.deepEqual(releaseAssets(names, TAG), ['Rutba-Office-2.1.0-mail.pack', 'Rutba-Office-2.1.0-win-x64.exe', 'Rutba-Office-2.1.0-word.pack', 'latest.yml']);
});

test('the update feed is read as electron-builder writes it', () => {
  const feed = parseFeed("version: 2.0.1\r\nfiles:\r\n  - url: Rutba-Office-2.0.1-win-x64.exe\r\n    sha512: YCra/x==\r\n    size: 119234685\r\npath: Rutba-Office-2.0.1-win-x64.exe\r\nsha512: YCra/x==\r\nreleaseDate: '2026-10-15T11:10:26.493Z'\r\n");
  assert.equal(feed.version, '2.0.1');
  assert.deepEqual(feed.files, [{ url: 'Rutba-Office-2.0.1-win-x64.exe', sha512: 'YCra/x==', size: 119234685 }]);
  assert.equal(feed.path, 'Rutba-Office-2.0.1-win-x64.exe');
  assert.equal(feed.releaseDate, '2026-10-15T11:10:26.493Z');
});

test('the leftCore line of a feed is read, and held to the contract when the release names one', () => {
  assert.deepEqual(parseFeed("version: 2.1.0\nleftCore: ['ar', 'hi', 'ur']\n").leftCore, ['ar', 'hi', 'ur']);
  assert.deepEqual(parseFeed('version: 2.1.0\r\nleftCore: []\r\n').leftCore, []);
  const local = new Map([[INSTALLER, { size: 10, sha512: 'right' }]]);
  const uploaded = new Map([[INSTALLER, 10], [`${INSTALLER}.blockmap`, 3]]);
  const feed = (over = {}) => ({ version: '2.1.0', files: [{ url: INSTALLER, sha512: 'right', size: 10 }], path: INSTALLER, sha512: 'right', ...over });
  const check = (f, leftCore) => checkFeed({ name: 'latest.yml', feed: f, tag: TAG, uploaded, local, leftCore });
  assert.deepEqual(check(feed({ leftCore: ['ur', 'ar'] }), ['ar', 'ur']), []);
  assert.deepEqual(check(feed({ leftCore: [] }), []), []);
  assert.deepEqual(check(feed(), null), [], 'not asked: not checked');
  assert.match(check(feed(), [])[0], /does not say which languages left the core/);
  assert.match(check(feed({ leftCore: ['ur'] }), ['ar', 'ur'])[0], /\[ur\], and the contract says \[ar, ur\]/);
});

// A packages feed signed with a key made here, listing lang-<tag> at the release's version for each tag.
const packagesKey = crypto.generateKeyPairSync('ed25519');
const PACKAGES_TEST_KEYS = [packagesKey.publicKey.export({ type: 'spki', format: 'pem' })];
const signedPackagesFeed = (feed, key = packagesKey.privateKey) => ({ feed, sig: { signature: crypto.sign(null, Buffer.from(FEED_WORDS + canonical(feed), 'utf8'), key).toString('base64') } });
const packagesFeedOf = (tags, over = {}) => ({ format: 1, office: TAG.slice(1), sequence: 1, state: 'complete', retired: [], packs: tags.map((t) => ({ id: `lang-${t}`, version: TAG.slice(1) })), ...over });
const packagesOut = (tags) => ({ packagesFeed: async () => signedPackagesFeed(packagesFeedOf(tags)), packagesKeys: PACKAGES_TEST_KEYS });

test('the contract names the packages key a release checks the packages feed with', () => {
  assert.ok(PACKAGES_KEYS.length >= 1);
  for (const pem of PACKAGES_KEYS) assert.equal(crypto.createPublicKey(pem).asymmetricKeyType, 'ed25519');
});

test('a release leaving languages out of the core needs the signed packages feed of its version to list a pack for each', async () => {
  const version = TAG.slice(1);
  const ask = (got, leftCore = ['ar', 'ur']) => packagesFeedProblems({ version, leftCore, packagesFeed: async () => { if (got instanceof Error) throw got; return got; }, keys: PACKAGES_TEST_KEYS });
  assert.deepEqual(await ask(signedPackagesFeed(packagesFeedOf(['ar', 'ur', 'fr']))), []);
  let fetched = false;
  assert.deepEqual(await packagesFeedProblems({ version, leftCore: [], packagesFeed: async () => { fetched = true; }, keys: PACKAGES_TEST_KEYS }), []);
  assert.equal(fetched, false, 'nothing leaves the core: no feed is needed');
  assert.match((await ask(new Error('404')))[0], /could not be had \(404\), so the packs for ar, ur cannot be shown to be published/);
  // Signed by a key that is not the contract's, or changed after signing.
  const stranger = crypto.generateKeyPairSync('ed25519');
  assert.match((await ask(signedPackagesFeed(packagesFeedOf(['ar', 'ur']), stranger.privateKey)))[0], /not signed with a packages key/);
  const changed = signedPackagesFeed(packagesFeedOf(['ar']));
  changed.feed = packagesFeedOf(['ar', 'ur']);
  assert.match((await ask(changed))[0], /not signed with a packages key/);
  assert.match((await ask({ feed: packagesFeedOf(['ar', 'ur']), sig: null }))[0], /not signed/);
  assert.match((await ask(signedPackagesFeed(packagesFeedOf(['ar', 'ur'], { office: '2.0.9' }))))[0], /is for Rutba Office 2\.0\.9/);
  assert.deepEqual(await ask(signedPackagesFeed(packagesFeedOf(['ar']))), ['the packages feed for v2.1.0 lists no lang-ur, and ur leaves the core in this release']);
  const feed = packagesFeedOf(['ar', 'ur']);
  feed.packs[1] = { ...feed.packs[1], withdrawn: true };
  assert.match((await ask(signedPackagesFeed(feed)))[0], /lang-ur is withdrawn/);
  feed.packs[1] = { id: 'lang-ur', version: '2.0.9' };
  assert.match((await ask(signedPackagesFeed(feed)))[0], /lang-ur in the packages feed for v2\.1\.0 is at 2\.0\.9/);
  assert.match((await ask(signedPackagesFeed(packagesFeedOf(['ar', 'ur'], { retired: [{ id: 'lang-ar', reason: 'gone' }] }))))[0], /retires lang-ar/);
  // Signed, and listing every pack, but a feed Office itself would not take (acceptFeed).
  for (const [over, why] of [
    [{ format: 99 }, /would refuse: The list of add-ons is in a format this Rutba Office does not read \(99\)/],
    [{ state: 'draft' }, /would refuse: The list of add-ons is not complete/],
    [{ state: undefined }, /would refuse: The list of add-ons is not complete/],
    [{ retired: null }, /would refuse: The list of add-ons is not complete/],
    [{ packs: null }, /would refuse: The list of add-ons is not complete/],
    [{ sequence: 0 }, /would refuse: The list of add-ons is older than one/],
    [{ sequence: 'one' }, /would refuse: The list of add-ons is older than one/],
  ]) {
    const problems = await ask(signedPackagesFeed(packagesFeedOf(['ar', 'ur'], over)));
    assert.equal(problems.length, 1, JSON.stringify(over));
    assert.match(problems[0], why, JSON.stringify(over));
  }
});

test('a release is not published while the packages feed of its version lacks a pack for a language leaving the core, and a draft is still made', async () => {
  const withLine = () => {
    const dir = buildDir();
    fs.appendFileSync(path.join(dir, 'latest.yml'), "leftCore: ['ur', 'ar']\n");
    return dir;
  };
  for (const [over, why] of [
    [{ packagesFeed: async () => signedPackagesFeed(packagesFeedOf(['ar'])), packagesKeys: PACKAGES_TEST_KEYS }, /lists no lang-ur/],
    [{ packagesFeed: async () => { throw new Error('offline'); }, packagesKeys: PACKAGES_TEST_KEYS }, /could not be had/],
  ]) {
    const dir = withLine();
    try {
      const gh = fakeGitHub();
      const lines = [];
      await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', leftCore: ['ar', 'ur'], ...over, log: (l) => lines.push(l) }), /the draft was not published/);
      assert.ok(lines.some((l) => why.test(l)), lines.join('\n'));
      assert.equal(gh.state.releases[0].draft, true);
      assert.ok(!gh.calls.some((c) => c.startsWith('update')), 'never published');
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }
  // Left as a draft, as a build does: the packages feed is not asked for yet; signing asks for it.
  const dir = withLine();
  try {
    const gh = fakeGitHub();
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', leftCore: ['ar', 'ur'], leaveDraft: true, packagesFeed: async () => { throw new Error('asked'); }, log: quiet });
    assert.equal(gh.state.releases[0].draft, true);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a release whose feed does not say the leftCore of the contract stays a draft', async () => {
  for (const [line, ok] of [[null, false], ["leftCore: ['ar']\n", false], ["leftCore: ['ur', 'ar']\n", true]]) {
    const dir = buildDir();
    try {
      if (line) fs.appendFileSync(path.join(dir, 'latest.yml'), line);
      const gh = fakeGitHub();
      const run = publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', leftCore: ['ar', 'ur'], ...packagesOut(['ar', 'ur']), log: quiet });
      if (ok) {
        await run;
        assert.equal(gh.state.releases[0].draft, false, String(line));
      } else {
        await assert.rejects(run, /do not agree, so the draft was not published/, String(line));
        assert.equal(gh.state.releases[0].draft, true);
        assert.ok(!gh.calls.some((c) => c.startsWith('update')), 'never published');
      }
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }
});

test('a feed that disagrees with the release says each way it does', () => {
  const local = new Map([[INSTALLER, { size: 10, sha512: 'right' }]]);
  const uploaded = new Map([[INSTALLER, 10], [`${INSTALLER}.blockmap`, 3]]);
  const feed = (over = {}) => ({ version: '2.1.0', files: [{ url: INSTALLER, sha512: 'right', size: 10 }], path: INSTALLER, sha512: 'right', ...over });
  assert.deepEqual(checkFeed({ name: 'latest.yml', feed: feed(), tag: TAG, uploaded, local }), []);
  assert.deepEqual(checkFeed({ name: 'latest.yml', feed: feed({ version: '2.0.0' }), tag: TAG, uploaded, local }), ['latest.yml is for version 2.0.0, not 2.1.0']);
  assert.match(checkFeed({ name: 'latest.yml', feed: feed({ files: [{ url: 'Other.exe', sha512: 'right', size: 10 }] }), tag: TAG, uploaded, local })[0], /names Other\.exe, which is not in the release/);
  assert.match(checkFeed({ name: 'latest.yml', feed: feed({ files: [{ url: INSTALLER, sha512: 'right', size: 11 }] }), tag: TAG, uploaded, local })[0], /says .* is 11 bytes; the release has 10/);
  assert.match(checkFeed({ name: 'latest.yml', feed: feed({ files: [{ url: INSTALLER, sha512: 'wrong', size: 10 }], sha512: 'wrong' }), tag: TAG, uploaded, local })[0], /SHA-512 .* is not the SHA-512 of the file that was built/);
  assert.match(checkFeed({ name: 'latest.yml', feed: feed(), tag: TAG, uploaded: new Map([[INSTALLER, 10]]), local })[0], /blockmap is not in the release/);
  assert.match(checkFeed({ name: 'latest.yml', feed: { version: '2.1.0', files: [] }, tag: TAG, uploaded, local })[0], /names no file/);
});

test('a release is made as a draft, its files uploaded, the feed read back from it and checked, and only then published', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub();
    const release = await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'Notes.', commit: 'abc123', log: quiet });
    assert.deepEqual(gh.calls, [
      'list',
      'create draft=true prerelease=false',
      `upload ${PORTABLE}`,
      `upload ${INSTALLER}`,
      `upload ${INSTALLER}.blockmap`,
      'upload latest.yml',
      'download latest.yml',
      `update draft=false tag=${TAG}`,
    ]);
    assert.equal(release.draft, false);
    assert.equal(gh.state.releases[0].target_commitish, 'abc123', 'the tag goes on the commit released');
    assert.equal(gh.state.releases[0].assets.length, 4, 'the older version\'s installer stayed behind');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a feed that does not describe the installer leaves the release a draft', async () => {
  const dir = buildDir({ feedFor: Buffer.from('an installer from another build') });
  try {
    const gh = fakeGitHub();
    const lines = [];
    await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: (s) => lines.push(s) }), /do not agree, so the draft was not published: 2 problems/);
    assert.ok(!gh.calls.some((c) => c.startsWith('update')), 'never published');
    assert.equal(gh.state.releases[0].draft, true);
    assert.ok(lines.some((l) => /size|bytes/.test(l)) && lines.some((l) => /SHA-512/.test(l)), lines.join('\n'));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a feed for another version, or no blockmap, also stops it', async () => {
  for (const [opts, pattern] of [[{ feedVersion: '2.0.9' }, /1 problem$/], [{ blockmap: false }, /1 problem$/]]) {
    const dir = buildDir(opts);
    try {
      const gh = fakeGitHub();
      await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet }), pattern);
      assert.equal(gh.state.releases[0].draft, true);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }
});

test('a build with no update feed is refused before anything is made', async () => {
  const dir = buildDir({ feed: false });
  try {
    const gh = fakeGitHub();
    await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet }), /no update feed/);
    assert.deepEqual(gh.calls, []);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('an upload that fails leaves a draft; the next run finds it, uploads only what is missing, and publishes', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub({ failUpload: `${INSTALLER}.blockmap` });
    await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet }), /502/);
    assert.equal(gh.state.releases[0].draft, true, 'nobody saw a release with no blockmap and no feed');
    gh.calls.length = 0;
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet });
    assert.deepEqual(gh.calls, ['list', `upload ${INSTALLER}.blockmap`, 'upload latest.yml', 'download latest.yml', `update draft=false tag=${TAG}`]);
    assert.equal(gh.state.releases.length, 1, 'the same release, not a second');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a file left half-uploaded, or at another size, is removed and uploaded again', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub({
      releases: [{ id: 7, tag_name: TAG, draft: true, html_url: 'h', upload_url: 'u{?name}', assets: [
        { id: 1, name: INSTALLER, size: 3, state: 'uploaded', bytes: Buffer.from('abc') },
        { id: 2, name: PORTABLE, size: 0, state: 'starter', bytes: Buffer.alloc(0) },
      ] }],
    });
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet });
    assert.ok(gh.calls.includes(`delete ${INSTALLER}`) && gh.calls.includes(`delete ${PORTABLE}`));
    assert.ok(gh.calls.indexOf(`upload ${INSTALLER}`) > gh.calls.indexOf(`delete ${INSTALLER}`));
    assert.equal(gh.state.releases[0].draft, false);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a release already published is mended and checked, not taken back to a draft', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: false, html_url: 'h', upload_url: 'u{?name}', assets: [] }] });
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet });
    assert.ok(!gh.calls.some((c) => c.startsWith('create') || c.startsWith('update')));
    assert.equal(gh.state.releases[0].assets.length, 4);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a release is a full release, and a pre-release only when a caller asks for one', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub();
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', prerelease: true, log: quiet });
    assert.ok(gh.calls.includes('create draft=true prerelease=true'));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

// A run against a release that already has files: what is there is held to what was built.
const inRelease = (id, dir, name, over = {}) => {
  const bytes = over.bytes ?? fs.readFileSync(path.join(dir, name));
  return { id, name, size: bytes.length, state: 'uploaded', bytes, ...over };
};

test('a file of another size in a published release stops the run, and nothing there is touched', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: false, html_url: 'h', upload_url: 'u{?name}', assets: [inRelease(1, dir, INSTALLER, { bytes: Buffer.from('what people are downloading') })] }] });
    await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet }), /never changed/);
    assert.ok(!gh.calls.some((c) => c.startsWith('delete') || c.startsWith('upload')), gh.calls.join());
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a feed of the same length with another hash in it stops a published release too', async () => {
  const dir = buildDir();
  try {
    const feed = fs.readFileSync(path.join(dir, 'latest.yml'), 'utf8');
    const other = Buffer.from(feed.replace(/sha512: (.)/, (_, c) => `sha512: ${c === 'A' ? 'B' : 'A'}`));
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: false, html_url: 'h', upload_url: 'u{?name}', assets: [inRelease(1, dir, 'latest.yml', { bytes: other })] }] });
    await assert.rejects(publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet }), /never changed/);
    assert.ok(!gh.calls.some((c) => c.startsWith('delete')));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a rebuild over a draft replaces a same-length feed and an installer whose digest differs', async () => {
  const dir = buildDir();
  try {
    const feed = fs.readFileSync(path.join(dir, 'latest.yml'), 'utf8');
    const other = Buffer.from(feed.replace(/sha512: (.)/, (_, c) => `sha512: ${c === 'A' ? 'B' : 'A'}`));
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: true, target_commitish: 'old', html_url: 'h', upload_url: 'u{?name}', assets: [
      inRelease(1, dir, 'latest.yml', { bytes: other }),
      inRelease(2, dir, INSTALLER, { digest: `sha256:${'0'.repeat(64)}` }),
    ] }] });
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', commit: 'new', leaveDraft: true, log: quiet });
    assert.ok(gh.calls.includes('delete latest.yml'));
    assert.ok(gh.calls.includes(`delete ${INSTALLER}`));
    assert.equal(gh.state.releases[0].assets.find((a) => a.name === 'latest.yml').bytes.toString(), feed);
    assert.equal(gh.state.releases[0].target_commitish, 'new', 'and the draft tags this build');
    assert.equal(gh.state.releases[0].draft, true);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a file already there with the right digest is left alone', async () => {
  const dir = buildDir();
  try {
    const bytes = fs.readFileSync(path.join(dir, INSTALLER));
    const digest = `sha256:${crypto.createHash('sha256').update(bytes).digest('hex')}`;
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: true, html_url: 'h', upload_url: 'u{?name}', assets: [inRelease(2, dir, INSTALLER, { digest })] }] });
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', leaveDraft: true, log: quiet });
    assert.ok(!gh.calls.includes(`delete ${INSTALLER}`));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a tag that is not the version in package.json is refused before anything else', () => {
  const r = spawnSync(process.execPath, ['tools/publish-release.js', 'v0.0.1'], { cwd: new URL('..', import.meta.url), encoding: 'utf8', env: { ...process.env, GH_TOKEN: '' } });
  assert.notEqual(r.status, 0);
  assert.match(r.stdout + r.stderr, /must be the same/);
});

test('asked only how it works, or given a word it does not know, it makes nothing', () => {
  assert.deepEqual(readArgs([]), { help: false, signing: false, renoting: false, tag: null });
  assert.deepEqual(readArgs(['v2.1.0']), { help: false, signing: false, renoting: false, tag: 'v2.1.0' });
  assert.deepEqual(readArgs(['v2.1.0', '--sign']), { help: false, signing: true, renoting: false, tag: 'v2.1.0' });
  assert.deepEqual(readArgs(['--sign', 'v2.1.0']), { help: false, signing: true, renoting: false, tag: 'v2.1.0' });
  assert.deepEqual(readArgs(['v2.1.0', '--notes']), { help: false, signing: false, renoting: true, tag: 'v2.1.0' });
  assert.throws(() => readArgs(['v2.1.0', '--sign', '--notes']), /one or the other, and nothing was made/);
  for (const help of [['--help'], ['-h'], ['/?'], ['v2.1.0', '--help'], ['--sign', '--help']]) assert.deepEqual(readArgs(help), { help: true });
  // A word passed over was how --help made a draft of 2.26.1.
  for (const word of ['--dry-run', '--draft', '--signn', '-s', '/sign']) assert.throws(() => readArgs(['v2.1.0', word]), /does not know .*nothing was made/s, word);
  assert.throws(() => readArgs(['v2.1.0', 'v2.2.0']), /one tag at most/);

  // The tool itself, with a store that would answer and a network it could reach: it ends before either.
  const run = (args) => spawnSync(process.execPath, ['tools/publish-release.js', ...args], { cwd: new URL('..', import.meta.url), encoding: 'utf8', env: { ...process.env, GH_TOKEN: '' } });
  const help = run(['--help']);
  assert.equal(help.status, 0);
  assert.equal(help.stdout.trim(), USAGE);
  assert.equal(help.stderr, '');
  const unknown = run(['--dry-run']);
  assert.notEqual(unknown.status, 0);
  assert.match(unknown.stderr, /does not know --dry-run, and nothing was made/);
  assert.doesNotMatch(unknown.stdout + unknown.stderr, /tag {2,}|created draft|release already exists/);
});

test('every change to a draft names its tag, so GitHub never gives the draft a made-up one', async () => {
  const dir = buildDir();
  try {
    // A draft an earlier build left: other notes, another commit. Its notes, its commit and its publishing are three changes.
    const left = () => fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: true, html_url: 'h', upload_url: 'u{?name}', body: 'old words', target_commitish: 'OLD', assets: [] }] });
    const patches = (gh) => {
      const seen = [];
      const inner = gh.client.updateRelease;
      gh.client.updateRelease = async (release, body) => { seen.push(body); return inner(release, body); };
      return seen;
    };
    const published = left();
    const first = patches(published);
    await publishRelease({ client: published.client, dir, tag: TAG, notes: 'new words', commit: 'NEW', log: quiet });
    assert.deepEqual(first.map((p) => Object.keys(p).filter((k) => k !== 'tag_name').sort().join('+')), ['body', 'target_commitish', 'draft+target_commitish']);
    for (const p of first) assert.equal(p.tag_name, TAG, JSON.stringify(p));
    assert.equal(published.state.releases[0].tag_name, TAG);
    assert.equal(published.state.releases[0].draft, false);

    // Left a draft, as a build leaves it: the two changes it makes name the tag too.
    const kept = left();
    const second = patches(kept);
    await publishRelease({ client: kept.client, dir, tag: TAG, notes: 'new words', commit: 'NEW', leaveDraft: true, log: quiet });
    assert.equal(second.length, 2);
    for (const p of second) assert.equal(p.tag_name, TAG, JSON.stringify(p));
    assert.equal(kept.state.releases[0].draft, true);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a file of the right size with no digest to hold it to goes up again', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: true, html_url: 'h', upload_url: 'u{?name}', body: 'N', assets: [inRelease(2, dir, INSTALLER)] }] });
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'N', log: quiet });
    assert.ok(gh.calls.includes(`delete ${INSTALLER}`));
    assert.ok(gh.calls.includes(`upload ${INSTALLER}`));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a draft left by an earlier build takes the notes of this build', async () => {
  const dir = buildDir();
  try {
    const gh = fakeGitHub({ releases: [{ id: 9, tag_name: TAG, draft: true, html_url: 'h', upload_url: 'u{?name}', body: 'old words', assets: [] }] });
    await publishRelease({ client: gh.client, dir, tag: TAG, notes: 'new words', log: quiet });
    assert.equal(gh.state.releases[0].body, 'new words');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('a draft moved to a new commit loses the old files before it says so', async () => {
  const order = [];
  const draft = { id: 1, tag_name: 'v1.2.3', draft: true, body: 'n', target_commitish: 'OLD' };
  const client = {
    listReleases: async () => [draft],
    listAssets: async () => [{ name: 'old.exe', state: 'uploaded', size: 1 }],
    deleteAsset: async (_r, a) => { order.push(`delete ${a.name}`); },
    updateRelease: async (_r, patch) => { order.push(`target ${patch.target_commitish}`); throw new Error('a run that dies here'); },
  };
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-move-'));
  fs.writeFileSync(path.join(dir, 'latest.yml'), 'version: 1.2.3\n');
  fs.writeFileSync(path.join(dir, 'Rutba-Office-1.2.3-win-x64.exe'), 'x');
  await assert.rejects(publishRelease({ client, dir, tag: 'v1.2.3', notes: 'n', commit: 'NEW', log: () => {} }), /a run that dies here/);
  assert.deepEqual(order, ['delete old.exe', 'target NEW']);
  fs.rmSync(dir, { recursive: true, force: true });
});

test('the record the gate writes does not stop the publish', () => {
  const note = 'x\n\n## Gate\n\nRun on Windows.\n\nCommit checked: ' + 'a'.repeat(40) + '\n';
  assert.equal(gateProblem({ note, tag: 'v1.2.3', changed: ['README.md', 'tools/gate-floors.json', 'docs/releases/v1.2.3.md'] }), null);
  assert.match(gateProblem({ note, tag: 'v1.2.3', changed: ['tools/gate.js'] }), /changed since/);
});

test('the one exception to the gate record holds for its own release, its own files and a note that says so', () => {
  const said = 'x\n\n## Gate\n\nThere is no complete gate record for this release.\n';
  assert.deepEqual(Object.keys(EXCEPTIONS), ['v2.31.1']);
  assert.equal(gateProblem({ note: said, tag: 'v2.31.1', changed: ['tools/upgrade-check.js', 'docs/releases/v2.31.1.md'] }), null);
  assert.match(gateProblem({ note: said, tag: 'v2.31.1', changed: ['apps/desktop/main/main.js'] }), /changed since/);
  assert.match(gateProblem({ note: said, tag: 'v2.31.1', changed: null }), /not in this checkout/);
  assert.match(gateProblem({ note: said, tag: 'v2.31.2', changed: [] }), /no Gate section/);
  assert.match(gateProblem({ note: 'x\n', tag: 'v2.31.1', changed: [] }), /no Gate section/);
  assert.match(gateProblem({ note: 'x\n\n## Gate\n\nRun on Windows.\n', tag: 'v2.31.1', changed: [] }), /no Gate section/);
  assert.equal(exceptionOf(said, 'v2.31.2'), null);
});

const GATED = [
  'Words about the release.',
  '',
  '## Gate',
  '',
  'Run on Windows (x64): 10 engine tests, 10 passing; 7 of 9 application checks.',
  '',
  `Commit checked: ${'a'.repeat(40)}`,
  '',
  '2 failed checks were closed with a reason rather than a fixing commit:',
  '',
  '- 01.0001 word: a page: with a colon in its name: REASON-ONE',
  '- 14.0002 broadcast live: a stream: REASON-TWO',
  '',
  'The gate ran on one computer.',
  '',
].join('\n');
const gated = (one, two, text = GATED) => text.replace('REASON-ONE', one).replace('REASON-TWO', two);

test('the Gate section of a release text is the same record whatever its reasons say, and another one when anything else differs', () => {
  const published = gated('owner: "close it" (said in a chat). It passed alone.', 'cause not known, said to the PM.');
  const plain = gated('load on the test computer: it passed alone.', 'cause not known: it passed alone.');
  assert.equal(gateRecordOf(plain), gateRecordOf(published));
  assert.match(gateRecordOf(plain), /- 01\.0001\n- 14\.0002\n\nThe gate ran on one computer\.$/);
  assert.doesNotMatch(gateRecordOf(published), /owner|PM/);
  // Wrapped as the file is, or as one line a paragraph as GitHub holds it: the same record.
  assert.equal(gateRecordOf(plain.replace('10 passing; 7 of 9', '10 passing;\n7 of 9')), gateRecordOf(published));
  for (const [what, other] of [
    ['a count', plain.replace('7 of 9', '9 of 9')],
    ['the commit checked', plain.replace('a'.repeat(40), 'b'.repeat(40))],
    ['a check dropped from the list', plain.replace(/^- 14\.0002 .*\n/m, '')],
    ['a check numbered otherwise', plain.replace('- 14.0002 ', '- 14.0003 ')],
    ['how many were closed', plain.replace('2 failed checks', '1 failed check')],
    ['what follows the list', plain.replace('on one computer', 'on two computers')],
  ]) assert.notEqual(gateRecordOf(other), gateRecordOf(published), what);
  assert.equal(gateRecordOf('Words.\n'), null);
  // Words outside the Gate section are not the record.
  assert.equal(gateRecordOf(plain.replace('Words about', 'Better words about')), gateRecordOf(published));
});

test('--notes sets the text of a published release again when only the words of a reason differ, and touches nothing else', async () => {
  const published = gated('owner: "close it" (said in a chat). It passed alone.', 'cause not known, said to the PM.');
  const plain = gated('load on the test computer: it passed alone.', 'cause not known: it passed alone.');
  const hub = fakeGitHub({ releases: [{ id: 7, tag_name: TAG, draft: false, body: published, html_url: 'https://github.com/r/v2.1.0', assets: [{ id: 1, name: INSTALLER, size: 3, state: 'uploaded' }] }] });
  const said = [];
  const back = await renote({ client: hub.client, tag: TAG, notes: plain, log: (l) => said.push(l) });
  assert.equal(back.body, plain);
  assert.equal(hub.state.releases[0].body, plain);
  assert.equal(hub.state.releases[0].draft, false);
  assert.equal(hub.state.releases[0].tag_name, TAG);
  assert.equal(hub.state.releases[0].assets.length, 1);
  // One change, of the text alone: no file, no tag, no state.
  assert.deepEqual(hub.calls.filter((c) => c !== 'list'), ['update draft=undefined tag=undefined']);
  assert.match(said.join('\n'), /set again from its note/);

  // The same text again changes nothing.
  hub.calls.length = 0;
  await renote({ client: hub.client, tag: TAG, notes: plain, log: quiet });
  assert.deepEqual(hub.calls, ['list']);
});

test('--notes refuses a text whose Gate section is another record, a draft, and a release that is not there', async () => {
  const published = gated('owner: "close it". It passed alone.', 'cause not known.');
  const fresh = () => fakeGitHub({ releases: [{ id: 7, tag_name: TAG, draft: false, body: published, html_url: 'u' }] });
  for (const [what, other] of [
    ['a better count', published.replace('7 of 9', '9 of 9')],
    ['a closed check left out', published.replace(/^- 14\.0002 .*\n/m, '')],
    ['another commit', published.replace('a'.repeat(40), 'b'.repeat(40))],
  ]) {
    const hub = fresh();
    await assert.rejects(renote({ client: hub.client, tag: TAG, notes: other, log: quiet }), /more than the words of a reason.*nothing was changed/s, what);
    assert.equal(hub.state.releases[0].body, published, what);
    assert.deepEqual(hub.calls, ['list'], what);
  }
  const noGate = fresh();
  await assert.rejects(renote({ client: noGate.client, tag: TAG, notes: 'Words.\n', log: quiet }), /has no Gate section: nothing was changed/);
  assert.equal(noGate.state.releases[0].body, published);

  const draft = fakeGitHub({ releases: [{ id: 8, tag_name: TAG, draft: true, body: published }] });
  await assert.rejects(renote({ client: draft.client, tag: TAG, notes: gated('plain words here.', 'cause not known.'), log: quiet }), /still a draft.*nothing was changed/s);
  assert.deepEqual(draft.calls, ['list']);

  const none = fakeGitHub();
  await assert.rejects(renote({ client: none.client, tag: TAG, notes: published, log: quiet }), /no release v2\.1\.0 on GitHub: nothing was changed/);
});
