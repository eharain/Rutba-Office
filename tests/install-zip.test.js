// The command-line install, as a zip beside the Windows installer (apps/desktop/build/write-install-zip.js).
//
// From 2.29.0 the build makes rutba-office-install.zip, the same bytes for every release, and it goes up
// as a file of the release, for office.rutba.io/download to link. The zip holds one fixed script,
// Install-Rutba-Office.cmd, which asks GitHub for the latest release each time it runs (S22), downloads
// that installer and its signed checksum, stops unless the file has the SHA-256 GitHub lists and the
// checksum is signed with an update key (S9), and starts it, silently with /S (S7). cmd runs the script
// on a person's computer, so its bytes are held here, and a release is not signed unless its zip is this
// one (tests/update-signature.test.js). On Windows the script itself is run against a stand-in for
// GitHub on this computer, with keys made here, the installer's start replaced by a line that says so.
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { installScript, installZip, installZipProblems, installZipName, installScriptName, installerName, installerUrl, installChecksumName, installChecksumWords, installChecksumText, installChecksumHolds, sha256Of, writeInstallZip } from '../apps/desktop/build/write-install-zip.js';
import { UPDATE_KEYS, signedWords } from '../apps/desktop/main/update-signature.js';
import { ZipEntry, readZip, writeZip } from '../packages/ooxml/src/zip.js';
import { releaseAssets, sha512Of } from '../tools/publish-release.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const VERSION = '2.29.0';
const INSTALLER = Buffer.from('the installer of 2.29.0, a stand-in for a hundred megabytes');
const SHA = sha256Of(INSTALLER);
const TEMPLATE = read('apps/desktop/build/install.cmd.template');

const pair = () => {
  const { publicKey, privateKey } = crypto.generateKeyPairSync('ed25519');
  return { spki: publicKey.export({ type: 'spki', format: 'der' }).toString('base64'), pem: publicKey.export({ type: 'spki', format: 'pem' }), key: privateKey };
};
const main = pair();
const recovery = pair();
const stranger = pair();
const sign = (key, words) => crypto.sign(null, Buffer.from(words, 'utf8'), key).toString('base64');
const checksum = (key, { version = VERSION, sha256 = SHA } = {}) => installChecksumText({ version, sha256, signature: sign(key, installChecksumWords({ version, sha256 })) });
const spkiOf = (pem) => pem.replace(/-----[A-Z ]+-----/g, '').replace(/\s+/g, '');

test('the script is the template exactly, plain ASCII, with the line ends cmd reads, and no field to fill', () => {
  const script = installScript();
  const text = script.toString('latin1');
  assert.equal(text, TEMPLATE.replace(/\r\n/g, '\n').replace(/\n/g, '\r\n'));
  assert.doesNotMatch(text, /\{\{|\}\}/, 'no field');
  assert.doesNotMatch(text, /[^\t\r\n\x20-\x7e]/, 'plain ASCII');
  assert.doesNotMatch(text.replace(/\r\n/g, ''), /[\r\n]/, 'every line ends CRLF, and none ends any other way');
  assert.ok(text.startsWith('@echo off\r\n'));
  // No version is written into it: it asks GitHub for the latest release each time (S22).
  assert.doesNotMatch(text, /\b\d+\.\d+\.\d+\b/);
  assert.match(text, /set "API=https:\/\/api\.github\.com\/repos\/eharain\/Rutba-Office\/releases\/latest"\r\n/);
  // It stops unless the file has the SHA-256 GitHub lists, and unless its checksum is signed (S9).
  assert.match(text, /if \/i not "%GOT%"=="%SHA256%" goto :bad_file\r\n/);
  assert.match(text, /if errorlevel 1 goto :not_signed\r\nif not exist "%SIGNED%" goto :not_signed\r\n/);
  assert.match(text, /if not "%VOUCHED%"=="%SHA256%" goto :not_signed\r\n/);
  // The installer starts after both checks and only there, with /S when the person asked for it (S7).
  assert.equal(text.match(/^start .*$/gm).length, 1);
  assert.ok(text.indexOf('start "" /wait "%OUT%" %SILENT%') > text.indexOf('goto :not_signed'));
  assert.match(text, /if \/i not "%~1"=="\/S" goto :bad_switch\r\nif not "%~2"=="" goto :bad_switch\r\nset "SILENT=\/S"\r\n/);
  // A refused switch stops before anything is asked or downloaded.
  assert.ok(text.indexOf('goto :bad_switch') < text.indexOf('"%CURL%"'));
});

test('the script holds the two public update keys every installed copy holds, and no other', () => {
  const keys = [...TEMPLATE.matchAll(/^\s*'(MCowBQYDK2VwAyEA[A-Za-z0-9+/]{43}=)',?$/gm)].map((m) => m[1]);
  assert.deepEqual(keys, UPDATE_KEYS.map(spkiOf));
  assert.doesNotMatch(TEMPLATE, /PRIVATE KEY|MC4CAQAwBQYDK2Vw/, 'no private key, in PEM or in DER');
});

test('cmd never runs the PowerShell part, and finds each label it goes to once', () => {
  const lines = TEMPLATE.split('\n');
  const at = lines.indexOf(':signature_check');
  assert.ok(at > 0, 'the PowerShell part starts at its own line');
  assert.equal(lines.filter((l) => l === ':signature_check').length, 1);
  // Every way through ends at an exit /b before it, and no line of it is one cmd would take for a label.
  const cmdPart = lines.slice(0, at);
  assert.match(cmdPart.filter((l) => l.trim() && !/^rem\b/.test(l)).pop(), /^exit \/b 1$/);
  for (const line of lines.slice(at + 1)) assert.doesNotMatch(line, /^\s*:/, line);
  const labels = cmdPart.filter((l) => /^:/.test(l)).map((l) => l.slice(1).toLowerCase());
  assert.equal(new Set(labels).size, labels.length, 'no label twice');
  for (const [, label] of TEMPLATE.matchAll(/(?:goto|call) :(\w+)/g)) assert.ok(labels.includes(label.toLowerCase()), label);
});

test('a template with a field, or with a character that is not plain ASCII, is refused', () => {
  assert.equal(installScript({ template: 'echo one\necho two\n' }).toString('latin1'), 'echo one\r\necho two\r\n');
  assert.throws(() => installScript({ template: 'set "V={{VERSION}}"\n' }), /has a field to fill, and it is one fixed file/);
  assert.throws(() => installScript({ template: 'rem caf\u00e9\n' }), /plain ASCII: it has U\+00E9/);
  assert.throws(() => installScript({ template: 'rem }}\n' }), /has a field to fill/);
});

test('the zip holds the one script under a name with no version, and is the same bytes every time', () => {
  const zip = installZip();
  const { entries } = readZip(zip);
  assert.equal(installZipName, 'rutba-office-install.zip');
  assert.equal(installScriptName, 'Install-Rutba-Office.cmd');
  assert.deepEqual(entries.map((e) => e.name), ['Install-Rutba-Office.cmd']);
  assert.ok(Buffer.from(entries[0].data).equals(installScript()));
  assert.ok(zip.equals(installZip()), 'made again, the same bytes');
});

test('a zip is held to the fixed script, byte for byte', () => {
  assert.deepEqual(installZipProblems({ zip: installZip() }), []);
  const other = installZip({ template: TEMPLATE.replace('goto :bad_file', 'rem goto :bad_file') });
  assert.match(installZipProblems({ zip: other })[0], /the script in rutba-office-install\.zip is not the one this build ships: it could fetch or accept another file/);
  assert.match(installZipProblems({ zip: Buffer.from('not a zip at all') })[0], /cannot be read as a zip/);
  // 2.28.0's zip, its script named for its version and filled with one installer's SHA-256, is not this one.
  const old = new ZipEntry({ name: 'Install-Rutba-Office-2.28.0.cmd', method: 8, crc: 0, compressedSize: 0, uncompressedSize: 0, compressed: Buffer.alloc(0), dosTime: 0, dosDate: 0x21, flags: 0, externalAttrs: 0, comment: Buffer.alloc(0) });
  old.data = Buffer.from('@echo off\r\n');
  assert.match(installZipProblems({ zip: writeZip([old]) })[0], /holds Install-Rutba-Office-2\.28\.0\.cmd, not the one file Install-Rutba-Office\.cmd/);
});

test('the signed checksum names the version, the file and its SHA-256, and holds only under a key the script trusts', () => {
  assert.equal(installChecksumName(VERSION), 'Rutba-Office-2.29.0-win-x64.exe.sha256.txt');
  assert.equal(installChecksumWords({ version: VERSION, sha256: SHA }), `Rutba Office installer checksum\nversion: 2.29.0\nfile: Rutba-Office-2.29.0-win-x64.exe\nsha256: ${SHA}\n`);
  const keys = [main.pem, recovery.pem];
  assert.equal(installChecksumHolds({ text: checksum(main.key), version: VERSION, sha256: SHA, keys }), true);
  assert.equal(installChecksumHolds({ text: Buffer.from(checksum(recovery.key)), version: VERSION, sha256: SHA, keys }), true);
  assert.equal(installChecksumHolds({ text: checksum(stranger.key), version: VERSION, sha256: SHA, keys }), false);
  // Signed for another file, another version, or with something after it: refused.
  assert.equal(installChecksumHolds({ text: checksum(main.key, { sha256: sha256Of(Buffer.from('another')) }), version: VERSION, sha256: SHA, keys }), false);
  assert.equal(installChecksumHolds({ text: checksum(main.key, { version: '2.28.0' }), version: VERSION, sha256: SHA, keys }), false);
  assert.equal(installChecksumHolds({ text: `${checksum(main.key)}x`, version: VERSION, sha256: SHA, keys }), false);
  assert.equal(installChecksumHolds({ text: checksum(main.key).replace(/\n/g, '\r\n'), version: VERSION, sha256: SHA, keys }), false);
  // An update's signature is over other words, and is never taken for a checksum's.
  const updateSig = sign(main.key, signedWords({ version: VERSION, file: installerName(VERSION), sha512: sha512Of(INSTALLER) }));
  assert.equal(installChecksumHolds({ text: `${installChecksumWords({ version: VERSION, sha256: SHA })}signature: ${updateSig}\n`, version: VERSION, sha256: SHA, keys }), false);
  for (const [version, sha256] of [['2.29', SHA], ['2.29.0 & calc', SHA], [VERSION, SHA.toUpperCase()], [VERSION, SHA.slice(1)]]) {
    assert.throws(() => installChecksumWords({ version, sha256 }), /is not a version|SHA-256 is not 64/);
  }
  assert.throws(() => installChecksumText({ version: VERSION, sha256: SHA, signature: 'short' }), /not the base64 of 64 bytes/);
  assert.equal(installerUrl(VERSION), 'https://github.com/eharain/Rutba-Office/releases/download/v2.29.0/Rutba-Office-2.29.0-win-x64.exe');
});

test('the build writes it into the release folder, and it is one of the files that go up with every version', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-install-zip-'));
  try {
    assert.throws(() => writeInstallZip(path.join(dir, 'none')), /does not exist/);
    const { out } = writeInstallZip(dir);
    assert.equal(path.basename(out), 'rutba-office-install.zip');
    assert.deepEqual(installZipProblems({ zip: fs.readFileSync(out) }), []);
    for (const tag of ['v2.29.0', 'v2.30.0']) assert.ok(releaseAssets(fs.readdirSync(dir), tag).includes('rutba-office-install.zip'), tag);
    // 2.28.0's zip, left in the build folder, is not this version's and does not go up again.
    fs.writeFileSync(path.join(dir, 'rutba-office-2.28.0-install.zip'), 'old');
    assert.deepEqual(releaseAssets(fs.readdirSync(dir), 'v2.29.0'), ['rutba-office-install.zip']);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
  // The Windows build makes it last, and both workflows build with that script.
  assert.match(read('apps/desktop/build/dist.js'), /if \(platform === 'win'\) step\(\[path\.join\(APP, 'build', 'write-install-zip\.js'\)\]\);/);
  assert.match(read('.github/workflows/release.yml'), /npm run dist:win/);
  assert.match(read('.github/workflows/candidate.yml'), /npm run dist:win/);
  // The installer packs only build/out of the build folder: the template is not in it.
  assert.doesNotMatch(read('apps/desktop/electron-builder.config.cjs'), /install\.cmd\.template/);
});

// ---- the script itself, run by cmd against a stand-in for GitHub on this computer

const PS = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
const CURL = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'curl.exe');
const canRun = process.platform === 'win32' && fs.existsSync(PS) && fs.existsSync(CURL);

/** A stand-in for GitHub: the latest release's answer and its two files, as `release` says. */
async function standIn(release) {
  const asked = [];
  const server = http.createServer((req, res) => {
    asked.push(req.url);
    const file = release.files[req.url];
    if (req.url === '/api/latest') {
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify(release.answer));
    } else if (file !== undefined) {
      res.writeHead(200, { 'content-type': 'application/octet-stream' });
      res.end(file);
    } else {
      res.writeHead(404);
      res.end('Not Found');
    }
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${server.address().port}`;
  return { base, asked, close: () => new Promise((resolve) => server.close(resolve)) };
}

function releaseFor({ base, installer = INSTALLER, listed = sha256Of(installer), sums = checksum(main.key), tag = `v${VERSION}` }) {
  const download = `${base}/download/v${VERSION}/${installerName(VERSION)}`;
  const files = { [`/download/v${VERSION}/${installerName(VERSION)}`]: installer };
  if (sums !== null) files[`/download/v${VERSION}/${installChecksumName(VERSION)}`] = sums;
  return { answer: { tag_name: tag, assets: [{ name: installerName(VERSION), digest: `sha256:${listed}`, browser_download_url: download }] }, files };
}


/**
 * The script as it ships, with the two GitHub addresses pointed at the stand-in, the two keys made
 * here in place of the update keys, and the line that starts the installer replaced by one that says
 * what it would have started. Run in a folder with a space and brackets in its name.
 */
async function run({ installer, listed, sums, tag, args = [] } = {}) {
  const release = { answer: null, files: {} };
  const server = await standIn(release);
  const work = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba install (test) '));
  try {
    Object.assign(release, releaseFor({ base: server.base, installer, listed, sums, tag }));
    const script = installScript().toString('latin1')
      .replaceAll('https://api.github.com/repos/eharain/Rutba-Office/releases/latest', `${server.base}/api/latest`)
      .replaceAll('https://github.com/eharain/Rutba-Office/releases/download/v', `${server.base}/download/v`)
      .replace(spkiOf(UPDATE_KEYS[0]), main.spki)
      .replace(spkiOf(UPDATE_KEYS[1]), recovery.spki)
      .replace('start "" /wait "%OUT%" %SILENT%', 'echo START [%SILENT%] %OUT%');
    assert.doesNotMatch(script, /api\.github\.com|https:\/\/github\.com\/eharain\/Rutba-Office\/releases\/download/, 'every address is the stand-in');
    const file = path.join(work, installScriptName);
    fs.writeFileSync(file, script, 'latin1');
    const temp = path.join(work, 'temp');
    fs.mkdirSync(temp);
    const env = { ...process.env, TEMP: temp, TMP: temp, NO_PROXY: '127.0.0.1', no_proxy: '127.0.0.1', HTTP_PROXY: '', http_proxy: '' };
    const { code, out } = await new Promise((resolve) => {
      execFile(process.env.ComSpec || 'cmd.exe', ['/d', '/s', '/c', `""${file}"${args.map((a) => ` ${a}`).join('')}"`], { env, windowsVerbatimArguments: true, timeout: 120_000 }, (err, stdout, stderr) => {
        resolve({ code: err ? err.code : 0, out: `${stdout}${stderr}` });
      });
    });
    const left = fs.readdirSync(temp);
    return { code, out, left, asked: server.asked };
  } finally {
    await server.close();
    fs.rmSync(work, { recursive: true, force: true });
  }
}

test('run on Windows: the latest release is fetched, both checks pass, and the installer starts, silently with /S', { skip: !canRun && 'needs Windows, its curl and Windows PowerShell' }, async () => {
  const [plain, silent, other] = await Promise.all([run(), run({ args: ['/S'] }), run({ sums: checksum(recovery.key) })]);
  for (const r of [plain, silent, other]) {
    assert.equal(r.code, 0, r.out);
    assert.match(r.out, /The latest release is 2\.29\.0/);
    assert.match(r.out, /The file matches and its checksum is signed\./);
    assert.deepEqual(r.left, [], 'nothing left behind');
  }
  assert.match(plain.out, /START \[\] .*rutba-office-install\\Rutba-Office-2\.29\.0-win-x64\.exe/);
  assert.match(silent.out, /START \[\/S\] /);
  assert.match(silent.out, /Installing silently/);
  assert.deepEqual(plain.asked, ['/api/latest', `/download/v${VERSION}/${installChecksumName(VERSION)}`, `/download/v${VERSION}/${installerName(VERSION)}`]);
});

test('run on Windows: an unsigned, wrongly signed or missing checksum, or a file GitHub does not list, starts nothing', { skip: !canRun && 'needs Windows, its curl and Windows PowerShell' }, async () => {
  const other = sha256Of(Buffer.from('another file'));
  const updateSig = sign(main.key, signedWords({ version: VERSION, file: installerName(VERSION), sha512: sha512Of(INSTALLER) }));
  const cases = {
    stranger: [{ sums: checksum(stranger.key) }, /is not signed by the makers of Rutba Office/],
    'another file': [{ sums: checksum(main.key, { sha256: other }) }, /is not signed by the makers of Rutba Office/],
    'another version': [{ sums: checksum(main.key, { version: '2.28.0' }) }, /is not signed by the makers of Rutba Office/],
    'an update signature': [{ sums: `${installChecksumWords({ version: VERSION, sha256: SHA })}signature: ${updateSig}\n` }, /is not signed by the makers of Rutba Office/],
    'a spoiled signature': [{ sums: checksum(main.key).replace(/signature: (.)/, (all, c) => `signature: ${c === 'A' ? 'B' : 'A'}`) }, /is not signed by the makers of Rutba Office/],
    missing: [{ sums: null }, /The signed checksum of Rutba-Office-2\.29\.0-win-x64\.exe could not be downloaded/],
    // A file other than the one GitHub lists stops at the first check, whatever its checksum says.
    'not the file listed': [{ installer: Buffer.from('a changed installer'), listed: SHA, sums: checksum(main.key, { sha256: sha256Of(Buffer.from('a changed installer')) }) }, /does not match the SHA-256 GitHub lists for it/],
    // And GitHub listing a changed file with its own SHA-256 is not enough: the signed checksum names the one the makers built.
    'changed with its listing': [{ installer: Buffer.from('a changed installer') }, /is not signed by the makers of Rutba Office/],
    // The PM's checks of GitHub's answer stand: a tag with a command joined to it runs nothing of it.
    'an odd tag': [{ tag: `v${VERSION}&echo JOINED` }, /GitHub's answer was not what this script expects/],
    'a switch it does not know': [{ args: ['/D=C:\\x'] }, /takes one switch at most, \/S/],
    'two switches': [{ args: ['/S', '/S'] }, /takes one switch at most, \/S/],
  };
  const results = await Promise.all(Object.values(cases).map(([given]) => run(given)));
  Object.keys(cases).forEach((name, i) => {
    const r = results[i];
    assert.equal(r.code, 1, `${name}: ${r.out}`);
    assert.match(r.out, cases[name][1], name);
    assert.doesNotMatch(r.out, /START \[|JOINED/, `${name}: nothing started`);
    assert.deepEqual(r.left, [], `${name}: nothing left behind`);
  });
  // A switch it does not know stops before GitHub is asked anything.
  assert.deepEqual(results[Object.keys(cases).indexOf('a switch it does not know')].asked, []);
});
