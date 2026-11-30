// The command-line install, as a zip beside the Windows installer (2.28.0;
// one fixed script from 2.29.0).
//
//   node build/write-install-zip.js [release folder]
//
// office.rutba.io/download lists the lines that fetch and start the installer
// from Command Prompt, for a person whose browser download Windows will not
// run, and offers the same steps as a script inside a zip (owner, 24 Nov
// 2026). The build makes that zip and it goes up as a file of the release: the
// site links a release file and makes none of its own.
//
// From 2.29.0 the script asks GitHub for the latest release each time it runs
// (owner, 27 Nov 2026: "it should always pole the latest build before
// installing"; row S22). So the zip, rutba-office-install.zip, holds one
// file, Install-Rutba-Office.cmd, which is build/install.cmd.template with one
// field filled: {{FLOOR}}, the version of the build that writes the zip (from
// package.json). No version is in either name, so a script saved last month
// still installs the newest release, and
// https://github.com/eharain/Rutba-Office/releases/latest/download/rutba-office-install.zip
// is one address that always gives it. The floor stops a downgrade: an answer
// from GitHub (or anything standing in for it) that names an older release,
// even one validly signed in its day, is refused before anything is
// downloaded. Every build of one version gives the same bytes; each version's
// zip differs only in its floor.
//
// The script takes /S, passed to the installer, for a silent install (S7).
// And it does not rest on GitHub alone (S9): beside the installer the release
// carries <installer>.sha256.txt, the installer's SHA-256 with a signature
// made with the update key when the release is signed on the release PC
// (tools/publish-release.js --sign). The script checks that signature under
// the two public update keys written into it, the ones every installed copy
// checks its updates with (apps/desktop/main/update-signature.js), and runs
// nothing unless it holds. The words signed begin "Rutba Office installer
// checksum", so they can never be taken for an update's signature, whose
// words begin "Rutba Office update" and name a SHA-512.
//
// The script is plain ASCII with CRLF line ends (cmd reads labels wrongly with
// LF); the template is LF on disk. The zip's entry has a fixed date, so the
// zip is the same bytes on every build, and what is signed and published can
// be held to them (installZipProblems).

import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { ZipEntry, writeZip, readZip } from '../../../packages/ooxml/src/zip.js';
import { UPDATE_KEYS, signatureHolds } from '../main/update-signature.js';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const TEMPLATE = path.join(HERE, 'install.cmd.template');
const VERSION = JSON.parse(fs.readFileSync(path.join(HERE, '..', 'package.json'), 'utf8')).version;
const FLOOR_FIELD = '{{FLOOR}}';

export const installerName = (version) => `Rutba-Office-${version}-win-x64.exe`;
export const installerUrl = (version) => `https://github.com/eharain/Rutba-Office/releases/download/v${version}/${installerName(version)}`;
/** The zip and the one script in it: no version in either name, since the script fetches the latest release. */
export const installZipName = 'rutba-office-install.zip';
export const installScriptName = 'Install-Rutba-Office.cmd';
/** The signed checksum of a version's installer, beside it in the release. */
export const installChecksumName = (version) => `${installerName(version)}.sha256.txt`;

/** A file's SHA-256 as the script and certutil write it: 64 lower-case hex characters. */
export const sha256Of = (bytes) => crypto.createHash('sha256').update(bytes).digest('hex');

/**
 * The install script, as the bytes cmd reads: the template with its one
 * field, {{FLOOR}}, filled with `version` (this build's, from package.json),
 * and CRLF line ends. Throws when the field is not there exactly once, on
 * anything else left of a field to fill, or on a character that is not plain
 * ASCII.
 */
export function installScript({ template = fs.readFileSync(TEMPLATE, 'utf8'), version = VERSION } = {}) {
  if (!/^\d+\.\d+\.\d+$/.test(String(version))) throw new Error(`"${version}" is not a version: digits and two dots`);
  const raw = String(template).replace(/\r\n/g, '\n');
  if (raw.split(FLOOR_FIELD).length !== 2) throw new Error('the install script must have its floor, {{FLOOR}}, exactly once: it refuses any release older than the build that wrote it');
  const text = raw.replace(FLOOR_FIELD, String(version));
  const field = /\{\{|\}\}/.exec(text);
  if (field) throw new Error('the install script has a field to fill besides its floor, and it asks GitHub for the latest release itself');
  const odd = /[^\t\n\x20-\x7e]/.exec(text);
  if (odd) throw new Error(`the install script must be plain ASCII: it has U+${odd[0].codePointAt(0).toString(16).toUpperCase().padStart(4, '0')}`);
  return Buffer.from(text.replace(/\n/g, '\r\n'), 'ascii');
}

/** The zip that holds the one script, its floor `version` (this build's by default). */
export function installZip({ template, version } = {}) {
  const entry = new ZipEntry({ name: installScriptName, method: 8, crc: 0, compressedSize: 0, uncompressedSize: 0, compressed: Buffer.alloc(0), dosTime: 0, dosDate: 0x21, flags: 0, externalAttrs: 0, comment: Buffer.alloc(0) });
  entry.data = installScript({ template, version });
  return writeZip([entry]);
}

/**
 * What is wrong with an install zip, as sentences; empty when it is the zip
 * this build makes for `version`, byte for byte. It names no installer, so it
 * is held to the script instead: another script could fetch or accept
 * anything, or take an older release.
 *
 * @param {{ zip: Buffer, template?: string, version?: string }} given
 */
export function installZipProblems({ zip, template, version }) {
  let entries;
  try {
    ({ entries } = readZip(zip));
  } catch (err) {
    return [`${installZipName} cannot be read as a zip (${err.message})`];
  }
  if (entries.length !== 1 || entries[0].name !== installScriptName) {
    return [`${installZipName} holds ${entries.map((e) => e.name).join(', ') || 'nothing'}, not the one file ${installScriptName}`];
  }
  let script;
  try {
    script = entries[0].data;
  } catch (err) {
    return [`the script in ${installZipName} cannot be read (${err.message})`];
  }
  if (!Buffer.from(script).equals(installScript({ template, version }))) return [`the script in ${installZipName} is not the one this build ships: it could fetch or accept another file`];
  if (!Buffer.from(zip).equals(installZip({ template, version }))) return [`${installZipName} is not the zip this build makes, byte for byte`];
  return [];
}

/** The words a checksum's signature is over. */
export function installChecksumWords({ version, sha256 }) {
  if (!/^\d+\.\d+\.\d+$/.test(String(version))) throw new Error(`"${version}" is not a version: digits and two dots`);
  if (!/^[0-9a-f]{64}$/.test(String(sha256))) throw new Error('the SHA-256 is not 64 lower-case hex characters');
  return `Rutba Office installer checksum\nversion: ${version}\nfile: ${installerName(version)}\nsha256: ${sha256}\n`;
}

/** The text of <installer>.sha256.txt: the words, then the signature, as the script reads them. */
export function installChecksumText({ version, sha256, signature }) {
  const sig = String(signature).trim();
  if (!/^[A-Za-z0-9+/]{86}==$/.test(sig)) throw new Error('the checksum\'s signature is not the base64 of 64 bytes');
  return `${installChecksumWords({ version, sha256 })}signature: ${sig}\n`;
}

/**
 * Whether a checksum file is one the script takes for this version and this
 * installer: the words exactly, one signature line, and the signature good
 * under one of the keys. The script holds it to the same.
 */
export function installChecksumHolds({ text, version, sha256, keys = UPDATE_KEYS }) {
  let words;
  try {
    words = installChecksumWords({ version, sha256 });
  } catch {
    return false;
  }
  const got = Buffer.isBuffer(text) ? text.toString('latin1') : String(text ?? '');
  if (got.length > 1024 || !got.startsWith(words)) return false;
  const line = /^signature: ([A-Za-z0-9+/]{86}==)\n$/.exec(got.slice(words.length));
  return Boolean(line) && signatureHolds(words, line[1], keys);
}

/** Write the zip, its floor this build's version, into the release folder `dir`; answers its path. */
export function writeInstallZip(dir) {
  if (!fs.existsSync(dir)) throw new Error(`${dir} does not exist: the install zip is written beside the installer`);
  const out = path.join(dir, installZipName);
  fs.writeFileSync(out, installZip());
  return { out };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const dir = path.resolve(process.argv[2] || path.join(HERE, '..', 'release'));
  try {
    const { out } = writeInstallZip(dir);
    const bytes = fs.readFileSync(out);
    console.log(`${path.basename(out)}: ${bytes.length} bytes, SHA-256 ${sha256Of(bytes)}, holding ${installScriptName}`);
  } catch (err) {
    console.error(err.message);
    process.exit(1);
  }
}
