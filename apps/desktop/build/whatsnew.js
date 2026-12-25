// The release notes a build carries, for What's new.

import fs from 'node:fs';
import path from 'node:path';
import { compareVersions, releasesIn } from '../renderer/whatsnew/releases.js';

/**
 * What changed in this version, for the window that opens after an update.
 *
 * The notes are the release's own (docs/releases/v<version>.md, the file
 * the GitHub release is published from), so the suite tells the same story
 * offline that the release page tells online. A version with no notes yet
 * ships `null`, and the dialog points at the releases page instead.
 *
 * The releases before it go in too, for Previous and Next in the dialog: their
 * versions in order in whatsnew.json, and each one's notes in a file of its
 * own (whatsnew/<version>.json), read only when somebody steps to it.
 * @param {{ dir: string, version: string, out: string }} o docs/releases, this build's version, the bundle's folder
 */
export function writeWhatsNew({ dir, version, out }) {
  const names = fs.existsSync(dir) ? fs.readdirSync(dir) : [];
  let file = path.join(dir, `v${version}.md`);
  // A development build (2.13.0-dev) shows the notes of the release it leads to once
  // they are drafted, and until then the last release's.
  const dev = /^(\d+\.\d+\.\d+)-/.exec(version)?.[1];
  if (dev && !fs.existsSync(file)) {
    const want = path.join(dir, `v${dev}.md`);
    const last = releasesIn(names, dev).filter((v) => compareVersions(v, dev) < 0).at(-1);
    file = fs.existsSync(want) ? want : last ? path.join(dir, `v${last}.md`) : file;
  }
  const notes = fs.existsSync(file) ? fs.readFileSync(file, 'utf8') : null;
  const versions = releasesIn(names, version);
  fs.writeFileSync(path.join(out, 'whatsnew.json'), JSON.stringify({ version, notes, versions }));
  const each = path.join(out, 'whatsnew');
  fs.rmSync(each, { recursive: true, force: true });
  fs.mkdirSync(each, { recursive: true });
  for (const v of versions.filter((one) => one !== version)) {
    fs.writeFileSync(path.join(each, `${v}.json`), JSON.stringify({ version: v, notes: fs.readFileSync(path.join(dir, `v${v}.md`), 'utf8') }));
  }
}
