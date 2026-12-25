// The release builds, after the renderer's bundle (npm run dist):
//
//   node build/dist.js [--win|--mac|--linux] [--earlier-english]
//
// First the add-ons contract's keys are checked (tools/check-contract-keys.mjs):
// a release trusts the packages public key, and only public keys. Then the
// English copy (tools/check-english-copy.mjs): there, signed, at this Office's
// version and with the same labels as the code. --earlier-english, for a test
// build and never a release, lets the last release's copy stand in.
//
// Then the packs are made (build/make-app-packs.js, signed with the key it is
// given), since an app that carries its code in its pack leaves that code out
// of the core (build/packs/moved.json, read by electron-builder.config.cjs).
//
// On Windows electron-builder then runs twice: the installer, which writes the
// packs a person ticks, and the portable build, which has no installer to
// choose in and so carries every pack (RUTBA_ALL_PACKS=1). The macOS disk
// image and the Linux packages carry every pack the same way.
//
// Last, the update feeds electron-builder wrote (release/latest*.yml) get the
// languages this release leaves out of the core (build/write-left-core.js),
// so an older Office holds the update for a person in one of them even when
// the packages feed cannot be had (D-2026-11-13-36).
//
// And on Windows the command-line install is written beside the installer
// (build/write-install-zip.js): a zip holding the one fixed script that asks
// GitHub for the latest release, fetches its installer, checks it against its
// SHA-256 and its signed checksum, and starts it. It goes up as a file of the
// release, and a build that cannot make it stops.

import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const APP = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);

/** One step, from the app's folder; a failed step ends the build. */
function step(args, env = {}) {
  console.log(`\n> ${args.map((a) => path.basename(a)).join(' ')}`);
  const r = spawnSync(process.execPath, args, { cwd: APP, stdio: 'inherit', env: { ...process.env, ...env } });
  if (r.status !== 0) process.exit(r.status ?? 1);
}

const flag = process.argv.slice(2).find((a) => ['--win', '--mac', '--linux'].includes(a));
const platform = flag ? flag.slice(2) : { win32: 'win', darwin: 'mac' }[process.platform] || 'linux';
const builder = require.resolve('electron-builder/cli.js');
const config = ['--config', 'electron-builder.config.cjs', '--publish', 'never'];

// The licences of the packages built into the window code, which the bundle's build writes
// (build/notices.js) and the installers put beside the program: no installer is made without them.
if (!fs.existsSync(path.join(APP, 'build', 'meta', 'THIRD-PARTY-NOTICES.txt'))) {
  console.error('build/meta/THIRD-PARTY-NOTICES.txt is missing: build the bundle first (npm run build)');
  process.exit(1);
}

step([path.join(APP, '..', '..', 'tools', 'check-contract-keys.mjs')]);
step([path.join(APP, '..', '..', 'tools', 'check-english-copy.mjs'), ...process.argv.slice(2).filter((a) => a === '--earlier-english')]);
step([path.join(APP, 'build', 'make-app-packs.js'), '--release', 'release']);
// The sign-in clients, from RUTBA_GOOGLE_CLIENT_FILE (docs/OAUTH.md).
step([path.join(APP, 'build', 'make-oauth-clients.js')]);
if (platform === 'win') {
  step([builder, ...config, '--win', 'nsis'], { RUTBA_ALL_PACKS: '' });
  step([builder, ...config, '--win', 'portable'], { RUTBA_ALL_PACKS: '1' });
} else {
  step([builder, ...config, `--${platform}`], { RUTBA_ALL_PACKS: '1' });
}
step([path.join(APP, 'build', 'write-left-core.js')]);
if (platform === 'win') step([path.join(APP, 'build', 'write-install-zip.js')]);
