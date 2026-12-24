// Start a small fix release: the last published release, and the fix.
//
//   node tools/fix-release.js <fix>...              what it would hold; nothing is made
//   node tools/fix-release.js <fix>... --make       its branch in a folder of its own, the fixes on it, the number moved
//   node tools/fix-release.js --check               in that folder: it holds the fixes and nothing else
//   node tools/fix-release.js --help                how to use it; nothing is read or made
//
//   --from v2.30.0      start from this tag, without asking GitHub which release is the latest
//   --folder <path>     the folder to make (otherwise fix-<version> beside this checkout)
//
// A <fix> is a commit, or a branch made from the release's tag: every commit on
// it since the tag, oldest first. A branch made from later work is refused,
// since it would bring that work with it: name the fix's own commits instead.
//
// What it makes is one branch, fix-<version>, in a new folder: the commits of
// the fixes, each saying which commit it was taken from, and then the version
// moved in the files that carry it, left uncommitted for the rest of the
// release's own commit. Nothing is pushed, tagged, built or published, and the
// checkout it runs in is not touched. A fix that does not go onto the release
// as it is stops the run, and what the run made is taken away again.
//
// --check holds the finished branch to it: every commit since the tag is a fix
// taken whole from where it says, or changes only the files a release's own
// commits change, and the package files differ from the tag's in the version
// alone. The rest of a release is as docs/RELEASING.md has it, and the gate
// decides what a fix release may go on the record with.
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

export const USAGE = [
  'node tools/fix-release.js <fix>...           what the fix release would hold; nothing is made',
  'node tools/fix-release.js <fix>... --make    make its branch and folder from the last published release',
  'node tools/fix-release.js --check            in that folder: it holds the fixes and nothing else',
  'node tools/fix-release.js --help             this, and nothing else',
  '',
  '  <fix>              a commit, or a branch made from the release\'s tag',
  '  --from v2.30.0     start from this tag, without asking GitHub for the latest release',
  '  --folder <path>    the folder to make',
].join('\n');

const LATEST = 'https://api.github.com/repos/eharain/Rutba-Office/releases/latest';
const PACKAGES = ['package.json', 'apps/desktop/package.json'];
const LOCK = 'package-lock.json';
const CONTRACT = 'packages/office-shell/src/addons-contract.json';

/** The files the commits of a release itself change (docs/RELEASING.md), beside its fixes. */
const RELEASE_FILES = [
  ...PACKAGES, LOCK, CONTRACT, 'packages/templates', 'README.md', 'docs/GAPS.md', 'tools/gate-floors.json', 'tools/check-ids.json',
  /^packages\/office-shell\/test-vectors\//, /^docs\/releases\/v[\d.]+\.md$/,
  /^apps\/desktop\/resources\/languages\/lang-en[/.]/, /^apps\/desktop\/resources\/installer-words\./,
];
export const isReleaseFile = (file) => RELEASE_FILES.some((f) => (f instanceof RegExp ? f.test(file) : f === file));

/** What the command line asks for. A word it does not know is refused, never passed over. */
export function readArgs(args) {
  if (args.some((a) => a === '--help' || a === '-h' || a === '/?')) return { help: true };
  const asked = { help: false, make: false, check: false, from: null, folder: null, fixes: [] };
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--make') asked.make = true;
    else if (a === '--check') asked.check = true;
    else if (a === '--from' || a === '--folder') {
      if (!args[i + 1] || args[i + 1].startsWith('-')) throw new Error(`${a} needs a value, and nothing was made.\n${USAGE}`);
      asked[a.slice(2)] = args[++i];
    } else if (a.startsWith('-')) throw new Error(`fix-release does not know ${a}, and nothing was made.\n${USAGE}`);
    else asked.fixes.push(a);
  }
  if (asked.check && (asked.make || asked.fixes.length || asked.folder)) throw new Error(`--check reads the branch it is run in and takes no fix: nothing was made.\n${USAGE}`);
  if (!asked.check && !asked.fixes.length) throw new Error(`no fix was named, and nothing was made.\n${USAGE}`);
  return asked;
}

/** The number a fix release of `tag` takes: 2.30.0 is followed by 2.30.1. */
export function nextPatch(tag) {
  const m = /^v(\d+)\.(\d+)\.(\d+)$/.exec(String(tag));
  if (!m) throw new Error(`${tag} is not a release's tag (v2.30.0)`);
  return `${m[1]}.${m[2]}.${Number(m[3]) + 1}`;
}

/** git in `cwd`: what it printed, or its own words as the error. */
function gitIn(cwd) {
  return (...args) => {
    try {
      return execFileSync('git', args, { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], maxBuffer: 256 << 20, windowsHide: true }).trimEnd();
    } catch (err) {
      throw new Error(`git ${args[0]}: ${String(err.stderr || err.message).trim()}`);
    }
  };
}
const holds = (git, ...args) => { try { git(...args); return true; } catch { return false; } };
const lines = (text) => text.split('\n').map((l) => l.trim()).filter(Boolean);
/** The commits git log names, each `{ id, parents, subject, body, files }`, in one call: git starts slowly on a busy computer. */
const commitsOf = (git, ...which) => git('log', '--format=%x00%H%n%P%n%B%x01', '--name-only', '--no-renames', ...which).split('\0').slice(1).map((text) => {
  const [said, files] = text.split('\x01');
  const [id, parents, ...body] = said.split('\n');
  return { id, parents: parents.split(' ').filter(Boolean), subject: body[0], body: body.join('\n'), files: lines(files) };
});
const jsonAt = (git, commit, file) => JSON.parse(git('show', `${commit}:${file}`));

/** The tag of the release GitHub shows as the latest: a tag alone may be of a release still a draft. */
export async function latestPublished(get = fetch) {
  const res = await get(LATEST, { headers: { accept: 'application/vnd.github+json', 'user-agent': 'release-tool' } }).catch((err) => { throw new Error(`GitHub could not be asked for the latest release (${err.message}): name it with --from`); });
  if (!res.ok) throw new Error(`GitHub answered ${res.status} when asked for the latest release: name it with --from`);
  return (await res.json()).tag_name;
}

/**
 * What a fix release from `tag` would hold: `{ tag, version, branch, commits }`,
 * each commit `{ id, subject, files, from }`. Throws, in words, for anything
 * that is not a fix on that release.
 */
export function planFix(root, tag, fixes) {
  const git = gitIn(root);
  const version = nextPatch(tag);
  if (!holds(git, 'rev-parse', '--verify', '--quiet', `refs/tags/${tag}`)) throw new Error(`this checkout has no tag ${tag}: git fetch --tags`);
  if (holds(git, 'rev-parse', '--verify', '--quiet', `refs/tags/v${version}`)) throw new Error(`v${version} is tagged already: start from that release`);
  const base = git('rev-parse', `refs/tags/${tag}^{commit}`);
  const commits = [];
  for (const from of fixes) {
    const branch = holds(git, 'rev-parse', '--verify', '--quiet', `refs/heads/${from}`) || holds(git, 'rev-parse', '--verify', '--quiet', `refs/remotes/${from}`);
    if (!holds(git, 'rev-parse', '--verify', '--quiet', `${from}^{commit}`)) throw new Error(`${from} is no commit or branch of this checkout`);
    const tip = git('rev-parse', `${from}^{commit}`);
    let ids = [tip];
    if (branch) {
      // The newest release the branch holds must be this one: a branch from later work brings that work.
      if (!holds(git, 'merge-base', '--is-ancestor', base, tip)) throw new Error(`the branch ${from} was not made from ${tag}: name the fix's own commits`);
      ids = lines(git('rev-list', '--reverse', '--topo-order', `${base}..${tip}`));
      if (!ids.length) throw new Error(`the branch ${from} holds nothing that is not in ${tag}`);
    } else if (holds(git, 'merge-base', '--is-ancestor', tip, base)) throw new Error(`${from} is in ${tag} already`);
    ids = ids.filter((id) => !commits.some((c) => c.id === id));
    for (const { id, subject, parents, files } of ids.length ? commitsOf(git, '--no-walk=unsorted', ...ids) : []) {
      const name = `${id.slice(0, 8)} "${subject}"`;
      if (parents.length > 1) throw new Error(`${name} is a merge: name the commits it brought`);
      if (files.includes('package.json') && jsonAt(git, id, 'package.json').version !== jsonAt(git, `${id}^`, 'package.json').version) throw new Error(`${name} moves the version: it is a release's own commit, not a fix`);
      commits.push({ id, subject, files, from });
    }
  }
  return { tag, base, version, branch: `fix-${version}`, commits };
}

/** `text` of a JSON file with the version `from` moved to `to` at `key`, the rest of its bytes kept; `times` places, no more and no fewer. */
export function moveVersion(text, key, from, to, times = 1) {
  const at = new RegExp(`("${key}"\\s*:\\s*")${from.replace(/\./g, '\\.')}(")`, 'g');
  const found = text.match(at)?.length || 0;
  if (found !== times) throw new Error(`the version ${from} is in ${found} places and not ${times}`);
  return text.replace(at, `$1${to}$2`);
}

/** The lock file's own entry and its two for the packages, moved; an outside package at the same number is left. */
export function moveLock(text, from, to) {
  const eol = text.includes('\r\n') ? '\r\n' : '\n';
  const lock = JSON.parse(text);
  for (const entry of [lock, lock.packages[''], lock.packages['apps/desktop']]) {
    if (entry?.version !== from) throw new Error(`${LOCK} says ${entry?.version} where ${from} should be`);
    entry.version = to;
  }
  return `${JSON.stringify(lock, null, 2)}\n`.replace(/\n/g, eol);
}

/** Make what `plan` says in `folder`. Whatever this run made is taken away again when a fix does not go on. */
export function makeFix(root, plan, folder) {
  const git = gitIn(root);
  if (fs.existsSync(folder)) throw new Error(`${folder} is there already: nothing was made`);
  if (holds(git, 'rev-parse', '--verify', '--quiet', `refs/heads/${plan.branch}`)) throw new Error(`the branch ${plan.branch} is there already: nothing was made`);
  git('worktree', 'add', '-q', '-b', plan.branch, folder, plan.base);
  const there = gitIn(folder);
  try {
    for (const c of plan.commits) {
      try {
        there('cherry-pick', '-x', c.id);
      } catch (err) {
        const files = lines(there('diff', '--name-only', '--diff-filter=U'));
        throw new Error(`${c.id.slice(0, 8)} "${c.subject}" does not go onto ${plan.tag} as it is${files.length ? ` (${files.join(', ')})` : `: ${err.message}`}. Make the fix on a branch from ${plan.tag}`);
      }
    }
    const from = plan.tag.slice(1);
    const write = (file, change) => fs.writeFileSync(path.join(folder, file), change(fs.readFileSync(path.join(folder, file), 'utf8')));
    for (const file of PACKAGES) write(file, (t) => moveVersion(t, 'version', from, plan.version));
    write(LOCK, (t) => moveLock(t, from, plan.version));
    write(CONTRACT, (t) => moveVersion(t, 'office', from, plan.version));
  } catch (err) {
    // Only what this run made: the folder it added and the branch it named.
    git('worktree', 'remove', '--force', folder);
    git('branch', '-D', plan.branch);
    throw new Error(`${err.message}. The folder and the branch this run made are gone again.`);
  }
}

/** The lines a commit adds and takes away, file by file, wherever in the file they stand. */
function changeOf(git, commit) {
  return git('show', '--format=', '--no-color', '--no-ext-diff', '--no-renames', '--full-index', '--binary', '-U0', commit).split('\n').filter((l) => !/^(@@|index )/.test(l)).join('\n');
}

/** What in the branch checked out at `root` is neither a fix taken whole nor the release's own: said in words, none when it is right. */
export function checkFix(root, tag) {
  const git = gitIn(root);
  const base = git('rev-parse', `refs/tags/${tag}^{commit}`);
  if (!holds(git, 'merge-base', '--is-ancestor', base, 'HEAD')) return { faults: [`this branch was not made from ${tag}`], fixes: 0 };
  const faults = [];
  let fixes = 0;
  const fixed = new Set();
  for (const { id, subject, parents, body, files } of commitsOf(git, '--reverse', `${base}..HEAD`)) {
    const name = `${id.slice(0, 8)} "${subject}"`;
    if (parents.length > 1) { faults.push(`${name} is a merge`); continue; }
    const source = [...body.matchAll(/^\(cherry picked from commit ([0-9a-f]{40})\)$/gm)].at(-1)?.[1];
    if (source) {
      for (const f of files) fixed.add(f);
      if (!holds(git, 'cat-file', '-e', `${source}^{commit}`)) faults.push(`${name} says it is ${source.slice(0, 8)}, which this checkout does not have`);
      else if (changeOf(git, id) !== changeOf(git, source)) faults.push(`${name} is not the change ${source.slice(0, 8)} made`);
      else fixes++;
      continue;
    }
    const other = files.filter((f) => !isReleaseFile(f));
    if (other.length) faults.push(`${name} is not taken from a fix and changes ${other.join(', ')}`);
  }
  // A dependency or a script changed with the number would ship with no fix saying so.
  const bare = (file, at) => {
    const j = jsonAt(git, at, file);
    for (const e of [j, j.packages?.[''], j.packages?.['apps/desktop']]) if (e) { delete e.version; delete e.office; }
    return JSON.stringify(j);
  };
  for (const file of [...PACKAGES, LOCK, CONTRACT]) if (!fixed.has(file) && bare(file, base) !== bare(file, 'HEAD')) faults.push(`${file} differs from ${tag} in more than the version`);
  if (!fixes) faults.push('it holds no fix');
  const open = lines(git('status', '--porcelain'));
  if (open.length) faults.push(`${open.length} ${open.length === 1 ? 'file is' : 'files are'} not committed`);
  return { faults, fixes };
}

/** What is left to do by hand once the branch is made. */
export const stepsLeft = (plan) => [
  `the template set ${plan.version} (packages/templates: git submodule update --init, then its manifest's number, in its own repository)`,
  'npm ci, then node tools/make-addon-vectors.mjs: the shared cases for the new number',
  `docs/releases/v${plan.version}.md, docs/GAPS.md and the README`,
  `the packages of ${plan.version}, and their lang-en (node tools/take-lang-en.mjs)`,
  'node tools/fix-release.js --check, once it is committed',
  'the gate, and the rest of docs/RELEASING.md',
];

async function main() {
  const asked = readArgs(process.argv.slice(2));
  if (asked.help) { console.log(USAGE); return; }
  const root = gitIn(process.cwd())('rev-parse', '--show-toplevel');
  if (asked.check) {
    const version = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8')).version;
    const [, line, patch] = /^(\d+\.\d+)\.(\d+)$/.exec(version) || [];
    if (!asked.from && !Number(patch)) throw new Error(`${version} is no fix release: a fix release's number ends in more than 0`);
    const tag = asked.from || `v${line}.${patch - 1}`;
    const { faults, fixes } = checkFix(root, tag);
    if (faults.length) throw new Error(`${version} is not ${tag} and its fixes alone:\n  ${faults.join('\n  ')}`);
    console.log(`${version} is ${tag}, ${fixes} ${fixes === 1 ? 'commit' : 'commits'} of fixes and the release's own files, and nothing else.`);
    return;
  }
  const tag = asked.from || await latestPublished();
  const plan = planFix(root, tag, asked.fixes);
  const folder = path.resolve(asked.folder || path.join(root, '..', plan.branch));
  console.log(`${plan.version}: ${plan.tag} and ${plan.commits.length} ${plan.commits.length === 1 ? 'commit' : 'commits'}`);
  for (const c of plan.commits) console.log(`  ${c.id.slice(0, 8)} ${c.subject}\n    ${c.files.join('\n    ')}`);
  if (!asked.make) { console.log(`\nNothing was made. --make makes the branch ${plan.branch} in ${folder}.`); return; }
  makeFix(root, plan, folder);
  console.log(`\nThe branch ${plan.branch} is in ${folder}, the number moved and not committed. Left to do there:\n  ${stepsLeft(plan).join('\n  ')}`);
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().catch((err) => { console.error(err.message); process.exitCode = 1; });
}
