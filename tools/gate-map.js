// The finer half of the gate's map: which window checks a changed file needs.
//
// gate.js knows a file by its name (appsForPath). This module reads the code as
// it stands when the gate starts, so nothing is generated and nothing can go
// stale, and answers only where the code proves the answer:
//
//   a check file        the chunks whose parts and sections really run it, read
//                       from verify-apps.js and from what the checks import;
//   verify-apps.js      the chunks whose own parts, sections or helpers changed
//                       since the commit compared with; anything else in it that
//                       changed is run by every chunk;
//   a windows' file     (renderer or package) the apps whose windows import it,
//                       the shared chunks, and every chunk whose checks open a
//                       window of one of those apps. Only when no shared window
//                       and nothing in the main process imports it;
//   Office Online and   no window check of the desktop, while nothing of the
//   packages' tests     desktop imports or names them. Every other pass of the
//                       gate still runs for them.
//
// Whatever is not proved gets no answer here (null), and keeps the answer
// appsForPath gives by name: every app, for anything shared. A map that cannot
// be made at all is no map, and the gate says so.
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';

const MAIN = 'apps/desktop/main';
const RUNNER = `${MAIN}/verify-apps.js`;
/** The Shell chunk by itself. 'shell' has always meant every app. */
export const SHELL_ALONE = 'shell alone';
/** The chunks that go through the windows of many apps. */
export const SHARED_CHUNKS = ['ribbon', 'look', 'theme', 'access', 'languages'];
const CHECK_FILE = /^(?:verify-|smoke\.js$|screen-|seed-mail\.js$|sample-picture\.js$|upgrade-report\.js$|console-message\.js$)/;

/** Every name a text holds, whole words of code. */
const wordsOf = (text) => new Set(String(text).match(/[\w$]+/g));

/** Whether these lines are whole statements: a block cut short never is. */
function whole(text) {
  try {
    // eslint-disable-next-line no-new
    new vm.Script(`(async () => {${text.replace(/import\.meta/g, 'importMeta')}\n})`);
    return true;
  } catch {
    return false;
  }
}

/**
 * verify-apps.js in its pieces: the checks it imports (name → file), its
 * helpers, its parts and sections in order with the app of each, and the rest,
 * which every chunk runs. The lines that run one check by its name
 * (`if (only.includes('zoom')) ...`) are in no piece: the gate never asks for
 * them. A comment right above a part goes with the part.
 */
export function checkBlocks(source) {
  const lines = String(source).replace(/\r\n/g, '\n').split('\n');
  const imports = new Map();
  const helpers = new Map();
  const runs = [];
  const rest = [];
  // The last line of the statement that starts on line i, or -1 when it has no end that can be read.
  const endOf = (i, indent) => {
    if (/[;}]\s*$/.test(lines[i]) && whole(lines[i])) return i;
    for (let j = i + 1; j < lines.length; j++) {
      const closes = lines[j].startsWith(`${indent}}`) || lines[j].startsWith('  }');
      if (closes && whole(lines.slice(i, j + 1).join('\n'))) return j;
    }
    return -1;
  };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const named = /^import \{([^}]*)\} from '\.\/([\w./-]+)';\s*$/.exec(line);
    if (named) {
      for (const one of named[1].split(',')) {
        const [name, as] = one.trim().split(/\s+as\s+/);
        if (name) imports.set(as || name, `${named[2]}#${name}`);
      }
      continue;
    }
    const run = /^(\s*)(?:if \([^{]*\) )?await (section|part)\('(\w+)'/.exec(line);
    const helper = run ? null : /^( {2})const (\w+) = async \([^)]*\) => \{\s*$/.exec(line);
    const byName = run || helper ? null : /^(\s*)if \(only\.includes\('/.exec(line);
    const start = run || helper || byName;
    const end = start ? endOf(i, start[1]) : -1;
    if (end < 0) { rest.push(line); continue; }
    let text = lines.slice(i, end + 1).join('\n');
    if (run) {
      const above = [];
      while (rest.length && /^\s*\/\/[^`]*$/.test(rest.at(-1))) above.unshift(rest.pop());
      text = [...above, text].join('\n');
      runs.push({ app: run[3], text });
    } else if (helper) helpers.set(helper[2], text);
    i = end;
  }
  return { imports, helpers, runs, rest: rest.join('\n') };
}

/** What a text runs of these blocks: the names of the helpers and imported checks it names, and those its helpers name. */
function namedIn(blocks, text) {
  const found = new Set();
  const queue = [text];
  while (queue.length) {
    for (const word of wordsOf(queue.pop())) {
      if (found.has(word)) continue;
      if (blocks.imports.has(word)) found.add(word);
      if (blocks.helpers.has(word)) { found.add(word); queue.push(blocks.helpers.get(word)); }
    }
  }
  return found;
}

/** Every run with what it names, and what the rest names: worked out once for one text. */
export function readRunner(source) {
  const blocks = checkBlocks(source);
  const code = blocks.rest.split('\n').filter((l) => !/^\s*\/\//.test(l)).join('\n');
  // A helper's own name is in its first line; what the rest names, every chunk runs.
  return { ...blocks, runs: blocks.runs.map((r) => ({ ...r, names: namedIn(blocks, r.text) })), everywhere: namedIn(blocks, code) };
}

const chunk = (app) => (app === 'shell' ? SHELL_ALONE : app);

/** The chunks a change of verify-apps.js from one text to another touches, or null when every chunk runs what changed. */
export function runnerDiff(before, after) {
  if (before.rest !== after.rest) return null;
  const changed = new Set();
  for (const kind of ['imports', 'helpers']) {
    for (const name of new Set([...before[kind].keys(), ...after[kind].keys()])) if (before[kind].get(name) !== after[kind].get(name)) changed.add(name);
  }
  for (const name of changed) if (before.everywhere.has(name) || after.everywhere.has(name)) return null;
  const apps = new Set();
  const of = (side, app) => side.runs.filter((r) => r.app === app);
  for (const app of new Set([...before.runs, ...after.runs].map((r) => r.app))) {
    const [a, b] = [of(before, app), of(after, app)];
    const same = a.length === b.length && a.every((r, i) => r.text === b[i].text);
    if (!same || [...a, ...b].some((r) => [...changed].some((n) => r.names.has(n)))) apps.add(app);
  }
  // The computer's own lane runs the apps one after the other: their order is part of it.
  const order = (side) => side.runs.map((r) => r.app).filter((app) => !apps.has(app)).join(' ');
  if (order(before) !== order(after)) return null;
  return [...apps].map(chunk);
}

/** The check files a check file loads or names, by their file names. */
export function checksNamed(text) {
  return new Set([...String(text).matchAll(/['"`](?:\.\/)?([\w-]+\.(?:m?js|cjs))['"`]/g)].map((m) => m[1]));
}

/**
 * Who runs each check file: file name → the chunks, or null for a file the
 * runner's shared part runs (every chunk). A file no chunk reaches is not in it.
 * And what each chunk's checks say, for the apps they name.
 */
export function checkUsers(runner, files) {
  const users = new Map();
  const texts = new Map();
  const give = (file, app) => {
    if (!files.has(file)) return;
    if (!users.has(file)) users.set(file, new Set());
    if (users.get(file).has(app)) return;
    users.get(file).add(app);
    if (app !== 'every') texts.set(app, [...(texts.get(app) || []), files.get(file)]);
    for (const next of checksNamed(files.get(file))) if (next !== 'verify-apps.js') give(next, app);
  };
  const fileOf = (name) => runner.imports.get(name)?.split('#')[0];
  for (const name of runner.everywhere) if (fileOf(name)) give(fileOf(name), 'every');
  // Named in the shared part some other way than by an import that was read.
  for (const file of checksNamed(runner.rest)) give(file, 'every');
  for (const run of runner.runs) {
    texts.set(run.app, [...(texts.get(run.app) || []), run.text, ...[...run.names].filter((n) => runner.helpers.has(n)).map((n) => runner.helpers.get(n))]);
    for (const name of run.names) if (fileOf(name)) give(fileOf(name), run.app);
    for (const file of checksNamed(run.text)) give(file, run.app);
  }
  return { users: new Map([...users].map(([f, set]) => [f, set.has('every') ? null : [...set].map(chunk)])), texts };
}

/** Who imports each file of the program: file → { owners, sides }, through other apps' files too, the registration of the apps aside. */
export function importers(imports) {
  const registered = new Set(imports.registration.map((r) => `${r.from} -> ${r.to}`));
  const isCheck = (f) => f.startsWith(`${MAIN}/`) && CHECK_FILE.test(f.slice(MAIN.length + 1));
  const out = new Map();
  for (const side of ['renderer', 'main']) {
    for (const [owner, starts] of Object.entries(imports.starts[side])) {
      const seen = new Set();
      const queue = [...starts];
      while (queue.length) {
        const file = queue.pop();
        if (seen.has(file) || isCheck(file)) continue;
        seen.add(file);
        if (!out.has(file)) out.set(file, { owners: new Set(), sides: new Set() });
        out.get(file).owners.add(owner);
        out.get(file).sides.add(side);
        for (const e of imports.graphs[side].get(file) || []) if (owner !== 'core' || !registered.has(`${file} -> ${e.to}`)) queue.push(e.to);
      }
    }
  }
  return out;
}

/**
 * Whether these checks open a window of an app: `open('word'`, `app: 'word'`,
 * `app === 'word'`, `?app=word`. Checks that open a window by a name in a
 * variable count for every app they name in quotes.
 */
export function opens(app, text) {
  const code = String(text).split('\n').filter((l) => !/^\s*(?:\/\/|\*|\/\*)/.test(l)).join('\n');
  const quoted = `['"\`]${app}['"\`]`;
  if (new RegExp(`(?:open\\w*\\(\\s*(?:\\{\\s*app:\\s*)?|\\bapp(?:Id)?\\s*(?::|[!=]==?)\\s*)${quoted}|[?&]app=${app}\\b`, 'i').test(code)) return true;
  return /\bopen\w*\(\s*(?:\{\s*app\s*[,}]|\{\s*app:\s*[\w$]|[a-z_$][\w$]*\s*[,)])/i.test(code) && new RegExp(quoted).test(code);
}

/**
 * The map, from what was read.
 * @param {{ imports: object|null, checks: Map<string,string>, chunks: string[], outside: string[], before?: (since: string) => string|null }} o
 *   imports: mapImports() of app-map.mjs; checks: the check files by name, with their text; outside: folders proved to be no part of the desktop;
 *   before: verify-apps.js as it was on a commit
 * @returns {{ appsFor: (file: string, since?: string, byName?: string[]) => string[]|null }}
 */
export function makeMap({ imports, checks, chunks, outside, before = () => null }) {
  const runner = readRunner(checks.get('verify-apps.js') || '');
  // A run whose app is no chunk was not read right: nothing the checks say is believed.
  const readable = runner.runs.length > 0 && runner.runs.every((r) => chunks.includes(r.app));
  const { users, texts } = readable ? checkUsers(runner, checks) : { users: new Map(), texts: new Map() };
  const said = new Map([...texts].map(([app, t]) => [app, t.join('\n')]));
  const used = imports ? importers(imports) : new Map();
  const befores = new Map();
  const opened = new Map();
  const opensIn = (c, app) => {
    const key = `${c} ${app}`;
    if (!opened.has(key)) opened.set(key, opens(app, said.get(c) || ''));
    return opened.get(key);
  };

  const fixtureUsers = (f) => {
    const name = f.split('/').pop();
    const by = [...checks].filter(([c, text]) => c !== 'verify-apps.js' && text.includes(name)).map(([c]) => c);
    if (runner.rest.includes(name) || by.some((c) => !users.get(c))) return ['shell'];
    const apps = new Set(by.flatMap((c) => users.get(c)));
    for (const r of runner.runs) if (r.text.includes(name) || [...r.names].some((n) => runner.helpers.get(n)?.includes(name))) apps.add(chunk(r.app));
    return [...apps];
  };

  const appsFor = (file, since, byName = ['shell']) => {
    const f = String(file).replace(/\\/g, '/');
    if (outside.some((dir) => f.startsWith(`${dir}/`)) && !used.has(f)) return [];
    if (f === RUNNER) {
      if (!readable || !since) return null;
      if (!befores.has(since)) {
        const text = before(since);
        befores.set(since, text == null ? null : readRunner(text));
      }
      const old = befores.get(since);
      return old?.runs.length ? runnerDiff(old, runner) : null;
    }
    const own = f.startsWith(`${MAIN}/`) ? f.slice(MAIN.length + 1) : null;
    if (own && CHECK_FILE.test(own)) {
      if (!users.has(own)) return null;
      return users.get(own) || ['shell'];
    }
    // What a check loads from the engine tests' fixtures is part of the check.
    if (f.startsWith('tests/fixtures/')) return readable ? fixtureUsers(f) : null;
    // The windows' files, where the name says every app.
    if (!readable || !byName.includes('shell') || !/^(?:apps\/desktop\/renderer\/(?!apps\/|studio\/)|packages\/)/.test(f)) return null;
    const by = used.get(f);
    if (!by || by.sides.has('main') || by.owners.has('core')) return null;
    const apps = [...by.owners];
    if (!apps.every((a) => chunks.includes(a))) return null;
    const also = chunks.filter((c) => c !== 'shell' && !apps.includes(c) && !SHARED_CHUNKS.includes(c) && apps.some((a) => opensIn(c, a)));
    return [...apps, ...also, ...SHARED_CHUNKS, SHELL_ALONE];
  };
  return { appsFor, users, runner, used, said, before };
}

/**
 * The folders that are no part of the desktop: Office Online, and a package's
 * `test-vectors`, each while no code of the desktop, its packages or its build
 * names it. One that is named goes back to the answer by name: every app.
 */
export function foldersOutside(root) {
  const git = (...args) => {
    try {
      return execFileSync('git', args, { cwd: root, encoding: 'utf8', maxBuffer: 2 ** 28, stdio: ['ignore', 'pipe', 'ignore'] }).split('\n').filter(Boolean);
    } catch (err) {
      if (err.status === 1 && args[0] === 'grep') return []; // nothing found
      throw err;
    }
  };
  const online = ['apps/online', 'packages/office-online'];
  const vectors = [...new Set(git('ls-files', '--', 'packages').map((f) => /^packages\/[\w-]+\/test-vectors(?=\/)/.exec(f)?.[0]).filter(Boolean))];
  const named = (pattern) => git('grep', '--untracked', '-lIE', pattern, '--', 'apps/desktop', 'packages', ...[...online, ...vectors].map((d) => `:(exclude)${d}`), ':(exclude)*.md', ':(exclude)packages/templates').length > 0;
  return [
    ...(named('[\'"`/](office-online(-server)?|apps/online)[\'"`/]') ? [] : online),
    ...(vectors.length && named('test-vectors') ? [] : vectors),
  ];
}

/**
 * The map of the code as it stands in a checkout. `imports`, when it was read
 * already, is what mapImports of app-map.mjs gives.
 * @returns {Promise<{ appsFor: (file: string, since?: string, byName?: string[]) => string[]|null }>}
 */
export async function loadMap(root, chunks, imports = null) {
  const dir = path.join(root, MAIN);
  const checks = new Map(fs.readdirSync(dir).filter((f) => CHECK_FILE.test(f)).map((f) => [f, fs.readFileSync(path.join(dir, f), 'utf8').replace(/\r\n/g, '\n')]));
  const before = (since) => {
    try { return execFileSync('git', ['show', `${since}:${RUNNER}`], { cwd: root, encoding: 'utf8', maxBuffer: 2 ** 28, stdio: ['ignore', 'pipe', 'ignore'] }).replace(/\r\n/g, '\n'); } catch { return null; }
  };
  return makeMap({ imports: imports || await (await import('./app-map.mjs')).mapImports(), checks, chunks, outside: foldersOutside(root), before });
}
