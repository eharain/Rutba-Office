// One person's document engine, from the server's side.
//
// A process and not a thread, for three reasons a server on the internet has
// and a desktop does not: it can be shut in to one folder, it can be stopped
// in the middle of a call that will never end, and what it holds of one
// person's documents is in no other person's memory.

import { fork } from 'node:child_process';
import { EventEmitter } from 'node:events';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { OnlineError } from './errors.js';
import { randomId } from './names.js';

const ENTRY = fileURLToPath(new URL('./engine-entry.js', import.meta.url));
const PROGRAM = fs.realpathSync.native(path.resolve(path.dirname(ENTRY), '../../..'));

/** Where a font may be: the engine measures with the computer's own when a file names one. */
const FONTS = process.platform === 'win32'
  ? [path.join(process.env.WINDIR || 'C:\\Windows', 'Fonts')]
  : process.platform === 'darwin'
    ? ['/System/Library/Fonts', '/Library/Fonts']
    : ['/usr/share/fonts', '/usr/local/share/fonts'];

let readable = null;
/** What the engine may read of the program: the desktop's code, the packages, and wherever `node_modules` really is. */
function programFolders() {
  if (readable) return readable;
  const modules = path.join(PROGRAM, 'node_modules');
  const out = new Set([path.join(PROGRAM, 'package.json'), path.join(PROGRAM, 'packages'), path.join(PROGRAM, 'apps', 'desktop'), modules]);
  const links = (dir) => {
    let names = [];
    try { names = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const e of names) {
      const at = path.join(dir, e.name);
      if (e.name.startsWith('@') && !e.isSymbolicLink()) links(at);
      if (!e.isSymbolicLink()) continue;
      let real = null;
      try { real = fs.realpathSync.native(at); } catch { continue; }
      const cut = real.lastIndexOf(`${path.sep}node_modules${path.sep}`);
      if (cut > 0) out.add(real.slice(0, cut + 13));
      else if (path.relative(PROGRAM, real).startsWith('..')) out.add(real);
    }
  };
  links(modules);
  readable = [...out].filter((p) => fs.existsSync(p));
  return readable;
}

/** The memory a process holds, where the system says it (Linux), or null. */
export function residentBytes(pid) {
  try {
    return Number(fs.readFileSync(`/proc/${pid}/statm`, 'utf8').split(' ')[1]) * 4096;
  } catch {
    return null;
  }
}

/**
 * Events: `hold` (a picture for a window), `release`, `setting`, `gone` (the process ended; `why`).
 * `keep(path, bytes, id)` is asked to store a file as it is saved and answers with the path it is under.
 */
export class Engine extends EventEmitter {
  constructor({ scratch, person, settings = {}, limits, mount = '', version = '', keep, log = () => {} }) {
    super();
    this.limits = limits;
    this.keep = keep;
    this.log = log;
    this.waiting = new Map();
    this.seq = 0;
    this.ended = false;
    const reads = [...programFolders(), scratch.root, ...FONTS.filter((p) => fs.existsSync(p))];
    const env = {
      TMP: scratch.temp,
      TEMP: scratch.temp,
      TMPDIR: scratch.temp,
      RUTBA_BLOB_PREFIX: `${mount}/blob/`,
      RUTBA_BLOB_GENERATION: randomId(),
      RUTBA_OFFICE_PERSON: String(person.name || ''),
      RUTBA_APP_VERSION: version,
    };
    // Windows needs its own folder named for a process to start; nothing else of the server's environment is passed on.
    for (const name of ['SystemRoot', 'WINDIR', 'LANG', 'TZ']) if (process.env[name]) env[name] = process.env[name];
    this.child = fork(ENTRY, [], {
      cwd: scratch.temp,
      env,
      serialization: 'advanced',
      windowsHide: true,
      stdio: ['ignore', 'pipe', 'pipe', 'ipc'],
      execArgv: [
        '--permission',
        '--allow-worker',
        '--disable-warning=ExperimentalWarning',
        '--disable-warning=SecurityWarning',
        `--max-old-space-size=${limits.engineMemory / 2 ** 20}`,
        ...reads.map((p) => `--allow-fs-read=${p}`),
        `--allow-fs-write=${scratch.root}`,
      ],
    });
    // What it prints may say what is in a document: the last lines are kept for the log only when it falls over.
    this.said = '';
    const hear = (chunk) => { this.said = (this.said + chunk).slice(-4000); };
    this.child.stdout.on('data', hear);
    this.child.stderr.on('data', hear);
    this.ready = new Promise((resolve, reject) => {
      this.isReady = resolve;
      this.notReady = reject;
    });
    this.ready.catch(() => {});
    this.child.on('message', (m) => this.#hear(m));
    this.child.on('error', (err) => this.#end(`did not start: ${err.message}`));
    this.child.on('exit', (code, signal) => this.#end(`ended (${signal || code})`));
    this.init = { t: 'init', recoveryDir: scratch.recovery, locale: 'en-GB', settings, keeps: true, unpack: limits.unpack };
    this.clock = setInterval(() => this.#watch(), Math.min(1000, Math.max(50, limits.callMs / 4)));
    this.clock.unref();
    this.oldest = null;
    this.startBy = Date.now() + limits.longCallMs;
  }

  #hear(m) {
    if (m.t === 'started') return void this.child.send(this.init);
    if (m.t === 'ready') {
      this.startBy = null;
      return void this.isReady(m.names);
    }
    if (m.t === 'reply') {
      const w = this.waiting.get(m.seq);
      if (!w) return;
      this.waiting.delete(m.seq);
      if (m.ok) w.resolve(m.value);
      else w.reject(Object.assign(new Error(m.error?.message || 'That did not work.'), { code: m.error?.code, engine: true }));
      return;
    }
    if (m.t === 'ask') return void this.#asked(m);
    if (m.t === 'hold' || m.t === 'release' || m.t === 'setting') this.emit(m.t, m);
  }

  /** What the desktop's main process would be asked. Equations are measured without a browser, and there is no Locker. */
  async #asked({ seq, fn, args }) {
    const answer = (more) => { if (!this.ended) this.child.send({ t: 'answer', seq, ...more }, () => {}); };
    try {
      if (fn === 'measureMath') return answer({ ok: true, value: new Map() });
      if (fn === 'keep') return answer({ ok: true, value: await this.keep(args.path, args.bytes, args.id) });
      throw new Error('That is not part of the online version.');
    } catch (err) {
      answer({ ok: false, error: { message: err.message, name: err.name, code: err.code } });
    }
  }

  /** Stop an engine that has been on one call too long, or that holds too much. A call's time starts when it is the oldest waiting. */
  #watch() {
    const now = Date.now();
    if (this.startBy && now > this.startBy) return this.stop('did not start in time', 'timed-out');
    const first = this.waiting.entries().next().value;
    if (first) {
      if (this.oldest?.seq !== first[0]) this.oldest = { seq: first[0], since: now };
      else if (now - this.oldest.since > first[1].most) return this.stop(`${first[1].name} took too long`, 'timed-out');
    } else this.oldest = null;
    const held = residentBytes(this.child.pid);
    if (held && held > this.limits.engineMemory) this.stop('held too much memory', 'too-large');
  }

  async #send(message, name, most) {
    await this.ready;
    if (this.ended) throw this.gone;
    return new Promise((resolve, reject) => {
      const seq = ++this.seq;
      this.waiting.set(seq, { resolve, reject, name, most });
      this.child.send({ ...message, seq }, (err) => {
        if (err && this.waiting.delete(seq)) reject(new OnlineError('engine-stopped', 'The document engine stopped. Open the document again.'));
      });
    });
  }

  /** Ask the service for something. `win` is the window's small number, never its secret id. */
  call(name, args, win = null, { long = false } = {}) {
    return this.#send({ t: 'call', name, args, win }, name, long ? this.limits.longCallMs : this.limits.callMs);
  }

  /** A PDF with only the pages asked for: `{ pdf, pages }`. */
  cut(bytes, pages) {
    return this.#send({ t: 'cut', bytes, pages }, 'cut', this.limits.longCallMs);
  }

  /** A call about a PDF a window has open (engine-pdf.js). */
  pdf(name, args, win, { long = false } = {}) {
    return this.#send({ t: 'pdf', name, args, win, most: this.limits.pdfs }, `pdf.${name}`, long ? this.limits.longCallMs : this.limits.callMs);
  }

  stop(why = 'was stopped', code = 'engine-stopped') {
    if (this.ended) return this.exited;
    this.#end(why, code);
    return this.exited;
  }

  #end(why, code = 'engine-stopped') {
    if (this.ended) return;
    this.ended = true;
    clearInterval(this.clock);
    const alive = this.child.exitCode === null && this.child.signalCode === null && this.child.pid;
    this.exited = alive ? new Promise((resolve) => this.child.once('exit', resolve)) : Promise.resolve();
    if (alive) this.child.kill('SIGKILL');
    const words = code === 'timed-out'
      ? 'That took too long and was stopped. Your last recovery copy is on the start page.'
      : code === 'too-large'
        ? 'That needed more memory than the online version allows. Your last recovery copy is on the start page.'
        : 'The document engine stopped. Your last recovery copy is on the start page.';
    this.gone = new OnlineError(code, words);
    this.notReady(this.gone);
    for (const w of this.waiting.values()) w.reject(this.gone);
    this.waiting.clear();
    if (why !== 'was stopped') this.log(`document engine ${why}`, this.said);
    this.emit('gone', { why, code });
  }
}
