// The page's line to the server: calls that arrive in order and are done
// once, and the events the server sends back.
//
// A call is not given up because the network went: it is asked again under the
// same number until it is answered, and the server gives the answer it had if
// the work was already done (src/turns.js). Only a window the server no longer
// knows ends the waiting.
//
// What is asked again goes in the order it was first asked, and new calls wait
// behind it. A browser has six connections to a server: filled with calls that
// wait there for an earlier one, they leave that one no way through.
//
// Answers are handed on in the order the server finished the calls. Each has a
// connection of its own and can come after a later one.

import { PARCEL, pack, unpack } from '../src/wire.js';

const PAUSES = [300, 1000, 2000, 5000];
/** Without a word this long, a ping's three times over, the line is taken for dead. */
const SILENCE_MS = 45000;
/** How often a page nobody is looking at asks what is new: well inside the time the server keeps a window. */
const HIDDEN_MS = 20000;
/** The same for a page in view that the server has no line to spare for, until it is used again. */
const ASKING_MS = 5000;

export class LineError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'OfficeError';
    this.code = code;
  }
}

/** Waits before asking again, and no longer than it takes the computer to be on a network once more. */
const wait = (ms) => new Promise((resolve) => {
  const go = () => { clearTimeout(timer); window.removeEventListener('online', go); resolve(); };
  const timer = setTimeout(go, ms);
  window.addEventListener('online', go);
});

/** The calls the server finished before the one this answers. */
const afterOf = (res) => (res.headers.get('x-office-after') || '').split(' ').filter(Boolean).map(Number);

/** What a refused request says, or a plain line when something between here and the server answered instead. */
async function refusal(res) {
  const said = await res.json().catch(() => null);
  if (said?.error?.message) return Object.assign(new LineError(said.error.code, said.error.message), { after: afterOf(res) });
  return new LineError([502, 503, 504].includes(res.status) ? 'away' : 'failed', 'The server did not answer as it should.');
}

/** A plain request, asked once. `window` is the id of the window that asks, when there is one. */
export async function ask(at, { body = null, json = null, raw = null, headers = {}, window: id = null, ...rest } = {}) {
  const posted = body !== null || json !== null || raw !== null;
  const res = await fetch(at, {
    method: posted ? 'POST' : 'GET',
    body: json !== null ? JSON.stringify(json) : raw ?? body,
    headers: { 'X-Office-Request': '1', ...(id ? { 'X-Office-Window': id } : {}), ...(json !== null ? { 'Content-Type': 'application/json' } : {}), ...headers },
    cache: 'no-store',
    credentials: 'same-origin',
    ...rest,
  }).catch((err) => { throw err?.name === 'AbortError' ? err : new LineError('away', 'The server cannot be reached.'); });
  if (!res.ok) throw await refusal(res);
  return res;
}

export const askJson = async (at, how) => (await ask(at, how)).json();

/** A file sent up. Answers `{ path, name }`. One too large is refused here, before any of it is sent. */
export const sendFile = async (file, { window: id = null, lent = false, folder = null, most = Infinity } = {}) => {
  if (file.size > most) throw new LineError('too-large', `That is more than the ${Math.round(most / 1048576) || 1} MB the server takes at once.`);
  return askJson(`api/upload${lent ? '?lent=1' : folder ? `?folder=${encodeURIComponent(folder)}` : ''}`, { raw: file, window: id, headers: { 'X-Office-Name': encodeURIComponent(file.name), 'Content-Type': 'application/octet-stream' } });
};

export class Line {
  /** `said(event, data)` hears the server; `state('lost' | 'sign-in' | 'back' | 'gone', error)` hears about the line itself. */
  constructor({ id, limits, said, state }) {
    Object.assign(this, { id, limits, said, state });
    this.turn = 0;
    this.heard = 0;
    this.answered = new Set();
    /** The calls whose answers have not been handed on: turn -> a promise that it has been. */
    this.out = new Map();
    /** The calls that did not get through and are to be asked again. */
    this.resting = new Set();
    this.behind = [];
    this.lost = false;
    this.gone = null;
    this.reader = null;
    /** The line held open or being opened: `open` once the server has said so, `ending` when the page has asked in its place. */
    this.held = null;
    this.asking = false;
  }

  /** Nothing gets through: the server cannot be reached, or the person has to sign in again. What is waiting to be sent waits. */
  #down(err) {
    const why = err.code === 'sign-in' ? 'sign-in' : 'lost';
    if (this.lost === why || this.gone) return;
    this.lost = why;
    this.state(why, err);
  }

  #up() {
    if (!this.lost) return;
    this.lost = false;
    this.state('back');
  }

  #over(err) {
    if (this.gone) return;
    this.gone = err;
    this.state('gone', err);
  }

  #answer(turn) {
    this.answered.add(turn);
    while (this.answered.delete(this.heard + 1)) this.heard += 1;
  }

  /** Until the answers to these have been handed on, and what waited for them has gone on with them. */
  #handedOn(turns) {
    return Promise.all(turns.map((turn) => this.out.get(turn)));
  }

  async call(group, name, payload) {
    const parcel = pack(payload ?? {});
    // Said before it takes a number, so nothing waits for a call that was never sent.
    if (parcel.length > this.limits.call) throw new LineError('too-large', `That is more than the ${Math.round(this.limits.call / 1048576)} MB that can be sent at once.`);
    if (this.gone) throw this.gone;
    const turn = ++this.turn;
    let handOn;
    this.out.set(turn, new Promise((resolve) => { handOn = resolve; }));
    try {
      return await this.#asked(turn, group, name, parcel);
    } finally {
      // After a turn of the page's own loop, so whoever asked has used this answer before the next is given.
      setTimeout(() => { this.out.delete(turn); handOn(); });
    }
  }

  async #asked(turn, group, name, parcel) {
    for (let tries = 0; ; tries += 1) {
      while (!this.gone && [...this.resting].some((other) => other < turn)) await new Promise((resolve) => { this.behind.push(resolve); });
      // Those let go here go on after this one has been sent.
      this.resting.delete(turn);
      for (const go of this.behind.splice(0)) go();
      if (this.gone) throw this.gone;
      try {
        const res = await ask(`api/call/${group}/${name}`, { body: parcel, window: this.id, headers: { 'Content-Type': PARCEL, 'X-Office-Turn': `${turn} heard ${this.heard}` } });
        const bytes = await res.arrayBuffer().catch(() => { throw new LineError('away', 'The server cannot be reached.'); });
        this.#up();
        await this.#handedOn(afterOf(res));
        this.#answer(turn);
        return unpack(new Uint8Array(bytes));
      } catch (err) {
        if (this.gone) throw this.gone;
        if (err.code === 'window-gone') this.#over(err);
        const waits = err.code === 'away' || err.code === 'sign-in';
        if (waits) this.#down(err);
        if (!waits && err.code !== 'early') {
          await this.#handedOn(err.after || []);
          this.#answer(turn);
          throw err;
        }
        this.resting.add(turn);
        await wait(PAUSES[Math.min(tries, PAUSES.length - 1)]);
      }
    }
  }

  /** Listens until the window is gone. A page out of sight asks now and then, for a browser holds few lines open at once. */
  async listen() {
    let tries = 0;
    document.addEventListener('visibilitychange', () => {
      this.asking = false;
      if (!this.held) this.reader?.abort();
      else if (document.visibilityState === 'hidden') this.#letGo();
    });
    window.addEventListener('focus', () => {
      if (!this.asking) return;
      this.asking = false;
      this.reader?.abort();
    });
    while (!this.gone) {
      const hidden = document.visibilityState === 'hidden';
      try {
        await this.#read(hidden || this.asking, () => { tries = 0; });
        if (hidden || this.asking) await this.#pause(hidden ? HIDDEN_MS : ASKING_MS);
      } catch (err) {
        if (err.code === 'window-gone') this.#over(err);
        else if (err.name !== 'AbortError') {
          this.#down(err);
          await wait(PAUSES[Math.min(tries, PAUSES.length - 1)]);
          tries += 1;
        }
      }
    }
  }

  /**
   * Out of sight: the page asks while its line is still open, and the server ends the line on hearing it.
   * Letting go first would leave a moment with no sign of the page, and another tab could take its document.
   */
  #letGo() {
    const { held } = this;
    if (!held.open || held.ending) return;
    held.ending = true;
    ask('api/events?once=1', { window: this.id }).then((res) => this.#hear(res)).catch(() => { held.ending = false; });
  }

  #pause(ms) {
    return new Promise((resolve) => {
      const stop = new AbortController();
      this.reader = stop;
      const late = setTimeout(resolve, ms);
      stop.signal.addEventListener('abort', () => { clearTimeout(late); resolve(); });
    });
  }

  async #read(once, begun) {
    const stop = new AbortController();
    this.reader = stop;
    let dead = null;
    let quiet = false;
    const line = { open: false, ending: false };
    if (!once) this.held = line;
    const alive = () => {
      clearTimeout(dead);
      dead = setTimeout(() => { quiet = true; stop.abort(); }, SILENCE_MS);
    };
    alive();
    try {
      const res = await ask(`api/events${once ? '?once=1' : ''}`, { window: this.id, signal: stop.signal });
      await this.#hear(res, {
        alive,
        ready: () => {
          begun();
          this.#up();
          line.open = true;
          if (!once && document.visibilityState === 'hidden') this.#letGo();
        },
      });
      if (!once && !this.asking && !line.ending) throw new LineError('away', 'The server cannot be reached.');
    } catch (err) {
      if (err instanceof LineError || (err.name === 'AbortError' && !quiet)) throw err;
      throw new LineError('away', 'The server cannot be reached.');
    } finally {
      clearTimeout(dead);
      if (this.held === line) this.held = null;
    }
  }

  /** What the server says on one answer, until it ends. */
  async #hear(res, { alive = () => {}, ready = () => {} } = {}) {
    const reader = res.body.pipeThrough(new TextDecoderStream()).getReader();
    let rest = '';
    for (;;) {
      const { done, value } = await reader.read();
      if (done) return;
      alive();
      rest += value;
      const lines = rest.split('\n');
      rest = lines.pop();
      for (const line of lines) {
        if (!line) continue;
        const { event, data } = JSON.parse(line);
        if (event === 'online:ready') ready();
        else if (event === 'online:ask') this.asking = true;
        else if (event !== 'online:ping') this.said(event, data ?? {});
      }
    }
  }
}
