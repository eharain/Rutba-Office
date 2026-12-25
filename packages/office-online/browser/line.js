// The page's line to the server: calls that arrive in order and are done
// once, and the events the server sends back.
//
// A call is not given up because the network went: it is asked again under the
// same number until it is answered, and the server gives the answer it had if
// the work was already done (src/turns.js). Only a window the server no longer
// knows ends the waiting. One that is refused is given up, and the calls after it
// say so: it may never have reached the server, which would wait for it.
//
// What is asked again goes in the order it was first asked, and new calls wait
// behind it. A browser has six connections to a server: filled with calls that
// wait there for an earlier one, they leave that one no way through. While the
// line is down one call at a time tries it, and the rest follow once the server
// has answered: sent beside one that is lost again, they would wait there for
// it, and then rest in their turn while the letters typed last are not seen.
//
// Answers are handed on in the order the server finished the calls. Each has a
// connection of its own and can come after a later one.

import { PARCEL, pack, unpack } from '../src/wire.js';

const PAUSES = [300, 1000, 2000, 5000];
/** How long the others wait for the one that tries the line. A long call has reached the server by then, and holds nobody up. */
const TRYING_MS = 1000;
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

/**
 * Waits before asking again, and no longer than it takes the computer to be on a network once more. `ends` is given
 * what ends it sooner. Answers whether something did: then there is news of the line, and the pauses begin again short.
 */
const wait = (ms, ends = () => {}) => new Promise((resolve) => {
  const end = (sooner) => { clearTimeout(timer); window.removeEventListener('online', news); resolve(sooner); };
  const news = () => end(true);
  const timer = setTimeout(() => end(false), ms);
  window.addEventListener('online', news);
  ends(news);
});

/** The calls the server finished before the one this answers. */
const afterOf = (res) => (res.headers.get('x-office-after') || '').split(' ').filter(Boolean).map(Number);

/** What a refused request says, or a plain line when something between here and the server answered instead. */
async function refusal(res) {
  const said = await res.json().catch(() => null);
  if (said?.error?.message) return Object.assign(new LineError(said.error.code, said.error.message), { after: afterOf(res) });
  if (res.status === 413) return new LineError('too-large', 'That is more than the server takes at once.');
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

/** Refuses what is larger than the server takes. */
export const fits = (size, most) => {
  if (size > most) throw new LineError('too-large', `That is more than the ${Math.round(most / 1048576) || 1} MB the server takes at once.`);
};

/** A file sent up. Answers `{ path, name }`. One too large is refused here, before any of it is sent. */
export const sendFile = async (file, { window: id = null, lent = false, folder = null, most = Infinity } = {}) => {
  fits(file.size, most);
  return askJson(`api/upload${lent ? '?lent=1' : folder ? `?folder=${encodeURIComponent(folder)}` : ''}`, { raw: file, window: id, headers: { 'X-Office-Name': encodeURIComponent(file.name), 'Content-Type': 'application/octet-stream' } });
};

export class Line {
  /** `said(event, data)` hears the server; `state('lost' | 'sign-in' | 'back' | 'gone', error)` hears about the line itself. */
  constructor({ id, limits, said, state }) {
    Object.assign(this, { id, limits, said, state });
    this.turn = 0;
    this.heard = 0;
    this.answered = new Set();
    /** The calls given up, until the server has answered a later one: then it no longer waits for them. */
    this.givenUp = new Set();
    /** The calls whose answers have not been handed on: turn -> a promise that it has been. */
    this.out = new Map();
    /** The calls that did not get through and are to be asked again: turn -> what ends its pause. */
    this.resting = new Map();
    /** The call that tries the line while it is down, or 0. */
    this.trying = 0;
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

  /** The server has answered: what rests is asked again now. Of the calls, only those before `turn` when it is given. */
  #up(turn = Infinity) {
    if (this.lost && !this.gone) {
      this.lost = false;
      this.state('back');
    }
    this.#wake(turn);
  }

  #over(err) {
    if (this.gone) return;
    this.gone = err;
    this.state('gone', err);
    this.#wake();
  }

  #wake(turn = Infinity) {
    for (const [other, end] of this.resting) if (other < turn) end();
    this.trying = 0;
    this.#follow();
  }

  /** Those that wait behind others look again whether they may go. */
  #follow() {
    for (const go of this.behind.splice(0)) go();
  }

  #tried(turn) {
    if (this.trying !== turn) return;
    this.trying = 0;
    this.#follow();
  }

  /** Whether an earlier call is still to be asked again, or is trying the line. */
  #waits(turn) {
    return (this.trying > 0 && this.trying < turn) || [...this.resting.keys()].some((other) => other < turn);
  }

  #answer(turn) {
    this.answered.add(turn);
    while (this.answered.delete(this.heard + 1)) this.heard += 1;
  }

  /** What the server is told of a call's place: its number, up to where the page has every answer, and the earlier ones given up. */
  #place(turn) {
    const without = [...this.givenUp].filter((other) => other < turn);
    return `${turn} heard ${this.heard}${without.length ? ` without ${without.join(' ')}` : ''}`;
  }

  /** Until the answers to these have been handed on, and what waited for them has gone on with them. */
  #handedOn(turns) {
    return Promise.all(turns.map((turn) => this.out.get(turn)));
  }

  async call(group, name, payload) {
    const parcel = pack(payload ?? {});
    // Said before it takes a number, so nothing waits for a call that was never sent.
    // A few calls carry a whole file of the person's, and may be as large as one.
    const most = this.limits.big?.includes(`${group}.${name}`) ? this.limits.file : 0;
    if (parcel.length > this.limits.call + most) throw new LineError('too-large', `That is more than the ${Math.round((most || this.limits.call) / 1048576)} MB that can be sent at once.`);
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
    for (let tries = 0; ;) {
      while (!this.gone && this.#waits(turn)) await new Promise((resolve) => { this.behind.push(resolve); });
      this.resting.delete(turn);
      if (this.lost) this.trying = turn;
      // Those let go here go on after this one has been sent.
      this.#follow();
      if (this.gone) throw this.gone;
      const long = this.lost ? setTimeout(() => this.#tried(turn), TRYING_MS) : null;
      let pause;
      try {
        const res = await ask(`api/call/${group}/${name}`, { body: parcel, window: this.id, headers: { 'Content-Type': PARCEL, 'X-Office-Turn': this.#place(turn) } });
        const bytes = await res.arrayBuffer().catch(() => { throw new LineError('away', 'The server cannot be reached.'); });
        this.#up();
        for (const other of this.givenUp) if (other < turn) this.givenUp.delete(other);
        await this.#handedOn(afterOf(res));
        this.#answer(turn);
        return unpack(new Uint8Array(bytes));
      } catch (err) {
        if (this.gone) throw this.gone;
        if (err.code === 'window-gone') this.#over(err);
        const waits = err.code === 'away' || err.code === 'sign-in';
        if (waits) this.#down(err);
        // One that came too early is waiting for those before it, and only they are hurried: two that hurried each other would never rest.
        else if (err.after) this.#up(err.code === 'early' ? turn : Infinity);
        if (!waits && err.code !== 'early') {
          this.givenUp.add(turn);
          await this.#handedOn(err.after || []);
          this.#answer(turn);
          throw err;
        }
        pause = wait(PAUSES[Math.min(tries, PAUSES.length - 1)], (end) => { this.resting.set(turn, end); });
      } finally {
        clearTimeout(long);
        this.#tried(turn);
      }
      tries = await pause ? 0 : tries + 1;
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
          tries = await wait(PAUSES[Math.min(tries, PAUSES.length - 1)]) ? 0 : tries + 1;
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
