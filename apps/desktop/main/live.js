// Going live from the Recorder (owner, 2026-10-19: "stream videos live on
// youtube and facebook etc").
//
// The streams a person has set up are kept here: each one's platform, a name,
// its server address, its shape and whether it is on, in the settings; its
// stream key in the secrets, encrypted by the operating system's keystore, and
// never handed back to a window (the window sees only its last four
// characters).
//
// A broadcast (@rutba/stream/broadcast) is open from Go live until End
// broadcast, and streams join and leave it while it runs. The window encodes
// the program, one picture per shape in use and one sound, H.264 and AAC, and
// sends each piece here; the same bytes go to every stream of that shape.
//
// Nothing connects until the person presses Go live, and only to the servers
// they set up. Try it first (S47) is the same broadcast with one stream of its
// own, to a receiver opened for it on this computer's own address and closed
// with it (@rutba/stream/receiver). While that runs no real stream can join.

import crypto from 'node:crypto';
import { RtmpPublisher, parseRtmpUrl, maskKey, PLATFORMS } from '@rutba/stream';
import { Broadcast } from '@rutba/stream/broadcast';
import { openReceiver } from '@rutba/stream/receiver';
import { startShare } from '@rutba/stream/upload';
import { SOUND_KINDS, SOUND_STATES, SWITCH_STATES } from '@rutba/stream/sound-turns';
import { cleanWords, shortId } from './live-notes.js';

const LIST_KEY = 'live.destinations';
// What the upload was last seen to carry, when it was too little (S74): { kbps, at }.
const UPLOAD_KEY = 'live.upload';
const keyName = (id) => `live.key.${id}`;
// What can have asked for a change, as the window says it; anything else is written as 'other'.
const WHYS = ['stream pressed', 'group pressed', 'pressed while starting', 'started again', 'stream removed'];
/** The one stream of a trial. Never one of the person's own. */
const TRIAL = 'try';
const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });
const shapeName = (s) => (s === 'tall' ? 'tall' : 'wide');

/**
 * @param {{ stores, makePublisher?: (o) => RtmpPublisher, write?: (line: object) => void }} o
 * `makePublisher` is for the checks, which hand it a local ingest; `write` keeps
 * a line of what the broadcast did (live-notes.js).
 */
export function createLiveService({ stores, send, makePublisher = (o) => new RtmpPublisher(o), write = () => {} }) {
  const settings = stores.settings;
  const secrets = stores.secrets;
  const read = () => (Array.isArray(settings.get(LIST_KEY, [])) ? settings.get(LIST_KEY, []) : []);
  const keep = (list) => settings.set(LIST_KEY, list);

  const shown = (d) => {
    const key = secrets.get(keyName(d.id));
    return { id: d.id, platform: d.platform, name: d.name, url: d.url, on: Boolean(d.on), shape: shapeName(d.shape), hasKey: Boolean(key), keyHint: maskKey(key) };
  };

  // The open broadcast, and the window it answers.
  let broadcast = null;
  let window = null;
  // Try it first: the receiver the broadcast goes to in place of a platform; null in a real one.
  let trial = null;
  let opening = false;

  const empty = () => ({ live: false, destinations: [], kbps: 0, target: 0, rates: {} });
  const marked = (status) => (trial ? { ...status, trying: true } : status);
  const statusNow = () => (broadcast ? marked(broadcast.status()) : empty());

  // Written down (B136), with no name, address or key in it: a stream is its platform and the start of its id.
  const hidden = () => read().flatMap((d) => {
    const at = parseRtmpUrl(d.url);
    // A server's app is a common word ("live2") unless it is long, when it may be as good as a key.
    return [secrets.get(keyName(d.id)), d.url, d.name, at?.app?.length > 8 ? at.app : '', at?.host];
  }).concat(trial ? [trial.key, trial.url] : []).filter(Boolean);
  const note = (what, { id, name, detail, ...more } = {}) => {
    try {
      const line = { at: new Date().toISOString(), what, ...(trial ? { trying: true } : {}) };
      if (id) { line.stream = shortId(id); line.platform = read().find((d) => d.id === id)?.platform; }
      if (detail) line.detail = cleanWords(detail, hidden());
      write({ ...line, ...more });
    } catch { /* a note never stops a broadcast */ }
  };
  // What the window says asked for a change, and the lists it worked from: only what is known here is kept.
  const howFrom = (how) => {
    if (!how) return {};
    const ids = (list) => (Array.isArray(list) ? list.slice(0, 50).map(shortId) : undefined);
    return { why: WHYS.includes(how.why) ? how.why : 'other', asked: ids(how.asked), held: ids(how.held), listed: ids(how.listed), keyless: ids(how.keyless) };
  };

  // What the window says of its sounds (B274): a sound is its kind and its place, and only words known here are kept.
  const noteSounds = (turns) => {
    for (const x of Array.isArray(turns) ? turns.slice(0, 20) : []) {
      const states = x?.of === 'all' ? SWITCH_STATES : SOUND_STATES;
      if (!SOUND_KINDS.includes(x?.of) || !states.includes(x.state)) continue;
      note('sound', { of: x.of, ...(x.of === 'all' ? {} : { n: Number(x.n) || 1 }), state: x.state, ...(states.includes(x.was) ? { was: x.was } : {}) });
    }
  };

  const join = (d, key) => {
    broadcast.add({ id: d.id, name: d.name, url: d.url, key, shape: shapeName(d.shape), maxKbps: PLATFORMS[d.platform]?.maxKbps || 0 });
  };

  /** The broadcast closed, and what its lines said of the upload kept for the next one. Never a trial's: that went no further than here. */
  const closeBroadcast = (why) => {
    const seen = trial || !broadcast.running ? undefined : broadcast.upload.keep();
    const status = broadcast.close(why);
    if (seen !== undefined) try { settings.set(UPLOAD_KEY, seen); } catch { /* the next one starts at the full rate */ }
    return status;
  };

  /** A broadcast opened for a window, and told to it. It ends with that window: nobody is left to end it or to see it fail. */
  const openFor = (win, { video, tall, audio, startAt = 1 }) => {
    window = win;
    win?.once?.('closed', () => {
      if (window !== win) return;
      window = null;
      if (broadcast?.running) closeBroadcast('window closed');
      trial?.close();
      trial = null;
    });
    broadcast = new Broadcast({
      video, tall, audio, startAt, makePublisher: trial ? (o) => new RtmpPublisher(o) : makePublisher,
      onChange: (status) => { if (window) send(window, 'live:status', marked(status)); }, onNote: note,
    });
  };

  /** What is still on its way to the receiver is let in, for a second at most. */
  const letIn = async (at) => {
    for (let n = 0, was = -1; n < 10 && at.seen().bytes !== was; n += 1) { was = at.seen().bytes; await wait(100); }
  };

  /** The trial's end: the broadcast closed, the receiver with it, and what reached it handed over. */
  const endTrial = async () => {
    const at = trial;
    if (broadcast?.running) await letIn(at);
    if (trial !== at) return empty(); // its window went meanwhile, and closed it
    const { destinations } = broadcast.status();
    const lost = (what) => destinations.reduce((n, d) => n + (d[what] || 0), 0);
    const tried = { dropped: lost('dropped'), droppedSound: lost('droppedSound') };
    const status = marked(broadcast.close('ended'));
    trial = null;
    await at.close();
    return { ...status, tried: { seen: at.seen(), ...tried } };
  };

  return {
    /** () -> [{ id, platform, name, url, on, shape, hasKey, keyHint }] */
    destinations: () => read().map(shown),

    /** The platforms offered, with their usual server and where their key is found. */
    platforms: () => PLATFORMS,

    /**
     * ({ id?, platform, name?, url?, on?, shape?, key? }) -> destinations. A
     * key given replaces the one kept; no key leaves it as it is. Left out, a
     * field keeps what it was, and a new stream is off until it is turned on.
     */
    saveDestination: ({ id, platform, name, url, on, shape, key } = {}) => {
      const list = read();
      const at = id ? list.findIndex((d) => d.id === id) : -1;
      const was = at >= 0 ? list[at] : null;
      const asked = platform ?? was?.platform;
      const p = PLATFORMS[asked] ? asked : 'custom';
      const address = String(url ?? was?.url ?? PLATFORMS[p].url ?? '').trim();
      if (!parseRtmpUrl(address)) throw new Error('That server address is not an RTMP address: it starts rtmp:// or rtmps://, then the server and the app.');
      const entry = {
        id: at >= 0 ? id : crypto.randomUUID(),
        platform: p,
        name: String(name || was?.name || PLATFORMS[p].name).slice(0, 80),
        url: address,
        on: on === undefined ? Boolean(was?.on) : Boolean(on),
        shape: shapeName(shape ?? was?.shape ?? (PLATFORMS[p].tall ? 'tall' : 'wide')),
      };
      if (key != null && String(key).trim()) {
        if (!secrets.available()) throw new Error('This computer has no keystore to keep a stream key safely, so it is not kept.');
        secrets.set(keyName(entry.id), String(key).trim());
      }
      if (at >= 0) list[at] = entry;
      else list.push(entry);
      keep(list);
      return read().map(shown);
    },

    /** ({ id }) -> destinations: the stream and its key both gone, and off the broadcast if it was on it. */
    removeDestination: ({ id } = {}) => {
      broadcast?.remove(id, { why: 'removed from the list' });
      keep(read().filter((d) => d.id !== id));
      secrets.delete(keyName(id));
      return read().map(shown);
    },

    /** ({ ids }) -> destinations: which streams are on, until the setup keeps that (plan A12). */
    setOn: ({ ids = [] } = {}) => {
      const wanted = new Set(ids);
      keep(read().map((d) => ({ ...d, on: wanted.has(d.id) })));
      return read().map(shown);
    },

    /**
     * ({ ids?, video: { width, height, fps, kbps }, tall?: same, audio: { kbps, sampleRate, channels } }, win)
     * -> { started: [id], skipped: [{ id, name, reason }], rates }: a broadcast opened,
     * each chosen stream that has a key connecting. Without `ids`, the streams
     * that are on. It stays open with none going: nothing here refuses that.
     * With `trying`, the wide picture goes to a receiver on this computer and
     * nowhere else: no stream is read, no key is used.
     */
    start: async ({ ids, video = {}, tall = null, audio = {}, trying = false } = {}, win) => {
      if (broadcast?.running || opening) throw new Error('Already live.');
      if (trying) {
        opening = true;
        try {
          const at = await openReceiver();
          // The window went while it opened.
          if (win?.isDestroyed?.()) { await at.close(); return { started: [], skipped: [] }; }
          trial = at;
        } finally { opening = false; }
        openFor(win, { video, tall: null, audio });
        broadcast.add({ id: TRIAL, name: TRIAL, url: trial.url, key: trial.key, shape: 'wide' });
        return { started: [TRIAL], skipped: [] };
      }
      const all = read();
      const wanted = new Set(ids || []);
      const chosen = ids ? all.filter((d) => wanted.has(d.id)) : all.filter((d) => d.on);
      // Each stream takes its own copy of the picture up the line.
      const rates = chosen.filter((d) => secrets.get(keyName(d.id))).map((d) => Math.min(...[tall && shapeName(d.shape) === 'tall' ? tall.kbps : video.kbps, PLATFORMS[d.platform]?.maxKbps].filter(Boolean)));
      openFor(win, { video, tall, audio, startAt: startShare(settings.get(UPLOAD_KEY, null), rates, { audioKbps: audio.kbps }) });
      const started = [];
      const skipped = [];
      for (const d of chosen) {
        const key = secrets.get(keyName(d.id));
        if (!key) { skipped.push({ id: d.id, name: d.name, reason: 'no stream key' }); note('not joined', { id: d.id, detail: 'no stream key' }); continue; }
        join(d, key);
        started.push(d.id);
      }
      return { started, skipped, rates: broadcast.rates() };
    },

    /**
     * ({ id, how? }) -> status: one stream joins the open broadcast. It may be
     * the first of its shape. `how` is what asked for it, for the note.
     */
    startOne: ({ id, how } = {}) => {
      if (!broadcast?.running) throw new Error('There is no broadcast open.');
      if (trial) throw new Error('This is a trial: nothing goes out until Go live is pressed.');
      const d = read().find((x) => x.id === id);
      const key = secrets.get(keyName(id));
      note('asked to join', { id, ...howFrom(how) });
      if (!d || !key) { note('not joined', { id, detail: d ? 'no stream key' : 'not in the list' }); throw new Error('That stream has no key yet.'); }
      join(d, key);
      return broadcast.status();
    },

    /** ({ id, how? }) -> status: one stream leaves; the broadcast and the others carry on. */
    stopOne: ({ id, how } = {}) => {
      if (!trial) broadcast?.remove(id, howFrom(how));
      return statusNow();
    },

    /**
     * One piece of the program: ({ kind: 'video' | 'audio', shape?, timestamp
     * (ms), data, key, config }). A configuration is kept for those who join later.
     * Or something to be written down: an encoder's error ({ kind: 'fault', of, shape?, message }), or the sounds
     * turned on or off ({ kind: 'sounds', turns }, @rutba/stream/sound-turns).
     */
    send: (piece) => {
      if (!broadcast?.running) return { live: 0 };
      if (piece?.kind === 'sounds') { noteSounds(piece.turns); return { live: 0 }; }
      if (piece?.kind !== 'fault') return broadcast.send(piece);
      note('encoder error', { of: piece.of === 'audio' ? 'audio' : 'video', shape: shapeName(piece.shape), detail: piece.message });
      return { live: 0 };
    },

    /** () -> { live, destinations: [{ id, name, shape, state, detail, refused, bytes, dropped, droppedSound, since, reconnects }], kbps, target, rates, sound?, trying? } */
    status: () => statusNow(),

    /** The YouTube streams' ids, and a stream's key, for live-viewers.js. Not in the contract: no window can ask for them. */
    youtubeIds: () => read().filter((d) => d.platform === 'youtube').map((d) => d.id),
    keyOf: (id) => secrets.get(keyName(id)) || null,

    /**
     * The stream keys kept, for the AI tools to take out of anything they
     * answer (mcp/live-tools.js). Not in the contract: no window can ask for it.
     */
    keys: () => read().map((d) => secrets.get(keyName(d.id))).filter(Boolean),

    /** () -> status: every stream closed, nothing tried again. After a trial, with `tried`: { seen, dropped, droppedSound }, what reached the receiver. */
    stop: async () => (trial ? endTrial() : broadcast ? closeBroadcast('ended') : empty()),
  };
}
