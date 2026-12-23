// Live Broadcast in the AI tools (live_*; owner, 2026-12-22: "the mcp should
// add live and other apps as well if possible"). Reading says whether Live is
// open and on air, its scenes, sources and sound, and where it streams.
// Preparing, only while it is not on air, makes, renames and orders scenes,
// adds a source and ticks the streams. There is no tool that goes live, ends a
// broadcast or changes what an audience sees: those stay a person's press.
//
// The scenes, sources and sound are the Live window's, asked through
// live-remote.js; the saved streams and their state are Live's service's. A
// stream's key and its server address are never read into an answer, and
// every word that goes out, an error's too, is scrubbed of addresses and of
// the keys kept, so that neither reaches an AI app or the log by way of a
// name somebody typed or a window's title.

const ADDRESS = /\b[a-z][a-z0-9+.-]{1,20}:\/\/[^\s"'<>]+/gi;
// The same without its rtmp:// or https://: a name and password before a host, or a secret in a query.
const SIGNED_IN = /[^\s:@/"']+:[^\s@/"']+@[^\s"'<>]+/g;
const SECRET_PART = /([?&](?:key|streamkey|stream_key|token|access_token|secret|password|pass|pwd|auth|sig|signature)=)[^&\s"'<>]+/gi;

/** `text` with every address, and every one of `keys`, taken out. */
export function scrub(text, keys = []) {
  let out = String(text ?? '');
  for (const key of keys) {
    const k = String(key || '').trim();
    if (k.length >= 4) out = out.split(k).join('(hidden)');
  }
  return out.replace(ADDRESS, '(an address)').replace(SIGNED_IN, '(an address)').replace(SECRET_PART, '$1(hidden)');
}

const object = (properties, required = []) => ({ type: 'object', properties, ...(required.length ? { required } : {}), additionalProperties: false });
const words = (description) => ({ type: 'string', description });

export const LIVE_TOOL_LIST = [
  {
    name: 'live_state',
    description: 'Live Broadcast as it is now: whether it is open and on air; while it is open, its scenes (the one on air marked), the sources in the frame and the sounds with their levels; and the saved streams by name, which are ticked, their state, pictures dropped and speed. Live Broadcast keeps no title or description for a broadcast: those are set on the platform.',
    inputSchema: object({}),
  },
  {
    name: 'live_sources',
    description: 'The windows, screens, cameras and microphones that can be added to Live Broadcast and are not in it yet, each with its id. Live Broadcast has to be open.',
    inputSchema: object({}),
  },
  {
    name: 'live_make_scene',
    description: 'Keep what the frame shows now as a new scene. Only while not on air.',
    inputSchema: object({ name: words('The new scene\'s name.') }, ['name']),
  },
  {
    name: 'live_rename_scene',
    description: 'Give a scene another name. Only while not on air.',
    inputSchema: object({ scene: words('The scene: its name, or its number as live_state lists it.'), name: words('Its new name.') }, ['scene', 'name']),
  },
  {
    name: 'live_order_scene',
    description: 'Move a scene to another place in the order. Only while not on air.',
    inputSchema: object({ scene: words('The scene: its name, or its number as live_state lists it.'), position: { type: 'integer', minimum: 1, description: 'Its new number.' } }, ['scene', 'position']),
  },
  {
    name: 'live_add_source',
    description: 'Add a window, screen, camera or microphone to Live Broadcast, one that live_sources lists. Only while not on air.',
    inputSchema: object({ source: words('Its id, or its name, as live_sources lists it.') }, ['source']),
  },
  {
    name: 'live_choose_streams',
    description: 'Tick the saved streams the next broadcast goes to: those named are ticked, every other one is not. Only while not on air, and it starts nothing: going live stays a person\'s press.',
    inputSchema: object({ streams: { type: 'array', items: { type: 'string' }, description: 'The streams by name, as live_state lists them, or by id where two share a name (the refusal gives the ids). An empty list ticks none.' } }, ['streams']),
  },
];

/** The ones that change something: they need Read and prepare. */
export const LIVE_CHANGES = new Set(['live_make_scene', 'live_rename_scene', 'live_order_scene', 'live_add_source', 'live_choose_streams']);

const NAME = 'Live Broadcast';
const NOT_OPEN = 'Live Broadcast is not open. Open it, and ask again.';
const ON_AIR = 'Live Broadcast is on air, so the AI tools only read it. Nothing was changed.';
const TRYING = 'Live Broadcast is being tried on this computer, so the AI tools only read it. Nothing was changed.';
const PHASE = { off: 'no', counting: 'about to: it is counting down to going live', starting: 'starting', live: 'yes', ending: 'ending', trying: 'no: it is being tried on this computer, and nobody can see it' };

const refusal = (message, step) => Object.assign(new Error(message), { refusal: true, log: { kind: 'live', name: NAME, step } });
const text = (value) => ({ content: [{ type: 'text', text: value }] });

/**
 * @param {object} o
 * @param {{ service: object, remote: object }|null} o.live  Live's service (destinations,
 * status, keys) and the Live window (live-remote.js); null where there is no Live Broadcast
 * @param {(want: 'read'|'prepare') => object} o.need  the thing as it may be used, or a refusal thrown
 */
export function createLiveTools({ live, need }) {
  const keys = () => {
    try { return live?.service.keys?.() || []; } catch { return []; }
  };
  const clean = (value) => scrub(value, keys());

  /** A name the AI app sends: one line of words, never an address or a key. */
  function given(value, what) {
    const s = String(value ?? '').replace(/\s+/g, ' ').trim();
    if (!s) throw refusal(`${what} is needed.`, 'prepare');
    if (s.length > 60) throw refusal(`${what} is at most 60 characters.`, 'prepare');
    if (clean(s) !== s) throw refusal(`${what} holds words, not an address or a key. Nothing was changed.`, 'prepare');
    return s;
  }

  // Only these of a saved stream are ever read: not its address, its key or the end of its key.
  const streams = () => (live.service.destinations() || []).map((d) => ({ id: d.id, name: String(d.name || ''), platform: String(d.platform || ''), shape: d.shape === 'tall' ? 'tall' : 'wide', on: Boolean(d.on), hasKey: Boolean(d.hasKey) }));

  /** A change: refused while on air, and with Live not open; the window refuses again for itself. */
  async function change(op, args) {
    const now = live.service.status();
    if (now?.live) throw refusal(now.trying ? TRYING : ON_AIR, 'prepare');
    const done = await live.remote.ask(op, args);
    if (!done) throw refusal(NOT_OPEN, 'prepare');
    return done;
  }

  async function state() {
    const saved = streams();
    const status = live.service.status() || {};
    const view = await live.remote.ask('state');
    const going = new Map((status.destinations || []).map((d) => [d.id, d]));
    const ticked = view?.ticked ? new Set(view.ticked) : null;
    const phase = view?.phase && view.phase !== 'off' ? view.phase : status.trying ? 'trying' : status.live ? 'live' : 'off';
    const lines = [`Live Broadcast\t${view ? 'open' : 'not open'}`, `on air\t${PHASE[phase] || 'no'}`];
    if (view) {
      lines.push('', 'scenes (number, name; * is the one on)');
      view.scenes.forEach((s, i) => lines.push(`${i + 1}\t${clean(s.name)}${s.current ? '\t*' : ''}${s.fixed ? '\t(Office\'s own: not renamed or moved)' : ''}`));
      lines.push('', 'sources (kind, name)');
      for (const s of view.sources) lines.push(`${s.kind}\t${clean(s.name)}\t${s.shown ? 'in the frame' : 'hidden'}${s.stopped ? ', stopped' : ''}`);
      if (!view.sources.length) lines.push('none');
      lines.push('', 'sounds (name, level out of 100)');
      for (const s of view.sounds) lines.push(`${clean(s.name)}\t${s.muted ? 'muted' : s.stopped ? 'stopped' : Math.round(Number(s.level) || 0)}`);
      if (!view.sounds.length) lines.push('none');
    } else {
      lines.push('Its scenes, sources and sound are read while it is open.');
    }
    lines.push('', 'streams (name, platform, picture, ticked)');
    for (const d of saved) {
      const now = going.get(d.id);
      const parts = [clean(d.name), clean(d.platform), d.shape, (ticked ? ticked.has(d.id) : d.on) ? 'ticked' : 'not ticked'];
      // A publisher's own words for what went wrong may carry the server's address: only the state is said.
      if (now) parts.push(now.refused ? 'refused by the platform' : String(now.state || ''), `${Number(now.dropped) || 0} pictures dropped`);
      else if (!d.hasKey) parts.push('no stream key yet');
      lines.push(parts.join('\t'));
    }
    if (!saved.length) lines.push('none saved');
    if (status.live && !status.trying) {
      lines.push('');
      // A speed for each picture that is going somewhere, not for one with no stream of its shape.
      const out = new Set((status.destinations || []).map((d) => (d.shape === 'tall' ? 'tall' : 'wide')));
      for (const [shape, r] of Object.entries(status.rates || {}).filter(([shape]) => out.has(shape))) lines.push(`speed, ${shape === 'tall' ? 'tall' : 'wide'}\t${Math.round(Number(r?.kbps) || 0)} of ${Math.round(Number(r?.target) || 0)} kbps`);
      if (view) lines.push(`pictures dropped before sending\t${Number(view.dropped) || 0}`);
    }
    return lines.join('\n');
  }

  const handlers = {
    live_state: async () => state(),

    live_sources: async () => {
      const list = await live.remote.ask('sources');
      if (!list) throw refusal(NOT_OPEN, 'read');
      if (!list.length) return 'Every window, screen, camera and microphone there is to add is in Live Broadcast already.';
      return ['id\tkind\tname', ...list.map((s) => `${clean(s.id)}\t${s.kind}\t${clean(s.name)}`)].join('\n');
    },

    live_make_scene: async (args) => {
      const done = await change('makeScene', { name: given(args.name, 'The scene\'s name') });
      return `Made the scene "${clean(done.name)}", number ${done.number}, from what the frame shows.`;
    },

    live_rename_scene: async (args) => {
      const done = await change('renameScene', { scene: given(args.scene, 'The scene'), name: given(args.name, 'The new name') });
      return `The scene "${clean(done.was)}" is now "${clean(done.name)}".`;
    },

    live_order_scene: async (args) => {
      const position = Math.trunc(Number(args.position));
      if (!(position >= 1)) throw refusal('The new number is 1 or more.', 'prepare');
      const done = await change('moveScene', { scene: given(args.scene, 'The scene'), position });
      return `The scenes are now: ${done.scenes.map((n, i) => `${i + 1} ${clean(n)}`).join(', ')}.`;
    },

    live_add_source: async (args) => {
      // An id or a name as listed, so not held to a name's length.
      const source = String(args.source ?? '').trim();
      if (!source) throw refusal('The source is needed.', 'prepare');
      const done = await change('addSource', { source });
      return `Added the ${done.kind} "${clean(done.name)}" to Live Broadcast.`;
    },

    live_choose_streams: async (args) => {
      if (!Array.isArray(args.streams)) throw refusal('A list of streams is needed.', 'prepare');
      const saved = streams();
      const ids = [];
      for (const asked of args.streams) {
        const want = String(asked ?? '').trim();
        const byId = saved.filter((d) => d.id === want);
        const found = byId.length ? byId : saved.filter((d) => clean(d.name).toLowerCase() === want.toLowerCase());
        if (!found.length) throw refusal(`There is no saved stream of that name. The saved ones are: ${saved.map((d) => clean(d.name)).join(', ') || 'none'}. Nothing was changed.`, 'prepare');
        // A name two streams share would tick both, one of them perhaps not meant.
        if (found.length > 1) throw refusal(`More than one saved stream is called "${clean(found[0].name)}". Give the id of the one meant: ${found.map((d) => `${d.id} (${clean(d.platform)}, ${d.shape})`).join(', ')}. Nothing was changed.`, 'prepare');
        const [d] = found;
        if (!d.hasKey) throw refusal(`"${clean(d.name)}" has no stream key yet, so it cannot be ticked: the key is added in Live Broadcast. Nothing was changed.`, 'prepare');
        if (!ids.includes(d.id)) ids.push(d.id);
      }
      await change('chooseStreams', { ids });
      const named = saved.filter((d) => ids.includes(d.id)).map((d) => clean(d.name));
      return named.length ? `Ticked for the next broadcast: ${named.join(', ')}. Nothing has gone live.` : 'No stream is ticked for the next broadcast.';
    },
  };

  return {
    handlers: Object.fromEntries(Object.entries(handlers).map(([name, run]) => [name, async (args) => {
      const step = LIVE_CHANGES.has(name) ? 'prepare' : 'read';
      const thing = need(step);
      try {
        return { result: text(await run(args)), log: thing, step };
      } catch (err) {
        // An error from the service or the window is scrubbed like any answer.
        throw Object.assign(new Error(clean(err?.message || err)), { refusal: Boolean(err?.refusal), log: err?.log || { kind: 'live', name: NAME, step } });
      }
    }])),
  };
}
