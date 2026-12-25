// How many are watching, and what they write, while a broadcast is on (B133).
//
// A stream key says nothing back, so the platform is asked for it with the
// person's own sign-in, which may read and nothing else. YouTube first: it is
// the one whose own documents let a program on a person's computer do this.
//
// Nobody presses anything. When a stream to YouTube is live and the person has
// signed in once, the broadcast it feeds is found by its stream name, which is
// the key YouTube gave; the key itself is compared here and never sent. Then the
// number is asked for every half minute, and the comments no sooner than YouTube
// says to. It all ends with the broadcast.
//
// YouTube allows this program so much asking in a day, all its users together.
// Once that is used up it answers so, and it is asked again an hour later.
//
// The comments are other people's words. They are kept in memory while the
// broadcast is on, and written nowhere: not in the settings, not in the live log.

import { setTimeout as setTimer, clearTimeout as clearTimer } from 'node:timers';
import { createLiveService } from './live.js';

const API = 'https://www.googleapis.com/youtube/v3/';
const ACCOUNT_KEY = 'live.youtube.account';

const FIND_MS = 15_000; //        a broadcast appears a little after its pictures do
const FIND_LATER_MS = 60_000; //  after two minutes of not finding it
const VIEWERS_MS = 30_000;
const COMMENTS_MS = 10_000; //    or later, when YouTube says so
const FAULT_MS = 30_000; //      twice as long after each one in a row, to ten minutes
const FAULT_MOST_MS = 600_000;
const REST_MS = 60 * 60_000;
const REQUEST_MS = 15_000;
const KEEP = 200;

const ALLOWANCE = new Set(['quotaExceeded', 'dailyLimitExceeded']);
// Google's word for a sign-in that no longer holds, or that was given without the right to read.
const SIGN_IN = new Set(['signedOut', 'insufficientPermissions']);
const NO_COMMENTS = new Set(['liveChatDisabled', 'liveChatEnded', 'liveChatNotFound']);

/** One of YouTube's messages as a comment, or null for what is not one. */
export function commentFrom(item, stream) {
  const { id, snippet: s, authorDetails: a } = item || {};
  const text = String(s?.displayMessage || '').trim();
  if (!id || !text) return null;
  return {
    id, stream, platform: 'youtube', text: text.slice(0, 1000), at: s.publishedAt || null,
    name: String(a?.displayName || '').slice(0, 100), author: s.authorChannelId || a?.channelId || null,
    who: a?.isChatOwner ? 'owner' : a?.isChatModerator ? 'moderator' : a?.isChatSponsor ? 'member' : null,
    paid: s.superChatDetails?.amountDisplayString || s.superStickerDetails?.amountDisplayString || null,
  };
}

/**
 * @param {object} o
 * @param {{ settings, secrets }} o.stores
 * @param {object} o.oauth  the core's sign-in service
 * @param {() => string[]} o.streams  the ids of the YouTube streams set up
 * @param {(id: string) => string|null} o.keyOf  a stream's key, asked for only to find its broadcast
 * @param {(live: { comments: object[], state: string }) => void} [o.onComments]
 * @param {() => void} [o.onViewers]  a number changed
 * The rest is for the checks.
 */
export function createLiveViewers({ stores, oauth, streams, keyOf, onComments = () => {}, onViewers = () => {}, fetch: get = (...a) => globalThis.fetch(...a), now = Date.now, later = setTimer, never = clearTimer }) {
  const { settings } = stores;
  const account = () => settings.get(ACCOUNT_KEY, null);
  const offered = () => Boolean(oauth?.provider({ id: 'youtube' })?.configured);

  // One broadcast's worth. A new object for each, so an answer that comes late finds its own is over.
  let run = null;
  let token = null;

  const said = () => ({ comments: run ? run.comments.map(({ author, ...c }) => c) : [], state: run ? run.state : 'off' });
  const tell = () => onComments(said());
  const say = (state) => { if (run && run.state !== state) { run.state = state; tell(); } };

  async function accessToken() {
    if (token && token.until > now()) return token.value;
    const got = await oauth.accessToken({ email: account().email, provider: 'youtube' });
    token = { value: got.accessToken, until: now() + (got.expiresIn - 60) * 1000 };
    return token.value;
  }

  async function ask(what, params) {
    for (let again = false; ; again = true) {
      let value;
      try { value = await accessToken(); } catch (err) {
        // Refused, or only out of reach: a refusal has Google's code for it, whatever its words.
        throw Object.assign(err, { reason: err.code === 'invalid_grant' || /signed in|sign in/i.test(err.message) ? 'signedOut' : 'unreachable' });
      }
      const res = await get(`${API}${what}?${new URLSearchParams(params)}`, { headers: { Authorization: `Bearer ${value}` }, signal: AbortSignal.timeout(REQUEST_MS) });
      const body = await res.json().catch(() => ({}));
      if (res.ok) return body;
      if (res.status === 401 && !again) { token = null; continue; }
      const reason = res.status === 401 ? 'signedOut' : body.error?.errors?.[0]?.reason || `http ${res.status}`;
      throw Object.assign(new Error(body.error?.message || reason), { reason });
    }
  }

  /** `work` now and then again after what it answers, in ms, until it answers null or the run is over. */
  function keepOn(mine, work) {
    let faults = 0;
    let timer = null;
    const go = async () => {
      mine.timers.delete(timer);
      let wait;
      try { wait = await work(); faults = 0; } catch (err) {
        if (run !== mine) return;
        if (SIGN_IN.has(err.reason)) { rest(mine, 'signin'); return; }
        if (ALLOWANCE.has(err.reason)) { rest(mine, 'resting', REST_MS); return; }
        wait = Math.min(FAULT_MOST_MS, FAULT_MS * 2 ** faults);
        faults += 1;
      }
      if (run === mine && !mine.resting && wait != null) mine.timers.add(timer = later(go, wait));
    };
    go();
  }

  /** Nothing more is asked; after `ms`, where there is one, it all starts again. */
  function rest(mine, state, ms = null) {
    if (mine.resting) return;
    mine.resting = true;
    for (const t of mine.timers) never(t);
    mine.timers.clear();
    mine.found.clear();
    onViewers();
    say(state);
    if (ms) mine.timers.add(later(() => { if (run === mine) { mine.resting = false; begin(mine); } }, ms));
  }

  /** Which broadcast each stream feeds, by the name YouTube gave the stream. */
  async function find(mine) {
    const missing = streams().filter((id) => mine.ids.has(id) && !mine.found.has(id));
    if (!missing.length) return VIEWERS_MS;
    const { items: on = [] } = await ask('liveBroadcasts', { part: 'id,snippet,contentDetails', broadcastStatus: 'active', maxResults: 50 });
    const bound = [...new Set(on.map((b) => b.contentDetails?.boundStreamId).filter(Boolean))];
    if (bound.length && run === mine && !mine.resting) {
      const { items = [] } = await ask('liveStreams', { part: 'id,cdn', id: bound.join(',') });
      if (run !== mine || mine.resting) return null;
      const names = new Map(items.map((s) => [s.id, s.cdn?.ingestionInfo?.streamName]));
      for (const id of missing) {
        const key = mine.ids.has(id) && keyOf(id);
        const b = key && on.find((x) => names.get(x.contentDetails?.boundStreamId) === key);
        if (!b) continue;
        const at = { video: b.id, viewers: null };
        mine.found.set(id, at);
        say('reading');
        if (b.snippet?.liveChatId) keepOn(mine, () => read(mine, id, at, b.snippet.liveChatId));
        countNow(mine);
      }
    }
    return now() - mine.since < 120_000 ? FIND_MS : FIND_LATER_MS;
  }

  function countNow(mine) {
    if (mine.counting) return;
    mine.counting = true;
    keepOn(mine, () => count(mine));
  }

  async function count(mine) {
    if (!mine.found.size) { mine.counting = false; return null; }
    const { items = [] } = await ask('videos', { part: 'liveStreamingDetails', id: [...mine.found.values()].map((f) => f.video).join(',') });
    if (run !== mine) return null;
    for (const [id, f] of mine.found) {
      const live = items.find((v) => v.id === f.video)?.liveStreamingDetails;
      // Ended there while it still goes out from here: another may have begun with the same key.
      if (live?.actualEndTime) { mine.found.delete(id); continue; }
      // Left out when the channel hides it, and then there is no number, not a nought.
      f.viewers = live?.concurrentViewers == null ? null : Number(live.concurrentViewers);
    }
    onViewers();
    return VIEWERS_MS;
  }

  async function read(mine, stream, at, liveChatId) {
    if (mine.found.get(stream) !== at) return null;
    let got;
    try {
      got = await ask('liveChat/messages', { part: 'id,snippet,authorDetails', liveChatId, maxResults: 200, ...(at.page ? { pageToken: at.page } : {}) });
    } catch (err) {
      if (NO_COMMENTS.has(err.reason)) return null;
      throw err;
    }
    if (run !== mine || mine.found.get(stream) !== at) return null;
    at.page = got.nextPageToken || at.page;
    const before = mine.comments;
    let list = before;
    for (const item of got.items || []) {
      const s = item.snippet || {};
      if (s.type === 'tombstone') list = list.filter((c) => c.id !== item.id);
      else if (s.type === 'messageDeletedEvent') list = list.filter((c) => c.id !== s.messageDeletedDetails?.deletedMessageId);
      else if (s.type === 'userBannedEvent') list = list.filter((c) => !c.author || c.author !== s.userBannedDetails?.bannedUserDetails?.channelId);
      else {
        const c = commentFrom(item, stream);
        if (c && !list.some((x) => x.id === c.id)) list = [...list, c];
      }
    }
    if (list !== before) { mine.comments = list.slice(-KEEP); tell(); }
    if (got.offlineAt) return null;
    return Math.max(COMMENTS_MS, Number(got.pollingIntervalMillis) || 0);
  }

  function begin(mine) {
    mine.since = now();
    mine.counting = false;
    say('finding');
    keepOn(mine, () => find(mine));
  }

  function stop() {
    if (!run) return;
    const over = run;
    run = null;
    token = null;
    for (const t of over.timers) never(t);
    tell();
  }

  /** What is live now, by id; the reading starts, follows and stops with it. */
  function follow(ids) {
    if (!ids.length || !account() || !offered()) { stop(); return; }
    if (run) {
      for (const id of [...run.found.keys()]) if (!ids.includes(id)) run.found.delete(id);
      run.ids = new Set(ids);
      return;
    }
    run = { ids: new Set(ids), found: new Map(), comments: [], state: 'off', timers: new Set(), resting: false };
    begin(run);
  }

  let last = [];
  const shown = () => ({ offered: offered(), email: account()?.email || null, again: run?.state === 'signin' });
  return {
    stop: () => { last = []; stop(); },

    /** The broadcast's status, each time it changes: a trial goes nowhere, so nobody is asked about it. */
    status(status) {
      const known = status?.live && !status.trying ? new Set(streams()) : null;
      const live = known ? status.destinations.filter((d) => known.has(d.id) && !d.refused) : [];
      // A stream that drops and comes back is the same broadcast there.
      last = live.filter((d) => d.state === 'live' || run?.ids.has(d.id)).map((d) => d.id);
      follow(last);
    },

    /** The status with the number each stream was said to have; one that was not has none. */
    withViewers(status) {
      if (!run?.found.size || !status?.destinations) return status;
      return { ...status, destinations: status.destinations.map((d) => (run.found.get(d.id)?.viewers == null ? d : { ...d, viewers: run.found.get(d.id).viewers })) };
    },

    comments: said,

    account: shown,

    async signIn({ browser = null } = {}) {
      if (!offered()) throw new Error('This copy of Rutba Office cannot sign in to YouTube.');
      const got = await oauth.signIn({ provider: 'youtube', browser });
      const was = account();
      if (was?.email && was.email !== got.email) oauth.signOut({ email: was.email, provider: 'youtube' });
      settings.set(ACCOUNT_KEY, { email: got.email });
      const going = last;
      stop();
      last = going;
      follow(going);
      return shown();
    },

    signOut() {
      const was = account();
      stop();
      if (was) oauth.signOut({ email: was.email, provider: 'youtube' });
      settings.set(ACCOUNT_KEY, null);
      return shown();
    },
  };
}

/**
 * Live Broadcast's service (live.js) with the reader beside it: each status
 * goes to the reader first and to the window with the numbers in it, and the
 * comments go to the window that is live. `forLive` is what live.js takes.
 */
export function createWatchedLive({ stores, oauth, send, ...forLive }) {
  let window = null;
  let watch = null;
  const { youtubeIds, keyOf, ...live } = createLiveService({
    ...forLive,
    stores,
    send: (win, event, status) => {
      if (win !== window) {
        window = win;
        win.once?.('closed', () => { if (window === win) { window = null; watch.stop(); } });
      }
      watch.status(status);
      send(win, event, watch.withViewers(status));
    },
  });
  const tell = (event, what) => { if (window && !window.isDestroyed?.()) send(window, event, what); };
  watch = createLiveViewers({
    stores, oauth, streams: youtubeIds, keyOf,
    onComments: (now) => tell('live:comments', now),
    onViewers: () => tell('live:status', watch.withViewers(live.status())),
  });
  return {
    ...live,
    status: () => watch.withViewers(live.status()),
    watchAccount: watch.account,
    watchSignIn: watch.signIn,
    watchSignOut: watch.signOut,
    comments: watch.comments,
  };
}
