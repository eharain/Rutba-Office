// Viewers and comments (B133), against a stand-in for YouTube: nothing here leaves this computer.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createLiveViewers } from '../apps/desktop/main/live-viewers.js';

const KEY = 'aaaa-bbbb-cccc-dddd';
const settle = async () => { for (let i = 0; i < 40; i += 1) await Promise.resolve(); };

/** A YouTube of one channel, a clock moved by hand, and what was asked. */
function stand({ email = 'shop@example.com', answers = {}, streams = { yt: KEY }, configured = true } = {}) {
  let at = 1_000_000;
  let timers = [];
  const settings = new Map(email ? [['live.youtube.account', { email }]] : []);
  const asked = [];
  const said = [];
  const oauthCalls = [];
  const items = (list, more = {}) => ({ status: 200, body: { items: list, ...more } });
  const yt = {
    liveBroadcasts: () => items([
      { id: 'other-video', snippet: { liveChatId: 'other-chat' }, contentDetails: { boundStreamId: 'S1' } },
      { id: 'video', snippet: { liveChatId: 'chat' }, contentDetails: { boundStreamId: 'S2' } },
    ]),
    liveStreams: () => items([
      { id: 'S1', cdn: { ingestionInfo: { streamName: 'zzzz-zzzz' } } },
      { id: 'S2', cdn: { ingestionInfo: { streamName: KEY } } },
    ]),
    videos: () => items([{ id: 'video', liveStreamingDetails: { concurrentViewers: '41' } }]),
    'liveChat/messages': () => items([], { nextPageToken: 'p1', pollingIntervalMillis: 3000 }),
    ...answers,
  };
  const oauth = {
    provider: () => ({ id: 'youtube', configured }),
    accessToken: async (o) => { oauthCalls.push(['token', o]); return { accessToken: `t${oauthCalls.length}`, expiresIn: 3600 }; },
    signIn: async () => ({ email: 'new@example.com' }),
    signOut: (o) => { oauthCalls.push(['out', o]); return true; },
  };
  const watch = createLiveViewers({
    stores: { settings: { get: (k, f) => settings.get(k) ?? f, set: (k, v) => settings.set(k, v) } },
    oauth, streams: () => Object.keys(streams), keyOf: (id) => streams[id],
    onComments: (now) => said.push(now),
    now: () => at,
    later: (fn, ms) => { const t = { fn, at: at + ms }; timers.push(t); return t; },
    never: (t) => { timers = timers.filter((x) => x !== t); },
    fetch: async (url, init) => {
      const u = new URL(url);
      const what = u.pathname.replace('/youtube/v3/', '');
      asked.push({ what, at, params: Object.fromEntries(u.searchParams), url: String(url), auth: init.headers.Authorization });
      const { status, body } = yt[what](asked.at(-1));
      return { ok: status === 200, status, json: async () => body };
    },
  });
  return {
    watch, yt, asked, said, settings, oauthCalls, oauth,
    timers: () => timers.length,
    count: (what) => asked.filter((a) => a.what === what).length,
    async pass(ms) {
      const end = at + ms;
      await settle();
      for (;;) {
        const next = timers.filter((t) => t.at <= end).sort((a, b) => a.at - b.at)[0];
        if (!next) break;
        timers = timers.filter((t) => t !== next);
        at = next.at;
        next.fn();
        await settle();
      }
      at = end;
    },
  };
}
const status = (over = {}, ...more) => ({ live: true, destinations: [{ id: 'yt', state: 'live', ...over }, ...more] });
const refused = (code, reason) => ({ status: code, body: { error: { message: reason, errors: [{ reason }] } } });
const line = (id, text, more = {}, who = {}) => ({ id, snippet: { type: 'textMessageEvent', displayMessage: text, authorChannelId: `c-${id}`, publishedAt: '2026-12-25T10:00:00Z', ...more }, authorDetails: { displayName: `N ${id}`, ...who } });

test('a live stream finds its own broadcast by its key, and the number comes by itself', async () => {
  const s = stand();
  s.watch.status(status());
  await s.pass(0);
  const seen = s.watch.withViewers(status({}, { id: 'fb', state: 'live' }));
  assert.equal(seen.destinations[0].viewers, 41);
  assert.ok(!('viewers' in seen.destinations[1]), 'a stream elsewhere is given no number');
  assert.equal(s.asked.find((a) => a.what === 'videos').params.id, 'video', 'the broadcast that key feeds, not the first one listed');
  s.yt.videos = () => ({ status: 200, body: { items: [{ id: 'video', liveStreamingDetails: { concurrentViewers: '57' } }] } });
  await s.pass(30_000);
  assert.equal(s.watch.withViewers(status()).destinations[0].viewers, 57);
  assert.ok(s.asked.every((a) => !a.url.includes(KEY)), 'the key is never sent');
});

test('a key that is not this account\'s gets no number, and a hidden number is not a nought', async () => {
  const other = stand({ streams: { yt: 'some-other-key' } });
  other.watch.status(status());
  await other.pass(300_000);
  assert.equal(other.count('videos'), 0);
  assert.ok(!('viewers' in other.watch.withViewers(status()).destinations[0]));
  assert.ok(other.count('liveBroadcasts') <= 13, `asked ${other.count('liveBroadcasts')} times in five minutes`);

  const hidden = stand({ answers: { videos: () => ({ status: 200, body: { items: [{ id: 'video', liveStreamingDetails: {} }] } }) } });
  hidden.watch.status(status());
  await hidden.pass(0);
  assert.ok(!('viewers' in hidden.watch.withViewers(status()).destinations[0]));
});

test('nothing is asked in a trial, signed out, in a build without a client, or before a stream is live', async () => {
  for (const [name, s, now] of [
    ['a trial', stand(), { ...status(), trying: true }],
    ['signed out', stand({ email: null }), status()],
    ['no client', stand({ configured: false }), status()],
    ['still connecting', stand(), status({ state: 'waiting' })],
    ['not live', stand(), { ...status(), live: false }],
    ['another platform', stand({ streams: {} }), status()],
  ]) {
    s.watch.status(now);
    await s.pass(120_000);
    assert.equal(s.asked.length, 0, name);
    assert.equal(s.oauthCalls.length, 0, name);
  }
});

test('comments come in order, once each, no sooner than YouTube says, and go when they are taken down', async () => {
  const pages = [
    { items: [line('1', 'How much?'), line('2', 'Blue one', {}, { isChatOwner: true })], nextPageToken: 'p1', pollingIntervalMillis: 2000 },
    { items: [line('2', 'Blue one'), line('3', 'Bad words'), line('4', 'For you', { superChatDetails: { amountDisplayString: '£5.00' } })], nextPageToken: 'p2', pollingIntervalMillis: 25_000 },
    { items: [{ id: 'x', snippet: { type: 'messageDeletedEvent', messageDeletedDetails: { deletedMessageId: '1' } } }, { id: 'y', snippet: { type: 'userBannedEvent', userBannedDetails: { bannedUserDetails: { channelId: 'c-3' } } } }], nextPageToken: 'p3' },
  ];
  let n = 0;
  const s = stand({ answers: { 'liveChat/messages': () => ({ status: 200, body: pages[Math.min(n++, 2)] }) } });
  s.watch.status(status());
  await s.pass(0);
  assert.deepEqual(s.watch.comments().comments.map((c) => c.text), ['How much?', 'Blue one']);
  assert.equal(s.watch.comments().comments[1].who, 'owner');
  await s.pass(9_000);
  assert.equal(n, 1, 'never sooner than ten seconds');
  await s.pass(1_000);
  assert.deepEqual(s.watch.comments().comments.map((c) => c.id), ['1', '2', '3', '4']);
  assert.equal(s.watch.comments().comments[3].paid, '£5.00');
  await s.pass(24_000);
  assert.equal(n, 2, 'nor sooner than YouTube asked for');
  await s.pass(1_000);
  assert.deepEqual(s.watch.comments().comments.map((c) => c.id), ['2', '4']);
  assert.deepEqual(s.asked.filter((a) => a.what === 'liveChat/messages').map((a) => a.params.pageToken), [undefined, 'p1', 'p2']);
  assert.ok(s.watch.comments().comments.every((c) => !('author' in c)), 'a window is not told whose channel it is');
});

test('comments turned off there leave the number coming', async () => {
  const s = stand({ answers: { 'liveChat/messages': () => refused(403, 'liveChatDisabled') } });
  s.watch.status(status());
  await s.pass(120_000);
  assert.equal(s.count('liveChat/messages'), 1);
  assert.ok(s.count('videos') >= 4);
});

test('the day\'s allowance used up: it rests an hour, says so, and comes back by itself', async () => {
  const s = stand({ answers: { videos: () => refused(403, 'quotaExceeded') } });
  s.watch.status(status());
  await s.pass(0);
  assert.equal(s.watch.comments().state, 'resting');
  const n = s.asked.length;
  await s.pass(59 * 60_000);
  assert.equal(s.asked.length, n, 'nothing is asked while it rests');
  s.yt.videos = () => ({ status: 200, body: { items: [{ id: 'video', liveStreamingDetails: { concurrentViewers: '9' } }] } });
  await s.pass(61_000);
  assert.equal(s.watch.comments().state, 'reading');
  assert.equal(s.watch.withViewers(status()).destinations[0].viewers, 9);
});

test('a token that no longer serves is renewed once; a sign-in that no longer holds is said and not tried again', async () => {
  let n = 0;
  const once = stand();
  const good = once.yt.liveBroadcasts;
  once.yt.liveBroadcasts = () => (n++ ? good() : refused(401, 'authError'));
  once.watch.status(status());
  await once.pass(0);
  assert.equal(once.watch.withViewers(status()).destinations[0].viewers, 41);
  assert.equal(once.oauthCalls.length, 2);

  const gone = stand();
  gone.oauth.accessToken = async () => { throw Object.assign(new Error('Bad Request'), { code: 'invalid_grant' }); };
  gone.watch.status(status());
  await gone.pass(3 * 60 * 60_000);
  assert.equal(gone.watch.account().again, true);
  assert.equal(gone.watch.comments().state, 'signin');
  assert.equal(gone.timers(), 0);
});

test('out of reach, it waits longer each time and picks up again', async () => {
  const s = stand({ answers: { liveBroadcasts: () => { throw new TypeError('fetch failed'); } } });
  s.watch.status(status());
  await s.pass(30 * 60_000);
  assert.ok(s.asked.length >= 5 && s.asked.length <= 9, `asked ${s.asked.length} times in half an hour`);
});

test('it ends with the broadcast: nothing more is asked and the comments are gone', async () => {
  const s = stand({ answers: { 'liveChat/messages': () => ({ status: 200, body: { items: [line('1', 'Hello')], nextPageToken: 'p' } }) } });
  s.watch.status(status());
  await s.pass(0);
  assert.equal(s.watch.comments().comments.length, 1);
  // A line that drops for a moment is still the same broadcast.
  s.watch.status(status({ state: 'retrying' }));
  assert.equal(s.watch.comments().comments.length, 1);
  s.watch.status({ ...status({ state: 'ended' }), live: false });
  const n = s.asked.length;
  await s.pass(600_000);
  assert.equal(s.asked.length, n);
  assert.equal(s.timers(), 0);
  assert.deepEqual(s.said.at(-1), { comments: [], state: 'off' });
  assert.ok(![...s.settings.values()].some((v) => JSON.stringify(v).includes('Hello')), 'no comment is kept');
});

test('an answer that comes after the end changes nothing', async () => {
  const s = stand();
  s.watch.status(status());
  s.watch.stop();
  await s.pass(60_000);
  assert.deepEqual(s.watch.comments(), { comments: [], state: 'off' });
  assert.ok(!('viewers' in s.watch.withViewers(status()).destinations[0]));
});

test('signing in during a broadcast starts the reading; signing out ends it and withdraws the permission', async () => {
  const s = stand({ email: null });
  s.watch.status(status());
  await s.pass(0);
  assert.equal(s.asked.length, 0);
  assert.equal((await s.watch.signIn()).email, 'new@example.com');
  await s.pass(0);
  assert.equal(s.watch.withViewers(status()).destinations[0].viewers, 41);
  assert.deepEqual(s.watch.signOut(), { offered: true, email: null, again: false });
  assert.deepEqual(s.oauthCalls.at(-1), ['out', { email: 'new@example.com', provider: 'youtube' }]);
  const n = s.asked.length;
  await s.pass(60_000);
  assert.equal(s.asked.length, n);
});
