// The sign-in of the online version, against a small provider on this computer
// that can be told to lie.

import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { after, test } from 'node:test';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { openIdSignIn, ownAddress } from '@rutba/office-online/signin';
import { hashOf, openPeople } from '../packages/office-online/src/people.js';
import { openStore } from '../packages/office-online/src/store.js';
import { openIdProvider } from '../packages/office-online/src/oidc.js';
import { addressOf, trustedProxies } from '../packages/office-online/src/rate.js';
import { startProvider } from '../apps/online/verify/provider.js';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-signin-'));
const closing = [];
after(async () => {
  for (const close of closing.reverse()) await close();
  await removeTree(top);
});
let folders = 0;
const ORIGIN = 'https://office.test';
const HOME = '/office';
const PEOPLE = () => ({ anna: { name: 'Anna Bell', claims: { groups: ['staff', 'choir'] } }, ben: { name: 'Ben Carr', claims: { groups: ['guests'] } } });

/** A server with the sign-in and one page behind it, asked over HTTP as a proxy would, and a browser that keeps cookies. */
async function site({ provider = {}, clock = { ahead: 0 }, data = path.join(top, String(folders += 1)), ...more } = {}) {
  const p = provider.issuer ? provider : await startProvider({ people: PEOPLE(), redirects: [`${ORIGIN}/auth/callback`], ...provider });
  if (p !== provider) closing.push(p.close);
  const logged = [];
  const ended = [];
  const options = {
    origin: ORIGIN, home: HOME, data, providers: [{ name: 'Test account', issuer: p.issuer, client: p.client, ...more.with }],
    people: { who: 'anybody' }, now: () => Date.now() + clock.ahead, log: (line) => logged.push(String(line)), ...more,
  };
  const signIn = await openIdSignIn(options);
  signIn.onEnd((person) => { ended.push(person.subject); });
  const server = http.createServer(async (req, res) => {
    if (await signIn.handle(req, res)) return;
    const who = await signIn.identity.who({ req });
    if (!who) { res.writeHead(303, { location: await signIn.identity.signIn({ req }) }); return void res.end(); }
    res.end(JSON.stringify(who));
  });
  await new Promise((resolve) => { server.listen(0, '127.0.0.1', resolve); });
  let open = true;
  const close = async () => {
    if (!open) return;
    open = false;
    server.closeAllConnections();
    await new Promise((resolve) => { server.close(resolve); });
    await signIn.close();
  };
  closing.push(close);
  const base = `http://127.0.0.1:${server.address().port}`;

  const browser = () => {
    const jar = new Map();
    const b = {
      jar,
      async ask(address, { method = 'GET', headers = {} } = {}) {
        const res = await fetch(address.startsWith('/') ? base + address : address, { method, redirect: 'manual', headers: { cookie: [...jar].map(([k, v]) => `${k}=${v}`).join('; '), ...headers } });
        for (const line of res.headers.getSetCookie()) {
          const [, name, value] = /^([^=]+)=([^;]*)/.exec(line);
          if (/Max-Age=0/.test(line)) jar.delete(name); else jar.set(name, value);
        }
        return { status: res.status, to: res.headers.get('location'), headers: res.headers, text: await res.text() };
      },
      /** To the provider and back as far as the callback's address, which is not asked for yet. */
      async out(who, address = '/auth/sign-in') {
        const began = await b.ask(address);
        assert.equal(began.status, 303, began.text);
        const there = await fetch(`${began.to}&who=${who}`, { redirect: 'manual' });
        assert.equal(there.status, 303);
        return there.headers.get('location').replace(ORIGIN, '');
      },
      async in(who, address) { return b.ask(await b.out(who, address)); },
      who: async () => { const r = await b.ask(`${HOME}/`); return r.status === 200 ? JSON.parse(r.text).name : null; },
    };
    return b;
  };
  return { p, signIn, browser, logged, ended, clock, data, base, options, close };
}

test('a person signs in, comes back to where they were, and is told by issuer and subject', async () => {
  const s = await site();
  const b = s.browser();
  const sent = await b.ask(`${HOME}/edit?id=abc`);
  assert.equal(sent.status, 303);
  const back = await b.in('anna', sent.to);
  assert.equal(back.status, 303, back.text);
  assert.equal(back.to, `${HOME}/edit?id=abc`);
  const cookie = back.headers.getSetCookie()[0];
  assert.match(cookie, /^__Host-office-session=[\w-]{43}; Path=\/; HttpOnly; SameSite=Lax; Max-Age=604800; Secure$/);
  const who = JSON.parse((await b.ask(`${HOME}/`)).text);
  assert.equal(who.issuer, s.p.issuer);
  assert.equal(who.subject, 'anna');
  assert.equal(who.name, 'Anna Bell');
  assert.ok(who.until > Date.now());
  const value = b.jar.get('__Host-office-session');
  for (const file of fs.readdirSync(s.data)) assert.ok(!fs.readFileSync(path.join(s.data, file)).includes(value), `${file} holds the cookie`);
  for (const file of fs.readdirSync(s.data)) for (const token of s.p.refreshes.keys()) assert.ok(!fs.readFileSync(path.join(s.data, file)).includes(token), `${file} holds a token`);
});

const LIES = {
  'a signature by another key': (t, p) => { t.key = p.newKey('one').privateKey; },
  'no signature at all': (t) => { t.head.alg = 'none'; t.signature = ''; },
  'a shared secret in place of a key': (t) => { t.head.alg = 'HS256'; },
  'a changed body': (t) => { t.signature = Buffer.alloc(256, 1).toString('base64url'); },
  'another audience': (t) => { t.says.aud = 'somebody-else'; },
  'several audiences and no word on who asked': (t) => { t.says.aud = [t.says.aud, 'other']; },
  'another program that asked': (t) => { t.says.azp = 'other'; },
  'another issuer': (t) => { t.says.iss = 'https://evil.test'; },
  'an end in the past': (t) => { t.says.exp = Math.floor(Date.now() / 1000) - 120; },
  'no end': (t) => { delete t.says.exp; },
  'a start in the future': (t) => { t.says.iat += 600; },
  'another nonce': (t) => { t.says.nonce = 'x'; },
  'no nonce': (t) => { delete t.says.nonce; },
  'nobody in it': (t) => { delete t.says.sub; },
  'something that must be understood': (t) => { t.head.crit = ['b64']; },
  'not a token': (t) => { t.whole = 'a.b'; },
};
test('an ID token that is not whole and true signs nobody in', async (t) => {
  const s = await site();
  for (const [what, lie] of Object.entries(LIES)) {
    await t.test(what, async () => {
      const b = s.browser();
      s.p.forge = (token) => lie(token, s.p);
      const back = await b.in('anna');
      s.p.forge = null;
      assert.equal(back.status, 403, what);
      assert.ok(!b.jar.has('__Host-office-session'));
      assert.equal(await b.who(), null);
    });
  }
});

test('a key change at the provider is followed, and unknown keys do not make it ask without end', async () => {
  const s = await site();
  assert.equal((await s.browser().in('anna')).status, 303);
  assert.equal(s.p.keyAnswers, 1);
  s.p.rotate('two');
  // Within a minute of the last look the new key is not asked for: that is the price of not being used to flood a provider.
  assert.equal((await s.browser().in('anna')).status, 403);
  assert.equal(s.p.keyAnswers, 1);
  s.clock.ahead = 61 * 1000;
  s.p.extra = { exp: Math.floor(Date.now() / 1000) + 900 };
  assert.equal((await s.browser().in('anna')).status, 303);
  assert.equal(s.p.keyAnswers, 2);
});

test('a sign-in finishes once, in the browser that began it, and in time', async () => {
  const s = await site();
  const b = s.browser();
  const callback = await b.out('anna');
  const other = s.browser();
  await other.ask('/auth/sign-in');
  const stolen = await other.ask(callback);
  assert.equal(stolen.status, 400, 'another browser');
  assert.equal((await b.ask(callback)).status, 400, 'and that used it up');

  const good = await b.out('anna');
  assert.equal((await b.ask(good)).status, 303);
  const asked = s.p.tokenAnswers;
  assert.equal((await b.ask(good)).status, 400, 'the same answer twice');
  assert.equal(s.p.tokenAnswers, asked, 'and the provider is not asked');

  const madeUp = await b.out('anna');
  assert.equal((await b.ask(madeUp.replace(/state=[^&]+/, 'state=made-up'))).status, 400);
  assert.equal((await b.ask(madeUp.replace(/code=[^&]+/, 'code=made-up'))).status, 403, 'a code the provider never gave');

  const mixed = await b.out('anna');
  assert.equal((await b.ask(mixed.replace(/iss=[^&]+/, 'iss=https%3A%2F%2Fevil.test'))).status, 403, 'an answer from another provider');
  const silent = await b.out('anna');
  assert.equal((await b.ask(silent.replace(/&iss=[^&]+/, ''))).status, 403, 'an answer that hides which provider it is from');

  const late = await b.out('anna');
  s.clock.ahead = 11 * 60 * 1000;
  assert.equal((await b.ask(late)).status, 400, 'too late');
});

test('a session is new at sign-in, whatever cookie the browser had, and the old one is over', async () => {
  const s = await site();
  const b = s.browser();
  const planted = 'A'.repeat(43);
  b.jar.set('__Host-office-session', planted);
  await b.in('anna');
  assert.notEqual(b.jar.get('__Host-office-session'), planted);
  const thief = s.browser();
  thief.jar.set('__Host-office-session', planted);
  assert.equal(await thief.who(), null);

  const first = b.jar.get('__Host-office-session');
  await b.in('ben');
  assert.equal(await b.who(), 'Ben Carr');
  thief.jar.set('__Host-office-session', first);
  assert.equal(await thief.who(), null, 'the session before is over');
  assert.deepEqual(s.ended, ['anna']);
});

test('nobody is sent to another place after a sign-in', async () => {
  const at = { origin: ORIGIN, home: HOME };
  for (const bad of ['https://evil.test/', '//evil.test/', '/\\evil.test', '/office/\\..//evil.test', '\\\\evil.test', 'javascript:alert(1)', '/office/\u0000', '/office/\n/evil', '/auth/sign-in', '/office/../auth/sign-out', '/office/..//evil.test/', '', null, `/office/${'a'.repeat(3000)}`, '/elsewhere']) {
    assert.equal(ownAddress(bad, at), '/office/', JSON.stringify(bad));
  }
  assert.equal(ownAddress('/office/join/abc?x=1#y', at), '/office/join/abc?x=1');
  const s = await site();
  const back = await s.browser().in('anna', `/auth/sign-in?back=${encodeURIComponent('//evil.test/')}`);
  assert.equal(back.to, '/office/');
});

test('sign-out ends the session here, asks the provider for its own, and is not done by another site', async () => {
  const s = await site();
  const one = s.browser();
  const two = s.browser();
  await one.in('anna');
  await two.in('anna');
  for (const headers of [{}, { 'x-office-request': '1', origin: 'https://evil.test' }, { 'x-office-request': '1', 'sec-fetch-site': 'cross-site' }]) {
    assert.equal((await one.ask('/auth/sign-out', { method: 'POST', headers })).status, 403);
  }
  assert.equal((await one.ask('/auth/sign-out')).status, 404, 'a link or a picture signs nobody out');
  assert.equal(await one.who(), 'Anna Bell');

  const kept = one.jar.get('__Host-office-session');
  const out = await one.ask('/auth/sign-out', { method: 'POST', headers: { 'x-office-request': '1', origin: ORIGIN, 'sec-fetch-site': 'same-origin' } });
  assert.equal(out.status, 200);
  const to = new URL(JSON.parse(out.text).go);
  assert.equal(to.origin, s.p.issuer);
  assert.equal(to.searchParams.get('post_logout_redirect_uri'), `${ORIGIN}/`);
  assert.ok(to.searchParams.get('id_token_hint'));
  assert.ok(!one.jar.has('__Host-office-session'));
  one.jar.set('__Host-office-session', kept);
  assert.equal(await one.who(), null, 'a cookie kept by somebody is no use');
  assert.deepEqual(s.ended, [], 'the other browser works on');
  assert.equal(await two.who(), 'Anna Bell');
  await two.ask('/auth/sign-out', { method: 'POST', headers: { 'x-office-request': '1' } });
  assert.deepEqual(s.ended, ['anna']);
});

test('the provider signs a person out of here through its frame, which only it may hold', async () => {
  const s = await site();
  const b = s.browser();
  await b.in('anna');
  const { sid } = s.p.refreshes.values().next().value;
  const frame = (iss, id) => b.ask(`/auth/logout-frame?${new URLSearchParams({ iss, sid: id })}`);
  assert.equal((await frame('https://evil.test', sid)).status, 400);
  assert.equal((await frame(s.p.issuer, 'guess')).status, 200);
  assert.equal(await b.who(), 'Anna Bell');
  const good = await frame(s.p.issuer, sid);
  assert.equal(good.headers.get('content-security-policy'), `default-src 'none'; frame-ancestors ${s.p.issuer}`);
  assert.equal(await b.who(), null);
  assert.deepEqual(s.ended, ['anna']);
});

const settled = async (what) => { for (let n = 0; n < 200; n += 1) { if (await what()) return; await new Promise((r) => { setTimeout(r, 10); }); } assert.fail('it did not happen'); };

test('the provider is asked again as time goes by: its no ends the session, its silence does not', async () => {
  const s = await site();
  const b = s.browser();
  await b.in('anna');
  const first = [...s.p.refreshes.keys()][0];
  s.clock.ahead = 16 * 60 * 1000;
  s.p.extra = { exp: Math.floor(Date.now() / 1000) + 7200 };
  await Promise.all([b.who(), b.who(), b.who()]);
  await settled(() => s.p.tokenAnswers === 2);
  assert.ok(!s.p.refreshes.has(first));

  await settled(async () => { await b.who(); return s.p.refreshes.size === 1; });
  s.p.down = true;
  s.clock.ahead = 32 * 60 * 1000;
  assert.equal(await b.who(), 'Anna Bell');
  await settled(() => s.logged.some((l) => /could not be renewed/.test(l)));
  assert.equal(await b.who(), 'Anna Bell', 'a provider that is down signs nobody out');

  s.p.down = false;
  s.p.refuseRenewal = true;
  s.clock.ahead = 40 * 60 * 1000;
  await settled(async () => (await b.who()) === null);
  assert.deepEqual(s.ended, ['anna']);
});

test('a session ends by itself: twelve hours after its last use, and seven days after it began', async () => {
  const s = await site({ provider: { refresh: false } });
  const b = s.browser();
  await b.in('anna');
  s.clock.ahead = 11 * 3600e3;
  assert.equal(await b.who(), 'Anna Bell');
  s.clock.ahead = 22 * 3600e3;
  assert.equal(await b.who(), 'Anna Bell');
  s.clock.ahead = 35 * 3600e3;
  assert.equal(await b.who(), null);
  s.clock.ahead = 0;
  const c = s.browser();
  await c.in('ben');
  for (let h = 0; h < 168; h += 10) { s.clock.ahead = h * 3600e3; assert.equal(await c.who(), 'Ben Carr', `${h} hours`); }
  s.clock.ahead = 168 * 3600e3 + 1000;
  assert.equal(await c.who(), null);
});

test('closed unless it is opened: an invitation lets one person in, once', async () => {
  const s = await site({ people: undefined });
  const b = s.browser();
  const no = await b.in('anna');
  assert.equal(no.status, 403);
  assert.match(no.text, /Anna Bell/);
  assert.match(no.text, /not open to you/);
  assert.equal(await b.who(), null);

  const { secret } = s.signIn.people.invite({ label: 'Anna', until: Date.now() + 60000 });
  for (const file of fs.readdirSync(s.data)) assert.ok(!fs.readFileSync(path.join(s.data, file)).includes(secret));
  const rival = s.browser();
  const rivals = await rival.out('ben', `/auth/invite/${secret}`);
  assert.equal((await b.in('anna', `/auth/invite/${secret}`)).status, 303);
  assert.equal(await b.who(), 'Anna Bell');
  assert.equal((await rival.ask(rivals)).status, 403, 'who comes second finds it used');
  assert.equal((await rival.ask(`/auth/invite/${secret}`)).status, 404);
  assert.equal((await s.browser().in('anna')).status, 303, 'and Anna is in from now on');

  const old = s.signIn.people.invite({ until: Date.now() + 1000 });
  s.clock.ahead = 2000;
  assert.equal((await rival.ask(`/auth/invite/${old.secret}`)).status, 404);
  const taken = s.signIn.people.invite({ until: Date.now() + 60000 });
  s.signIn.people.withdraw(taken.id);
  assert.equal((await rival.ask(`/auth/invite/${taken.secret}`)).status, 404);

  assert.ok(s.signIn.people.putOut(s.signIn.people.list().find((p) => p.name === 'Anna Bell').id));
  assert.equal(await b.who(), null, 'put out is out now');
  assert.equal((await b.in('anna')).status, 403);
});

test('by claim: only those with the value come in, and one who loses it goes', async () => {
  const s = await site({ people: { who: 'claim', claim: 'groups', value: 'staff' } });
  const b = s.browser();
  assert.equal((await s.browser().in('ben')).status, 403);
  assert.equal((await b.in('anna')).status, 303);
  s.p.people.anna.claims.groups = ['choir'];
  s.clock.ahead = 16 * 60 * 1000;
  s.p.extra = { exp: Math.floor(Date.now() / 1000) + 7200 };
  await settled(async () => (await b.who()) === null);
  assert.deepEqual(s.ended, ['anna']);
});

/** Let in by a claim that only the userinfo address tells, and signed in. `later(minutes)` is a page asked for then, and what came of the renewal. */
async function byUserinfo() {
  const s = await site({ people: { who: 'claim', claim: 'groups', value: 'staff' } });
  s.p.forge = (token) => { delete token.says.groups; };
  s.p.extra = { exp: Math.floor(Date.now() / 1000) + 24 * 3600 };
  const b = s.browser();
  assert.equal((await b.in('anna')).status, 303);
  const asked = () => s.p.asked.filter((a) => a === 'GET /me').length;
  const failed = () => s.logged.filter((l) => /could not be renewed/.test(l)).length;
  /** One renewal that goes wrong at the provider, begun by a page asked for at that minute. */
  const fails = async (minutes) => {
    const before = failed();
    s.clock.ahead = minutes * 60 * 1000;
    assert.equal(await b.who(), 'Anna Bell', `${minutes} minutes`);
    await settled(() => failed() > before);
  };
  /** One renewal that goes well, to its end. */
  const goesWell = async (minutes) => {
    s.clock.ahead = minutes * 60 * 1000;
    const hash = hashOf(b.jar.get('__Host-office-session'));
    await settled(async () => { await b.who(); return s.signIn.people.session(hash).checked > Date.now() + s.clock.ahead - 60 * 1000; });
  };
  return { s, b, asked, fails, goesWell };
}

test('by claim: an error in place of an answer signs nobody out, and the provider is asked again a minute later', async () => {
  const { s, b, asked, fails, goesWell } = await byUserinfo();
  let minutes = 0;
  for (const broken of [[500, { error: 'server_error' }], [503, 'down'], [429, {}], [401, {}], [200, 'not what was asked'], [200, {}]]) {
    s.p.broken = { '/me': broken };
    await fails(minutes += 16);
    assert.equal(await b.who(), 'Anna Bell', `after ${broken[0]}`);
    const before = asked();
    s.p.broken = {};
    await goesWell(minutes += 2);
    assert.ok(asked() > before);
    assert.equal(await b.who(), 'Anna Bell');
  }
  assert.deepEqual(s.ended, []);
});

test('by claim: one that is truly gone ends the session, also when an error came first', async () => {
  for (const gone of [(claims) => { claims.groups = ['choir']; }, (claims) => { delete claims.groups; }]) {
    const { s, b, fails } = await byUserinfo();
    gone(s.p.people.anna.claims);
    s.p.broken = { '/me': [500, {}] };
    await fails(16);
    assert.equal(await b.who(), 'Anna Bell');
    s.p.broken = {};
    s.clock.ahead = 18 * 60 * 1000;
    await settled(async () => (await b.who()) === null);
    assert.deepEqual(s.ended, ['anna']);
  }
});

test('by claim: errors keep nobody in for more than four hours, whichever address they come from', async () => {
  for (const at of ['/me', '/token']) {
    const { s, b, fails, goesWell } = await byUserinfo();
    // An answer in between begins the time anew.
    s.p.broken = { [at]: [500, {}] };
    await fails(16);
    s.p.broken = {};
    await goesWell(100);
    s.p.broken = { [at]: [500, {}] };
    for (const minutes of [120, 200, 280, 355]) await fails(minutes);
    assert.deepEqual(s.ended, []);
    s.clock.ahead = 362 * 60 * 1000;
    await settled(async () => (await b.who()) === null);
    assert.deepEqual(s.ended, ['anna']);
  }
});

test('without a rule by claim, errors at the provider end no session', async () => {
  const s = await site();
  const b = s.browser();
  await b.in('anna');
  s.p.broken = { '/token': [500, {}] };
  for (let minutes = 16; minutes < 600; minutes += 60) {
    const before = s.logged.length;
    s.clock.ahead = minutes * 60 * 1000;
    assert.equal(await b.who(), 'Anna Bell');
    await settled(() => s.logged.length > before);
  }
  assert.equal(await b.who(), 'Anna Bell');
});

test('the new refresh token is kept although the provider\'s keys cannot be read just then', async () => {
  const s = await site();
  const b = s.browser();
  await b.in('anna');
  s.p.rotate('two');
  s.p.broken = { '/keys': [500, {}] };
  s.p.extra = { exp: Math.floor(Date.now() / 1000) + 7200 };
  s.clock.ahead = 16 * 60 * 1000;
  assert.equal(await b.who(), 'Anna Bell');
  await settled(() => s.logged.some((l) => /keys could not be read/.test(l)));
  s.p.broken = {};
  const before = s.p.tokenAnswers;
  s.clock.ahead = 18 * 60 * 1000;
  await settled(async () => { await b.who(); return s.p.tokenAnswers > before; });
  await settled(() => s.p.asked.at(-1) === 'GET /keys');
  s.clock.ahead = 34 * 60 * 1000;
  await settled(async () => { await b.who(); return s.p.tokenAnswers > before + 1; });
  assert.equal(await b.who(), 'Anna Bell');
  assert.deepEqual(s.ended, []);
});

test('an error at the userinfo address while signing in: only who needs the claim from there is asked to try again', async () => {
  const s = await site({ people: { who: 'claim', claim: 'groups', value: 'staff' } });
  s.p.broken = { '/me': [500, {}] };
  s.p.forge = (token) => { delete token.says.groups; };
  const no = await s.browser().in('anna');
  assert.equal(no.status, 503);
  assert.match(no.text, /cannot be reached/);
  const open = await site();
  open.p.broken = { '/me': [500, {}] };
  open.p.forge = (token) => { delete token.says.name; };
  const b = open.browser();
  assert.equal((await b.in('anna')).status, 303);
  assert.equal(await b.who(), 'Somebody');
});

test('a changed rule asks everybody to sign in again, and an unchanged one does not', async () => {
  const s = await site({ people: { who: 'anybody' } });
  const b = s.browser();
  await b.in('anna');
  const cookies = new Map(b.jar);
  await s.close();
  const same = await site({ provider: s.p, data: s.data });
  const c = same.browser();
  for (const [k, v] of cookies) c.jar.set(k, v);
  assert.equal(await c.who(), 'Anna Bell');
  await same.close();
  const closed = await site({ provider: s.p, data: s.data, people: { who: 'invited' } });
  const d = closed.browser();
  for (const [k, v] of cookies) d.jar.set(k, v);
  assert.equal(await d.who(), null);
});

test('several providers are offered by name, and the same subject at two of them is two people', async () => {
  const other = await startProvider({ people: { anna: { name: 'Another Anna' } }, redirects: [`${ORIGIN}/auth/callback`] });
  closing.push(other.close);
  const p = await startProvider({ people: PEOPLE(), redirects: [`${ORIGIN}/auth/callback`] });
  closing.push(p.close);
  const s = await site({ provider: p, providers: [{ name: 'School <b>', issuer: p.issuer, client: p.client }, { name: 'Work', issuer: other.issuer, client: other.client }] });
  const b = s.browser();
  const page = await b.ask(`/auth/sign-in?back=${encodeURIComponent('/office/edit?id=1')}`);
  assert.equal(page.status, 200);
  assert.match(page.text, /School (?!<b>).{3,8}b/);
  const links = [...page.text.matchAll(/href="(\/auth\/sign-in[^"]+)"/g)].map((m) => m[1].replace(/&(?:amp|#38);/g, '&'));
  assert.equal(links.length, 2);
  assert.equal((await b.in('anna', links[0])).to, '/office/edit?id=1');
  const c = s.browser();
  await c.in('anna', links[1]);
  assert.equal(await c.who(), 'Another Anna');
  assert.equal(s.signIn.people.list().length, 2);
});

test('a provider is asked only at its own host, over HTTPS, and it must be who it says', async () => {
  assert.throws(() => openIdProvider({ issuer: 'http://login.example.org', client: 'x' }), /https/i);
  const lookAt = async (over, more = {}) => {
    const p = await startProvider({ people: PEOPLE(), over });
    closing.push(p.close);
    return openIdProvider({ issuer: p.issuer, client: 'x', ...more }).discover();
  };
  await assert.rejects(lookAt({ token_endpoint: 'https://evil.test/token' }), /not the issuer's host/);
  await assert.rejects(lookAt({ jwks_uri: 'file:///etc/passwd' }));
  await assert.rejects(lookAt({ issuer: 'https://evil.test' }), /the same to the letter/);
  await assert.rejects(lookAt({ filler: 'x'.repeat(300 * 1024) }), /too much/);
  await assert.rejects(lookAt({ code_challenge_methods_supported: ['plain'] }), /PKCE/);
  const slow = http.createServer(() => {});
  await new Promise((resolve) => { slow.listen(0, '127.0.0.1', resolve); });
  closing.push(() => { slow.closeAllConnections(); slow.close(); });
  await assert.rejects(openIdProvider({ issuer: `http://127.0.0.1:${slow.address().port}`, client: 'x', waitMs: 100 }).discover(), /did not answer/);
});

test('a provider that is down is said plainly, and nobody is let in', async () => {
  const s = await site();
  s.p.down = true;
  const page = await s.browser().ask('/auth/sign-in');
  assert.equal(page.status, 503);
  assert.match(page.text, /cannot be reached/);
  assert.equal((await s.signIn.look()).length, 1);
});

test('a client secret is sent to the provider and shown to nobody', async () => {
  const provider = await startProvider({ people: PEOPLE(), redirects: [`${ORIGIN}/auth/callback`], secret: 'only-for-this-check' });
  closing.push(provider.close);
  const s = await site({ provider, with: { secret: 'only-for-this-check' } });
  assert.equal((await s.browser().in('anna')).status, 303);
  const wrong = await site({ provider, with: { secret: 'something-else-again' } });
  const no = await wrong.browser().in('anna');
  assert.equal(no.status, 403);
  assert.ok(![no.text, ...wrong.logged].some((l) => l.includes('something-else-again')));
});

test('tries are counted by where they come from, and only a proxy of ours is believed about that', async () => {
  const s = await site({ limits: { signIns: 3, wrongLinks: 2 } });
  const b = s.browser();
  for (const n of [1, 2, 3]) assert.equal((await b.ask('/auth/sign-in', { headers: { 'x-forwarded-for': `203.0.113.${n}` } })).status, 303);
  assert.equal((await b.ask('/auth/sign-in', { headers: { 'x-forwarded-for': '203.0.113.9' } })).status, 429);
  for (const n of [1, 2]) assert.equal((await b.ask(`/auth/invite/wrong${n}`)).status, 404);
  assert.equal((await b.ask('/auth/invite/wrong')).status, 429);

  const from = (remote, said, list) => addressOf({ socket: { remoteAddress: remote }, headers: said ? { 'x-forwarded-for': said } : {} }, trustedProxies(list));
  assert.equal(from('10.0.0.2', '6.6.6.6, 203.0.113.5', ['10.0.0.0/8']), '203.0.113.5');
  assert.equal(from('::ffff:10.0.0.2', '203.0.113.5, 10.0.0.3', ['10.0.0.0/8']), '203.0.113.5');
  assert.equal(from('198.51.100.1', '203.0.113.5', ['10.0.0.0/8']), '198.51.100.1');
  assert.equal(from('10.0.0.2', 'nonsense', ['10.0.0.2']), '10.0.0.2');
  assert.equal(from('2001:db8:1:2:aaaa::1'), from('2001:db8:1:2:bbbb::9'));
  assert.notEqual(from('2001:db8:1:2::1'), from('2001:db8:1:3::1'));
  assert.throws(() => trustedProxies(['proxy.example.org']));
});

test('the people and the steps of their database', async () => {
  const data = path.join(top, 'steps');
  const file = path.join(data, 'x.db');
  let s = openStore({ file, steps: ['CREATE TABLE a (n); INSERT INTO a VALUES (1);'] });
  assert.equal(s.number(), 1);
  s.close();
  assert.throws(() => openStore({ file, steps: ['', 'UPDATE a SET n = 2; CREATE TABLE a (n);'] }));
  s = openStore({ file, steps: ['', (db) => db.exec('UPDATE a SET n = 3')] });
  assert.equal(s.one('SELECT n FROM a').n, 3, 'the step that failed left nothing');
  s.close();
  assert.ok(fs.existsSync(`${file}.before-2`));
  assert.throws(() => openStore({ file, steps: [''] }), /later version/);

  const people = openPeople({ data: path.join(top, 'copied') });
  const { secret } = people.invite({ until: Date.now() + 60000 });
  people.met({ id: 'x', issuer: 'i', subject: 's', name: 'N' });
  people.begin({ hash: 'h', id: 'x', issuer: 'i', sid: null, ends: Date.now() + 1000, sealed: null });
  const to = path.join(top, 'copied', 'copy.db');
  people.copy(to);
  people.close();
  const copy = openStore({ file: to, steps: Array(9).fill('') });
  assert.equal(copy.one('SELECT count(*) AS n FROM people').n, 1);
  assert.equal(copy.one('SELECT count(*) AS n FROM sessions').n, 0);
  assert.equal(copy.one('SELECT count(*) AS n FROM invitations').n, 0);
  copy.close();
  assert.ok(secret);
});

test('the secret part of an invitation is not logged when something goes wrong with it', async () => {
  const s = await site({ people: { who: 'invited' } });
  const { secret } = s.signIn.people.invite({ label: 'Anna', until: Date.now() + 60_000 });
  s.signIn.people.good = () => { throw new Error('the list cannot be read'); };
  assert.equal((await s.browser().ask(`/auth/invite/${secret}`)).status, 500);
  assert.ok(s.logged.some((l) => l.includes('the list cannot be read')));
  assert.ok(!s.logged.some((l) => l.includes(secret.slice(0, 12))), s.logged.join('\n'));
});
