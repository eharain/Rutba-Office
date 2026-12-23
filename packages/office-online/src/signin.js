// Sign-in with OpenID Connect: the authorisation code flow with PKCE.
//
// The browser is sent to the provider with a state, a nonce and a challenge
// that are kept here, and comes back with a code. The code is changed for an
// ID token from this server to the provider's, and only a token that has been
// checked whole makes a session. The browser then has one cookie with a random
// value, and never a token. docs/ONLINE.md has the addresses and the rules.

import { createHash } from 'node:crypto';
import { idOf } from './http.js';
import { SignInError, isLoopback, openIdProvider, secret } from './oidc.js';
import { PAGE_CSP, goneCsp, signInPage } from './pages.js';
import { hashOf, openPeople, seal, unseal } from './people.js';
import { addressOf, limiter, trustedProxies } from './rate.js';

// For a program that reads a configuration, or looks at the list while the server runs.
export { isLoopback, providerAddress } from './oidc.js';
export { openPeople } from './people.js';
export { trustedProxies };

const MINUTE = 60 * 1000;
const HOUR = 60 * MINUTE;
const TRY_MS = 10 * MINUTE;
const RENEW_MS = 15 * MINUTE;
/** How long a person let in by a claim stays in while the provider cannot say whether they still have it. */
const UNSURE_MS = 4 * HOUR;
const TRIES_MOST = 5000;
const SECRET = /^[A-Za-z0-9_-]{43}$/;

const STALE = 'This sign-in was already used, was begun in another browser, or took too long. Start again.';
const NO_LINK = 'This invitation does not work. It may have been used, withdrawn or have come to its end. Ask for a new one.';
const DOWN = 'The sign-in cannot be reached at the moment. Try again in a few minutes.';

/** A name as others may see it: one line, no marks that turn text round, and never an e-mail address put in its place. */
function nameFrom(says) {
  const said = [says.name, [says.given_name, says.family_name].filter((s) => typeof s === 'string').join(' '), says.preferred_username, says.nickname]
    .map((s) => (typeof s === 'string' ? s.toWellFormed().normalize('NFC').replace(/[\p{C}\u2028\u2029]/gu, ' ').replace(/\s+/g, ' ').trim() : ''))
    .find(Boolean);
  return [...(said || 'Somebody')].slice(0, 100).join('');
}

/** An address of this server to come back to, or its start. Nothing else is ever gone to. */
export function ownAddress(asked, { origin, home }) {
  const start = `${home}/`;
  if (typeof asked !== 'string' || asked.length > 2000 || !asked.startsWith('/') || /^\/[/\\]|[\\\p{Cc}]/u.test(asked)) return start;
  let url;
  try { url = new URL(asked, origin); } catch { return start; }
  if (url.origin !== origin || url.pathname.startsWith('//') || url.pathname.startsWith('/auth/')) return start;
  return url.pathname.startsWith(start) ? url.pathname + url.search : start;
}

/** Whether what the provider says of a person has the claim, by itself or in a list. */
const hasClaim = (says, { claim, value }) => {
  const wanted = [value].flat().map(String);
  return [says[claim]].flat().some((v) => ['string', 'number', 'boolean'].includes(typeof v) && wanted.includes(String(v)));
};

/**
 * The identity part and the addresses of the sign-in. `people` is `{ who: 'invited' | 'claim' | 'anybody', claim, value }`,
 * `session` is `{ idleMs, mostMs }`, `proxies` are the addresses whose word is taken for where a request comes from, and
 * `admitByLink({ person, address })` says whether the page they came for lets them in.
 */
export async function openIdSignIn({
  origin, data, home = '', providers, people: rule = { who: 'invited' }, session = {}, proxies = [], admitByLink = null,
  limits = {}, fetch = globalThis.fetch, now = Date.now, log = console.error,
}) {
  const site = new URL(origin);
  if (site.origin !== origin) throw new Error(`The address must be a scheme and a host, with nothing after: ${origin}`);
  if (site.protocol !== 'https:' && !isLoopback(site.hostname)) throw new Error('Sign-in needs an address that starts with https://');
  if (!providers?.length) throw new Error('There is no provider to sign in with');
  if (!['invited', 'claim', 'anybody'].includes(rule.who)) throw new Error(`Who may come in is "invited", "claim" or "anybody", not ${JSON.stringify(rule.who)}`);
  if (rule.who === 'claim' && (typeof rule.claim !== 'string' || !rule.claim || !['string', 'number', 'boolean'].includes(typeof [rule.value].flat()[0]))) throw new Error('A rule by claim needs the claim and its value');
  const idleMs = session.idleMs ?? 12 * HOUR;
  const mostMs = session.mostMs ?? 7 * 24 * HOUR;

  const known = new Map();
  for (const given of providers) {
    const provider = openIdProvider({ ...given, fetch, now });
    const key = createHash('sha256').update(provider.issuer).digest('hex').slice(0, 12);
    if (known.has(key)) throw new Error(`The provider is there twice: ${provider.issuer}`);
    const scope = [...new Set(['openid', ...String(given.scope || 'openid profile').split(/\s+/).filter(Boolean)])].join(' ');
    known.set(key, { key, name: given.name || new URL(provider.issuer).host, scope, provider });
  }
  const byIssuer = (issuer) => [...known.values()].find((p) => p.provider.issuer === issuer) || null;

  const people = openPeople({ data, now });
  people.rule(JSON.stringify(rule.who === 'claim' ? [rule.who, rule.claim, rule.value] : [rule.who]));

  // On this computer's own names there is no HTTPS, and a cookie is shared by every port: so its name says which.
  const secure = site.protocol === 'https:';
  const cookieName = (what) => (secure ? `__Host-office-${what}` : `office-${what}-${site.port || 80}`);
  const SESSION = cookieName('session');
  const TRY = cookieName('try');
  const cookie = (name, value, seconds) => `${name}=${value}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${seconds}${secure ? '; Secure' : ''}`;
  const cookieOf = (req, name) => {
    for (const piece of String(req.headers.cookie || '').split(';')) {
      const at = piece.indexOf('=');
      if (at > 0 && piece.slice(0, at).trim() === name) {
        const value = piece.slice(at + 1).trim();
        return SECRET.test(value) ? value : null;
      }
    }
    return null;
  };

  const trusted = trustedProxies(proxies);
  const starts = limiter({ most: limits.signIns ?? 60, ms: 5 * MINUTE, now });
  const wrong = limiter({ most: limits.wrongLinks ?? 20, ms: 10 * MINUTE, now });

  // ---- the end of a session ---------------------------------------------------

  const told = new Set();
  /** Over, here. Whoever listens is told when it was the person's last, so that another browser of theirs works on. */
  async function endSession(hash) {
    const was = people.end(hash);
    if (!was?.last) return;
    for (const hear of told) {
      try { await hear({ issuer: was.issuer, subject: was.subject }); } catch (err) { log(`after a sign-out: ${err?.stack || err}`); }
    }
  }

  // ---- who is asking ------------------------------------------------------------

  const allowed = (row) => !row.out && (rule.who !== 'invited' || row.invited !== null);
  /** The row of a session that is good now. */
  function sessionOf(req) {
    const value = cookieOf(req, SESSION);
    const row = value && people.session(hashOf(value));
    if (!row || row.ends <= now() || row.seen + idleMs <= now() || !byIssuer(row.issuer) || !allowed(row)) return null;
    return { value, row };
  }

  const renewing = new Map();
  /**
   * The provider is asked in the background whether it still knows the person. A plain no ends the session. An error or
   * no answer does not, and it is asked again after a minute; but who is let in by a claim is not kept in by that for ever.
   */
  function renew({ value, row }) {
    if (renewing.has(row.hash)) return;
    const work = (async () => {
      const box = unseal(value, row.sealed);
      const { provider } = byIssuer(row.issuer);
      if (!box.refresh) return void people.renewed(row.hash, { checked: now() });
      const keep = (checked, more) => people.renewed(row.hash, { checked, sealed: seal(value, Object.assign(box, more)) });
      try {
        const got = await provider.renew({ refresh: box.refresh, subject: row.subject, kept: (refresh) => keep(row.checked, { refresh }) });
        if (rule.who === 'claim') {
          const says = got.says && Object.hasOwn(got.says, rule.claim) ? got.says : await provider.about({ access: got.access, subject: row.subject });
          if (!hasClaim(says, rule)) return void await endSession(row.hash);
        }
        keep(now(), { idToken: got.idToken || box.idToken, unsure: null });
      } catch (err) {
        if (err instanceof SignInError && err.refused && (err.error === 'invalid_grant' || !err.error)) return void await endSession(row.hash);
        log(`a session could not be renewed: ${err?.message || err}`);
        // `unsure` is when the first of the questions in a row went without an answer.
        const unsure = rule.who === 'claim' ? box.unsure ?? now() : null;
        if (unsure !== null && now() - unsure > UNSURE_MS) return void await endSession(row.hash);
        keep(now() - RENEW_MS + MINUTE, { unsure });
      }
    })().catch((err) => log(`a renewal: ${err?.stack || err}`)).finally(() => renewing.delete(row.hash));
    renewing.set(row.hash, work);
  }

  const identity = {
    async who({ req }) {
      const found = sessionOf(req);
      if (!found) return null;
      const { row } = found;
      if (now() - row.seen > MINUTE) {
        people.seen(row.hash);
        row.seen = now();
      }
      if (row.sealed && now() - row.checked > RENEW_MS) renew(found);
      return { issuer: row.issuer, subject: row.subject, name: row.name, until: Math.min(row.ends, row.seen + idleMs) };
    },
    signIn: async ({ req }) => `/auth/sign-in?${new URLSearchParams({ back: ownAddress(req.url, { origin, home }) })}`,
    signOut: async () => '/auth/sign-out',
  };

  // ---- the answers --------------------------------------------------------------

  const send = (res, status, headers = {}, body = '') => {
    if (res.headersSent || res.destroyed) return void res.destroy();
    res.writeHead(status, {
      'x-content-type-options': 'nosniff', 'referrer-policy': 'no-referrer', 'cache-control': 'no-store', 'cross-origin-resource-policy': 'same-origin',
      ...(secure ? { 'strict-transport-security': 'max-age=31536000' } : {}), 'content-length': Buffer.byteLength(body), ...headers,
    });
    res.end(body);
  };
  const show = (res, status, said, headers = {}) => send(res, status, { 'content-type': 'text/html; charset=utf-8', 'content-security-policy': PAGE_CSP, 'x-frame-options': 'DENY', ...headers }, signInPage({ home, ...said }));
  const go = (res, to, cookies = []) => send(res, 303, { location: to, ...(cookies.length ? { 'set-cookie': cookies } : {}) });
  const json = (res, status, value, headers = {}) => send(res, status, { 'content-type': 'application/json; charset=utf-8', ...headers }, JSON.stringify(value));
  const signInAgain = (more = {}) => `/auth/sign-in${Object.keys(more).length ? `?${new URLSearchParams(more)}` : ''}`;
  const tooMany = (res) => show(res, 429, { title: 'Too many tries', message: 'There were too many tries from where you are. Wait a few minutes and try again.' }, { 'retry-after': '300' });

  // ---- out to the provider and back -------------------------------------------------

  /** Sign-ins under way, by the hash of their state. Each is taken out as it is answered, so none is answered twice. */
  const tries = new Map();

  async function begin(req, res, { chosen, back, again = false, invitation = null }) {
    if (!starts.take(addressOf(req, trusted))) return tooMany(res);
    const provider = known.size === 1 && !chosen ? [...known.values()][0] : known.get(chosen);
    if (!provider) {
      const here = new URL(req.url, origin);
      return show(res, chosen ? 404 : 200, {
        title: 'Sign in to Rutba Office', message: 'Choose the account you want to sign in with.',
        links: [...known.values()].map(({ key, name }) => {
          here.searchParams.set('with', key);
          return { href: here.pathname + here.search, text: name, main: true };
        }),
      });
    }
    const browser = cookieOf(req, TRY) || secret();
    const mine = { browser: hashOf(browser), provider, back, invitation, nonce: secret(), verifier: secret(), at: now() };
    const state = secret();
    let to;
    try {
      to = await provider.provider.begin({ redirect: `${origin}/auth/callback`, scope: provider.scope, state, nonce: mine.nonce, verifier: mine.verifier, again });
    } catch (err) {
      log(`sign-in with ${provider.provider.issuer}: ${err?.message || err}`);
      return show(res, 503, { title: 'No sign-in now', message: DOWN, links: [{ href: signInAgain({ back }), text: 'Try again' }] });
    }
    for (const [key, t] of tries) {
      if (t.at + TRY_MS > now() && tries.size < TRIES_MOST) break;
      tries.delete(key);
    }
    tries.set(hashOf(state), mine);
    return go(res, to, [cookie(TRY, browser, TRY_MS / 1000)]);
  }

  async function finish(req, res, asked) {
    if (!starts.take(addressOf(req, trusted))) return tooMany(res);
    const said = (name) => {
      const all = asked.getAll(name);
      return all.length === 1 && all[0].length <= 4096 ? all[0] : null;
    };
    const state = said('state');
    const key = state && hashOf(state);
    const mine = key && tries.get(key);
    if (mine) tries.delete(key);
    const browser = cookieOf(req, TRY);
    if (!mine || mine.at + TRY_MS <= now() || !browser || hashOf(browser) !== mine.browser) return show(res, 400, { title: 'Start again', message: STALE, links: [{ href: signInAgain(), text: 'Sign in', main: true }] });
    const { provider, name: called } = mine.provider;
    const again = { href: signInAgain({ back: mine.back, with: mine.provider.key }), text: 'Sign in', main: true };

    let got;
    let says;
    try {
      await provider.answeredBy(asked.has('iss') ? said('iss') || '' : null);
      if (asked.has('error')) {
        const plain = ['access_denied', 'login_required', 'interaction_required'].includes(said('error'));
        if (!plain) log(`sign-in with ${provider.issuer}: ${String(said('error')).replace(/[^\w.-]/g, '').slice(0, 60)}`);
        return show(res, plain ? 403 : 502, { title: 'You are not signed in', message: plain ? 'The sign-in was not finished.' : `${called} could not sign you in.`, links: [again] });
      }
      const code = said('code');
      if (!code) return show(res, 400, { title: 'Start again', message: STALE, links: [again] });
      got = await provider.finish({ code, redirect: `${origin}/auth/callback`, verifier: mine.verifier, nonce: mine.nonce });
      says = got.says;
      const needed = rule.who === 'claim' && !Object.hasOwn(says, rule.claim);
      if (needed || nameFrom(says) === 'Somebody') {
        const more = await provider.about({ access: got.access, subject: says.sub }).catch((err) => {
          // Only a name is missing: nobody is kept out for that.
          if (needed || err.refused) throw err;
          log(`sign-in with ${provider.issuer}: ${err?.message || err}`);
          return {};
        });
        says = { ...more, ...says };
      }
    } catch (err) {
      log(`sign-in with ${provider.issuer}: ${err?.message || err}`);
      const refused = err instanceof SignInError && err.refused;
      return show(res, refused ? 403 : 503, { title: 'You are not signed in', message: refused ? 'The answer from the sign-in could not be trusted, so nobody was signed in. Start again.' : DOWN, links: [again] });
    }

    const person = { issuer: provider.issuer, subject: says.sub, name: nameFrom(says) };
    person.id = idOf(person);
    people.met(person);
    const row = people.person(person.id);
    const may = !row.out && (
      rule.who === 'anybody' || (rule.who === 'claim' && hasClaim(says, rule))
      || (rule.who === 'invited' && (row.invited !== null || people.useInvitation(mine.invitation, person.id)))
      || (rule.who === 'invited' && Boolean(await admitByLink?.({ person, address: mine.back }).catch(() => false)) && people.letIn(person.id))
    );
    if (!may) {
      if (got.refresh) provider.forget({ refresh: got.refresh }).catch(() => {});
      return show(res, 403, {
        title: 'You may not come in here',
        message: `You are signed in with ${called} as ${person.name}, but this server is not open to you. ${rule.who === 'invited' && !row.out ? 'It is for people who were invited: ask whoever runs it for an invitation.' : 'Ask whoever runs it.'}`,
        links: [{ href: signInAgain({ back: mine.back, with: mine.provider.key, again: '1' }), text: 'Sign in as somebody else' }],
      });
    }

    // The session is new, whatever cookie the browser came with; what that one stood for is over.
    const value = secret();
    people.begin({
      hash: hashOf(value), id: person.id, issuer: provider.issuer, sid: typeof says.sid === 'string' ? says.sid.slice(0, 255) : null,
      ends: now() + mostMs, sealed: seal(value, { idToken: got.idToken, refresh: got.refresh }),
    });
    const before = cookieOf(req, SESSION);
    if (before) await endSession(hashOf(before));
    return go(res, mine.back, [cookie(SESSION, value, Math.floor(mostMs / 1000))]);
  }

  async function signOut(req, res) {
    const from = req.headers.origin;
    const across = req.headers['sec-fetch-site'];
    if (!req.headers['x-office-request'] || (from && from !== origin) || (across && across !== 'same-origin')) return json(res, 403, { error: { code: 'forbidden', message: 'That request did not come from this program.' } });
    const value = cookieOf(req, SESSION);
    const row = value && people.session(hashOf(value));
    let to = null;
    if (row) {
      const { idToken, refresh } = unseal(value, row.sealed);
      const at = byIssuer(row.issuer);
      await endSession(row.hash);
      if (at) {
        if (refresh) at.provider.forget({ refresh }).catch(() => {});
        to = await at.provider.leave({ idToken, back: `${origin}/` }).catch(() => null);
      }
    }
    return json(res, 200, { go: to || '/auth/signed-out' }, { 'set-cookie': cookie(SESSION, '', 0) });
  }

  /** The provider's page that signs somebody out holds this one in a frame. Its `sid` is known to nobody else. */
  async function framed(res, asked) {
    const at = byIssuer(asked.get('iss'));
    const sid = asked.get('sid');
    if (!at) return send(res, 400, { 'content-type': 'text/plain; charset=utf-8', 'content-security-policy': "default-src 'none'; frame-ancestors 'none'" }, 'Not known here.');
    if (sid) for (const hash of people.bySid(at.provider.issuer, sid)) await endSession(hash);
    return send(res, 200, { 'content-type': 'text/html; charset=utf-8', 'content-security-policy': goneCsp(at.provider.origin), 'cross-origin-resource-policy': 'cross-origin' }, '<!doctype html><title>Signed out</title>');
  }

  /** Answers the addresses below /auth/. False for any other: those are the office's. */
  async function handle(req, res) {
    let url;
    try { url = new URL(req.url, origin); } catch { return false; }
    if (!url.pathname.startsWith('/auth/') || url.origin !== origin) return false;
    const asked = url.searchParams;
    const what = `${req.method} ${url.pathname}`;
    try {
      const invited = /^GET \/auth\/invite\/([A-Za-z0-9_-]{1,100})$/.exec(what);
      if (invited) {
        const from = addressOf(req, trusted);
        if (wrong.full(from)) tooMany(res);
        else if (rule.who !== 'invited' || !people.good(hashOf(invited[1]))) {
          wrong.take(from);
          show(res, 404, { title: 'Not a good link', message: NO_LINK, links: [{ href: `${home}/`, text: 'Your files' }] });
        } else await begin(req, res, { chosen: asked.get('with'), back: `${home}/`, invitation: hashOf(invited[1]) });
      } else if (what === 'GET /auth/sign-in') await begin(req, res, { chosen: asked.get('with'), back: ownAddress(asked.get('back'), { origin, home }), again: asked.get('again') === '1' });
      else if (what === 'GET /auth/callback') await finish(req, res, asked);
      else if (what === 'POST /auth/sign-out') await signOut(req, res);
      else if (what === 'GET /auth/signed-out') show(res, 200, { title: 'You are signed out', message: 'Your files are closed here. On a computer that others use, sign out of your account too.', links: [{ href: signInAgain(), text: 'Sign in', main: true }] });
      else if (what === 'GET /auth/logout-frame') await framed(res, asked);
      else show(res, 404, { title: 'Not found', message: 'There is nothing at this address.', links: [{ href: `${home}/`, text: 'Your files' }] });
    } catch (err) {
      // The secret part of an invitation is in nobody's log.
      log(`${what.replace(/(\/invite\/).*/, '$1...').slice(0, 60)}: ${err?.stack || err}`);
      show(res, 500, { title: 'That did not work', message: 'Something went wrong here. Try again.', links: [{ href: signInAgain(), text: 'Sign in' }] });
    }
    return true;
  }

  people.sweep({ idle: idleMs });
  const clock = setInterval(() => { try { people.sweep({ idle: idleMs }); } catch (err) { log(`old sessions: ${err.message}`); } }, 10 * MINUTE);
  clock.unref();

  return {
    identity,
    handle,
    people,
    /** Called with `{ issuer, subject }` when a person's last session here is over. Give it `office.end`. */
    onEnd: (hear) => { told.add(hear); },
    /** Whether each provider can be reached and is what the configuration says. Answers what is wrong, for the log. */
    async look() {
      const out = [];
      for (const { provider } of known.values()) await provider.discover().catch((err) => out.push(`${provider.issuer}: ${err.message}`));
      return out;
    },
    async close() {
      clearInterval(clock);
      await Promise.allSettled(renewing.values());
      people.close();
    },
  };
}
