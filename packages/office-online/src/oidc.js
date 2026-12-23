// An OpenID Connect provider, as its client sees it: where its addresses are,
// what is sent to them, and whether what comes back can be believed.
//
// Nothing is fetched but from the issuer's own host, and from the hosts the
// configuration adds, over HTTPS. Plain HTTP is for this computer only.

import { createHash, createPublicKey, randomBytes, verify } from 'node:crypto';

const ANSWER_MOST = 256 * 1024;
const WAIT_MS = 10 * 1000;
const LEEWAY = 60;
const KEYS_KEEP = 60 * 60 * 1000;
const KEYS_AGAIN = 60 * 1000;

/** The signatures that are taken. One that needs no key, or a key both sides know, is not among them. */
const ALGORITHMS = {
  RS256: { kty: 'RSA', hash: 'sha256' },
  RS384: { kty: 'RSA', hash: 'sha384' },
  RS512: { kty: 'RSA', hash: 'sha512' },
  PS256: { kty: 'RSA', hash: 'sha256', pss: 32 },
  PS384: { kty: 'RSA', hash: 'sha384', pss: 48 },
  PS512: { kty: 'RSA', hash: 'sha512', pss: 64 },
  ES256: { kty: 'EC', crv: 'P-256', hash: 'sha256' },
  ES384: { kty: 'EC', crv: 'P-384', hash: 'sha384' },
  ES512: { kty: 'EC', crv: 'P-521', hash: 'sha512' },
  EdDSA: { kty: 'OKP', crv: 'Ed25519', hash: null },
};

/** `refused`: the provider said no, or said something that cannot be believed. Without it, it could not be asked. */
export class SignInError extends Error {
  constructor(message, { refused = false, error = null } = {}) {
    super(message);
    this.name = 'SignInError';
    this.refused = refused;
    this.error = error;
  }
}
const no = (message, error = null) => { throw new SignInError(message, { refused: true, error }); };

export const isLoopback = (host) => host === 'localhost' || host === '[::1]' || /^127(\.\d{1,3}){3}$/.test(host);

/** An address a provider may have: HTTPS, or this computer. Answers the URL or throws. */
export function providerAddress(address, what) {
  let url;
  try { url = new URL(address); } catch { throw new Error(`${what} is not an address: ${String(address).slice(0, 200)}`); }
  if (url.protocol !== 'https:' && !(url.protocol === 'http:' && isLoopback(url.hostname))) throw new Error(`${what} must start with https:// (http:// is for this computer only): ${url.href}`);
  if (url.username || url.password || url.hash) throw new Error(`${what} must have no name, password or # in it`);
  return url;
}

export const secret = (bytes = 32) => randomBytes(bytes).toString('base64url');
export const challengeOf = (verifier) => createHash('sha256').update(verifier).digest('base64url');

const partOf = (text) => {
  if (!/^[A-Za-z0-9_-]+$/.test(text)) no('The ID token is not one.');
  try {
    const value = JSON.parse(Buffer.from(text, 'base64url').toString('utf8'));
    if (value && typeof value === 'object' && !Array.isArray(value)) return value;
  } catch { /* said below */ }
  return no('The ID token is not one.');
};

/**
 * One provider. `hosts` are further hosts its addresses may be on, as `login.example.org` or `https://login.example.org`.
 */
export function openIdProvider({ issuer, client, secret: shared = null, hosts = [], fetch: get = fetch, now = Date.now, waitMs = WAIT_MS }) {
  const home = providerAddress(issuer, 'The issuer');
  if (home.search) throw new Error('The issuer must have no ? in it');
  if (!client || typeof client !== 'string') throw new Error('A provider needs the client it knows this server by');
  const origins = new Set([home.origin, ...hosts.map((h) => providerAddress(/^https?:/i.test(h) ? h : `https://${h}`, 'A provider\'s host').origin)]);
  const allowed = (address, what) => {
    const url = providerAddress(address, what);
    if (!origins.has(url.origin)) throw new SignInError(`${what} is at ${url.origin}, which is not the issuer's host. If it is right, add it to "hosts".`);
    return url;
  };

  /** JSON from one of the provider's addresses. A redirect is followed to an allowed host only, and only for a question. */
  async function ask(address, what, { form = null, headers = {} } = {}) {
    let url = allowed(address, what);
    const signal = AbortSignal.timeout(waitMs);
    for (let turns = 0; ; turns += 1) {
      let res;
      try {
        res = await get(url, {
          method: form ? 'POST' : 'GET', redirect: 'manual', signal,
          headers: { accept: 'application/json', ...(form ? { 'content-type': 'application/x-www-form-urlencoded' } : {}), ...headers },
          ...(form ? { body: form.toString() } : {}),
        });
      } catch (err) {
        throw new SignInError(`${what} did not answer: ${err.cause?.code || err.name}`);
      }
      if (res.status >= 300 && res.status < 400) {
        res.body?.cancel().catch(() => {});
        if (form || turns >= 3 || !res.headers.get('location')) throw new SignInError(`${what} sent this server somewhere else`);
        url = allowed(new URL(res.headers.get('location'), url).href, what);
        continue;
      }
      const pieces = [];
      let size = 0;
      try {
        for await (const piece of res.body || []) {
          size += piece.length;
          if (size > ANSWER_MOST) throw new SignInError(`${what} sent too much`);
          pieces.push(piece);
        }
      } catch (err) {
        throw err instanceof SignInError ? err : new SignInError(`${what} stopped in the middle of its answer`);
      }
      let value = null;
      if (size) try { value = JSON.parse(Buffer.concat(pieces).toString('utf8')); } catch { /* not JSON: said below */ }
      return { status: res.status, value };
    }
  }

  // ---- where things are -------------------------------------------------------

  let known = null;
  async function discover() {
    if (known && now() - known.at < KEYS_KEEP) return known.value;
    const { status, value } = await ask(`${issuer.replace(/\/$/, '')}/.well-known/openid-configuration`, 'The provider\'s configuration');
    if (status !== 200 || !value) throw new SignInError(`The provider's configuration could not be read (${status})`);
    if (value.issuer !== issuer) throw new SignInError(`The provider calls itself ${JSON.stringify(value.issuer)}, and the configuration says ${JSON.stringify(issuer)}. They must be the same to the letter.`);
    for (const name of ['authorization_endpoint', 'token_endpoint', 'jwks_uri']) allowed(value[name], `The provider's ${name}`);
    for (const name of ['end_session_endpoint', 'userinfo_endpoint', 'revocation_endpoint']) if (value[name]) allowed(value[name], `The provider's ${name}`);
    if (Array.isArray(value.code_challenge_methods_supported) && !value.code_challenge_methods_supported.includes('S256')) throw new SignInError('The provider does not take PKCE with S256');
    known = { at: now(), value };
    return value;
  }

  // ---- its keys -----------------------------------------------------------------

  let keys = null;
  let fetching = null;
  /** The keys it signs with now. Asked for again when one is missing, and never more than once a minute for that. */
  async function keysNow(missing = false) {
    const age = keys ? now() - keys.at : Infinity;
    if (age < (missing ? KEYS_AGAIN : KEYS_KEEP)) return keys.list;
    fetching ||= (async () => {
      const meta = await discover();
      const { status, value } = await ask(meta.jwks_uri, 'The provider\'s keys');
      if (status !== 200 || !Array.isArray(value?.keys)) throw new SignInError(`The provider's keys could not be read (${status})`);
      keys = { at: now(), list: value.keys.filter((k) => k && typeof k === 'object').slice(0, 100) };
    })().finally(() => { fetching = null; });
    await fetching;
    return keys.list;
  }

  async function keyFor({ alg, kid }) {
    const kind = ALGORITHMS[alg];
    const fits = (k) => k.kty === kind.kty && (!kind.crv || k.crv === kind.crv) && (!k.use || k.use === 'sig') && (!k.alg || k.alg === alg) && (kid === undefined || k.kid === kid);
    let found = (await keysNow()).filter(fits);
    if (!found.length) found = (await keysNow(true)).filter(fits);
    if (found.length !== 1) no('The ID token is signed with a key the provider does not have.');
    try { return createPublicKey({ key: found[0], format: 'jwk' }); } catch { return no('The provider\'s key cannot be read.'); }
  }

  /** Everything an ID token must be before it is believed. Answers what it says. `nonce` null is for a renewal. */
  async function read(token, { nonce }) {
    if (typeof token !== 'string' || token.length > 64 * 1024) no('The provider gave no ID token.');
    const parts = token.split('.');
    if (parts.length !== 3) no('The ID token is not one.');
    const head = partOf(parts[0]);
    const kind = Object.hasOwn(ALGORITHMS, String(head.alg)) ? ALGORITHMS[head.alg] : no('The ID token is signed in a way that is not taken here.');
    if (head.crit !== undefined || head.enc !== undefined) no('The ID token asks for something that is not known here.');
    const key = await keyFor(head);
    if (kind.kty === 'RSA' && key.asymmetricKeyDetails.modulusLength < 2048) no('The provider\'s key is too short.');
    const signed = verify(kind.hash, Buffer.from(`${parts[0]}.${parts[1]}`), {
      key,
      ...(kind.pss ? { padding: 6, saltLength: kind.pss } : {}),
      ...(kind.kty === 'EC' ? { dsaEncoding: 'ieee-p1363' } : {}),
    }, Buffer.from(parts[2], 'base64url'));
    if (!signed) no('The ID token\'s signature is wrong.');

    const says = partOf(parts[1]);
    const time = now() / 1000;
    if (says.iss !== issuer) no('The ID token is from another provider.');
    const audience = [says.aud].flat();
    if (!audience.includes(client)) no('The ID token is for another program.');
    if (audience.length > 1 && says.azp === undefined) no('The ID token is for several programs and does not say which asked.');
    if (says.azp !== undefined && says.azp !== client) no('The ID token was asked for by another program.');
    if (!Number.isFinite(says.exp) || says.exp + LEEWAY <= time) no('The ID token has run out.');
    if (!Number.isFinite(says.iat) || says.iat - LEEWAY > time) no('The ID token is from the future. Check the clock of this server.');
    if (says.nbf !== undefined && !(says.nbf - LEEWAY <= time)) no('The ID token is not good yet.');
    if (nonce !== null && says.nonce !== nonce) no('The ID token belongs to another sign-in.');
    if (typeof says.sub !== 'string' || !says.sub || says.sub.length > 255) no('The ID token does not say who it is for.');
    return says;
  }

  async function tokens(form) {
    const meta = await discover();
    const headers = {};
    const body = new URLSearchParams({ ...form, client_id: client });
    if (shared) {
      const ways = meta.token_endpoint_auth_methods_supported;
      if (Array.isArray(ways) && !ways.includes('client_secret_basic') && ways.includes('client_secret_post')) body.set('client_secret', shared);
      else {
        const coded = (s) => new URLSearchParams({ s }).toString().slice(2);
        headers.authorization = `Basic ${Buffer.from(`${coded(client)}:${coded(shared)}`).toString('base64')}`;
        body.delete('client_id');
      }
    }
    const { status, value } = await ask(meta.token_endpoint, 'The provider\'s token address', { form: body, headers });
    if (status === 200 && value) return value;
    const error = typeof value?.error === 'string' ? value.error.replace(/[^\w.-]/g, '').slice(0, 60) : null;
    if (status >= 400 && status < 500 && status !== 408 && status !== 429) no(`The provider refused the sign-in (${error || status}).`, error);
    throw new SignInError(`The provider could not finish the sign-in (${status})`);
  }

  return {
    issuer,
    origin: home.origin,
    discover,
    read,
    /** Where to send a person, and what must come back with them. */
    async begin({ redirect, scope, state, nonce, verifier, again = false }) {
      const meta = await discover();
      const url = new URL(meta.authorization_endpoint);
      for (const [name, value] of Object.entries({
        client_id: client, response_type: 'code', redirect_uri: redirect, scope, state, nonce,
        code_challenge: challengeOf(verifier), code_challenge_method: 'S256', ...(again ? { prompt: 'login' } : {}),
      })) url.searchParams.set(name, value);
      return url.href;
    },
    /** The code for tokens, the ID token checked. Answers `{ says, idToken, refresh, access }`. */
    async finish({ code, redirect, verifier, nonce }) {
      const got = await tokens({ grant_type: 'authorization_code', code, redirect_uri: redirect, code_verifier: verifier });
      const says = await read(got.id_token, { nonce });
      return { says, idToken: got.id_token, refresh: typeof got.refresh_token === 'string' ? got.refresh_token : null, access: typeof got.access_token === 'string' ? got.access_token : null };
    },
    /**
     * The provider asked whether the person is still signed in. `says` is null when it gives no new ID token.
     * `kept(refresh)` is told the new refresh token before anything else is asked: the old one may not be good a second time.
     */
    async renew({ refresh, subject, kept = () => {} }) {
      const got = await tokens({ grant_type: 'refresh_token', refresh_token: refresh });
      if (typeof got.refresh_token === 'string') kept(got.refresh_token);
      const says = got.id_token ? await read(got.id_token, { nonce: null }) : null;
      if (says && says.sub !== subject) no('The provider answered about somebody else.');
      return { says, idToken: got.id_token || null, refresh: typeof got.refresh_token === 'string' ? got.refresh_token : refresh, access: typeof got.access_token === 'string' ? got.access_token : null };
    },
    /**
     * What the provider tells about the person when the ID token leaves it out. `{}` when it has no such address.
     * An error in place of an answer says nothing about the person, so it is thrown like no answer at all.
     */
    async about({ access, subject }) {
      const meta = await discover();
      if (!meta.userinfo_endpoint || !access) return {};
      const { status, value } = await ask(meta.userinfo_endpoint, 'The provider\'s userinfo', { headers: { authorization: `Bearer ${access}` } });
      if (status !== 200 || typeof value?.sub !== 'string') throw new SignInError(`The provider's userinfo could not be read (${status})`);
      if (value.sub !== subject) no('The provider answered about somebody else.');
      return value;
    },
    /** Where the browser goes to sign out there, or null when the provider has no such address. */
    async leave({ idToken, back }) {
      const meta = await discover();
      if (!meta.end_session_endpoint) return null;
      const url = new URL(meta.end_session_endpoint);
      if (idToken) url.searchParams.set('id_token_hint', idToken);
      url.searchParams.set('client_id', client);
      url.searchParams.set('post_logout_redirect_uri', back);
      return url.href;
    },
    /** The refresh token is no use to anybody after this. Best done, and nothing waits for it. */
    async forget({ refresh }) {
      const meta = await discover();
      if (!meta.revocation_endpoint || !refresh) return;
      const body = new URLSearchParams({ token: refresh, token_type_hint: 'refresh_token', client_id: client });
      if (shared) body.set('client_secret', shared);
      await ask(meta.revocation_endpoint, 'The provider\'s revocation address', { form: body });
    },
    /** Whether an answer that names its issuer must, and that it names this one. */
    async answeredBy(iss) {
      const meta = await discover();
      if (iss === null ? meta.authorization_response_iss_parameter_supported === true : iss !== issuer) no('The answer is from another provider.');
    },
  };
}
