// A small OpenID Connect provider for the checks, on this computer only. It
// signs in whoever is picked from a list, with no password, and can be told to
// lie: `forge` changes the next ID token before or after it is signed, and
// `broken` answers at one address with an error: `{ '/me': [500, {}] }`.

import { createHash, generateKeyPairSync, randomBytes, sign } from 'node:crypto';
import http from 'node:http';

const coded = (value) => Buffer.from(typeof value === 'string' ? value : JSON.stringify(value)).toString('base64url');
const rnd = () => randomBytes(18).toString('base64url');

export async function startProvider({ people, client = 'office-check', secret = null, port = 0, redirects = [], refresh = true, over = {} }) {
  const p = {
    people, asked: [], tokenAnswers: 0, keyAnswers: 0, down: false, refuseRenewal: false, forge: null, extra: {}, broken: {},
    codes: new Map(), refreshes: new Map(), revoked: [], redirects, frames: [],
  };
  const newKey = (kid) => {
    const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
    return { kid, privateKey, jwk: { ...publicKey.export({ format: 'jwk' }), kid, use: 'sig', alg: 'RS256' } };
  };
  p.keys = [newKey('one')];
  p.rotate = (kid = rnd()) => { p.keys = [newKey(kid)]; };
  p.newKey = newKey;
  p.tokenFor = ({ who, nonce, sid, at = Date.now() }) => {
    const key = p.keys.at(-1);
    const token = {
      head: { alg: 'RS256', typ: 'JWT', kid: key.kid },
      says: { iss: p.issuer, aud: client, sub: who, name: p.people[who].name, iat: Math.floor(at / 1000), exp: Math.floor(at / 1000) + 600, sid, ...p.people[who].claims, ...(nonce ? { nonce } : {}), ...p.extra },
      key: key.privateKey,
    };
    p.forge?.(token);
    const body = `${coded(token.head)}.${coded(token.says)}`;
    return token.whole ?? `${body}.${token.signature ?? sign('sha256', Buffer.from(body), token.key).toString('base64url')}`;
  };

  const server = http.createServer(async (req, res) => {
    const url = new URL(req.url, p.issuer);
    const q = url.searchParams;
    p.asked.push(`${req.method} ${url.pathname}`);
    const json = (value, status = 200) => { res.writeHead(status, { 'content-type': 'application/json' }); res.end(JSON.stringify(value)); };
    const go = (to, headers = {}) => { res.writeHead(303, { location: to, ...headers }); res.end(); };
    const html = (text) => { res.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); res.end(`<!doctype html><title>Test provider</title>${text}`); };
    if (p.down) return void req.socket.destroy();
    let body = '';
    for await (const piece of req) body += piece;
    if (p.broken[url.pathname]) return json(p.broken[url.pathname][1], p.broken[url.pathname][0]);
    const form = new URLSearchParams(body);
    const cookie = /(?:^|; )test-provider=([\w-]+)\.([\w-]+)/.exec(req.headers.cookie || '');

    if (url.pathname === '/.well-known/openid-configuration') {
      return json({
        issuer: p.issuer, authorization_endpoint: `${p.issuer}/authorise`, token_endpoint: `${p.issuer}/token`, jwks_uri: `${p.issuer}/keys`,
        userinfo_endpoint: `${p.issuer}/me`, end_session_endpoint: `${p.issuer}/end`, revocation_endpoint: `${p.issuer}/revoke`,
        authorization_response_iss_parameter_supported: true, code_challenge_methods_supported: ['S256'], ...over,
      });
    }
    if (url.pathname === '/keys') { p.keyAnswers += 1; return json({ keys: p.keys.map((k) => k.jwk) }); }
    if (url.pathname === '/authorise') {
      if (q.get('client_id') !== client || !p.redirects.includes(q.get('redirect_uri')) || q.get('code_challenge_method') !== 'S256' || q.get('response_type') !== 'code') { res.writeHead(400); return res.end('bad request'); }
      const who = q.get('who') || (q.get('prompt') === 'login' ? null : cookie?.[1]);
      if (!who || !p.people[who]) {
        return html(Object.entries(p.people).map(([id, { name }]) => { q.set('who', id); return `<p><a id="${id}" href="/authorise?${q}">${name}</a></p>`; }).join(''));
      }
      const sid = q.get('who') ? rnd() : cookie[2];
      const code = rnd();
      p.codes.set(code, { who, sid, nonce: q.get('nonce'), challenge: q.get('code_challenge'), redirect: q.get('redirect_uri') });
      const back = new URL(q.get('redirect_uri'));
      back.searchParams.set('code', code);
      back.searchParams.set('state', q.get('state'));
      back.searchParams.set('iss', p.issuer);
      return go(back.href, { 'set-cookie': `test-provider=${who}.${sid}; Path=/; HttpOnly` });
    }
    if (url.pathname === '/token') {
      p.tokenAnswers += 1;
      if (secret && req.headers.authorization !== `Basic ${Buffer.from(`${client}:${secret}`).toString('base64')}`) return json({ error: 'invalid_client' }, 401);
      let had;
      let nonce = null;
      if (form.get('grant_type') === 'refresh_token') {
        had = p.refreshes.get(form.get('refresh_token'));
        p.refreshes.delete(form.get('refresh_token'));
        if (!had || p.refuseRenewal) return json({ error: 'invalid_grant' }, 400);
      } else {
        had = p.codes.get(form.get('code'));
        p.codes.delete(form.get('code'));
        if (!had || had.redirect !== form.get('redirect_uri') || createHash('sha256').update(form.get('code_verifier') || '').digest('base64url') !== had.challenge) return json({ error: 'invalid_grant' }, 400);
        nonce = had.nonce;
      }
      const next = rnd();
      p.refreshes.set(next, had);
      return json({ token_type: 'Bearer', access_token: `for-${had.who}`, id_token: p.tokenFor({ ...had, nonce }), ...(refresh ? { refresh_token: next } : {}) });
    }
    if (url.pathname === '/me') {
      const who = (req.headers.authorization || '').replace('Bearer for-', '');
      return p.people[who] ? json({ sub: who, name: p.people[who].name, ...p.people[who].claims }) : json({}, 401);
    }
    if (url.pathname === '/revoke') { p.revoked.push(form.get('token')); return json({}); }
    if (url.pathname === '/end') {
      const back = q.get('post_logout_redirect_uri');
      res.setHeader('set-cookie', 'test-provider=; Path=/; Max-Age=0');
      return html(`<p id="out">Signed out</p><a id="back" href="${back.replace(/[^\w:/.?=&-]/g, '')}">Back</a>`);
    }
    res.writeHead(url.pathname === '/favicon.ico' ? 204 : 404);
    return res.end();
  });
  await new Promise((resolve) => { server.listen(port, '127.0.0.1', resolve); });
  p.issuer = `http://127.0.0.1:${server.address().port}`;
  p.client = client;
  p.close = () => new Promise((resolve) => { server.close(resolve); server.closeAllConnections(); });
  return p;
}
