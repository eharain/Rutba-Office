// A linked database's "encrypted connection" used to take any certificate at
// all. It is checked now, against a real handshake with a server whose
// certificate nobody vouches for.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import net from 'node:net';
import path from 'node:path';
import tls from 'node:tls';
import { tlsOptions, certificateProblem, sameComputer, keyProblem } from '../apps/desktop/main/engines/tls.js';
import { connect } from '../apps/desktop/main/engines/postgres.js';
import { makeIdentities } from './fixtures/smime-keys.js';

test('the options: checked by default, unchecked only when asked, nothing when not encrypted', () => {
  assert.deepEqual(tlsOptions({ ssl: true }), { rejectUnauthorized: true });
  assert.deepEqual(tlsOptions({ ssl: true, sslAnyCertificate: true }), { rejectUnauthorized: false });
  assert.equal(tlsOptions({ ssl: false, sslAnyCertificate: true }), false);
});

test('neither engine turns the check off by itself', () => {
  for (const f of ['postgres.js', 'mysql.js']) {
    const source = fs.readFileSync(path.join(import.meta.dirname, '..', 'apps', 'desktop', 'main', 'engines', f), 'utf8');
    assert.equal(/rejectUnauthorized/.test(source), false, f);
    assert.match(source, /tlsOptions\(\{ ssl, sslAnyCertificate \}\)/, f);
  }
});

test('the words say what to do, and only about certificates', () => {
  assert.match(certificateProblem({ code: 'SELF_SIGNED_CERT_IN_CHAIN', message: 'self-signed certificate in certificate chain' }, 'db.local'), /db\.local.*could not be checked.*Accept a certificate/s);
  assert.equal(certificateProblem({ code: 'ECONNREFUSED', message: 'connect ECONNREFUSED' }, 'db.local'), null);
});

/** A PostgreSQL server as far as the TLS handshake: says yes to SSL, offers a certificate, then hangs up. */
async function postgresThatEncrypts({ key, cert }) {
  let reached = false;
  const server = net.createServer((socket) => {
    socket.on('error', () => {});
    socket.once('data', () => {
      socket.write('S');
      const secure = new tls.TLSSocket(socket, { isServer: true, key, cert });
      secure.on('error', () => {});
      secure.on('secure', () => { reached = true; secure.destroy(); });
    });
  });
  await new Promise((r) => { server.listen(0, '127.0.0.1', r); });
  return { port: server.address().port, reached: () => reached, close: () => server.close() };
}

test('a server whose certificate cannot be checked is refused before anything is sent, and can be accepted', async () => {
  const { stranger } = makeIdentities();
  const server = await postgresThatEncrypts({ key: stranger.keyPem, cert: stranger.cert });
  const settings = { host: '127.0.0.1', port: server.port, database: 'x', user: 'x', ssl: true };
  try {
    await assert.rejects(() => connect(settings, 'a password'), /could not be checked/);
    assert.equal(server.reached(), false, 'the handshake never completed');
    await assert.rejects(() => connect({ ...settings, sslAnyCertificate: true }, 'a password'), (err) => !/could not be checked/.test(err.message));
    assert.equal(server.reached(), true, 'accepted, it went through');
  } finally {
    server.close();
  }
});

test('only this computer counts as this computer', () => {
  for (const host of ['localhost', 'LOCALHOST', '127.0.0.1', '127.0.1.1', '::1', '[::1]', ' localhost ']) assert.equal(sameComputer(host), true, host);
  for (const host of ['', null, undefined, '192.168.18.85', 'localhost.example.com', '127.0.0.1.example.com', '10.127.0.0.1', 'db.local', '::ffff:127.0.0.1']) assert.equal(sameComputer(host), false, String(host));
});

test('a MySQL server that would give its key over a plain connection: the words say to encrypt, and about nothing else', () => {
  const said = keyProblem({ code: 'PUBLIC_KEY_RETRIEVAL_NOT_ALLOWED', message: 'whatever the driver says' }, 'db.local');
  assert.match(said, /^db\.local .*nothing was sent to it.*An encrypted connection \(SSL\).*Accept a certificate/s);
  assert.equal(keyProblem({ code: 'ER_ACCESS_DENIED_ERROR', message: 'Access denied' }, 'db.local'), null);
  // The code is the driver's own word: a later driver that calls it something else fails here.
  const driver = path.join(import.meta.dirname, '..', 'node_modules', 'mysql2', 'lib', 'auth_plugins');
  assert.ok(fs.readdirSync(driver).some((f) => fs.readFileSync(path.join(driver, f), 'utf8').includes('PUBLIC_KEY_RETRIEVAL_NOT_ALLOWED')));
});
