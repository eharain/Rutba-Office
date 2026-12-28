// A linked database's "encrypted connection" used to take any certificate at
// all. It is checked now, against a real handshake with a server whose
// certificate nobody vouches for.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import net from 'node:net';
import path from 'node:path';
import tls from 'node:tls';
import { tlsOptions, certificateProblem, noEncryptionProblem, sameComputer, keyProblem } from '../apps/desktop/main/engines/tls.js';
import { connect } from '../apps/desktop/main/engines/postgres.js';
import { connect as connectMysql } from '../apps/desktop/main/engines/mysql.js';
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

/** A server that answers with `first` as it is reached, or once it is spoken to, and keeps what it was sent. */
async function plainServer({ greeting = null, answer = null }) {
  const heard = [];
  const server = net.createServer((socket) => {
    socket.on('error', () => {});
    socket.on('data', (d) => { heard.push(d); if (answer && heard.length === 1) socket.write(answer); });
    if (greeting) socket.write(greeting);
  });
  await new Promise((r) => { server.listen(0, '127.0.0.1', r); });
  return { port: server.address().port, heard: () => Buffer.concat(heard).toString('latin1'), close: () => server.close() };
}

/** The first words of a MySQL 8 server with encryption turned off: its SSL flag (0x0800) is not set. */
function mysqlGreeting() {
  const body = Buffer.concat([
    Buffer.from([10]), Buffer.from('8.0.36\0'), Buffer.from([1, 0, 0, 0]), Buffer.from('abcdefgh\0'), Buffer.from([0xff, 0xf7]),
    Buffer.from([0xff, 2, 0]), Buffer.from([0xff, 0xc1]), Buffer.from([21]), Buffer.alloc(10), Buffer.from('ijklmnopqrst\0'), Buffer.from('mysql_native_password\0'),
  ]);
  return Buffer.concat([Buffer.from([body.length & 255, body.length >> 8, 0, 0]), body]);
}

test('a server with no encryption, asked for it: the words say what to do, not the driver\'s own (B289)', async () => {
  for (const [name, link, speaks] of [['mysql', connectMysql, { greeting: mysqlGreeting() }], ['postgres', connect, { answer: 'N' }]]) {
    const server = await plainServer(speaks);
    try {
      await assert.rejects(() => link({ host: '127.0.0.1', port: server.port, database: 'x', user: 'someone', ssl: true }, 'a password'), (err) => {
        assert.match(err.message, /^127\.0\.0\.1 does not offer an encrypted connection, so nothing was sent to it\..*turn off "An encrypted connection \(SSL\)".*under Password/, name);
        return true;
      });
      assert.doesNotMatch(server.heard(), /someone|a password/, `${name}: neither the account nor the password went to it`);
    } finally {
      server.close();
    }
  }
  assert.equal(noEncryptionProblem({ code: 'ECONNREFUSED', message: 'connect ECONNREFUSED' }, 'db.local'), null);
});
