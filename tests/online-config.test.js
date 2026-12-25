// The program a person runs on their own server: what it refuses to start with,
// and what whoever runs it can ask for, each run as they would run it.

import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { after, test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { readConfig } from '../apps/online/config.js';
import { startServer, command } from '../apps/online/server.js';
import { startProvider } from '../apps/online/verify/provider.js';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-config-'));
const PROGRAM = fileURLToPath(new URL('../apps/online/index.js', import.meta.url));
const provider = await startProvider({ people: { anna: { name: 'Anna Bell' }, ben: { name: 'Ben Carr' } } });
after(async () => {
  await provider.close();
  await removeTree(top);
});

let made = 0;
const write = (config) => {
  const file = path.join(top, `office-${made += 1}.json`);
  fs.writeFileSync(file, typeof config === 'string' ? config : JSON.stringify(config));
  return file;
};
const good = (more = {}) => ({
  address: 'https://office.example.org', proxy: ['127.0.0.1'], files: `f${made}`, data: `d${made}`,
  signIn: [{ name: 'Work', issuer: 'https://id.example.org', client: 'office' }], ...more,
});
const wrong = (config, env) => {
  try {
    readConfig(write(config), { env });
  } catch (err) {
    return err.message;
  }
  return assert.fail(`it was taken: ${JSON.stringify(config)}`);
};

test('a plain configuration is taken, with the closed choice where none was made', () => {
  const file = write(good());
  const c = readConfig(file);
  assert.deepEqual(c.people, { who: 'invited' });
  assert.equal(c.byLink, false);
  assert.deepEqual(c.listen, { host: '127.0.0.1', port: 8790 });
  assert.equal(c.drive.total, 10 * 1024 ** 3);
  assert.equal(path.dirname(c.files), path.dirname(file));
  assert.equal(readConfig(write(good({ drive: { perPerson: 'no limit' } }))).drive.total, null);
  assert.equal(readConfig(write(good({ drive: { perPerson: '1.5 GB' } }))).drive.total, 1.5 * 1024 ** 3);
});

test('other programs that may send people here are named one by one, and none is when none was', () => {
  assert.deepEqual(readConfig(write(good())).callers, []);
  assert.deepEqual(readConfig(write(good({ callers: ['https://desk.example.org', 'http://localhost:3000'] }))).callers, ['https://desk.example.org', 'http://localhost:3000']);
  for (const callers of [['http://desk.example.org'], ['https://*.example.org'], ['https://desk.example.org/app'], ['https://desk.example.org/'], ['https://me@desk.example.org'], ['desk.example.org'], ['*'], [7], { a: 1 }]) {
    assert.match(wrong(good({ callers })), /"callers"/, JSON.stringify(callers));
  }
});

test('an unsafe set-up is refused, and the message says what to do', () => {
  const { proxy, ...bare } = good();
  for (const [config, says] of [
    [good({ address: 'http://office.example.org' }), /must start with https/],
    [good({ address: 'https://office.example.org/office' }), /nothing after/],
    [bare, /"proxy" is missing/],
    [good({ proxy: ['0.0.0.0/0'] }), /"proxy"/],
    [good({ proxy: ['proxy.example.org'] }), /IP address/],
    [good({ address: 'http://localhost:8790', listen: { host: '0.0.0.0' } }), /must be 127\.0\.0\.1/],
    [good({ signIn: [] }), /"signIn" must be a list/],
    [good({ signIn: [{ issuer: 'http://id.example.org', client: 'x' }] }), /must start with https/],
    [good({ signIn: [{ issuer: 'https://id.example.org' }] }), /signIn\[0\]\.client" is missing/],
    [good({ signIn: [good().signIn[0], good().signIn[0]] }), /same issuer twice/],
    [good({ files: 'same', data: 'same' }), /two folders/],
    [good({ files: 'one', data: 'one/inside' }), /neither inside the other/],
    [good({ files: 'one', copies: { folder: 'one/copies' } }), /neither inside the other/],
    [good({ people: { who: 'everybody' } }), /"people\.who" must be/],
    [good({ people: { who: 'claim', claim: 'groups' } }), /"people\.value"/],
    [good({ people: { claim: 'groups', value: 'staff' } }), /only go with/],
    [good({ people: { who: 'anybody', byLink: true } }), /only goes with/],
    [good({ peeple: {} }), /"peeple" is not a setting/],
    [good({ session: { days: 1000 } }), /"session\.days"/],
    [good({ drive: { perPerson: 'lots' } }), /size like/],
    [good({ limits: { file: '3 GB' } }), /2 GB at most/],
    ['{ "address": "https://x", }', /it is not JSON/],
    ['[]', /one object/],
  ]) assert.match(wrong(config), says, JSON.stringify(config));
  // All of it at once, so that it is put right in one go.
  assert.equal(wrong({ address: 'http://a.example' }).split('\n').length > 4, true);
});

test('a secret is read from where it is named, and no message repeats one', () => {
  const secretly = (more) => good({ signIn: [{ ...good().signIn[0], ...more }] });
  assert.match(wrong(secretly({ secret: 'hush-hush' })), /not written in this file/);
  assert.doesNotMatch(wrong(secretly({ secret: 'hush-hush' })), /hush-hush/);
  assert.doesNotMatch(wrong('{ "clientSecret": hush-hush }'), /hush/);
  fs.writeFileSync(path.join(top, 'secret.txt'), 'hush-hush\n');
  assert.equal(readConfig(write(secretly({ secretFile: 'secret.txt' }))).providers[0].secret, 'hush-hush');
  assert.equal(readConfig(write(secretly({ secretEnv: 'OFFICE_SECRET' })), { env: { OFFICE_SECRET: 'hush-hush' } }).providers[0].secret, 'hush-hush');
  assert.match(wrong(secretly({ secretEnv: 'OFFICE_SECRET' }), {}), /has no OFFICE_SECRET/);
  assert.match(wrong(secretly({ secretFile: 'nowhere.txt' })), /cannot be read/);
  assert.match(wrong(secretly({ secretFile: 'secret.txt', secretEnv: 'X' })), /give one/);
});

/** The program as a person runs it. */
const run = (...args) => new Promise((resolve) => {
  const child = spawn(process.execPath, [PROGRAM, ...args], { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
  let said = '';
  child.stdout.on('data', (t) => { said += t; });
  child.stderr.on('data', (t) => { said += t; });
  child.on('close', (code) => resolve({ code, said }));
});

test('the program ends with 1 and the reason, and takes no option that the file sets', async () => {
  const [unsafe, both, none, two] = await Promise.all([
    run('--config', write(good({ address: 'http://office.example.org' }))),
    run('--config', write(good()), '--host', '0.0.0.0'),
    run('--check'),
    run('--config', write(good()), '--check', '--copy'),
  ]);
  assert.equal(unsafe.code, 1);
  assert.match(unsafe.said, /cannot be used:\n {2}- "address" must start with https/);
  assert.doesNotMatch(unsafe.said, /\n\s+at /);
  assert.match(both.said, /--host does not go with --config/);
  assert.match(none.said, /needs the configuration/);
  assert.match(two.said, /One at a time/);
  assert.deepEqual([both.code, none.code, two.code], [1, 1, 1]);
});

test('a server from its file: invited, signed in, copied and checked while it runs, taken off, and copied again when it does not', async (t) => {
  const port = 20000 + Math.floor(Math.random() * 20000);
  const origin = `http://localhost:${port}`;
  provider.redirects.push(`${origin}/auth/callback`);
  const config = readConfig(write({ address: origin, listen: { port }, files: 'files', data: 'data', callers: ['https://desk.example.org'], signIn: [{ issuer: provider.issuer, client: provider.client }], copies: { folder: 'copies', everyHours: 0, keep: 2 } }));
  // The web pages are not what this looks at, so it does not need them built.
  const site = path.join(top, 'site');
  fs.mkdirSync(site, { recursive: true });
  const said = [];
  const ours = [];
  const running = await startServer(config, { program: site, browser: site, log: (l) => ours.push(String(l)), say: (l) => ours.push(l) });
  let open = true;
  t.after(async () => { if (open) await running.close(); });
  const say = (l) => said.push(l);
  assert.ok(ours.some((l) => /Nobody has been invited/.test(l)));

  const visit = async (jar, address) => {
    let at = address;
    for (let i = 0; i < 10; i += 1) {
      const here = at.startsWith(origin);
      const res = await fetch(at, { redirect: 'manual', headers: here ? { cookie: [...jar].map(([k, v]) => `${k}=${v}`).join('; ') } : {} });
      for (const c of here ? res.headers.getSetCookie() : []) {
        const [, k, v] = /^([^=]+)=([^;]*)/.exec(c);
        if (/Max-Age=0/.test(c)) jar.delete(k); else jar.set(k, v);
      }
      if (![302, 303].includes(res.status)) return { at, status: res.status, text: await res.text() };
      at = new URL(res.headers.get('location'), at).href;
      if (at.startsWith(provider.issuer) && jar.who) at += `&who=${jar.who}`;
    }
    return assert.fail('round and round');
  };
  const jar = (who) => Object.assign(new Map(), { who });

  assert.equal((await visit(jar('ben'), `${origin}/`)).status, 403);
  await command(config, { invite: 'Anna' }, say);
  const link = said.find((l) => l.startsWith(origin));
  const anna = jar('anna');
  const first = await visit(anna, link);
  // The link asks to be pressed, so that a program that opens every link does not use it up.
  const on = /href="([^"]*\/auth\/sign-in[^"]*)"/.exec(first.text);
  const came = on ? await visit(anna, new URL(on[1].replaceAll('&amp;', '&'), origin).href) : first;
  assert.equal(came.status, 200, came.text.slice(0, 500));
  const start = () => fetch(`${origin}/api/start`, { headers: { cookie: [...anna].map(([k, v]) => `${k}=${v}`).join('; '), 'x-office-request': '1' } });
  assert.equal((await (await start()).json()).person.name, 'Anna Bell');

  // A link of another program to a file, pressed by somebody who is not signed in: from the sign-in to that same file, with its way back.
  const blank = await fetch(`${origin}/api/blank`, { method: 'POST', headers: { cookie: [...anna].map(([k, v]) => `${k}=${v}`).join('; '), 'x-office-request': '1', 'content-type': 'application/json' }, body: JSON.stringify({ app: 'sheets', name: 'Budget' }) });
  assert.equal(blank.status, 200, await blank.clone().text());
  const { id: made, open: address } = await blank.json();
  const home = 'https://desk.example.org/jobs/7?tab=files#top';
  for (const [asked, back] of [[home, home], ['https://strange.example/', null]]) {
    const later = await visit(jar('anna'), `${address}?back=${encodeURIComponent(asked)}`);
    const to = new URL(later.at);
    assert.deepEqual([later.status, to.origin, to.pathname, to.searchParams.get('app'), to.searchParams.get('file'), to.searchParams.get('back')], [200, origin, '/edit', 'sheets', `/f/${made}/Budget.xlsx`, back]);
    assert.equal(/<meta name="office-back" content="([^"]*)"/.exec(later.text)?.[1] ?? null, back);
  }

  assert.equal(await command(config, { check: true }, say), 0);
  assert.equal(said.at(-1), 'The drive is whole.');
  assert.equal(await command(config, { copy: true }, say), 0);
  const [copy] = fs.readdirSync(config.copies.folder);
  assert.deepEqual(fs.readdirSync(path.join(config.copies.folder, copy)).filter((n) => n !== 'settings').sort(), ['bytes', 'copy.json', 'drive.db', 'people.db']);

  said.length = 0;
  await command(config, { people: true }, say);
  const id = /^([0-9a-f]{64}) {2}Anna Bell/m.exec(said.join('\n'))[1];
  await command(config, { remove: id }, say);
  assert.equal((await start()).status, 401);
  assert.equal((await visit(anna, `${origin}/`)).status, 403);
  await command(config, { 'let-in': id }, say);
  assert.equal((await visit(anna, `${origin}/`)).status, 200);

  await running.close();
  open = false;
  for (let i = 0; i < 2; i += 1) {
    await new Promise((r) => { setTimeout(r, 1100); });
    assert.equal(await command(config, { copy: true }, say), 0);
  }
  const left = fs.readdirSync(config.copies.folder);
  assert.equal(left.length, 2);
  assert.equal(left.includes(copy), false);
  assert.equal(await command(config, { check: true }, say), 0);
});
