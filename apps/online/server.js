// A server with sign-in, put together from its configuration, and what the
// person who runs it can ask for: a copy, a check, an invitation, who is on
// the list, and somebody taken off it.
//
// The drive belongs to one process. When the server runs, a copy and a check
// are asked of it through a file in its data folder, which only whoever may
// write there can put in it.

import { randomBytes } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { setTimeout as wait } from 'node:timers/promises';
import { createOnlineOffice } from '@rutba/office-online';
import { driveStorage } from '@rutba/office-online/drive';
import { memoryLeases, openAccess } from '@rutba/office-online/parts';
import { openIdSignIn, openPeople, trustedProxies } from '@rutba/office-online/signin';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';

const DAY = 24 * 60 * 60 * 1000;
const COPY = /^\d{4}-\d\d-\d\d-\d{6}$/;
const JOIN = /\/join\/([\w-]{43})$/;
const INVITED_DAYS = 7;

/** The whole copies in the folder, oldest first. `copy.json` is written last, so a folder without it was not finished. */
const copiesIn = (folder) => (fs.existsSync(folder) ? fs.readdirSync(folder).filter((n) => COPY.test(n) && fs.existsSync(path.join(folder, n, 'copy.json'))).sort() : []);

/** The drive, the list of people and their settings, in a new folder named for the moment. */
async function copyAll({ config, storage, people, now = Date.now }) {
  if (!config.copies) throw new Error('The configuration has no "copies.folder" to put a copy in.');
  const { folder, keep } = config.copies;
  fs.mkdirSync(folder, { recursive: true, mode: 0o700 });
  const had = copiesIn(folder);
  const stamp = new Date(now()).toISOString();
  const to = path.join(folder, stamp.slice(0, 19).replace('T', '-').replaceAll(':', ''));
  const said = await storage.copy({ to, before: had.length ? path.join(folder, had.at(-1)) : null });
  people.copy(path.join(to, 'people.db'));
  const settings = path.join(config.data, 'settings');
  if (fs.existsSync(settings)) fs.cpSync(settings, path.join(to, 'settings'), { recursive: true });
  fs.writeFileSync(path.join(to, 'copy.json'), `${JSON.stringify({ made: stamp, ...said }, null, 2)}\n`);
  // Never the one just made, and nothing that is not a copy of ours.
  for (const old of copiesIn(folder).slice(0, -keep)) await removeTree(path.join(folder, old));
  return { to, ...said };
}

/** A running server answers what is put in `requests`; anything older than the server is nobody's any more. */
function answering({ data, work, log }) {
  const folder = path.join(data, 'requests');
  fs.mkdirSync(folder, { recursive: true, mode: 0o700 });
  for (const n of fs.readdirSync(folder)) fs.rmSync(path.join(folder, n), { force: true });
  let busy = Promise.resolve();
  let looking = false;
  const look = async () => {
    for (const name of fs.readdirSync(folder).filter((n) => /^[0-9a-f]{16}\.ask$/.test(n))) {
      const at = path.join(folder, name);
      let answer;
      try {
        const asked = JSON.parse(fs.readFileSync(at, 'utf8'));
        fs.rmSync(at);
        if (!Object.hasOwn(work, asked.do)) throw new Error('This server does not know that request.');
        answer = { done: await work[asked.do](asked) };
      } catch (err) {
        answer = { error: err.message };
      }
      const to = path.join(folder, name.replace('.ask', '.answer'));
      fs.writeFileSync(`${to}.part`, JSON.stringify(answer));
      fs.renameSync(`${to}.part`, to);
    }
  };
  const clock = setInterval(() => {
    if (looking) return;
    looking = true;
    busy = look().catch((err) => log(`requests: ${err.message}`)).finally(() => { looking = false; });
  }, 500);
  clock.unref();
  return async () => {
    clearInterval(clock);
    await busy;
  };
}

/** Asks the running server, and waits for its answer. */
async function askServer(data, asked) {
  const at = path.join(data, 'requests', randomBytes(8).toString('hex'));
  fs.writeFileSync(`${at}.part`, JSON.stringify(asked), { mode: 0o600 });
  fs.renameSync(`${at}.part`, `${at}.ask`);
  for (let i = 0; ; i += 1) {
    if (fs.existsSync(`${at}.answer`)) break;
    if (i > 100 && fs.existsSync(`${at}.ask`)) {
      fs.rmSync(`${at}.ask`, { force: true });
      throw new Error('The server did not answer. Is it still running?');
    }
    await wait(100);
  }
  const { done, error } = JSON.parse(fs.readFileSync(`${at}.answer`, 'utf8'));
  fs.rmSync(`${at}.answer`, { force: true });
  if (error) throw new Error(error);
  return done;
}

/** `{ origin, server, office, close }`. `more` is for the tests: a clock and another way to fetch. */
export async function startServer(config, { program, browser, log = console.error, say = console.log, ...more } = {}) {
  for (const folder of [config.files, config.data]) fs.mkdirSync(folder, { recursive: true, mode: 0o700 });
  const leases = memoryLeases();
  const storage = driveStorage({ folder: config.files, leases, ...config.drive, log });
  const undo = [() => storage.close()];
  try {
    const signIn = await openIdSignIn({
      origin: config.origin, data: config.data, providers: config.providers, people: config.people, session: config.session, proxies: config.proxies, limits: config.signInLimits, log,
      admitByLink: config.byLink ? async ({ person, address }) => {
        const secret = JOIN.exec(address)?.[1];
        return Boolean(secret && await storage.invitation({ person, secret }));
      } : null,
      ...more,
    });
    undo.unshift(() => signIn.close());
    const office = await createOnlineOffice({ data: config.data, program, browser, origin: config.origin, identity: signIn.identity, access: openAccess(), storage, leases, callers: config.callers, limits: config.limits, ...(config.source ? { source: config.source } : {}), log });
    undo.unshift(() => office.close());
    signIn.onEnd((person) => office.end(person));

    const copy = () => copyAll({ config, storage, people: signIn.people });
    const stopAnswering = answering({
      data: config.data,
      log,
      work: {
        copy,
        check: () => storage.check(),
        remove: async ({ id }) => {
          const was = signIn.people.person(id);
          const done = signIn.people.putOut(id);
          if (was) await office.end({ issuer: was.issuer, subject: was.subject });
          return done;
        },
      },
    });
    undo.unshift(stopAnswering);

    // Only the proxy, or this computer itself: a request that comes round the proxy came without HTTPS.
    const near = trustedProxies([...config.proxies, '127.0.0.0/8', '::1']);
    const before = async (req, res) => {
      if (near(req.socket.remoteAddress)) return signIn.handle(req, res);
      res.writeHead(403, { 'content-type': 'text/plain; charset=utf-8', connection: 'close' });
      res.end(`This address is for the server's proxy only. Go to ${config.origin}\n`);
      return true;
    };
    const server = await office.listen({ ...config.listen, before });

    for (const said of config.warnings) log(said);
    // A provider that is away now may be back in a minute: that is no reason not to start.
    signIn.look().then((away) => { for (const what of away) log(`Nobody can sign in yet. ${what}`); }, () => {});
    if (config.people.who === 'invited' && !config.byLink && !signIn.people.list().length && !signIn.people.invitations().length) say('Nobody has been invited yet. Make a link for the first person with: --invite "Their name"');

    let clock = null;
    let copying = Promise.resolve();
    if (config.copies?.everyMs) {
      const due = () => {
        const last = copiesIn(config.copies.folder).at(-1);
        const at = last ? fs.statSync(path.join(config.copies.folder, last, 'copy.json')).mtimeMs : 0;
        if (Date.now() - at < config.copies.everyMs) return;
        copying = copy().then(
          (c) => log(`A copy was made in ${c.to}${c.damaged.length ? `. ${c.damaged.length} files are damaged and not in it: run --check` : ''}`),
          (err) => log(`A copy could not be made: ${err.message}`),
        );
      };
      clock = setInterval(due, 10 * 60 * 1000);
      clock.unref();
      due();
    }
    undo.unshift(async () => {
      clearInterval(clock);
      await copying;
    });
    return { origin: config.origin, server, office, signIn, close: async () => { for (const step of undo) await step(); } };
  } catch (err) {
    for (const step of undo) await Promise.resolve(step()).catch(() => {});
    throw err;
  }
}

/** The drive for a moment, or null when a running server has it. */
function drive(config) {
  if (!fs.existsSync(path.join(config.files, 'drive.db'))) throw new Error(`There is no drive in ${config.files} yet.`);
  try {
    return driveStorage({ folder: config.files, ...config.drive });
  } catch (err) {
    if (/^Another server/.test(err.message)) return null;
    throw err;
  }
}

/** One command of the person who runs the server. Answers the code to end with. */
export async function command(config, { copy, check, invite, days, people, remove, 'let-in': letIn }, say = console.log) {
  if (check || copy) {
    const storage = drive(config);
    const list = storage ? openPeople({ data: config.data }) : null;
    try {
      if (check) {
        const wrong = storage ? await storage.check() : await askServer(config.data, { do: 'check' });
        for (const { text } of wrong) say(text);
        say(wrong.length ? `${wrong.length} found.` : 'The drive is whole.');
        return wrong.some((w) => w.what !== 'left-over') ? 1 : 0;
      }
      const made = storage ? await copyAll({ config, storage, people: list }) : await askServer(config.data, { do: 'copy' });
      say(`${made.files} files are copied to ${made.to}`);
      for (const hash of made.damaged) say(`Damaged, so not in the copy: ${hash}`);
      return made.damaged.length ? 1 : 0;
    } finally {
      list?.close();
      storage?.close();
    }
  }

  fs.mkdirSync(config.data, { recursive: true, mode: 0o700 });
  const list = openPeople({ data: config.data });
  try {
    if (invite !== undefined) {
      if (config.people.who !== 'invited') throw new Error('Invitations are for a server where "people.who" is "invited".');
      const many = days === undefined ? INVITED_DAYS : Number(days);
      if (!Number.isInteger(many) || many < 1 || many > 90) throw new Error('--days is a whole number from 1 to 90.');
      const made = list.invite({ label: invite, until: Date.now() + many * DAY });
      say(`Send this link to ${invite || 'the person'}. It lets one person in, once, until ${new Date(made.until).toISOString().slice(0, 16).replace('T', ' ')} UTC:`);
      say(`${config.origin}/auth/invite/${made.secret}`);
      say(`To withdraw it: --remove ${made.id}`);
      return 0;
    }
    if (remove !== undefined) {
      if (list.withdraw(remove)) say('The invitation is withdrawn.');
      else if (list.person(remove)) {
        const running = fs.existsSync(path.join(config.files, 'drive.db')) ? drive(config) : undefined;
        running?.close();
        // The server is asked, when it runs, so that what they have open is let go at once.
        if (running === null) await askServer(config.data, { do: 'remove', id: remove });
        else list.putOut(remove);
        say('They are signed out and may not come in again. Their files are kept.');
      } else throw new Error(`Nobody and no invitation has the id ${remove}. See --people.`);
      return 0;
    }
    if (letIn !== undefined) {
      if (!list.letIn(letIn)) throw new Error(`Nobody has the id ${letIn}. See --people.`);
      say('They may come in again.');
      return 0;
    }
    if (people) {
      for (const p of list.list()) say(`${p.id}  ${p.name}  ${p.issuer}  last here ${new Date(p.seen).toISOString().slice(0, 10)}${p.out ? '  taken off' : ''}`);
      for (const i of list.invitations()) say(`${i.id}  invitation for ${i.label || 'somebody'}, until ${new Date(i.until).toISOString().slice(0, 10)}`);
      return 0;
    }
    throw new Error('There is nothing to do.');
  } finally {
    list.close();
  }
}
