// The configuration file of a server with sign-in: read, checked and turned
// into what the parts take. docs/ONLINE-SERVER.md lists every name in it.
//
// A name that is not known, a value that makes no sense and a set-up that is
// not safe are all refused, together, each with what to do about it.

import fs from 'node:fs';
import path from 'node:path';
import { isIP } from 'node:net';
import { callersFrom } from '@rutba/office-online/callers';
import { isLoopback, providerAddress } from '@rutba/office-online/signin';

const GB = 1024 ** 3;
const UNITS = { MB: 1024 ** 2, GB, TB: 1024 ** 4 };
const HOUR = 60 * 60 * 1000;

const KNOWN = {
  '': ['address', 'listen', 'proxy', 'files', 'data', 'people', 'signIn', 'session', 'drive', 'copies', 'callers', 'limits', 'source'],
  listen: ['host', 'port'],
  people: ['who', 'claim', 'value', 'byLink'],
  signIn: ['name', 'issuer', 'client', 'secretFile', 'secretEnv', 'scope', 'hosts'],
  session: ['idleHours', 'days'],
  drive: ['perPerson', 'versions'],
  copies: ['folder', 'everyHours', 'keep'],
  limits: ['file', 'engines', 'engineMemory', 'signIns', 'wrongLinks'],
};

/** Everything wrong with the file, one to a line. */
export class ConfigError extends Error {
  constructor(file, wrong) {
    super(`The configuration in ${file} cannot be used:\n${wrong.map((w) => `  - ${w}`).join('\n')}`);
    this.wrong = wrong;
  }
}

const isObject = (v) => Boolean(v) && typeof v === 'object' && !Array.isArray(v);
const within = (outer, inner) => {
  const way = path.relative(outer, inner);
  return way === '' || (!way.startsWith('..') && !path.isAbsolute(way));
};
/** Where a folder really is, as far as it exists: a link must not hide that two are the same. */
function real(folder) {
  let at = folder;
  const rest = [];
  while (!fs.existsSync(at) && path.dirname(at) !== at) {
    rest.unshift(path.basename(at));
    at = path.dirname(at);
  }
  return path.join(fs.existsSync(at) ? fs.realpathSync.native(at) : at, ...rest);
}

/** `file` is the path of the configuration, `env` where a secret kept in the environment is. */
export function readConfig(file, { env = process.env } = {}) {
  const full = path.resolve(file);
  let text;
  try {
    text = fs.readFileSync(full, 'utf8');
  } catch (err) {
    throw new Error(`The configuration file cannot be read: ${full} (${err.code})`);
  }
  let given;
  try {
    given = JSON.parse(text.replace(/^\uFEFF/, ''));
  } catch (err) {
    // The parser's own message quotes the file, which may hold what should not be in a log.
    const at = /line \d+ column \d+/.exec(err.message)?.[0];
    throw new ConfigError(full, [`it is not JSON${at ? ` (${at})` : ''}`]);
  }
  const wrong = [];
  const warnings = [];
  const say = (what) => { wrong.push(what); };
  if (!isObject(given)) throw new ConfigError(full, ['it must be one object, in { }']);

  const names = (of, where, value) => {
    for (const name of Object.keys(value)) {
      if (KNOWN[of].includes(name)) continue;
      if (/secret/i.test(name)) say(`"${where}${name}": a secret is not written in this file. Put it in a file of its own and name that with "secretFile", or in the environment and name that with "secretEnv"`);
      else say(`"${where}${name}" is not a setting. Here there can be: ${KNOWN[of].join(', ')}`);
    }
  };
  const part = (name) => {
    const value = given[name] ?? {};
    if (!isObject(value)) {
      say(`"${name}" must be an object, in { }`);
      return {};
    }
    names(name, `${name}.`, value);
    return value;
  };
  const number = (value, what, { least = 1, most, usual, whole = true }) => {
    if (value === undefined) return usual;
    if (typeof value === 'number' && value >= least && value <= most && (!whole || Number.isInteger(value))) return value;
    say(`"${what}" must be a ${whole ? 'whole ' : ''}number from ${least} to ${most}`);
    return usual;
  };
  const size = (value, what, usual) => {
    if (value === undefined) return usual;
    const m = /^(\d+(?:\.\d+)?) ?(MB|GB|TB)$/.exec(value);
    const bytes = m ? Math.round(Number(m[1]) * UNITS[m[2]]) : 0;
    if (Number.isSafeInteger(bytes) && bytes > 0) return bytes;
    say(`"${what}" must be a size like "500 MB" or "10 GB"`);
    return usual;
  };
  const string = (value, what, { needed = false } = {}) => {
    if (typeof value === 'string' && value.trim()) return value.trim();
    if (value !== undefined || needed) say(`"${what}" ${value === undefined ? 'is missing' : 'must be a piece of text'}`);
    return null;
  };
  const strings = (value, what) => {
    if (value === undefined) return [];
    if (Array.isArray(value) && value.every((v) => typeof v === 'string' && v)) return value;
    say(`"${what}" must be a list of texts, in [ ]`);
    return [];
  };
  const folder = (value, what, needed) => {
    const said = string(value, what, { needed });
    return said && path.resolve(path.dirname(full), said);
  };

  names('', '', given);

  // ---- where it is
  const address = string(given.address, 'address', { needed: true });
  let origin = null;
  let site = null;
  if (address) {
    try { site = new URL(address); } catch { say('"address" must be a full address, such as "https://office.example.org"'); }
    if (site) {
      origin = site.origin;
      if (!/^https?:$/.test(site.protocol) || (address !== origin && address !== `${origin}/`)) say('"address" must be a scheme and a host with nothing after, such as "https://office.example.org"');
      else if (site.protocol !== 'https:' && !isLoopback(site.hostname)) say(`"address" must start with https://. Over plain http, whoever is on the way can read a person's session and files`);
    }
  }
  const listen = part('listen');
  const host = string(listen.host, 'listen.host') || '127.0.0.1';
  const port = number(listen.port, 'listen.port', { least: 0, most: 65535, usual: 8790 });
  const proxies = strings(given.proxy, 'proxy');
  for (const one of proxies) {
    const [ip, bits, more] = one.split('/');
    const kind = isIP(ip);
    if (!kind || more !== undefined || (bits !== undefined && !(/^\d{1,3}$/.test(bits) && Number(bits) > 0 && Number(bits) <= (kind === 4 ? 32 : 128)))) say(`"proxy": ${JSON.stringify(one)} must be an IP address, or a range such as "10.0.0.0/8". A range of everything is no range`);
  }
  const near = isLoopback(host) || host === '::1';
  if (site?.protocol === 'https:' && !proxies.length) say(`"proxy" is missing. This program has no HTTPS of its own: name the address the reverse proxy calls from, "127.0.0.1" when it is on this computer. Only the proxy and this computer are answered, and its word is taken for who is asking`);
  else if (site?.protocol === 'http:' && !near) say('"address" is for this computer only, so "listen.host" must be 127.0.0.1');

  // ---- where things are kept
  const files = folder(given.files, 'files', true);
  const data = folder(given.data, 'data', true);
  const copying = part('copies');
  const copiesIn = folder(copying.folder, 'copies.folder', given.copies !== undefined);
  const kept = [['files', files], ['data', data], ['copies.folder', copiesIn]].filter(([, at]) => at).map(([name, at]) => [name, real(at)]);
  for (const [i, [a, first]] of kept.entries()) {
    for (const [b, second] of kept.slice(i + 1)) {
      if (within(first, second) || within(second, first)) say(`"${a}" and "${b}" must be two folders, and neither inside the other`);
    }
  }

  // ---- who may come in
  const people = part('people');
  const who = people.who ?? 'invited';
  if (!['invited', 'claim', 'anybody'].includes(who)) say('"people.who" must be "invited", "claim" or "anybody"');
  if (who === 'claim') {
    string(people.claim, 'people.claim', { needed: true });
    const values = [people.value].flat();
    if (!values.length || !values.every((v) => ['string', 'number', 'boolean'].includes(typeof v) && v !== '')) say('"people.value" must be the value the claim has to have, or a list of them');
  } else if (people.claim !== undefined || people.value !== undefined) say('"people.claim" and "people.value" only go with "people.who": "claim"');
  if (people.byLink !== undefined && typeof people.byLink !== 'boolean') say('"people.byLink" must be true or false');
  if (people.byLink !== undefined && who !== 'invited') say('"people.byLink" only goes with "people.who": "invited"');

  // ---- sign-in
  const list = given.signIn;
  if (!Array.isArray(list) || !list.length) say('"signIn" must be a list, in [ ], of at least one provider with "issuer" and "client". A server with a configuration file always has sign-in');
  const providers = (Array.isArray(list) ? list : []).map((one, i) => {
    const at = `signIn[${i}].`;
    if (!isObject(one)) {
      say(`"signIn[${i}]" must be an object, in { }`);
      return {};
    }
    names('signIn', at, one);
    const issuer = string(one.issuer, `${at}issuer`, { needed: true });
    if (issuer) try { providerAddress(issuer, `${at}issuer`); } catch (err) { say(`"${at}issuer": ${err.message}`); }
    const out = { issuer, client: string(one.client, `${at}client`, { needed: true }), hosts: strings(one.hosts, `${at}hosts`) };
    const name = string(one.name, `${at}name`);
    if (name) out.name = name;
    const scope = string(one.scope, `${at}scope`);
    if (scope) out.scope = scope;
    const secretFile = folder(one.secretFile, `${at}secretFile`);
    const secretEnv = string(one.secretEnv, `${at}secretEnv`);
    if (secretFile && secretEnv) say(`"${at}secretFile" and "${at}secretEnv": give one of them`);
    else if (secretFile) {
      try {
        out.secret = fs.readFileSync(secretFile, 'utf8').trim();
        if (!out.secret) say(`"${at}secretFile": ${secretFile} is empty`);
        if (process.platform !== 'win32' && fs.statSync(secretFile).mode & 0o007) warnings.push(`Everybody on this computer can read ${secretFile}.`);
      } catch (err) {
        say(`"${at}secretFile": ${secretFile} cannot be read (${err.code})`);
      }
    } else if (secretEnv) {
      out.secret = env[secretEnv]?.trim();
      if (!out.secret) say(`"${at}secretEnv": the environment has no ${secretEnv}`);
    }
    return out;
  });
  const issuers = providers.map((p) => p.issuer?.replace(/\/$/, '')).filter(Boolean);
  if (new Set(issuers).size !== issuers.length) say('"signIn" has the same issuer twice');

  // ---- whose pages may send people here
  const callers = strings(given.callers, 'callers');
  for (const one of callers) try { callersFrom([one]); } catch (err) { say(`"callers": ${err.message.replace(/^callers: /, '')}`); }

  const session = part('session');
  const drive = part('drive');
  const limits = part('limits');
  const out = {
    file: full,
    warnings,
    origin,
    listen: { host, port },
    proxies,
    files,
    data,
    people: who === 'claim' ? { who, claim: people.claim, value: people.value } : { who },
    byLink: people.byLink === true,
    providers,
    callers,
    session: {
      idleMs: number(session.idleHours, 'session.idleHours', { least: 0.25, most: 24 * 90, usual: 12, whole: false }) * HOUR,
      mostMs: number(session.days, 'session.days', { least: 0.25, most: 90, usual: 7, whole: false }) * 24 * HOUR,
    },
    drive: {
      total: drive.perPerson === 'no limit' ? null : size(drive.perPerson, 'drive.perPerson', 10 * GB),
      ...(drive.versions === undefined ? {} : { keeps: number(drive.versions, 'drive.versions', { most: 1000 }) }),
    },
    copies: given.copies === undefined ? null : {
      folder: copiesIn,
      everyMs: number(copying.everyHours, 'copies.everyHours', { least: 0, most: 24 * 14, usual: 24, whole: false }) * HOUR,
      keep: number(copying.keep, 'copies.keep', { most: 1000, usual: 14 }),
    },
    limits: {
      ...(limits.file === undefined ? {} : { file: size(limits.file, 'limits.file') }),
      ...(limits.engines === undefined ? {} : { engines: number(limits.engines, 'limits.engines', { most: 10000 }) }),
      ...(limits.engineMemory === undefined ? {} : { engineMemory: size(limits.engineMemory, 'limits.engineMemory') }),
    },
    signInLimits: {
      ...(limits.signIns === undefined ? {} : { signIns: number(limits.signIns, 'limits.signIns', { most: 100000 }) }),
      ...(limits.wrongLinks === undefined ? {} : { wrongLinks: number(limits.wrongLinks, 'limits.wrongLinks', { most: 1000 }) }),
    },
    source: string(given.source, 'source'),
  };
  if (limits.file !== undefined && out.limits.file > 2 * GB) say('"limits.file" can be 2 GB at most');
  if (wrong.length) throw new ConfigError(full, wrong);
  return out;
}
