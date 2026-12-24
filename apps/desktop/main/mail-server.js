// Which Authentication-Results headers are the account's own mail server's.
//
// A reader may rely only on the headers its own server wrote (RFC 8601,
// sections 4.1 and 5): anyone can put one in a message they send. No provider
// has to say what its server calls itself, so it is learnt from the mail
// fetched from it. Until enough mail agrees nothing is learnt, and no header
// vouches for a sender.

import { withoutTrailing } from '@rutba/mailbox/mime';

/** How many of the newest fetched Inbox messages are looked at. */
const SAMPLE = 200;
/** What a name needs before it is believed: messages, share of them, From domains and days. */
const ENOUGH = 20;
const SHARE = 0.9;
const DOMAINS = 10;
const DAYS = 3;

const KEY = 'mail.servers';

/** A header's value without its comments and quoted words, which may hold anything. */
export function bare(value) {
  let out = '';
  let depth = 0;
  let quoted = false;
  const text = String(value || '');
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (c === '\\') { i++; continue; }
    if (quoted) { if (c === '"') quoted = false; continue; }
    if (c === '(') depth++;
    else if (c === ')' && depth) depth--;
    else if (depth) continue;
    else if (c === '"') quoted = true;
    else out += c;
  }
  return out;
}

/** A message's Authentication-Results headers, the topmost first. */
export const resultHeaders = (message) => (message?.headers || [])
  .filter((h) => String(h.key || h.name || '').toLowerCase() === 'authentication-results');

/** The name a header's writer gave itself; '' where it gave none, as Microsoft's servers do. */
function idOf(header) {
  const first = bare(header.value).split(';')[0];
  if (first.includes('=')) return '';
  return withoutTrailing((first.trim().split(/\s+/)[0] || '').toLowerCase(), '.');
}

/** The domain a server name sits under, or null where that would be a suffix anyone can register under. */
function parentOf(id) {
  const dot = String(id || '').indexOf('.');
  const rest = dot > 0 ? id.slice(dot + 1) : '';
  return rest.includes('.') && !/^(com|co|net|org|gov|edu|ac|or|ne|gen|gob)\.[a-z]{2}$/.test(rest) ? rest : null;
}

/**
 * The names at the top of a message: the topmost header's, and those of the
 * headers straight below it under the same domain (one header per check, as
 * iCloud writes them). [] where there is no header at all.
 */
export function stampOf(message) {
  const ids = resultHeaders(message).map(idOf);
  if (!ids.length) return [];
  const run = [ids[0]];
  const parent = parentOf(ids[0]);
  while (parent && parentOf(ids[run.length]) === parent && !run.includes(ids[run.length])) run.push(ids[run.length]);
  return run;
}

/*
 * A learnt name is one of:
 *   'mx.example.com'   that server
 *   '*.example.com'    any one server under the domain
 *   '+a.x.com,b.x.com' several headers, one for each of these names
 *   'none'             the server writes no header
 */
function covers(name, stamp) {
  if (name === 'none') return !stamp.length;
  if (name[0] === '+') {
    const list = name.slice(1).split(',');
    return stamp.length > 1 && stamp.every((id) => list.includes(id));
  }
  if (name.startsWith('*.')) return stamp.length === 1 && stamp[0].endsWith(name.slice(1));
  return stamp.length === 1 && stamp[0] === name;
}

/**
 * The headers of a message that its account's server wrote, given the names
 * learnt for that server: the topmost one (or the topmost few, one per check).
 * None where the top is not the server's, or where the same name is found
 * again lower down.
 */
export function trustedHeaders(message, names) {
  const rows = resultHeaders(message);
  const ids = rows.map(idOf);
  const top = ids[0];
  if (top === undefined) return [];
  for (const name of names) {
    if (name === 'none') continue;
    if (name[0] === '+') {
      const list = name.slice(1).split(',');
      if (!list.includes(top)) continue;
      let n = 1;
      while (n < ids.length && list.includes(ids[n]) && !ids.slice(0, n).includes(ids[n])) n++;
      return ids.slice(n).some((id) => parentOf(id) === parentOf(top)) ? [] : rows.slice(0, n);
    }
    const under = name.startsWith('*.') ? (id) => id.endsWith(name.slice(1)) : (id) => id === name;
    if (under(top)) return ids.slice(1).some(under) ? [] : [rows[0]];
  }
  return [];
}

/** Whether a message came from a file rather than from the server: its headers vouch for nothing. */
export const isImported = (message) => Boolean(message?.imported) || ['pst', 'msg', 'olm', 'mbox'].includes(message?.source);

/** The names a sample could be learnt as, the narrower first. */
function candidates(entries) {
  const stacks = new Map();
  const exact = new Set();
  const families = new Set();
  for (const { stamp } of entries) {
    const parent = parentOf(stamp[0]);
    if (stamp.length > 1) stacks.set(parent, [...(stacks.get(parent) || []), stamp]);
    else if (stamp.length) {
      exact.add(stamp[0]);
      if (parent) families.add('*.' + parent);
    }
  }
  // Of a stack's names, those in at least half of its messages.
  const listed = [...stacks.values()].map((stamps) => {
    const count = new Map();
    for (const id of stamps.flat()) count.set(id, (count.get(id) || 0) + 1);
    return '+' + [...count].filter(([, n]) => n >= stamps.length / 2).map(([id]) => id).sort().join(',');
  });
  return [...listed, ...exact, ...families, 'none'];
}

function passes(entries, name) {
  const hit = entries.filter((e) => covers(name, e.stamp));
  return hit.length >= ENOUGH && hit.length >= SHARE * entries.length
    && new Set(hit.map((e) => e.domain)).size >= DOMAINS && new Set(hit.map((e) => e.day)).size >= DAYS;
}

/**
 * The names learnt so far, with what a newer sample adds. Old names stay, for
 * the mail that carries them. A new one has to pass the same test on the mail
 * since a learnt one was last at the top.
 *
 * @param {string[]} names what was learnt before
 * @param {{ stamp: string[], domain: string, day: string }[]} entries the newest first
 */
export function learnNames(names, entries) {
  if (!names.length) {
    const found = candidates(entries).find((name) => passes(entries, name));
    return found === undefined ? names : [found];
  }
  const known = entries.findIndex((e) => names.some((name) => covers(name, e.stamp)));
  const since = known < 0 ? entries : entries.slice(0, known);
  const fresh = (name) => name !== 'none' && !names.includes(name);
  const found = candidates(since).find((name) => fresh(name) && passes(since, name))
    // Several receiving servers taking turns, none of them enough by itself now: the domain they share.
    ?? (names.some((old) => passes(entries, old)) ? undefined : candidates(entries).find((name) => fresh(name)
      && name.startsWith('*.') && names.some((old) => old.endsWith(name.slice(1))) && passes(entries, name)));
  return found === undefined ? names : [...names.filter((name) => name !== 'none'), found];
}

/**
 * What is learnt for each account, kept in the settings with the incoming host
 * it was learnt from: another host starts again.
 *
 * @param {{ settings: object, store: object, account: (id: string) => object|null, now?: () => number }} o
 */
export function createServerNames({ settings, store, account, now = Date.now }) {
  // Each account's messages already looked at, for this run.
  const looked = new Map();
  const hostOf = (accountId) => String(account(accountId)?.imap?.host || '').trim().toLowerCase();
  const keptFor = (accountId) => (settings.get(KEY, null) || {})[accountId] || null;

  /** The names learnt for an account's server; [] while none is. */
  function namesFor(accountId) {
    const kept = keptFor(accountId);
    return kept && kept.host === hostOf(accountId) ? kept.names : [];
  }

  /** Learn from the newest mail fetched into an account's Inbox. */
  async function learn(accountId) {
    const host = hostOf(accountId);
    if (!host) return;
    const before = keptFor(accountId);
    // Mail kept from an earlier host says nothing about this one.
    const kept = before?.host === host ? before : { host, since: before ? new Date(now()).toISOString() : null, names: [] };
    const inbox = (store.folders(accountId) || []).find((f) => f.role === 'inbox')?.path || 'INBOX';
    const rows = store.list(accountId, inbox, { limit: 1e7 }).rows
      .filter((r) => r.uid != null && r.source === 'imap' && (!kept.since || r.date > kept.since))
      .sort((a, b) => b.uid - a.uid).slice(0, SAMPLE);
    let names = kept.names;
    if (rows.length >= ENOUGH) {
      const earlier = looked.get(accountId);
      const seen = new Map();
      let read = 0;
      for (const row of rows) {
        const id = `${host} ${row.id}`;
        if (earlier?.has(id)) { seen.set(id, earlier.get(id)); continue; }
        const message = store.get(accountId, inbox, row.id);
        seen.set(id, message && !isImported(message)
          ? { stamp: stampOf(message), domain: String(row.from?.address || '').toLowerCase().split('@').pop(), day: String(row.date || '').slice(0, 10) }
          : null);
        // A first look reads every message of the sample: the app is let breathe between.
        if (++read % 10 === 0) await new Promise((resolve) => setImmediate(resolve));
      }
      looked.set(accountId, seen);
      names = learnNames(kept.names, [...seen.values()].filter(Boolean));
    }
    // The host is written down at once, so that a change of it is seen.
    if (before !== kept || names !== kept.names) {
      settings.set(KEY, { ...(settings.get(KEY, null) || {}), [accountId]: { ...kept, names } });
    }
  }

  /** For `deliverTest` alone: names taken as learnt, without the mail they are learnt from. */
  const stand = (accountId, names) => settings.set(KEY, { ...(settings.get(KEY, null) || {}), [accountId]: { host: hostOf(accountId), since: null, names } });

  return { namesFor, learn, stand };
}
