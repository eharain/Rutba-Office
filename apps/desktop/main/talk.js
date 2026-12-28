// Talk: calls and messages with the people you are in contact with (owner,
// 2026-10-20, D-2026-10-20-11 and -12: "the calls we only allow between
// contacts that are established on both sides", "the Rutba sign in to begin
// with", "for calls lets assume we have few TURN servers and we can give user
// to choose from or let us choose one of them and to begin with one of user
// hosts the TURN for their own").
//
// The introducer (workers/introducer) is the one server this talks to: it
// knows who you are from your Rutba sign-in, who your contacts are, who is
// online, and passes a call's set-up between the two computers. The call
// itself goes straight between them, or through a relay, end to end. Messages
// go through the introducer: it holds each one, encrypted with its own key and
// so readable by it, until the other person's app confirms it, and for 30 days
// at most. This service holds
// the one connection for every window, keeps your messages on this computer,
// and hands each window what the introducer says.
//
// Inviting someone (owner, 2026-10-21, D-2026-10-21-27 and -28): asking an
// address to be in contact also emails it, from the person's own Mail account
// when they have one, else from Rutba (no-reply@rutba.io, with a daily and a
// weekly limit the introducer keeps), and the person sees which it was. Or
// they make an invitation link and send it over any channel of their own.
// Either way the email or the link opens Talk on the invitation, or, for a
// friend without Rutba Office, a page where a Rutba account is enough to
// accept.
//
// Nothing connects until you sign in, and only to the introducer. Signing in
// is Rutba's own, in the browser (talk-signin.js, workers/introducer
// docs/SIGN-IN.md): the access token goes to the introducer, refreshed before
// it runs out with the refresh token kept beside it; a token can still be
// given outright for a test or self-run introducer.

import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { ISSUER, signInWithBrowser, refreshTokens, revoke, expiresAt } from './talk-signin.js';
import { talkMail } from './talk-mail.js';
import { createConversations, groupKey, CAN } from './talk-conversations.js';
import { createMeetings } from './talk-meetings.js';
import { createServers } from './talk-servers.js';
import { createNotify } from './talk-notify.js';

export const SERVER_KEY = 'talk.server';
export const DEFAULT_SERVER = 'wss://introducer.rutba.io/ws';
const TOKEN_SECRET = 'talk.token';
const REFRESH_SECRET = 'talk.refresh';
/** Where Rutba sign-in is: auth.rutba.io, or a stand-in under the checks. */
const ISSUER_KEY = 'talk.issuer';
/** How long before its end an access token is renewed. */
const RENEW_BEFORE = 5 * 60 * 1000;
const OWN_RELAY_KEY = 'talk.ownRelay';
const OWN_RELAY_SECRET = 'talk.ownRelay.credential';
const RELAY_CHOICE_KEY = 'talk.relay';
const PRESENCE_KEY = 'talk.presence';
/** Whether Talk connects when Office starts (on unless turned off), and whether a call makes a sound (the same). */
export const START_KEY = 'talk.start';
export const RING_KEY = 'talk.ring';
/** The ring chosen and its volume in per cent (B14): kept as they are given, read through ring.js's ringOptions. */
export const RING_TONE_KEY = 'talk.ringTone';
export const RING_VOLUME_KEY = 'talk.ringVolume';
const RING_TONES = ['rise', 'bell', 'pulse', 'soft'];
/** Whether the person has been told, once, that Talk connects as Office starts and where that is changed (B14). */
export const START_TOLD_KEY = 'talk.start-told';
/** The people blocked from this copy, by the name they had then: { [id]: { name, email } }. The introducer keeps who is blocked; an older one says ids only. */
const BLOCKED_KEY = 'talk.blocked-people';
const BLOCKED_CAP = 500;
/** How each request was told to its person: { [requestId]: { by, from?, sent, reason? } }, the introducer knows only Rutba's. */
const TOLD_KEY = 'talk.told';
const TOLD_CAP = 500;
/** The addresses seen using Talk here (contacts, people who asked, invitations opened), so Connect can be offered for them. */
const KNOWN_KEY = 'talk.known';
const KNOWN_CAP = 2000;
/** People invited by email at once: what the introducer takes from one person in a day. */
export const INVITE_BATCH = 20;
/** A note the introducer keeps with a request is cut there. */
const NOTE_CAP = 300;
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
/** How long an answer to a question put to the introducer is waited for. */
const ASK_MS = 15000;
/** Asking with Rutba's email waits for the email to be decided: up to 20 s on a slow relay. */
const ASK_MAIL_MS = 30000;
/**
 * Where a friend without Rutba Office gets it (D-2026-10-21-28). On
 * office.rutba.io, not rutba.tech like the other links: this page reads
 * `?invite=` and keeps the invitation for them; the one on rutba.tech does not.
 */
export const DOWNLOAD_URL = 'https://office.rutba.io/download';
const BACKOFF = [2, 4, 8, 15, 30];
const HISTORY_CAP = 5000;

/**
 * @param {object} o
 * @param {object} o.stores the settings and the secrets
 * @param {(event: string, payload: object) => void} o.broadcast to every window
 * @param {string} o.dataDir where the messages are kept
 * @param {(url: string) => WebSocket} [o.connect] how a connection is made (the checks hand in their own)
 * @param {(url: string) => Promise<void>|void} [o.openBrowser] opens the system browser, for the sign-in
 * @param {boolean} [o.testServers] whether a server address and a sign-in token may be given outright (the window
 *   checks and the screens build only). A copy in use has no place to give a server: it signs in with Rutba and
 *   goes to Rutba's introducer, which says what other servers there are (the owner, 22 Nov 2026).
 */
export function createTalkService({ stores, broadcast, dataDir, connect = (url) => new WebSocket(url), openBrowser = null, testServers = false, fetchImpl = (...a) => fetch(...a), mail = null, sendEvent = () => {}, door = undefined }) {
  const settings = stores.settings;
  const secrets = stores.secrets;
  let socket = null;
  let retry = 0;
  let retryTimer = null;
  let wanted = false;
  /** The sign-in waiting for the browser, if one is: what stops it, and the address the browser was opened at. */
  let signingIn = null;
  let state = { phase: 'signed-out', me: null, contacts: [], requests: { incoming: [], outgoing: [] }, blocked: [], relays: [], invites: [], mailAllowance: null, error: '', testServers };
  /** What the introducer said it knows, in its welcome (as this Office says in its hello): none of it from one before these words. */
  let introducerCan = [];
  // An address typed into an earlier Office (up to 2.26.1 the sign-in had a box for one) is not kept by a copy in use, and
  // the token that went with it is forgotten rather than shown to Rutba's introducer.
  if (!testServers && settings.get(SERVER_KEY, DEFAULT_SERVER) !== DEFAULT_SERVER) {
    settings.set(SERVER_KEY, DEFAULT_SERVER);
    secrets.delete(TOKEN_SECRET);
    secrets.delete(REFRESH_SECRET);
  }

  const tell = () => broadcast?.('talk:state', snapshot());
  const snapshot = () => {
    const told = settings.get(TOLD_KEY, {}) || {};
    // Each request with how its person was told, as the asker sees it.
    const outgoing = state.requests.outgoing.map((r) => ({ ...r, told: told[r.id] || null }));
    return { ...state, ...conversations.snapshot(), ...meetings.snapshot(), requests: { ...state.requests, outgoing }, server: settings.get(SERVER_KEY, DEFAULT_SERVER), relay: relayChoice(), presence: settings.get(PRESENCE_KEY, 'online'), startWithOffice: settings.get(START_KEY, true) !== false, ring: settings.get(RING_KEY, true) !== false, ringTone: settings.get(RING_TONE_KEY, 'rise'), ringVolume: settings.get(RING_VOLUME_KEY, 100), startTold: settings.get(START_TOLD_KEY, false) === true, blockedPeople: blockedPeople() };
  };

  /* ── the people blocked, with the names they are known by ─────────── */

  const blockedNames = () => { const all = settings.get(BLOCKED_KEY, {}); return all && typeof all === 'object' && !Array.isArray(all) ? all : {}; };
  /** Each person blocked, for the screen that shows them: the name the introducer gives, else the one they had here when blocked. */
  const blockedPeople = () => {
    const names = blockedNames();
    return state.blocked.map((id) => ({ id, name: names[id]?.name || '', email: names[id]?.email || '' }));
  };
  /** Names learnt for people who are blocked; a name already kept is replaced only by one that says something. */
  const rememberBlocked = (people) => {
    const all = { ...blockedNames() };
    let changed = false;
    for (const p of people) {
      if (!p?.id) continue;
      const had = all[p.id] || {};
      const next = { name: String(p.name || had.name || '').slice(0, 200), email: String(p.email || had.email || '').slice(0, 320) };
      if (next.name !== had.name || next.email !== had.email) { all[p.id] = next; changed = true; }
    }
    // Only people still blocked are kept.
    const blocked = new Set(state.blocked);
    for (const id of Object.keys(all)) if (!blocked.has(id) && !people.some((p) => p?.id === id)) { delete all[id]; changed = true; }
    const ids = Object.keys(all);
    for (const id of ids.slice(0, Math.max(0, ids.length - BLOCKED_CAP))) { delete all[id]; changed = true; }
    if (changed) settings.set(BLOCKED_KEY, all);
  };
  /** A person as this copy knows them: a contact, or someone in one of the person's groups. */
  const personOf = (id) => {
    const c = state.contacts.find((x) => x.id === id);
    if (c) return { id, name: c.name || c.email || '', email: c.email || '' };
    for (const g of conversations.groups()) {
      const m = (g.members || []).find((x) => x.id === id);
      if (m) return { id, name: m.name || '', email: '' };
    }
    return { id, name: '', email: '' };
  };
  /** A group as a notification names it: its own name, or the others in it by their first names. */
  const groupOf = (id) => {
    const g = conversations.groups().find((x) => x.id === id);
    const others = (g?.members || []).filter((m) => m.id !== state.me?.id).map((m) => String(m.name || '').split(/\s+/)[0]).filter(Boolean);
    return { id, name: g?.name || others.join(', ') };
  };
  // What is worth a notification, told with names (talk-notify.js). Talk itself shows none.
  const notify = createNotify({ broadcast, person: (id) => { const p = personOf(id); return { id, name: p.name }; }, group: groupOf });
  const keepTold = (requestId, told) => {
    const all = { ...(settings.get(TOLD_KEY, {}) || {}), [requestId]: { ...told, at: Date.now() } };
    const ids = Object.keys(all).sort((a, b) => all[a].at - all[b].at);
    for (const id of ids.slice(0, Math.max(0, ids.length - TOLD_CAP))) delete all[id];
    settings.set(TOLD_KEY, all);
  };

  /* ── questions put to the introducer, and their answers ──────────── */

  // Each waits for the answer that names its ref (or, for an answer that
  // carries none, the first of its type), or for a refusal of what it sent.
  // A question whose answer's type is also said to other people (a group or
  // a meeting that changed) passes a `match` that takes only its own ref, so
  // somebody else's change never answers it.
  const asking = [];
  let refs = 0;
  const answerOf = (msg) => {
    // A refusal that names a ref answers that question and no other of its kind.
    const i = asking.findIndex((a) => (msg.type === 'error' ? a.sent === msg.for && (msg.ref == null || msg.ref === a.ref) : a.match(msg)));
    if (i < 0) return;
    const [a] = asking.splice(i, 1);
    clearTimeout(a.timer);
    a.resolve(msg.type === 'error' ? { error: msg.code || 'server', next: msg.next ?? null, left: msg.left ?? null, most: msg.most ?? null, starter: msg.starter ?? null, who: msg.who ?? null } : msg);
  };
  /** Sends `msg` and answers with what the introducer said: the answer, or { error: code }. */
  const ask = (msg, answer, match = null, waitMs = ASK_MS) => new Promise((resolve) => {
    const ref = `r${++refs}`;
    const a = { sent: msg.type, ref, resolve, match: (m) => m.type === answer && (match ? match(m, ref) : m.ref == null || m.ref === ref) };
    a.timer = setTimeout(() => { const i = asking.indexOf(a); if (i >= 0) asking.splice(i, 1); resolve({ error: 'no-answer' }); }, waitMs);
    a.timer.unref?.();
    asking.push(a);
    try {
      send({ ...msg, ref });
    } catch {
      asking.splice(asking.indexOf(a), 1);
      clearTimeout(a.timer);
      resolve({ error: 'offline' });
    }
  });
  const leaveAsking = () => { for (const a of asking.splice(0)) { clearTimeout(a.timer); a.resolve({ error: 'offline' }); } };

  /* ── the messages kept here, a file per contact ───────────────────── */

  const folder = () => (state.me ? path.join(dataDir, crypto.createHash('sha256').update(String(state.me.id)).digest('hex').slice(0, 24)) : null);
  const fileFor = (contactId) => path.join(folder(), `${crypto.createHash('sha256').update(String(contactId)).digest('hex').slice(0, 24)}.json`);
  // Sealed with the profile's key while it has a password (stores.vault, profiles.js).
  const vault = stores.vault || null;
  vault?.cover(dataDir);
  const readHistory = (contactId) => {
    if (!folder()) return [];
    if (vault) { const list = vault.readJson(fileFor(contactId), []); return Array.isArray(list) ? list : []; }
    try { return JSON.parse(fs.readFileSync(fileFor(contactId), 'utf8')); } catch { return []; }
  };
  const keep = (contactId, entry) => {
    if (!folder()) return;
    const list = readHistory(contactId).filter((m) => m.id !== entry.id);
    list.push(entry);
    writeHistory(contactId, list);
  };
  const writeHistory = (contactId, list) => {
    if (!folder()) return;
    fs.mkdirSync(folder(), { recursive: true });
    if (vault) vault.writeJson(fileFor(contactId), list.slice(-HISTORY_CAP));
    else fs.writeFileSync(fileFor(contactId), JSON.stringify(list.slice(-HISTORY_CAP)));
  };
  // A small file of the person's own beside their messages (the unread counts and the missed calls), sealed as they are.
  const readOwn = (name, fallback) => {
    if (!folder()) return fallback;
    const file = path.join(folder(), name);
    if (vault) return vault.readJson(file, fallback);
    try { return JSON.parse(fs.readFileSync(file, 'utf8')); } catch { return fallback; }
  };
  const writeOwn = (name, value) => {
    if (!folder()) return;
    fs.mkdirSync(folder(), { recursive: true });
    const file = path.join(folder(), name);
    if (vault) vault.writeJson(file, value);
    else fs.writeFileSync(file, JSON.stringify(value));
  };
  // Unread counts, missed calls, whether a message arrived, and group conversations (talk-conversations.js).
  const conversations = createConversations({
    me: () => state.me,
    contacts: () => state.contacts.map((c) => c.id),
    readHistory,
    writeHistory,
    keep,
    readFile: readOwn,
    writeFile: writeOwn,
    send: (msg) => send(msg),
    ask: (msg, answer, match) => ask(msg, answer, match),
    notify: (n) => notify(n),
  });
  // Small meetings: what is asked of the introducer about them, and the ones this person is asked into (talk-meetings.js).
  const meetings = createMeetings({ me: () => state.me, ask: (msg, answer, match) => ask(msg, answer, match), keep, notify: (n) => notify(n), readFile: readOwn, writeFile: writeOwn });
  // Meetings held on a Talk Server: asked of the introducer by https with the same sign-in, then of the server's door (talk-servers.js).
  const servers = createServers({ server: () => settings.get(SERVER_KEY, DEFAULT_SERVER), token: () => secrets.get(TOKEN_SECRET) || null, renew: (force) => renew(force), fetchImpl, send: sendEvent, knows: () => introducerCan.includes('carried'), ...(door ? { door } : {}) });

  /* ── relays: Rutba's, one of them by choice, or the person's own ──── */

  /** 'auto', a relay's id, or 'own'. */
  const relayChoice = () => settings.get(RELAY_CHOICE_KEY, 'auto');
  const ownRelay = () => {
    const own = settings.get(OWN_RELAY_KEY, null);
    if (!own?.urls?.length) return null;
    return { id: 'own', name: own.name || 'My relay', urls: own.urls, username: own.username || '', credential: secrets.get(OWN_RELAY_SECRET) || '' };
  };
  /** The relays a call is made with, as an RTCPeerConnection takes them. */
  const iceServers = () => {
    const ice = (r) => (r.username ? { urls: r.urls, username: r.username, credential: r.credential } : { urls: r.urls });
    const finders = state.relays.filter((r) => r.urls.every((u) => /^stuns?:/.test(u)));
    const turns = state.relays.filter((r) => r.urls.some((u) => /^turns?:/.test(u)));
    const choice = relayChoice();
    if (choice === 'own') return [...finders, ...(ownRelay() ? [ownRelay()] : turns)].map(ice);
    if (choice !== 'auto') return [...finders, ...(turns.filter((r) => r.id === choice).length ? turns.filter((r) => r.id === choice) : turns)].map(ice);
    return [...finders, ...turns].map(ice);
  };

  /* ── an invitation from the person's own address ────────────────── */

  const post = talkMail(mail);

  /** The invitation emailed from one of the person's Mail accounts: how it went. */
  const mailFromOwn = async ({ accountId, to, link, letter, name = '' }) => {
    const account = (await post.accounts()).find((a) => a.id === accountId);
    // An imported archive has no server to send through.
    if (!account) return { by: 'own', accountId, sent: false, reason: 'no-account' };
    if (!link) return { by: 'own', from: account.address, accountId, sent: false, reason: 'no-link' };
    const join = `${DOWNLOAD_URL}?invite=${encodeURIComponent(inviteCode(link) || '')}`;
    const fill = (text) => fillLetter(text, { accept: link, join, name });
    const subject = fill(letter?.subject) || 'Talk with me on Rutba Talk';
    let text = fill(letter?.text) || `I would like to talk with you on Rutba Talk.

Accept: ${link}

No Rutba Office yet? Accept with a free Rutba account on that page, then get Rutba Office: ${join}
`;
    // Words edited so far that the link went: it goes at the end, so the email can still be accepted.
    if (!text.includes(link)) text = `${text.trimEnd()}

${link}
`;
    try {
      await post.sendFrom({ account: account.id, to, subject, text, html: letterHtml(text) });
      return { by: 'own', from: account.address, accountId, sent: true };
    } catch (err) {
      // No account after all: said so, and Invite by email lets Rutba send it. Turned down or unable to send: the person is told.
      const reason = ['no-account', 'cannot-send', 'refused'].includes(err?.code) ? err.code : 'failed';
      return { by: 'own', from: account.address, accountId, sent: false, reason, detail: err?.message || String(err) };
    }
  };
  /** How Rutba's email went, from the introducer's answer. */
  const rutbaTold = (r) => (r.mail ? { by: 'rutba', sent: Boolean(r.mail.sent), reason: r.mail.reason || null } : { by: 'rutba', sent: false, reason: 'unsupported' });

  /* ── who is seen using Talk ──────────────────────────────────────── */

  const knowAll = (emails) => {
    const add = emails.map((e) => String(e || '').trim().toLowerCase()).filter((e) => EMAIL.test(e));
    if (!add.length) return;
    const before = settings.get(KNOWN_KEY, []) || [];
    const all = [...before.filter((e) => !add.includes(e)), ...add].slice(-KNOWN_CAP);
    if (all.length !== before.length || all.some((e, i) => e !== before[i])) settings.set(KNOWN_KEY, all);
  };

  /* ── the connection ──────────────────────────────────────────────── */

  const handle = (msg) => {
    switch (msg.type) {
      case 'welcome':
        retry = 0;
        introducerCan = Array.isArray(msg.can) ? msg.can.filter((w) => typeof w === 'string') : [];
        state = { ...state, phase: 'online', me: msg.me, contacts: msg.contacts || [], requests: msg.requests || { incoming: [], outgoing: [] }, blocked: msg.blocked || [], relays: msg.relays || [], invites: msg.invites || [], mailAllowance: msg.mailAllowance || null, error: '' };
        knowAll([...state.contacts.map((c) => c.email), ...state.requests.incoming.map((r) => r.from?.email)]);
        // An introducer that names the people blocked says so here; one from before sends their ids only.
        rememberBlocked(Array.isArray(msg.blockedPeople) ? msg.blockedPeople : []);
        break;
      case 'me':
        if (msg.me) state = { ...state, me: msg.me };
        break;
      case 'mail.allowance':
        state = { ...state, mailAllowance: msg.allowance || null };
        break;
      case 'invites':
        state = { ...state, invites: msg.invites || [] };
        break;
      case 'invite.created':
        if (msg.invite) state = { ...state, invites: [...state.invites.filter((i) => i.code !== msg.invite.code), msg.invite] };
        break;
      case 'invite.revoked':
        state = { ...state, invites: state.invites.filter((i) => i.code !== msg.code) };
        break;
      case 'relays':
        state = { ...state, relays: msg.relays || [] };
        break;
      case 'presence':
        state = { ...state, contacts: state.contacts.map((c) => (c.id === msg.id ? { ...c, presence: msg.presence } : c)) };
        break;
      case 'contact.added':
        knowAll([msg.contact?.email]);
        state = {
          ...state,
          contacts: [...state.contacts.filter((c) => c.id !== msg.contact.id), msg.contact].sort((a, b) => String(a.name).localeCompare(String(b.name))),
          requests: { incoming: state.requests.incoming.filter((r) => r.id !== msg.requestId && r.from?.id !== msg.contact.id), outgoing: state.requests.outgoing.filter((r) => r.id !== msg.requestId && r.email !== msg.contact.email) },
        };
        break;
      case 'contact.removed':
      case 'contact.blocked':
        // Who it was is noted before they leave the contacts, for the screen that shows the people blocked.
        if (msg.type === 'contact.blocked') {
          const known = personOf(msg.id);
          state = { ...state, blocked: [...new Set([...state.blocked, msg.id])] };
          rememberBlocked([{ id: msg.id, name: msg.person?.name || known.name, email: known.email }]);
        }
        state = { ...state, contacts: state.contacts.filter((c) => c.id !== msg.id) };
        break;
      case 'contact.unblocked':
        state = { ...state, blocked: state.blocked.filter((b) => b !== msg.id) };
        rememberBlocked([]);
        break;
      case 'contact.requested':
        knowAll([msg.request?.from?.email]);
        state = { ...state, requests: { ...state.requests, incoming: [...state.requests.incoming.filter((r) => r.id !== msg.request.id), msg.request] } };
        break;
      case 'contact.request.sent':
        if (msg.mail?.allowance) state = { ...state, mailAllowance: msg.mail.allowance };
        if (msg.request) state = { ...state, requests: { ...state.requests, outgoing: [...state.requests.outgoing.filter((r) => r.id !== msg.request.id), msg.request] } };
        if (msg.contact) handle({ type: 'contact.added', contact: msg.contact });
        break;
      case 'contact.reminded':
        if (msg.request) state = { ...state, requests: { ...state.requests, outgoing: state.requests.outgoing.map((r) => (r.id === msg.request.id ? msg.request : r)) } };
        if (msg.mail?.allowance) state = { ...state, mailAllowance: msg.mail.allowance };
        break;
      case 'contact.request.gone':
        state = { ...state, requests: { incoming: state.requests.incoming.filter((r) => r.id !== msg.requestId), outgoing: state.requests.outgoing.filter((r) => r.id !== msg.requestId) } };
        break;
      // 'messages' (what a contact wrote) is kept, counted and acknowledged in talk-conversations.js,
      // which keeps each message once, by who sent it and its id.
      case 'msg.copy':
        keep(msg.message.to, { ...msg.message, mine: true, state: 'sent' });
        break;
      case 'error':
        // A token that has run out is renewed and the connection made again; any other refusal signs out.
        if (msg.for === 'hello' && msg.code === 'expired' && secrets.get(REFRESH_SECRET)) expired = true;
        else if (msg.for === 'hello') state = { ...state, phase: 'signed-out', error: msg.message || 'The sign-in was not accepted.' };
        break;
      default:
        break;
    }
    conversations.handle(msg);
    meetings.handle(msg);
    answerOf(msg);
    // Every window hears every message: a call's set-up goes to the window that holds the call.
    broadcast?.('talk:event', msg);
    tell();
  };

  const send = (msg) => {
    if (!socket || socket.readyState !== 1) throw new Error('Talk is not connected.');
    socket.send(JSON.stringify(msg));
  };

  /* ── the sign-in's tokens ────────────────────────────────────────── */

  const issuer = () => settings.get(ISSUER_KEY, ISSUER);
  const keepTokens = (t) => {
    secrets.set(TOKEN_SECRET, String(t.access_token));
    if (t.refresh_token) secrets.set(REFRESH_SECRET, String(t.refresh_token));
  };
  const forget = () => {
    secrets.delete(TOKEN_SECRET);
    secrets.delete(REFRESH_SECRET);
  };
  let renewing = null;
  /**
   * A fresh access token when it is near its end, or when the introducer
   * said it had run out. 'fresh' or 'kept' when there is one to connect
   * with; 'ended' when the sign-in has ended (signed out at auth.rutba.io,
   * by an administrator, or 30 days gone), and the tokens are forgotten.
   */
  const renew = (force = false) => {
    const refresh = secrets.get(REFRESH_SECRET);
    if (!refresh) return Promise.resolve('kept');
    const until = expiresAt(secrets.get(TOKEN_SECRET));
    if (!force && until && until - Date.now() > RENEW_BEFORE) return Promise.resolve('kept');
    renewing ||= refreshTokens({ issuer: issuer(), refreshToken: refresh, fetchImpl })
      .then((t) => { keepTokens(t); return 'fresh'; })
      .catch((err) => {
        if (err.code === 'invalid_grant') { forget(); return 'ended'; }
        // Out of reach for now: the person is still signed in; the next try renews it.
        return 'kept';
      })
      .finally(() => { renewing = null; });
    return renewing;
  };
  let expired = false;

  const open = async () => {
    clearTimeout(retryTimer);
    if ((await renew(expired)) === 'ended') {
      expired = false;
      state = { ...state, phase: 'signed-out', error: 'Your Rutba sign-in has ended. Sign in again to use Talk.' };
      tell();
      return;
    }
    expired = false;
    const token = secrets.get(TOKEN_SECRET);
    if (!token) { state = { ...state, phase: 'signed-out' }; tell(); return; }
    state = { ...state, phase: 'connecting', error: '' };
    tell();
    let ws;
    try {
      ws = connect(settings.get(SERVER_KEY, DEFAULT_SERVER));
    } catch (err) {
      state = { ...state, phase: 'offline', error: err.message };
      tell();
      return;
    }
    socket = ws;
    ws.onopen = () => ws.send(JSON.stringify({ type: 'hello', token, presence: settings.get(PRESENCE_KEY, 'online'), can: CAN }));
    ws.onmessage = (e) => {
      let msg;
      try { msg = JSON.parse(typeof e.data === 'string' ? e.data : Buffer.from(e.data).toString('utf8')); } catch { return; }
      handle(msg);
    };
    ws.onclose = () => {
      if (socket !== ws) return;
      socket = null;
      leaveAsking();
      if (!wanted || state.phase === 'signed-out') { tell(); return; }
      state = { ...state, phase: 'offline' };
      tell();
      // Turned away for a token that ran out: again at once, with a fresh one.
      if (expired) { open(); return; }
      const wait = BACKOFF[Math.min(retry, BACKOFF.length - 1)] * 1000;
      retry += 1;
      retryTimer = setTimeout(open, wait);
      retryTimer.unref?.();
    };
    ws.onerror = () => {};
  };

  return {
    state: () => snapshot(),

    /**
     * Sign in with a token given outright, at a server given outright: the
     * window checks and the screens build only (testServers). A copy in
     * use signs in with Rutba in the browser, below.
     */
    signIn: ({ token, server } = {}) => {
      if (!testServers) throw new Error('Sign in with Rutba to use Talk.');
      if (!token) throw new Error('A sign-in is needed.');
      if (server) {
        if (!/^wss?:\/\//.test(server)) throw new Error('The server address starts with wss://.');
        settings.set(SERVER_KEY, server);
      }
      // A token given outright has no refresh of its own.
      secrets.delete(REFRESH_SECRET);
      secrets.set(TOKEN_SECRET, String(token));
      wanted = true;
      open();
      return snapshot();
    },

    /**
     * Sign in with Rutba in the browser: auth.rutba.io in the system
     * browser, the code back to Office on 127.0.0.1, then Rutba's
     * introducer. Answers once the sign-in has come back (or why not).
     */
    signInBrowser: async ({ server } = {}) => {
      if (!openBrowser) throw new Error('This copy of Rutba Office cannot open a browser.');
      // One sign-in waits at a time: asking again lets the earlier one go.
      signingIn?.stop.abort();
      const mine = { stop: new AbortController(), url: null };
      signingIn = mine;
      state = { ...state, phase: 'signing-in', error: '' };
      tell();
      try {
        const tokens = await signInWithBrowser({ issuer: issuer(), open: (url) => { mine.url = url; return openBrowser(url); }, fetchImpl, signal: mine.stop.signal });
        if (signingIn !== mine) throw Object.assign(new Error('Sign-in was cancelled.'), { code: 'cancelled' });
        settings.set(SERVER_KEY, testServers && server ? server : DEFAULT_SERVER);
        keepTokens(tokens);
      } catch (err) {
        // Let go for a newer sign-in: that one says how things stand.
        if (signingIn !== mine) throw err;
        signingIn = null;
        // Cancelled here by the person: they know, so nothing is said of it.
        state = { ...state, phase: 'signed-out', error: err?.code === 'cancelled' ? '' : err?.message || String(err) };
        tell();
        throw err;
      }
      signingIn = null;
      wanted = true;
      open();
      return snapshot();
    },

    /** The wait for the browser given up: the sign-in screen is as it was before. */
    signInCancel: () => {
      const waiting = signingIn;
      if (waiting) {
        signingIn = null;
        waiting.stop.abort();
        // They cancelled it themselves, so nothing is said of it.
        state = { ...state, phase: 'signed-out', error: '' };
        tell();
      }
      return snapshot();
    },

    /** The browser opened again on the sign-in that is waiting, for someone who closed its tab. */
    signInReopen: async () => {
      const url = signingIn?.url;
      if (!url || !openBrowser) return { opened: false };
      await openBrowser(url);
      return { opened: true };
    },

    signOut: () => {
      wanted = false;
      clearTimeout(retryTimer);
      // The refresh token given back, so the sign-in cannot be renewed from this copy again.
      const refresh = secrets.get(REFRESH_SECRET);
      if (refresh) revoke({ issuer: issuer(), refreshToken: refresh, fetchImpl }).catch(() => {});
      forget();
      const ws = socket;
      socket = null;
      try { ws?.close(1000, 'signed out'); } catch { /* gone */ }
      conversations.forget();
      meetings.forget();
      servers.forget();
      introducerCan = [];
      state = { phase: 'signed-out', me: null, contacts: [], requests: { incoming: [], outgoing: [] }, blocked: [], relays: [], error: '', testServers };
      tell();
      return snapshot();
    },

    /**
     * What Office does as it starts: Talk connects, so the person can be
     * called and written to without opening Talk's window first. Nothing
     * happens when nobody is signed in, or when the person has turned this
     * off (Talk then connects when its window is opened, as before).
     */
    start() {
      if (settings.get(START_KEY, true) === false) return { started: false };
      if (!secrets.get(TOKEN_SECRET) && !secrets.get(REFRESH_SECRET)) return { started: false };
      wanted = true;
      if (!socket) open();
      return { started: true };
    },

    /** Talk's own choices: whether it connects when Office starts, whether a call makes a sound, and that the person has been told the first. */
    setOptions: ({ startWithOffice, ring, startTold, ringTone, ringVolume } = {}) => {
      if (RING_TONES.includes(ringTone)) settings.set(RING_TONE_KEY, ringTone);
      if (Number.isFinite(ringVolume)) settings.set(RING_VOLUME_KEY, Math.max(10, Math.min(200, Math.round(ringVolume))));
      if (typeof startWithOffice === 'boolean') settings.set(START_KEY, startWithOffice);
      if (startTold === true) settings.set(START_TOLD_KEY, true);
      if (typeof ring === 'boolean') settings.set(RING_KEY, ring);
      tell();
      return snapshot();
    },

    /** The calls ringing here now, each as the introducer said it, for a window opened while one rings: it shows the call and can answer it. */
    ringing: () => conversations.ringing(),

    /** Connect again with the sign-in kept, as at start-up. */
    resume: () => {
      if (secrets.get(TOKEN_SECRET) || secrets.get(REFRESH_SECRET)) {
        wanted = true;
        if (!socket) {
          // Said at once, so whoever asked can tell a sign-in that is kept from none at all.
          if (state.phase === 'signed-out') { state = { ...state, phase: 'connecting', error: '' }; tell(); }
          open();
        }
      }
      return snapshot();
    },

    /** Anything for the introducer: a contact request, presence, a call's set-up. */
    send: (msg) => {
      if (!msg || typeof msg.type !== 'string' || msg.type === 'hello') throw new Error('That is not something Talk sends.');
      // Told at once, so the status menu stays on what was picked; it is said in the hello too, if this does not go now.
      if (msg.type === 'presence') { settings.set(PRESENCE_KEY, msg.presence); tell(); }
      send(msg);
      // A call turned away because another is on is a missed one: the count every window shows changes.
      if (conversations.sending(msg)) tell();
      return { sent: true };
    },

    /**
     * A message to a contact, or to a group conversation: kept here, and
     * sent. Its `state` goes from 'sending' to 'sent' once the introducer
     * has it, and to 'arrived' once the other side has it (in a group, once
     * everyone it went to has it).
     */
    message: ({ to, group, text }) => {
      const id = `m${crypto.randomBytes(9).toString('base64url')}`;
      if (group) {
        const entry = { id, group, from: state.me?.id, text: String(text || ''), at: Date.now(), mine: true, state: 'sending' };
        send({ type: 'group.send', groupId: group, id, text: entry.text });
        keep(groupKey(group), entry);
        conversations.sentToPerson(id, groupKey(group));
        return entry;
      }
      const entry = { id, from: state.me?.id, to, text: String(text || ''), at: Date.now(), mine: true, state: 'sending' };
      send({ type: 'msg.send', to, id, text: entry.text });
      keep(to, entry);
      conversations.sentToPerson(id, to);
      return entry;
    },

    history: ({ contactId, groupId, limit = 200 } = {}) => {
      const list = readHistory(groupId ? groupKey(groupId) : contactId).slice(-limit);
      // A meeting's line says when the meeting is known to be over, so it offers no Join.
      const over = list.some((m) => m.kind === 'meeting') ? meetings.over() : null;
      return over?.size ? list.map((m) => (m.kind === 'meeting' && over.has(m.meeting?.id) ? { ...m, ended: true } : m)) : list;
    },

    ...conversations.api,
    // A conversation read, or the missed calls looked at: the counts every window shows change.
    read: (args) => { const r = conversations.api.read(args); tell(); return r; },
    draftPut: (args) => { const r = conversations.api.draftPut(args); if (r.put) tell(); return r; },
    draftClear: (args) => { const r = conversations.api.draftClear(args); if (r.cleared) tell(); return r; },
    calls: (args) => { const r = conversations.api.calls(args); if (args?.seen) tell(); return r; },

    // Small meetings: set up, looked at, joined, left, locked, ended (talk-meetings.js).
    ...meetings.api,
    meetDismiss: (args) => { const r = meetings.api.meetDismiss(args); tell(); return r; },

    // A meeting held on a Talk Server: the server asked for, the pass, the door, the signalling through it (talk-servers.js).
    ...servers.api,

    /**
     * Ask an address to be in contact, and tell them: `how` is 'own' (an
     * email from the person's Mail account `accountId`, its words `letter`
     * with {accept} and {join} where the links go), 'rutba' (Rutba emails
     * them, within its limits) or 'none' (they see it in Talk if they use
     * it). Answers { request, told } or { contact } when they were one
     * already, or { error }.
     */
    invite: async ({ email, note = '', how = 'none', accountId = null, letter = null } = {}) => {
      const address = String(email || '').trim();
      const r = await ask({ type: 'contact.request', email: address, note: String(note || ''), notify: how === 'rutba' ? 'rutba' : 'none' }, 'contact.request.sent', null, how === 'rutba' ? ASK_MAIL_MS : ASK_MS);
      if (r.error) return { error: r.error };
      if (r.contact) return { contact: r.contact };
      const request = r.request;
      let told = { by: 'none', sent: false };
      // An introducer from before invitation emails says nothing of mail.
      if (how === 'rutba') told = rutbaTold(r);
      else if (how === 'own') {
        told = await mailFromOwn({ accountId, to: address, link: request.link, letter });
      }
      keepTold(request.id, told);
      tell();
      return { request: { ...request, told }, told, allowance: state.mailAllowance };
    },

    /**
     * Who an invitation by email goes from: the sending account in Mail
     * ({ id, address, name }), or null when there is none and Rutba sends
     * instead, within what it still allows today and this week.
     */
    sender: async () => ({ account: await post.defaultAccount().catch(() => null), allowance: state.mailAllowance }),

    /**
     * Invite several people by email (Office 2.25): each is asked in Talk,
     * and emailed the invitation from the person's own sending account,
     * their letter a note they wrote and could change ({name} for each
     * person's name, {accept} and {join} for the links). With no account to
     * send from, Rutba emails them, within its limits, the note in its own
     * email. `via` 'rutba' asks for Rutba even with an account. Answers
     * { via, from, results: [{ email, request, told } | { email, contact } | { email, error }], allowance }
     * or { error }.
     */
    inviteByEmail: async ({ people = [], note = '', letter = null, via = null, accountId = null } = {}) => {
      const seen = new Set();
      const list = [];
      for (const p of [].concat(people || [])) {
        const email = String(p?.email || '').trim();
        const key = email.toLowerCase();
        if (!EMAIL.test(email) || seen.has(key)) continue;
        seen.add(key);
        list.push({ email, name: String(p?.name || '').trim() });
      }
      if (!list.length) return { error: 'address' };
      if (list.length > INVITE_BATCH) return { error: 'too-many-at-once', max: INVITE_BATCH };
      const accounts = await post.accounts().catch(() => []);
      const from = via === 'rutba' ? null : accountId != null ? accounts.find((a) => a.id === accountId) || null : await post.defaultAccount().catch(() => null);
      if (via === 'own' && !from) return { error: 'no-account' };
      const how = from ? 'own' : 'rutba';
      const results = [];
      let stop = null;
      for (const person of list) {
        // Once the introducer has said no more for today, the rest are not asked.
        if (stop) { results.push({ email: person.email, error: stop }); continue; }
        const r = await ask({ type: 'contact.request', email: person.email, note: String(note || '').slice(0, NOTE_CAP), notify: how === 'rutba' ? 'rutba' : 'none' }, 'contact.request.sent', null, how === 'rutba' ? ASK_MAIL_MS : ASK_MS);
        if (r.error) {
          if (r.error === 'too-many' || r.error === 'offline' || r.error === 'no-answer') stop = r.error;
          results.push({ email: person.email, error: r.error });
          continue;
        }
        if (r.contact) { results.push({ email: person.email, contact: r.contact }); continue; }
        let told = how === 'rutba' ? rutbaTold(r) : await mailFromOwn({ accountId: from.id, to: person.email, link: r.request?.link, letter, name: person.name });
        // Mail had no account to send from after all: Rutba emails the request already made, within its limits.
        if (told.reason === 'no-account') {
          const again = await ask({ type: 'contact.request', email: person.email, note: String(note || '').slice(0, NOTE_CAP), notify: 'rutba' }, 'contact.request.sent', null, ASK_MAIL_MS);
          if (!again.error && again.request) told = { ...rutbaTold(again), instead: 'no-account' };
        }
        keepTold(r.request.id, told);
        results.push({ email: person.email, request: { ...r.request, told }, told });
      }
      tell();
      return { via: how, from: from?.address || null, results, allowance: state.mailAllowance };
    },

    /**
     * Where each address stands in Talk, from what this copy has seen:
     * 'contact', 'asked-you' (they asked to be in contact), 'asked' (you
     * asked them), 'uses-talk' (seen using Talk here before), or null. The
     * introducer never says whether an address has an account, so nothing
     * is asked of it.
     */
    reach: ({ emails = [] } = {}) => {
      const lc = (e) => String(e || '').trim().toLowerCase();
      const known = new Set(settings.get(KNOWN_KEY, []) || []);
      const contacts = new Set(state.contacts.map((c) => lc(c.email)));
      const askedMe = new Set(state.requests.incoming.map((r) => lc(r.from?.email)));
      const asked = new Set(state.requests.outgoing.map((r) => lc(r.email)));
      const out = {};
      for (const e of [].concat(emails || [])) {
        const k = lc(e);
        if (!k) continue;
        out[k] = contacts.has(k) ? 'contact' : askedMe.has(k) ? 'asked-you' : asked.has(k) ? 'asked' : known.has(k) ? 'uses-talk' : null;
      }
      return out;
    },

    /**
     * Connect with someone who already uses Talk: asked at once, in Talk,
     * with no email; if they had asked first, the two are contacts now.
     * { contact } | { request, told } | { error }.
     */
    connect: async ({ email } = {}) => {
      const address = String(email || '').trim();
      if (!EMAIL.test(address)) return { error: 'address' };
      const r = await ask({ type: 'contact.request', email: address, note: '', notify: 'none' }, 'contact.request.sent');
      if (r.error) return { error: r.error };
      if (r.contact) return { contact: r.contact };
      const told = { by: 'talk', sent: true };
      keepTold(r.request.id, told);
      tell();
      return { request: { ...r.request, told }, told };
    },

    /** The people one is in contact with in Talk, for other apps to pick from (Calendar's attendees). */
    connections: () => state.contacts.map(({ id, name, email, presence }) => ({ id, name, email, presence: presence || 'offline' })),

    /**
     * My address in Talk (D-2026-11-11-02): the addresses the person has
     * proved, which one is shown, and which find them. { supported, list }:
     * an introducer that keeps more than the sign-in address says so with
     * me.addresses; one that does not has the sign-in address alone.
     */
    addresses: () => {
      const me = state.me;
      if (Array.isArray(me?.addresses)) return { supported: true, list: me.addresses.map((a) => ({ address: a.address, signIn: Boolean(a.signIn), findable: Boolean(a.findable), shown: Boolean(a.shown) })) };
      return { supported: false, list: me?.email ? [{ address: me.email, signIn: true, findable: true, shown: true }] : [] };
    },

    /** Another address of the person's: the introducer emails it a code. { sent, address, expires } | { error }. */
    addAddress: async ({ address } = {}) => {
      if (!Array.isArray(state.me?.addresses)) return { error: 'unsupported' };
      const a = String(address || '').trim().toLowerCase();
      if (!EMAIL.test(a)) return { error: 'address' };
      const r = await ask({ type: 'address.add', address: a }, 'address.code.sent');
      return r.error ? { error: r.error } : { sent: true, address: r.address || a, expires: r.expires ?? null };
    },

    /** The code typed back: the address is proved. { addresses } | { error, left? }. */
    confirmAddress: async ({ address, code } = {}) => {
      if (!Array.isArray(state.me?.addresses)) return { error: 'unsupported' };
      const r = await ask({ type: 'address.confirm', address: String(address || '').trim().toLowerCase(), code: String(code || '').trim() }, 'me');
      if (r.error) return r.left != null ? { error: r.error, left: r.left } : { error: r.error };
      return { addresses: r.me?.addresses || [] };
    },

    /** One address shown, or one kept from finding the person (or let find them again). { addresses } | { error }. */
    setAddress: async ({ address, shown, findable } = {}) => {
      if (!Array.isArray(state.me?.addresses)) return { error: 'unsupported' };
      const msg = { type: 'address.set', address: String(address || '').trim().toLowerCase() };
      if (shown) msg.shown = true;
      if (typeof findable === 'boolean') msg.findable = findable;
      const r = await ask(msg, 'me');
      return r.error ? { error: r.error } : { addresses: r.me?.addresses || [] };
    },

    /** An address taken off; the sign-in address stays. { addresses } | { error }. */
    removeAddress: async ({ address } = {}) => {
      if (!Array.isArray(state.me?.addresses)) return { error: 'unsupported' };
      const r = await ask({ type: 'address.remove', address: String(address || '').trim().toLowerCase() }, 'me');
      return r.error ? { error: r.error } : { addresses: r.me?.addresses || [] };
    },

    /** A contact taken off: neither can write to or call the other until both say so again (D-2026-10-22-09). */
    removeContact: async ({ contactId } = {}) => {
      const r = await ask({ type: 'contact.remove', contactId: String(contactId || '') }, 'contact.removed', (m) => m.id === String(contactId || ''));
      return r.error ? { error: r.error } : { removed: true };
    },

    /** A contact (or someone asking) blocked: they cannot ask again or reach you. */
    block: async ({ contactId, requestId = null } = {}) => {
      // With their request named, the introducer puts the request away too, so it is not shown again.
      const r = await ask({ type: 'contact.block', contactId: String(contactId || ''), ...(requestId ? { requestId: String(requestId) } : {}) }, 'contact.blocked', (m) => m.id === String(contactId || ''));
      return r.error ? { error: r.error } : { blocked: true };
    },

    /** Someone blocked, let back: they can ask to be a contact again. Being let back does not make them a contact. */
    unblock: async ({ contactId } = {}) => {
      const r = await ask({ type: 'contact.unblock', contactId: String(contactId || '') }, 'contact.unblocked', (m) => m.id === String(contactId || ''));
      return r.error ? { error: r.error } : { unblocked: true };
    },

    /** An invitation asked, withdrawn. */
    withdraw: async ({ requestId } = {}) => {
      const r = await ask({ type: 'contact.cancel', requestId: String(requestId || '') }, 'contact.request.gone', (m) => m.requestId === String(requestId || ''));
      return r.error ? { error: r.error } : { withdrawn: true };
    },

    /**
     * An invitation sent again, once the introducer allows it (two days on),
     * the same way as before: from the same address of the person's own,
     * from Rutba, or only in Talk. { request, told } or { error, next }.
     */
    remind: async ({ requestId, letter = null } = {}) => {
      const before = (settings.get(TOLD_KEY, {}) || {})[requestId] || null;
      const how = before?.by === 'own' ? 'own' : before?.by === 'rutba' ? 'rutba' : 'none';
      const r = await ask({ type: 'contact.remind', requestId: String(requestId || ''), notify: how === 'rutba' ? 'rutba' : 'none' }, 'contact.reminded', null, how === 'rutba' ? ASK_MAIL_MS : ASK_MS);
      if (r.error) return { error: r.error, next: r.next };
      let told = { by: how, sent: false };
      if (how === 'rutba') told = rutbaTold(r);
      else if (how === 'own') told = await mailFromOwn({ accountId: before.accountId, to: r.request.email, link: r.request.link, letter });
      keepTold(requestId, { ...told, again: (before?.again || 0) + 1 });
      tell();
      return { request: r.request, told };
    },

    /** How many emails Rutba will still send for this person, today and this week. */
    allowance: async () => {
      const r = await ask({ type: 'mail.allowance' }, 'mail.allowance');
      return r.error ? { error: r.error } : r.allowance;
    },

    /** An invitation link to send over any channel: { invite } or { error }. */
    inviteLink: async ({ note = '' } = {}) => {
      const r = await ask({ type: 'invite.create', note: String(note || '').slice(0, 300) }, 'invite.created');
      return r.error ? { error: r.error } : { invite: r.invite };
    },

    revokeInvite: async ({ code } = {}) => {
      const r = await ask({ type: 'invite.revoke', code: String(code || '') }, 'invite.revoked', (m) => m.code === String(code || ''));
      return r.error ? { error: r.error } : { revoked: true };
    },

    /** Who an invitation (a link, or its code) is from, before it is accepted. */
    peekInvite: async ({ link } = {}) => {
      const code = inviteCode(link);
      if (!code) return { error: 'no-invite' };
      const r = await ask({ type: 'invite.peek', code }, 'invite.peeked');
      if (!r.error) knowAll([r.from?.email]);
      return r.error ? { error: r.error, code } : { code, from: r.from, note: r.note || '', kind: r.kind };
    },

    /** Accept an invitation: the two are contacts. { contact } or { error }. */
    acceptInvite: async ({ link } = {}) => {
      const code = inviteCode(link);
      if (!code) return { error: 'no-invite' };
      // The introducer names the code it accepted; one from before it did is taken as this one.
      const r = await ask({ type: 'invite.accept', code }, 'contact.added', (m) => m.code == null || m.code === code);
      return r.error ? { error: r.error } : { contact: r.contact };
    },

    relays: () => ({ choice: relayChoice(), relays: state.relays.map(({ id, name, region, urls }) => ({ id, name, region, urls })), own: ownRelay() ? { ...ownRelay(), credential: ownRelay().credential ? '••••' : '' } : null, ice: iceServers() }),

    /** Rutba's relays automatically, one of them, or the person's own. */
    setRelay: ({ choice, own } = {}) => {
      if (own) {
        const urls = [].concat(own.urls || []).map(String).filter((u) => /^(turn|turns|stun|stuns):\S+$/.test(u));
        if (!urls.length) throw new Error('A relay address starts with turn: or turns:.');
        settings.set(OWN_RELAY_KEY, { name: String(own.name || 'My relay').slice(0, 80), urls, username: String(own.username || '').slice(0, 200) });
        if (own.credential) secrets.set(OWN_RELAY_SECRET, String(own.credential));
      }
      if (choice) settings.set(RELAY_CHOICE_KEY, String(choice));
      return { choice: relayChoice(), ice: iceServers() };
    },

    /** What a call is made with: the relays, and the person's own one to offer the other side. */
    callSetup: () => ({ iceServers: iceServers(), offerRelay: relayChoice() === 'own' && ownRelay() ? { urls: ownRelay().urls, username: ownRelay().username, credential: ownRelay().credential } : null }),
  };
}

/**
 * An invitation's code from what someone has: the page's address
 * (https://introducer.rutba.io/i/<code>, or a test introducer's), the
 * rutba-office:// link, or the code itself.
 */
export function inviteCode(link) {
  const text = String(link || '').trim();
  const m = /^(?:https?:\/\/[^/\s]+\/i\/|rutba-office:\/\/talk\/invite\/)?([A-Za-z0-9_-]{8,128})\/?(?:[?#].*)?$/.exec(text);
  return m ? m[1] : null;
}

/**
 * A letter's words with its places filled: {accept} and {join} with the
 * links, {name} with the person's name (and the space before it gone when
 * there is no name, so "Hello {name}," reads "Hello,").
 */
export function fillLetter(text, { accept = '', join = '', name = '' } = {}) {
  // The links first: a name is never read as a place to fill.
  return String(text || '')
    .replaceAll('{accept}', () => accept)
    .replaceAll('{join}', () => join)
    .replace(/(\s?)\{name\}/g, (m, space) => (name ? `${space}${name}` : ''));
}

const escapeHtml = (t) => String(t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);

/** The letter as HTML too, its addresses as links: a mail of a bare link and nothing else reads as spam. */
export function letterHtml(text) {
  const paragraphs = String(text || '').split(/\n{2,}/).map((p) => escapeHtml(p).replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1">$1</a>').replace(/\n/g, '<br>'));
  return `<div style="font-family:Segoe UI,Arial,sans-serif;font-size:15px;line-height:1.5">${paragraphs.map((p) => `<p>${p}</p>`).join('')}</div>`;
}
