// The mail service.
//
// Two halves that meet in the local store: an IMAP/SMTP client for live
// accounts, and importers for the archives other clients leave behind. Both
// write the same records, so an imported .pst folder and a synchronised IMAP
// folder are the same thing to the window drawing them.
//
// Passwords never live here. They go to the operating system's keystore through
// the shell's secrets store, which no window can read, and come back only for
// the moment a connection is being made.

import fs from 'node:fs';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { MailStore, messageKey } from '@rutba/mailbox/store';
import { parseMessage, attachmentFileName } from '@rutba/mailbox/mime';
import { recipientLine, recipientAddresses, badRecipients, writeMailbox } from '@rutba/mailbox/recipients';
import { replyDraft } from '@rutba/mailbox/reply';
import { scan, read as readArchive, identify } from '@rutba/mailbox/import';
import { writeMbox } from '@rutba/mailbox/mbox';
import { markFromInternet } from '@rutba/office-shell/runs';
import { insightFor, unsubscribeOffer } from './mail-insight.js';
import { createServerNames } from './mail-server.js';
import { isMarkedSafe, markSafeMessage, forgetSafeMessage, senderVouched, safeEntryFor, safetyFor } from './mail-safe.js';
import { oneClickUnsubscribe } from './mail-unsubscribe.js';
import { createArchiveDesk, isArchive } from './mail-archive.js';
import { createSmimeDesk } from './mail-smime.js';
import { setupAccount } from './mail-setup.js';
import { parseAccountRows, checkRows, isAddress } from '@rutba/mailbox/account-rows';
import { planRules, applyPlan } from './mail-rules.js';
import { discoverMailServers, providerTiles, knownProvider, KNOWN } from './mail-discover.js';
import { planAutoReplies, buildReply } from './mail-ooo.js';
import { createMailSync, flagsFor } from './mail-sync.js';
import { pasteMessages } from './mail-paste.js';
import { createEmlDesk, isOpened } from './mail-eml.js';
import { openSieve, turnOn as sieveOn, turnOff as sieveOff, readState as sieveState } from '@rutba/mailbox/managesieve';
import { junkSettings, junkVerdict, learn as learnJunk, listSender as listJunkSender, listRecipient as listJunkRecipient, groupAddressOf, listEntry, onList, tldEntry, JUNK_LEVELS, JUNK_REASONS, JUNK_ENCODINGS, ready as junkReady, MIN_LEARNED } from './mail-junk.js';

// A check run never asks the network where a mail server is, and never opens
// a real SMTP connection either — see `defaultTransport` below.
const CHECK_RUN = Boolean(process.env.RUTBA_OFFICE_VERIFY_APPS || process.env.RUTBA_OFFICE_VERIFY_EDIT || process.env.RUTBA_OFFICE_VERIFY_CORPUS || process.env.RUTBA_OFFICE_SMOKE);

// How long a failed send waits before the scheduler tries it again on its own.
// A person can always press Retry sooner; this is only the automatic pace.
const RETRY_DELAY_MS = 5 * 60_000;

// The rule a message's page is served with once its pictures from the web are
// fetched: pictures, its own styles and nothing else, sandboxed wherever it is
// opened. The window's own rule fetches nothing from the web and stays so:
// Compose, which quotes messages, is under it.
export const FRAME_POLICY = "default-src 'none'; img-src http: https: data: rutba://blob blob:; style-src 'unsafe-inline'; font-src data:; form-action 'none'; sandbox allow-popups";

const SPECIAL = [
  { test: /^inbox$/i, role: 'inbox', icon: 'inbox', order: 0 },
  { test: /(drafts?)$/i, role: 'drafts', icon: 'file', order: 1 },
  { test: /(sent)/i, role: 'sent', icon: 'send', order: 2 },
  { test: /(junk|spam|bulk)/i, role: 'junk', icon: 'spam', order: 3 },
  { test: /(trash|deleted|bin)/i, role: 'trash', icon: 'trash', order: 4 },
  { test: /(archive)/i, role: 'archive', icon: 'archive', order: 5 },
];

/**
 * One entry of an accounts file, in our shape — or null when it has no
 * address or no server. Clients name these fields differently (host or
 * imapHost or imap.host; port; secure or ssl), so the reading is loose,
 * and the ports decide the security when nothing says: 993 and 465 are
 * TLS, anything else is upgraded with STARTTLS.
 */
function accountFromEntry(e) {
  if (!e || typeof e !== 'object') return null;
  const email = String(e.email || e.address || '').trim();
  if (!email.includes('@')) return null;
  const imapIn = e.imap && typeof e.imap === 'object' ? e.imap : {};
  const smtpIn = e.smtp && typeof e.smtp === 'object' ? e.smtp : {};
  const imapHost = String(imapIn.host || e.imapHost || e.host || e.server || e.incoming || '').trim();
  const smtpHost = String(smtpIn.host || e.smtpHost || e.outgoing || imapHost).trim();
  if (!imapHost) return null;
  const imapPort = Number(imapIn.port || e.imapPort || e.port || 993);
  const smtpPort = Number(smtpIn.port || e.smtpPort || 587);
  const on = (v, fallback) => (v === undefined || v === null ? fallback : v === true || v === 1 || /^(true|1|ssl|tls|yes)$/i.test(String(v)));
  const imapSecure = on(imapIn.secure ?? e.imapSecure ?? e.secure ?? e.ssl, imapPort === 993);
  const smtpSecure = on(smtpIn.secure ?? e.smtpSecure ?? e.smtpSsl, smtpPort === 465);
  const user = String(imapIn.user || e.user || e.username || e.login || '').trim() || undefined;
  return {
    email,
    name: String(e.name || e.displayName || e.fullName || '').trim() || email,
    imap: { host: imapHost, port: imapPort, secure: imapSecure, starttls: !imapSecure, user },
    smtp: { host: smtpHost, port: smtpPort, secure: smtpSecure, starttls: !smtpSecure, user: String(smtpIn.user || e.smtpUser || '').trim() || user },
    colour: e.colour || e.color || null,
    signature: typeof e.signature === 'string' ? e.signature : '',
  };
}

/** The password an entry carries, whatever it calls it. */
const passwordOf = (e) => String(e?.password ?? e?.pass ?? e?.pwd ?? e?.imap?.pass ?? e?.imap?.password ?? '');

function classify(name) {
  const leaf = String(name).split(/[/.]/).pop();
  for (const s of SPECIAL) if (s.test.test(leaf)) return s;
  return { role: 'folder', icon: 'folder', order: 9 };
}

/** Hosted mail with no ManageSieve, by the provider found when the account was set up or by its server's name. */
const NO_SIEVE = [
  { label: 'Gmail', providers: ['google'], host: /(^|\.)(gmail|googlemail)\.com$/i },
  { label: 'Outlook', providers: ['microsoft', 'microsoft365'], host: /(^|\.)(outlook\.com|office365\.com|hotmail\.com|live\.com)$/i },
  { label: 'Yahoo', providers: ['yahoo'], host: /(^|\.)yahoo\.com$/i },
  { label: 'AOL', providers: ['aol'], host: /(^|\.)aol\.com$/i },
  { label: 'iCloud', providers: ['icloud'], host: /(^|\.)(me\.com|icloud\.com)$/i },
];
const hostedWithoutSieve = (account) =>
  NO_SIEVE.find((p) => p.providers.includes(account.provider) || p.host.test(String(account.imap?.host || '')))?.label || null;

/** The roles a server names with SPECIAL-USE (RFC 6154), which beat a folder's name: Gmail's "[Gmail]/Bin" is its Trash. */
const SPECIAL_USE = { '\\Inbox': 'inbox', '\\Drafts': 'drafts', '\\Sent': 'sent', '\\Junk': 'junk', '\\Trash': 'trash', '\\Archive': 'archive' };

/**
 * The folder a server keeps every message in (\All): Gmail's "All Mail". It
 * is listed where an Archive folder would be, under the name the server gives
 * it, because on such a server that is where an archived message is.
 */
const ALL_MAIL = { role: 'allmail', icon: 'archive', order: 5 };

/** A stored folder's role and icon: the server's word for it where it gave one, else its name's. */
function classifyFolder(f) {
  if (f?.specialUse === '\\All') return ALL_MAIL;
  const role = SPECIAL_USE[f?.specialUse];
  const s = role ? SPECIAL.find((x) => x.role === role) : null;
  return s ? { role: s.role, icon: s.icon, order: s.order } : classify(f?.name || f?.path || '');
}

/**
 * How a message actually leaves. Real life imports `nodemailer` and speaks
 * SMTP; a check run — and any engine test that builds this service directly
 * — hands in its own `smtp`, so nothing here ever opens a socket while a
 * check is deciding whether the Outbox behaves.
 */
function defaultTransport() {
  return {
    async send({ account, credentials, draft }) {
      const nodemailer = (await import('nodemailer')).default;
      const transport = nodemailer.createTransport({
        host: account.smtp.host,
        port: account.smtp.port,
        secure: account.smtp.secure,
        // Never in the clear: a plain port is upgraded before anything is sent, or not used.
        requireTLS: !account.smtp.secure,
        auth: credentials.accessToken
          ? { type: 'OAuth2', user: account.smtp.user || account.email, accessToken: credentials.accessToken }
          : { user: account.smtp.user || account.email, pass: credentials.pass },
      });
      // A message made and protected already (signed or encrypted) goes as it is.
      if (draft.raw) return transport.sendMail({ envelope: draft.envelope, raw: draft.raw });
      return transport.sendMail(mailOptions(account, draft));
    },
  };
}

/**
 * A message as nodemailer would send it, made but not sent: what is signed or
 * encrypted before it goes. The same fields as the transport's sendMail.
 */
/**
 * A text part's body as it can be read: plain 7-bit lines when the words are
 * ASCII with no line too long for mail (998), else quoted-printable, which
 * leaves ASCII as it is and writes only the other bytes as =XX. Answers the
 * Content-Transfer-Encoding line, the blank line and the body.
 * @param {string} text
 * @returns {string[]}
 */
export function readableBody(text) {
  const lines = String(text).split(/\r\n|\r|\n/);
  if (lines.every((l) => l.length <= 998 && /^[\t\x20-\x7e]*$/.test(l))) return ['Content-Transfer-Encoding: 7bit', '', lines.join('\r\n')];
  const encoded = lines.map((line) => {
    const bytes = Buffer.from(line, 'utf8');
    const tokens = [];
    bytes.forEach((b, i) => {
      const last = i === bytes.length - 1;
      const plain = (b >= 33 && b <= 126 && b !== 61) || ((b === 32 || b === 9) && !last);
      tokens.push(plain ? String.fromCharCode(b) : `=${b.toString(16).toUpperCase().padStart(2, '0')}`);
    });
    // Soft breaks keep each line to 76, and never split an =XX.
    const out = [];
    let row = '';
    for (const tok of tokens) {
      if (row.length + tok.length > 75) {
        out.push(`${row}=`);
        row = '';
      }
      row += tok;
    }
    out.push(row);
    return out.join('\r\n');
  });
  return ['Content-Transfer-Encoding: quoted-printable', '', encoded.join('\r\n')];
}

/**
 * A message written out again from what Mail kept of it: its headers as they
 * came, then its text, its page and its attachments as one MIME message,
 * with a header saying it was rebuilt rather than kept.
 */
export function rebuildSource(message, readAttachment, onMissing = () => {}) {
  const boundary = `rebuilt-${crypto.randomBytes(8).toString('hex')}`;
  const alt = `${boundary}-alt`;
  const kept = String(message.internetHeaders || (message.headers || []).map((h) => `${h.name}: ${h.value}`).join('\r\n'))
    .replace(/\r?\n/g, '\r\n')
    .split(/\r\n(?![ \t])/)
    .filter((line) => line && !/^(content-type|content-transfer-encoding|mime-version):/i.test(line));
  const b64 = (bytes) => Buffer.from(bytes).toString('base64').replace(/.{76}(?=.)/g, '$&\r\n');
  // The words as words: a message saved as .eml, or seen in View source, can
  // be read as it is, in any text editor, as the original could.
  const words = (value, type) => [`--${alt}`, `Content-Type: ${type}; charset=utf-8`, ...readableBody(String(value))];
  const out = [
    ...kept,
    'X-Rutba-Rebuilt: the original was not kept; this is rebuilt from what Rutba Mail stored',
    'MIME-Version: 1.0',
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    `Content-Type: multipart/alternative; boundary="${alt}"`,
    '',
  ];
  if (message.text) out.push(...words(message.text, 'text/plain'));
  if (message.html) out.push(...words(message.html, 'text/html'));
  out.push(`--${alt}--`);
  for (const a of message.attachments || []) {
    let bytes = null;
    try { bytes = a.stored ? readAttachment(a) : null; } catch { /* not kept */ }
    if (!bytes) {
      onMissing(a);
      continue;
    }
    const name = String(a.filename || 'attachment').replace(/["\r\n]/g, '');
    out.push(`--${boundary}`, `Content-Type: ${a.type || 'application/octet-stream'}; name="${name}"`, 'Content-Transfer-Encoding: base64',
      `Content-Disposition: ${a.inline ? 'inline' : 'attachment'}; filename="${name}"`, ...(a.contentId ? [`Content-ID: <${a.contentId}>`] : []), '', b64(bytes));
  }
  out.push(`--${boundary}--`, '');
  return out.join('\r\n');
}

/**
 * A draft made into a message. One made to send never carries its Bcc line.
 * A draft kept in Drafts does (`bcc`), as every mail program's does, under
 * the Message-ID it is known by (`messageId`).
 */
async function composeRaw({ account, draft, messageId = null, bcc = false }) {
  const { default: MailComposer } = await import('nodemailer/lib/mail-composer/index.js');
  const node = new MailComposer({ ...mailOptions(account, draft, { bcc }), ...(messageId ? { messageId: `<${messageId}>` } : {}) }).compile();
  if (bcc) node.keepBcc = true;
  return node.build();
}

/** Is this attachment a calendar message (iTIP: an invitation, a reply, a cancellation)? */
const isCalendarPart = (a) => /^text\/calendar\b/i.test(String(a?.contentType || ''));

/** The iTIP method a calendar part carries: its content type's, or its own METHOD line's, REQUEST when it says neither. */
function calendarMethod(a) {
  const named = /;\s*method\s*=\s*"?([A-Za-z-]+)/i.exec(String(a.contentType || ''))?.[1] || a.method
    || /^METHOD:([A-Za-z-]+)/im.exec(Buffer.isBuffer(a.content) ? a.content.toString('utf8') : String(a.content || ''))?.[1];
  return String(named || 'REQUEST').toUpperCase();
}

/**
 * A draft as nodemailer takes it, the one shape for sending and for making a
 * message to sign, keep or send as it is. Each attachment keeps its own
 * content type. The first calendar attachment goes as the invitation itself
 * (RFC 6047): a text/calendar part beside the words, with its method, and the
 * same as a file, which is how Outlook, Gmail and Apple Mail read an invite.
 */
function mailOptions(account, draft, { bcc = true } = {}) {
  const attachments = draft.attachments || [];
  const invite = attachments.find(isCalendarPart) || null;
  const file = (a) => ({ filename: a.filename, ...(a.contentType ? { contentType: a.contentType } : {}), ...(a.content ? { content: a.content } : { path: a.path }) });
  return {
    from: { name: account.name, address: account.email },
    // Each line read once, by the shared reading, and written back with its names quoted (B87).
    to: recipientLine(draft.to),
    cc: recipientLine(draft.cc) || undefined,
    bcc: bcc ? recipientLine(draft.bcc) || undefined : undefined,
    subject: draft.subject || '',
    text: draft.text || '',
    html: draft.html || undefined,
    // A picture held in the HTML (a signature's logo) goes as an
    // attachment of the message that the HTML points to, which every
    // mail reader shows; a data: address in the HTML itself many do not.
    attachDataUrls: true,
    inReplyTo: draft.inReplyTo ? `<${draft.inReplyTo}>` : undefined,
    references: draft.references?.length ? draft.references.map((r) => `<${r}>`) : undefined,
    headers: draft.headers || undefined,
    ...(invite ? { icalEvent: { method: calendarMethod(invite), filename: invite.filename || 'invite.ics', content: invite.content } } : {}),
    attachments: attachments.filter((a) => a !== invite).map(file),
  };
}

/** One address as a message names it: "name" <address> from { name, address }, or the words given. */
function addressLine(v) {
  if (!v) return '';
  if (typeof v === 'string') return v.trim();
  const address = String(v.address || v.email || '').trim();
  if (!address) return '';
  const name = String(v.name || '').replace(/["\\\r\n]/g, '').trim();
  return name ? `"${name}" <${address}>` : address;
}

/** To, Cc or Bcc as a send takes them: one string, from a string, an address, or a list of either. */
const addressList = (v) => (Array.isArray(v) ? v : [v]).map(addressLine).filter(Boolean).join(', ');

/**
 * An attachment another app hands Mail to send: its name, its bytes (words,
 * a Buffer, or bytes over IPC) and its content type. Never a path or a web
 * address: what is sent is what was handed over, not a file another window
 * names.
 */
function handedAttachment(a, n) {
  if (!a || typeof a !== 'object') throw new Error('An attachment is a name, its content and its type.');
  if (a.path || a.href) throw new Error('An attachment is sent from its content, not from a file or a web address.');
  if (a.content === undefined || a.content === null) throw new Error(`Attachment ${n + 1} has no content.`);
  const content = typeof a.content === 'string' ? a.content : Buffer.from(a.content);
  return { filename: String(a.filename || (isCalendarPart(a) ? 'invite.ics' : `attachment-${n + 1}`)), content, ...(a.contentType ? { contentType: String(a.contentType) } : {}), ...(a.method ? { method: String(a.method) } : {}) };
}

/**
 * Does this account's server put what it sends in Sent itself? Gmail and
 * Microsoft's do (a second copy from here would show twice); most others do
 * not, and Mail keeps the copy there (IMAP APPEND). An account can say which
 * with `sentCopy` ('server' or 'append'); otherwise the provider, the server's
 * names, and Gmail's own IMAP extension (seen when it was last fetched) decide.
 */
export function serverKeepsSent(account) {
  if (account?.sentCopy === 'server') return true;
  if (account?.sentCopy === 'append') return false;
  if (account?.server?.gmail) return true;
  const domain = String(account?.email || '').split('@')[1] || '';
  const provider = account?.provider || knownProvider(domain)?.id || null;
  if (['google', 'microsoft', 'microsoft365'].includes(provider)) return true;
  const hosts = `${account?.imap?.host || ''} ${account?.smtp?.host || ''}`.toLowerCase();
  return /(^|[\s.])(imap|smtp)\.gmail\.com\b|\bgooglemail\.com\b|\boffice365\.com\b|\boutlook\.com\b/.test(hosts);
}

/**
 * A message with headers to write: one from an older store or an importer may
 * hold none of its own, only what they said.
 */
function withHeaders(m) {
  if (m.internetHeaders || m.headers?.length) return m;
  const clean = (v) => String(v).replace(/[\r\n]+/g, ' ');
  const word = (v) => (/[^\x20-\x7e]/.test(v) ? `=?UTF-8?B?${Buffer.from(v, 'utf8').toString('base64')}?=` : v);
  const who = (list) => (list || []).map((a) => {
    if (!a.address) return word(clean(a.display || ''));
    const name = a.name ? clean(a.name) : '';
    // Outside ASCII the name is one encoded word; inside it, quoted as it needs.
    if (word(name) !== name) return `${word(name)} <${clean(a.address)}>`;
    return name ? writeMailbox(name, clean(a.address)) : `<${clean(a.address)}>`;
  }).filter(Boolean).join(', ');
  const headers = [
    ['From', who(m.from)], ['To', who(m.to)], ['Cc', who(m.cc)], ['Subject', m.subject ? word(clean(m.subject)) : ''],
    ['Date', m.date ? new Date(m.date).toUTCString() : ''], ['Message-ID', m.messageId ? `<${clean(m.messageId)}>` : ''],
  ].filter(([, value]) => value).map(([name, value]) => ({ name, value }));
  return { ...m, headers };
}

/** A check run's own transport: nothing leaves the process, and every send succeeds at once. */
function fakeTransport() {
  return { async send() { return { messageId: `check-${crypto.randomUUID()}` }; } };
}

/** Is this address one of the cards in Contacts? For "reply to contacts only", and the junk filter's trust in them. */
function isKnownContact(contacts, address) {
  const target = String(address || '').trim().toLowerCase();
  if (!target || !contacts) return false;
  try {
    return (contacts.list({ query: target }) || []).some((c) => (c.emails || []).some((e) => String(e.value || '').trim().toLowerCase() === target));
  } catch {
    return false;
  }
}

export function createMailService({ stores, holdBlob, broadcast, userData, oauth = null, contacts = null, unicodeFont = () => null, now = () => Date.now(), smtp = null, autoFetch = Boolean(process.versions.electron), unsubscribeAgent = undefined }) {
  const store = new MailStore(path.join(userData, 'mail'));
  const transport = smtp || (CHECK_RUN ? fakeTransport() : defaultTransport());

  /*
   * Sealed with the profile's password (D-2026-10-26-02): the store is given
   * the profile's key (none without a password) and seals every file it
   * writes; when the password is set, changed or taken away it seals every
   * file again, a folder at a time, saying how far it has gone
   * (mail:sealing), and a run a crash stopped carries on as Mail starts.
   */
  const sealing = (p) => broadcast?.('mail:sealing', p);
  stores.vault?.attach?.({
    useKey: (key, also) => store.useKey(key, also),
    prepare: (old, next) => store.prepareReseal(old, next),
    rekey: (old, next) => store.rekey(old, next, { progress: sealing }),
  });
  if (store.resealPending()) setTimeout(() => store.resumeReseal({ progress: sealing }).catch(() => {}), 0).unref?.();

  const accounts = () => stores.settings.get('mail.accounts', []);
  const setAccounts = (list) => {
    stores.settings.set('mail.accounts', list);
    return list;
  };

  const passwordKey = (id) => `mail:${id}`;

  /**
   * How to prove who we are to this account's servers.
   *
   * An account added by signing in to Google or Microsoft has no password to
   * store — it has a refresh token in the keystore, and a fresh access token is
   * fetched for each connection. Both IMAP and SMTP take the same shape, so the
   * decision is made once here rather than in two places that could disagree.
   */
  async function credentialsFor(account) {
    const user = account.imap?.user || account.email;
    if (account.auth === 'oauth' || account.imap?.auth === 'oauth') {
      if (!oauth) throw new Error('This build cannot sign in to that provider.');
      const { accessToken } = await oauth.accessToken({ email: account.email, provider: account.provider });
      return { user, accessToken };
    }
    const password = stores.secrets.get(passwordKey(account.id));
    if (!password) throw new Error(`No password is stored for ${account.email}.`);
    return { user, pass: password };
  }

  /**
   * A plain IMAP port is upgraded with STARTTLS before the password is sent,
   * or not used, as the outgoing side already insists. Left to itself the
   * client upgraded only when the server offered to, and anybody between the
   * two can take the offer out of the greeting: the password then went over
   * the wire as it was typed. There is no setting to turn this off: an
   * account kept from before with no encryption is upgraded now, or fails
   * saying why.
   */
  const imapUpgrade = (imap) => (imap.secure ? {} : { doSTARTTLS: true });

  /**
   * Rows of Add several waiting for the person to agree to servers their
   * domain named elsewhere, by `${job}|${index}`, with the password, in
   * memory only: until they agree, the dialog closes, or ten minutes pass.
   */
  const awaitingAgreement = new Map();
  /** A check run's staged discoveries, by domain (discoveryForTest). */
  const discoveryForTest = new Map();

  /** Set up one row of Add several, saying how it went; a row whose servers need agreeing to is held. */
  async function setUpRow({ job, index, row, result, tell, have, confirmed = [] }) {
    result.outcome = 'trying';
    // What is about to be asked, and where: the window says so.
    const known = knownProvider(row.email.split('@')[1] || '');
    result.known = Boolean(known);
    if (known) result.provider = known.label;
    tell();
    try {
      const r = await service.setupAccount({ email: row.email, password: row.password, name: row.name || '', user: row.user || '', imap: row.imap || null, smtp: row.smtp || null, confirmed });
      result.provider = r.provider?.label || null;
      result.server = r.server || null;
      result.outcome = r.outcome;
      if (r.outcome === 'confirm') {
        result.foreign = r.foreign;
        const key = `${job}|${index}`;
        const timer = setTimeout(() => awaitingAgreement.delete(key), 10 * 60_000);
        timer.unref?.();
        awaitingAgreement.set(key, { row, result, timer });
      }
      if ((r.outcome === 'ready' || r.outcome === 'outgoing') && r.account) {
        const record = service.addAccount({ account: r.account, password: row.password });
        have.add(row.email.toLowerCase());
        result.id = record.id;
        result.outcome = r.outcome === 'ready' ? 'added' : 'added-no-outgoing';
      }
    } catch (err) {
      result.outcome = 'failed';
      result.message = err.message;
    }
    tell();
  }

  /** ImapFlow is loaded when an account is actually used, not at start-up. */
  async function imapFor(account, extra = {}) {
    const { ImapFlow } = await import('imapflow');
    const client = new ImapFlow({
      host: account.imap.host,
      port: account.imap.port,
      secure: account.imap.secure,
      ...imapUpgrade(account.imap),
      auth: await credentialsFor(account),
      logger: false,
      tls: { rejectUnauthorized: account.imap.rejectUnauthorized !== false },
      ...extra,
    });
    // A server that drops the connection (a reset, a timeout) is reported to the command waiting on it;
    // the client's own 'error' event, with nobody listening, would be thrown in the main process instead.
    client.on('error', () => {});
    await client.connect();
    return client;
  }

  // The account's changes at its server, and its server's here (mail-sync.js).
  const mailSync = createMailSync({
    store,
    account: (id) => live(id),
    connect: imapFor,
    broadcast,
    // A label's mail moved to All Mail (B62): the person's yes is kept as done only now, so a move
    // the server refused, or one stopped by the label renumbered since it was counted, is offered again.
    labelEmptied: (accountId) => stores.settings.set(ARCHIVE_LABEL_KEY, { ...(stores.settings.get(ARCHIVE_LABEL_KEY, {}) || {}), [accountId]: 'moved' }),
    describe: (f) => ({ path: f.path, name: f.name, delimiter: f.delimiter || '/', specialUse: f.specialUse || null, ...classifyFolder({ name: f.name, path: f.path, specialUse: f.specialUse }) }),
    // A Gmail server says so in its capabilities: it keeps its own Sent copies.
    seen: (accountId, capabilities) => {
      const gmail = Boolean(capabilities?.has?.('X-GM-EXT-1'));
      const account = accounts().find((a) => a.id === accountId);
      if (account && Boolean(account.server?.gmail) !== gmail) service.updateAccount({ id: accountId, patch: { server: { ...(account.server || {}), gmail } } });
    },
    // Rules, the junk filter and automatic replies, over what arrived, before the connection closes.
    arrived: async (accountId, arrived) => {
      // Before the junk filter reads what came; a failure here must not stop it.
      try {
        await serverNames.learn(accountId);
      } catch (err) {
        console.error('Learning the mail server\'s name failed:', err.message);
      }
      let filed = null;
      let autoReplied = 0;
      let junked = 0;
      for (const { folder: where, ids } of arrived) {
        const r = await runArrivalPipeline(accountId, where, ids);
        if (r.filed) filed = filed ? Object.fromEntries(Object.entries(r.filed).map(([k, v]) => [k, v + (filed[k] || 0)])) : r.filed;
        autoReplied += r.autoReplied;
        junked += r.junked;
      }
      return { filed, autoReplied, junked };
    },
  });

  /**
   * The folder this account calls its Trash, its Junk, its Archive.
   * A rule says "junk"; the account may call it Spam, Bulk Mail or
   * [Gmail]/Spam, and putting a message in a folder that does not exist is
   * how mail gets lost.
   */
  const folderFor = (accountId, role) =>
    (store.folders(accountId) || []).find((f) => classifyFolder(f).role === role)?.path || null;

  /**
   * Where Archive puts a message. Gmail has no archive folder: it keeps every
   * message in All Mail (\All), a folder there is a label, and a folder named
   * Archive made from here is one more label, so on Gmail it is All Mail,
   * even where an earlier version left such a label (ImapFlow reads a folder
   * of that name as \Archive, so the name alone cannot be trusted there).
   * Any other server keeps the Archive folder it has, the one it marks
   * \Archive before one that only has the name, and one with none but with
   * \All takes that. Only where there is none of these is "Archive" made, as
   * before.
   */
  const archiveFolder = (accountId) => {
    const all = store.folders(accountId) || [];
    const everything = all.find((f) => !f.local && f.specialUse === '\\All')?.path || null;
    if (everything && accounts().find((a) => a.id === accountId)?.server?.gmail) return everything;
    const archives = all.filter((f) => classifyFolder(f).role === 'archive');
    return (archives.find((f) => f.specialUse === '\\Archive') || archives[0])?.path || everything || 'Archive';
  };

  /**
   * The folder the account's server keeps drafts in, or null where it has
   * none here yet (an account with no server, one never fetched, a server
   * with no Drafts). `asked` is the folder a draft was opened from: it stays
   * there when that is a Drafts folder of the server's.
   */
  const draftsAtServer = (accountId, asked = null) => {
    if (!live(accountId)) return null;
    // Listed by the server, as against a folder made here that it has not got.
    const listed = (store.folders(accountId) || []).filter((f) => !f.local && f.delimiter);
    const drafts = (f) => classifyFolder(f).role === 'drafts';
    if (asked && listed.some((f) => f.path === asked && drafts(f))) return asked;
    return (listed.find((f) => f.specialUse === '\\Drafts') || listed.find(drafts))?.path || null;
  };

  /** A folder's role (inbox, junk, trash and the rest) by what the account calls it. */
  const roleOf = (accountId, folderPath) =>
    classifyFolder((store.folders(accountId) || []).find((f) => f.path === folderPath) || { path: folderPath }).role;

  /** What the account's server puts between a folder's name and the one it is in. */
  const delimiterOf = (accountId) => (store.folders(accountId) || []).find((f) => f.delimiter)?.delimiter || '/';

  /** A folder's name as typed, or why it cannot be one. */
  const folderName = (name, delimiter) => {
    const clean = String(name || '').trim();
    if (!clean) throw new Error('A folder needs a name.');
    if (clean.includes(delimiter) || /[*%\u0000-\u001f]/.test(clean)) throw new Error('A folder name cannot hold that character.');
    return clean;
  };

  /** Is there a folder of this name already (in any case: most servers will not hold both)? */
  const folderThere = (accountId, folderPath) =>
    (store.folders(accountId) || []).some((f) => f.path.toLowerCase() === folderPath.toLowerCase()) || store.hasFolder(accountId, folderPath);

  /** The folders the account itself works with (the Inbox, Sent, Drafts, Trash, Junk): never renamed or deleted here. */
  const keptFolder = (accountId, folderPath) => ['inbox', 'sent', 'drafts', 'trash', 'junk'].includes(roleOf(accountId, folderPath)) || /^inbox$/i.test(folderPath);

  /**
   * The account Mail keeps in step with its server, or null for one with
   * none: an imported mailbox (local) and an archive opened in place change
   * only here.
   */
  const live = (accountId) => {
    if (isArchive(accountId)) return null;
    const a = accounts().find((x) => x.id === accountId);
    return a && !a.local && a.imap?.host ? a : null;
  };

  /**
   * Messages filed in another folder, here and at the server: the change on
   * the line first, then the store. `shape` makes the copy the folder keeps
   * (the junk filter's note on, or off); `junk` tells the server's filter.
   */
  function fileMessages(accountId, folder, ids, to, { junk: verdict = null, shape = (m) => m } = {}) {
    if (!ids?.length || folder === to) return 0;
    const change = mailSync.record(accountId, { kind: 'move', folder, to, items: mailSync.itemsOf(accountId, folder, ids), junk: verdict });
    const moved = [];
    for (const id of ids) {
      const message = store.get(accountId, folder, id);
      if (!message) continue;
      // Its UID was its old folder's; the server says the new one.
      // On the disk before the copy it came from is taken away.
      store.put(accountId, to, { ...shape(message), uid: null }, { force: true, flush: true });
      moved.push(id);
    }
    // The folder they left is written once, however many moved.
    if (moved.length) store.removeMany(accountId, folder, moved);
    if (!(store.folders(accountId) || []).some((f) => f.path === to)) store.upsertFolder(accountId, { path: to, name: to.split('/').pop(), ...classify(to) });
    if (change) mailSync.kick(accountId);
    return moved.length;
  }

  /** A folder messages were put in, listed with the account's folders when it is new. */
  const listFolder = (accountId, to) => {
    if (!(store.folders(accountId) || []).some((f) => f.path === to)) store.upsertFolder(accountId, { path: to, name: String(to).split('/').pop(), ...classify(to) });
  };

  /** Messages copied into another folder of the same account, here and at the server (IMAP COPY). */
  function copyMessages(accountId, folder, ids, to) {
    if (!ids?.length || folder === to) return 0;
    const change = mailSync.record(accountId, { kind: 'copy', folder, to, items: mailSync.itemsOf(accountId, folder, ids) });
    let copied = 0;
    for (const id of ids) {
      const message = store.get(accountId, folder, id);
      if (!message) continue;
      store.put(accountId, to, { ...message, uid: null }, { force: true, flush: true });
      copied++;
    }
    listFolder(accountId, to);
    if (change) mailSync.kick(accountId);
    return copied;
  }

  /** A message as a server is to take it: from its own server where it came from one, else as it arrived (signed mail), else rebuilt from what is kept. */
  async function sourceBytes(accountId, folder, id, message) {
    if (live(accountId) && message.uid) {
      try {
        const got = await service.source({ accountId, folder, id });
        if (got.from === 'server') return got.bytes;
      } catch { /* rebuilt below */ }
    }
    const original = store.original(accountId, folder, id);
    if (original) return original;
    return Buffer.from(rebuildSource(withHeaders(message), (a) => store.attachmentBytes(accountId, folder, id, a.stored)), 'utf8');
  }

  /** Marks changed here and at the server (a pin is Rutba Office's own, kept here alone). */
  function markMessages(accountId, folder, ids, patch) {
    const { add, remove } = flagsFor(patch);
    const change = add.length || remove.length ? mailSync.record(accountId, { kind: 'flags', folder, items: mailSync.itemsOf(accountId, folder, ids), add, remove }) : null;
    store.setFlagsMany(accountId, folder, ids, patch);
    if (change) mailSync.kick(accountId);
  }

  /** Deleted for good, here and at the server (IMAP \Deleted and EXPUNGE). */
  function expungeMessages(accountId, folder, ids) {
    if (!ids?.length) return;
    const change = mailSync.record(accountId, { kind: 'expunge', folder, items: mailSync.itemsOf(accountId, folder, ids) });
    store.removeMany(accountId, folder, ids);
    if (change) mailSync.kick(accountId);
  }

  // Where a saved draft went when it was saved again, this run: a form still
  // holding the place it had replaces the draft as it is now, never adds a
  // second one.
  const draftsMoved = new Map();
  const placeKey = (p) => JSON.stringify([p.accountId, p.folder, p.id]);
  const draftNow = (place) => {
    let at = place;
    const seen = new Set();
    while (!store.get(at.accountId, at.folder, at.id) && draftsMoved.has(placeKey(at)) && !seen.has(placeKey(at))) {
      seen.add(placeKey(at));
      at = draftsMoved.get(placeKey(at));
    }
    return at;
  };

  /** The rules' changes, made as the window's are: at the server too. */
  const ruleActs = (accountId) => ({
    flags: (folder, ids, patch) => markMessages(accountId, folder, ids, patch),
    copy: (folder, ids, to) => {
      const change = mailSync.record(accountId, { kind: 'copy', folder, to, items: mailSync.itemsOf(accountId, folder, ids) });
      for (const id of ids) {
        const message = store.get(accountId, folder, id);
        if (message) store.put(accountId, to, { ...message, uid: null }, { force: true });
      }
      store.upsertFolder(accountId, { path: to, name: String(to).split('/').pop() });
      if (change) mailSync.kick(accountId);
    },
    move: (folder, ids, to) => fileMessages(accountId, folder, ids, to),
    remove: (folder, ids) => expungeMessages(accountId, folder, ids),
  });

  /**
   * The junk settings for an account and what the filter has learned. Outlook
   * keeps Junk Email Options per account: an account's own options, once it
   * has them, over the ones every account shares until then — which are what
   * an older settings file kept for all. What the filter has learned is one,
   * for every account.
   */
  const OWN_JUNK = ['level', 'safe', 'blocked', 'trustContacts', 'safeRecipients', 'blockedTlds', 'blockedEncodings'];
  const ownJunk = () => stores.settings.get('mail.junkAccounts', null) || {};
  const junk = (accountId = null) => {
    const shared = junkSettings(stores.settings.get('mail.junk', null));
    const own = accountId ? ownJunk()[accountId] : null;
    return own ? { ...junkSettings(own), model: shared.model } : shared;
  };
  /** What the filter has learned, kept; the options left as they are. */
  const saveModel = (model) => stores.settings.set('mail.junk', { ...junkSettings(stores.settings.get('mail.junk', null)), model });
  /** Options kept — an account's own from now on, or the shared ones — with what was learned. */
  const saveJunk = (settings, accountId = null) => {
    const options = Object.fromEntries(OWN_JUNK.map((k) => [k, settings[k]]));
    if (!accountId) {
      stores.settings.set('mail.junk', { ...options, model: settings.model });
      return;
    }
    stores.settings.set('mail.junkAccounts', { ...ownJunk(), [accountId]: options });
    saveModel(settings.model);
  };
  /** What the window shows of them: everything but the word counts, and whose they are. */
  const junkView = (s = junk(), accountId = null) => ({
    level: s.level, safe: s.safe, blocked: s.blocked, trustContacts: s.trustContacts,
    safeRecipients: s.safeRecipients, blockedTlds: s.blockedTlds, blockedEncodings: s.blockedEncodings,
    encodings: Object.entries(JUNK_ENCODINGS).map(([key, e]) => ({ key, label: e.label })),
    learned: { junk: s.model.junk, good: s.model.good }, ready: junkReady(s.model), minimum: MIN_LEARNED,
    accountId, own: Boolean(accountId && ownJunk()[accountId]),
  });

  /*
   * What the person has called safe (mail-safe.js): a message, kept here by
   * account and Message-ID, and its sender, on the Safe Senders list. A file
   * opened from disk and an archive opened in place carry whatever headers
   * whoever made them wrote, so no sender is vouched for there: only the
   * message itself can be safe.
   */
  // Which headers each account's own server writes, learnt from the mail fetched from it.
  const serverNames = createServerNames({ settings: stores.settings, store, account: (id) => live(id), now });
  const safeMarks = () => stores.settings.get('mail.safeMessages', null) || {};
  const keepMarks = (marks) => stores.settings.set('mail.safeMessages', marks);
  const hasSenders = (accountId) => !isArchive(accountId) && !isOpened(accountId);
  /** The options an account reads are the ones written: its own when it has them, else the shared ones. */
  const listsOf = (accountId) => (ownJunk()[accountId] ? accountId : null);
  const fromOf = (message) => String(message?.from?.[0]?.address || '').trim().toLowerCase();
  /** How a message opens: what `insight` says as `safety`. */
  let frames = 0;
  const safetyOf = (accountId, message) => {
    const { safe, blocked } = hasSenders(accountId) ? junk(accountId) : { safe: [], blocked: [] };
    return safetyFor(message, { marked: isMarkedSafe(safeMarks(), accountId, message), safe, blocked, names: serverNames.namesFor(accountId) });
  };
  /**
   * The messages marked safe and, with `sender`, their senders: only one the
   * mail server vouched for, never one's own address. `unblock` (Not junk)
   * takes a sender off the Blocked list too; otherwise a blocked one stays.
   * Answers the addresses added and why one was held back.
   */
  const keepSafe = (accountId, messages, { sender = true, unblock = false } = {}) => {
    let marks = safeMarks();
    const added = [];
    let held = null;
    const own = accounts().map((a) => String(a.email || '').toLowerCase());
    for (const message of messages) {
      marks = markSafeMessage(marks, accountId, message);
      const address = fromOf(message);
      if (!sender || !hasSenders(accountId) || !address || own.includes(address)) continue;
      const settings = junk(accountId);
      const blocked = onList(settings.blocked, address);
      if (blocked && !unblock) { held = 'blocked'; continue; }
      if (!blocked && onList(settings.safe, address)) continue;
      const vouched = senderVouched(message, serverNames.namesFor(accountId));
      if (!vouched.ok) { held = vouched.why; continue; }
      const next = listJunkSender(settings, address, 'safe');
      // The whole domain is blocked: that stands until it is taken off by hand.
      if (onList(next.blocked, address)) { held = 'blocked'; continue; }
      saveJunk(next, listsOf(accountId));
      added.push(address);
    }
    keepMarks(marks);
    return { added, held };
  };
  /**
   * A rules pass over a folder's rows. Each message a rule takes is read before
   * it counts, which corrects a row an older reader made, and the pass is then
   * planned again from the rows as they are.
   */
  const planOver = (accountId, folder, rules) => {
    const listed = () => store.list(accountId, folder, { limit: 100000 }).rows.map((r) => ({ ...r, folder }));
    for (const { row } of planRules(listed(), rules)) store.get(accountId, folder, row.id);
    const rows = listed();
    return { rows, plan: planRules(rows, rules) };
  };

  /** Messages by where they are: kept here, or read from an archive opened in place. */
  const messagesAt = async (accountId, folder, ids) => {
    const found = [];
    for (const id of ids || []) {
      const message = isArchive(accountId) ? await desk.message({ accountId, folder, id }) : store.get(accountId, folder, id);
      if (message) found.push(message);
    }
    return found;
  };

  const find = (id) => {
    const account = accounts().find((a) => a.id === id);
    if (!account) throw new Error('That account is not set up.');
    return account;
  };

  /**
   * What "new mail arrived" means, whichever door it came through — an IMAP
   * fetch for a live account, or `deliverTest` standing in for one under a
   * check. Rules run first, exactly as they always have; automatic replies
   * run after, over the same arrival, so a rule that moves a message to
   * another folder does not also silence an out-of-office reply that owes
   * nobody an explanation about which folder it landed in.
   */
  /*
   * Mail arrived, told to the other packs in this process (mail.onArrived,
   * Mail 2.25): Calendar hears of invitations as they come instead of
   * reading the Inboxes every 90 seconds. Each arrival is told once, after
   * the junk filter, the rules and the automatic replies, with what arrived
   * as it was before the rules filed any of it, and the text of each
   * calendar part, so a listener need not read the message again. Junk is
   * not told. A listener that throws is passed over; nothing waits on one.
   */
  const arrivedListeners = new Set();
  const CALENDAR_PART = (a) => /text\/calendar|application\/ics/i.test(a?.type || '') || /\.ics$/i.test(a?.filename || '');
  function arrivalOf(accountId, folder, messages) {
    const invitations = [];
    for (const m of messages) {
      const index = (m.attachments || []).findIndex(CALENDAR_PART);
      if (index < 0) continue;
      const a = m.attachments[index];
      let text = null;
      try {
        const bytes = a.stored ? store.attachmentBytes(accountId, folder, m.id, a.stored) : null;
        text = bytes && bytes.length <= 512 * 1024 ? Buffer.from(bytes).toString('utf8') : null;
      } catch {
        text = null;
      }
      invitations.push({
        id: m.id,
        index,
        messageId: m.messageId || null,
        subject: m.subject || '',
        from: m.from?.[0] ? { name: m.from[0].name || '', address: m.from[0].address || '' } : null,
        method: (text && /^METHOD:([A-Za-z-]+)/im.exec(text)?.[1]?.toUpperCase()) || null,
        text,
      });
    }
    // Who each message is from and what it is about, and the kind of folder it came to: what a notification says
    // (main/watch-mail.js). Never the words of the message itself.
    const brief = messages.map((m) => ({
      id: m.id,
      subject: m.subject || '',
      from: m.from?.[0] ? { name: m.from[0].name || '', address: m.from[0].address || '' } : null,
      unread: m.unread !== false,
      date: m.date || null,
    }));
    return { accountId, folder, role: roleOf(accountId, folder), ids: messages.map((m) => m.id), count: messages.length, at: new Date(now()).toISOString(), invitations, messages: brief };
  }
  function tellArrived(event) {
    for (const listener of [...arrivedListeners]) {
      try {
        const r = listener(event);
        if (r && typeof r.catch === 'function') r.catch(() => {});
      } catch {
        /* one listener's fault is its own */
      }
    }
  }

  async function runArrivalPipeline(accountId, folder, ids) {
    if (!ids?.length) return { filed: null, autoReplied: 0, junked: 0 };
    // The messages that arrived, by name: the newest dates are not them
    // when one comes late carrying the date it was written.
    let rows = store.headers(accountId, folder, ids);

    // Junk first, and only for what lands in the Inbox: what the filter
    // files there is not for a rule to sort or an automatic reply to answer.
    // The message keeps why, for the reading pane to say.
    let junked = 0;
    if (roleOf(accountId, folder) === 'inbox') {
      const settings = junk(accountId);
      const isContact = (address) => isKnownContact(contacts, address);
      const marks = safeMarks();
      const isSafeMessage = (message) => isMarkedSafe(marks, accountId, message);
      const names = serverNames.namesFor(accountId);
      const to = folderFor(accountId, 'junk') || 'Junk';
      const kept = [];
      const notes = new Map();
      for (const row of rows) {
        const message = store.get(accountId, folder, row.id);
        const verdict = message ? junkVerdict(message, settings, { isContact, isSafeMessage, names }) : { junk: false };
        if (!verdict.junk) {
          kept.push(row);
          continue;
        }
        notes.set(row.id, { why: verdict.why, reason: JUNK_REASONS[verdict.why], score: verdict.score });
        junked++;
      }
      // Taken out of the Inbox in one write of its index, not one a message, and filed at the server too.
      if (notes.size) fileMessages(accountId, folder, [...notes.keys()], to, { junk: true, shape: (m) => ({ ...m, junk: notes.get(m.id) }) });
      rows = kept;
    }
    const freshMessages = rows.map((r) => store.get(accountId, folder, r.id)).filter(Boolean);
    const arrived = arrivedListeners.size && freshMessages.length ? arrivalOf(accountId, folder, freshMessages) : null;

    let filed = null;
    const rules = stores.settings.get('mail.rules', []);
    if (rules.some((r) => r.enabled !== false)) {
      const plan = planRules(rows.map((r) => ({ ...r, folder })), rules);
      if (plan.length) filed = applyPlan(plan, { store, accountId, folderFor, act: ruleActs(accountId) });
    }

    let autoReplied = 0;
    const account = accounts().find((a) => a.id === accountId);
    // Replies the mail server sends itself (D-2026-10-22-01) are not sent from here too.
    if (account?.autoReply?.enabled && account.autoReply.where !== 'server') {
      const settings = account.autoReply;
      const plan = planAutoReplies(freshMessages, account, now(), {
        sentTo: settings.sentTo || [],
        isContact: settings.contactsOnly ? (address) => isKnownContact(contacts, address) : null,
      });
      for (const { message } of plan) {
        try {
          await service.send({ accountId, draft: buildReply(message, account, settings) });
          autoReplied++;
        } catch {
          /* one address that will not accept the reply should not stop the rest */
        }
      }
      if (plan.length) {
        const list = accounts();
        const at = list.findIndex((a) => a.id === accountId);
        if (at >= 0) {
          const seen = new Set([...(list[at].autoReply?.sentTo || []), ...plan.map((p) => p.to)]);
          list[at] = { ...list[at], autoReply: { ...list[at].autoReply, sentTo: [...seen] } };
          setAccounts(list);
        }
      }
    }

    if (arrived) tellArrived({ ...arrived, filedByRules: Boolean(filed) });
    return { filed, autoReplied, junked };
  }

  /**
   * Send whatever is due, then sleep until the next one.
   *
   * One timer for the whole queue rather than one per message: a queue read
   * from settings after a restart has no timers at all, and rebuilding N of
   * them would be a way to get N sends out of one message. The queue is the
   * truth; the timer is only how we wake up — and the truth is read through
   * `now()`, so a test can move the clock and call this directly instead of
   * waiting on a real timer.
   *
   * A failure never loses the message. It goes back in the Outbox carrying
   * the error, due again in `RETRY_DELAY_MS`, and stays there — waiting on
   * either that automatic retry or a person pressing Retry — for as long as
   * it keeps failing. Nothing here moves it to Drafts on its own; that is a
   * choice `cancel` (called from the window) makes, never a silent one.
   */
  let outboxTimer = null;

  /**
   * A queued message's attachments, copied out of the temporary folder they
   * are picked from, which is cleared at each start: a message scheduled for
   * next week went without them. Kept sealed with the rest of the mail.
   */
  function keepAttachments(accountId, id, draft) {
    if (!draft?.attachments?.length) return draft;
    return {
      ...draft,
      attachments: draft.attachments.map((a, n) => {
        if (!a.path) return a;
        const kept = store.writeOutgoing(accountId, `queued-${id}-${n}`, fs.readFileSync(a.path));
        return { filename: a.filename, size: a.size ?? null, kept };
      }),
    };
  }
  /**
   * A queued message as the settings hold it: its words go with its
   * attachments, sealed with the rest of the mail, because settings are plain
   * text whatever the profile's password. The address and the subject stay,
   * which is what the Outbox lists.
   */
  function keepQueued(accountId, id, draft) {
    const kept = keepAttachments(accountId, id, draft);
    const words = Object.fromEntries(['text', 'html', 'raw'].filter((k) => typeof kept?.[k] === 'string').map((k) => [k, kept[k]]));
    if (!Object.keys(words).length) return kept;
    const rest = { ...kept };
    for (const k of Object.keys(words)) delete rest[k];
    return { ...rest, keptWords: store.writeOutgoing(accountId, `queued-${id}-words`, Buffer.from(JSON.stringify(words), 'utf8')) };
  }
  /** A queued draft with its words back, or as it was when they were never taken out. */
  function withWords(draft) {
    if (!draft?.keptWords) return draft;
    const { keptWords, ...rest } = draft;
    return { ...rest, ...JSON.parse(Buffer.from(store.readOutgoing(keptWords)).toString('utf8')) };
  }
  /** The draft as SMTP takes it, its words and each kept attachment read back. */
  function draftToSend(queued) {
    const draft = withWords(queued);
    if (!draft?.attachments?.some((a) => a.kept)) return draft;
    return { ...draft, attachments: draft.attachments.map((a) => (a.kept ? { filename: a.filename, content: store.readOutgoing(a.kept) } : a)) };
  }
  // The messages on their way to the server this moment, in this run of the program.
  const goingNow = new Set();
  /** The draft each window has open in Compose (service.composing), by the window's id. */
  const composingNow = new Map();
  const composingWatched = new Set();
  /** The id a draft Mail made is known by, from its Message-ID ("draft-<id>"), or null for one made elsewhere. */
  // Whether a draft is to be signed and encrypted is kept with it, in a header
  // of its own, so it goes with the draft to the server (B156).
  const SECURITY_HEADER = 'X-Rutba-Security';
  const securityLine = (smime) => ['sign', 'encrypt'].filter((k) => smime?.[k]).join(', ');
  const securityOf = (m) => {
    const held = (m?.headers || []).find((h) => String(h.key || h.name || '').toLowerCase() === SECURITY_HEADER.toLowerCase());
    if (!held) return null;
    const said = String(held.value || '').toLowerCase().split(',').map((w) => w.trim());
    return { sign: said.includes('sign'), encrypt: said.includes('encrypt') };
  };

  const draftIdOf = (m) => (String(m?.messageId || '').startsWith('draft-') ? String(m.messageId).slice(6) : null);
  /**
   * A draft kept here, as Save draft takes it: its recipients, subject, words
   * with their formatting, attachments and the chain a reply carries, under
   * the id it is known by. A picture in the words goes back in as data, as
   * Compose puts it back when a draft is opened (pictureInline).
   */
  function draftFromStored(accountId, folder, id, m) {
    const line = (v) => (Array.isArray(v) ? v : v ? [v] : []).map(addressLine).filter(Boolean).join(', ');
    const bytesOf = (a) => store.attachmentBytes(accountId, folder, id, a.stored);
    let html = m.html || null;
    if (html) {
      for (const a of (m.attachments || []).filter((x) => x.inline && x.contentId && x.stored)) {
        try {
          html = html.split(`cid:${a.contentId}`).join(`data:${a.type || 'application/octet-stream'};base64,${bytesOf(a).toString('base64')}`);
        } catch { /* a picture that is not kept stays as it was named */ }
      }
    }
    const attachments = [];
    for (const a of (m.attachments || []).filter((x) => !x.inline && x.stored)) {
      try {
        attachments.push({ filename: a.filename || 'attachment', content: bytesOf(a), ...(a.type ? { contentType: a.type } : {}) });
      } catch { /* one that cannot be read is left out, and the rest kept */ }
    }
    const draftId = draftIdOf(m);
    const smime = securityOf(m);
    return {
      ...(draftId ? { id: draftId } : {}),
      ...(smime ? { smime } : {}),
      to: line(m.to),
      cc: line(m.cc),
      bcc: m.draftBcc || line(m.bcc),
      subject: m.subject || '',
      text: m.text || '',
      html: html || undefined,
      attachments,
      inReplyTo: m.inReplyTo || undefined,
      references: m.references?.length ? m.references : undefined,
    };
  }
  /**
   * Gmail accounts asked about the "Archive" label an earlier version made
   * (B62), by account: 'never' (declined for good) or 'moved' (the person
   * said yes). "Not now" is kept for this run only; the count each offer
   * gave, so a yes moves what was counted and nothing that came after.
   */
  const ARCHIVE_LABEL_KEY = 'mail.archiveLabel';
  const archiveLabelLater = new Set();
  const archiveOffers = new Map();
  const archiveOffered = new Set();
  /**
   * The label 2.27 made on a Gmail account when a message was archived: a
   * folder at the top named Archive that is not the server's All Mail. 2.28
   * and later archive into All Mail, so the mail under it is better there.
   */
  function oldArchiveLabel(accountId) {
    const account = accounts().find((a) => a.id === accountId);
    if (!account || account.local || !account.server?.gmail) return null;
    const all = (store.folders(accountId) || []).filter((f) => !f.local);
    const allMail = all.find((f) => f.specialUse === '\\All')?.path || null;
    const label = all.find((f) => /^archive$/i.test(f.path) && f.specialUse !== '\\All')?.path || null;
    return allMail && label ? { label, allMail } : null;
  }
  /** Accounts whose older drafts have all reached the server (B61), those being taken now, and the drafts tried in this run of the program. */
  const DRAFTS_CARRIED_KEY = 'mail.draftsCarried';
  const carryingDrafts = new Set();
  const carriedThisRun = new Set();
  /**
   * The drafts 2.27 and earlier kept here that the server has not got: made
   * by Mail under an id with no domain ("draft-<uuid>"; 2.28 and later give
   * theirs one), in a Drafts folder, with no UID. Answers them all (`left`)
   * and those to try now (`now`): not on the account's line already, not
   * open in Compose, and not tried already in this run, so a server that
   * will not take one is asked again at the next start, not at every fetch.
   */
  function draftsToCarry(accountId) {
    const onLine = new Set(store.changes(accountId).items.filter((c) => c.kind === 'draft').map((c) => `${c.folder}\u0000${c.id}`));
    const left = [];
    const now = [];
    for (const f of (store.folders(accountId) || []).filter((x) => classifyFolder(x).role === 'drafts')) {
      for (const r of store.list(accountId, f.path, { limit: 1e7 }).rows) {
        if (r.uid != null || r.hereOnly || !/^draft-[^@]+$/.test(String(r.messageId || ''))) continue;
        // Waiting on the line: not sent twice, and not done until the server has it.
        left.push(r);
        if (onLine.has(`${f.path}\u0000${r.id}`)) continue;
        if (carriedThisRun.has(`${accountId}\u0000${r.messageId}`)) continue;
        if (service.draftIsOpen({ accountId, folder: f.path, id: r.id, draftId: draftIdOf(r) })) continue;
        now.push({ folder: f.path, id: r.id, messageId: r.messageId });
      }
    }
    return { left, now };
  }
  function forgetKept(draft) {
    if (draft?.keptWords) fs.rmSync(draft.keptWords, { force: true });
    for (const a of draft?.attachments || []) if (a.kept) fs.rmSync(a.kept, { force: true });
  }
  /** A message the server has taken, kept in Sent here and, where it is not kept for us, at the server. */
  function fileSentCopy({ accountId, account, draft, made, info }) {
    // A sent message belongs in Sent whether or not the server puts it there.
    let stored;
    if (made) {
      // The Sent copy is the message as it went, so it is read as its recipients read it.
      stored = parseMessage(made);
    } else {
      const extra = [];
      if (draft.inReplyTo) extra.push(`In-Reply-To: <${draft.inReplyTo}>`);
      if (draft.references?.length) extra.push(`References: ${draft.references.map((r) => `<${r}>`).join(' ')}`);
      for (const [k, v] of Object.entries(draft.headers || {})) extra.push(`${k}: ${v}`);
      stored = parseMessage(
        `From: ${account.email}\r\nTo: ${draft.to}\r\nSubject: ${draft.subject || ''}\r\n` +
          `Date: ${new Date(now()).toUTCString()}\r\nMessage-ID: <${info.messageId || crypto.randomUUID()}>\r\n` +
          `${extra.length ? extra.join('\r\n') + '\r\n' : ''}\r\n${draft.text || ''}`
      );
    }
    stored.unread = false;
    const sent = folderFor(accountId, 'sent') || 'Sent';
    const id = store.put(accountId, sent, stored) || messageKey(stored);
    if (!(store.folders(accountId) || []).some((f) => f.path === sent)) store.upsertFolder(accountId, { path: sent, name: sent.split('/').pop(), role: 'sent' });
    // And in Sent at the server, unless the server keeps its own copy of what it sends (Gmail, Outlook).
    if (made && live(accountId) && !serverKeepsSent(account)) {
      const file = store.writeOutgoing(accountId, `${id}.eml`, Buffer.isBuffer(made) ? made : Buffer.from(made));
      if (mailSync.record(accountId, { kind: 'append', folder: sent, file, id, messageId: stored.messageId || null })) mailSync.kick(accountId);
    }
  }

  /**
   * Back in the form: each kept attachment as a file again. Nothing kept is let
   * go here: that is for the caller, with forgetKept, once the message is safe
   * somewhere else. Anything that fails on the way leaves it all where it was.
   */
  function takeBackKept(queued) {
    const draft = withWords(queued);
    if (!draft?.attachments?.some((a) => a.kept)) return draft;
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-office-'));
    const attachments = draft.attachments.map((a, n) => {
      if (!a.kept) return a;
      const file = path.join(dir, `${n}-${path.basename(String(a.filename || 'attachment')).replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_')}`);
      fs.writeFileSync(file, store.readOutgoing(a.kept));
      return { filename: a.filename, size: a.size ?? null, path: file };
    });
    return { ...draft, attachments };
  }
  // Two callers can ask for a pass at once — `queue()` fires one the moment
  // a message is added, and a person can press Retry while start-up's own
  // pass, or another queue(), is still running. A chain rather than a
  // boolean lock: each call gets a real pass over whatever the queue holds
  // once its turn comes, never a promise left over from an earlier call,
  // but never two passes touching the settings key at once either — which
  // is what let an item be read as gone before the pass that removed it
  // had actually finished sending it.
  let outboxChain = Promise.resolve();
  function pumpOutbox() {
    outboxChain = outboxChain.then(runOutboxPass, runOutboxPass);
    return outboxChain;
  }

  async function runOutboxPass() {
    if (outboxTimer) clearTimeout(outboxTimer);
    outboxTimer = null;

    // A loop rather than recursion: each turn re-reads the queue, because a
    // failure just put something back and a concurrent `queue()` may have
    // added something new, and neither should be lost waiting for a call
    // stack that already has an answer for what the queue used to hold.
    for (;;) {
      // Marked as going when this pass began, by a run that is not this one: that run stopped
      // mid-send, and whether the message left is not known. It is held for the person to decide:
      // sent again unasked it might arrive twice, and dropped it might never arrive at all.
      const outbox = stores.settings.get('mail.outbox', []).map((o) => (o.sending ? { ...o, sending: false, held: true, error: null } : o));
      if (!outbox.length) return;
      stores.settings.set('mail.outbox', outbox);

      const nowMs = now();
      const isDue = (o) => !o.held && new Date(o.at).getTime() <= nowMs;
      const due = outbox.filter(isDue).sort((a, b) => new Date(a.at) - new Date(b.at));
      const waiting = outbox.filter((o) => !o.held && !isDue(o));

      if (!due.length) {
        if (!waiting.length) return;
        const soonest = Math.min(...waiting.map((o) => new Date(o.at).getTime()));
        outboxTimer = setTimeout(() => { pumpOutbox().catch(() => {}); }, Math.min(Math.max(soonest - now(), 500), 60_000));
        outboxTimer.unref?.();
        return;
      }

      // One at a time, each marked as going just before it goes and taken off when it has. A stop
      // part way loses none of them: those not reached are still due, and the one going is held.
      const write = (change) => stores.settings.set('mail.outbox', change(stores.settings.get('mail.outbox', [])));
      for (const planned of due) {
        // Taken back or changed since this pass began.
        const item = stores.settings.get('mail.outbox', []).find((o) => o.id === planned.id);
        if (!item || !isDue(item)) continue;
        write((list) => list.map((o) => (o.id === item.id ? { ...o, sending: true } : o)));
        goingNow.add(item.id);
        try {
          const done = await service.send({ accountId: item.accountId, draft: draftToSend(item.draft) });
          write((list) => list.filter((o) => o.id !== item.id));
          forgetKept(item.draft);
          broadcast?.('mail:sent', { id: item.id, to: item.draft?.to || '', refused: done?.refused || [], notKept: Boolean(done?.notKept) });
        } catch (error) {
          const message = String(error?.message || error);
          const attempts = (item.attempts || 0) + 1;
          write((list) => list.map((o) => (o.id === item.id ? { ...o, sending: false, attempts, error: message, at: new Date(nowMs + RETRY_DELAY_MS).toISOString() } : o)));
          broadcast?.('mail:sendFailed', { id: item.id, message, attempts });
        } finally {
          goingNow.delete(item.id);
        }
      }
    }
  }

  /**
   * Can Mail send from this account? One with an outgoing server, or one
   * signed in to its provider; never a mailbox brought in from a file or an
   * archive opened in place.
   */
  const canSend = (a) => Boolean(a && !a.local && !isArchive(a.id) && (a.smtp?.host || a.auth === 'oauth'));

  /**
   * The account new mail goes from (D-2026-11-11-02, "Send new mail from"):
   * the one chosen in Accounts while it can still send, else the first that
   * can, so one account is the default without being chosen. Invitations
   * from Calendar and Talk go from it too.
   */
  const DEFAULT_KEY = 'mail.defaultAccount';
  function defaultSender() {
    const able = accounts().filter(canSend);
    const chosen = stores.settings.get(DEFAULT_KEY, null);
    return able.find((a) => a.id === chosen) || able[0] || null;
  }
  const senderView = (a) => (a ? { id: a.id, address: a.email, name: a.name || a.email } : null);

  /** The account a send from another app names (its id, or its address), or the default when it names none. */
  function senderFor(named) {
    if (named === null || named === undefined || named === '') {
      const a = defaultSender();
      if (!a) throw Object.assign(new Error('There is no mail account to send from. Add one in Mail, Accounts.'), { code: 'no-account' });
      return a;
    }
    const key = String(typeof named === 'object' ? named.id || named.address || named.email || '' : named).trim().toLowerCase();
    const a = accounts().find((x) => x.id.toLowerCase() === key) || accounts().find((x) => String(x.email || '').toLowerCase() === key);
    if (!a) throw Object.assign(new Error('That account is not set up.'), { code: 'no-account' });
    if (!canSend(a)) throw Object.assign(new Error(`Mail cannot send from ${a.email}: it has no outgoing server.`), { code: 'cannot-send' });
    return a;
  }

  /**
   * One message handed to its account's server, and kept in Sent. `whole`
   * makes the message here for any account, so the Sent copy is the message
   * as it went, its calendar part and attachments with it; otherwise only an
   * account with a server has it made here, as compose always has.
   */
  async function sendDraft(accountId, draft, { whole = false } = {}) {
    const account = find(accountId);
    // A check run's own fake transport never opens a connection, so it has
    // no use for a password either, which matters because the fixture it
    // sends through is a local, imported account (seed-mail's mbox), the
    // one kind of account that never has one to store.
    const credentials = CHECK_RUN ? { user: account.imap?.user || account.email } : await credentialsFor(account);
    // A bare word is never sent: a server would give it this account's own domain (B87).
    const bad = badRecipients(draft.to, draft.cc, draft.bcc);
    if (bad.length) throw Object.assign(new Error(`Not sent: ${bad.join(', ')} ${bad.length === 1 ? 'is' : 'are'} not a whole address (name@example.com).`), { code: 'bad-recipient', bad });
    const list = (v) => recipientAddresses(v);
    const recipients = [...list(draft.to), ...list(draft.cc), ...list(draft.bcc)];
    // The message as it goes: made here, so the copy kept in Sent is it.
    let made = null;
    if (draft.smime?.sign || draft.smime?.encrypt) {
      // Signed and/or encrypted: the message is made here, protected, and sent as it is.
      const raw = await composeRaw({ account, draft });
      made = smime.protectOutgoing(raw, { sign: Boolean(draft.smime.sign), encrypt: Boolean(draft.smime.encrypt), from: account.email, recipients: [...list(draft.to), ...list(draft.cc)], bcc: list(draft.bcc) });
      draft = { ...draft, raw: made, envelope: { from: account.email, to: recipients } };
    } else if ((whole || live(accountId)) && !draft.raw) {
      // An account with a server keeps the very bytes that went in its Sent there.
      try {
        made = await composeRaw({ account, draft });
        draft = { ...draft, raw: made, envelope: { from: account.email, to: recipients } };
      } catch (err) {
        // Asked for whole, a message that cannot be made is not sent in part.
        if (whole) throw err;
        made = null;
      }
    }
    const info = await transport.send({ account, credentials, draft });
    const refused = (info.rejected || []).map((a) => a?.address || String(a));
    // From here it has gone: nothing below may look like a failure to send, or the Outbox would send it again.
    try {
      fileSentCopy({ accountId, account, draft, made, info });
    } catch (err) {
      console.warn('mail: sent, but the copy in Sent could not be kept:', err?.message || err);
      return { messageId: info.messageId, refused, notKept: true };
    }
    // A server can take a message for some recipients and turn down others; only all of them refused is an error.
    return { messageId: info.messageId, refused };
  }

  const service = {
    accounts: () => {
      const sender = defaultSender();
      return accounts().map((a) => ({
        ...a,
        isDefault: a.id === sender?.id,
        canSend: canSend(a),
        hasPassword: Boolean(stores.secrets.get(passwordKey(a.id))),
        counts: (store.folders(a.id) || []).reduce(
          (acc, f) => {
            const c = store.counts(a.id, f.path);
            return { total: acc.total + c.total, unread: acc.unread + c.unread };
          },
          { total: 0, unread: 0 }
        ),
      }));
    },

    /**
     * The account new mail goes from, as other apps ask for it: { id,
     * address, name }, or null with no account that can send.
     */
    defaultAccount: () => senderView(defaultSender()),

    /**
     * Mail arrived, for the other packs in this process; not a window's
     * channel. `listener({ accountId, folder, role, ids, count, at, filedByRules,
     * invitations: [{ id, index, messageId, subject, from, method, text }],
     * messages: [{ id, subject, from, unread, date }] })` is called once for
     * each arrival. Answers the function that stops it.
     */
    onArrived: (listener) => {
      if (typeof listener !== 'function') throw new TypeError('onArrived takes a function.');
      arrivedListeners.add(listener);
      return () => arrivedListeners.delete(listener);
    },

    /** "Send new mail from": this account from now on. One that cannot send (an imported mailbox) is refused. */
    setDefaultAccount: ({ id }) => {
      const a = accounts().find((x) => x.id === id);
      if (!a) throw new Error('That account is not set up.');
      if (!canSend(a)) throw new Error(`Mail cannot send from ${a.email}: it has no outgoing server.`);
      stores.settings.set(DEFAULT_KEY, a.id);
      return senderView(a);
    },

    /**
     * A message another app sends from the person's own account: Calendar's
     * invitations, Talk's invitation to talk. It goes now, through the
     * account's own server (its password or its sign-in), and is kept in
     * Sent as compose's are. `account` is an account's id or address, the
     * default when left out. To, Cc and Bcc are an address, "name" <address>,
     * { name, address }, or a list of them. Each attachment is { filename,
     * content, contentType }; one of contentType 'text/calendar;
     * method=REQUEST' (or REPLY, CANCEL) goes as the invitation itself.
     * Answers { messageId, refused, accountId, from }; a failure throws, its
     * `code` 'no-account' or 'cannot-send' where there is nothing to send
     * from, and nothing is kept in Sent.
     */
    sendFrom: async ({ account = null, to = '', cc = '', bcc = '', subject = '', text = '', html = null, attachments = [], headers = null, inReplyTo = null, references = null } = {}) => {
      const from = senderFor(account);
      const draft = {
        to: addressList(to),
        cc: addressList(cc) || undefined,
        bcc: addressList(bcc) || undefined,
        subject: String(subject || ''),
        text: String(text || ''),
        html: html ? String(html) : undefined,
        headers: headers && typeof headers === 'object' ? Object.fromEntries(Object.entries(headers).map(([k, v]) => [String(k), String(v).replace(/[\r\n]+/g, ' ')])) : undefined,
        inReplyTo: inReplyTo ? String(inReplyTo).replace(/^<|>$/g, '') : undefined,
        references: Array.isArray(references) && references.length ? references.map((r) => String(r).replace(/^<|>$/g, '')) : undefined,
        attachments: (Array.isArray(attachments) ? attachments : []).map(handedAttachment),
      };
      if (!draft.to && !draft.cc && !draft.bcc) throw new Error('A message needs someone to go to.');
      const done = await sendDraft(from.id, draft, { whole: true });
      return { ...done, accountId: from.id, from: from.email };
    },

    /**
     * Where this address's mail lives: the provider table, the domain's MX
     * and SRV records, autoconfig, Microsoft autodiscover, and a knock on
     * the conventional names — see mail-discover.js. A check run never asks
     * the network. Settings that came from another client on this computer
     * are passed as `seed`, kept, and checked like the rest.
     */
    autodiscover: ({ email, seed = null, offline = false }) =>
      discoverMailServers(email, { offline: offline || CHECK_RUN, seed }),

    /**
     * The providers worth a tile of their own in Add account — Gmail,
     * Outlook, Yahoo and the rest — as plain data the dialog can draw
     * without a search: choosing one fills the servers with no network.
     */
    providers: () => providerTiles(),

    /** One provider's full table entry, whatever its id — plain data, no RegExp. */
    provider: ({ id }) => {
      const entry = KNOWN.find((k) => k.id === id) || knownProvider(String(id || ''));
      if (!entry) return null;
      return {
        id: entry.id,
        label: entry.label,
        tileLabel: entry.tileLabel || entry.label,
        domain: entry.domain || null,
        imap: entry.imap,
        smtp: entry.smtp,
        oauth: entry.oauth || null,
        note: entry.note || null,
        appPassword: entry.appPassword || null,
      };
    },

    addAccount: ({ account, password }) => {
      const id = account.id || crypto.randomUUID().slice(0, 8);
      const record = {
        id,
        email: account.email,
        name: account.name || account.email,
        imap: account.imap,
        smtp: account.smtp,
        colour: account.colour || null,
        signature: account.signature || '',
        addedAt: new Date().toISOString(),
        local: Boolean(account.local),
        // A signed-in account has no password to keep. What it has is a refresh
        // token, already in the keystore under the address, and these two say
        // which door to knock on for a live one.
        auth: account.auth === 'oauth' ? 'oauth' : 'password',
        provider: account.provider || null,
      };
      if (password) stores.secrets.set(passwordKey(id), password);
      setAccounts([...accounts().filter((a) => a.id !== id), record]);
      return record;
    },

    updateAccount: ({ id, patch, password }) => {
      const list = accounts();
      const at = list.findIndex((a) => a.id === id);
      if (at < 0) throw new Error('That account is not set up.');
      list[at] = { ...list[at], ...patch };
      if (password) stores.secrets.set(passwordKey(id), password);
      setAccounts(list);
      return list[at];
    },

    removeAccount: ({ id, keepMail }) => {
      const gone = accounts().find((a) => a.id === id);
      setAccounts(accounts().filter((a) => a.id !== id));
      stores.secrets.delete(passwordKey(id));
      // New mail goes from the first account that can send, until another is chosen.
      if (stores.settings.get(DEFAULT_KEY, null) === id) stores.settings.set(DEFAULT_KEY, null);
      // A signed-in account's refresh token goes with it, unless another account still signs in as that address.
      if (gone && (gone.auth === 'oauth' || gone.imap?.auth === 'oauth') && oauth?.signOut
        && !accounts().some((a) => a.email?.toLowerCase() === gone.email?.toLowerCase() && (a.auth === 'oauth' || a.imap?.auth === 'oauth'))) {
        oauth.signOut({ email: gone.email, provider: gone.provider });
      }
      if (!keepMail) {
        try {
          removeTree(path.join(userData, 'mail', id));
        } catch {
          /* the store may already be gone */
        }
      }
      return true;
    },

    testAccount: async ({ account, password, only = null }) => {
      const result = { imap: null, smtp: null, error: null };
      let client = null;
      if (only !== 'smtp') try {
        const { ImapFlow } = await import('imapflow');
        client = new ImapFlow({
          host: account.imap.host,
          port: account.imap.port,
          secure: account.imap.secure,
          ...imapUpgrade(account.imap),
          auth: { user: account.imap.user || account.email, pass: password },
          logger: false,
        });
        // As imapFor: a dropped connection fails the test, it is not thrown in the main process.
        client.on('error', () => {});
        await client.connect();
        const list = await client.list();
        // What the server said it was: its ID answer and its capabilities (Gmail's own extension, Exchange's).
        const info = client.serverInfo || {};
        const banner = [info.name, info.vendor, info.version, ...[...(client.capabilities?.keys?.() || [])]].filter(Boolean).join(' ');
        result.imap = { ok: true, folders: list.length, banner };
        await client.logout();
      } catch (err) {
        result.imap = { ok: false, message: err.message };
        result.error = err.message;
        // A test that failed half-way left its connection open for good: one
        // more socket held against the server for every address tried.
        try {
          client?.close();
        } catch {
          /* never opened */
        }
      }
      if (only !== 'imap') try {
        const nodemailer = (await import('nodemailer')).default;
        const transport = nodemailer.createTransport({
          host: account.smtp.host,
          port: account.smtp.port,
          secure: account.smtp.secure,
          // A plain port is upgraded with STARTTLS before a password is sent, or not used.
          requireTLS: !account.smtp.secure,
          auth: { user: account.smtp.user || account.email, pass: password },
        });
        await transport.verify();
        result.smtp = { ok: true };
      } catch (err) {
        result.smtp = { ok: false, message: err.message };
        result.error = result.error || err.message;
      }
      return result;
    },

    /**
     * Set an account up from its address and password, trying hard: every
     * incoming server discovery found, best first, with the address and with
     * the name before the @, until one signs in, then the outgoing servers
     * the same way (mail-setup.js). Nothing is kept; the answer says what was
     * tried, without the password. A check run asks no network: it takes
     * the provider table's servers untried. Servers the domain's records
     * name outside it come back as 'confirm', to be agreed to by name and
     * passed as `confirmed`.
     */
    setupAccount: async ({ email, password = '', name = '', user = '', imap = null, smtp = null, confirmed = [] }) => {
      // A check run's stand-in for a domain whose records name servers elsewhere: the flow, never the network.
      const staged = CHECK_RUN ? discoveryForTest.get(String(email).split('@')[1]?.toLowerCase()) : null;
      if (staged) {
        const ok = async () => ({ ok: true, folders: 3, banner: 'Dovecot ready' });
        const r = await setupAccount({ email, password, name, user, imap, smtp, confirmed, discover: async (_, o = {}) => (o.offline ? { provider: null, oauth: null } : staged), tryImap: ok, trySmtp: ok });
        delete r.found;
        return { ...r, untried: true };
      }
      if (CHECK_RUN) {
        if (!isAddress(email)) return { outcome: 'not-an-address', provider: null, tried: [] };
        const found = await discoverMailServers(email, { offline: true });
        const inServer = imap?.host ? { ...imap, secure: imap.port === 993 } : found.imap;
        const outServer = smtp?.host ? { ...smtp, secure: smtp.port === 465 } : found.smtp || inServer;
        if (!inServer) return { outcome: 'not-found', provider: found.provider, tried: [] };
        if (!password) return { outcome: found.oauth ? 'sign-in' : 'password', provider: found.provider, tried: [] };
        const pick = (s) => ({ host: s.host, port: s.port, secure: s.secure, starttls: !s.secure });
        return { outcome: 'ready', account: { email, name: name || email, imap: pick(inServer), smtp: pick(outServer), provider: found.provider?.id || null }, provider: found.provider, server: found.provider?.label || null, untried: true, tried: [] };
      }
      const r = await setupAccount({
        email,
        password,
        name,
        user,
        imap,
        smtp,
        confirmed,
        discover: (address, options = {}) => discoverMailServers(address, { offline: Boolean(options.offline) }),
        tryImap: async (server, u, pass) => {
          const t = await service.testAccount({ account: { email, imap: { ...server, user: u }, smtp: { host: 'localhost', port: 1, secure: false } }, password: pass, only: 'imap' });
          return { ok: Boolean(t.imap?.ok), message: t.imap?.message, folders: t.imap?.folders, banner: t.imap?.banner };
        },
        trySmtp: async (server, u, pass) => {
          const t = await service.testAccount({ account: { email, imap: null, smtp: { ...server, user: u } }, password: pass, only: 'smtp' });
          return { ok: Boolean(t.smtp?.ok), message: t.smtp?.message };
        },
      });
      delete r.found;
      return r;
    },

    /**
     * Many accounts at once, from rows of text: an address and a password a
     * line, separated by a space, tab, comma, semicolon, colon or bar, or a
     * table with a header naming its columns (@rutba/mailbox/account-rows).
     * Each row is set up as setupAccount does, three at a time, and kept
     * when it signs in; a row for a provider that signs in with its own
     * browser page is said to want that. An address already set up is left
     * as it is. Progress goes out a row at a time; no answer holds a password.
     */
    addAccounts: async ({ text = '', rows: given = null, job = crypto.randomUUID() }) => {
      // Rows read by the window (its box cleared once read), or text to read here.
      const rows = given ? checkRows(given.map((r) => ({ line: r.line, email: String(r.email || '').trim(), password: String(r.password || ''), name: r.name, user: r.user, imap: r.imap, smtp: r.smtp, unreadable: Boolean(r.unreadable) }))) : parseAccountRows(text).rows;
      const have = new Set(accounts().map((a) => String(a.email).toLowerCase()));
      const results = rows.map((r) => ({ line: r.line, email: r.email, outcome: ['not-an-address', 'repeated', 'unreadable'].includes(r.problem) ? r.problem : have.has(r.email.toLowerCase()) ? 'exists' : 'waiting' }));
      const tell = (i, extra = {}) => broadcast?.('mail:accountsProgress', { job, index: i, ...results[i], ...extra });
      let next = 0;
      const work = async () => {
        while (next < rows.length) {
          const i = next++;
          if (results[i].outcome !== 'waiting') {
            tell(i);
            continue;
          }
          await setUpRow({ job, index: i, row: rows[i], result: results[i], tell: () => tell(i), have });
        }
      };
      await Promise.all([work(), work(), work()]);
      return { job, results };
    },

    /**
     * The person agreed, by name, to the servers a row's domain named
     * elsewhere: that row (held in memory since) is set up with them now.
     * `hosts` must be the ones shown; a server named since that is not
     * among them is still not sent the password.
     */
    confirmAccounts: async ({ job, index, hosts = [] }) => {
      const key = `${job}|${index}`;
      const held = awaitingAgreement.get(key);
      if (!held) throw new Error('That row is no longer waiting: add it again.');
      awaitingAgreement.delete(key);
      clearTimeout(held.timer);
      const tell = () => broadcast?.('mail:accountsProgress', { job, index, ...held.result });
      await setUpRow({ job, index, row: held.row, result: held.result, tell, have: new Set(accounts().map((a) => String(a.email).toLowerCase())), confirmed: hosts });
      return { ...held.result };
    },

    /** Forget the rows of a job still waiting for agreement, with their passwords (the dialog closed). */
    forgetAccountsJob: ({ job }) => {
      let forgotten = 0;
      for (const [key, held] of awaitingAgreement) {
        if (!key.startsWith(`${job}|`)) continue;
        clearTimeout(held.timer);
        awaitingAgreement.delete(key);
        forgotten++;
      }
      return { forgotten };
    },

    /** For a check run only: a domain whose records name servers elsewhere, to show the agreement asked for. */
    discoveryForTest: ({ domain, found = null }) => {
      if (!CHECK_RUN) throw new Error('Discovery is staged only during verification.');
      if (found) discoveryForTest.set(String(domain).toLowerCase(), found);
      else discoveryForTest.delete(String(domain).toLowerCase());
      return { staged: discoveryForTest.size };
    },

    /**
     * Accounts from a file, set up at once: the file another client kept,
     * or the one an administrator hands out. A JSON array of entries such as
     * { email, password, host, port, smtpHost, smtpPort, smtpSecure } — or
     * an object of them, or { accounts: [...] } — read loosely, see
     * accountFromEntry. `only` names the addresses wanted. Each is tried
     * before it is kept, as the dialog does, unless `test` is off; a check
     * run never asks the network and keeps them untried. An address
     * already set up is left as it is. The answer names addresses and
     * outcomes and never a password, and the file is not changed.
     */
    importAccounts: async ({ path: target, only = null, test = true }) => {
      const raw = JSON.parse(fs.readFileSync(target, 'utf8'));
      const entries = Array.isArray(raw)
        ? raw
        : Array.isArray(raw?.accounts)
          ? raw.accounts
          : raw && typeof raw === 'object'
            ? Object.entries(raw).map(([key, value]) => (value && typeof value === 'object' ? { email: value.email || key, ...value } : null))
            : [];
      const wanted = only && only.length ? new Set(only.map((e) => String(e).trim().toLowerCase())) : null;
      const have = new Set(accounts().map((a) => String(a.email).toLowerCase()));
      const result = { added: [], skipped: [], failed: [], total: entries.length, chosen: 0 };
      for (const entry of entries) {
        const shaped = accountFromEntry(entry);
        const email = (shaped?.email || String(entry?.email || '')).toLowerCase();
        if (wanted && !wanted.has(email)) continue;
        result.chosen++;
        if (!shaped) {
          result.skipped.push({ email: email || '(no address)', reason: 'no address or no server' });
          continue;
        }
        if (have.has(email)) {
          result.skipped.push({ email, reason: 'already set up' });
          continue;
        }
        const password = passwordOf(entry);
        if (!password) {
          result.skipped.push({ email, reason: 'no password' });
          continue;
        }
        let tried = null;
        if (test && !CHECK_RUN) {
          tried = await service.testAccount({ account: shaped, password });
          if (!tried.imap?.ok) {
            result.failed.push({ email, message: tried.imap?.message || tried.error || 'could not sign in' });
            continue;
          }
        }
        const record = service.addAccount({ account: shaped, password });
        have.add(email);
        result.added.push({
          id: record.id,
          email,
          imap: `${shaped.imap.host}:${shaped.imap.port}`,
          smtp: `${shaped.smtp.host}:${shaped.smtp.port}`,
          folders: tried?.imap?.folders ?? null,
          smtpOk: tried ? Boolean(tried.smtp?.ok) : null,
          smtpMessage: tried && !tried.smtp?.ok ? tried.smtp?.message || null : null,
        });
      }
      return result;
    },

    folders: ({ accountId }) => {
      const stored = store.folders(accountId);
      return stored
        .map((f) => ({ ...f, ...classifyFolder(f), ...store.counts(accountId, f.path) }))
        .sort((a, b) => a.order - b.order || a.path.localeCompare(b.path));
    },

    /**
     * Fetch an account's mail (mail-sync.js): the changes made here sent
     * first, then what is new in the Inbox, in `folder` if one is named and
     * in every folder fetched before, by UID from the last one seen, with the
     * marks and deletions made at the server elsewhere. One fetch of an
     * account at a time; asked again meanwhile, the next one is shared. An
     * imported mailbox has nothing to fetch.
     *
     * Rules and automatic replies both run on arrival, over what has just
     * arrived rather than over the whole folder: re-running either across
     * 50,000 old messages every fetch would be a different and much slower
     * feature. See runArrivalPipeline.
     */
    sync: async ({ accountId, folder, limit = 300 }) => {
      const account = find(accountId);
      if (account.local) return { added: 0, total: store.counts(accountId, folder || 'Inbox').total, local: true };
      const r = await mailSync.fetch(accountId, { folder: folder || null, limit });
      const total = store.counts(accountId, folder || folderFor(accountId, 'inbox') || 'INBOX').total;
      // A fetch that brought nothing new can still have marks or deletions from elsewhere to show.
      if (r.added || r.changed) broadcast?.('mail:new', { accountId, folder, count: r.added || 0, filed: r.filed || null, junked: r.junked || 0 });
      // The whole account fetched, its folders known: drafts an earlier version kept only here go to the server, in the background (B61).
      if (!folder) service.carryOldDrafts({ accountId }).catch(() => {});
      // And on Gmail, the offer to move the mail under the "Archive" label 2.27 made to All Mail, told once a run (B62).
      if (!folder && !archiveOffered.has(accountId)) {
        service.archiveLabelOffer({ accountId }).then((offer) => {
          if (!offer) return;
          archiveOffered.add(accountId);
          broadcast?.('mail:archiveLabelOffer', offer);
        }).catch(() => {});
      }
      return { added: r.added || 0, filed: r.filed || null, autoReplied: r.autoReplied || 0, junked: r.junked || 0, total };
    },

    /**
     * A fake message arriving, so a window check can prove rules and
     * automatic replies without a network connection to an inbox — the same
     * way `fakeTransport` proves a send without a network connection to send
     * it on. Refused outside a check run: this is a seam for the harness,
     * not a feature for a real mailbox. `server` is the name the account's
     * own server signs its checks with, as if learnt from earlier mail.
     */
    deliverTest: ({ accountId, folder = 'Inbox', raw, server = null }) => {
      if (!CHECK_RUN) throw new Error('deliverTest only runs during verification.');
      find(accountId); // throws its own message if the account is not set up
      if (server) serverNames.stand(accountId, [server]);
      const parsed = parseMessage(raw);
      parsed.unread = true;
      const ids = [];
      const added = store.putMany(accountId, folder, [parsed], { ids });
      store.upsertFolder(accountId, { path: folder, name: folder, ...classify(folder) });
      return runArrivalPipeline(accountId, folder, ids).then(({ filed, autoReplied, junked }) => {
        if (added) broadcast?.('mail:new', { accountId, folder, count: added, filed, junked });
        return { added, autoReplied, junked };
      });
    },

    messages: ({ accountId, folder, offset = 0, limit = 100, query = '', unreadOnly = false }) =>
      store.list(accountId, folder, { offset, limit, query, unreadOnly }),

    /**
     * One list across every account.
     *
     * A unified inbox is not a view of one folder; it is the same folder *role*
     * in each account, merged and re-sorted. Each row keeps the account and
     * folder it came from, because every action on it — flag, move, delete —
     * has to go back to the right store.
     */
    unified: ({ role = 'inbox', offset = 0, limit = 200, query = '', unreadOnly = false }) => {
      const rows = [];
      for (const account of accounts()) {
        const folders = store.folders(account.id) || [];
        const wanted = folders.filter((f) => (role === 'all' ? true : classifyFolder(f).role === role));
        for (const folder of wanted) {
          const page = store.list(account.id, folder.path, { limit: 1000, query, unreadOnly });
          for (const row of page.rows) {
            rows.push({ ...row, accountId: account.id, accountName: account.name || account.email, folder: folder.path });
          }
        }
      }
      rows.sort((a, b) => (b.date || '').localeCompare(a.date || ''));
      return { total: rows.length, rows: rows.slice(offset, offset + limit) };
    },

    /* ── rules ────────────────────────────────────────────────────────── */

    rules: () => stores.settings.get('mail.rules', []),

    saveRule: ({ rule }) => {
      const rules = stores.settings.get('mail.rules', []);
      const id = rule.id || crypto.randomUUID().slice(0, 8);
      const record = { ...rule, id };
      const at = rules.findIndex((r) => r.id === id);
      if (at >= 0) rules[at] = record;
      else rules.push(record);
      stores.settings.set('mail.rules', rules);
      return record;
    },

    deleteRule: ({ id }) => {
      stores.settings.set('mail.rules', stores.settings.get('mail.rules', []).filter((r) => r.id !== id));
      return { removed: true };
    },

    /**
     * What the rules would do, without doing any of it.
     *
     * The reason anybody writes a rule is the mail already sitting in the
     * folder, and the reason people distrust rules is that a wrong one moves a
     * thousand messages before they can look. So this answers first.
     */
    testRules: ({ accountId, folder, rules: only = null, limit = 40 }) => {
      const rules = only || stores.settings.get('mail.rules', []);
      const { rows, plan } = planOver(accountId, folder, rules);
      return {
        matched: plan.length,
        of: rows.length,
        sample: plan.slice(0, limit).map(({ row, rule, actions }) => ({
          id: row.id,
          subject: row.subject,
          from: row.from,
          date: row.date,
          rule: rule?.name || rule?.id || null,
          actions: actions.map((a) => (a.value ? `${a.type} → ${a.value}` : a.type)),
        })),
      };
    },

    /** Run them for real, over one folder. */
    runRules: ({ accountId, folder, rules: only = null }) => {
      const rules = only || stores.settings.get('mail.rules', []);
      const { plan } = planOver(accountId, folder, rules);
      const tally = applyPlan(plan, { store, accountId, folderFor, act: ruleActs(accountId) });
      if (tally.matched) broadcast?.('mail:new', { accountId, folder, count: 0 });
      return tally;
    },

    /** Mark a whole folder read — the button every list needs and few have. */
    markAllRead: ({ accountId, folder }) => {
      const { rows } = store.list(accountId, folder, { limit: 100000, unreadOnly: true });
      markMessages(accountId, folder, rows.map((row) => row.id), { unread: false });
      return { changed: rows.length };
    },

    /**
     * Empty a folder, for good, here and at the server. Only ever offered for
     * Trash and Junk. What it deletes there is what is here: a message that
     * reached the server since the last fetch is not deleted unseen.
     */
    emptyFolder: ({ accountId, folder }) => {
      const { rows } = store.list(accountId, folder, { limit: 100000 });
      expungeMessages(accountId, folder, rows.map((row) => row.id));
      return { removed: rows.length };
    },

    /**
     * A folder made, here and at the server: `name` inside `parent`, or at
     * the top. The server's separator between folder names is the one the
     * account's folders already use.
     */
    createFolder: ({ accountId, parent = null, name }) => {
      const delimiter = delimiterOf(accountId);
      const clean = folderName(name, delimiter);
      const to = parent ? `${parent}${delimiter}${clean}` : clean;
      if (folderThere(accountId, to)) throw new Error('There is a folder of that name already.');
      const change = mailSync.record(accountId, { kind: 'create', folder: to });
      store.upsertFolder(accountId, { path: to, name: clean, delimiter, ...classify(to) });
      if (change) mailSync.kick(accountId);
      return { path: to };
    },

    /** A folder given a new name, with the folders inside it, here and at the server. */
    renameFolder: ({ accountId, folder, name }) => {
      if (keptFolder(accountId, folder)) throw new Error('That folder keeps its name.');
      const delimiter = delimiterOf(accountId);
      const clean = folderName(name, delimiter);
      const cut = folder.lastIndexOf(delimiter);
      const to = cut < 0 ? clean : `${folder.slice(0, cut)}${delimiter}${clean}`;
      if (to === folder) return { path: folder };
      if (folderThere(accountId, to)) throw new Error('There is a folder of that name already.');
      const change = mailSync.record(accountId, { kind: 'rename', folder, to, delimiter });
      store.renameFolder(accountId, folder, to, delimiter);
      if (change) mailSync.kick(accountId);
      return { path: to };
    },

    /**
     * A folder deleted, with the folders inside it and every message in
     * them, here and at the server. The window asks first, saying how many.
     */
    deleteFolder: ({ accountId, folder }) => {
      if (keptFolder(accountId, folder)) throw new Error('That folder cannot be deleted.');
      const delimiter = delimiterOf(accountId);
      // The folders inside first, deepest first: a server deletes one folder at a time.
      const gone = (store.folders(accountId) || [])
        .map((f) => f.path)
        .filter((p) => p === folder || p.startsWith(`${folder}${delimiter}`))
        .sort((a, b) => b.length - a.length);
      let removed = 0;
      let queued = false;
      for (const p of gone) {
        removed += store.counts(accountId, p).total || 0;
        if (mailSync.record(accountId, { kind: 'deleteFolder', folder: p })) queued = true;
        store.removeFolder(accountId, p);
      }
      if (queued) mailSync.kick(accountId);
      return { folders: gone.length, removed };
    },

    message: ({ accountId, folder, id }) => {
      const message = store.get(accountId, folder, id);
      if (!message) return null;
      // Inline images are handed to the window as URLs so the message body can
      // reference them without the bytes crossing as JSON.
      const inline = {};
      for (const a of message.attachments || []) {
        if (!a.inline || !a.stored || !a.contentId) continue;
        try {
          const bytes = store.attachmentBytes(accountId, folder, id, a.stored);
          // The next message read replaces these: nothing draws them after.
          inline[a.contentId] = holdBlob(bytes, a.type, a.filename, { group: 'mail-message', generation: `${accountId}|${folder}|${id}` }).url;
        } catch {
          /* an attachment that did not survive a copy */
        }
      }
      const smimeChoice = securityOf(message);
      return { ...message, inlineUrls: inline, ...(smimeChoice ? { smimeChoice } : {}) };
    },

    /**
     * Who is watching, can I leave, and is it really them.
     *
     * Computed from the stored message alone — no network call — so it is as
     * true for a 2009 message in an imported .pst as for one that arrived a
     * minute ago. See mail-insight.js for what each part means.
     */
    insight: ({ accountId, folder, id }) => {
      const message = store.get(accountId, folder, id);
      return message ? { ...insightFor(message, { names: serverNames.namesFor(accountId) }), safety: safetyOf(accountId, message), junk: roleOf(accountId, folder) === 'junk' } : null;
    },

    /**
     * A message's page held at an address of its own, for its frame to load
     * with FRAME_POLICY. The next one a window asks for lets this one go.
     */
    frame: ({ html }) => ({
      url: holdBlob(Buffer.from(String(html || ''), 'utf8'), 'text/html; charset=utf-8', '', { group: 'mail-frame', generation: String(++frames), policy: FRAME_POLICY }).url,
    }),

    /**
     * Safety turned off, Not junk and Never Block Sender call a message safe
     * and, unless `sender` is false, its sender (keepSafe above).
     */
    markSafe: async ({ accountId, folder, ids, sender = true, unblock = false }) => keepSafe(accountId, await messagesAt(accountId, folder, ids), { sender, unblock }),

    /**
     * Safety turned on again: those messages are forgotten. Answers the Safe
     * Senders entry that still covers their sender, for the window to offer
     * to take off the list, or null.
     */
    unmarkSafe: async ({ accountId, folder, ids }) => {
      let marks = safeMarks();
      let entry = null;
      for (const message of await messagesAt(accountId, folder, ids)) {
        marks = forgetSafeMessage(marks, accountId, message);
        if (hasSenders(accountId)) entry = entry || safeEntryFor(junk(accountId).safe, fromOf(message));
      }
      keepMarks(marks);
      return { entry };
    },

    /** An entry taken off the Safe Senders list the account reads. */
    unlistSender: ({ accountId = null, entry }) => {
      const settings = junk(accountId);
      const next = { ...settings, safe: settings.safe.filter((e) => listEntry(e) !== listEntry(entry)) };
      saveJunk(next, listsOf(accountId));
      return junkView(next, accountId);
    },

    /**
     * One-click unsubscribe (RFC 8058), sent from here: the one POST the
     * window says it sends (mail-unsubscribe.js). The offer is read again
     * from the message itself, not taken from the window. A list without
     * one-click is written to or opened in the browser by the window, as
     * before. Answers { done, status?, reason? }.
     */
    unsubscribe: async ({ accountId, folder, id }) => {
      const message = isArchive(accountId) ? await desk.message({ accountId, folder, id }) : store.get(accountId, folder, id);
      const offer = message ? unsubscribeOffer(message) : null;
      if (offer?.method !== 'one-click') return { done: false, reason: 'not-offered' };
      return oneClickUnsubscribe(offer.http, { agent: unsubscribeAgent });
    },

    /**
     * Every attachment in the mailbox, newest first.
     *
     * A person looking for "that spreadsheet Ali sent" is not looking for a
     * message, and making them find the message first is a design that only
     * exists because listing attachments is harder. Only messages the index
     * already marks as carrying one are opened, so the cost is proportional to
     * the attachments, not to the mailbox.
     */
    files: ({ accountId, query = '', limit = 400 }) => {
      const q = query.trim().toLowerCase();
      const out = [];
      for (const folder of store.folders(accountId)) {
        const { rows } = store.list(accountId, folder.path, { limit: 100000 });
        for (const row of rows) {
          if (!row.hasAttachments) continue;
          const message = store.get(accountId, folder.path, row.id);
          for (const [index, a] of (message?.attachments || []).entries()) {
            if (a.inline || !a.filename) continue;
            if (q && !a.filename.toLowerCase().includes(q) && !(row.subject || '').toLowerCase().includes(q)) continue;
            out.push({
              filename: a.filename,
              type: a.type,
              size: a.size || 0,
              stored: Boolean(a.stored),
              damaged: Boolean(a.damaged),
              index,
              id: row.id,
              folder: folder.path,
              subject: row.subject,
              from: row.from,
              date: row.date,
            });
          }
          if (out.length >= limit * 4) break;
        }
      }
      out.sort((a, b) => (b.date || '').localeCompare(a.date || ''));
      return { total: out.length, rows: out.slice(0, limit) };
    },

    /**
     * The people in this mailbox, ranked by how much you actually deal with
     * them. Derived from the folder indexes, so it needs no address book and
     * is correct the moment an archive finishes importing.
     */
    people: ({ accountId, limit = 500 }) => {
      const seen = new Map();
      const note = (person, direction) => {
        const address = String(person?.address || '').toLowerCase();
        if (!address || !address.includes('@')) return;
        const entry = seen.get(address) || { address, name: person.name || null, received: 0, sent: 0, last: null };
        if (!entry.name && person.name) entry.name = person.name;
        entry[direction]++;
        seen.set(address, entry);
      };
      for (const folder of store.folders(accountId)) {
        const outbound = folder.role === 'sent' || folder.role === 'drafts';
        const { rows } = store.list(accountId, folder.path, { limit: 100000 });
        for (const row of rows) {
          if (outbound) for (const to of row.to || []) note(to, 'sent');
          else note(row.from, 'received');
          const entry = seen.get(String((outbound ? row.to?.[0] : row.from)?.address || '').toLowerCase());
          if (entry && (!entry.last || (row.date || '') > entry.last)) entry.last = row.date;
        }
      }
      const rows = [...seen.values()].sort((a, b) => b.received + b.sent - (a.received + a.sent));
      return { total: rows.length, rows: rows.slice(0, limit) };
    },

    /** Read and unread, flagged: here and at the server. A pin is Rutba Office's own, kept here alone. */
    flag: ({ accountId, folder, ids, patch }) => {
      markMessages(accountId, folder, ids || [], patch || {});
      return store.counts(accountId, folder);
    },

    move: ({ accountId, folder, ids, to: asked, archive = false }) => {
      // Archive names no folder: the account's own is found here, so the
      // window never has to guess one (and make "Archive" on a Gmail account).
      const to = archive ? archiveFolder(accountId) : asked;
      // Moving teaches the junk filter: a message put in Junk by hand is
      // junk, one taken out of it to anywhere but the Trash is not — and
      // leaves its note on why it was there behind.
      const from = roleOf(accountId, folder);
      const into = roleOf(accountId, to);
      const teach = into === 'junk' && from !== 'junk' ? true : from === 'junk' && into !== 'junk' && into !== 'trash' ? false : null;
      let settings = teach === null ? null : junk(accountId);
      const clean = ({ junk: _note, ...rest }) => rest;
      if (settings) {
        let marks = safeMarks();
        for (const id of ids || []) {
          const message = store.get(accountId, folder, id);
          if (!message) continue;
          settings = learnJunk(settings, clean(message), teach);
          // Put in Junk by hand: no longer a message called safe.
          if (teach) marks = forgetSafeMessage(marks, accountId, message);
        }
        if (teach) keepMarks(marks);
      }
      // Filed here and at the server; Junk and Not junk tell the server's filter too.
      fileMessages(accountId, folder, ids || [], to, { junk: teach, shape: into === 'junk' ? (m) => m : clean });
      if (settings) saveModel(settings.model);
      return { moved: (ids || []).length };
    },

    /**
     * Copy or Cut, then Paste on a folder (mail-paste.js): `to` is { accountId,
     * folder }. Within an account the server's COPY or MOVE; between accounts
     * an APPEND to the target, a cut then taking the source away. Answers
     * { copied, moved }.
     */
    paste: (args) => pasteMessages({
      store, find, isArchive, live, kick: (id) => mailSync.kick(id),
      move: (a) => service.move(a),
      copyWithin: copyMessages,
      expunge: expungeMessages,
      record: (id, change) => mailSync.record(id, change),
      sourceBytes,
      listFolder,
    }, args || {}),

    /** Junk Email Options as the window shows them — an account's, or the shared ones — and what the filter has learned. */
    junk: ({ accountId = null } = {}) => junkView(junk(accountId), accountId),

    /**
     * Change Junk Email Options: the level, the Safe Senders, Safe Recipients
     * and Blocked Senders lists, whether contacts are trusted, the blocked
     * top-level domains and encodings — for an account, which keeps its own
     * from then on, or the ones shared by every account without its own. An
     * entry that is not what its list holds is refused by name rather than
     * kept and ignored.
     */
    setJunk: ({ accountId = null, patch = {} }) => {
      const current = junk(accountId);
      const next = { ...current };
      if ('level' in patch) {
        if (!JUNK_LEVELS.includes(patch.level)) throw new Error(`"${patch.level}" is not a junk filter level.`);
        next.level = patch.level;
      }
      for (const list of ['safe', 'blocked', 'safeRecipients']) {
        if (!(list in patch)) continue;
        const entries = (patch[list] || []).map((v) => String(v).trim()).filter(Boolean);
        const bad = entries.find((v) => !listEntry(v));
        if (bad) throw new Error(`"${bad}" is not an address or a domain.`);
        next[list] = [...new Set(entries.map(listEntry))];
      }
      if ('trustContacts' in patch) next.trustContacts = Boolean(patch.trustContacts);
      if ('blockedTlds' in patch) {
        const entries = (patch.blockedTlds || []).map((v) => String(v).trim()).filter(Boolean);
        const bad = entries.find((v) => !tldEntry(v));
        if (bad) throw new Error(`"${bad}" is not a top-level domain, such as ru or cn.`);
        next.blockedTlds = [...new Set(entries.map(tldEntry))];
      }
      if ('blockedEncodings' in patch) {
        const bad = (patch.blockedEncodings || []).find((k) => !(k in JUNK_ENCODINGS));
        if (bad) throw new Error(`"${bad}" is not an encoding the filter knows.`);
        next.blockedEncodings = [...new Set(patch.blockedEncodings || [])];
      }
      saveJunk(next, accountId);
      return junkView(next, accountId);
    },

    /** Block Sender, Never Block Sender, Never Block Sender's Domain: onto one list and off the other, the account's. */
    listSender: ({ accountId = null, address, list }) => {
      if (list !== 'safe' && list !== 'blocked') throw new Error('A sender goes on the Safe or the Blocked list.');
      const next = listJunkSender(junk(accountId), address, list);
      saveJunk(next, accountId);
      return junkView(next, accountId);
    },

    /**
     * Who each message says it is from, read from the message itself: a list
     * row not read since it was stored may carry an older reading of its sender.
     */
    senders: async ({ messages = [] }) => {
      const out = [];
      for (const m of messages) out.push((await messagesAt(m.accountId, m.folder, [m.id]))[0]?.from?.[0] || null);
      return out;
    },

    /**
     * Never Block this Group or Mailing List: the address the messages were
     * sent to — a list's posting address, or the group's — onto the
     * account's Safe Recipients list, so mail to it is never junk. Mail sent
     * to a person rather than a group is refused by saying so.
     */
    listRecipient: ({ accountId = null, folder, ids = [], address = null }) => {
      const own = accounts().map((a) => a.email).filter(Boolean);
      const found = address ? [address] : [];
      for (const id of address ? [] : ids) {
        const message = store.get(accountId, folder, id);
        const group = message ? groupAddressOf(message, own) : null;
        if (group) found.push(group);
      }
      if (!found.length) throw new Error('That message was sent to you, not to a group or a mailing list — Never block sender keeps its sender instead.');
      let next = junk(accountId);
      for (const a of new Set(found)) next = listJunkRecipient(next, a);
      saveJunk(next, accountId);
      return { ...junkView(next, accountId), added: [...new Set(found.map((a) => listEntry(a)).filter(Boolean))] };
    },

    /**
     * Not Junk: back to the Inbox, the filter learns it was good, and the
     * message and its sender are safe. `mark` false only moves it (Never
     * Block this Group, which trusts the group and not who wrote to it).
     */
    notJunk: ({ accountId, folder, ids, mark = true, sender = true }) => {
      const kept = mark ? keepSafe(accountId, (ids || []).map((id) => store.get(accountId, folder, id)).filter(Boolean), { sender, unblock: true }) : { added: [], held: null };
      const inbox = folderFor(accountId, 'inbox') || 'INBOX';
      return { ...service.move({ accountId, folder, ids, to: inbox }), ...kept };
    },

    /**
     * Learn from the mail already here — what is in Junk as junk, the
     * Inbox as good, the newest few hundred of each — so the filter can
     * start without a person marking a dozen messages first.
     */
    learnJunk: ({ accountId, limit = 400 }) => {
      let settings = junk(accountId);
      const before = { junk: settings.model.junk, good: settings.model.good };
      for (const [role, isJunk] of [['junk', true], ['inbox', false]]) {
        const folder = folderFor(accountId, role);
        if (!folder) continue;
        for (const row of store.list(accountId, folder, { limit }).rows) {
          const message = store.get(accountId, folder, row.id);
          if (message) settings = learnJunk(settings, message, isJunk);
        }
      }
      saveModel(settings.model);
      return { ...junkView(settings, accountId), added: { junk: settings.model.junk - before.junk, good: settings.model.good - before.good } };
    },

    /**
     * Deleted for good, here and at the server. The window sends a message
     * to the Trash with `move`, and calls this for one in the Trash already
     * or with Delete permanently; with `toTrash` it does that move itself,
     * to the Trash the account has, and deletes for good only when there is
     * none.
     */
    delete: ({ accountId, folder, ids, toTrash = false }) => {
      const trash = toTrash ? folderFor(accountId, 'trash') : null;
      if (trash && trash !== folder) return { deleted: service.move({ accountId, folder, ids, to: trash }).moved, trash };
      expungeMessages(accountId, folder, ids || []);
      // A draft sent or deleted from a window of its own leaves the list in the other one.
      if (/(^|[/.])drafts$/i.test(String(folder || '')) || folderFor(accountId, 'drafts') === folder) broadcast?.('mail:new', { accountId, folder, count: 0 });
      return { deleted: (ids || []).length };
    },

    /**
     * Hold a message before it goes, or until a chosen time.
     *
     * Everything pressed Send goes here first. With a delay of a few seconds
     * that is the undo window every web client has and almost no desktop client
     * does; with a date it is a scheduled send. It is the same queue either way,
     * so a scheduled message can still be recalled, and the queue survives a
     * restart because it is written to settings rather than held in a timer.
     */
    queue: ({ accountId, draft, at = null, holdSeconds = 0 }) => {
      const when = at ? new Date(at).toISOString() : new Date(now() + holdSeconds * 1000).toISOString();
      const id = crypto.randomUUID();
      const item = { id, accountId, draft: keepQueued(accountId, id, draft), at: when, queuedAt: new Date(now()).toISOString() };
      const outbox = stores.settings.get('mail.outbox', []);
      stores.settings.set('mail.outbox', [...outbox, item]);
      // Every window is told: a message's own window closes once its message waits,
      // and the main one is where it can still be taken back (B161).
      broadcast?.('mail:outbox', {});
      pumpOutbox().catch(() => {});
      return item;
    },

    /** Everything still waiting, so the window can show an Outbox that is real. */
    outbox: () => stores.settings.get('mail.outbox', []),

    /**
     * Take one back, unless it is on its way to the server this moment: then
     * it cannot be stopped, and the person is told rather than given a draft of
     * something the recipient also gets. With `toDrafts`, it is saved to Drafts
     * first. What was kept for it goes last, once the message is safe elsewhere.
     * With `hold`, it stays in the Outbox and does not go, now or after a
     * restart, until the person sends it or takes it back.
     */
    unsend: ({ id, toDrafts = false, hold = false }) => {
      if (goingNow.has(id)) return { sending: true };
      const item = stores.settings.get('mail.outbox', []).find((o) => o.id === id) || null;
      if (!item) return null;
      const mark = (change) => stores.settings.set('mail.outbox', stores.settings.get('mail.outbox', []).map((o) => (o.id === id ? { ...o, ...change } : o)));
      if (hold) {
        mark({ held: 'back' });
        broadcast?.('mail:outbox', {});
        return { held: true };
      }
      const draft = takeBackKept(item.draft);
      const release = () => {
        stores.settings.set('mail.outbox', stores.settings.get('mail.outbox', []).filter((o) => o.id !== id));
        forgetKept(item.draft);
        broadcast?.('mail:outbox', {});
        return { ...item, draft };
      };
      if (!toDrafts) return release();
      // Held while it is saved, so that it cannot go in the meantime. If it
      // cannot be saved it waits as before, and for a few seconds at least.
      mark({ held: true });
      return Promise.resolve()
        .then(() => service.saveDraft({ accountId: item.accountId, draft }))
        .then(
          (saved) => ({ ...release(), saved }),
          (err) => {
            mark({ held: item.held, at: new Date(Math.max(Date.parse(item.at), now() + 5000)).toISOString() });
            pumpOutbox().catch(() => {});
            throw err;
          }
        );
    },

    /**
     * Sends one waiting message now, by moving it to the front of the same
     * queue, so a failure leaves it there to try again. Taking it off and
     * sending it from the window lost the message when the server said no.
     */
    sendNow: async ({ id }) => {
      const outbox = stores.settings.get('mail.outbox', []);
      if (!outbox.some((o) => o.id === id)) return { sent: false, error: 'That message is no longer waiting.' };
      stores.settings.set('mail.outbox', outbox.map((o) => (o.id === id ? { ...o, held: false, sending: false, at: new Date(now()).toISOString() } : o)));
      await pumpOutbox();
      const still = stores.settings.get('mail.outbox', []).find((o) => o.id === id);
      return still ? { sent: false, error: still.error || null } : { sent: true };
    },

    /**
     * Actually hand a message to the wire — or, in a check run, to
     * `fakeTransport`, which hands it straight back. Used for an ordinary
     * compose, for the Outbox scheduler, and for an automatic reply, which is
     * why `draft` can carry `inReplyTo`/`references`/`headers`: an out-of-office
     * answer is not a different code path, only a different draft.
     */
    /**
     * The mail server's own automatic reply (owner, 2026-10-22,
     * D-2026-10-22-01), set over ManageSieve: 'state' says whether this
     * account's server can and whether it is on; 'on' writes the reply with
     * `settings` ({ subject, message, start, end }) and makes it active, the
     * person's own filters still run after it; 'off' turns it off and gives
     * their filters back. Answers { supported, on, settings?, reason? }.
     */
    serverAutoReply: async ({ accountId, action = 'state', settings = null }) => {
      const account = find(accountId);
      if (account.local) return { supported: false, reason: 'local' };
      // Gmail, Outlook, Yahoo and iCloud keep their automatic replies in their
      // own settings, with no ManageSieve to reach them by: said at once, not
      // after a wait for a server that never answers.
      const hosted = account.sieve?.host ? null : hostedWithoutSieve(account);
      if (hosted) return { supported: false, reason: 'provider', provider: hosted };
      if (account.auth === 'oauth' || account.imap?.auth === 'oauth') return { supported: false, reason: 'oauth' };
      const host = account.sieve?.host || account.imap?.host;
      if (!host) return { supported: false, reason: 'no-server' };
      let session;
      try {
        const { user, pass } = await credentialsFor(account);
        // A check's own stand-in on this computer speaks without TLS; nothing else may.
        session = await openSieve({ host, port: account.sieve?.port || 4190, user, pass, plain: Boolean(CHECK_RUN && account.sieve?.plain), timeoutMs: 10000 });
      } catch (err) {
        return { supported: false, reason: err.code || 'unreachable', detail: err.message };
      }
      try {
        if (action === 'on') return { supported: true, on: true, previous: (await sieveOn(session, settings || {}, { addresses: [account.email] })).previous };
        if (action === 'off') { await sieveOff(session); return { supported: true, on: false }; }
        const state = await sieveState(session);
        return { supported: true, on: state.on, settings: state.settings };
      } finally {
        await session.close();
      }
    },

    send: ({ accountId, draft }) => sendDraft(accountId, draft),

    /**
     * A draft kept whole: To, Cc and Bcc, the subject, the words with their
     * formatting, and the attachments, made the way a message is made for
     * sending. `replaces` is the draft it was opened from (owner, 2026-10-20:
     * "a draft email is not editable"): it is kept in that draft's folder, and
     * the old one goes, so editing a draft never leaves a second copy.
     *
     * An account with a server keeps it there too (2.28): in the folder the
     * server calls Drafts ([Gmail]/Drafts on Gmail), marked as a draft, so a
     * phone or webmail has it. The copy here is written first and is never
     * taken away because the server could not be reached or said no: with no
     * connection the change waits on the account's line (mail-sync.js) and
     * goes at the next one. Saved again, the copy the server had goes once
     * the new one is there, and so does the draft this one was opened from,
     * so one copy stays. A server with no Drafts folder is given one, as it
     * is given a Sent folder: a draft a person cannot reach from their other
     * devices is the fault this mends.
     */
    saveDraft: async ({ accountId, draft, replaces = null }) => {
      const account = find(accountId) || { name: '', email: draft.from || '' };
      const atServer = Boolean(live(accountId));
      const folder = draftsAtServer(accountId, replaces?.folder) || replaces?.folder || 'Drafts';
      // A new draft's id reads as a Message-ID does (something@the.sender's.domain); one made before 2.28 keeps the id it has.
      const domain = String(account.email || '').split('@')[1]?.replace(/[^A-Za-z0-9.-]/g, '') || 'mail.invalid';
      const draftId = draft.id || `${crypto.randomUUID()}@${domain}`;
      // One draft, one id: saved again, it replaces itself, here and at the server.
      const messageId = `draft-${draftId}`;
      const security = securityLine(draft.smime);
      // To be encrypted, it is kept on this computer only: at the server its
      // words, attachments and Bcc would be readable.
      const hereOnly = Boolean(draft.smime?.encrypt);
      let message;
      let raw;
      try {
        const kept = security ? { ...draft, headers: { ...draft.headers, [SECURITY_HEADER]: security } } : draft;
        raw = await composeRaw({ account, draft: kept, messageId, bcc: true });
        message = parseMessage(String(raw));
      } catch (err) {
        console.log(`     [mail] the draft was kept as plain words: ${err?.message || err}`);
        raw = Buffer.from(
          `From: ${draft.from || ''}\r\nTo: ${draft.to || ''}\r\nSubject: ${draft.subject || ''}\r\n` +
            `Date: ${new Date(now()).toUTCString()}\r\nMessage-ID: <${messageId}>\r\n${security ? `${SECURITY_HEADER}: ${security}\r\n` : ''}\r\n${draft.text || ''}`,
          'utf8'
        );
        message = parseMessage(String(raw));
      }
      message.messageId = messageId;
      message.unread = false;
      // The form's Bcc as it was typed, beside the message.
      if (draft.bcc) message.draftBcc = String(draft.bcc);
      // Said on the copy kept here, so that nothing takes it to the server or ties it to one there.
      if (hereOnly) message.hereOnly = true;
      const id = messageKey(message);
      const from = replaces?.id ? draftNow({ accountId: replaces.accountId || accountId, folder: replaces.folder, id: replaces.id }) : null;
      const other = from && !(from.id === id && from.folder === folder && from.accountId === accountId) ? from : null;
      // The server's part goes on the line before the store is touched, with the draft it takes the place of.
      let change = null;
      if (atServer) {
        // An encrypted one sends no words up: the change takes down what the server holds of this draft.
        const file = hereOnly ? null : store.writeOutgoing(accountId, `draft-${id}-${crypto.randomUUID()}.eml`, raw);
        const was = other && other.accountId === accountId
          ? { folder: other.folder, uidValidity: store.syncState(accountId, other.folder)?.uidValidity || null, items: mailSync.itemsOf(accountId, other.folder, [other.id]) }
          : null;
        change = mailSync.record(accountId, { kind: 'draft', ...(hereOnly ? { keptHere: true } : {}), folder, file, id, messageId, was });
      }
      store.put(accountId, folder, message, { force: true });
      if (folder === 'Drafts') store.upsertFolder(accountId, { path: 'Drafts', name: 'Drafts', role: 'drafts' });
      if (other) {
        // Its place at the server is taken by the change above; one in another account has its own line.
        if (change && other.accountId === accountId) store.removeMany(accountId, other.folder, [other.id]);
        else expungeMessages(other.accountId, other.folder, [other.id]);
      }
      if (change) mailSync.kick(accountId);
      if (other) draftsMoved.set(placeKey(other), { accountId, folder, id });
      // Saved from a window of its own, the list in the other window says so too.
      broadcast?.('mail:new', { accountId, folder, count: 0 });
      return { id, folder, ...(hereOnly && atServer ? { hereOnly: true } : {}) };
    },

    /**
     * Lines of recipients as Mail reads them (B87), for the tools for
     * assistants, which ask here rather than reach into Mail's engine: the
     * recipients that are not whole addresses, and each line written as
     * Mail writes it (a name with a comma in it quoted, so it stays one).
     */
    readRecipients: ({ lines = [] } = {}) => {
      const given = (Array.isArray(lines) ? lines : [lines]).map((l) => String(l ?? '').trim());
      return { bad: badRecipients(...given), lines: given.map((l) => recipientLine(l)) };
    },

    /**
     * Lists of addresses, each written as one line the way Mail writes it, for
     * the tools for assistants to show: `lists` holds what a message or a row
     * carries ({ name, address }, a list of them, or nothing), one line each.
     */
    addressLines: ({ lists = [] } = {}) => lists.map((list) => (Array.isArray(list) ? list : list ? [list] : [])
      .map((a) => (a?.name ? writeMailbox(a.name, a.address) : a?.address || String(a || '')))
      .filter(Boolean).join(', ')),

    /**
     * A reply to a message as Compose's Reply or Reply all makes it (S23):
     * recipients, "Re:" once, In-Reply-To and References, and `text` above
     * the quoted message. Null where there is no such message. Makes and
     * keeps nothing.
     */
    replyTo: ({ accountId, folder, id, all = false, me = '', text = '' }) => {
      const m = service.message({ accountId, folder, id });
      return m ? replyDraft(m, { all: Boolean(all), me, text: String(text ?? '') }) : null;
    },

    /**
     * A window says which draft it has open in Compose (`draft`, the place it
     * was opened from and its id), or none (`draft: null`). One entry a
     * window, gone when the window closes. The tools for assistants leave a
     * draft that is open alone (S28): it is not changed under a person's hands.
     */
    composing: ({ draft = null } = {}, win = null) => {
      const key = win?.id ?? 'none';
      if (draft && (draft.id || draft.draftId)) {
        composingNow.set(key, { accountId: draft.accountId || null, folder: draft.folder || null, id: draft.id || null, draftId: draft.draftId || null });
        if (win && !composingWatched.has(key) && typeof win.once === 'function') {
          composingWatched.add(key);
          win.once('closed', () => { composingNow.delete(key); composingWatched.delete(key); });
        }
      } else {
        composingNow.delete(key);
      }
      return { open: composingNow.size };
    },

    /** Whether this draft is open in Compose in any window: by its place, or by the id it is known by. */
    draftIsOpen: ({ accountId, folder, id, draftId = null }) =>
      [...composingNow.values()].some((d) => d.accountId === accountId && ((d.folder === folder && d.id === id) || (draftId && d.draftId === draftId))),

    /**
     * A draft in Drafts changed in place (S28): only the fields given in
     * `patch` (to, cc, bcc, subject, text) change; the rest of it, its
     * attachments and the chain a reply carries (In-Reply-To, References)
     * stay. Saved as Save draft saves, so the changed draft takes the old
     * one's place here and on the server and no second copy is left. Refused,
     * with a `code`, for a message that is not there ('not-found'), one that
     * is not a draft ('not-draft'), one open in Compose ('open') and an
     * archive ('read-only'). Answers { id, folder }.
     */
    editDraft: async ({ accountId, folder, id, patch = {} }) => {
      if (isArchive(accountId)) throw Object.assign(new Error('An archive is read only.'), { code: 'read-only' });
      const m = store.get(accountId, folder, id);
      if (!m) throw Object.assign(new Error('There is no such message.'), { code: 'not-found' });
      if (roleOf(accountId, folder) !== 'drafts') throw Object.assign(new Error('That message is not a draft in Drafts.'), { code: 'not-draft' });
      if (service.draftIsOpen({ accountId, folder, id, draftId: draftIdOf(m) })) throw Object.assign(new Error('That draft is open in Compose.'), { code: 'open' });
      const given = (k) => Object.prototype.hasOwnProperty.call(patch, k) && patch[k] !== undefined && patch[k] !== null;
      const draft = draftFromStored(accountId, folder, id, m);
      for (const k of ['to', 'cc', 'bcc', 'subject']) if (given(k)) draft[k] = String(patch[k]);
      // New words are plain text; the old formatting goes with the old words.
      if (given('text')) {
        draft.text = String(patch.text);
        draft.html = undefined;
      }
      return service.saveDraft({ accountId, draft, replaces: { accountId, folder, id } });
    },

    /**
     * Drafts saved by 2.27 and earlier, which kept them on this computer only,
     * taken to the account's server without being opened one by one (B61).
     * Runs by itself after a fetch of the whole account, in the background,
     * with no window and nothing asked. Each goes as Save draft sends it: to
     * the folder the server calls Drafts, the copy here moving with it.
     *
     * Safe to run twice: a draft the server has (it has a UID) or that is on
     * the account's line already is left alone, and so is one open in
     * Compose. A draft that fails, here or at a server that will not take it
     * (mail-sync.js leaves it here as it was), is tried again at the next
     * start of the program. Once a run finds none left, the account is marked
     * done and never looked at again. Answers { carried, failed, left } or
     * why it did nothing.
     */
    carryOldDrafts: async ({ accountId }) => {
      if (carryingDrafts.has(accountId)) return { skipped: 'running' };
      if (stores.settings.get(DRAFTS_CARRIED_KEY, {})?.[accountId]) return { skipped: 'done' };
      if (!draftsAtServer(accountId)) return { skipped: 'no-server-drafts' };
      carryingDrafts.add(accountId);
      try {
        const { left, now: waiting } = draftsToCarry(accountId);
        if (!left.length) {
          stores.settings.set(DRAFTS_CARRIED_KEY, { ...(stores.settings.get(DRAFTS_CARRIED_KEY, {}) || {}), [accountId]: true });
          return { carried: 0, failed: 0, left: 0 };
        }
        let carried = 0;
        let failed = 0;
        for (const d of waiting) {
          carriedThisRun.add(`${accountId}\u0000${d.messageId}`);
          try {
            const m = store.get(accountId, d.folder, d.id);
            if (!m) continue;
            await service.saveDraft({ accountId, draft: draftFromStored(accountId, d.folder, d.id, m), replaces: { accountId, folder: d.folder, id: d.id } });
            carried++;
          } catch (err) {
            failed++;
            console.log(`     [mail] an older draft stays on this computer for now: ${err?.message || err}`);
          }
        }
        if (carried) broadcast?.('mail:new', { accountId, folder: draftsAtServer(accountId), count: 0 });
        return { carried, failed, left: left.length - carried };
      } finally {
        carryingDrafts.delete(accountId);
      }
    },

    /**
     * On a Gmail account where 2.27 made an "Archive" label, the offer to move
     * the mail under it to All Mail (B62): the label, where it goes, and how
     * many messages the server has under it now. Null where there is nothing
     * to offer: not Gmail, no such label, an empty one, the server not
     * reached, the person already answered (or said "Not now" in this run),
     * or a move already waiting to go. Asks nothing and moves nothing.
     */
    archiveLabelOffer: async ({ accountId }) => {
      if ((stores.settings.get(ARCHIVE_LABEL_KEY, {}) || {})[accountId] || archiveLabelLater.has(accountId)) return null;
      const found = oldArchiveLabel(accountId);
      if (!found) return null;
      if (store.changes(accountId).items.some((c) => c.kind === 'emptyLabel')) return null;
      const counted = await mailSync.status(accountId, found.label);
      if (!counted?.messages) return null;
      archiveOffers.set(accountId, { ...found, ...counted });
      return { accountId, address: find(accountId).email, label: found.label, allMail: found.allMail, count: counted.messages };
    },

    /**
     * The person's answer to that offer. 'move' moves the messages counted,
     * at the server, as a change on the account's line, and with `deleteLabel`
     * deletes the label after, only if it is empty then; 'never' leaves the
     * label alone and never asks again; 'later' asks again at the next start.
     */
    archiveLabelAnswer: ({ accountId, answer, deleteLabel = false }) => {
      const answered = () => stores.settings.get(ARCHIVE_LABEL_KEY, {}) || {};
      if (answer === 'later') {
        archiveLabelLater.add(accountId);
        archiveOffers.delete(accountId);
        return { answer };
      }
      if (answer === 'never') {
        stores.settings.set(ARCHIVE_LABEL_KEY, { ...answered(), [accountId]: 'never' });
        archiveOffers.delete(accountId);
        return { answer };
      }
      if (answer !== 'move') throw new Error('The answer is move, later or never.');
      const offer = archiveOffers.get(accountId);
      if (!offer) throw new Error('Mail has not counted the mail under that label yet.');
      const queued = mailSync.record(accountId, { kind: 'emptyLabel', folder: offer.label, to: offer.allMail, uidNext: offer.uidNext, labelValidity: offer.uidValidity, deleteEmpty: Boolean(deleteLabel), counted: offer.messages });
      if (!queued) throw new Error('This account has no server to move them at.');
      // Not kept as 'moved' here: that waits for the move to go through (labelEmptied above). While it
      // waits on the line, no offer is made (archiveLabelOffer); refused, it is offered again.
      archiveOffers.delete(accountId);
      mailSync.kick(accountId);
      return { answer, count: offer.messages, deleteLabel: Boolean(deleteLabel) };
    },

    /** Look inside an archive without importing any of it. */
    importScan: ({ path: target }) => {
      let found;
      try {
        found = scan(target);
      } catch (err) {
        if (err?.code === 'not-pst') throw new Error('That is not an Outlook data file, or it is damaged.');
        throw err;
      }
      return { ...found, kindLabel: found.label, identified: identify(target).kind };
    },

    /**
     * Bring an archive in. Progress is broadcast so the window can show it, and
     * the import is resumable in the only sense that matters: running it twice
     * adds nothing, because a message's id is derived from the message.
     */
    import: ({ path: target, accountId, folders: only }) => {
      // The same file imported again goes into the mailbox made from it the first time (A6.17):
      // a second mailbox would hold every message twice, and "adds nothing" held only within one.
      const samePath = (p) => {
        const norm = (x) => path.resolve(String(x || ''));
        return process.platform === 'win32' ? norm(p).toLowerCase() === norm(target).toLowerCase() : norm(p) === norm(target);
      };
      const earlier = accountId ? null : accounts().find((a) => a.local && a.imported && samePath(a.imported)) || null;
      const account = accountId ? find(accountId) : earlier;
      const id = account
        ? account.id
        : (() => {
            const made = {
              id: crypto.randomUUID().slice(0, 8),
              email: path.basename(target),
              name: path.basename(target, path.extname(target)),
              local: true,
              imported: target,
              addedAt: new Date().toISOString(),
            };
            setAccounts([...accounts(), made]);
            return made.id;
          })();

      const seenFolders = new Map();
      let count = 0;
      let batchFolder = null;
      let batch = [];

      const flush = () => {
        if (!batch.length || !batchFolder) return;
        count += store.putMany(id, batchFolder, batch);
        batch = [];
        broadcast?.('mail:progress', { accountId: id, folder: batchFolder, done: count, total: 0, phase: 'import' });
      };

      // The name of a file is its folder's name, and the same file can be named in another case.
      const kept = account ? store.folders(id) || [] : [];
      const sameFolder = (name) => (kept.some((f) => f.path === name) ? name : kept.find((f) => f.path.toLowerCase() === name.toLowerCase())?.path ?? name);
      for (const { folder: named, message } of readArchive(target, { folders: only })) {
        const folder = sameFolder(named);
        if (folder !== batchFolder) {
          flush();
          batchFolder = folder;
        }
        // Its headers are the file's, not a server's (mail-server.js).
        message.imported = true;
        batch.push(message);
        if (!seenFolders.has(folder)) seenFolders.set(folder, classify(folder));
        if (batch.length >= 100) flush();
      }
      flush();

      // Into a mailbox that has folders already (imported before, or chosen): the ones it had are kept.
      const had = account ? store.folders(id) || [] : [];
      const seen = [...seenFolders.entries()].map(([folderPath, meta]) => ({
        path: folderPath,
        name: folderPath.split('/').pop() || folderPath,
        ...meta,
      }));
      store.setFolders(id, [...had.map((f) => seen.find((s) => s.path === f.path) || f), ...seen.filter((s) => !had.some((f) => f.path === s.path))]);

      broadcast?.('mail:new', { accountId: id, count });
      return { accountId: id, messages: count, folders: seenFolders.size, again: Boolean(earlier) };
    },

    /** A folder written out, a message at a time: a folder of years of attachments is not held in memory, and the windows go on answering. */
    export: async ({ accountId, folder, path: target, format = 'mbox' }) => {
      const marked = (file) => markFromInternet(file, { write: fs.promises.writeFile, platform: process.platform });
      const { rows } = store.list(accountId, folder, { limit: 1e6 });
      let missing = 0; // Read as a whole copy, so what could not go into it is said.
      const fileOf = (id, m) => rebuildSource(withHeaders(m), (a) => store.attachmentBytes(accountId, folder, id, a.stored), () => { missing += 1; });
      let messages = 0;
      const each = async (write) => {
        for (const r of rows) {
          const m = store.get(accountId, folder, r.id);
          if (!m) {
            missing += 1;
            continue;
          }
          messages += 1;
          write(r.id, m);
          if (messages % 20 === 0) await new Promise((done) => setImmediate(done));
        }
      };
      if (format === 'mbox') {
        // Written beside the place and moved there whole: a stop part way never leaves half a backup under its name.
        const part = `${target}.part`;
        const fd = fs.openSync(part, 'w');
        try {
          await each((id, m) => fs.writeFileSync(fd, Buffer.from(writeMbox([{ from: m.from?.[0], date: m.date, raw: fileOf(id, m) }]))));
          fs.fsyncSync(fd);
        } catch (err) {
          fs.closeSync(fd);
          fs.rmSync(part, { force: true });
          throw err;
        }
        fs.closeSync(fd);
        fs.renameSync(part, target);
        await marked(target);
      } else {
        fs.mkdirSync(target, { recursive: true });
        const written = [];
        await each((id, m) => {
          const name = `${String(messages).padStart(5, '0')}-${(m.subject || 'message').replace(/[^\w. -]/g, '_').slice(0, 60)}.eml`;
          fs.writeFileSync(path.join(target, name), fileOf(id, m));
          written.push(name);
        });
        for (const name of written) await marked(path.join(target, name));
      }
      return { messages, missing, path: target };
    },

    attachment: ({ accountId, folder, id, index }) => {
      const message = store.get(accountId, folder, id);
      const a = message?.attachments?.[index];
      if (!a?.stored) return null;
      const bytes = store.attachmentBytes(accountId, folder, id, a.stored);
      // The window saves under this name, so it is one that cannot leave the
      // folder it is saved into, whatever the sender wrote.
      const name = attachmentFileName(a.filename);
      // Fetched by the window at once and written to disk; the next one
      // replaces it.
      return { ...holdBlob(bytes, a.type, name, { group: 'mail-attachment', generation: `${accountId}|${folder}|${id}|${index}` }), name, type: a.type, size: bytes.length };
    },

    /**
     * The message as it came (owner, 2026-10-20: "let the people see full raw
     * message"). Mail keeps a message read apart, not its original bytes, so
     * those are asked of the account's server when the source is shown. With
     * no server to ask (an archive, a file, a server that has let it go) it is
     * rebuilt from what Mail kept, and says so.
     */
    source: async ({ accountId, folder, id }) => {
      const message = store.get(accountId, folder, id);
      if (!message) throw new Error('That message is not here any more.');
      const account = accounts().find((a) => a.id === accountId);
      let reason = 'There is no server to ask: this message is from a file or an archive.';
      if (account?.imap && message.uid) {
        let client = null;
        try {
          client = await imapFor(account);
          const lock = await client.getMailboxLock(folder);
          try {
            const got = await client.fetchOne(String(message.uid), { source: true }, { uid: true });
            if (got?.source) return { text: new TextDecoder('utf-8').decode(got.source), bytes: new Uint8Array(got.source), from: 'server' };
            reason = 'The server no longer has this message.';
          } finally {
            lock.release();
          }
        } catch (err) {
          reason = `The server could not be asked: ${err.message}`;
        } finally {
          await client?.logout().catch(() => {});
        }
      }
      const text = rebuildSource(message, (a) => store.attachmentBytes(accountId, folder, id, a.stored));
      return { text, bytes: new TextEncoder().encode(text), from: 'rebuilt', reason };
    },

    /** A picture a message shows from the web, fetched only when it is saved: no cookies, no referrer. */
    fetchPicture: async ({ url }) => {
      const u = new URL(String(url));
      if (!/^https?:$/.test(u.protocol)) throw new Error('Only a picture on the web is fetched.');
      const res = await fetch(u, { redirect: 'follow', referrerPolicy: 'no-referrer', credentials: 'omit' });
      if (!res.ok) throw new Error(`The picture could not be fetched (${res.status}).`);
      const type = (res.headers.get('content-type') || '').split(';')[0].trim();
      if (!/^image\//.test(type)) throw new Error('That address is not a picture.');
      const bytes = new Uint8Array(await res.arrayBuffer());
      if (bytes.length > 25 * 1024 * 1024) throw new Error('The picture is too large to save.');
      return { bytes, type, name: attachmentFileName(decodeURIComponent(u.pathname.split('/').pop() || 'picture')) };
    },

    /** An attachment's text — a calendar part, a card — for the app that reads it. */
    attachmentText: ({ accountId, folder, id, index }) => {
      const message = store.get(accountId, folder, id);
      const a = message?.attachments?.[index];
      if (!a?.stored) return null;
      return { name: a.filename, type: a.type, text: store.attachmentBytes(accountId, folder, id, a.stored).toString('utf8') };
    },

    search: ({ accountId, query, limit }) => store.search(accountId, query, { limit }),

    /**
     * Exposed for the caller after moving an injected clock, and for a test
     * that wants to wait on a tick instead of a real timer. Not part of the
     * platform contract — nothing outside this file and its tests calls it.
     */
    pumpOutbox: () => pumpOutbox(),

    /** The account's changes sent to its server now: { left } still waiting (the server away), { error } why. */
    flushChanges: ({ accountId }) => mailSync.flush(accountId),

    /** Where the account stands with its server: { waiting, offline, error, at }. */
    syncState: ({ accountId }) => mailSync.state(accountId),
  };

  // Signed and encrypted mail (mail-smime.js): one's own certificates, other
  // people's, and each S/MIME message read through them as it is opened.
  const smime = createSmimeDesk({ stores, checkRun: CHECK_RUN });
  {
    const own = { message: service.message, attachment: service.attachment, attachmentText: service.attachmentText };
    // The message inside a signed or encrypted one, read from the bytes it
    // arrived as on the S/MIME thread (a message that cannot be read in its
    // time is shown as it arrived, saying so).
    const viewOf = async ({ accountId, folder, id }) => {
      const original = store.original(accountId, folder, id);
      return original ? smime.read(original) : null;
    };
    service.message = (args = {}) => {
      const message = own.message(args);
      if (!message?.smime?.original) return message;
      return viewOf(args).then((view) => withView(message, view, args));
    };
    const withView = (message, view, { accountId, folder, id }) => {
      if (!view) return message;
      if (!view.message) return { ...message, smime: view.smime };
      const inline = {};
      for (const a of view.message.attachments || []) {
        if (!a.inline || !a.bytes || !a.contentId) continue;
        inline[String(a.contentId).replace(/^<|>$/g, '')] = holdBlob(Buffer.from(a.bytes), a.type, a.filename, { group: 'mail-message', generation: `${accountId}|${folder}|${id}` }).url;
      }
      return {
        ...message,
        text: view.message.text,
        html: view.message.html,
        attachments: (view.message.attachments || []).map((a) => ({ filename: a.filename, type: a.type, size: a.size, contentId: a.contentId, inline: a.inline, ...(a.damaged ? { damaged: true } : {}), stored: a.bytes ? 'smime' : false })),
        hasAttachments: Boolean(view.message.hasAttachments),
        inlineUrls: { ...(message.inlineUrls || {}), ...inline },
        smime: view.smime,
      };
    };
    const isSmime = (args) => Boolean(store.get(args.accountId, args.folder, args.id)?.smime?.original);
    const innerAttachment = async (args) => (await viewOf(args))?.message?.attachments?.[args.index] || null;
    service.attachment = (args = {}) => {
      if (!isSmime(args)) return own.attachment(args);
      return innerAttachment(args).then((a) => {
        if (!a?.bytes) return null;
        const name = attachmentFileName(a.filename);
        const bytes = Buffer.from(a.bytes);
        return { ...holdBlob(bytes, a.type, name, { group: 'mail-attachment', generation: `${args.accountId}|${args.folder}|${args.id}|${args.index}` }), name, type: a.type, size: bytes.length };
      });
    };
    service.attachmentText = (args = {}) => {
      if (!isSmime(args)) return own.attachmentText(args);
      return innerAttachment(args).then((a) => (a?.bytes ? { name: a.filename, type: a.type, text: Buffer.from(a.bytes).toString('utf8') } : null));
    };
    Object.assign(service, {
      smimeIdentities: () => smime.desk.identities(),
      importIdentity: (args) => smime.desk.importIdentity(args),
      removeIdentity: (args) => smime.desk.removeIdentity(args),
      importCertificate: (args) => smime.desk.importCertificate(args),
      smimeCertificates: () => smime.desk.certificates(),
      forgetCertificates: (args) => smime.desk.forgetCertificates(args),
      pendingCertificates: () => smime.desk.pendingCertificates(),
      acceptCertificate: (args) => smime.desk.acceptCertificate(args),
      dismissCertificate: (args) => smime.desk.dismissCertificate(args),
      canEncryptFor: (args) => smime.desk.canEncryptFor(args),
      trustForTest: (args) => smime.desk.trustForTest(args),
    });
  }

  // Archives opened in place answer for their own ids (mail-archive.js):
  // the window reads them as it reads an account, and nothing changes them.
  const desk = createArchiveDesk({ stores, store, broadcast, holdBlob, insightFor: (message, accountId) => ({ ...insightFor(message, { names: serverNames.namesFor(accountId) }), safety: safetyOf(accountId, message) }), classify, accounts, smime, unicodeFont: () => unicodeFont() });
  for (const name of ['folders', 'messages', 'message', 'insight', 'attachment', 'attachmentText']) {
    const own = service[name];
    service[name] = (args = {}) => (isArchive(args.accountId) ? desk[name](args) : own(args));
  }
  {
    // Opening a message marks it read; in an archive that is not written.
    const own = service.flag;
    service.flag = (args = {}) => (isArchive(args.accountId) ? { total: 0, unread: 0 } : own(args));
    const sync = service.sync;
    service.sync = (args = {}) => (isArchive(args.accountId) ? { added: 0, total: 0, local: true } : sync(args));
    // An account's search runs on the accounts' index thread, as the search over all mail does.
    service.search = (args = {}) => (isArchive(args.accountId) ? desk.search(args) : desk.searchAccount(args));
    const files = service.files;
    service.files = (args = {}) => (isArchive(args.accountId) ? [] : files(args));
    const people = service.people;
    service.people = (args = {}) => (isArchive(args.accountId) ? { total: 0, rows: [] } : people(args));
    const remove = service.removeAccount;
    service.removeAccount = (args = {}) => {
      store.dropIndex(args.id);
      desk.dropAccount({ id: args.id }).catch(() => {});
      mailSync.unwatch(args.id).catch(() => {});
      return remove(args);
    };
  }
  for (const name of ['move', 'delete', 'markAllRead', 'emptyFolder', 'createFolder', 'renameFolder', 'deleteFolder', 'notJunk', 'runRules', 'export', 'listRecipient']) {
    const own = service[name];
    service[name] = (args = {}) => (isArchive(args.accountId) ? desk.readOnly() : own(args));
  }
  // Messages as .eml files (mail-eml.js): saved out, brought in, and a file
  // opened from Explorer shown on its own. That one is kept apart from every
  // account and is read only; the files opened before are gone at each start.
  const eml = createEmlDesk({
    store, find, isArchive, live, listFolder, sourceBytes, parseMessage, broadcast, userData,
    record: (id, change) => mailSync.record(id, change),
    kick: (id) => mailSync.kick(id),
    marked: (file) => markFromInternet(file, { write: fs.promises.writeFile, platform: process.platform }),
  });
  eml.sweepOpened();
  Object.assign(service, { importEml: (args) => eml.importEml(args), saveEml: (args) => eml.saveEml(args), openEml: (args) => eml.openEml(args) });
  {
    const OPENED_READ_ONLY = 'A message opened from a file is read only: add it to a folder to change it.';
    for (const name of ['move', 'delete', 'markAllRead', 'emptyFolder', 'createFolder', 'renameFolder', 'deleteFolder', 'notJunk', 'runRules', 'export', 'listRecipient', 'paste']) {
      const own = service[name];
      service[name] = (args = {}) => {
        if (isOpened(args.accountId)) throw new Error(OPENED_READ_ONLY);
        return own(args);
      };
    }
    const flag = service.flag;
    service.flag = (args = {}) => (isOpened(args.accountId) ? { total: 0, unread: 0 } : flag(args));
    const sync = service.sync;
    service.sync = (args = {}) => (isOpened(args.accountId) ? { added: 0, total: 0, local: true } : sync(args));
    const message = service.message;
    service.message = (args = {}) => {
      const m = message(args);
      if (!m || !isOpened(args.accountId)) return m;
      const { openedFrom, ...rest } = m;
      return { ...rest, readOnly: true, opened: { path: openedFrom || null } };
    };
  }
  Object.assign(service, {
    archives: () => desk.archives(),
    openArchive: (args) => desk.openArchive(args),
    closeArchive: (args) => desk.closeArchive(args),
    stopIndexing: (args) => desk.stopIndexing(args),
    resumeIndexing: (args) => desk.resumeIndexing(args),
    searchAll: (args) => desk.searchAll(args),
    exportHold: (args) => desk.exportHold(args),
    cancelExport: (args) => desk.cancelExport(args),
  });
  // What the window read from an attachment when its message was opened (an
  // invoice's details, read on the text recognition threads), kept with the
  // message so opening it again reads nothing. An archive opened in place is
  // never written to, and a signed or encrypted message's attachments are
  // read from inside it each time: theirs are kept for this run only.
  const readingsHeld = new Map();
  const readingKey = ({ accountId, folder, id, index }) => `${accountId}\u0001${folder}\u0001${id}\u0001${index}`;
  Object.assign(service, {
    /** ({ accountId, folder, id, index }) -> the reading kept for that attachment, or null */
    attachmentReading: (args = {}) => {
      const held = readingsHeld.get(readingKey(args));
      if (held) return held;
      if (isArchive(args.accountId)) return null;
      return store.get(args.accountId, args.folder, args.id)?.attachments?.[Number(args.index)]?.reading ?? null;
    },
    /** ({ accountId, folder, id, index, reading }) -> { kept: 'message' | 'run' } */
    keepReading: (args = {}) => {
      const reading = args.reading ?? null;
      if (reading !== null && JSON.stringify(reading).length > 64 * 1024) throw new Error('That reading is too large to keep.');
      const message = isArchive(args.accountId) ? null : store.get(args.accountId, args.folder, args.id);
      if (message && !message.smime?.original && store.setAttachmentReading(args.accountId, args.folder, args.id, Number(args.index), reading)) return { kept: 'message' };
      readingsHeld.set(readingKey(args), reading);
      return { kept: 'run' };
    },
  });

  // Opened archives are indexed again a moment after start-up, in slices.
  setTimeout(() => desk.indexAll(), CHECK_RUN ? 0 : 2000).unref?.();

  // Anything left over from the last run — including one that fell due while
  // the application was closed — goes out now.
  pumpOutbox().catch(() => {});

  /*
   * Mail fetches by itself (A6.2): a moment after Rutba Office starts, when
   * the Mail window opens, every few minutes after (mail.fetchEvery, in
   * minutes; 0 is only when Get mail is pressed), and, where the server
   * offers IDLE, as soon as it says mail came (mail.push). So rules and the
   * automatic replies run while Rutba Office is running, with nobody pressing
   * Get mail. Each account is fetched by one job at a time (mail-sync.js);
   * a fetch that fails is quiet, said in the account's state, not a box. A
   * check run fetches by itself only from a server on this computer.
   */
  const FETCH_EVERY = 5;
  const fetchEvery = () => {
    const v = Number(stores.settings.get('mail.fetchEvery', FETCH_EVERY));
    return Number.isFinite(v) && v >= 0 ? Math.min(v, 24 * 60) : FETCH_EVERY;
  };
  const pushOn = () => stores.settings.get('mail.push', true) !== false;
  const fetchesByItself = (a) =>
    Boolean(live(a.id)) &&
    (!CHECK_RUN || /^(127\.0\.0\.1|localhost|::1)$/i.test(String(a.imap?.host || ''))) &&
    (a.auth === 'oauth' || a.imap?.auth === 'oauth' || Boolean(stores.secrets.get(passwordKey(a.id))));
  const fetchAll = () => {
    let n = 0;
    for (const a of accounts()) {
      if (!fetchesByItself(a)) continue;
      n++;
      service.sync({ accountId: a.id }).catch(() => {});
      if (pushOn()) mailSync.watch(a.id, (id) => service.sync({ accountId: id }).catch(() => {})).catch(() => {});
    }
    return n;
  };
  let fetchTimer = null;
  const schedule = () => {
    clearTimeout(fetchTimer);
    fetchTimer = null;
    const every = fetchEvery();
    if (!autoFetch || !every) return;
    fetchTimer = setTimeout(() => {
      fetchAll();
      schedule();
    }, every * 60_000);
    fetchTimer.unref?.();
  };
  Object.assign(service, {
    /** How Mail fetches by itself: { every: minutes (0 only with Get mail), push: as the server says mail came }. */
    fetchSettings: () => ({ every: fetchEvery(), push: pushOn() }),
    setFetchSettings: ({ every = fetchEvery(), push = pushOn() } = {}) => {
      const minutes = Math.max(0, Math.min(24 * 60, Math.round(Number(every) || 0)));
      stores.settings.set('mail.fetchEvery', minutes);
      stores.settings.set('mail.push', Boolean(push));
      if (!push) for (const a of accounts()) mailSync.unwatch(a.id).catch(() => {});
      schedule();
      if (autoFetch && push) fetchAll();
      return service.fetchSettings();
    },
    /** Every account fetched now, quietly (the Mail window opening): how many were asked. */
    fetchNow: () => ({ accounts: autoFetch ? fetchAll() : 0 }),
  });
  if (autoFetch) {
    setTimeout(fetchAll, CHECK_RUN ? 500 : 5000).unref?.();
    schedule();
  }

  return service;
}
