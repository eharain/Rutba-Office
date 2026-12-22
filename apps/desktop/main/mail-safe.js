// What "safe" means in Mail: one meaning, for Turn Safety off, Not junk and
// Never Block Sender.
//
// A message marked safe is remembered by its account and Message-ID, and
// opens with Safety off from then on. Its sender goes on the Safe Senders
// list, and later messages from a safe sender open with Safety off too.
//
// A From address is only words, which anyone can write, so the sender's part
// holds for a message only when the server that delivered it recorded that it
// passed that server's own checks, for the domain in its From. Without that,
// Safety stays on, and the reading pane says why.
//
// Pure: messages, lists and the remembered marks in; answers and new marks out.

import { authenticationReport } from './mail-insight.js';
import { onList, listEntry } from './mail-junk.js';

/** The messages remembered as safe, at most: past this the longest kept go first. */
export const MAX_SAFE_MESSAGES = 5000;

const fromList = (message) => (Array.isArray(message?.from) ? message.from : message?.from ? [message.from] : []);
const addressOf = (message) => String(fromList(message)[0]?.address || '').trim().toLowerCase();
const domainOf = (value) => String(value || '').trim().toLowerCase().split('@').pop().replace(/\.+$/, '');

/** What a message is remembered by: its account and Message-ID, or without one, its sender, date and subject. */
export function safeKey(accountId, message) {
  const id = String(message?.messageId || '').trim() || `${addressOf(message)}|${message?.date || ''}|${message?.subject || ''}`;
  return JSON.stringify([accountId || '', id]);
}

/**
 * Whether this message was marked safe. The mark keeps the sender's address
 * too: another message written under the same Message-ID, from someone else,
 * is not the one marked.
 */
export function isMarkedSafe(marks, accountId, message) {
  const key = safeKey(accountId, message);
  return Object.hasOwn(marks || {}, key) && marks[key] === addressOf(message);
}

/** The marks with this message among them, the newest last. Returns new marks. */
export function markSafeMessage(marks, accountId, message) {
  const key = safeKey(accountId, message);
  const next = { ...(marks || {}) };
  delete next[key];
  next[key] = addressOf(message);
  const keys = Object.keys(next);
  for (let i = 0; i < keys.length - MAX_SAFE_MESSAGES; i++) delete next[keys[i]];
  return next;
}

/** The marks without this message. Returns the same marks when it was not among them. */
export function forgetSafeMessage(marks, accountId, message) {
  const key = safeKey(accountId, message);
  if (!Object.hasOwn(marks || {}, key)) return marks || {};
  const next = { ...marks };
  delete next[key];
  return next;
}

/** A header's value without its comments and quoted words, which may hold anything. */
function bare(value) {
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

/** Whether a domain a check vouched for is the From's: itself, one under it, or one above it. */
const aligned = (checked, from) => checked === from
  || checked.endsWith('.' + from)
  || (checked.includes('.') && from.endsWith('.' + checked));

/**
 * Whether the delivering server's checks vouch for the sender shown.
 *
 * The message must pass as `authenticationReport` judges it, and the topmost
 * Authentication-Results header, the one added last and so by the server that
 * delivered it, must show a pass for the From's own domain: DMARC, or a DKIM
 * signature or SPF sender of that domain. A pass for another domain says
 * nothing about who the From is.
 *
 * @returns {{ ok: boolean, why: null|'none'|'failed'|'other' }}
 *   'none' when the server recorded no check, 'failed' when one did not pass,
 *   'other' when what passed was not this sender's.
 */
export function senderVouched(message) {
  const report = authenticationReport(message);
  if (!report.known) return { ok: false, why: 'none' };
  if (!report.ok) return { ok: false, why: 'failed' };
  const address = addressOf(message);
  const from = domainOf(address);
  if (fromList(message).length !== 1 || !address.includes('@') || !from) return { ok: false, why: 'other' };
  const top = (message.headers || []).find((h) => String(h.key || h.name || '').toLowerCase() === 'authentication-results');
  for (const clause of bare(top?.value).split(';')) {
    const result = /^\s*(spf|dkim|dmarc)\s*=\s*([a-z]+)/i.exec(clause);
    if (!result || result[2].toLowerCase() !== 'pass') continue;
    const method = result[1].toLowerCase();
    const property = (name) => {
      const found = new RegExp(`(?:^|\\s)${name.replace('.', '\\.')}\\s*=\\s*([^\\s]+)`, 'i').exec(clause);
      return found ? domainOf(found[1]) : null;
    };
    if (method === 'dmarc') {
      const header = property('header.from');
      if (!header || header === from) return { ok: true, why: null };
      continue;
    }
    const checked = method === 'dkim' ? [property('header.d'), property('header.i')] : [property('smtp.mailfrom')];
    if (checked.some((d) => d && aligned(d, from))) return { ok: true, why: null };
  }
  return { ok: false, why: 'other' };
}

/** The entry of a Safe Senders list that covers an address, its own before its domain's; null when none does. */
export function safeEntryFor(list, address) {
  const covering = (list || []).map(listEntry).filter((e) => e && onList([e], address));
  return covering.find((e) => !e.startsWith('@')) || covering[0] || null;
}

/**
 * How a message opens.
 *
 * @param {object} message as the store keeps it
 * @param {{ marked?: boolean, safe?: string[], blocked?: string[] }} o its mark, and the account's two sender lists
 * @returns {{ off: boolean, why: null|'message'|'sender', held: null|'none'|'failed'|'other', sender: string, entry: string|null }}
 *   `held` says why a safe sender's message keeps Safety on; `entry` is the
 *   Safe Senders entry covering its sender, which is blocked by none.
 */
export function safetyFor(message, { marked = false, safe = [], blocked = [] } = {}) {
  const sender = addressOf(message);
  const entry = onList(blocked, sender) ? null : safeEntryFor(safe, sender);
  if (marked) return { off: true, why: 'message', held: null, sender, entry };
  if (!entry) return { off: false, why: null, held: null, sender, entry };
  const vouched = senderVouched(message);
  if (vouched.ok) return { off: true, why: 'sender', held: null, sender, entry };
  return { off: false, why: null, held: vouched.why, sender, entry };
}
