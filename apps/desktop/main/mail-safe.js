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

import { addressOf, senderVouched } from './mail-insight.js';
import { onList, listEntry } from './mail-junk.js';

export { senderVouched };

/** The messages remembered as safe, at most: past this the longest kept go first. */
export const MAX_SAFE_MESSAGES = 5000;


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

/** The entry of a Safe Senders list that covers an address, its own before its domain's; null when none does. */
export function safeEntryFor(list, address) {
  const covering = (list || []).map(listEntry).filter((e) => e && onList([e], address));
  return covering.find((e) => !e.startsWith('@')) || covering[0] || null;
}

/**
 * How a message opens.
 *
 * @param {object} message as the store keeps it
 * @param {{ marked?: boolean, safe?: string[], blocked?: string[], names?: string[] }} o its mark, the account's two sender lists, and its server's learnt names
 * @returns {{ off: boolean, why: null|'message'|'sender', held: null|'none'|'learning'|'failed'|'other', sender: string, entry: string|null }}
 *   `held` says why a safe sender's message keeps Safety on; `entry` is the
 *   Safe Senders entry covering its sender, which is blocked by none.
 */
export function safetyFor(message, { marked = false, safe = [], blocked = [], names = [] } = {}) {
  const sender = addressOf(message);
  const entry = onList(blocked, sender) ? null : safeEntryFor(safe, sender);
  if (marked) return { off: true, why: 'message', held: null, sender, entry };
  if (!entry) return { off: false, why: null, held: null, sender, entry };
  const vouched = senderVouched(message, names);
  if (vouched.ok) return { off: true, why: 'sender', held: null, sender, entry };
  return { off: false, why: null, held: vouched.why, sender, entry };
}
