// A reply, as Mail makes one: who it goes to, its subject, the headers that
// keep it in its chain, and the message replied to quoted under it.
//
// One routine for Compose's Reply and Reply all and for the tools for
// assistants (S23, owner, 28 Nov 2026: a reply made through the tools "keeps
// the email being replied in proper context and part of the chain"). The
// window hands in its own way of writing a date and a name; the main process
// uses the same date format here (formatWhen's long form in office-ui).

import { withoutBlocks } from './mime.js';

/** HTML to something readable, for Mail's plain-text view and for quoting a reply. */
export function plainOf(html) {
  // Linear in the message however many "<" it holds with no ">" after them.
  return withoutBlocks(html)
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^<>]*>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** "Re:" once: a subject that starts with it already is left as it is. */
export function replySubject(subject) {
  const s = String(subject || '');
  return /^re:/i.test(s) ? s : `Re: ${s}`;
}

/** A date as a reply's first line names it: the long form the mail list uses. */
export function longDate(value) {
  if (!value) return '';
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return '';
  return d.toLocaleString(undefined, { dateStyle: 'full', timeStyle: 'short' });
}

const nameOf = (person) => person?.name || person?.address || '';

/**
 * The message replied to, quoted: a blank line, "On <date>, <name> wrote:",
 * then each line of its words after "> ". `plain(html)` gives the words of a
 * message that has only HTML.
 */
export function quoteMessage(m, { when = longDate, who = nameOf, plain = plainOf } = {}) {
  const body = m?.text || plain(m?.html || '');
  return `\n\nOn ${when(m?.date)}, ${who(m?.from?.[0])} wrote:\n${String(body)
    .split('\n')
    .map((l) => `> ${l}`)
    .join('\n')}`;
}

/**
 * Who a reply goes to: the Reply-To, else the sender. Reply all adds everyone
 * else the message was to or copied to, on Cc, without the person's own
 * address (`me`) or anyone already on To.
 */
export function replyRecipients(m, { all = false, me = '' } = {}) {
  const self = String(me || '').toLowerCase();
  const to = [m?.replyTo?.[0]?.address || m?.from?.[0]?.address].filter(Boolean);
  const cc = all
    ? [...(m?.to || []), ...(m?.cc || [])]
        .map((p) => p.address)
        .filter((a) => a && a.toLowerCase() !== self && !to.includes(a))
    : [];
  return { to, cc: [...new Set(cc)] };
}

/**
 * The chain a reply carries (RFC 5322 3.6.4): In-Reply-To is the message's
 * own id; References is the message's References, or its In-Reply-To when it
 * has none, then its own id.
 */
export function replyChain(m) {
  const id = String(m?.messageId || '').replace(/^<|>$/g, '') || null;
  const before = (m?.references?.length ? m.references : m?.inReplyTo ? [m.inReplyTo] : []).map((r) => String(r).replace(/^<|>$/g, '')).filter(Boolean);
  const references = [...new Set([...before, ...(id ? [id] : [])])];
  return { inReplyTo: id, references };
}

/**
 * The reply as a draft: { to, cc, subject, inReplyTo, references, text },
 * the caller's own words (`text`) above the quote.
 */
export function replyDraft(m, { all = false, me = '', text = '', quote = {} } = {}) {
  const { to, cc } = replyRecipients(m, { all, me });
  const { inReplyTo, references } = replyChain(m);
  return {
    to: to.join(', '),
    cc: cc.join(', '),
    subject: replySubject(m?.subject),
    text: `${String(text || '')}${quoteMessage(m, quote)}`,
    inReplyTo,
    references,
  };
}
