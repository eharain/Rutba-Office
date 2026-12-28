// The pieces Rutba Mail is assembled from.
//
// Kept apart from the app itself because they are the parts with rules rather
// than the parts with state: how a message body is made safe to draw, how a
// conversation is recognised, how a person becomes a coloured circle. Each is
// a pure function, which is also what makes them testable without a window.

/* ── the reading frame ───────────────────────────────────────────────────── */

import { plainOf } from '@rutba/mailbox/reply';
import { keepingTest } from './keep-shown.js';
import { MAILTO_HOST } from './links.js';
import { holdHiddenPictures } from './pictures.js';
import { t } from '@rutba/office-ui/messages';
import { parseColour, readableOn, inkOn, contrast, INK, AA } from '@rutba/office-ui/contrast';

export const BLOCKED_NOTE = 'blocked-remote';

/**
 * Is a decrypted message one whose words must not be drawn as a web page:
 * encrypted, but not signed by someone trusted, so it could have been changed
 * on the way to send its own contents elsewhere when opened (EFAIL). Such a
 * message is shown as plain text, with no links and nothing fetched.
 */
export const unsafeDecrypted = (smime) => smime?.encrypted?.status === 'decrypted' && smime?.signed?.status !== 'valid';

/**
 * Build the document shown in the sandboxed frame.
 *
 * Everything remote is stripped unless the reader asked for it (`remote`) or
 * the message opens with Safety off (`safe`, which still holds back a hidden
 * picture; pictures.js). `cid:` images are rewritten to the URLs the backend is
 * holding for this message, so inline pictures work with no network at all.
 */
const NOT_IN_A_DRAFT = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'FRAME', 'FRAMESET', 'OBJECT', 'EMBED', 'APPLET', 'LINK', 'META', 'BASE', 'FORM', 'INPUT', 'BUTTON', 'TEXTAREA', 'SELECT', 'SVG', 'MATH', 'VIDEO', 'AUDIO', 'SOURCE', 'TEMPLATE', 'NOSCRIPT', 'TITLE']);
const FINE_LINK = /^\s*(https?:|mailto:|#)/i;
const FINE_PICTURE = /^\s*(https?:|cid:|data:image\/(png|jpe?g|gif|webp|bmp);)/i;

/**
 * The HTML of a draft, made safe to write into the Compose box. A draft comes
 * from the mail server like any message, and the Compose box is the main
 * window's own page and no sandboxed frame: scripts, handlers, forms, frames
 * and addresses the app itself answers go. What the person wrote stays.
 */
export function safeDraftHtml(html) {
  const page = new DOMParser().parseFromString(String(html || ''), 'text/html');
  for (const el of [...page.body.querySelectorAll('*')]) {
    // A form's own controls go; a message wrapped in one is still the message.
    if (el.tagName.toUpperCase() === 'FORM') {
      el.replaceWith(...el.childNodes);
      continue;
    }
    if (NOT_IN_A_DRAFT.has(el.tagName.toUpperCase())) {
      el.remove();
      continue;
    }
    for (const { name, value } of [...el.attributes]) {
      const key = name.toLowerCase();
      const bad = key.startsWith('on') || ['srcdoc', 'srcset', 'formaction', 'action', 'ping', 'background', 'contenteditable', 'id', 'name'].includes(key)
        || (key === 'href' && !FINE_LINK.test(value))
        || (key === 'src' && !FINE_PICTURE.test(value))
        || (key === 'style' && /url\s*\(|expression\s*\(|@import|position\s*:\s*fixed/i.test(value));
      if (bad) el.removeAttribute(name);
    }
  }
  return page.body.innerHTML;
}

/**
 * A place in this folder for a file of this name that is not already taken:
 * "report.pdf", then "report (2).pdf". Two attachments of one name, or a file
 * already there, used to be written over without a word.
 */
export async function freeNameIn(folder, name, exists) {
  const clean = String(name || 'attachment').replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_').replace(/[. ]+$/, '') || 'attachment';
  const dot = clean.lastIndexOf('.');
  const [stem, ext] = dot > 0 ? [clean.slice(0, dot), clean.slice(dot)] : [clean, ''];
  let candidate = `${folder}/${clean}`;
  for (let n = 2; await exists(candidate); n++) candidate = `${folder}/${stem} (${n})${ext}`;
  return candidate;
}

const DRAWN_INLINE = /^image\/(png|jpe?g|gif|webp|bmp)$/i;

/** The page with this attachment's cid: address replaced by the picture itself, or as it was if it cannot be. */
export async function pictureInline(html, attachment, fetchHeld) {
  const cid = String(attachment.contentId).replace(/^<|>$/g, '');
  if (!html.includes(`cid:${cid}`)) return html;
  try {
    const held = await fetchHeld();
    if (!held) return html;
    const blob = await (await fetch(held.url)).blob();
    const type = attachment.type || blob.type;
    if (!DRAWN_INLINE.test(type)) return html;
    const bytes = new Uint8Array(await blob.arrayBuffer());
    let text = '';
    for (let i = 0; i < bytes.length; i += 32768) text += String.fromCharCode(...bytes.subarray(i, i + 32768));
    return html.split(`cid:${cid}`).join(`data:${type};base64,${btoa(text)}`);
  } catch {
    return html;
  }
}

export function bodyDocument(message, { remote = false, safe = false, dark = false, plain = false } = {}) {
  const fetches = remote || safe;
  const escape = (s) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  let html = plain ? '' : message.html || '';

  if (!html) {
    const text = message.text || (plain ? stripTags(message.html || '') : '');
    html = `<pre class="plain">${escape(text)}</pre>`;
  }

  // Inline images first — these are ours and are safe.
  for (const [cid, url] of Object.entries(message.inlineUrls || {})) {
    html = html.split(`cid:${cid}`).join(url);
  }

  if (!fetches) {
    html = html.replace(/(<img\b[^<>]*?\bsrc=)(["'])(https?:[^"']*)\2/gi, `$1$2$2 data-${BLOCKED_NOTE}=$2$3$2`);
  }

  if (dark) html = darkBody(html);

  // Every link asks for a window of its own (the <base> below), which the
  // window refuses and hands to Mail to open in the browser (owner,
  // 2026-10-16: the link "leads to a blank page"); followed in the frame,
  // it put the page there, drawn blank by the sandbox. A target the sender
  // set is dropped so that none is left behind.
  html = html.replace(/(<a\b[^<>]*?)\s+target\s*=\s*(["'])[^"']*\2/gi, '$1');

  // A mailto: link is written as an address the window's handler is given
  // (links.js MAILTO_HOST), which Mail turns back into a new message.
  html = html.replace(/(<a\b[^<>]*?\bhref\s*=\s*)(["'])mailto:([^"']*)\2/gi, (m, a, q, rest) => `${a}${q}${MAILTO_HOST}${rest}${q}`);

  const csp = fetches
    ? "default-src 'none'; img-src http: https: data: rutba://blob blob:; style-src 'unsafe-inline'; font-src data:"
    : "default-src 'none'; img-src data: rutba://blob blob:; style-src 'unsafe-inline'; font-src data:";

  const page = `<!doctype html><html><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${csp}">
<base target="_blank">
<style>
  :root { color-scheme: ${dark ? 'dark' : 'light'}; }
  body {
    margin: 0; padding: 18px 24px;
    font: 14px/1.6 "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif;
    color: ${dark ? '#e6e9ee' : '#1a1c20'}; background: ${dark ? '#1e2127' : '#ffffff'};
    word-wrap: break-word; overflow-wrap: anywhere;
  }
  img { max-width: 100%; height: auto; }
  pre.plain { white-space: pre-wrap; font: inherit; margin: 0; }
  blockquote { margin: 0 0 0 12px; padding-left: 12px; border-left: 3px solid ${dark ? '#3b4048' : '#d5d9e0'}; color: ${dark ? '#a9b0bb' : '#5b626d'}; }
  a { color: ${dark ? '#7fb0ff' : '#1a56c4'}; }
  table { max-width: 100%; }
</style></head><body>${html}</body></html>`;
  // Over the whole page, so a tag the message leaves open is read as the frame reads it.
  return safe && !remote ? holdHiddenPictures(page) : page;
}

/** The reading frame's own colours at night: its paper, and its light-theme inks for a box the sender filled light. */
const NIGHT = '#1e2127';
const DAY_INK = { text: '#1a1c20', a: '#1a56c4', blockquote: '#5b626d' };
const VOID = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'source', 'track', 'wbr']);

/**
 * A message's own colours made to read on the dark reading frame, the way
 * a mail client's dark mode does, with the same rule as a sheet's cells:
 *
 * - a colour the sender set on a fill the sender also set is the sender's
 *   pair and is kept (white on a navy band, dark words in a pale box);
 * - a colour set with no fill under it would sit on the dark frame: it is
 *   lifted, keeping its hue, until it reads (#333 becomes a light grey, a
 *   navy heading a light blue);
 * - a box the sender filled light keeps its fill, and words in it that had
 *   no colour of their own get the light theme's ink, not the night's (its
 *   links and quotes too), so they never go light on light.
 *
 * One pass over the tags, keeping the fills and colours each sits inside;
 * linear in the message, however its tags are left open. A fill on the
 * message's own html or body tag is not drawn (the frame's body is ours)
 * and is not taken for one.
 */
export function darkBody(html) {
  const stack = [];
  const top = () => stack[stack.length - 1] || { fill: null, ink: null };
  const styleOf = (attrs) => /\bstyle\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(attrs);
  const patterns = new Map();
  const decl = (style, prop) => {
    if (!style) return null;
    if (!patterns.has(prop)) patterns.set(prop, new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`, 'i'));
    const m = patterns.get(prop).exec(style);
    return m ? m[1].replace(/!important/i, '').trim() : null;
  };
  // A message sets the same few colours again and again: each is worked out once.
  const liftedOf = new Map();
  const lift = (colour) => {
    if (!liftedOf.has(colour)) liftedOf.set(colour, readableOn(colour, NIGHT, AA));
    return liftedOf.get(colour);
  };
  const colourIn = (value) => {
    if (!value) return null;
    const m = /#[0-9a-f]{3,8}\b|rgba?\([^)]*\)|\b[a-z]+\b/gi;
    for (const token of String(value).match(m) || []) if (parseColour(token)) return token;
    return null;
  };
  const withInk = (attrs, ink) => {
    const s = styleOf(attrs);
    if (!s) return `${attrs.replace(/\s*\/\s*$/, '')} style="color: ${ink}"${/\/\s*$/.test(attrs) ? ' /' : ''}`;
    const body = (s[1] ?? s[2]).replace(/(^|;)\s*color\s*:[^;]*/gi, '$1').replace(/;\s*;/g, ';').replace(/^\s*;|;\s*$/g, '');
    return attrs.replace(s[0], `style="${(body ? body + '; ' : '').replace(/"/g, '&quot;')}color: ${ink}"`);
  };
  return html.replace(/<(\/?)([a-zA-Z][\w:-]*)([^<>]*)>/g, (all, close, raw, attrs) => {
    const name = raw.toLowerCase();
    if (close) {
      for (let i = stack.length - 1; i >= 0; i--) if (stack[i].name === name) { stack.length = i; break; }
      return all;
    }
    const style = styleOf(attrs)?.slice(1).find((v) => v !== undefined) || '';
    const own = colourIn(decl(style, 'color')) || (name === 'font' ? colourIn(/\bcolor\s*=\s*["']?([^"'\s>]+)/i.exec(attrs)?.[1]) : null);
    const body = name === 'body' || name === 'html';
    const filled = body ? null : colourIn(decl(style, 'background-color')) || colourIn(decl(style, 'background')) || colourIn(/\bbgcolor\s*=\s*["']?([^"'\s>]+)/i.exec(attrs)?.[1]);
    const parent = top();
    const fill = filled || parent.fill;
    let ink = null;
    if (own && !fill) {
      const lifted = lift(own);
      if (lifted !== own) ink = lifted;
    } else if (!own && filled && inkOn(filled) === INK.light) {
      ink = parent.ink && contrast(parent.ink, filled) >= AA ? parent.ink : DAY_INK.text;
    } else if (!own && (name === 'a' || name === 'blockquote') && fill && inkOn(fill) === INK.light) {
      ink = DAY_INK[name];
    }
    // Nested past any real message's depth, the innermost context stands for the rest.
    if (!VOID.has(name) && !/\/\s*$/.test(attrs) && stack.length < 256) stack.push({ name, fill, ink: own || parent.ink });
    return ink ? `<${raw}${withInk(attrs, ink)}>` : all;
  });
}

/** HTML to something readable, for the plain-text view and for quoting a reply: one routine with the tools' replies (S23). */
export const stripTags = plainOf;

/* ── files ───────────────────────────────────────────────────────────────── */

/**
 * A file's own name, without the folders it is in: what the import shows of
 * a file found or chosen. Outlook names a data file after the account's
 * address and keeps it under the person's own folder, so the whole path says
 * more about them than the box needs to.
 */
export const fileNameOf = (p) => String(p || '').split(/[\\/]/).filter(Boolean).pop() || String(p || '');

/* ── people ──────────────────────────────────────────────────────────────── */

// Enough hues to tell a dozen correspondents apart at a glance, all at the same
// lightness so no one of them shouts. The choice is deterministic, so the same
// person is the same colour in every folder, on every machine, forever.
const TONES = ['#5b6ee1', '#c2477d', '#0d8f6f', '#b4690e', '#7a4fd0', '#0f7ea8', '#c14343', '#4a7c1f', '#8a5a2b', '#2a6fb5'];

/** A stable colour and initial for an address. */
export function avatarFor(person) {
  const address = String(person?.address || person?.name || '?').toLowerCase();
  let hash = 0;
  for (let i = 0; i < address.length; i++) hash = (hash * 31 + address.charCodeAt(i)) >>> 0;
  const label = String(person?.name || person?.address || '?').trim();
  // The first letter of a name, or of the mailbox part of a bare address.
  const initial = (/^[a-z0-9]/i.test(label) ? label : label.replace(/^[^a-z0-9]+/i, '') || '?').charAt(0).toUpperCase();
  return { colour: TONES[hash % TONES.length], initial: initial || '?' };
}

export const displayName = (person) => person?.name || person?.address || t('mail.parts.unknown-sender');

/* ── conversations ───────────────────────────────────────────────────────── */

// Every reply prefix in wide use. Mail is international and a German client
// writes "AW:", a French one "RE :", a Dutch one "Antw:" — a thread that only
// recognises "Re:" splits in half the moment someone answers from Outlook in
// another language.
const REPLY_PREFIX = /^\s*(?:(?:re|aw|antw|antwort|sv|vs|ref|odp|res|r|fw|fwd|wg|tr|rv|enc|doorst|vb|回复|转发)\s*(?:\[\d+\])?\s*[:：]\s*)+/i;

/** The subject a whole conversation shares. */
export function threadSubject(subject) {
  return String(subject || '')
    .replace(REPLY_PREFIX, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/**
 * Group a flat list into conversations.
 *
 * Message-Id chains are the correct way to do this and are used first: a reply
 * names what it answers, and that survives a changed subject. Subject is the
 * fallback, because a great deal of real mail — anything that went through a
 * list, anything forwarded by hand, everything in an imported archive whose
 * References header was dropped — has no chain to follow.
 *
 * @param {object[]} rows newest-first headers
 * @returns {object[]} one entry per conversation, newest first, each with
 *   `messages` in date order and the newest message's fields on the entry
 */
export function buildThreads(rows) {
  const byId = new Map();
  for (const row of rows) if (row.messageId) byId.set(row.messageId, row);

  // Union-find over the chain links, then subject as a second pass.
  const parent = new Map();
  const find = (k) => {
    let root = k;
    while (parent.get(root) !== root) root = parent.get(root);
    while (parent.get(k) !== root) {
      const next = parent.get(k);
      parent.set(k, root);
      k = next;
    }
    return root;
  };
  const union = (a, b) => {
    const ra = find(a);
    const rb = find(b);
    if (ra !== rb) parent.set(ra, rb);
  };

  const keyOf = (row) => `${row.accountId || ''}|${row.id}`;
  for (const row of rows) parent.set(keyOf(row), keyOf(row));

  for (const row of rows) {
    for (const ref of [row.inReplyTo, ...(row.references || [])]) {
      const other = ref && byId.get(ref);
      if (other && other !== row) union(keyOf(row), keyOf(other));
    }
  }

  // Subject fallback, scoped to the account so two people's unrelated "Invoice"
  // threads in a unified list do not become one conversation.
  const bySubject = new Map();
  for (const row of rows) {
    const subject = threadSubject(row.subject);
    if (!subject) continue;
    const key = `${row.accountId || ''}|${subject}`;
    if (bySubject.has(key)) union(keyOf(row), bySubject.get(key));
    else bySubject.set(key, keyOf(row));
  }

  const groups = new Map();
  for (const row of rows) {
    const root = find(keyOf(row));
    if (!groups.has(root)) groups.set(root, []);
    groups.get(root).push(row);
  }

  const threads = [];
  for (const messages of groups.values()) {
    messages.sort((a, b) => (a.date || '').localeCompare(b.date || ''));
    const newest = messages[messages.length - 1];
    threads.push({
      ...newest,
      threadKey: `${newest.accountId || ''}|${newest.id}`,
      messages,
      count: messages.length,
      unread: messages.some((m) => m.unread),
      flagged: messages.some((m) => m.flagged),
      pinned: messages.some((m) => m.pinned),
      hasAttachments: messages.some((m) => m.hasAttachments),
      // Who is in this conversation, oldest first, without repeats: the line
      // Yahoo and Gmail both show, and the fastest way to recognise a thread.
      participants: [...new Map(messages.map((m) => [m.from?.address || displayName(m.from), m.from])).values()],
    });
  }

  threads.sort((a, b) => Number(b.pinned || false) - Number(a.pinned || false) || (b.date || '').localeCompare(a.date || ''));
  return threads;
}

/** Where a message lives, across accounts and folders: the one key a row is known by. */
export const rowKey = (row) => `${row.accountId}|${row.folder}|${row.id}`;

/**
 * A change the mail server refused (mail:syncProblem), in words: what it
 * would not do, and that the messages show as the server has them.
 */
export function syncProblemWords({ kind, folder, to, count = 1 } = {}) {
  const name = (p) => String(p || '').split('/').pop() || String(p || '');
  const where = { folder: name(to || folder) };
  const n = Math.max(1, count || 1);
  switch (kind) {
    case 'move':
      return n === 1
        ? t('mail.parts.mail-server-would-not-move', where)
        : t('mail.parts.mail-server-would-not-move-count', { ...where, count: n });
    case 'copy':
      return t('mail.parts.mail-server-would-not-copy', where);
    case 'flags':
      return t('mail.parts.mail-server-would-not-change');
    case 'expunge':
      return t('mail.parts.mail-server-would-not-delete', where);
    case 'append':
      return t('mail.parts.mail-server-would-not-keep', where);
    case 'draft':
      return t('mail.parts.mail-server-would-not-keep-draft', where);
    case 'plainDraft':
      return t('mail.parts.mail-server-would-not-delete-unencrypted', where);
    case 'create':
      return t('mail.parts.mail-server-would', where);
    case 'rename':
      return t('mail.parts.mail-server-would-not', { folder: name(folder) });
    case 'deleteFolder':
      return t('mail.parts.mail-server-would-not-delete-folder', { folder: name(folder) });
    case 'emptyLabel':
      return t('mail.parts.mail-server-would-not-move-mail', { folder: name(folder), to: name(to) });
    default:
      return t('mail.parts.mail-server-would-not-make');
  }
}

/**
 * The message to open once some leave the list (deleted, archived, moved,
 * marked as junk): the first after the last one removed, or, at the foot of
 * the list, the nearest before the first one removed, as Outlook does.
 * Null when nothing is left, or when nothing listed was removed.
 *
 * @param {object[]} entries the list as shown, top to bottom (conversations or messages)
 * @param {Iterable<string>} gone the rowKey of each message removed
 * @param {(entry: object) => object[]} rowsIn the messages an entry holds
 * @returns {{ accountId: string, folder: string, id: string } | null}
 */
export function nextAfterRemoved(entries, gone, rowsIn = (e) => e.messages || [e]) {
  const keys = new Set(gone);
  const hit = entries.map((e) => rowsIn(e).some((r) => keys.has(rowKey(r))));
  const last = hit.lastIndexOf(true);
  if (last < 0) return null;
  const first = hit.indexOf(true);
  let pick = null;
  for (let i = last + 1; i < entries.length && !pick; i++) if (!hit[i]) pick = entries[i];
  for (let i = first - 1; i >= 0 && !pick; i--) if (!hit[i]) pick = entries[i];
  // Between the first and the last removed, when they were not side by side.
  for (let i = last - 1; i > first && !pick; i--) if (!hit[i]) pick = entries[i];
  return pick ? { accountId: pick.accountId, folder: pick.folder, id: pick.id } : null;
}

/* ── views ───────────────────────────────────────────────────────────────── */

/**
 * What the delete control at a row's end takes (Mail 2.25): the message the
 * row is, or its whole conversation where the list shows conversations, or
 * one message picked out of an expanded conversation; never what else is
 * selected or checked. Null where there is no control: a message from an
 * archive opened in place (read only), and a message read in its own window.
 */
export function rowDeleteTargets(thread, { threaded = false, alone = false, readOnly = () => false, rowsIn = (e) => e.messages || [e], only = null } = {}) {
  if (alone || !thread || readOnly(thread.accountId)) return null;
  if (only) return only.filter((r) => !readOnly(r.accountId));
  return threaded ? rowsIn(thread) : [thread];
}

/**
 * The message the person has open, for what the ribbon, its keys and the
 * reading pane do to "this message" (Delete, Move to, Star and the rest)
 * when nothing is checked: the one selected, once the reading pane shows it.
 * A message just clicked is still on its way there for a moment, and on a
 * busy computer for some seconds, while the pane still shows the one before;
 * Delete pressed then took the message clicked, not the one in view (18.0170,
 * 13 Nov 2026). Until the reading pane shows the one selected, there is no
 * message to act on. `shownFor` is the rowKey of the message the pane shows,
 * or of the one it could not open.
 */
export function openMessage(selected, shownFor) {
  return selected && shownFor === rowKey(selected) ? selected : null;
}

/**
 * Keeping a form in Drafts once, however many ask for it at a time. A second
 * ask for the same form (`form`, its composeKey) while it is being kept waits
 * on that save rather than saving it again: a new message has no id until it
 * is saved, so each save would be a draft of its own (Reply pressed twice over
 * a form Read Aloud keeps out of sight, Reply then Forward, a draft clicked
 * while a form is being left). Once that save is over, a later ask saves again,
 * as the words may have changed since.
 * @param {(writing: object) => Promise<boolean>} keep
 * @returns {(form: number, writing: object) => Promise<boolean>}
 */
export function createKeepOnce(keep) {
  let held = null; // { form, promise } while a save is under way
  return (form, writing) => {
    if (held && held.form === form) return held.promise;
    const promise = Promise.resolve()
      .then(() => keep(writing))
      .finally(() => {
        if (held?.promise === promise) held = null;
      });
    held = { form, promise };
    return promise;
  };
}

/**
 * The message as the list has it now, with its star and pin: the selection
 * holds only where a message is (account, folder, id), so Star and Pin on it
 * could only ever turn on. The list's row wins, in the main window and in a
 * message's own window alike (that window loads and refreshes a list too);
 * while the list does not have it, the message open gives them, when it is
 * that one.
 * @param {{ accountId: string, folder: string, id: string }} row
 * @param {{ rows?: object[], message?: { flagged?: boolean, pinned?: boolean } | null, shownFor?: string | null }} o
 */
export function rowAsListed(row, { rows = [], message = null, shownFor = null } = {}) {
  const key = rowKey(row);
  const listed = rows.find((r) => rowKey(r) === key);
  if (listed) return listed;
  if (message && shownFor === key) return { ...row, flagged: Boolean(message.flagged), pinned: Boolean(message.pinned) };
  return row;
}

/**
 * What a row's right-click menu acts on. A right-click does not open the
 * row, so its menu used to act on the message open, whichever row was
 * pointed at. Null where the menu is the ribbon's: the row is the message
 * open, or one of those checked, or this is a message's own window.
 * Otherwise { rows, all, open }: `rows` the messages Delete, Archive, Star and
 * the rest take (the row, or its conversation where the list shows them so;
 * none from an archive opened in place, which is read only), `all` those
 * messages for Copy and Save as, from an archive too, and `open` the row, opened
 * first for Reply and Forward, which need the message itself.
 */
export function menuRows(thread, { open = null, checked = new Set(), threaded = false, alone = false, readOnly = () => false, rowsIn = (e) => e.messages || [e] } = {}) {
  if (alone || !thread) return null;
  const keys = (threaded ? rowsIn(thread) : [thread]).map(rowKey);
  if (keys.some((k) => checked.has(k))) return null;
  if (open && keys.includes(rowKey(open))) return null;
  // `rows` may be changed (none in a read-only archive); `all` may be copied, from an archive too.
  return { rows: rowDeleteTargets(thread, { threaded, readOnly, rowsIn }) || [], all: threaded ? rowsIn(thread) : [thread], open: thread };
}

/**
 * A row menu's Reply, Reply all or Forward, waiting for its row to open
 * (`next`: { key, form }, the row's rowKey and the form open when it was
 * pressed): 'run' once the reading pane shows that row; 'wait' while it is on
 * its way; 'drop' when another message was chosen meanwhile, the person started
 * writing something else, or the row would not open. Null with nothing waiting.
 */
export function afterOpenStep(next, { selectedKey = null, shownFor = null, loaded = false, form = null } = {}) {
  if (!next) return null;
  if (selectedKey !== next.key || form !== next.form) return 'drop';
  if (shownFor !== next.key) return 'wait';
  return loaded ? 'run' : 'drop';
}

export const FILTERS = [
  { id: 'all', label: t('common.all'), test: () => true },
  { id: 'unread', label: t('common.unread'), icon: 'mail', test: (r) => r.unread },
  { id: 'starred', label: t('mail.parts.starred'), icon: 'star', test: (r) => r.flagged },
  { id: 'attachments', label: t('common.attachments'), icon: 'attach', test: (r) => r.hasAttachments },
  { id: 'people', label: t('common.people'), icon: 'reply', test: (r) => !r.bulk },
];

export const SORTS = [
  { id: 'date', label: t('common.date'), of: (r) => r.date || '' },
  { id: 'from', label: t('mail.sender'), of: (r) => String(r.from?.name || r.from?.address || '').toLowerCase() },
  { id: 'subject', label: t('common.subject'), of: (r) => threadSubject(r.subject) },
  { id: 'size', label: t('common.size'), of: (r) => String(r.size || 0).padStart(12, '0') },
];

/**
 * Apply the chosen filter, search and order to a page of headers. `shown`,
 * the rows already shown in this view (keep-shown.js), keeps each of them
 * however it has changed since (S24).
 */
export function arrange(rows, { filter = 'all', sort = 'date', ascending = false } = {}, shown = null) {
  const test = keepingTest(FILTERS.find((f) => f.id === filter)?.test ?? (() => true), shown);
  const of = SORTS.find((s) => s.id === sort)?.of ?? SORTS[0].of;
  const out = rows.filter(test);
  out.sort((a, b) => {
    const cmp = String(of(a)).localeCompare(String(of(b)));
    return ascending ? cmp : -cmp;
  });
  return out;
}

/* ── the stylesheet ──────────────────────────────────────────────────────── */

export const CSS = `
/* rail ------------------------------------------------------------------- */
.ml-compose-cta { padding: 10px 10px 8px; }
.ml-compose-cta button {
  width: 100%; display: flex; align-items: center; justify-content: center; gap: 8px;
  padding: 9px 12px; border: 0; border-radius: var(--r-2); background: var(--accent-fill);
  color: #fff; font: inherit; font-weight: 600; font-size: 13px; cursor: pointer;
  transition: filter var(--fast);
}
.ml-compose-cta button:hover { filter: brightness(1.08); }
@media (forced-colors: active) { .ml-compose-cta button { border: 1px solid ButtonText; } }
.ml-compose-cta button:disabled { opacity: .5; cursor: default; }
.ml-accounts { padding: 2px 6px; border-bottom: 1px solid var(--line-soft); }

/* read aloud (D-2026-11-13-34) ------------------------------------------- */
.ml-read-aloud { position: relative; border-bottom: 1px solid var(--line-soft); }
.ml-read-aloud .read-aloud-bar { border-bottom: 0; }
.ml-read-aloud-list { display: flex; align-items: center; gap: 6px; padding: 4px 10px 0; font-size: 12px; color: var(--ink-2); }
.ml-read-aloud-offer { position: absolute; inset-inline-end: 44px; top: 4px; }
/* The voice offer lies at the end of the bar's first row: the bar's own parts stop short of it. */
.ml-read-aloud:has(.ml-read-aloud-offer button) .read-aloud-parts { padding-inline-end: 38px; }

/* filter strip ----------------------------------------------------------- */
.ml-tools { padding: 8px 10px 6px; display: flex; flex-direction: column; gap: 7px; }
.ml-filters { display: flex; gap: 4px; align-items: center; }
.ml-filter {
  display: inline-flex; align-items: center; gap: 5px; padding: 3px 10px; border-radius: 20px;
  border: 1px solid transparent; background: transparent; color: var(--ink-2);
  font: inherit; font-size: 11.5px; cursor: pointer; white-space: nowrap;
}
.ml-filter:hover { background: var(--hover); }
.ml-filter.on { background: var(--selected); border-color: var(--accent-line); color: var(--accent-ink, var(--ink)); font-weight: 600; }
.ml-listbar {
  display: flex; align-items: center; gap: 6px; padding: 4px 10px; font-size: 11.5px;
  color: var(--ink-3); border-bottom: 1px solid var(--line-soft); min-height: 30px;
}
.ml-listbar .rw-btn { padding: 2px 6px; }
.ml-check { width: 14px; height: 14px; accent-color: var(--accent); cursor: pointer; margin: 0; }

/* the list --------------------------------------------------------------- */
.ml-list { display: flex; flex-direction: column; overflow: auto; flex: 1; min-height: 0; }
.ml-row {
  display: grid; grid-template-columns: auto auto 1fr auto; align-items: start; gap: 9px;
  padding: 9px 12px 9px 9px; text-align: left; border: 0; width: 100%;
  border-bottom: 1px solid var(--line-soft); background: transparent; color: var(--ink);
  font: inherit; position: relative; cursor: pointer; transition: background var(--fast);
}
.ml-row:hover { background: var(--hover); }
.ml-row.selected { background: var(--selected); box-shadow: inset 3px 0 0 var(--accent); }
.ml-row.checked { background: var(--selected); }
.ml-row.pinned { background: color-mix(in srgb, var(--accent) 6%, transparent); }
.ml-list.compact .ml-row { padding: 5px 12px 5px 9px; }
.ml-list.compact .ml-preview { display: none; }
.ml-list.compact .ml-avatar-sm { width: 20px; height: 20px; font-size: 10px; }

.ml-avatar-sm {
  width: 30px; height: 30px; border-radius: 50%; display: grid; place-items: center;
  color: #fff; font-weight: 600; font-size: 12.5px; flex: none; user-select: none;
}
.ml-row-main { min-width: 0; display: flex; flex-direction: column; gap: 1px; }
.ml-row-top { display: flex; align-items: baseline; gap: 8px; }
.ml-from { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 12.5px; }
.ml-row.unread .ml-from { font-weight: 700; }
.ml-count {
  flex: none; font-size: 10.5px; color: var(--ink-3); border: 1px solid var(--line);
  border-radius: 20px; padding: 0 6px; font-variant-numeric: tabular-nums;
}
.ml-subject { font-size: 12.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; display: flex; align-items: center; gap: 5px; }
.ml-row.unread .ml-subject { font-weight: 600; }
.ml-preview { font-size: 11.5px; color: var(--ink-3); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-row-side { display: flex; flex-direction: column; align-items: flex-end; gap: 4px; flex: none; }
.ml-when { font-size: 11px; color: var(--ink-3); white-space: nowrap; font-variant-numeric: tabular-nums; }
.ml-marks { display: flex; align-items: center; gap: 4px; color: var(--ink-3); }
.ml-star { border: 0; background: none; padding: 0; cursor: pointer; color: var(--ink-4, var(--ink-3)); display: grid; }
.ml-star.on { color: #e0a800; }
.ml-star:hover { color: #e0a800; }
/* Delete at the row's end: there on the row under the pointer, the selected one and the one with focus, its place kept on the rest. */
.ml-row-delete { border: 0; background: none; padding: 0; cursor: pointer; color: var(--ink-3); display: grid; visibility: hidden; border-radius: 3px; }
.ml-row:hover .ml-row-delete, .ml-row.selected .ml-row-delete, .ml-row:focus-within .ml-row-delete { visibility: visible; }
.ml-row-delete:hover, .ml-row-delete:focus-visible { color: var(--bad, #c4314b); background: var(--hover); }
@media (forced-colors: active) { .ml-row-delete { color: ButtonText; } }
.ml-folder-tag {
  font-size: 10px; color: var(--ink-3); background: var(--sunken); border-radius: 3px;
  padding: 0 5px; max-width: 110px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
}
.ml-drop.over > .rw-item { background: var(--selected-strong); box-shadow: inset 0 0 0 1px var(--accent); }
.ml-thread-children { background: var(--sunken); }
.ml-thread-children .ml-row { padding-left: 34px; border-bottom-color: transparent; }

/* selection bar ---------------------------------------------------------- */
.ml-bulk {
  display: flex; align-items: center; gap: 6px; padding: 5px 10px;
  background: var(--selected); border-bottom: 1px solid var(--accent-line); font-size: 12px;
}
.ml-bulk strong { font-variant-numeric: tabular-nums; }

/* reader ----------------------------------------------------------------- */
.ml-reader { flex: 1; display: flex; flex-direction: column; min-height: 0; background: var(--surface); }
/* The keys under an empty reading pane, each in a small key cap. */
.ml-keys-hint { line-height: 1.9; }
.ml-keys-hint kbd { display: inline-block; min-width: 18px; padding: 0 5px; border: 1px solid var(--line); border-bottom-width: 2px; border-radius: 4px; background: var(--surface); color: var(--ink); font: 600 11.5px/18px var(--font); text-align: center; }
.ml-head { padding: 16px 22px 10px; border-bottom: 1px solid var(--line); }
.ml-head h2 { margin: 0 0 12px; font-family: var(--font-display); font-size: 18px; font-weight: 600; display: flex; align-items: center; gap: 9px; }
.ml-meta { display: flex; align-items: center; gap: 11px; }
.ml-avatar { width: 36px; height: 36px; border-radius: 50%; color: #fff; display: grid; place-items: center; font-weight: 600; flex: none; }
.ml-meta-text { flex: 1; min-width: 0; font-size: 12.5px; }
.ml-addr { color: var(--ink-3); }
/* The message's header in a narrow pane: the date and buttons wrap to a second row, a long name or address is cut with dots. */
.ml-head h2 > span { min-width: 0; overflow-wrap: anywhere; }
.ml-meta-read { flex-wrap: wrap; row-gap: 8px; }
/* The sender's line sets the width the text asks for (the recipients do not), so the actions leave it before it is cut. */
.ml-meta-read .ml-meta-text { flex: 1 1 auto; max-width: calc(100% - 47px); }
.ml-meta-read .ml-to { contain: inline-size; }
.ml-from { display: flex; align-items: center; gap: 5px; min-width: 0; }
.ml-from > .ml-linkchip, .ml-from > strong { flex: 0 1 auto; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-from > .ml-addr { flex: 0 100 auto; min-width: min(6ch, 100%); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-meta-actions { display: flex; flex-wrap: wrap; align-items: center; justify-content: flex-end; gap: 6px 11px; margin-inline-start: auto; min-width: 0; max-width: 100%; }
.ml-meta-buttons { display: flex; flex-wrap: wrap; align-items: center; justify-content: flex-end; gap: 4px 11px; min-width: 0; max-width: 100%; }
.ml-meta-actions > .ml-date { flex: 0 1 auto; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-to { color: var(--ink-3); font-size: 11.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-date { color: var(--ink-3); font-size: 11.5px; flex: none; }
.ml-attachments { display: flex; flex-wrap: wrap; gap: 7px; margin-top: 12px; }
.ml-keep { flex: none; white-space: nowrap; margin-inline-start: 3px; border: 0; background: none; padding: 0 4px; font: inherit; font-size: 11.5px; color: var(--accent-text); cursor: pointer; display: inline-flex; align-items: center; gap: 3px; vertical-align: middle; }
.ml-invite { display: flex; align-items: center; gap: 12px; margin: 12px 0 0; padding: 12px 14px; border-radius: var(--r-2); background: var(--sunken); border-left: 4px solid #1a9f7a; }
.ml-invite-text { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 2px; }
.ml-invite-title { font-weight: 600; }
.ml-invite-when, .ml-invite-who { font-size: 12.5px; color: var(--ink-2); }
.ml-invite-actions { display: flex; gap: 6px; }
.ml-suggest { position: absolute; left: 0; right: 0; top: 100%; z-index: 20; margin-top: 2px; padding: 4px; border: 1px solid var(--line); border-radius: var(--r-2); background: var(--surface); box-shadow: 0 6px 20px rgba(0,0,0,.12); display: flex; flex-direction: column; }
.ml-suggest button { display: flex; align-items: baseline; gap: 8px; border: 0; background: none; padding: 5px 8px; border-radius: 4px; font: inherit; text-align: left; color: var(--ink); cursor: pointer; }
.ml-suggest button.on, .ml-suggest button:hover { background: var(--selected); }
.ml-suggest .n { font-weight: 500; }
.ml-suggest .e { color: var(--ink-3); font-size: 12px; }
.ml-suggest .s { margin-left: auto; color: var(--ink-3); font-size: 11px; }
.ml-address { position: relative; display: flex; flex-direction: column; }
.ml-attachment {
  display: inline-flex; align-items: center; gap: 7px; padding: 5px 10px;
  border: 1px solid var(--line); border-radius: 20px; background: var(--chrome);
  color: var(--ink); font: inherit; font-size: 12px; cursor: pointer;
}
.ml-attachment:hover { border-color: var(--accent-line); background: var(--selected); }
.ml-attachment .size { color: var(--ink-3); font-size: 11px; white-space: nowrap; }
.ml-attachment .damaged, .ml-card .damaged { color: var(--warn, #b26a00); font-size: 11px; font-weight: 600; white-space: nowrap; }
.ml-attachments .ml-attachment { max-width: 100%; white-space: nowrap; }
.ml-attachments .ml-attachment .name { min-width: 0; overflow: hidden; text-overflow: ellipsis; }
.ml-body { flex: 1; min-height: 0; }
.ml-body iframe { width: 100%; border: 0; display: block; }
.ml-headers { border-top: 1px solid var(--line); padding: 8px 22px; font-size: 11.5px; color: var(--ink-3); }
.ml-headers pre { white-space: pre-wrap; max-height: 220px; overflow: auto; font-family: var(--mono); font-size: 11px; }

/* the privacy strip ------------------------------------------------------ */
.ml-strip { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; margin-top: 11px; }
.ml-badge {
  display: inline-flex; align-items: center; gap: 6px; padding: 4px 10px; border-radius: 20px;
  background: var(--sunken); font-size: 11.5px; color: var(--ink-2); border: 1px solid transparent;
  font: inherit; font-size: 11.5px; cursor: default;
}
.ml-strip > .ml-badge { max-width: 100%; white-space: nowrap; overflow: hidden; }
.ml-strip > .ml-badge > span { min-width: 0; overflow: hidden; text-overflow: ellipsis; }
.ml-badge.act { cursor: pointer; }
.ml-badge.act:hover { border-color: var(--accent-line); background: var(--selected); }
.ml-badge.warn { color: #a8620a; background: color-mix(in srgb, #e0a800 14%, transparent); }
.ml-badge.good { color: var(--good); background: color-mix(in srgb, var(--good) 12%, transparent); }
.ml-badge.bad { color: var(--bad); background: color-mix(in srgb, var(--bad) 12%, transparent); }
.ml-trackers { margin-top: 10px; border: 1px solid var(--line); border-radius: var(--r-2); overflow: hidden; }
.ml-tracker {
  display: flex; align-items: center; gap: 9px; padding: 6px 11px; font-size: 12px;
  border-bottom: 1px solid var(--line-soft);
}
.ml-tracker:last-child { border-bottom: 0; }
.ml-tracker .host { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-family: var(--mono); font-size: 11px; }
.ml-tracker .net { font-weight: 600; }
.ml-tracker .pix { color: var(--bad); font-size: 11px; }

/* dialogs and forms ------------------------------------------------------ */
.ml-form { display: flex; flex-direction: column; gap: 11px; padding: 4px 0 10px; }
.ml-servers { display: grid; grid-template-columns: 1fr 90px; gap: 10px; }
.ml-servers3 { display: grid; grid-template-columns: 1fr 80px 118px; gap: 10px; }
.ml-advanced { display: flex; flex-direction: column; gap: 11px; padding-top: 4px; border-top: 1px solid var(--line); }
.ml-search { display: flex; flex-direction: column; gap: 6px; padding: 8px 11px; border-radius: var(--r-2); background: var(--sunken); font-size: 12.5px; }
.ml-search[data-state='found'] { background: color-mix(in srgb, var(--good) 8%, var(--sunken)); }
.ml-search .ml-note { padding: 0; background: none; }
.ml-search-line { display: flex; align-items: center; gap: 8px; color: var(--ink-2); }
.ml-search-line.quiet { color: var(--ink-3); }
.ml-search-line b { color: var(--ink); font-weight: 600; }
.ml-agree { display: flex; flex-direction: column; gap: 8px; padding: 10px 12px; border: 1px solid color-mix(in srgb, var(--warn, #b26a00) 45%, var(--line)); border-radius: var(--r-2); background: color-mix(in srgb, var(--warn, #b26a00) 7%, var(--surface)); font-size: 12.5px; }
.ml-agree-text { display: flex; gap: 8px; align-items: flex-start; color: var(--ink); line-height: 1.45; }
.ml-agree-text > svg { flex: none; margin-top: 2px; color: var(--warn, #b26a00); }
.ml-agree-list { margin: 0; padding: 0 0 0 23px; color: var(--ink-2); }
.ml-agree-list b { color: var(--ink); font-weight: 600; }
.ml-agree-actions { display: flex; gap: 8px; justify-content: flex-end; }
.ml-steps-toggle { align-self: flex-start; border: 0; background: none; padding: 0; color: var(--accent-text); font: inherit; font-size: 12px; cursor: pointer; }
.ml-steps { list-style: none; margin: 2px 0 0; padding: 0; display: flex; flex-direction: column; gap: 3px; font-size: 12px; }
.ml-step { display: grid; grid-template-columns: 16px 150px 1fr; gap: 6px; align-items: baseline; color: var(--ink-2); }
.ml-step .name { color: var(--ink); }
.ml-step .detail { overflow-wrap: anywhere; }
.ml-step.ok svg { color: var(--good); }
.ml-step.failed svg { color: var(--bad); }
select.rw-input { appearance: auto; }
.ml-note, .ml-result {
  display: flex; align-items: center; gap: 8px; padding: 7px 11px; border-radius: var(--r-2);
  background: var(--sunken); font-size: 12px; color: var(--ink-2);
}
.ml-result.good { color: var(--good); }
.ml-result.bad { color: var(--bad); }
.ml-formats { margin: 10px 0; padding-left: 20px; font-size: 12.5px; line-height: 1.9; }
.ml-import-summary { display: flex; gap: 7px; margin: 4px 0 12px; }
.ml-import-summary .chip { background: var(--sunken); padding: 2px 9px; border-radius: 20px; font-size: 11.5px; }
.ml-import-folders { max-height: 300px; overflow: auto; border: 1px solid var(--line); border-radius: var(--r-2); background: var(--chrome); }
.ml-import-folder { display: flex; align-items: center; gap: 8px; padding: 5px 10px; font-size: 12.5px; border-bottom: 1px solid var(--line-soft); }
.ml-import-folder:last-child { border-bottom: 0; }
.ml-import-folder .name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-import-folder .count { color: var(--ink-3); font-size: 11.5px; font-variant-numeric: tabular-nums; }

/* found on this computer ------------------------------------------------- */
.ml-found { display: flex; flex-direction: column; gap: 8px; margin: 4px 0 12px; }
.ml-browser { display: flex; align-items: center; gap: 10px; font-size: 12.5px; color: var(--ink-2); }
.ml-browser .rw-select { width: auto; min-width: 200px; }
.ml-found-item {
  display: flex; align-items: center; gap: 11px; padding: 10px 12px; text-align: left;
  border: 1px solid var(--line); border-radius: var(--r-2); background: var(--chrome);
  font: inherit; color: var(--ink); cursor: pointer; width: 100%;
}
/* A data file or settings row under its account: indented, and no wider than the list for it. */
.ml-found-item.indent { margin-left: 24px; width: calc(100% - 24px); }
.ml-found-item:hover { border-color: var(--accent-line); background: var(--selected); }
.ml-found-item .grow { flex: 1; min-width: 0; }
.ml-found-item .who { font-weight: 600; font-size: 12.5px; }
.ml-found-item .what { color: var(--ink-3); font-size: 11.5px; }
.ml-found-logo { width: 30px; height: 30px; border-radius: var(--r-1); display: grid; place-items: center; background: var(--sunken); flex: none; }

/* choosing a provider ----------------------------------------------------- */
.ml-providers { display: flex; flex-direction: column; gap: 8px; margin-bottom: 2px; }
.ml-providers-head { font-weight: 600; font-size: 12.5px; color: var(--ink-2); }
.ml-providers-row { display: flex; flex-wrap: wrap; gap: 8px; }
.ml-provider {
  display: flex; flex-direction: column; gap: 3px; align-items: flex-start; text-align: left;
  min-width: 108px; padding: 9px 12px; border: 1px solid var(--line); border-radius: var(--r-2);
  background: var(--chrome); font: inherit; color: var(--ink); cursor: pointer;
}
.ml-provider:hover { border-color: var(--accent-line); background: var(--selected); }
.ml-provider .label { font-weight: 600; font-size: 12.5px; }
.ml-provider .domain { color: var(--ink-3); font-size: 11.5px; }
.ml-provider-change {
  align-self: flex-start; border: 0; background: none; padding: 0; margin-bottom: 2px;
  color: var(--accent-text); font: inherit; font-size: 12px; cursor: pointer;
}
.ml-note .grow { flex: 1; min-width: 0; }
.ml-app-password { flex: none; }

/* compose ---------------------------------------------------------------- */
.ml-compose-body { font-family: var(--font); resize: vertical; min-height: 200px; }
.ml-rich {
  min-height: 220px; max-height: 46vh; overflow: auto; padding: 10px 12px;
  border: 1px solid var(--line); border-radius: var(--r-2); background: var(--surface);
  font: 14px/1.6 var(--font); outline: none;
}
.ml-rich:focus { border-color: var(--accent-line); }
.ml-compose-page { position: fixed; inset: var(--titlebar-h, 40px) 0 0 0; z-index: 60; display: flex; flex-direction: column; background: var(--window); }
/* Docked in the reading pane, in place of the message read there. */
.ml-compose-docked { height: 100%; min-height: 0; display: flex; flex-direction: column; background: var(--window); }
.ml-compose-docked .ml-compose-page-head { padding: 8px 14px; }
.ml-compose-docked .ml-compose-page-body { padding: 12px 14px; }
/* The buttons go to a second line in a narrow reading pane rather than out of sight. */
.ml-compose-page-head { display: flex; flex-wrap: wrap; align-items: center; gap: 6px 8px; padding: 10px 20px; border-bottom: 1px solid var(--line-soft); background: var(--chrome); }
.ml-compose-page-head h2 { flex: 1 1 180px; margin: 0; font-size: 15px; font-weight: 600; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-compose-page-body { flex: 1; min-height: 0; overflow: auto; padding: 16px 24px; display: flex; flex-direction: column; }
/* The editor takes the height the fields leave and scrolls in itself; the page
   scrolls only when the window is too short for the fields and a few lines. */
.ml-compose .ml-form { flex: 1 0 0; gap: 8px; width: 100%; box-sizing: border-box; }
/* Each field's name beside it, not above: a line saved for each, so the editor has the room. */
.ml-compose .ml-form > .rw-field:not(:has(> .ml-compose-body)) { display: grid; grid-template-columns: 64px minmax(0, 1fr); align-items: center; column-gap: 10px; row-gap: 3px; }
.ml-compose .ml-form > .rw-field:not(:has(> .ml-compose-body)) > :not(label) { grid-column: 2; }
.ml-compose .ml-form > .rw-field:not(:has(> .ml-compose-body)) > label { grid-column: 1; text-align: end; }
.ml-compose-editor, .ml-compose .ml-form > .rw-field:has(> .ml-compose-body) { flex: 1 1 0; display: flex; flex-direction: column; }
.ml-compose .ml-rich, .ml-compose .ml-compose-body { flex: 1 1 0; min-height: 160px; max-height: none; resize: none; }
/* Full view and a window of its own: a column wide enough to read, the title and the buttons along its edges. */
.ml-compose-page .ml-form { max-width: 1000px; margin: 0 auto; }
.ml-compose-page .ml-compose-page-head { padding-inline: max(24px, calc((100% - 1000px) / 2)); }
/* A draft laid out as the message it is (compose.js): the reader's header, editable. */
.ml-compose-draft .ml-head h2 input { flex: 1; min-width: 0; font: inherit; color: inherit; background: transparent; border: 1px solid transparent; border-radius: 6px; padding: 2px 6px; margin-inline-start: -7px; }
.ml-compose-draft .ml-head h2 input:hover { border-color: var(--line-soft); }
.ml-compose-draft .ml-head h2 input:focus { border-color: var(--accent); outline: none; }
.ml-compose-draft .ml-meta { flex-wrap: wrap; align-items: flex-start; }
.ml-compose-draft .ml-meta-text { flex: 1 1 min(260px, calc(100% - 47px)); display: flex; flex-direction: column; gap: 6px; }
.ml-compose-draft .ml-meta-text > .rw-field { display: grid; grid-template-columns: 52px minmax(0, 1fr); align-items: center; column-gap: 8px; row-gap: 3px; }
.ml-compose-draft .ml-meta-text > .rw-field > :not(label) { grid-column: 2; }
.ml-compose-draft .ml-meta-text > .rw-field > label { grid-column: 1; text-align: end; }
.ml-draft-actions { display: flex; flex-wrap: wrap; justify-content: flex-end; gap: 6px; margin-inline-start: auto; }
.ml-compose-draft .ml-compose-page-body .ml-form { max-width: none; }
.ml-rich blockquote { margin: 0 0 0 10px; padding-left: 10px; border-left: 3px solid var(--line); color: var(--ink-3); }
.ml-toolbar { display: flex; align-items: center; gap: 2px; flex-wrap: wrap; padding: 4px 0; }
.ml-to-row { display: flex; align-items: center; gap: 8px; }
.ml-to-row .grow { flex: 1; }
.ml-chipbar { display: flex; gap: 5px; }
.ml-linkchip {
  border: 0; background: none; color: var(--ink-3); font: inherit; font-size: 11.5px;
  cursor: pointer; padding: 2px 4px; border-radius: var(--r-1);
}
.ml-linkchip:hover { color: var(--accent-text); background: var(--hover); }
.ml-linkchip.on { color: var(--accent-text); font-weight: 600; }
.ml-files { display: flex; flex-wrap: wrap; gap: 6px; }

.ml-rule-row { display: flex; align-items: center; gap: 7px; }
.ml-rule-row .rw-select, .ml-rule-row .rw-input { width: 100%; }

/* attachment and people views -------------------------------------------- */
.ml-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr)); gap: 10px; padding: 14px; overflow: auto; }
.ml-card {
  border: 1px solid var(--line); border-radius: var(--r-2); background: var(--chrome);
  padding: 11px 12px; text-align: left; font: inherit; color: var(--ink); cursor: pointer;
  display: flex; flex-direction: column; gap: 4px;
}
.ml-card:hover { border-color: var(--accent-line); background: var(--selected); }
.ml-card .name { font-weight: 600; font-size: 12.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-card .sub { color: var(--ink-3); font-size: 11.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-people { display: flex; flex-direction: column; overflow: auto; }
.ml-person { display: flex; align-items: center; gap: 11px; padding: 9px 16px; border-bottom: 1px solid var(--line-soft); font: inherit; color: var(--ink); background: none; border-width: 0 0 1px; text-align: left; cursor: pointer; }
.ml-person:hover { background: var(--hover); }
.ml-person .grow { flex: 1; min-width: 0; }
.ml-person .nm { font-size: 12.5px; font-weight: 600; }
.ml-person .ad { font-size: 11.5px; color: var(--ink-3); }
.ml-person .n { font-size: 11.5px; color: var(--ink-3); font-variant-numeric: tabular-nums; }

/* the outbox banner ------------------------------------------------------ */
.ml-outbox {
  position: fixed; left: 50%; transform: translateX(-50%); bottom: 34px; z-index: 60;
  display: flex; align-items: center; gap: 12px; padding: 9px 14px; border-radius: 22px;
  background: var(--ink); color: var(--surface); font-size: 12.5px;
  box-shadow: 0 6px 24px rgba(0,0,0,.28);
}
.ml-outbox button {
  border: 0; background: none; color: #7fb0ff; font: inherit; font-weight: 600;
  cursor: pointer; padding: 0;
}

/* the automatic-reply banner and its settings toggle ---------------------- */
/* Floats over the foot of the window: the window's body sets its panes side by side, and a bar in it took a column. */
.ml-ooo-banner {
  position: fixed; left: 50%; bottom: 40px; transform: translateX(-50%); z-index: 60;
  display: flex; align-items: center; gap: 10px; padding: 8px 16px; max-width: calc(100% - 32px);
  background: color-mix(in srgb, var(--accent) 10%, var(--surface)); color: var(--ink); font-size: 12.5px;
  border: 1px solid var(--line); border-radius: 999px; box-shadow: 0 6px 18px rgba(0, 0, 0, 0.14);
}
.ml-ooo-banner button {
  border: 0; background: none; color: var(--accent-text); font: inherit; font-weight: 600;
  cursor: pointer; padding: 0; margin-left: auto;
}
.ml-ooo-toggle { display: flex; align-items: center; gap: 8px; font-size: 12.5px; margin: 10px 0; cursor: pointer; }
.ml-ooo-toggle input { margin: 0; }
.ml-account-list { list-style: none; margin: 0; padding: 0; display: grid; gap: 6px; }
.ml-account-row { display: flex; align-items: center; gap: 10px; padding: 8px 10px; border: 1px solid var(--line-soft); border-radius: var(--r-2); }
.ml-account-words { flex: 1; min-width: 0; display: grid; }
.ml-account-words strong { font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-account-words small { color: var(--ink-3); font-size: 12px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-ooo-where { display: grid; gap: 6px; margin: 4px 0 10px; padding: 0; border: 0; }
.ml-ooo-where legend { padding: 0; margin-bottom: 4px; font-size: 12.5px; color: var(--ink-2); }
.ml-ooo-way { display: flex; align-items: center; gap: 10px; padding: 8px 10px; border: 1px solid var(--line-soft); border-radius: var(--r-2); cursor: pointer; }
.ml-ooo-way input { margin: 0; }
.ml-ooo-way span { display: grid; }
.ml-ooo-way small { color: var(--ink-3); font-size: 12px; }
.ml-ooo-way:has(input:disabled) { opacity: 0.65; cursor: default; }

/* an Outbox item's own actions -------------------------------------------- */
.ml-outbox-actions { display: flex; gap: 6px; flex-wrap: wrap; }

/* the signature editor, and a rich editor's link row ---------------------- */
.ml-signature-tools { margin-bottom: 6px; flex-wrap: wrap; }
.ml-signature-colour { width: 18px; height: 18px; border-radius: 50%; border: 1px solid var(--line); cursor: pointer; padding: 0; margin: 0 2px; }
.ml-signature-editor { min-height: 132px; max-height: 260px; overflow: auto; padding: 8px 10px; line-height: 1.5; white-space: normal; cursor: text; }
.ml-signature-editor:empty::before { content: attr(data-placeholder); color: var(--ink-3); }
.ml-signature-editor img { max-width: 100%; }
.ml-linkrow { display: flex; gap: 6px; align-items: center; margin: 0 0 6px; }
.ml-linkrow .rw-input { flex: 1; min-width: 0; }

/* junk: the reading pane's note, and Junk Email Options ------------------- */
.ml-junk-note {
  display: flex; align-items: center; gap: 10px; margin: 10px 0 0; padding: 8px 12px;
  border: 1px solid var(--line); border-radius: var(--r-2); background: var(--surface-2, var(--accent-soft));
  font-size: 12.5px; color: var(--ink);
}
.ml-junk-note > span { flex: 1; min-width: 0; }
.ml-junk-levels { display: flex; flex-direction: column; gap: 4px; margin-bottom: 12px; }
.ml-junk-level { display: flex; align-items: flex-start; gap: 10px; padding: 7px 10px; border-radius: var(--r-2); cursor: pointer; font-size: 12.5px; }
.ml-junk-level.on { background: var(--accent-soft); }
.ml-junk-level input { margin: 2px 0 0; }
.ml-junk-level > span { display: flex; flex-direction: column; gap: 1px; }
.ml-junk-learned { display: flex; align-items: center; gap: 12px; padding: 8px 10px; border: 1px solid var(--line); border-radius: var(--r-2); font-size: 12.5px; color: var(--ink-2); }
.ml-junk-learned > span { flex: 1; min-width: 0; }
.ml-junk-safe, .ml-junk-blocked, .ml-junk-recipients, .ml-junk-tlds { width: 100%; resize: vertical; font: inherit; font-size: 12.5px; }
.ml-junk-for { margin-bottom: 8px; }
.ml-junk-encodings { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 4px 12px; font-size: 12.5px; }
.ml-junk-encoding { display: flex; align-items: center; gap: 6px; cursor: pointer; }
`;

/** Injected once, rather than per render of a large tree. */
export function installStyles() {
  if (typeof document === 'undefined' || document.getElementById('rutba-mail-css')) return;
  const style = document.createElement('style');
  style.id = 'rutba-mail-css';
  style.textContent = CSS;
  document.head.appendChild(style);
}
