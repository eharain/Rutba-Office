// The open message, on paper.
//
// What prints is what the reading pane shows: who it is from and to, when,
// what is attached, and the body. The same rules hold as on the screen:
//
// - a message shown as plain text prints as plain text;
// - remote pictures print only when the pane shows them ("show" pressed, or
//   the message opens with Safety off, when a hidden one stays held), and
//   the page's policy fetches nothing else either way (print-page.js); when
//   shown, each is fetched once for the print (webPictures) and the page draws
//   the held copy, so counting, page one and the print are one open each, not
//   several (B13); a picture left out is said on the paper;
// - the only pictures of Office's own that a message draws are the ones it
//   carries, held by the main process: an address of a file on this computer
//   written by the sender draws nothing, and is not read as one;
// - with Safety on, a link prints as its words: the PDF a print can be saved
//   as carries no address to click, as none can be copied from the screen.
//
// The body is the sender's HTML, so it is kept apart from the heading: it is
// written into a shadow tree of its own, where its styles reach nothing but
// itself. A message cannot restyle or hide the lines that say who sent it.
// The hidden window runs no script, whatever the message holds.

import { t, tn, numberTag } from '@rutba/office-ui/messages';
import { pageHtml, esc, sizeWords } from '../../print-page.js';
import { BLOCKED_NOTE, stripTags, unsafeDecrypted } from './parts.js';
import { holdHiddenPictures } from './pictures.js';

/**
 * How a message is shown, as the reading pane shows it: the pane's remote, safe and plain, and a message
 * decrypted but not signed by anyone known as plain text with nothing fetched, whichever message of a
 * conversation it is (R3). `remote` here is whether any picture is fetched; `safe`, that hidden ones are not.
 */
const shownAs = (message, { remote = false, safe = false, plain = false }) => {
  const guarded = unsafeDecrypted(message?.smime);
  return { remote: Boolean(remote || safe) && !guarded, safe: Boolean(safe) && !remote && !guarded, plain: Boolean(plain) || guarded };
};

const person = (p) => (p?.name && p?.address ? `${p.name} <${p.address}>` : p?.name || p?.address || '');
const people = (list) => (list || []).map(person).filter(Boolean).join(', ');

/** When the message was sent, in full, in the window's language and digits. */
export function sentWords(date, tag = numberTag()) {
  if (!date) return '';
  const d = new Date(date);
  if (Number.isNaN(d.getTime())) return '';
  try {
    return d.toLocaleString(tag, { dateStyle: 'full', timeStyle: 'short' });
  } catch {
    return d.toLocaleString(undefined, { dateStyle: 'full', timeStyle: 'short' });
  }
}

const REMOTE_IMG = /(<img\b[^<>]*?\bsrc=)(["'])(https?:[^"']*)\2/gi;
const blockedOf = (html) => html.split(`data-${BLOCKED_NOTE}=`).length - 1;
const unescapeAmp = (url) => url.replace(/&amp;/g, '&');

/** The web addresses of the pictures a message's body draws: what Mail fetches once for its print. */
export function remotePictureUrls(message, { safe = false } = {}) {
  const out = new Set();
  const html = safe ? holdHiddenPictures(message?.html) : String(message?.html || '');
  for (const m of html.matchAll(REMOTE_IMG)) if (/^https:/i.test(m[3])) out.add(unescapeAmp(m[3]));
  return [...out];
}

/**
 * The body as it prints: the sender's HTML with its inline pictures drawn
 * from where the main process holds them, remote pictures left out unless
 * shown (a hidden one even then when `safe`), and links as words unless `links`. A closing template tag in the
 * message is written as text, so nothing in it leaves the tree it is drawn in.
 */
export function messagePrintBody(message, { remote = false, safe = false, plain = false, links = false, held = null } = {}) {
  let html = plain ? '' : String(message?.html || '');
  if (!html) {
    const text = message?.text || (plain ? stripTags(message?.html || '') : '');
    return `<pre class="plain">${esc(text)}</pre>`;
  }
  // An address of Office's own that the sender wrote is theirs, not ours: its slashes are written as
  // a reference, so the words read the same and the main process finds no file named in the page.
  html = html.replace(/rutba:\/\//gi, 'rutba:&#47;/');
  for (const [cid, url] of Object.entries(message.inlineUrls || {})) html = html.split(`cid:${cid}`).join(url);
  // The closing tags the page puts after it, so a tag the message leaves open is read as it will be.
  if (safe && !remote) html = holdHiddenPictures(`${html}</template></div>`).slice(0, -'</template></div>'.length);
  if (!remote && !safe) html = html.replace(REMOTE_IMG, `$1$2$2 data-${BLOCKED_NOTE}=$2$3$2`);
  else if (held) {
    // Each picture from the web as the copy fetched once for this print; one that could not be fetched is left out.
    html = html.replace(REMOTE_IMG, (all, open, q, url) => {
      const copy = held[unescapeAmp(url)];
      return copy ? `${open}${q}${copy}${q}` : `${open}${q}${q} data-${BLOCKED_NOTE}=${q}${url}${q}`;
    });
  }
  if (!links) {
    const HREF = /(<(?:a|area)\b[^<>]*?)\s+href\s*=\s*(?:"[^"]*"|'[^']*'|[^\s<>]+)/gi;
    let was;
    do {
      was = html;
      html = html.replace(HREF, '$1');
    } while (html !== was);
  }
  return html.replace(/<\/(template)/gi, '&lt;/$1');
}

const BODY_CSS = `
  :host { display: block; font: 10.5pt/1.5 "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif; color: #111; overflow-wrap: anywhere; }
  img { max-width: 100%; height: auto; }
  pre.plain { white-space: pre-wrap; font: inherit; margin: 0; }
  blockquote { margin: 0 0 0 12px; padding-left: 12px; border-left: 3px solid #d5d9e0; color: #5b626d; }
  a { color: #1a56c4; }
  table { max-width: 100%; }
`;

const CSS = `
  .head { margin: 0 0 4mm; padding-bottom: 3mm; border-bottom: 0.3mm solid #9aa0a6; break-inside: avoid; }
  .who th { text-align: start; vertical-align: top; font-weight: 600; color: #444; padding: 0.4mm 4mm 0.4mm 0; white-space: nowrap; }
  .who td { vertical-align: top; padding: 0.4mm 0; }
  .note { margin: 2mm 0 0; font-size: 9pt; color: #555; }
`;

/**
 * One message as it prints: its heading (subject, who, when, what is attached, and a line when pictures
 * from the web are left out) and its body in a tree of its own. `remote`, `plain`, `links` and `held`
 * as messagePrintHtml takes them.
 */
function messageSection(message, { remote: paneRemote = false, safe: paneSafe = false, plain: panePlain = false, links = false, held = null, tag = numberTag(), heading = 'h1' } = {}) {
  const { remote, safe, plain } = shownAs(message, { remote: paneRemote, safe: paneSafe, plain: panePlain });
  const subject = message?.subject || t('mail.no-subject');
  const attachments = (message?.attachments || []).filter((a) => !a.inline);
  const rows = [
    [t('common.from'), people(message?.from)],
    [t('common.to'), people(message?.to)],
    [t('common.cc'), people(message?.cc)],
    [t('common.bcc'), people(message?.bcc)],
    [t('common.date'), sentWords(message?.date, tag)],
    [t('common.attachments'), attachments.map((a) => `${a.filename || t('common.file')} (${sizeWords(a.size)})`).join(', ')],
  ].filter(([, value]) => value);
  const inner = messagePrintBody(message, { remote: remote && !safe, safe, plain, links, held });
  // Said on the paper, so a print with holes in it is not taken for the whole message.
  const blocked = blockedOf(inner);
  const note = !blocked ? '' : remote
    ? t('mail.print.some-pictures-web')
    : t('mail.print.pictures-web-not');
  return `<header class="head">
<${heading}>${esc(subject)}</${heading}>
<table class="who">${rows.map(([name, value]) => `<tr><th scope="row">${esc(name)}</th><td>${esc(value)}</td></tr>`).join('')}</table>
${note ? `<p class="note">${esc(note)}</p>` : ''}
</header>
<div class="msg"><template shadowrootmode="open"><style>${BODY_CSS}</style>${inner}</template></div>`;
}

/**
 * The page for the open message. `options` are the print dialog's (paper,
 * orientation, margins); `remote`, `safe`, `plain` and `links` are the reading
 * pane's own state (safe: pictures shown with hidden ones held; links: Safety is off); `held` the pictures from the web
 * fetched once for this print (webPictures), by address.
 */
export function messagePrintHtml(message, { options = {}, remote = false, safe = false, plain = false, links = false, held = null, lang = 'en', dir = 'ltr', tag = numberTag() } = {}) {
  const subject = message?.subject || t('mail.no-subject');
  const body = messageSection(message, { remote, safe, plain, links, held, tag });
  // With the pictures held, the page reaches nothing on the web.
  const shown = shownAs(message, { remote, safe, plain });
  return pageHtml({ title: subject, options, css: CSS, body, remote: shown.remote && !shown.plain && !held, files: false, lang, dir });
}

/**
 * A whole conversation, oldest first, each message under its own heading (B13). The message open in the
 * reading pane (`open`, its key) prints its pictures from the web as the pane shows them; the others print
 * none, since the pane has not been asked to show theirs, and their paper says so.
 */
export function conversationPrintHtml(messages, { open = null, keyOf = (m) => m?.id, options = {}, remote = false, safe = false, plain = false, links = false, held = null, lang = 'en', dir = 'ltr', tag = numberTag() } = {}) {
  const list = [...(messages || [])].filter(Boolean).sort((a, b) => (Date.parse(a.date) || 0) - (Date.parse(b.date) || 0));
  const first = list[0];
  const title = first?.subject || t('mail.no-subject');
  // Each message shown as the pane would show it (shownAs): one decrypted and not signed by anyone known prints plain, whichever it is.
  let reaches = false;
  const sections = list.map((m) => {
    const isOpen = keyOf(m) === open;
    const shown = shownAs(m, { remote: isOpen && remote, safe: isOpen && safe, plain });
    if (shown.remote && !shown.plain) reaches = true;
    return `<section class="one">${messageSection(m, { remote: isOpen && remote, safe: isOpen && safe, plain, links, held: isOpen ? held : null, tag, heading: 'h2' })}</section>`;
  });
  const lead = `<p class="count">${esc(tn(list.length, 'mail.print.conversation-count'))}</p>`;
  return pageHtml({ title, options, css: CSS + CONVERSATION_CSS, body: `<h1>${esc(title)}</h1>${lead}${sections.join('')}`, remote: reaches && !held, files: false, lang, dir });
}

const CONVERSATION_CSS = `
  .count { margin: 0 0 4mm; color: #555; }
  .one + .one { margin-top: 8mm; padding-top: 4mm; border-top: 0.6mm solid #9aa0a6; }
  .one h2 { font-size: 13pt; margin: 0 0 2mm; }
`;
