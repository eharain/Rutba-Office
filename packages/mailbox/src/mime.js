// Reading a message.
//
// RFC 5322 headers, RFC 2045 bodies, RFC 2047 encoded words and RFC 2231
// parameter continuations — the four specifications between a byte stream and
// something a person can read. All of it here, with no dependencies, because a
// mail client that cannot open a message without a package manager is not a
// mail client anyone can rely on in ten years.
//
// The parse is deliberately forgiving. Real mail is malformed constantly: bare
// line feeds where CRLF is required, a Content-Type with no boundary, a base64
// body with a stray space, headers in an encoding nobody declared. Every one of
// those has a sensible reading, and refusing the message is never it.

const CRLF = /\r\n|\r|\n/;

function toBytes(input) {
  if (typeof input === 'string') return new TextEncoder().encode(input);
  if (input instanceof Uint8Array) return input;
  if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  return new Uint8Array(input);
}

const latin1 = new TextDecoder('latin1');

/**
 * One byte per character, for the header block specifically.
 *
 * `TextDecoder('latin1')` is not actually Latin-1: the encoding standard
 * defines it as Windows-1252, which reads bytes 0x80-0x9F as the euro sign,
 * the curly quotes and their neighbours rather than as themselves. That is
 * fine for a body, which is never read back byte-for-byte, but it is fatal
 * here: `repairUtf8` below only recognises a raw UTF-8 header (RFC 6532,
 * no `=?charset?...?=`) by every one of its bytes still sitting at its own
 * character code, and a byte reported as U+20AC cannot be turned back into
 * 0x80. Decoding by hand keeps the round trip exact, the same fix `mbox.js`
 * makes for message bytes and for the same reason.
 */
function headerText(bytes) {
  let out = '';
  for (let i = 0; i < bytes.length; i += 8192) out += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
  return out;
}

/** Split a message into its raw header block and body bytes. */
export function splitMessage(input) {
  const bytes = toBytes(input);
  // The blank line that ends the headers, tolerating CRLF, LF and CR.
  for (let i = 0; i < bytes.length - 1; i++) {
    if (bytes[i] === 10 && bytes[i + 1] === 10) return { head: headerText(bytes.subarray(0, i)), body: bytes.subarray(i + 2) };
    if (bytes[i] === 13 && bytes[i + 1] === 10 && bytes[i + 2] === 13 && bytes[i + 3] === 10) {
      return { head: headerText(bytes.subarray(0, i)), body: bytes.subarray(i + 4) };
    }
  }
  return { head: headerText(bytes), body: new Uint8Array(0) };
}

/** Unfold and split header lines into ordered name/value pairs. */
export function parseHeaders(head) {
  const lines = head.split(CRLF);
  const out = [];
  for (const line of lines) {
    if (!line) continue;
    if (/^[ \t]/.test(line) && out.length) {
      out[out.length - 1].value += ` ${line.trim()}`;
      continue;
    }
    const at = line.indexOf(':');
    if (at < 0) continue;
    out.push({ name: line.slice(0, at).trim(), key: line.slice(0, at).trim().toLowerCase(), value: line.slice(at + 1).trim() });
  }
  const map = new Map();
  for (const h of out) {
    if (!map.has(h.key)) map.set(h.key, []);
    map.get(h.key).push(h.value);
  }
  return {
    list: out,
    get: (name) => map.get(String(name).toLowerCase())?.[0] ?? null,
    all: (name) => map.get(String(name).toLowerCase()) ?? [],
    has: (name) => map.has(String(name).toLowerCase()),
    map,
  };
}

function decodeCharset(bytes, charset) {
  const label = (charset || 'utf-8').toLowerCase().replace(/^["']|["']$/g, '');
  const aliases = { 'ks_c_5601-1987': 'euc-kr', 'gb2312': 'gbk', 'cp1252': 'windows-1252', 'unicode-1-1-utf-7': 'utf-8', 'iso-8859-8-i': 'iso-8859-8' };
  try {
    return new TextDecoder(aliases[label] || label, { fatal: false }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

export function decodeBase64(text) {
  const clean = String(text).replace(/[^A-Za-z0-9+/=]/g, '');
  const pad = clean.length % 4;
  const padded = pad ? clean + '='.repeat(4 - pad) : clean;
  try {
    const bin = typeof atob === 'function' ? atob(padded) : Buffer.from(padded, 'base64').toString('latin1');
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return new Uint8Array(0);
  }
}

export function decodeQuotedPrintable(text) {
  const s = String(text).replace(/=(?:\r\n|\n|\r)/g, ''); // soft line breaks
  const out = [];
  for (let i = 0; i < s.length; i++) {
    if (s[i] === '=' && i + 2 < s.length) {
      const hex = s.slice(i + 1, i + 3);
      if (/^[0-9a-fA-F]{2}$/.test(hex)) {
        out.push(parseInt(hex, 16));
        i += 2;
        continue;
      }
    }
    const code = s.charCodeAt(i);
    if (code > 255) {
      // A QP body that already contains decoded text — push its UTF-8 bytes.
      for (const b of new TextEncoder().encode(s[i])) out.push(b);
    } else out.push(code);
  }
  return new Uint8Array(out);
}

/**
 * Headers are read as one byte per character, because that is what the
 * specification says they are. Senders disagree: raw UTF-8 in a Subject is
 * technically illegal and completely routine, and a client that does not notice
 * shows "Invoice â€" September" where the sender wrote an em dash.
 *
 * The repair is safe because it is checked: the characters are turned back into
 * the bytes they came from and decoded strictly as UTF-8. Text that is not
 * valid UTF-8 throws and is left exactly as it was.
 */
// A character in the 0x80-0xFF range is the only reason to look closer.
function hasHighByte(text) {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0x80 && code <= 0xff) return true;
  }
  return false;
}

function repairUtf8(text) {
  if (!text || !hasHighByte(text)) return text;
  const bytes = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code > 0xff) return text; // already decoded characters; leave it alone
    bytes[i] = code;
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return text;
  }
}

/** RFC 2047: `=?utf-8?B?…?=` inside a header value. */
export function decodeWords(value) {
  if (!value) return '';
  if (!String(value).includes('=?')) return repairUtf8(String(value));
  return String(value)
    // Adjacent encoded words are one string; the space between them is not data.
    .replace(/(=\?[^?]+\?[bBqQ]\?[^?]*\?=)\s+(?==\?)/g, '$1')
    .replace(/=\?([^?]+)\?([bBqQ])\?([^?]*)\?=/g, (m, charset, enc, text) => {
      try {
        const bytes = enc.toLowerCase() === 'b'
          ? decodeBase64(text)
          : decodeQuotedPrintable(text.replace(/_/g, ' '));
        return decodeCharset(bytes, charset);
      } catch {
        return m;
      }
    });
}

/**
 * Parse a structured header value with parameters, handling RFC 2231
 * continuations and percent-encoding: `name*0*=utf-8''%E2%82%AC; name*1*=uro`.
 */
export function parseParameters(value) {
  const [head, ...rest] = String(value || '').split(';');
  const params = {};
  const continued = new Map();
  for (const chunk of rest) {
    const at = chunk.indexOf('=');
    if (at < 0) continue;
    let key = chunk.slice(0, at).trim().toLowerCase();
    let val = chunk.slice(at + 1).trim().replace(/^"(.*)"$/s, '$1');
    const m = /^([^*]+)\*(\d+)?(\*)?$/.exec(key);
    if (m) {
      const base = m[1];
      const idx = m[2] ? Number(m[2]) : 0;
      if (!continued.has(base)) continued.set(base, { parts: [], extended: false });
      // Kept as pairs and put in order later: name*4294967294=x as an array index walked four billion slots.
      continued.get(base).parts.push([idx, val]);
      // name*=charset''value is extended too, not only name*0*=: a filename
      // another client wrote that way arrived still percent-encoded.
      if (m[3] || m[2] === undefined) continued.get(base).extended = true;
      continue;
    }
    params[key] = val;
  }
  for (const [key, { parts, extended }] of continued) {
    let joined = parts.sort((a, b) => a[0] - b[0]).map((p) => p[1]).join('');
    if (extended) {
      const m = /^([^']*)'([^']*)'(.*)$/s.exec(joined);
      const charset = m ? m[1] : 'utf-8';
      const raw = m ? m[3] : joined;
      const bytes = new Uint8Array(
        [...raw.matchAll(/%([0-9a-fA-F]{2})|(.)/g)].map((x) => (x[1] ? parseInt(x[1], 16) : x[2].charCodeAt(0)))
      );
      joined = decodeCharset(bytes, charset);
    }
    params[key] = joined;
  }
  return { value: head.trim(), params };
}

/**
 * Read an address list: `"Name" <a@b.c>, c@d.e, team: f@g.h;`.
 *
 * One pass that knows what RFC 5322 does: quoted strings and comments (nested,
 * with escapes) hold anything, so only a `<` outside them opens an address,
 * only a `>` outside a quoted local part closes it, and only a `,` or `;`
 * outside them separates. A domain literal `[…]` holds anything too, and a
 * group `name: a, b;` gives its members. Encoded words are decoded after the
 * split, never before.
 *
 * Also forgiven, since people type it: a name with a comma in it and no quotes
 * ("Last, First <a@b.c>") is one recipient (B87). A semicolon always
 * separates.
 *
 * A quote, comment or literal never closed leaves no way to say where the
 * address is: the angle address is taken only when the text ends in the one
 * `<…>` it has; otherwise all of it stays as the address, which nothing
 * accepts as one.
 */
export function parseAddresses(value) {
  if (!value) return [];
  const text = String(value);
  const out = [];
  let held = [];
  let group = null; // { name, first } while between `name:` and its `;`
  let raw; let phrase; let comments; let angle; let inAngle; let before; let broken;

  const start = () => { raw = ''; phrase = []; comments = []; angle = null; inAngle = false; before = null; broken = false; };

  const add = (name, address) => {
    const said = decodeWords(name).replace(/^"(.*)"$/s, '$1').trim();
    const to = address.replace(/^mailto:/i, '').trim();
    if (!to && !said) return;
    out.push({ name: said || null, address: to, display: said ? `${said} <${to}>` : to });
  };

  /** The words of a name: quotes and escapes taken off, a comment kept unless it looks like an address. */
  const nameOf = (parts) => parts.map((p) => {
    if (p.quoted !== undefined) return p.quoted;
    if (p.comment !== undefined) return /[@<>]/.test(p.comment) ? '' : `(${p.comment})`;
    return p.text;
  }).join('').trim();

  const plain = (piece) => add('', piece);

  const flushHeld = () => { for (const word of held) plain(word); held = []; };

  const end = (sep) => {
    const whole = raw.trim();
    if (broken || inAngle) {
      flushHeld();
      const last = /^([^<]*)<([^<>\s"()]+@[^<>\s"()]+)>$/.exec(whole);
      if (last) add(last[1], last[2]);
      else if (whole) out.push({ name: null, address: whole, display: whole });
    } else if (angle !== null) {
      const words = nameOf(before);
      if (held.length && words) add(`${held.join(', ')}, ${words}`, routeless(angle));
      else { flushHeld(); add(words, routeless(angle)); }
      held = [];
    } else if (whole && sep === ',' && !/[@<>()]/.test(whole)) {
      held.push(nameOf(phrase));
    } else {
      flushHeld();
      // `a@b.c (A Person)` is the other legal shape.
      add(comments[0]?.trim() || '', phrase.map((p) => (p.comment !== undefined ? '' : p.raw ?? p.text)).join('').trim());
    }
    start();
  };

  /** Where the quoted string or domain literal opening at `i` closes, or -1. */
  const closing = (i, mark) => {
    for (let j = i + 1; j < text.length; j++) {
      if (text[j] === '\\') j++;
      else if (text[j] === mark) return j;
    }
    return -1;
  };

  /** The comment opening at `i`: where it closes (or -1) and the words in it. */
  const comment = (i) => {
    let depth = 0;
    let words = '';
    for (let j = i; j < text.length; j++) {
      const c = text[j];
      if (c === '\\') { words += text[++j] ?? ''; continue; }
      if (c === '(') { if (depth++ === 0) continue; } else if (c === ')' && --depth === 0) return { to: j, words };
      words += c;
    }
    return { to: -1, words };
  };

  /** Text of the piece being read: part of the address inside `<>`, else of the name. */
  const push = (part) => {
    if (inAngle) { if (part.comment === undefined) angle += part.raw ?? part.text; return; }
    if (angle !== null) return; // after the address, nothing counts
    const last = phrase[phrase.length - 1];
    if (part.text !== undefined && last?.text !== undefined) last.text += part.text;
    else phrase.push(part);
  };

  start();
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (c === '"' || c === '[') {
      const to = closing(i, c === '"' ? '"' : ']');
      const span = text.slice(i, to < 0 ? text.length : to + 1);
      raw += span;
      if (to < 0) { broken = true; break; }
      push(c === '"' ? { raw: span, quoted: span.slice(1, -1).replace(/\\(.)/gs, '$1') } : { text: span });
      i = to;
    } else if (c === '(') {
      const { to, words } = comment(i);
      raw += text.slice(i, to < 0 ? text.length : to + 1);
      if (to < 0) { broken = true; break; }
      if (angle === null) comments.push(words);
      push({ comment: words });
      i = to;
    } else if (inAngle) {
      raw += c;
      if (c === '>') inAngle = false;
      else angle += c;
    } else if (c === ',' || c === ';') {
      end(c);
      if (c === ';') group = null;
    } else if (c === ':' && !group && angle === null && raw.trim() && !raw.includes('@')) {
      flushHeld();
      group = { name: nameOf(phrase), gap: /\s/.test(text[i + 1] || '') ? ' ' : '', first: out.length };
      start();
    } else {
      raw += c;
      if (c === '<' && angle === null) { before = phrase.slice(); angle = ''; inAngle = true; }
      else push({ text: c });
    }
  }
  const unclosedEmpty = group && out.length === group.first && !raw.trim() && !held.length;
  end(null);
  flushHeld();
  // A group ends in `;`. Without one, the "group" was a colon in a name.
  if (group) {
    const first = out[group.first];
    if (unclosedEmpty) out.push({ name: null, address: `${group.name}:`, display: `${group.name}:` });
    else if (first?.name && first.display !== first.address) {
      first.name = `${decodeWords(group.name)}:${group.gap}${first.name}`;
      first.display = `${first.name} <${first.address}>`;
    }
  }
  return out;
}

/** An address without the old route some mail wrote in front of it (`<@a,@b:c@d>`). */
const routeless = (address) => address.trim().replace(/^@[^:]*:/, '');

function decodeBody(bytes, encoding) {
  const enc = (encoding || '7bit').toLowerCase().trim();
  if (enc === 'base64') return decodeBase64(latin1.decode(bytes));
  if (enc === 'quoted-printable') return decodeQuotedPrintable(latin1.decode(bytes));
  return bytes;
}

/** Find `--boundary` lines and slice the parts between them. */
function splitMultipart(bytes, boundary) {
  const marker = new TextEncoder().encode(`--${boundary}`);
  const positions = [];
  outer: for (let i = 0; i <= bytes.length - marker.length; i++) {
    // A boundary is only a boundary at the start of a line.
    if (i > 0 && bytes[i - 1] !== 10 && bytes[i - 1] !== 13) continue;
    for (let j = 0; j < marker.length; j++) if (bytes[i + j] !== marker[j]) continue outer;
    positions.push(i);
  }
  const parts = [];
  for (let k = 0; k < positions.length - 1; k++) {
    let start = positions[k] + marker.length;
    // Skip the CRLF that ends the boundary line.
    while (start < bytes.length && (bytes[start] === 13 || bytes[start] === 10)) start++;
    let end = positions[k + 1];
    while (end > start && (bytes[end - 1] === 13 || bytes[end - 1] === 10)) end--;
    parts.push(bytes.subarray(start, end));
  }
  return parts;
}

let partSeq = 0;

function parsePart(bytes, depth = 0, light = false) {
  const { head, body } = splitMessage(bytes);
  const headers = parseHeaders(head);
  const ctRaw = headers.get('content-type') || 'text/plain';
  const { value: mime, params } = parseParameters(ctRaw);
  const type = mime.toLowerCase();
  const encoding = headers.get('content-transfer-encoding') || '7bit';
  const dispRaw = headers.get('content-disposition') || '';
  const { value: disposition, params: dispParams } = parseParameters(dispRaw);
  const id = `p${++partSeq}`;

  const node = {
    id,
    type,
    charset: params.charset || null,
    encoding,
    disposition: (disposition || '').toLowerCase() || null,
    filename: decodeWords(dispParams.filename || params.name || '') || null,
    contentId: (headers.get('content-id') || '').replace(/^<|>$/g, '') || null,
    headers,
    size: body.length,
    children: [],
  };

  if (type.startsWith('multipart/') && depth < 24) {
    const boundary = params.boundary;
    if (boundary) {
      node.children = splitMultipart(body, boundary).map((p) => parsePart(p, depth + 1, light));
      return node;
    }
    // A multipart with no boundary: treat what is there as one text part rather
    // than showing the reader nothing.
    node.type = 'text/plain';
  }

  if (type === 'message/rfc822' && depth < 24) {
    node.children = [parsePart(decodeBody(body, encoding), depth + 1, light)];
    return node;
  }

  // Light: a part that is not text keeps its size, not its bytes (base64 is
  // four characters for every three bytes) - what an index or a list wants.
  if (light && !node.type.startsWith('text/')) {
    node.bytes = null;
    node.light = /base64/i.test(encoding) ? Math.floor((body.length * 3) / 4) : body.length;
    return node;
  }
  node.bytes = decodeBody(body, encoding);
  if (node.type.startsWith('text/')) node.text = decodeCharset(node.bytes, node.charset || 'utf-8');
  return node;
}

function collectText(node, out) {
  if (node.type === 'text/plain' && node.disposition !== 'attachment') out.plain.push(node.text || '');
  else if (node.type === 'text/html' && node.disposition !== 'attachment') out.html.push(node.text || '');
  for (const c of node.children) collectText(c, out);
  return out;
}

function collectAttachments(node, out = []) {
  const isAttachment =
    node.disposition === 'attachment' ||
    (node.filename && !node.type.startsWith('multipart/')) ||
    (node.contentId && !node.type.startsWith('text/') && !node.type.startsWith('multipart/')) ||
    // An invitation as Outlook sends it (iMIP): the calendar is an alternative
    // beside the text, with no file name, and is the invitation all the same.
    node.type === 'text/calendar';
  if (isAttachment && (node.bytes || node.light != null)) {
    out.push({
      id: node.id,
      filename: node.filename || (node.type === 'text/calendar' ? 'invite.ics' : `attachment-${out.length + 1}${extensionFor(node.type)}`),
      type: node.type,
      size: node.bytes ? node.bytes.length : node.light,
      contentId: node.contentId,
      inline: node.disposition === 'inline' || (!!node.contentId && node.disposition !== 'attachment'),
      bytes: node.bytes,
    });
  }
  for (const c of node.children) collectAttachments(c, out);
  return out;
}

function extensionFor(type) {
  const map = { 'application/pdf': '.pdf', 'image/png': '.png', 'image/jpeg': '.jpg', 'text/calendar': '.ics', 'message/rfc822': '.eml' };
  return map[type] || '';
}

/** The parts of S/MIME that carry the signature or the encrypted message. */
const SMIME_PARTS = /^application\/(x-)?pkcs7-(signature|mime)$/i;

/**
 * Parse a whole message.
 * @param {Uint8Array|string|Buffer} input raw RFC 5322 bytes
 * @param {{ light?: boolean }} [opts] `light`: attachments listed with their
 *   names and sizes but their bytes not decoded (for an index or a list)
 * @returns {object} a message the client can render without further work
 */
export function parseMessage(input, { light = false } = {}) {
  const bytes = toBytes(input);
  const root = parsePart(bytes, 0, light);
  const h = root.headers;
  // A signed or encrypted message (S/MIME) keeps the bytes it arrived as:
  // its signature is over them, and the parts parsed here are not them.
  const { params: ctParams } = parseParameters(h.get('content-type') || '');
  const smime = !light && ((root.type === 'multipart/signed' && /pkcs7-signature/i.test(ctParams.protocol || '')) || root.type === 'application/pkcs7-mime' || root.type === 'application/x-pkcs7-mime');
  const texts = collectText(root, { plain: [], html: [] });
  const attachments = collectAttachments(root);
  const date = h.get('date');
  const parsedDate = date ? new Date(date.replace(/\s*\([^)]*\)\s*$/, '')) : null;

  return {
    subject: decodeWords(h.get('subject') || ''),
    from: parseAddresses(h.get('from')),
    to: parseAddresses(h.get('to')),
    cc: parseAddresses(h.get('cc')),
    bcc: parseAddresses(h.get('bcc')),
    replyTo: parseAddresses(h.get('reply-to')),
    date: parsedDate && !Number.isNaN(parsedDate.getTime()) ? parsedDate.toISOString() : null,
    messageId: (h.get('message-id') || '').replace(/^<|>$/g, '') || null,
    inReplyTo: (h.get('in-reply-to') || '').replace(/^<|>$/g, '') || null,
    references: (h.get('references') || '').split(/\s+/).map((r) => r.replace(/^<|>$/g, '')).filter(Boolean),
    listId: h.get('list-id'),
    priority: h.get('x-priority') || h.get('importance') || null,
    text: texts.plain.join('\n').trim() || null,
    html: texts.html.join('\n').trim() || null,
    // A signed or encrypted message's signature, or its encrypted body, is
    // the message itself rather than something attached to it.
    attachments: attachments.filter((a) => (!a.inline || a.filename) && !(smime && SMIME_PARTS.test(a.type))),
    inlineImages: attachments.filter((a) => a.inline && a.contentId),
    headers: h.list,
    // The character sets it is written in — its text parts' and its
    // subject's and sender's encoded words — for the junk filter's Blocked
    // Encodings, since the parse tree itself is not kept.
    charsets: charsetsIn(root, h),
    structure: root,
    hasAttachments: attachments.some((a) => !a.inline && !(smime && SMIME_PARTS.test(a.type))),
    ...(smime ? { smimeRaw: bytes } : {}),
  };
}

/** The character sets a message's text parts and its subject and sender are written in, lower case. */
function charsetsIn(root, h) {
  const out = new Set();
  const walk = (node) => {
    if (node.charset && node.type.startsWith('text/')) out.add(String(node.charset).toLowerCase().replace(/^["']|["']$/g, ''));
    for (const c of node.children || []) walk(c);
  };
  walk(root);
  for (const name of ['subject', 'from']) {
    for (const m of String(h.get(name) || '').matchAll(/=\?([^?*]+)(?:\*[^?]*)?\?[bqBQ]\?/g)) out.add(m[1].toLowerCase());
  }
  return [...out];
}

/** Everything but the bytes — for a message list that must stay light. */
export function summarize(message, extra = {}) {
  return {
    subject: message.subject || '(no subject)',
    from: message.from[0] || null,
    to: message.to,
    date: message.date,
    messageId: message.messageId,
    preview: (message.text || stripHtml(message.html || '')).replace(/\s+/g, ' ').slice(0, 220),
    hasAttachments: message.hasAttachments,
    attachmentCount: message.attachments.length,
    ...extra,
  };
}

/** The names Windows keeps for its devices, with or without an extension. */
const DEVICE_NAMES = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\..*)?$/i;

/**
 * A name an attachment can be saved under, on any of the three systems.
 *
 * The filename in a message is the sender's choice and arrives as written.
 * `..\..\AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Startup\run.bat`
 * is a filename parameter like any other, and joined to the folder a person
 * picked for Save All it wrote outside that folder. Only the last part of
 * the name is kept, the characters no system accepts become `_`, trailing
 * dots and spaces go (Windows drops them and then cannot find the file), and
 * a device name such as `CON.txt` is made an ordinary one.
 */
/**
 * The extension an attachment is opened under, lower case, letters and
 * digits only. A sender names the file, so the name can end "exe " or
 * "exe::$DATA": Windows drops the space and the stream name when it makes the
 * file, so the program ran while the check for a program saw some other
 * word. Whatever follows the first character that cannot be in an extension
 * is not part of it.
 */
export function attachmentExtension(name) {
  const last = String(name ?? '').split('.').pop();
  return (/^[A-Za-z0-9_~+-]*/.exec(last)[0] || '').toLowerCase();
}

export function attachmentFileName(name, fallback = 'attachment') {
  let base = String(name ?? '').split(/[\\/]/).pop()
    .replace(/[<>:"|?*\u0000-\u001f\u007f]/g, '_')
    .replace(/[. ]+$/, '')
    .trim();
  if (!base || /^\.+$/.test(base)) return fallback;
  if (DEVICE_NAMES.test(base)) base = `_${base}`;
  if (base.length > 200) {
    const dot = base.lastIndexOf('.');
    const ext = dot > 0 && base.length - dot <= 16 ? base.slice(dot) : '';
    base = base.slice(0, 200 - ext.length) + ext;
  }
  return base;
}

/**
 * HTML with its script and style blocks taken out, in one pass. A block with
 * no end drops the rest of the text. The lazy pattern this replaces started
 * a fresh scan to the end of the message at every unclosed "<script", which
 * took minutes on a megabyte of them.
 */
export function withoutBlocks(html) {
  const text = String(html || '');
  const open = /<(script|style)\b/gi;
  let out = '';
  let at = 0;
  for (let m = open.exec(text); m; m = open.exec(text)) {
    out += `${text.slice(at, m.index)} `;
    const close = new RegExp(`</${m[1]}\\s*>`, 'gi');
    close.lastIndex = m.index;
    const end = close.exec(text);
    at = end ? end.index + end[0].length : text.length;
    open.lastIndex = at;
  }
  return out + text.slice(at);
}

/** A plain-text shadow of an HTML body, for previews and search. */
export function stripHtml(html) {
  // Tags are matched as "<", then anything that is not "<" or ">", then ">":
  // a run of "<" with no ">" cost a scan to the end for each one.
  return withoutBlocks(html)
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^<>]*>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#(\d+);/g, (m, d) => String.fromCharCode(Number(d)))
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export { decodeCharset, toBytes };
