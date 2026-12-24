// Addresses as a header writes them: a list read into names and addresses, and
// one mailbox written back. Here in the core shell, with no imports, so that
// every app reads and writes them by one rule: Mail through @rutba/mailbox,
// which exports them as before, and apps that work without Mail installed.

/**
 * Read an address list: `"Name" <a@b.c>, c@d.e, team: f@g.h;`.
 *
 * One pass that knows what RFC 5322 does: quoted strings and comments (nested,
 * with escapes) hold anything, so only a `<` outside them opens an address,
 * only a `>` outside a quoted local part closes it, and only a `,` or `;`
 * outside them separates. A domain literal `[…]` holds anything too, and a
 * group `name: a, b;` gives its members. `decode` reads the encoded words of
 * a name (Mail passes its own); it runs after the split, never before.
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
export function readAddresses(value, decode = (words) => words) {
  if (!value) return [];
  const text = String(value);
  const out = [];
  let held = [];
  let group = null; // { name, first } while between `name:` and its `;`
  let raw; let started; let hasAt; let phrase; let comments; let angle; let inAngle; let before; let broken;

  const start = () => { raw = ''; started = false; hasAt = false; phrase = []; comments = []; angle = null; inAngle = false; before = null; broken = false; };

  /** What has been read of this entry, and what is asked of it at every colon, noted as it comes. */
  const take = (piece) => {
    raw += piece;
    started ||= /\S/.test(piece);
    hasAt ||= piece.includes('@');
  };

  const add = (name, address) => {
    const said = decode(name).replace(/^"(.*)"$/s, '$1').trim();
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
      const last = lastAddress(whole);
      if (last) add(last.name, last.address);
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
      take(span);
      if (to < 0) { broken = true; break; }
      push(c === '"' ? { raw: span, quoted: span.slice(1, -1).replace(/\\(.)/gs, '$1') } : { text: span });
      i = to;
    } else if (c === '(') {
      const { to, words } = comment(i);
      take(text.slice(i, to < 0 ? text.length : to + 1));
      if (to < 0) { broken = true; break; }
      if (angle === null) comments.push(words);
      push({ comment: words });
      i = to;
    } else if (inAngle) {
      take(c);
      if (c === '>') inAngle = false;
      else angle += c;
    } else if (c === ',' || c === ';') {
      end(c);
      if (c === ';') group = null;
    } else if (c === ':' && !group && angle === null && started && !hasAt) {
      flushHeld();
      group = { name: nameOf(phrase), gap: /\s/.test(text[i + 1] || '') ? ' ' : '', first: out.length };
      start();
    } else {
      take(c);
      if (c === '<' && angle === null) { before = phrase.slice(); angle = ''; inAngle = true; }
      else push({ text: c });
    }
  }
  const unclosedEmpty = group && out.length === group.first && !started && !held.length;
  end(null);
  flushHeld();
  // A group ends in `;`. Without one, the "group" was a colon in a name.
  if (group) {
    const first = out[group.first];
    if (unclosedEmpty) out.push({ name: null, address: `${group.name}:`, display: `${group.name}:` });
    else if (first?.name && first.display !== first.address) {
      first.name = `${decode(group.name)}:${group.gap}${first.name}`;
      first.display = `${first.name} <${first.address}>`;
    }
  }
  return out;
}

/** The one `<…>` a broken entry ends in, and the name before it, or null. */
function lastAddress(whole) {
  const open = whole.indexOf('<');
  if (open < 0 || !whole.endsWith('>')) return null;
  const address = whole.slice(open + 1, -1);
  const at = address.indexOf('@', 1);
  if (at < 0 || at === address.length - 1 || /[<>\s"()]/.test(address)) return null;
  return { name: whole.slice(0, open), address };
}

/** An address without the old route some mail wrote in front of it (`<@a,@b:c@d>`). */
const routeless = (address) => address.trim().replace(/^@[^:]*:/, '');

/**
 * A name as a header can carry it: in quotes when it holds anything but plain
 * words. A quote mark or a backslash in it is left out, as addressLine in the
 * main process leaves them out, rather than escaped and read back doubled.
 */
function quotedName(name) {
  const n = String(name || '').replace(/[\r\n]+/g, ' ').replace(/["\\]/g, '').trim();
  if (!n) return '';
  if (/^[A-Za-z0-9!#$%&'*+/=?^_`{|}~ .-]+$/.test(n) && !/^\.|\.$/.test(n)) return n;
  return `"${n}"`;
}

/** One mailbox as it is written, the name quoted when anything in it could be read as more than a name. */
export const writeMailbox = (name, address) => (name ? `${quotedName(name)} <${address}>` : address);
