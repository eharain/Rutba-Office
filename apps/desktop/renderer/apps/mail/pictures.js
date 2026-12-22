// Which of a message's pictures from the web are fetched, and which hidden
// ones stay held (Mail 2.30).
//
//   'none'  nothing from the web: how a message opens.
//   'safe'  a message opening with Safety off, not in Junk: its pictures, but
//           not a hidden one, which is there only to say it was opened.
//   'all'   "show" was pressed.
//
// A hidden picture is one its own tag says nobody will see: a width or height
// of one pixel or less, or a style that hides it. A picture hidden only by a
// stylesheet or by a box around it, and one that says nothing about its size,
// cannot be told from here and is fetched with the rest.

/** Which state a message is drawn in. `guarded`: decrypted, and not signed by anyone trusted. */
export function pictureState({ remote = false, safety = true, junk = false, guarded = false } = {}) {
  if (guarded) return 'none';
  if (remote) return 'all';
  return !safety && !junk ? 'safe' : 'none';
}

/** The mark a tag carries once something in it is held, which the reading pane counts. */
export const HELD_MARK = 'data-held-pixel';

const isSpace = (c) => c === ' ' || c === '\n' || c === '\t' || c === '\r' || c === '\f';
const isLetter = (c) => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');

/** A start or end tag whose name begins at `at`, read as a browser reads it; null when the page ends inside it. */
function readTag(html, at) {
  const n = html.length;
  let p = at;
  while (p < n && !isSpace(html[p]) && html[p] !== '/' && html[p] !== '>') p += 1;
  const name = html.slice(at, p).toLowerCase();
  const nameEnd = p;
  const attrs = [];
  for (;;) {
    while (p < n && (isSpace(html[p]) || html[p] === '/')) p += 1;
    if (p >= n) return null;
    if (html[p] === '>') return { name, nameEnd, attrs, end: p + 1 };
    const start = p;
    p += 1; // The first character is the name's, whatever it is.
    while (p < n && !isSpace(html[p]) && html[p] !== '/' && html[p] !== '>' && html[p] !== '=') p += 1;
    const attr = { name: html.slice(start, p).toLowerCase(), start, stop: p, value: '', from: -1, to: -1 };
    while (p < n && isSpace(html[p])) p += 1;
    if (html[p] === '=') {
      p += 1;
      while (p < n && isSpace(html[p])) p += 1;
      const quote = html[p];
      if (quote === '"' || quote === "'") {
        const close = html.indexOf(quote, p + 1);
        if (close < 0) return null;
        attr.from = p + 1;
        attr.to = close;
        p = close + 1;
      } else {
        attr.from = p;
        while (p < n && !isSpace(html[p]) && html[p] !== '>') p += 1;
        attr.to = p;
      }
      attr.value = html.slice(attr.from, attr.to);
    }
    attrs.push(attr);
  }
}

/** Elements whose content is text, not tags, outside a drawing or a formula. */
const TEXT_ONLY = ['style', 'xmp', 'iframe', 'noembed', 'noframes', 'script', 'textarea', 'title'];

/**
 * The start tags of a page. `textOnly`: the content of a style and its like is
 * text, as in a web page; off, it is read as tags and comments, as inside a
 * drawing. A browser reads one way or the other by where it is, so both are
 * read and what either finds is held: at worst a picture too many.
 */
function* startTags(html, textOnly) {
  const n = html.length;
  const commentEnd = /--!?>/g;
  const closers = new Map();
  let i = 0;
  const past = (mark, from) => {
    const at = html.indexOf(mark, from);
    return at < 0 ? n : at + mark.length;
  };
  while (i < n) {
    const lt = html.indexOf('<', i);
    if (lt < 0) return;
    const c = html[lt + 1];
    if (c === '!') {
      if (html.startsWith('<!--', lt)) {
        if (html[lt + 4] === '>') i = lt + 5;
        else if (html.startsWith('->', lt + 4)) i = lt + 6;
        else {
          commentEnd.lastIndex = lt + 4;
          i = commentEnd.exec(html) ? commentEnd.lastIndex : n;
        }
      } else if (!textOnly && html.startsWith('<![CDATA[', lt)) i = past(']]>', lt + 9);
      else i = past('>', lt + 2);
    } else if (c === '?') i = past('>', lt + 2);
    else if (c === '/') {
      if (isLetter(html[lt + 2] || '')) {
        const tag = readTag(html, lt + 2);
        if (!tag) return;
        i = tag.end;
      } else i = past('>', lt + 2);
    } else if (isLetter(c || '')) {
      const tag = readTag(html, lt + 1);
      if (!tag) return;
      yield tag;
      i = tag.end;
      if (textOnly && tag.name === 'plaintext') return;
      if (textOnly && TEXT_ONLY.includes(tag.name)) {
        let close = closers.get(tag.name);
        if (!close) closers.set(tag.name, (close = new RegExp(`</${tag.name}(?=[\\t\\n\\f\\r />])`, 'gi')));
        close.lastIndex = i;
        const found = close.exec(html);
        if (!found) return;
        i = found.index;
      }
    } else i = lt + 1;
  }
}

const NAMED = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", colon: ':', semi: ';', sol: '/' };
/** An attribute's value with its character references read. */
const decoded = (value) => value.replace(/&(#[xX][0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);?/g, (all, ref) => {
  if (ref[0] !== '#') return Object.hasOwn(NAMED, ref) ? NAMED[ref] : all;
  const code = /^#[xX]/.test(ref) ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10);
  return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : all;
});

/** An address Office itself holds, or one carried in the page: nothing is asked of the web for it. */
const LOCAL = /^[\t\n\f\r ]*(data|cid|blob|rutba):/i;

/** A width or height attribute of one pixel or less; a share of the box around it is not one. */
function tinyAttribute(value) {
  if (value === undefined) return false;
  const found = /^[\t\n\f\r ]*\+?([0-9]+(\.[0-9]*)?|\.[0-9]+)/.exec(value);
  return Boolean(found) && value[found[0].length] !== '%' && Number(found[1]) <= 1;
}

const ZERO = /^[+-]?(0+(\.0*)?|\.0+)([a-z]+|%)?$/;
const ONE_PIXEL = /^(0*\.[0-9]+|0*1(\.0*)?)px$/;
const tinyLength = (value) => value !== undefined && (ZERO.test(value) || ONE_PIXEL.test(value));

/** What a style attribute says about being seen: hidden outright, or a pixel wide or high. */
function styleSays(style) {
  const said = new Map();
  for (const part of style.replace(/\/\*[\s\S]*?(\*\/|$)/g, ' ').split(';')) {
    const at = part.indexOf(':');
    if (at < 0) continue;
    said.set(part.slice(0, at).trim().toLowerCase(), part.slice(at + 1).trim().toLowerCase().replace(/!\s*important$/, '').trim());
  }
  return {
    unseen: said.get('display') === 'none' || /^(hidden|collapse)$/.test(said.get('visibility') || '') || ZERO.test(said.get('opacity') || ''),
    narrow: tinyLength(said.get('width')) || tinyLength(said.get('max-width')),
    low: tinyLength(said.get('height')) || tinyLength(said.get('max-height')),
  };
}

/** The attributes of a picture that fetch it, and the name each takes while held. */
const HELD_AS = { src: 'data-blocked-pixel', srcset: 'data-blocked-set', href: 'data-blocked-link', 'xlink:href': 'data-blocked-link', background: 'data-blocked-back', poster: 'data-blocked-poster' };

/** A url() in a style that asks the web for something. */
const WEB_URL = /url\((?!\s*(["']|&quot;|&#0*39;|&#0*34;)?\s*(data|cid|blob|rutba):)/gi;

/**
 * The page with every hidden picture's address set aside, so it is not
 * fetched. A `source` loses its choices whatever its size, since the picture
 * it stands in for is drawn without them and may be a hidden one.
 */
export function holdHiddenPictures(page) {
  const html = String(page || '');
  const edits = new Map();
  const edit = (from, to, text) => { if (!edits.has(from)) edits.set(from, { from, to, text }); };
  const hold = (attr) => edit(attr.start, attr.stop, HELD_AS[attr.name]);
  const fetches = (attr) => attr.value.trim() !== '' && !LOCAL.test(decoded(attr.value));

  for (const textOnly of [true, false]) {
    for (const tag of startTags(html, textOnly)) {
      // The first of a name is the one a browser uses.
      const first = (name) => tag.attrs.find((a) => a.name === name);
      const value = (name) => { const a = first(name); return a ? decoded(a.value) : undefined; };
      if (tag.name === 'source') {
        for (const attr of tag.attrs) if (attr.name === 'srcset') hold(attr);
        continue;
      }
      const picture = tag.name === 'img' || tag.name === 'image' || (tag.name === 'input' && String(value('type') || '').trim().toLowerCase() === 'image');
      const style = styleSays(value('style') || '');
      const narrow = style.narrow || tinyAttribute(value('width'));
      const low = style.low || tinyAttribute(value('height'));
      // A table cell a pixel high grows with what is in it, so only a picture is hidden by one side alone.
      if (!(style.unseen || (picture ? narrow || low : narrow && low))) continue;
      const names = picture ? ['src', 'srcset', 'background', ...(tag.name === 'image' ? ['href', 'xlink:href'] : [])] : ['background', 'poster'];
      let held = false;
      // Every attribute of the name: with the first set aside, a second would take its place.
      for (const name of names) {
        const same = tag.attrs.filter((a) => a.name === name);
        if (!same.some(fetches)) continue;
        same.forEach(hold);
        held = true;
      }
      for (const attr of tag.attrs) {
        if (attr.name !== 'style' || attr.from < 0) continue;
        const without = attr.value.replace(WEB_URL, 'blocked(');
        if (without !== attr.value) { edit(attr.from, attr.to, without); held = true; }
      }
      if (held) edit(tag.nameEnd, tag.nameEnd, ` ${HELD_MARK}`);
    }
  }

  let out = '';
  let done = 0;
  for (const { from, to, text } of [...edits.values()].sort((a, b) => a.from - b.from)) {
    if (from < done) continue;
    out += html.slice(done, from) + text;
    done = to;
  }
  return out + html.slice(done);
}
