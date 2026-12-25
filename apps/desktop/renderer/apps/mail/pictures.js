// Which of a message's pictures from the web are fetched, and which hidden
// ones stay held (Mail 2.30).
//
//   'none'  nothing from the web: how a message opens.
//   'safe'  a message opening with Safety off, not in Junk: its pictures, but
//           not a hidden one, which is there only to say it was opened.
//   'all'   "show" was pressed.
//
// A hidden picture is one nobody will see: a width or height of one pixel or
// less, or a style that hides it, said by its own tag, by the message's
// stylesheet (styles.js) or by a box around it. A picture that says nothing
// about its size cannot be told until it is fetched, so it is held when its
// address is one that only counts who opened the message.
//
// What cannot be told from here is fetched with the rest: a picture with no
// size at an address that says nothing, one moved out of sight or covered, and
// one hidden by a rule for some widths of window only.

import { createRules, declarationsOf, cascade, saysHidden, stylesOf } from './styles.js';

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

/** What the two readings below part over: a page with none of it is the same both ways, and is read once. */
const READ_TWO_WAYS = new RegExp(`<(${TEXT_ONLY.join('|')}|plaintext|!\\[CDATA\\[)`, 'i');

/**
 * The tags of a page, an end tag with `closing`, and with `text` where the
 * words of a style begin and end. `textOnly`: the content of a style and its like is
 * text, as in a web page; off, it is read as tags and comments, as inside a
 * drawing. A browser reads one way or the other by where it is, so both are
 * read and what either finds is held: at worst a picture too many.
 */
function* tagsOf(html, textOnly) {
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
        yield { ...tag, closing: true };
        i = tag.end;
      } else i = past('>', lt + 2);
    } else if (isLetter(c || '')) {
      const tag = readTag(html, lt + 1);
      if (!tag) return;
      i = tag.end;
      if (!(textOnly && TEXT_ONLY.includes(tag.name))) yield tag;
      if (textOnly && tag.name === 'plaintext') return;
      if (textOnly && TEXT_ONLY.includes(tag.name)) {
        let close = closers.get(tag.name);
        if (!close) closers.set(tag.name, (close = new RegExp(`</${tag.name}(?=[\\t\\n\\f\\r />])`, 'gi')));
        close.lastIndex = i;
        const found = close.exec(html);
        yield { ...tag, text: { from: i, to: found ? found.index : n } };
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

/** The attributes of a picture that fetch it, and the name each takes while held. */
const HELD_AS = { src: 'data-blocked-pixel', srcset: 'data-blocked-set', href: 'data-blocked-link', 'xlink:href': 'data-blocked-link', background: 'data-blocked-back', poster: 'data-blocked-poster' };

/** A url() in a style that asks the web for something. */
const WEB_URL = /url\((?!\s*(["']|&quot;|&#0*39;|&#0*34;)?\s*(data|cid|blob|rutba):)/gi;

/** Elements with no end tag: nothing is inside them. */
const VOID = new Set(['area', 'base', 'basefont', 'bgsound', 'br', 'col', 'embed', 'frame', 'hr', 'image', 'img', 'input', 'keygen', 'link', 'meta', 'param', 'source', 'track', 'wbr']);
/** Marks of looks (bold, a link): one is closed by its own end tag alone, and goes on past the end of a box it was opened in. */
const LOOKS = new Set(['a', 'b', 'big', 'code', 'em', 'font', 'i', 'nobr', 's', 'small', 'strike', 'strong', 'tt', 'u']);
/** Boxes that end an open paragraph. */
const BLOCKS = new Set(['address', 'article', 'aside', 'blockquote', 'center', 'details', 'dialog', 'dir', 'div', 'dl', 'dd', 'dt', 'fieldset', 'figcaption', 'figure', 'footer', 'form', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'header', 'hgroup', 'hr', 'li', 'main', 'menu', 'nav', 'ol', 'p', 'pre', 'search', 'section', 'summary', 'table', 'ul', 'xmp']);
const HEADINGS = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6'];
const CELLS = ['td', 'th', 'caption'];
const ROWS = ['tbody', 'thead', 'tfoot'];
const TABLE_PARTS = new Set(['table', 'tr', 'td', 'th', 'caption', 'tbody', 'thead', 'tfoot', 'colgroup']);
/** What an end tag inside does not reach past. */
const WALLS = new Set(['table', 'td', 'th', 'caption', 'template', 'marquee', 'object', 'applet']);
const WALLS_P = new Set([...WALLS, 'button']);
const WALLS_LI = new Set([...WALLS, 'ul', 'ol', 'menu', 'dir']);
const WALLS_DD = new Set([...WALLS, 'dl']);
const WALLS_SPAN = new Set([...WALLS, ...BLOCKS]);
const WALLS_TABLE = new Set(['table', 'template']);
const WALLS_TEMPLATE = new Set(['template']);
/** The page itself: written a second time, it adds to the first. */
const PAGE = new Set(['html', 'head', 'body']);

/** How much looking up a page may take. Past it, every picture left is held rather than read for ever. */
const ENOUGH = 5_000_000;

/**
 * The boxes open at a point of the page, each with whether it hides what is in
 * it. Read as a browser builds them where that is short to say; where a page
 * is written to be read two ways, a box is left open rather than closed early,
 * so that at worst a picture too many is held.
 */
function createBoxes(spent) {
  const open = [];
  // How many of each name are open, so that nothing is looked for that is not there.
  const count = new Map();
  const add = (box, by) => count.set(box.name, (count.get(box.name) || 0) + by);
  /** Closed down to the nearest of these names, if one is open before a wall; marks of looks stay open. */
  const close = (names, walls, looksStay = true) => {
    if (!names.some((name) => count.get(name))) return;
    for (let at = open.length - 1; at >= 0; at -= 1) {
      spent(1);
      const { name } = open[at];
      if (names.includes(name)) {
        const shut = open.splice(at);
        spent(shut.length);
        for (const box of shut) add(box, -1);
        if (looksStay) for (const box of shut.slice(1)) if (LOOKS.has(box.name)) { open.push(box); add(box, 1); }
        return;
      }
      if (walls.has(name)) return;
    }
  };
  return {
    top: () => open[open.length - 1] || null,
    list: () => open,
    page: (name) => (count.get(name) ? open.find((box) => box.name === name) : null),
    /** What an opening tag of this name ends before it begins. */
    before(name) {
      if (BLOCKS.has(name)) close(['p'], WALLS_P);
      if (name === 'li') close(['li'], WALLS_LI);
      else if (name === 'dd' || name === 'dt') close(['dd', 'dt'], WALLS_DD);
      else if (CELLS.includes(name)) close(CELLS, WALLS_TABLE, false);
      else if (name === 'tr') close(['tr'], WALLS_TABLE, false);
      else if (ROWS.includes(name)) close(ROWS, WALLS_TABLE, false);
    },
    push(box) {
      open.push(box);
      add(box, 1);
    },
    end(name) {
      if (PAGE.has(name)) return;
      if (LOOKS.has(name)) {
        if (!count.get(name)) return;
        for (let at = open.length - 1; at >= 0; at -= 1) {
          spent(1);
          if (open[at].name === name) {
            spent(open.length - at);
            add(open[at], -1);
            open.splice(at, 1);
            return;
          }
          if (WALLS.has(open[at].name)) return;
        }
      } else if (name === 'table') close(['table'], WALLS_TEMPLATE, false);
      else if (TABLE_PARTS.has(name)) close([name], WALLS_TABLE, false);
      else if (HEADINGS.includes(name)) close(HEADINGS, WALLS);
      else if (BLOCKS.has(name) || WALLS.has(name) || name === 'button') close([name], WALLS);
      // A plain span or a name of the sender's own ends at the nearest box: past that, a browser passes the tag over.
      else close([name], WALLS_SPAN);
    },
  };
}

/** Words in an address that say it is there to count who opened the message. */
const COUNTS_OPENS = /(^|[/._])(open|opens|opened|openrate|track|tracker|tracking|trk|pixel|beacon|e2t\/o|imp|impression|read-?receipt)([/._]|$)/i;
/** Words that say a picture is one to look at. */
const A_PICTURE = /\.(png|jpe?g|webp|svg|bmp|avif|tiff?)$/i;

/** Whether an address only counts who opened the message: it names no picture and says what it is there for. */
export function countsOpens(address) {
  const found = /^[\t\n\f\r ]*(?:https?:)?\/\/[^/?#]*([^?#]*)/i.exec(String(address || ''));
  if (!found) return false;
  const path = found[1].trim();
  return !A_PICTURE.test(path) && COUNTS_OPENS.test(path);
}

const NOTHING = new Map();
const NO_CLASS = new Set();
const classesOf = (value) => (value ? new Set(value.split(/[\t\n\f\r ]+/).filter(Boolean)) : NO_CLASS);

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
  let left = ENOUGH;
  const spent = (n) => (left -= n) > 0;
  /** Each address a style fetches, set aside where it is written. */
  const holdUrls = (from, to) => {
    let held = false;
    for (const m of html.slice(from, to).matchAll(WEB_URL)) {
      edit(from + m.index, from + m.index + m[0].length, 'blocked(');
      held = true;
    }
    return held;
  };

  // Every stylesheet first: a rule counts for what is written before it too.
  const rules = createRules({ spent });
  for (const tag of tagsOf(html, true)) {
    if (tag.name !== 'style' || !tag.text) continue;
    const media = tag.attrs.find((a) => a.name === 'media');
    const sheet = stylesOf(html.slice(tag.text.from, tag.text.to), { media: media ? decoded(media.value) : '' });
    rules.add(sheet.rules);
    // A rule that hides what it draws, and fetches a picture for it, says the same as a tag that does.
    let held = false;
    for (const { from, to } of sheet.hiding) {
      if (holdUrls(tag.text.from + from, tag.text.from + to)) held = true;
    }
    if (held) edit(tag.nameEnd, tag.nameEnd, ` ${HELD_MARK}`);
  }

  for (const textOnly of READ_TWO_WAYS.test(html) ? [true, false] : [true]) {
    const boxes = createBoxes(spent);
    for (const tag of tagsOf(html, textOnly)) {
      if (tag.closing) { if (left > 0) boxes.end(tag.name); continue; }
      // The first of a name is the one a browser uses.
      const first = (name) => tag.attrs.find((a) => a.name === name);
      const value = (name) => { const a = first(name); return a ? decoded(a.value) : undefined; };
      if (tag.name === 'source') {
        for (const attr of tag.attrs) if (attr.name === 'srcset') hold(attr);
        continue;
      }
      const picture = tag.name === 'img' || tag.name === 'image' || (tag.name === 'input' && String(value('type') || '').trim().toLowerCase() === 'image');
      // Too long to look up: from here on nothing that asks the web is let through.
      const tooMuch = left <= 0;
      if (!tooMuch) boxes.before(tag.name);
      const around = boxes.top();
      const me = { name: tag.name, id: value('id') || '', classes: classesOf(value('class')), value, gone: false, veiled: false };
      const own = first('style') ? declarationsOf(value('style')) : NOTHING;
      const said = tooMuch ? NOTHING : cascade(rules.matching(me, boxes.list()), own);
      const written = (name) => said.get(name)?.value || '';
      const byTag = saysHidden(own);
      const byAll = saysHidden(said);
      // `hidden` holds unless a style draws the element after all.
      const put = value('hidden') !== undefined && !said.has('display');
      // Out of sight with what is around it; `visibility` alone can be turned back on inside.
      const gone = Boolean(around?.gone) || byTag.gone || byAll.gone || put;
      const veiled = byTag.veiled || (/^(visible|hidden|collapse)$/.test(written('visibility')) ? byAll.veiled : Boolean(around?.veiled));
      const narrow = byTag.narrow || byAll.narrow || tinyAttribute(value('width'));
      const low = byTag.low || byAll.low || tinyAttribute(value('height'));

      if (tooMuch) { /* no more boxes are kept */ } else if (PAGE.has(tag.name) && boxes.page(tag.name)) {
        const box = boxes.page(tag.name);
        box.classes = new Set([...box.classes, ...me.classes]);
        if (!box.id) box.id = me.id;
      } else if (!VOID.has(tag.name)) {
        // A table's cells grow with what is in them, and words in a line have no size of their own, whatever is written.
        const sizes = !TABLE_PARTS.has(tag.name) && !((LOOKS.has(tag.name) || tag.name === 'span') && /^(inline|)$/.test(written('display')));
        const shut = sizes && byAll.clips && (byAll.narrow || byAll.low);
        me.gone = gone || shut;
        me.veiled = veiled;
        boxes.push(me);
      }

      const unsized = picture && value('width') === undefined && value('height') === undefined && /^(auto|)$/.test(written('width')) && /^(auto|)$/.test(written('height'));
      const counter = unsized && ['src', 'href', 'xlink:href'].some((name) => countsOpens(value(name)));
      // A table cell a pixel high grows with what is in it, so only a picture is hidden by one side alone.
      if (!(tooMuch || gone || veiled || counter || (picture ? narrow || low : narrow && low))) continue;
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
        if (holdUrls(attr.from, attr.to)) held = true;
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
