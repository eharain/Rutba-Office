// A web page read into the document model odt.js reads an .odt into, so that
// it opens as a document — headings, paragraphs in their alignment, runs in
// their looks, links, lists at their levels, tables with their spans and
// pictures — where it came in as its words alone, one paragraph a block.
//
// The page is tokenised leniently, the way a browser forgives it: void
// elements need no end, a <p>, <li>, <td> or <tr> ends when the next one
// starts, an end tag closes up to the element it names, and what is inside
// <script>, <style>, <head> and comments is not text. Whitespace collapses
// as it does on screen except inside <pre>. Looks come from the tags (b,
// strong, i, em, u, s, del, sup, sub, code, a) and from style attributes
// (color, background-color, font-size, font-family, font-weight,
// font-style, text-decoration, text-align); pictures embedded as data: URIs
// come with their bytes, at the size the page gives them.
//
// What another program puts on the clipboard is read the same way, with
// `{ paste: true }`: see readHtmlDocument for what that changes.

/** A table looked up by words the page chose: `<constructor>` or `color:constructor` must find nothing in it. */
const lookup = (entries) => Object.assign(Object.create(null), entries);

const VOID = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'param', 'source', 'track', 'wbr']);
const RAW = new Set(['script', 'style', 'textarea', 'title']);
const BLOCK = new Set(['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'table', 'tr', 'td', 'th', 'thead', 'tbody', 'tfoot', 'caption', 'blockquote', 'pre', 'hr', 'section', 'article', 'header', 'footer', 'main', 'nav', 'aside', 'figure', 'figcaption', 'dl', 'dt', 'dd', 'address', 'center', 'form', 'fieldset']);
/**
 * Implied ends, as a browser's parser has them: a start tag of a kind here
 * closes the nearest open element of its group (with whatever is open
 * inside it), but not past the list or table it belongs to.
 */
const GROUP = lookup({
  li: [['li'], ['ul', 'ol', 'table']], dt: [['dt', 'dd'], ['dl', 'table']], dd: [['dt', 'dd'], ['dl', 'table']],
  tr: [['tr'], ['table']], td: [['td', 'th'], ['tr', 'table']], th: [['td', 'th'], ['tr', 'table']],
  thead: [['thead', 'tbody', 'tfoot'], ['table']], tbody: [['thead', 'tbody', 'tfoot'], ['table']], tfoot: [['thead', 'tbody', 'tfoot'], ['table']],
});
/** A block start tag closes an open paragraph — unless a cell, a caption, a list item or a button stands between them. */
const P_SCOPE = new Set(['table', 'td', 'th', 'caption', 'button', 'li', 'dd', 'dt']);

const ENTITIES = lookup({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: '\u00a0', copy: '©', reg: '®', trade: '™', hellip: '…', mdash: '\u2014', ndash: '–', lsquo: '‘', rsquo: '’', ldquo: '“', rdquo: '”', bull: '•', middot: '·', euro: '€', pound: '£', yen: '¥', deg: '°', times: '×', divide: '÷', laquo: '«', raquo: '»', sect: '§', para: '¶', emsp: ' ', ensp: ' ', thinsp: ' ' });
const decode = (s) => String(s).replace(/&(#x[0-9a-f]+|#\d+|[a-z]+[0-9]*);?/gi, (m, e) => {
  if (e[0] === '#') { const n = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : Number(e.slice(1)); return Number.isFinite(n) && n > 0 && n < 0x110000 ? String.fromCodePoint(n) : m; }
  return ENTITIES[e.toLowerCase()] ?? m;
});

/** How deep elements may open inside each other. A browser's parser stops at 512 too, and hangs what is deeper beside the last. */
const MOST_OPEN = 512;
/** Table cells across a page, spans counted. It stops a page that claims millions, and no page anyone wrote gets near it. */
const MOST_TABLE_CELLS = 2000000;

const code = (s, i) => s.charCodeAt(i);
const isSpace = (c) => c === 32 || (c >= 9 && c <= 13) || (c > 127 && /\s/.test(String.fromCharCode(c)));
const isLetter = (c) => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
const isNameChar = (c) => isLetter(c) || (c >= 48 && c <= 57) || c === 95 || c === 58 || c === 45;
const isAttrChar = (c) => c === c && !isSpace(c) && c !== 61 && c !== 62 && c !== 47;

/** Appends in place: spreading a long list into a call overflows the stack. */
const add = (out, more) => { for (const item of more) out.push(item); };

/**
 * Reads the page's tags one by one, each once. A pattern over the whole page
 * could not: every `<!--` with no end, every tag that never closed, read to
 * the end of the file and started again from the next.
 */
function tagReader(html) {
  const gone = new Set();
  const find = (needle, from) => {
    if (gone.has(needle)) return -1;
    const at = html.indexOf(needle, from);
    if (at < 0) gone.add(needle);
    return at;
  };
  /** The tag that starts here as { end, name, attrs, selfClose }, or { failedAt } if there is none. */
  const startTag = (lt) => {
    let i = lt + 1;
    if (!isLetter(code(html, i))) return { failedAt: i };
    while (isNameChar(code(html, i))) i += 1;
    const name = html.slice(lt + 1, i);
    const attrs = [];
    for (;;) {
      let j = i;
      while (isSpace(code(html, j))) j += 1;
      if (html[j] === '>') return { end: j + 1, name, attrs, selfClose: false };
      if (html[j] === '/' && html[j + 1] === '>') return { end: j + 2, name, attrs, selfClose: true };
      if (j === i) return { failedAt: i };
      let k = j;
      while (isAttrChar(code(html, k))) k += 1;
      if (k === j) return { failedAt: j };
      const key = html.slice(j, k);
      let v = k;
      while (isSpace(code(html, v))) v += 1;
      let value = '';
      let after = k;
      if (html[v] === '=') {
        let w = v + 1;
        while (isSpace(code(html, w))) w += 1;
        const quote = html[w] === '"' || html[w] === "'" ? html[w] : null;
        const close = quote ? find(quote, w + 1) : -1;
        if (close >= 0) {
          value = html.slice(w + 1, close);
          after = close + 1;
        } else {
          let u = w;
          while (u < html.length && !isSpace(code(html, u)) && html[u] !== '>') u += 1;
          if (u === w) return { failedAt: w };
          value = html.slice(w, u);
          after = u;
        }
      }
      attrs.push([key, value]);
      i = after;
    }
  };
  const endTag = (lt) => {
    let i = lt + 2;
    while (isSpace(code(html, i))) i += 1;
    const from = i;
    if (!isLetter(code(html, i))) return { failedAt: i };
    while (isNameChar(code(html, i))) i += 1;
    const name = html.slice(from, i);
    while (isSpace(code(html, i))) i += 1;
    return html[i] === '>' ? { end: i + 1, closes: name } : { failedAt: i };
  };
  const notation = (lt) => {
    const gt = find('>', lt);
    return gt < 0 ? { failedAt: lt + 1 } : { end: gt + 1, skip: true };
  };
  return (lt) => {
    if (html.startsWith('<!--', lt)) {
      const end = find('-->', lt + 4);
      return end < 0 ? notation(lt) : { end: end + 3, skip: true };
    }
    if (html.startsWith('<![CDATA[', lt)) {
      const end = find(']]>', lt + 9);
      return end < 0 ? notation(lt) : { end: end + 3, skip: true };
    }
    if (html[lt + 1] === '!' || html[lt + 1] === '?') return notation(lt);
    return html[lt + 1] === '/' ? endTag(lt) : startTag(lt);
  };
}

/** The page as a tree of { name, attrs, children } with strings for text. */
export function parseHtml(html) {
  const root = { name: '#root', attrs: {}, children: [] };
  const stack = [root];
  const top = () => stack[stack.length - 1];
  // How many <p> are open: a page of ten thousand tags deep need not be climbed for each new one.
  let openParagraphs = 0;
  const closeTo = (i) => {
    for (let k = stack.length - 1; k >= i; k--) if (stack[k].name === 'p') openParagraphs -= 1;
    stack.length = i;
  };
  const tagAt = tagReader(html);
  let at = 0;
  let search = 0;
  const text = (t) => { if (t) top().children.push(decode(t)); };
  for (;;) {
    const lt = html.indexOf('<', search);
    if (lt < 0) break;
    const tag = tagAt(lt);
    if (tag.failedAt != null) {
      // Not a tag: it stays as text, and what was read past it is not read again.
      search = Math.max(lt + 1, tag.failedAt);
      continue;
    }
    text(html.slice(at, lt));
    at = tag.end;
    search = tag.end;
    if (tag.closes) {
      const name = tag.closes.toLowerCase();
      // An end tag closes up to the element it names, if one is open.
      for (let i = stack.length - 1; i > 0; i--) if (stack[i].name === name) { closeTo(i); break; }
      continue;
    }
    if (tag.skip) continue; // comment, doctype, CDATA, processing instruction
    const name = tag.name.toLowerCase();
    const attrs = {};
    for (const [key, value] of tag.attrs) attrs[key.toLowerCase()] = decode(value);
    if (BLOCK.has(name) && openParagraphs > 0) {
      for (let i = stack.length - 1; i > 0; i--) {
        if (stack[i].name === 'p') { closeTo(i); break; }
        if (P_SCOPE.has(stack[i].name)) break;
      }
    }
    const group = GROUP[name];
    if (group) {
      for (let i = stack.length - 1; i > 0; i--) {
        if (group[0].includes(stack[i].name)) { closeTo(i); break; }
        if (group[1].includes(stack[i].name)) break;
      }
    }
    const el = { name, attrs, children: [] };
    top().children.push(el);
    if (RAW.has(name)) {
      const end = new RegExp(`</${name}\\s*>`, 'ig');
      end.lastIndex = at;
      const close = end.exec(html);
      // A title's or a text area's words are escaped like any text; a script's and a style's are not.
      const raw = html.slice(at, close ? close.index : html.length);
      el.children.push(name === 'title' || name === 'textarea' ? decode(raw) : raw);
      at = close ? end.lastIndex : html.length;
      search = at;
      continue;
    }
    if (!VOID.has(name) && !tag.selfClose && stack.length < MOST_OPEN) {
      stack.push(el);
      if (name === 'p') openParagraphs += 1;
    }
  }
  text(html.slice(at));
  return root;
}

/** A style attribute as a map of its declarations. */
function styleOf(el) {
  if (el.style) return el.style;
  const out = {};
  for (const part of String(el.attrs?.style || '').split(';')) {
    const i = part.indexOf(':');
    if (i > 0) out[part.slice(0, i).trim().toLowerCase()] = part.slice(i + 1).trim();
  }
  el.style = out;
  return out;
}

const NAMED = lookup({ black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF', yellow: '#FFFF00', gray: '#808080', grey: '#808080', silver: '#C0C0C0', maroon: '#800000', navy: '#000080', purple: '#800080', teal: '#008080', olive: '#808000', orange: '#FFA500', lime: '#00FF00', aqua: '#00FFFF', fuchsia: '#FF00FF' });
function colour(v) {
  if (!v) return null;
  const s = String(v).trim().toLowerCase();
  if (NAMED[s]) return NAMED[s];
  let m = /^#([0-9a-f]{6})$/.exec(s);
  if (m) return `#${m[1].toUpperCase()}`;
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(s);
  if (m) return `#${(m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase()}`;
  // A colour nobody can see is no colour: browsers copy "rgba(0, 0, 0, 0)" for a background never set.
  if (/^rgba\(.*[,/]\s*(?:0|0?\.0+|0%)\s*\)$/.test(s)) return null;
  m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(s);
  if (m) return `#${[m[1], m[2], m[3]].map((x) => Math.min(255, Number(x)).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
  return null;
}
/** A CSS length in px, or null. */
function lengthPx(v, base = 16) {
  const m = /^(-?[\d.]+)\s*(px|pt|em|rem|cm|mm|in|%)?$/i.exec(String(v || '').trim());
  if (!m) return null;
  const n = Number(m[1]);
  switch ((m[2] || 'px').toLowerCase()) {
    case 'pt': return n * 4 / 3;
    case 'em': case 'rem': return n * base;
    case 'cm': return n * 96 / 2.54;
    case 'mm': return n * 96 / 25.4;
    case 'in': return n * 96;
    case '%': return null;
    default: return n;
  }
}
const FONT_SIZES = lookup({ 1: 7.5, 2: 10, 3: 12, 4: 13.5, 5: 18, 6: 24, 7: 36 });
const KEYWORD_SIZES = lookup({ 'xx-small': 7, 'x-small': 7.5, small: 10, medium: 12, large: 13.5, 'x-large': 18, 'xx-large': 24 });

/** The looks an element gives the runs inside it. */
function lookOf(el) {
  const look = {};
  switch (el.name) {
    case 'b': case 'strong': look.bold = true; break;
    case 'i': case 'em': case 'cite': case 'var': case 'dfn': look.italic = true; break;
    case 'u': case 'ins': look.underline = true; break;
    case 's': case 'strike': case 'del': look.strike = true; break;
    case 'sup': look.vertical = 'superscript'; break;
    case 'sub': look.vertical = 'subscript'; break;
    case 'code': case 'kbd': case 'samp': case 'tt': case 'pre': look.font = 'Consolas'; break;
    case 'mark': look.highlight = '#FFFF00'; break;
    case 'th': look.bold = true; break;
    case 'font': {
      if (colour(el.attrs.color)) look.color = colour(el.attrs.color);
      if (el.attrs.face) look.font = el.attrs.face.split(',')[0].replace(/['"]/g, '').trim();
      if (FONT_SIZES[el.attrs.size]) look.size = FONT_SIZES[el.attrs.size];
      break;
    }
    default: break;
  }
  const st = styleOf(el);
  if (colour(st.color)) look.color = colour(st.color);
  if (colour(st['background-color'] || st.background)) look.highlight = colour(st['background-color'] || st.background);
  if (st['font-weight']) look.bold = st['font-weight'] === 'bold' || st['font-weight'] === 'bolder' || Number(st['font-weight']) >= 600;
  if (st['font-style']) look.italic = st['font-style'] === 'italic' || st['font-style'] === 'oblique';
  if (/underline/.test(st['text-decoration'] || st['text-decoration-line'] || '')) look.underline = true;
  if (/line-through/.test(st['text-decoration'] || st['text-decoration-line'] || '')) look.strike = true;
  if (st['font-family']) look.font = st['font-family'].split(',')[0].replace(/['"]/g, '').trim();
  if (st['font-size']) {
    const px = KEYWORD_SIZES[st['font-size']] ? KEYWORD_SIZES[st['font-size']] * 4 / 3 : lengthPx(st['font-size']);
    if (px) look.size = Math.round(px * 0.75 * 2) / 2;
  }
  if (st['vertical-align'] === 'super') look.vertical = 'superscript';
  if (st['vertical-align'] === 'sub') look.vertical = 'subscript';
  return look;
}

const ALIGN = lookup({ left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', justify: 'both' });
const LIST_FORMAT = lookup({ decimal: '1', 'lower-alpha': 'a', 'lower-latin': 'a', 'upper-alpha': 'A', 'upper-latin': 'A', 'lower-roman': 'i', 'upper-roman': 'I', 1: '1', a: 'a', A: 'A', i: 'i', I: 'I' });
const BULLETS = ['•', '◦', '▪'];

/* ── What a paste is held to ─────────────────────────────────────────────── */

const MOST_PASTED_CELLS = 100000;
/** A mail is tables inside tables; past this many the words come on their own. */
const MOST_PASTED_TABLES_DEEP = 4;
const MOST_PASTED_PICTURES = 500;
const MOST_PICTURE_BYTES = 64 * 1024 * 1024;
/** A small file can claim a picture that fills the memory when it is drawn. */
const MOST_PICTURE_DOTS = 100000000;
const MOST_INDENT = 384;

/** A link worth keeping, or null: to a web page or a mail address, whatever spaces or tabs hide in it. */
function webLink(href) {
  const said = String(href || '').replace(/[\t\r\n]/g, '').replace(/^[\u0000-\u0020\u00a0]+|[\u0000-\u0020\u00a0]+$/g, '');
  if (said.length > 2000 || /[\u0000-\u001f\u007f]/.test(said)) return null;
  if (/^mailto:[^\s]/i.test(said)) return said;
  if (!/^https?:\/\//i.test(said)) return null;
  try { const url = new URL(said); return url.hostname ? url.href : null; } catch { return null; }
}

const hiddenOnPage = (el) => { const st = styleOf(el); return /^none/i.test(st.display || '') || /^all/i.test(st['mso-hide'] || '') || /^ignore/i.test(st['mso-list'] || ''); };
const hasLine = (st) => ['border', 'border-top', 'border-right', 'border-bottom', 'border-left', 'border-style'].some((k) => /solid|double|dashed|dotted|groove|ridge|inset|outset/i.test(st[k] || '') && !/(^|\s)0(px|pt)?(\s|$)/.test(st[k]));

/** Names that stand for whatever the reader's machine has, not for a font. */
const ANY_FONT = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui|ui-[a-z-]+|-apple-system|blinkmacsystemfont|inherit|initial|unset|revert|emoji|math|var\(.*)$/i;
/** An element's look as a paste keeps it: a font that has a name, a size a page can have, no white behind the words. */
function pastedLook(el, look) {
  if ('font' in look && el.name !== 'code' && el.name !== 'pre') {
    const given = (styleOf(el)['font-family'] || el.attrs.face || look.font).split(',').map((f) => f.replace(/['"]/g, '').trim());
    look.font = given.find((f) => f && f.length <= 64 && !ANY_FONT.test(f));
    if (!look.font) delete look.font;
  }
  if ('size' in look && !(look.size >= 1 && look.size <= 400)) delete look.size;
  if (look.highlight === '#FFFFFF') look.highlight = null;
  return look;
}

const lightness = (c) => { const n = parseInt(c.slice(1), 16); return (0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255; };
/**
 * Pale words from a dark page would not be seen on the light one they come
 * to, as only a cell's own colour comes with them: they take the document's.
 */
function keepSeen(blocks, behind) {
  for (const b of blocks) {
    if (b.type === 'table') {
      for (const row of b.rows) for (const cell of row) if (cell.blocks) keepSeen(cell.blocks, cell.fill || behind);
    } else {
      for (const r of b.runs) if (r.color && lightness(r.color) > 0.8 && lightness(r.highlight || behind) > 0.8) delete r.color;
    }
  }
}

const WORD_FORMATS = lookup({ decimal: '1', 'arabic-leading-zero': '1', 'alpha-lower': 'a', 'alpha-upper': 'A', 'roman-lower': 'i', 'roman-upper': 'I', none: '' });
/** The marks Word draws with its Symbol and Wingdings fonts, as marks any font has. */
const WORD_BULLETS = lookup({ '·': '•', '\uf0b7': '•', 'o': '◦', '§': '▪', '\uf0a7': '▪', '\uf0d8': '➢', 'Ø': '➢', '\uf0fc': '✓', 'ü': '✓', '\uf076': '❖', 'v': '❖', '-': '-', '–': '–', '\u2014': '\u2014', '*': '*' });
const wordBullet = (c, level) => ({ kind: 'bullet', char: WORD_BULLETS[c] || (c && c.length === 1 && c > '\u00ff' && !(c >= '\ue000' && c <= '\uf8ff') ? c : '•'), indent: 48 * (level + 1), hanging: 24 });

/** Word's `@list l0:level1 { … }` rules, from the style sheet it copies: "l0:0" → a level. */
function wordListRules(root) {
  const out = new Map();
  const sheets = [];
  const walk = (n) => { for (const c of n.children || []) if (typeof c !== 'string') { if (c.name === 'style') sheets.push(String(c.children[0] || '')); else walk(c); } };
  walk(root);
  for (const css of sheets) {
    for (const m of css.matchAll(/@list\s{1,9}(l\d{1,9}):level([1-9])\s{0,99}\{([^{}]{0,4000})\}/gi)) {
      const st = styleOf({ attrs: { style: m[3] } });
      const level = Number(m[2]) - 1;
      const text = (st['mso-level-text'] ?? `%${level + 1}.`).replace(/^"([\s\S]*)"$/, '$1')
        .replace(/\\([0-9a-f]{4,6})\s?|\\(.)/gi, (_, hex, c) => (hex ? String.fromCodePoint(Math.min(0x10ffff, parseInt(hex, 16))) : c));
      const kind = st['mso-level-number-format'] || 'decimal';
      const places = [...text.matchAll(/%\d/g)];
      const last = places[places.length - 1];
      out.set(`${m[1].toLowerCase()}:${level}`, kind === 'bullet' || kind === 'image' ? wordBullet(kind === 'image' ? '' : text, level) : {
        kind: 'number', format: WORD_FORMATS[kind] ?? '1',
        prefix: (places.length ? text.slice(0, places[0].index) : text).slice(0, 20), suffix: last ? text.slice(last.index + 2).slice(0, 20) : '',
        start: Math.max(1, Math.min(32767, Number(st['mso-level-start-at']) || 1)), display: Math.max(1, places.length), indent: 48 * (level + 1), hanging: 24,
      });
    }
  }
  return out;
}

/** The marker Word wrote before a list item's words, for programs that cannot count: { text, symbol }. */
function wordMarker(el) {
  const words = (n) => (typeof n === 'string' ? n : (n.children || []).map(words).join(''));
  const find = (n, symbol) => {
    for (const c of n.children || []) {
      if (typeof c === 'string') continue;
      const drawn = symbol || /symbol|wingdings|courier new/i.test(styleOf(c)['font-family'] || '');
      if (/^ignore/i.test(styleOf(c)['mso-list'] || '')) return { text: words(c).trim(), symbol: drawn };
      const deep = find(c, drawn);
      if (deep) return deep;
    }
    return null;
  };
  return find(el, false) || { text: '', symbol: false };
}

/** What a marker says of its level: "3." is a number, counting from 3. `rule` is what the style sheet says, if it does. */
function markerLevel({ text, symbol }, level, rule) {
  const m = /^([^0-9a-z]{0,9})((?:\d{1,9}\.){0,8}\d{1,9}|[a-z]{1,9})([^0-9a-z]{0,9})$/i.exec(text);
  if (rule?.kind === 'bullet' || symbol || !m) return wordBullet(text, level);
  const said = m[2];
  const roman = /^[ivxlcdm]+$/i.test(said) && (rule ? /^i$/i.test(rule.format) : said.length > 1 || /^i$/i.test(said));
  const upper = said === said.toUpperCase();
  const digits = /\d/.test(said) ? said.split('.') : null;
  let start = 1;
  if (digits) start = Number(digits[digits.length - 1]);
  else if (roman) {
    const worth = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 };
    const each = [...said.toLowerCase()].map((c) => worth[c]);
    start = each.reduce((sum, n, i) => sum + (n < (each[i + 1] || 0) ? -n : n), 0);
  } else start = (said.toLowerCase().charCodeAt(0) - 96) + 26 * (said.length - 1);
  return { kind: 'number', format: digits ? '1' : roman ? (upper ? 'I' : 'i') : upper ? 'A' : 'a', prefix: m[1], suffix: m[3], start: Math.max(1, Math.min(32767, start)), display: digits ? digits.length : 1, indent: 48 * (level + 1), hanging: 24 };
}

/** What a picture's bytes are, and its size in dots: { ext, width, height }, or null if they are no picture this can take. */
function pictureIs(b) {
  const at = (i, ...codes) => codes.every((c, k) => b[i + k] === c);
  if (b.length < 26) return null;
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (at(0, 0x89, 0x50, 0x4e, 0x47)) return { ext: 'png', width: v.getUint32(16), height: v.getUint32(20) };
  if (at(0, 0x47, 0x49, 0x46, 0x38)) return { ext: 'gif', width: v.getUint16(6, true), height: v.getUint16(8, true) };
  if (at(0, 0x42, 0x4d)) return { ext: 'bmp', width: Math.abs(v.getInt32(18, true)), height: Math.abs(v.getInt32(22, true)) };
  if (at(0, 0x52, 0x49, 0x46, 0x46) && at(8, 0x57, 0x45, 0x42, 0x50) && b.length >= 30) {
    if (at(12, 0x56, 0x50, 0x38, 0x58)) return { ext: 'webp', width: 1 + (v.getUint32(24, true) & 0xffffff), height: 1 + (v.getUint32(26, true) >>> 8) };
    if (at(12, 0x56, 0x50, 0x38, 0x4c)) { const n = v.getUint32(21, true); return { ext: 'webp', width: 1 + (n & 0x3fff), height: 1 + ((n >>> 14) & 0x3fff) }; }
    return { ext: 'webp', width: v.getUint16(26, true) & 0x3fff, height: v.getUint16(28, true) & 0x3fff };
  }
  if (at(0, 0xff, 0xd8)) {
    for (let i = 2; i + 9 < b.length && b[i] === 0xff;) {
      const mark = b[i + 1];
      if (mark === 0xff) { i += 1; continue; }
      if (mark >= 0xc0 && mark <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(mark)) return { ext: 'jpg', width: v.getUint16(i + 7), height: v.getUint16(i + 5) };
      i += 2 + v.getUint16(i + 2);
    }
  }
  return null;
}

/**
 * Read a page whole: { blocks, lists, images, title } in odt.js's shapes —
 * its pictures, where embedded, by names under Pictures/.
 *
 * With `paste`, the page is what another program put on the clipboard, and is
 * read as such: Word's lists, which it writes as paragraphs, are lists again;
 * a picture that is only an address leaves its words, as nothing is fetched;
 * a link is kept only to a web page or a mail address; a blank line stays a
 * blank line; and what the page hides is left out.
 */
export function readHtmlDocument(html, { paste = false } = {}) {
  const root = parseHtml(String(html ?? ''));
  const looks = paste ? (el) => pastedLook(el, lookOf(el)) : lookOf;
  const find = (node, name) => {
    for (const c of node.children || []) {
      if (typeof c === 'string') continue;
      if (c.name === name) return c;
      const deep = find(c, name);
      if (deep) return deep;
    }
    return null;
  };
  const titleEl = find(root, 'title');
  const title = titleEl ? String(titleEl.children[0] || '').replace(/\s+/g, ' ').trim() || null : null;
  const body = find(root, 'body') || root;
  const lists = new Map();
  const images = new Map();
  let listCount = 0;
  let imageCount = 0;
  let tableCells = 0;
  const roomFor = (cells) => {
    tableCells += cells;
    if (tableCells > (paste ? MOST_PASTED_CELLS : MOST_TABLE_CELLS)) throw new Error('This page has a table too large to open.');
  };

  // Word's lists, by the names its paragraphs call them.
  const wordRules = paste ? wordListRules(root) : null;
  const wordSeen = new Set();
  const wordList = (el) => {
    const m = /^(l\d+)\s+level([1-9])\s+(lfo\d+)/i.exec(styleOf(el)['mso-list'] || '');
    if (!m) return null;
    const level = Number(m[2]) - 1;
    const id = `w${m[1]}-${m[3]}`.toLowerCase();
    if (!lists.has(id)) lists.set(id, Array.from({ length: 9 }, (_, i) => wordRules.get(`${m[1].toLowerCase()}:${i}`)));
    if (!wordSeen.has(`${id}:${level}`)) {
      wordSeen.add(`${id}:${level}`);
      const levels = lists.get(id);
      const shown = markerLevel(wordMarker(el), level, levels[level]);
      // A list copied from its third item on starts at three, as its marker says.
      levels[level] = { ...(levels[level] || shown), ...(level === 0 && shown.start ? { start: shown.start } : {}) };
    }
    return { id, style: id, level };
  };

  let pictureBytes = 0;
  const pastedPicture = (el) => {
    const m = /^\s*data:image\/(?:png|jpe?g|gif|bmp|webp);base64,/i.exec(String(el.attrs.src || '').slice(0, 64));
    if (!m || imageCount >= MOST_PASTED_PICTURES) return null;
    const bytes = new Uint8Array(Buffer.from(String(el.attrs.src).slice(m[0].length), 'base64'));
    const is = pictureIs(bytes);
    // What it is comes from its bytes, not from what the page calls it.
    if (!is || !(is.width > 0) || !(is.height > 0) || is.width * is.height > MOST_PICTURE_DOTS || pictureBytes + bytes.length > MOST_PICTURE_BYTES) return null;
    pictureBytes += bytes.length;
    const st = styleOf(el);
    const w = lengthPx(st.width) || Number(el.attrs.width) || null;
    const h = lengthPx(st.height) || Number(el.attrs.height) || null;
    const width = w > 0 ? w : h > 0 ? h * is.width / is.height : is.width;
    const height = h > 0 ? h : width * is.height / is.width;
    // A dot is a page's spacer, or a mail's way of telling it was read.
    if (width <= 2 && height <= 2) return { nothing: true };
    const name = `Pictures/image${++imageCount}.${is.ext}`;
    images.set(name, bytes);
    return { href: name, width, height, name: el.attrs.alt || el.attrs.title || null };
  };

  const picture = (el) => {
    if (paste) return pastedPicture(el);
    const src = String(el.attrs.src || '');
    const m = /^data:image\/(png|jpe?g|gif|bmp|webp);base64,([\s\S]*)$/i.exec(src);
    if (!m) return null;
    const ext = m[1].toLowerCase() === 'jpeg' ? 'jpg' : m[1].toLowerCase();
    const name = `Pictures/image${++imageCount}.${ext}`;
    images.set(name, new Uint8Array(Buffer.from(m[2].replace(/\s+/g, ''), 'base64')));
    const st = styleOf(el);
    const width = lengthPx(st.width) ?? (Number(el.attrs.width) || null);
    const height = lengthPx(st.height) ?? (Number(el.attrs.height) || null);
    return { href: name, width: width || 96, height: height || (width || 96), name: el.attrs.alt || el.attrs.title || null };
  };

  /** A block's paragraph looks: its alignment, a quotation's indent, its direction. */
  const paragraphLook = (el, inherited) => {
    const st = styleOf(el);
    const out = { ...inherited };
    const align = ALIGN[(st['text-align'] || el.attrs.align || '').toLowerCase()];
    if (align) out.align = align;
    if (el.name === 'center') out.align = 'center';
    if (el.name === 'blockquote') out.indentLeft = (out.indentLeft || 0) + 40;
    const ml = lengthPx(st['margin-left'] || st['padding-left']);
    if (ml && el.name !== 'ul' && el.name !== 'ol') out.indentLeft = (out.indentLeft || 0) + ml;
    const ti = lengthPx(st['text-indent']);
    if (ti) out.indentFirst = ti;
    if (paste && out.indentLeft) out.indentLeft = Math.max(0, Math.min(MOST_INDENT, out.indentLeft));
    if (paste && out.indentFirst) out.indentFirst = Math.max(-(out.indentLeft || 0), Math.min(MOST_INDENT, out.indentFirst));
    if (/^(always|page)$/.test(st['page-break-before'] || st['break-before'] || '')) out.pageBreakBefore = true;
    if ((el.attrs.dir || '').toLowerCase() === 'rtl' || st.direction === 'rtl') out.rtl = true;
    return out;
  };

  /**
   * Blocks from a node's children: inline content gathers into paragraphs,
   * a block element starts its own. `ctx` carries the paragraph look, the
   * run look, the list a paragraph belongs to and whether whitespace keeps.
   */
  function blocksOf(node, ctx) {
    const out = [];
    let runs = [];
    let pendingBreak = false;
    // A space that does not break stands for a blank line when it is all a paragraph has.
    let blank = false;
    const flush = () => {
      const had = paste && (blank || runs.some((r) => r.br));
      blank = false;
      // The line break a paragraph ends with is not seen on the page.
      if (paste) {
        while (runs.length && runs[runs.length - 1].text != null && !runs[runs.length - 1].text.trim() && !ctx.pre) runs.pop();
        if (runs[runs.length - 1]?.br) runs.pop();
      }
      // Spaces at a paragraph's ends are not words.
      while (runs.length && runs[0].text != null && !runs[0].text.trim() && !ctx.pre) runs.shift();
      if (runs[0]?.text != null && !ctx.pre) runs[0].text = runs[0].text.replace(/^\s+/, '');
      const last = runs[runs.length - 1];
      if (last?.text != null && !ctx.pre) last.text = last.text.replace(/\s+$/, '');
      runs = runs.filter((r) => r.text !== '' || r.br || r.tab || r.image);
      if (runs.length || had) out.push({ type: 'paragraph', heading: ctx.heading || null, ...ctx.para, ...(ctx.list ? { list: ctx.list } : {}), ...(pendingBreak ? { pageBreakBefore: true } : {}), runs });
      if (runs.length || had) pendingBreak = false;
      runs = [];
    };
    const push = (text, look) => {
      if (paste && text.includes('\u00a0')) blank = true;
      let t = ctx.pre ? text : text.replace(/[\s​]+/g, ' ');
      if (!t) return;
      const last = runs[runs.length - 1];
      // Collapsed spaces do not double across tags.
      if (!ctx.pre && /^ /.test(t) && (!last || (last.text != null && / $/.test(last.text)))) t = t.slice(1);
      if (!t) return;
      if (ctx.pre && t.includes('\n')) {
        t.split('\n').forEach((piece, i) => { if (i) runs.push({ ...look, br: true }); if (piece) runs.push({ ...look, text: piece.replace(/\t/g, '    ') }); });
        return;
      }
      if (last && last.text != null && JSON.stringify({ ...last, text: '' }) === JSON.stringify({ ...look, text: '' })) last.text += t;
      else runs.push({ ...look, text: t });
    };
    const inline = (n, look) => {
      let holdsBlocks = null;
      for (const c of n.children || []) {
        if (typeof c === 'string') {
          // Between two blocks a new line is only how the page was typed, even where spaces are kept.
          if (paste && ctx.pre && !c.trim() && c.includes('\n')) {
            holdsBlocks ??= n.children.some((x) => typeof x !== 'string' && BLOCK.has(x.name));
            if (holdsBlocks) continue;
          }
          push(c, look);
          continue;
        }
        if (paste && hiddenOnPage(c)) continue;
        if (BLOCK.has(c.name)) { flush(); block(c); continue; }
        switch (c.name) {
          case 'br':
            if (paste && /interchange-newline/i.test(c.attrs.class || '')) break;
            if (paste && /^(always|page)$/.test(styleOf(c)['page-break-before'] || '')) { flush(); pendingBreak = true; break; }
            runs.push({ ...look, br: true });
            break;
          case 'img': {
            const img = picture(c);
            if (img?.nothing) break;
            // Only an address: nothing is fetched, so its words stand for it.
            if (!img && paste) push(String(c.attrs.alt || c.attrs.title || '').slice(0, 1000), look);
            if (img) runs.push({ ...(look.link ? { link: look.link } : {}), image: img });
            break;
          }
          case 'a': {
            const link = paste ? webLink(c.attrs.href) : c.attrs.href && !/^javascript:/i.test(c.attrs.href) ? c.attrs.href : null;
            inline(c, { ...look, ...looks(c), ...(link ? { link } : {}) });
            break;
          }
          case 'script': case 'style': case 'head': case 'title': case 'noscript': case 'template': case 'svg': case 'object': case 'iframe': case 'select': case 'button': break;
          case 'input': if (c.attrs.type === 'checkbox') push(c.attrs.checked != null ? '☒ ' : '☐ ', look); break;
          case 'video': case 'audio': case 'canvas': if (paste) break; // falls through: what an open page says in place of one
          default: inline(c, { ...look, ...looks(c) });
        }
      }
    };
    const block = (el) => {
      const before = out.length;
      const broke = pendingBreak;
      blockInto(el, paste ? pastedBlock(el, ctx) : ctx);
      if (paste && broke && out[before]?.type === 'paragraph') { out[before].pageBreakBefore = true; pendingBreak = false; }
    };
    const blockInto = (el, ctx) => {
      const para = paragraphLook(el, ctx.para);
      const look = { ...ctx.look, ...looks(el) };
      switch (el.name) {
        case 'h1': case 'h2': case 'h3': case 'h4': case 'h5': case 'h6': {
          // A heading's look is its Heading style's; what the page sets on it comes with it.
          add(out, blocksOf(el, { ...ctx, heading: Number(el.name[1]), para, look: looks(el) }));
          break;
        }
        case 'ul': case 'ol': add(out, listOf(el, ctx, para)); break;
        case 'table': if (paste) add(out, pastedTable(el, ctx)); else out.push(tableOf(el, ctx)); break;
        case 'hr': flush(); break;
        case 'pre':
          // The new line right after <pre> is not part of it.
          if (paste && typeof el.children[0] === 'string') el.children[0] = el.children[0].replace(/^\r?\n/, '');
          add(out, blocksOf(el, { ...ctx, para, look, pre: true })); break;
        case 'li': add(out, blocksOf(el, { ...ctx, para, look })); break;
        default: {
          if (/^(always|page)$/.test(styleOf(el)['page-break-before'] || styleOf(el)['break-before'] || '')) pendingBreak = true;
          const inner = blocksOf(el, { ...ctx, para, look });
          if (pendingBreak && inner[0]) { inner[0].pageBreakBefore = true; pendingBreak = false; }
          add(out, inner);
        }
      }
    };
    /** A block as the program that copied it means it: Word's list items and headings, a page that keeps its spaces. */
    const pastedBlock = (el, outer) => {
      const list = wordList(el);
      const heading = /^MsoHeading([1-9])$/i.exec(el.attrs.class || '');
      const space = styleOf(el)['white-space'] || '';
      return {
        ...outer,
        ...(list ? { list } : {}),
        ...(heading ? { heading: Number(heading[1]) } : {}),
        ...(/^(pre|pre-wrap|break-spaces)$/i.test(space) ? { pre: true } : /^(normal|nowrap)$/i.test(space) ? { pre: false } : {}),
      };
    };
    /** A table as a paste has it: its caption first, and the frame a mail is laid out in gone. */
    const pastedTable = (el, outer) => {
      const depth = (outer.tables || 0) + 1;
      const inside = { ...outer, tables: depth };
      const captions = (el.children || []).filter((c) => c.name === 'caption');
      const put = captions.flatMap((c) => blocksOf(c, { ...outer, look: { ...outer.look, ...looks(c) } }));
      const table = tableOf(el, inside);
      const cells = table.rows.flat();
      const frame = cells.length === 1 && !cells[0].border && !cells[0].fill;
      if (!cells.length) return put;
      if (frame || depth > MOST_PASTED_TABLES_DEEP) for (const cell of cells) add(put, cell.blocks || []);
      else put.push(table);
      return put;
    };
    const listOf = (el, outer, para) => {
      if (paste) return pastedList(el, outer, para);
      // A list inside an item is a level in of the same list; a list on its own starts one.
      const nested = Boolean(outer.list);
      const id = nested ? outer.list.id : `h${++listCount}`;
      const style = nested ? outer.list.style : `HTML${listCount}`;
      const level = nested ? Math.min(8, outer.list.level + 1) : 0;
      if (!lists.has(style)) lists.set(style, []);
      const levels = lists.get(style);
      if (!levels[level]) {
        const st = styleOf(el);
        const type = (st['list-style-type'] || el.attrs.type || '').trim();
        const numbered = el.name === 'ol' ? !/^(disc|circle|square|none)$/i.test(type) : /^(decimal|lower|upper)/i.test(type);
        levels[level] = numbered
          ? { kind: 'number', format: LIST_FORMAT[type] || LIST_FORMAT[type.toLowerCase()] || '1', prefix: '', suffix: '.', start: Math.max(1, Number(el.attrs.start) || 1), display: 1, indent: 48 + 24 * level, hanging: 24 }
          : { kind: 'bullet', char: /circle/i.test(type) ? '◦' : /square/i.test(type) ? '▪' : BULLETS[level % 3], indent: 48 + 24 * level, hanging: 24 };
      }
      const items = [];
      for (const c of el.children || []) {
        if (typeof c === 'string') { if (c.trim()) add(items, blocksOf({ children: [c] }, { ...outer, para, list: { id, style, level } })); continue; }
        if (c.name === 'li') add(items, blocksOf(c, { ...outer, para: paragraphLook(c, para), look: { ...outer.look, ...lookOf(c) }, list: { id, style, level } }));
        else if (c.name === 'ul' || c.name === 'ol') add(items, listOf(c, { ...outer, list: { id, style, level } }, para));
        else add(items, blocksOf({ children: [c] }, { ...outer, para, list: { id, style, level } }));
      }
      return items;
    };
    /**
     * The same for a paste. Google Docs says on the item what a page says on
     * the list; a list of another kind inside an item is a list of its own at
     * its level; and an item of two paragraphs has one number, not two.
     */
    const pastedList = (el, outer, para) => {
      const first = (el.children || []).find((c) => c.name === 'li');
      const kindOf = (n) => { const st = n ? styleOf(n) : {}; return (st['list-style-type'] || st['list-style'] || '').trim(); };
      const type = (kindOf(el) || el.attrs.type || kindOf(first) || '').split(/\s+/)[0];
      const plain = /^none$/i.test(type);
      const said = Math.round(Number(first?.attrs['aria-level']));
      const level = Math.min(8, said >= 1 ? said - 1 : outer.list ? outer.list.level + 1 : 0);
      const numbered = el.name === 'ol' ? !/^(disc|circle|square)$/i.test(type) : /^(decimal|lower|upper)/i.test(type);
      const start = Math.max(1, Math.min(32767, Math.round(Number(el.attrs.start)) || 1));
      const def = numbered
        ? { kind: 'number', format: LIST_FORMAT[type] || LIST_FORMAT[type.toLowerCase()] || '1', prefix: '', suffix: '.', start, display: 1, indent: 48 * (level + 1), hanging: 24 }
        : { kind: 'bullet', char: /circle/i.test(type) ? '◦' : /square/i.test(type) ? '▪' : BULLETS[level % 3], indent: 48 * (level + 1), hanging: 24 };
      let home = outer.list && !plain ? { id: outer.list.id, style: outer.list.style } : null;
      const had = home && lists.get(home.style)[level];
      if (!home || (had && (had.kind !== def.kind || had.format !== def.format || start > 1))) {
        listCount += 1;
        home = { id: `h${listCount}`, style: `HTML${listCount}` };
        if (!plain) lists.set(home.style, []);
      }
      if (!plain) lists.get(home.style)[level] ||= def;
      const items = [];
      for (const c of el.children || []) {
        if (typeof c === 'string') { if (!c.trim()) continue; } else if (hiddenOnPage(c)) continue;
        const list = plain ? null : { ...home, level };
        if (c.name === 'ul' || c.name === 'ol') { add(items, pastedList(c, { ...outer, list }, para)); continue; }
        const li = c.name === 'li';
        const inner = blocksOf(li ? c : { children: [c] }, { ...outer, para: li ? paragraphLook(c, para) : para, look: li ? { ...outer.look, ...looks(c) } : outer.look, list });
        let numberedYet = false;
        for (const b of inner) {
          if (!list || b.list !== list) continue;
          if (numberedYet) { delete b.list; b.indentLeft = def.indent; b.indentFirst = 0; }
          numberedYet = true;
        }
        add(items, inner);
      }
      return items;
    };
    const tableOf = (el, outer) => {
      const rowsOf = (n) => (n.children || []).flatMap((c) => (typeof c === 'string' ? [] : c.name === 'tr' ? [c] : ['thead', 'tbody', 'tfoot'].includes(c.name) ? rowsOf(c) : []));
      const trs = rowsOf(el);
      const grid = [];
      const taken = new Map(); // "row:col" → covered
      let widths = [];
      const colsOf = (n) => (n.children || []).flatMap((c) => (typeof c === 'string' ? [] : c.name === 'col' ? [c] : c.name === 'colgroup' ? colsOf(c) : []));
      for (const col of colsOf(el)) {
        const span = Math.max(1, Math.min(1000, Number(col.attrs.span) || 1));
        roomFor(span);
        const w = lengthPx(styleOf(col).width) ?? (Number(col.attrs.width) || null);
        for (let k = 0; k < span; k++) widths.push(w);
      }
      trs.forEach((tr, ri) => {
        const row = grid[ri] || (grid[ri] = []);
        let col = 0;
        for (const cell of tr.children || []) {
          if (typeof cell === 'string' || (cell.name !== 'td' && cell.name !== 'th')) continue;
          while (taken.has(`${ri}:${col}`)) { row[col] = { covered: true }; col += 1; }
          const colspan = Math.max(1, Math.min(64, Number(cell.attrs.colspan) || 1));
          const rowspan = Math.max(1, Math.min(trs.length - ri, Number(cell.attrs.rowspan) || 1));
          const st = styleOf(cell);
          const line = paste ? styleOf(tr) : {};
          const seen = colour(st['background-color'] || st.background || cell.attrs.bgcolor || line['background-color'] || line.background || (paste ? tr.attrs.bgcolor : null));
          const fill = paste && seen === '#FFFFFF' ? null : seen;
          const w = lengthPx(st.width) ?? (Number(cell.attrs.width) || null);
          if (w && colspan === 1 && widths[col] == null) widths[col] = w;
          const look = { ...outer.look, ...looks(cell) };
          // The cell's own colour is its background, not a highlight on its words.
          if (paste) look.highlight = null;
          const blocks = blocksOf(cell, { ...outer, para: paragraphLook(cell, {}), look, list: null, heading: null });
          row[col] = { blocks, colspan, rowspan, ...(fill ? { fill } : {}), ...(el.attrs.border && el.attrs.border !== '0' || (paste ? hasLine(st) : /solid|double/.test(st.border || '')) ? { border: true } : {}) };
          roomFor(rowspan * colspan);
          for (let r = 0; r < rowspan; r++) for (let k = 0; k < colspan; k++) if (r || k) taken.set(`${ri + r}:${col + k}`, true);
          for (let k = 1; k < colspan; k++) row[col + k] = { covered: true };
          col += colspan;
        }
        while (taken.has(`${ri}:${col}`)) { row[col] = { covered: true }; col += 1; }
      });
      const width = grid.reduce((most, r) => Math.max(most, r.length), 0);
      roomFor(grid.length * width);
      grid.forEach((row, ri) => { for (let c = 0; c < width; c++) if (!row[c]) row[c] = taken.has(`${ri}:${c}`) ? { covered: true } : { blocks: [], colspan: 1, rowspan: 1 }; });
      widths = Array.from({ length: width }, (_, i) => widths[i] ?? null);
      return { type: 'table', columns: widths, rows: grid };
    };

    inline(node, ctx.look);
    flush();
    return out;
  }

  const blocks = blocksOf(body, { para: {}, look: {}, list: null, heading: null, pre: false });
  if (paste) keepSeen(blocks, '#FFFFFF');
  return { blocks, lists, page: null, images, title };
}
