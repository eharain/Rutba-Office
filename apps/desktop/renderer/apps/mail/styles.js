// What a message's stylesheet and style attributes say about being seen, for
// holding hidden pictures (pictures.js). Not a browser's whole reading of CSS:
// the properties that hide something, and the selectors mail is written with
// (names, classes, ids, attributes, one inside another). A rule this does not
// read is passed over, and what it would hide is fetched with the rest: one
// for some widths of window only (@media with a condition), one with a state
// or a place among others (:hover, :first-child, +, ~), and the rest of the @ rules.

const blank = (length) => ' '.repeat(length);

/**
 * CSS as written with its comments blanked (`clean`), and the same with what
 * is inside quotes and brackets blanked too (`shape`), each as long as the
 * text itself: a brace or a semicolon in `shape` is one that means something.
 */
function read(css) {
  const text = String(css || '');
  if (!/["'(\\]|\/\*|<!--|-->/.test(text)) return { clean: text, shape: text };
  const n = text.length;
  const clean = [];
  const shape = [];
  let depth = 0;
  let i = 0;
  let from = 0; // What has not been written out yet.
  const flush = (to) => {
    if (to <= from) return;
    const part = text.slice(from, to);
    clean.push(part);
    shape.push(depth ? blank(part.length) : part);
    from = to;
  };
  const put = (to, cleaned, shaped) => {
    clean.push(cleaned);
    shape.push(shaped);
    i = to;
    from = to;
  };
  while (i < n) {
    const c = text[i];
    if (c === '\\') i += 2;
    else if (c === '/' && text[i + 1] === '*') {
      flush(i);
      const at = text.indexOf('*/', i + 2);
      const to = at < 0 ? n : at + 2;
      put(to, blank(to - i), blank(to - i));
    } else if (!depth && (text.startsWith('<!--', i) || text.startsWith('-->', i))) {
      flush(i);
      const to = i + (c === '<' ? 4 : 3);
      put(to, blank(to - i), blank(to - i));
    } else if (c === '"' || c === "'") {
      flush(i);
      let to = i + 1;
      while (to < n && text[to] !== c && text[to] !== '\n') to += text[to] === '\\' ? 2 : 1;
      to = Math.min(n, to + 1);
      put(to, text.slice(i, to), blank(to - i));
    } else if (c === '(') {
      flush(i);
      // An address with no quotes ends at the first bracket, whatever is in it.
      if (/url$/i.test(text.slice(Math.max(0, i - 3), i)) && !/^\s*["']/.test(text.slice(i + 1, i + 40))) {
        let to = i + 1;
        while (to < n && text[to] !== ')') to += text[to] === '\\' ? 2 : 1;
        to = Math.min(n, to + 1);
        put(to, text.slice(i, to), blank(to - i));
      } else {
        depth += 1;
        put(i + 1, '(', ' ');
      }
    } else if (c === ')' && depth) {
      flush(i);
      depth -= 1;
      put(i + 1, ')', ' ');
    } else i += 1;
  }
  flush(n);
  return { clean: clean.join(''), shape: shape.join('') };
}

/** A name or value with its escapes read: `displ\61 y` is display. */
const plain = (value) => (value.includes('\\')
  ? value.replace(/\\(?:([0-9a-f]{1,6})[ \t\n\f\r]?|([^\n]))/gi, (all, hex, char) => {
    if (!hex) return char;
    const code = parseInt(hex, 16);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
  })
  : value);

const GLOBAL = 'inherit|initial|unset|revert|revert-layer';
const LENGTH = new RegExp(`^(${GLOBAL}|auto|none|[+-]?(0+(\\.0*)?|\\.0+)|[+-]?([0-9]+(\\.[0-9]*)?|\\.[0-9]+)(%|[a-z]+)|(-webkit-|-moz-)?(min|max|fit)-content|(calc|min|max|clamp|var|fit-content)\\(.*\\)|stretch|-webkit-fill-available)$`);
/** The properties read, and what a browser takes for each: a value it does not know leaves the one before it standing. */
const READ = {
  display: new RegExp(`^(${GLOBAL}|none|block|inline|inline-block|flex|inline-flex|grid|inline-grid|contents|flow-root|list-item|inline-table|table(-[a-z-]+)?|-webkit-(inline-)?(box|flex)|(block|inline) (flow|flow-root|flex|grid|table))$`),
  visibility: new RegExp(`^(${GLOBAL}|visible|hidden|collapse)$`),
  opacity: new RegExp(`^(${GLOBAL}|[+-]?([0-9]+(\\.[0-9]*)?|\\.[0-9]+)%?|(calc|min|max|clamp|var)\\(.*\\))$`),
  overflow: new RegExp(`^(${GLOBAL}|(visible|hidden|clip|scroll|auto)( (visible|hidden|clip|scroll|auto))?)$`),
  width: LENGTH,
  height: LENGTH,
  'max-width': LENGTH,
  'max-height': LENGTH,
  padding: /./,
  'padding-top': LENGTH,
  'padding-bottom': LENGTH,
};

/** A list of declarations: each property read, with its value and whether it is marked important. */
function declared({ clean, shape }) {
  const said = new Map();
  let start = 0;
  while (start < shape.length) {
    let stop = shape.indexOf(';', start);
    if (stop < 0) stop = shape.length;
    const at = shape.indexOf(':', start);
    if (at >= 0 && at < stop) {
      const name = plain(clean.slice(start, at)).trim().toLowerCase();
      if (Object.hasOwn(READ, name)) {
        const written = plain(clean.slice(at + 1, stop)).trim().toLowerCase().replace(/\s+/g, ' ');
        const value = written.replace(/\s*!\s*important$/, '');
        const important = value !== written;
        if (READ[name].test(value) && (important || !said.get(name)?.important)) said.set(name, { value, important });
      }
    }
    start = stop + 1;
  }
  return said;
}

/** What a style attribute declares. */
export const declarationsOf = (style) => declared(read(style));

const ZERO = /^[+-]?(0+(\.0*)?|\.0+)([a-z]+|%)?$/;
const ONE_PIXEL = /^(0*\.[0-9]+|0*1(\.0*)?)px$/;
const tiny = (said, name) => {
  const value = said.get(name)?.value;
  return value !== undefined && (ZERO.test(value) || ONE_PIXEL.test(value));
};
const isZero = (value) => value.split(' ').every((v) => ZERO.test(v));

const SEEN = { gone: false, veiled: false, narrow: false, low: false, clips: false };

/**
 * What declarations say about being seen. `gone`: neither it nor anything in
 * it. `veiled`: out of sight, though something in it can be shown again.
 * `narrow` and `low`: a pixel wide, or high. `clips`: what does not fit is
 * cut off. Room made by padding is room something is seen in.
 */
export function saysHidden(said) {
  if (!said.size) return SEEN;
  const opacity = said.get('opacity')?.value || '';
  const padded = ['padding', 'padding-top', 'padding-bottom'].some((name) => said.has(name) && !isZero(said.get(name).value));
  return {
    gone: said.get('display')?.value === 'none' || (/^[+-]?[0-9.]+%?$/.test(opacity) && Number.parseFloat(opacity) <= (opacity.endsWith('%') ? 1 : 0.01)),
    veiled: /^(hidden|collapse)$/.test(said.get('visibility')?.value || ''),
    narrow: tiny(said, 'width') || tiny(said, 'max-width'),
    low: tiny(said, 'height') || tiny(said, 'max-height'),
    clips: /hidden|clip|scroll|auto/.test(said.get('overflow')?.value || '') && !padded,
  };
}

/** Whether a rule for these media is one a message on a screen always follows. */
const always = (media) => {
  const list = media.trim().toLowerCase();
  return !list || list.split(',').some((one) => /^(only\s+)?(all|screen)$/.test(one.trim()));
};

const NAME = /(?:[^\s.#[\]:>+~,*()="'\\{}]|\\[^\n])+/y;
const ATTRIBUTE = /\[\s*((?:[^\s\]=~|^$*"'\\]|\\.)+)\s*(?:([~|^$*]?)=\s*(?:"([^"]*)"|'([^']*)'|([^\s\]"']+))\s*([is])?\s*)?\]/iy;
/** As many boxes as a selector may name, and as many rules as are read: past it a sheet is not a message's. */
const PARTS = 12;
const RULES = 5000;

/** A selector as its parts, the last first; null for one this does not read. */
function selectorOf(text) {
  const parts = [];
  let part = null;
  let link = '';
  let i = 0;
  const weight = [0, 0, 0];
  const word = () => {
    NAME.lastIndex = i;
    const found = NAME.exec(text);
    if (!found) return null;
    i = NAME.lastIndex;
    return plain(found[0]);
  };
  const begin = () => {
    if (part) return;
    part = { name: '', id: '', classes: [], attributes: [], link };
    parts.push(part);
  };
  while (i < text.length) {
    const c = text[i];
    if (/\s|>/.test(c)) {
      const gap = /[\s>]+/y;
      gap.lastIndex = i;
      const found = gap.exec(text)[0];
      if (!part || found.split('>').length > 2) return null;
      link = found.includes('>') ? '>' : ' ';
      part = null;
      i = gap.lastIndex;
    } else if (c === '*') {
      if (part) return null;
      begin();
      i += 1;
    } else if (c === '.' || c === '#') {
      begin();
      i += 1;
      const name = word();
      if (!name) return null;
      if (c === '.') { part.classes.push(name); weight[1] += 1; } else { if (part.id && part.id !== name) return null; part.id = name; weight[0] += 1; }
    } else if (c === '[') {
      begin();
      ATTRIBUTE.lastIndex = i;
      const found = ATTRIBUTE.exec(text);
      if (!found) return null;
      const wanted = found[3] ?? found[4] ?? found[5];
      part.attributes.push({ name: plain(found[1]).toLowerCase(), how: found[2] || '', wanted: wanted === undefined ? null : plain(wanted), loose: Boolean(found[6]) && found[6].toLowerCase() === 'i' });
      weight[1] += 1;
      i = ATTRIBUTE.lastIndex;
    } else {
      if (part) return null;
      const name = word();
      if (!name) return null;
      begin();
      part.name = name.toLowerCase();
      weight[2] += 1;
    }
  }
  if (!part || parts.length > PARTS) return null;
  return { parts: parts.reverse(), weight: weight[0] * 1e8 + weight[1] * 1e4 + weight[2] };
}

/**
 * A stylesheet's rules that hide or show, in order, and where each rule that
 * hides what it draws is written (`hiding`, whatever it is for).
 */
export function stylesOf(css, { media = '' } = {}) {
  if (!css) return { rules: [], hiding: [] };
  const { clean, shape } = read(css);
  const rules = [];
  const hiding = [];
  const inside = [{ follows: always(media) }];
  const mark = /[{};]/g;
  let start = 0;
  for (;;) {
    mark.lastIndex = start;
    let found = mark.exec(shape);
    // A semicolon ends an @ rule only: before a rule's brace it is part of a selector nobody reads.
    const at = /^\s*@/.test(shape.slice(start, start + 200)) || /^\s{200}\s*@/.test(shape.slice(start));
    while (found && found[0] === ';' && !at) found = mark.exec(shape);
    if (!found) return { rules, hiding };
    const { index } = found;
    if (found[0] === ';') { start = index + 1; continue; }
    if (found[0] === '}') {
      if (inside.length > 1) inside.pop();
      start = index + 1;
      continue;
    }
    const lead = clean.slice(start, index).trim();
    if (at && /^@media\b/i.test(lead)) {
      inside.push({ follows: inside.at(-1).follows && always(lead.slice(6)) });
      start = index + 1;
      continue;
    }
    // The rest of the block, with the blocks inside it.
    let depth = 1;
    let nested = -1;
    let stop = shape.length;
    const brace = /[{}]/g;
    brace.lastIndex = index + 1;
    for (let b = brace.exec(shape); b; b = brace.exec(shape)) {
      if (b[0] === '{') { depth += 1; if (nested < 0) nested = b.index; } else if ((depth -= 1) === 0) { stop = b.index; break; }
    }
    const end = nested < 0 ? stop : nested;
    if (!at) {
      const said = declared({ clean: clean.slice(index + 1, end), shape: shape.slice(index + 1, end) });
      if (said.size) {
        const hides = saysHidden(said);
        if (hides.gone || hides.veiled || (hides.narrow && hides.low)) hiding.push({ from: index + 1, to: end });
        if (inside.at(-1).follows && rules.length < RULES) {
          const names = shape.slice(start, index);
          let from = 0;
          for (const one of names.split(',')) {
            const selector = selectorOf(clean.slice(start + from, start + from + one.length).trim());
            from += one.length + 1;
            if (selector) rules.push({ ...selector, said });
          }
        }
      }
    }
    start = stop + 1;
  }
}

function attributeFits(me, { name, how, wanted, loose }) {
  let has = me.value(name);
  if (has === undefined) return false;
  if (wanted === null) return true;
  let want = wanted;
  if (loose) { has = has.toLowerCase(); want = want.toLowerCase(); }
  if (!how) return has === want;
  if (!want) return false;
  if (how === '~') return has.split(/\s+/).includes(want);
  if (how === '|') return has === want || has.startsWith(`${want}-`);
  if (how === '^') return has.startsWith(want);
  if (how === '$') return has.endsWith(want);
  return has.includes(want);
}

const fits = (me, part) => (!part.name || part.name === me.name) && (!part.id || part.id === me.id)
  && part.classes.every((c) => me.classes.has(c)) && part.attributes.every((a) => attributeFits(me, a));

/** The rules of a message, kept by what their last part names so that few are tried for each tag. */
export function createRules({ spent = () => {} } = {}) {
  const kept = new Map();
  let order = 0;
  /** Whether the parts from `p` on are among the boxes up to `b`. */
  const within = (parts, p, boxes, b) => {
    if (p === parts.length) return true;
    for (let at = b; at >= 0; at -= 1) {
      if (spent(1) === false) return true;
      if (fits(boxes[at], parts[p]) && within(parts, p + 1, boxes, at - 1)) return true;
      if (parts[p - 1].link === '>') return false;
    }
    return false;
  };
  return {
    add(rules) {
      for (const rule of rules) {
        const [last] = rule.parts;
        const key = last.id ? `#${last.id}` : last.classes.length ? `.${last.classes[0]}` : last.name || '*';
        if (!kept.has(key)) kept.set(key, []);
        kept.get(key).push({ ...rule, order: order += 1 });
      }
    },
    /** The rules for an element with these boxes around it, the nearest last. */
    matching(me, boxes) {
      if (!order) return [];
      const out = [];
      if (spent(0) === false) return out;
      for (const key of ['*', me.name, ...(me.id ? [`#${me.id}`] : []), ...[...me.classes].map((c) => `.${c}`)]) {
        for (const rule of kept.get(key) || []) {
          if (spent(1) === false) return out;
          if (fits(me, rule.parts[0]) && within(rule.parts, 1, boxes, boxes.length - 1)) out.push(rule);
        }
      }
      return out;
    },
  };
}

/** What holds in the end: important before not, a tag's own style before a sheet, the more exact selector, the later rule. */
export function cascade(rules, own) {
  if (!rules.length) return own;
  const out = new Map();
  const ordered = [...rules].sort((a, b) => a.weight - b.weight || a.order - b.order);
  for (const said of [...ordered.map((r) => r.said), own]) {
    for (const [name, one] of said) if (one.important || !out.get(name)?.important) out.set(name, one);
  }
  return out;
}
