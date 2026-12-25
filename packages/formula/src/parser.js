/**
 * Formula tokenizer and parser.
 *
 * Produces an AST from formula text. Operator precedence follows the spreadsheet
 * convention, which differs from most programming languages in two ways worth
 * knowing:
 *
 *   - `^` binds TIGHTER than unary minus, so `-2^2` is `-4`, not `4`.
 *   - `%` is a POSTFIX operator: `50%` is `0.5`, and `A1%` is `A1/100`.
 *
 * Precedence, loosest to tightest:
 *   comparison  =  <>  <  >  <=  >=
 *   concat      &
 *   additive    +  -
 *   multiplic.  *  /
 *   power       ^
 *   unary       -x  +x
 *   postfix     x%
 *   reference   A1  A1:B2  Sheet!A1  NAME
 *
 * Reference syntax handled: relative (A1), absolute ($A$1), mixed ($A1, A$1),
 * ranges (A1:B2), sheet-qualified (Sheet1!A1, 'My Sheet'!A1), whole columns
 * (A:A) and rows (1:1), and defined names.
 */
import { ERR } from './values.js';

// ---- tokenizer -----------------------------------------------------------

const T = {
  NUMBER: 'number', STRING: 'string', BOOL: 'bool', ERROR: 'error',
  REF: 'ref', NAME: 'name', FUNC: 'func', STRUCT: 'struct',
  OP: 'op', LPAREN: '(', RPAREN: ')', COMMA: ',', COLON: ':', PERCENT: '%',
  LBRACE: '{', RBRACE: '}', SEMI: ';',
};

const REF_RE = /^(?:(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_.]*))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\p{L}\p{N}_(])/u;
const COL_RANGE_RE = /^(?:(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_.]*))!)?(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_(])/u;
const ROW_RANGE_RE = /^(?:(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_.]*))!)?(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\p{L}\p{N}_(])/u;
const NAME_RE = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u;
// A run of sheets, the same cells on each: Week1:Week4!F8, 'Week 1:Week 4'!A1:B2.
const SHEETS_RE = /^(?:'((?:[^':]|'')+):((?:[^':]|'')+)'|([\p{L}_][\p{L}\p{N}_.]*):([\p{L}_][\p{L}\p{N}_.]*))!(\$?[A-Za-z]{1,3}\$?\d{1,7})(?::(\$?[A-Za-z]{1,3}\$?\d{1,7}))?(?![\p{L}\p{N}_(])/u;
const ERROR_RE = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|CIRCULAR!|SPILL!|CALC!)/;

export function tokenize(input) {
  const src = String(input).startsWith('=') ? String(input).slice(1) : String(input);
  const tokens = [];
  let i = 0;
  /** How deep inside an array constant we are, which decides what `;` means. */
  let braces = 0;

  const prev = () => tokens[tokens.length - 1];
  // A '-' is unary when nothing value-like precedes it.
  const expectsValue = () => {
    const p = prev();
    return !p || p.type === T.OP || p.type === T.LPAREN || p.type === T.COMMA || p.type === T.COLON || p.type === T.LBRACE || p.type === T.SEMI;
  };

  // The text inside a structured reference's OUTER brackets, from `[` at
  // `from`. Brackets nest one level (`[[#Data],[Qty]]`) and `'` escapes the
  // next character inside a column name (`'[`, `']`, `''`).
  const scanBrackets = (from) => {
    let depth = 0;
    let j = from;
    while (j < src.length) {
      const c = src[j];
      if (c === "'") { j += 2; continue; }
      if (c === '[') depth += 1;
      else if (c === ']') {
        depth -= 1;
        if (depth === 0) return { inner: src.slice(from + 1, j), end: j + 1 };
      }
      j += 1;
    }
    throw ERR.VALUE('unterminated "[" in a table reference');
  };

  // Where each token sits in `src` — [pos, end) — for the stepping
  // evaluator, which shows a formula with the part it evaluates next
  // underlined. A token pushed during one pass of the loop below spans from
  // where that pass began to where it left `i`; the two that need a tighter
  // span (a function's name and its bracket, a name followed by spaces) set
  // their own.
  let stamped = 0;
  let passStart = 0;
  const stamp = () => {
    for (let k = stamped; k < tokens.length; k++) {
      if (tokens[k].pos === undefined) tokens[k].pos = passStart;
      if (tokens[k].end === undefined) tokens[k].end = i;
    }
    stamped = tokens.length;
    passStart = i;
  };

  while (i < src.length) {
    stamp();
    const ch = src[i];

    if (/\s/.test(ch)) { i += 1; continue; }

    // A bare `[` opens a this-table reference — `[@Qty]` inside the table
    // the formula lives in.
    if (ch === '[') {
      const { inner, end } = scanBrackets(i);
      tokens.push({ type: T.STRUCT, table: null, inner });
      i = end;
      continue;
    }

    if (ch === '"') {
      let j = i + 1;
      let out = '';
      while (j < src.length) {
        if (src[j] === '"') {
          if (src[j + 1] === '"') { out += '"'; j += 2; continue; } // "" is an escaped quote
          break;
        }
        out += src[j];
        j += 1;
      }
      if (j >= src.length) throw ERR.VALUE('unterminated string');
      tokens.push({ type: T.STRING, value: out });
      i = j + 1;
      continue;
    }

    const errMatch = ERROR_RE.exec(src.slice(i));
    if (errMatch) {
      tokens.push({ type: T.ERROR, value: errMatch[0] });
      i += errMatch[0].length;
      continue;
    }

    // A whole row, 1:1 or $2:$5, before the number its first digits would be read as.
    if (/[\d$]/.test(ch)) {
      const rows = ROW_RANGE_RE.exec(src.slice(i));
      if (rows) {
        tokens.push({ type: T.REF, kind: 'rowRange', text: rows[0] });
        i += rows[0].length;
        continue;
      }
    }

    if (/\d/.test(ch) || (ch === '.' && /\d/.test(src[i + 1] ?? ''))) {
      const m = /^\d*\.?\d+([eE][+-]?\d+)?/.exec(src.slice(i));
      tokens.push({ type: T.NUMBER, value: Number(m[0]) });
      i += m[0].length;
      continue;
    }

    // References must be tried before names, and the widest form first.
    const slice = src.slice(i);
    // A run of sheets before any other: Q1:Q4!B2 would read as a range from Q1.
    const sheets = SHEETS_RE.exec(slice);
    if (sheets) {
      const plain = (q, bare) => (q !== undefined ? q.replace(/''/g, "'") : bare);
      tokens.push({ type: T.REF, kind: 'sheets', text: sheets[0], first: plain(sheets[1], sheets[3]), last: plain(sheets[2], sheets[4]), from: sheets[5], to: sheets[6] ?? null });
      i += sheets[0].length;
      continue;
    }
    const colRange = COL_RANGE_RE.exec(slice);
    if (colRange) {
      tokens.push({ type: T.REF, kind: 'colRange', text: colRange[0] });
      i += colRange[0].length;
      continue;
    }
    const rowRange = ROW_RANGE_RE.exec(slice);
    if (rowRange && /^[^A-Za-z]/.test(slice)) {
      tokens.push({ type: T.REF, kind: 'rowRange', text: rowRange[0] });
      i += rowRange[0].length;
      continue;
    }
    const ref = REF_RE.exec(slice);
    if (ref) {
      // `A1#` is the spill-range operator: the whole range A1 spills into.
      const spill = src[i + ref[0].length] === '#';
      tokens.push({ type: T.REF, kind: 'cell', text: ref[0], spill });
      i += ref[0].length + (spill ? 1 : 0);
      continue;
    }

    if (NAME_RE.test(slice)) {
      const m = NAME_RE.exec(slice);
      let name = m[0];
      let j = i + name.length;
      let nameEnd = j;
      // A name butted straight against `[` is a table reference: Table1[Qty].
      if (src[j] === '[') {
        const { inner, end } = scanBrackets(j);
        tokens.push({ type: T.STRUCT, table: name, inner });
        i = end;
        continue;
      }
      while (j < src.length && /\s/.test(src[j])) j += 1;
      if (src[j] === '(') {
        // Excel prefixes a function newer than 2007 with `_xlfn.` in the file
        // (and a worksheet-only one with `_xlws.`) so an old Excel shows a
        // #NAME? rather than a wrong number. The prefix is the file's, not
        // the function's: CEILING.MATH is CEILING.MATH.
        tokens.push({ type: T.FUNC, value: name.toUpperCase().replace(/^_XL(FN|WS|PM|LM|ETN|DLM|OP)\./, ''), pos: i, end: nameEnd });

        tokens.push({ type: T.LPAREN, pos: j, end: j + 1 });
        i = j + 1;
        continue;
      }
      // Sheet-qualified names, e.g. Budget!Total
      if (src[j] === '!') {
        const after = NAME_RE.exec(src.slice(j + 1));
        if (after) {
          name = name + '!' + after[0];
          j = j + 1 + after[0].length;
          nameEnd = j;
        }
      }
      const upper = name.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') tokens.push({ type: T.BOOL, value: upper === 'TRUE', pos: i, end: nameEnd });
      else tokens.push({ type: T.NAME, value: name, pos: i, end: nameEnd });
      i = j;
      continue;
    }

    if (ch === '(') { tokens.push({ type: T.LPAREN }); i += 1; continue; }
    if (ch === ')') { tokens.push({ type: T.RPAREN }); i += 1; continue; }
    // An array constant: {1,2;3,4} is two rows of two. Inside the braces a
    // semicolon starts a row; outside them it is what a great many locales
    // type instead of a comma between arguments, which is why it has meant
    // "comma" here since the first version.
    if (ch === '{') { tokens.push({ type: T.LBRACE }); braces += 1; i += 1; continue; }
    if (ch === '}') { tokens.push({ type: T.RBRACE }); braces = Math.max(0, braces - 1); i += 1; continue; }
    if (ch === ';') { tokens.push({ type: braces > 0 ? T.SEMI : T.COMMA }); i += 1; continue; }
    if (ch === ',') { tokens.push({ type: T.COMMA }); i += 1; continue; }
    if (ch === ':') { tokens.push({ type: T.COLON }); i += 1; continue; }
    if (ch === '%') { tokens.push({ type: T.PERCENT }); i += 1; continue; }

    const two = src.slice(i, i + 2);
    if (['<=', '>=', '<>'].includes(two)) { tokens.push({ type: T.OP, value: two }); i += 2; continue; }
    if ('+-*/^&=<>'.includes(ch)) {
      const unary = (ch === '-' || ch === '+') && expectsValue();
      tokens.push({ type: T.OP, value: ch, unary });
      i += 1;
      continue;
    }

    if (ch === '@' && expectsValue()) { tokens.push({ type: T.OP, value: '@', unary: true }); i += 1; continue; }

    throw ERR.VALUE('unexpected character "' + ch + '" at position ' + i);
  }
  stamp();
  return tokens;
}

// ---- reference parsing ---------------------------------------------------

export function colToIndex(letters) {
  let n = 0;
  for (const c of letters.toUpperCase()) n = n * 26 + (c.charCodeAt(0) - 64);
  return n - 1;
}
export function indexToCol(n) {
  let s = '';
  let v = n + 1;
  while (v > 0) {
    const r = (v - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    v = Math.floor((v - 1) / 26);
  }
  return s;
}

const unquoteSheet = (q, plain) => (q ? q.replace(/''/g, "'") : plain) ?? null;

/** Parse reference text into a structured node. */
export function parseReference(text) {
  const colRange = COL_RANGE_RE.exec(text);
  if (colRange && colRange[0] === text) {
    return {
      type: 'range',
      sheet: unquoteSheet(colRange[1], colRange[2]),
      start: { col: colToIndex(colRange[4]), row: 0, colAbs: !!colRange[3], rowAbs: true },
      end: { col: colToIndex(colRange[6]), row: 1048575, colAbs: !!colRange[5], rowAbs: true },
      wholeColumn: true,
    };
  }
  const rowRange = ROW_RANGE_RE.exec(text);
  if (rowRange && rowRange[0] === text) {
    return {
      type: 'range',
      sheet: unquoteSheet(rowRange[1], rowRange[2]),
      start: { col: 0, row: Number(rowRange[4]) - 1, colAbs: true, rowAbs: !!rowRange[3] },
      end: { col: 16383, row: Number(rowRange[6]) - 1, colAbs: true, rowAbs: !!rowRange[5] },
      wholeRow: true,
    };
  }
  const m = REF_RE.exec(text);
  if (!m || m[0] !== text) throw ERR.REF('cannot parse reference "' + text + '"');
  return {
    type: 'cell',
    sheet: unquoteSheet(m[1], m[2]),
    col: colToIndex(m[4]),
    row: Number(m[6]) - 1,
    colAbs: !!m[3],
    rowAbs: !!m[5],
  };
}

// ---- structured references -----------------------------------------------

/** Undo the `'` escaping a structured column name uses for [ ] ' # @. */
const unescapeStructName = (s) => s.replace(/'(.)/g, '$1');

const STRUCT_AREAS = {
  '#ALL': 'all', '#DATA': 'data', '#HEADERS': 'headers', '#TOTALS': 'totals',
  '#THIS ROW': 'thisRow',
};

/**
 * The inside of a structured reference's outer brackets, as an area and a
 * column span.
 *
 * Forms honoured — the ones Excel actually writes into files:
 *   ``            the data body            `#All` etc.   an area keyword
 *   `Qty`         one column's data        `@Qty`        this row's cell
 *   `@`           this row, all columns
 *   `[#Data],[Qty]`  area + column         `[Qty]:[Total]` a column span
 *   `[#All],[A]:[B]` both together
 */
function parseStructSpec(inner) {
  const spec = { area: 'data', thisRow: false, startCol: null, endCol: null };
  const text = inner.trim();
  if (text === '') return spec;

  // Split the two-part form on top-level commas; single-part text is one item.
  const items = [];
  if (text.startsWith('[')) {
    let depth = 0;
    let current = '';
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (c === "'") { current += text.slice(i, i + 2); i += 1; continue; }
      if (c === '[') depth += 1;
      if (c === ']') depth -= 1;
      if (c === ',' && depth === 0) { items.push(current); current = ''; continue; }
      current += c;
    }
    items.push(current);
  } else {
    items.push(text);
  }

  const stripBrackets = (s) => {
    const trimmed = s.trim();
    return trimmed.startsWith('[') && trimmed.endsWith(']') ? trimmed.slice(1, -1) : trimmed;
  };

  for (const rawItem of items) {
    const trimmed = rawItem.trim();
    // A column span: [A]:[B] at the top level of one item.
    const span = /^\[([\s\S]*?)\]\s*:\s*\[([\s\S]*?)\]$/.exec(trimmed);
    if (span) {
      spec.startCol = unescapeStructName(span[1]);
      spec.endCol = unescapeStructName(span[2]);
      continue;
    }
    const item = stripBrackets(trimmed);
    const area = STRUCT_AREAS[item.toUpperCase()];
    if (area === 'thisRow') { spec.thisRow = true; continue; }
    if (area) { spec.area = area; continue; }
    if (item.startsWith('@')) {
      spec.thisRow = true;
      const col = item.slice(1);
      if (col) spec.startCol = unescapeStructName(col);
      continue;
    }
    spec.startCol = unescapeStructName(item);
  }
  if (spec.endCol && !spec.startCol) spec.startCol = spec.endCol;
  if (spec.startCol && !spec.endCol) spec.endCol = spec.startCol;
  return spec;
}

// ---- parser --------------------------------------------------------------

const COMPARISON = ['=', '<>', '<', '>', '<=', '>='];

/**
 * Parse formula text into an AST.
 *
 * With `{ spans: true }` every node also carries `span: [start, end)` — where
 * it sits in the formula with its leading `=` taken off — and a bracketed one
 * `outer`, the same with its brackets. Only the stepping evaluator asks for
 * them; every other caller gets exactly the nodes it always had.
 */
export function parse(input, { spans = false } = {}) {
  // Excel's own limit on a formula's length. A file made to be hard (A1+A1+... sixty thousand times, or brackets
  // as deep) gave a tree whose walks ran out of stack on the document thread; refused here, the cell keeps the
  // answer its file stored, as a formula this program cannot read does.
  if (String(input).replace(/^=/, '').length > MOST_FORMULA_CHARS) throw ERR.VALUE(`a formula longer than ${MOST_FORMULA_CHARS} characters, Excel's limit`);
  const tree = parseTree(input, { spans });
  if (deeperThan(tree, MOST_FORMULA_DEPTH)) throw ERR.VALUE(`a formula nested more than ${MOST_FORMULA_DEPTH} deep`);
  return tree;
}

/** Excel's limit on the characters in a formula. */
export const MOST_FORMULA_CHARS = 8192;
/**
 * How deep a formula's tree may go. Within Excel's length the deepest tree is 1+1+... (4,096 levels), and
 * every walk over it was held to run on a worker thread's stack; past that, a tree is not one Excel would write.
 */
export const MOST_FORMULA_DEPTH = 5000;

/** Whether a tree goes deeper than `most`, found without recursion so the check itself cannot run out of stack. */
function deeperThan(root, most) {
  const stack = [[root, 1]];
  while (stack.length) {
    const [n, d] = stack.pop();
    if (!n || typeof n !== 'object') continue;
    if (d > most) return true;
    for (const key of Object.keys(n)) {
      if (key === 'span' || key === 'outer') continue;
      const v = n[key];
      if (Array.isArray(v)) { for (const x of v) if (x && typeof x === 'object') stack.push([x, d + 1]); } else if (v && typeof v === 'object') stack.push([v, d + 1]);
    }
  }
  return false;
}

function parseTree(input, { spans = false } = {}) {
  const tokens = tokenize(input);
  let pos = 0;
  const ext = (node) => node.outer ?? node.span;
  const mark = spans
    ? (node, start, end) => { node.span = [start, end]; return node; }
    : (node) => node;
  const joined = (node, a, b) => (spans ? mark(node, ext(a)[0], ext(b)[1]) : node);

  const peek = () => tokens[pos];
  const next = () => tokens[pos++];
  const at = (type, value) => peek() && peek().type === type && (value === undefined || peek().value === value);
  const expect = (type) => {
    if (!at(type)) throw ERR.VALUE('expected ' + type + ' but found ' + (peek() ? (peek().value ?? peek().type) : 'end of formula'));
    return next();
  };

  function parseComparison() {
    let left = parseConcat();
    while (peek() && peek().type === T.OP && COMPARISON.includes(peek().value)) {
      const op = next().value;
      const right = parseConcat();
      left = joined({ type: 'binary', op, left, right }, left, right);
    }
    return left;
  }
  function parseConcat() {
    let left = parseAdditive();
    while (at(T.OP, '&')) {
      next();
      const right = parseAdditive();
      left = joined({ type: 'binary', op: '&', left, right }, left, right);
    }
    return left;
  }
  function parseAdditive() {
    let left = parseMultiplicative();
    while (peek() && peek().type === T.OP && !peek().unary && (peek().value === '+' || peek().value === '-')) {
      const op = next().value;
      const right = parseMultiplicative();
      left = joined({ type: 'binary', op, left, right }, left, right);
    }
    return left;
  }
  function parseMultiplicative() {
    let left = parsePower();
    while (peek() && peek().type === T.OP && (peek().value === '*' || peek().value === '/')) {
      const op = next().value;
      const right = parsePower();
      left = joined({ type: 'binary', op, left, right }, left, right);
    }
    return left;
  }
  // Excel's order, which is not algebra's: a sign binds tighter than ^, so
  // -2^2 is 4, and ^ runs left to right, so 2^3^2 is 64.
  function parsePower() {
    let left = parseUnary();
    while (at(T.OP, '^')) {
      next();
      const right = parseUnary();
      left = joined({ type: 'binary', op: '^', left, right }, left, right);
    }
    return left;
  }
  function parseUnary() {
    if (peek() && peek().type === T.OP && peek().unary && peek().value !== '@') {
      const opTok = next();
      const operand = parseUnary();
      const node = { type: 'unary', op: opTok.value, operand };
      return spans ? mark(node, opTok.pos, ext(operand)[1]) : node;
    }
    return parsePostfix();
  }
  /** What a call is handed, up to its closing bracket. One left empty, as the second in IF(A1,,5), has its place kept: see empty-arguments.js. */
  function parseArguments() {
    const args = [];
    if (at(T.RPAREN)) return args;
    for (;;) {
      args.push(at(T.COMMA) || at(T.RPAREN) ? mark({ type: 'empty' }, peek().pos, peek().pos) : parseComparison());
      if (!at(T.COMMA)) return args;
      next();
    }
  }
  function parsePostfix() {
    let node = parsePrimary();
    // A LAMBDA called where it is written — LAMBDA(x, x+1)(5) — or the
    // LAMBDA another call hands back, called in turn.
    while (at(T.LPAREN) && (node.type === 'call' || node.type === 'invoke')) {
      next();
      const args = parseArguments();
      const close = expect(T.RPAREN);
      node = spans ? mark({ type: 'invoke', callee: node, args }, ext(node)[0], close.end) : { type: 'invoke', callee: node, args };
    }
    while (at(T.PERCENT)) {
      const pct = next();
      const wrapped = { type: 'unary', op: '%', operand: node };
      node = spans ? mark(wrapped, ext(node)[0], pct.end) : wrapped;
    }
    return node;
  }

  function parsePrimary() {
    const t = peek();
    if (!t) throw ERR.VALUE('formula ended unexpectedly');

    // `@` holds tighter than any operator: it says which value, and the rest works on that.
    if (t.type === T.OP && t.value === '@') {
      next();
      const operand = parsePrimary();
      const node = { type: 'unary', op: '@', operand };
      return spans ? mark(node, t.pos, ext(operand)[1]) : node;
    }

    if (t.type === T.NUMBER) { next(); return mark({ type: 'literal', value: t.value }, t.pos, t.end); }
    if (t.type === T.STRING) { next(); return mark({ type: 'literal', value: t.value }, t.pos, t.end); }
    if (t.type === T.BOOL) { next(); return mark({ type: 'literal', value: t.value }, t.pos, t.end); }
    if (t.type === T.ERROR) { next(); return mark({ type: 'errorLiteral', value: t.value }, t.pos, t.end); }

    if (t.type === T.LPAREN) {
      next();
      const inner = parseComparison();
      const close = expect(T.RPAREN);
      // The brackets belong to the text round the node, not to the node:
      // `outer` is how far a parent reaches to take them in.
      if (spans) inner.outer = [t.pos, close.end];
      return inner;
    }

    if (t.type === T.FUNC) {
      const name = next().value;
      expect(T.LPAREN);
      const args = parseArguments();
      const close = expect(T.RPAREN);
      return mark({ type: 'call', name, args }, t.pos, close.end);
    }

    if (t.type === T.REF && t.kind === 'sheets') {
      const tok = next();
      const from = parseReference(tok.from);
      const ref = tok.to ? { type: 'range', sheet: null, start: from, end: parseReference(tok.to) } : from;
      return mark({ type: 'sheets', first: tok.first, last: tok.last, ref }, tok.pos, tok.end);
    }

    if (t.type === T.REF) {
      const first = next();
      const startNode = parseReference(first.text);
      // A spill reference stands alone — it IS a range, so it heads no other.
      if (first.spill) return mark({ ...startNode, type: 'spillref' }, first.pos, first.end);
      if (at(T.COLON) && startNode.type === 'cell') {
        next();
        const endTok = expect(T.REF);
        const endNode = parseReference(endTok.text);
        if (endNode.type !== 'cell') throw ERR.REF('bad range end "' + endTok.text + '"');
        return mark({
          type: 'range',
          sheet: startNode.sheet ?? endNode.sheet,
          start: startNode,
          end: endNode,
        }, first.pos, endTok.end);
      }
      return mark(startNode, first.pos, first.end);
    }

    // An array constant. Excel writes rows with `;` and columns with `,`, and
    // pads a ragged one with #N/A so that every row is the width of the
    // widest — which is what makes {1,2;3} a 2×2 rather than an error.
    if (t.type === T.LBRACE) {
      next();
      const rows = [[]];
      if (peek().type !== T.RBRACE) {
        for (;;) {
          rows[rows.length - 1].push(parseComparison());
          const after = peek();
          if (after.type === T.COMMA) { next(); continue; }
          if (after.type === T.SEMI) { next(); rows.push([]); continue; }
          break;
        }
      }
      const close = expect(T.RBRACE);
      return mark({ type: 'array', rows }, t.pos, close.end);
    }

    if (t.type === T.NAME) { next(); return mark({ type: 'name', name: t.value }, t.pos, t.end); }

    if (t.type === T.STRUCT) {
      next();
      return mark({ type: 'structref', table: t.table, ...parseStructSpec(t.inner) }, t.pos, t.end);
    }

    throw ERR.VALUE('unexpected ' + (t.value ?? t.type));
  }

  const ast = parseComparison();
  if (pos < tokens.length) {
    throw ERR.VALUE('unexpected trailing input near "' + (peek().value ?? peek().type) + '"');
  }
  return ast;
}

/**
 * Shift a formula's RELATIVE references by (dr, dc) — what copying a formula
 * one cell down or right means. `$` pins an axis exactly as it does in a
 * spreadsheet, quoted strings and quoted sheet names pass through untouched,
 * and a reference pushed off the sheet's edge becomes `#REF!`, which is the
 * honest answer rather than a wrapped-around cell.
 *
 * Text-level rather than AST-level, deliberately: the result must preserve
 * every space, comma and function name exactly as typed, because this string
 * goes back into the cell as what the user "wrote".
 *
 * `mapCell(row, col, rowAbsolute, colAbsolute)`, when given, places each
 * single-cell reference itself, answering `[row, col]` — what turning a
 * formula with its block (transposeFormula) needs.
 */
export function shiftFormula(formula, dr, dc, mapCell = null) {
  const MAX_ROWS = 1048576;
  const MAX_COLS = 16384;
  const src = String(formula);
  let out = '';
  let i = 0;

  const copyQuoted = (quote) => {
    let j = i + 1;
    while (j < src.length) {
      if (src[j] === quote) {
        if (src[j + 1] === quote) { j += 2; continue; } // doubled quote is an escape
        break;
      }
      j += 1;
    }
    out += src.slice(i, Math.min(j + 1, src.length));
    i = j + 1;
  };

  while (i < src.length) {
    const ch = src[i];
    if (ch === '"' || ch === "'") { copyQuoted(ch); continue; }

    // A structured reference's brackets hold column LABELS, not references —
    // [B2] names a column called B2 — so everything to the matching `]`
    // passes through verbatim. `'` escapes one character inside, and the
    // two-part form nests brackets one level.
    if (ch === '[') {
      let depth = 0;
      let j = i;
      while (j < src.length) {
        const c = src[j];
        if (c === "'") { j += 2; continue; }
        if (c === '[') depth += 1;
        else if (c === ']') { depth -= 1; if (depth === 0) { j += 1; break; } }
        j += 1;
      }
      out += src.slice(i, j);
      i = j;
      continue;
    }

    // A reference must not begin mid-name: after `LOG` the `10(` is a call,
    // and after `TAX_` the `A1` is part of a defined name.
    const prev = out[out.length - 1] ?? '';
    if (!/[A-Za-z0-9_.$]/.test(prev)) {
      const slice = src.slice(i);

      const cell = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w(])/.exec(slice);
      // A sheet's name that reads as a cell, Q1!B2 or the run Q1:Q4!B2, is a
      // name, as the parser reads it: it goes through as written.
      if (cell && prev !== '!' && !cell[1] && !cell[3]) {
        const after = slice.slice(cell[0].length);
        const run = /^:[\p{L}_][\p{L}\p{N}_.]*(?=!)/u.exec(after);
        if (after.startsWith('!') || run) {
          const name = cell[0] + (after.startsWith('!') ? '' : run[0]);
          out += name;
          i += name.length;
          continue;
        }
      }
      if (cell) {
        let col = colToIndex(cell[2]);
        let row = Number(cell[4]) - 1;
        if (mapCell) [row, col] = mapCell(row, col, Boolean(cell[3]), Boolean(cell[1]));
        else {
          if (!cell[1]) col += dc;
          if (!cell[3]) row += dr;
        }
        if (row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS) {
          out += '#REF!';
        } else {
          out += cell[1] + indexToCol(col) + cell[3] + (row + 1);
        }
        i += cell[0].length;
        continue;
      }

      const colRange = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(])/.exec(slice);
      if (colRange) {
        const a = colToIndex(colRange[2]) + (colRange[1] ? 0 : dc);
        const b = colToIndex(colRange[4]) + (colRange[3] ? 0 : dc);
        if (a < 0 || b < 0 || a >= MAX_COLS || b >= MAX_COLS) out += '#REF!';
        else out += colRange[1] + indexToCol(a) + ':' + colRange[3] + indexToCol(b);
        i += colRange[0].length;
        continue;
      }

      const rowRange = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w(])/.exec(slice);
      if (rowRange) {
        const a = Number(rowRange[2]) - 1 + (rowRange[1] ? 0 : dr);
        const b = Number(rowRange[4]) - 1 + (rowRange[3] ? 0 : dr);
        if (a < 0 || b < 0 || a >= MAX_ROWS || b >= MAX_ROWS) out += '#REF!';
        else out += rowRange[1] + (a + 1) + ':' + rowRange[3] + (b + 1);
        i += rowRange[0].length;
        continue;
      }
    }

    out += ch;
    i += 1;
  }
  return out;
}

/**
 * A formula after cells were cut and pasted, as Excel rewrites every one:
 * a reference that names only cells inside the moved block `from`
 * (`{ sheet, top, left, bottom, right }`) follows them to where they went,
 * `to` (`{ sheet, row, col }`, the block's new top-left), dollar signs
 * and all; any other stays. `home` is the sheet the formula was on, for
 * the references that name no sheet, and `newHome` the sheet it is on now
 * — a formula that moved to another sheet names the sheet of what it still
 * reads where it named none. A range only partly inside stays as it was.
 */
export function moveReferences(formula, { home, newHome = home, from, to }) {
  const src = String(formula);
  const same = (a, b) => String(a ?? '').toLowerCase() === String(b ?? '').toLowerCase();
  const quote = (name) => (/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(?:R\d*C?\d*|C\d*)$/i.test(name) ? name : "'" + String(name).replace(/'/g, "''") + "'");
  const dr = to.row - from.top;
  const dc = to.col - from.left;
  const inside = (r, c) => r >= from.top && r <= from.bottom && c >= from.left && c <= from.right;
  const REF = /^(?:'((?:[^']|'')+)'!|([\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?(?![\p{L}\p{N}_(!])/u;
  let out = '';
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < src.length) { if (src[j] === '"') { if (src[j + 1] === '"') { j += 2; continue; } break; } j += 1; }
      out += src.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === '[') {
      let depth = 0;
      let j = i;
      while (j < src.length) {
        const c = src[j];
        if (c === "'") { j += 2; continue; }
        if (c === '[') depth += 1;
        else if (c === ']') { depth -= 1; if (depth === 0) { j += 1; break; } }
        j += 1;
      }
      out += src.slice(i, j);
      i = j;
      continue;
    }
    const prev = out[out.length - 1] ?? '';
    // A run of sheets, Q1:Q4!B2, as the parser reads it: it goes through as written.
    const run = /[A-Za-z0-9_.$']/.test(prev) ? null : /^[\p{L}_][\p{L}\p{N}_.]*:[\p{L}_][\p{L}\p{N}_.]*!\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?(?![\p{L}\p{N}_(!])/u.exec(src.slice(i));
    if (run) { out += run[0]; i += run[0].length; continue; }
    const m = /[A-Za-z0-9_.$']/.test(prev) ? null : REF.exec(src.slice(i));
    if (!m) { out += ch; i += 1; continue; }
    const named = m[1] != null ? m[1].replace(/''/g, "'") : m[2] ?? null;
    const sheet = named ?? home;
    const a = { row: Number(m[6]) - 1, col: colToIndex(m[4]) };
    const b = m[8] ? { row: Number(m[10]) - 1, col: colToIndex(m[8]) } : a;
    const moves = same(sheet, from.sheet) && inside(a.row, a.col) && inside(b.row, b.col);
    const target = moves ? to.sheet : sheet;
    // The sheet is named where it was, and wherever the formula now sits on another.
    const prefix = named != null || !same(target, newHome) ? quote(target) + '!' : '';
    const cell = (r, c, colAbs, rowAbs) => colAbs + indexToCol(c) + rowAbs + (r + 1);
    const pa = moves ? { row: a.row + dr, col: a.col + dc } : a;
    const pb = moves ? { row: b.row + dr, col: b.col + dc } : b;
    out += prefix + cell(pa.row, pa.col, m[3], m[5]) + (m[8] ? ':' + cell(pb.row, pb.col, m[7], m[9]) : '');
    i += m[0].length;
  }
  return out;
}

/**
 * A formula pasted with Transpose, from the cell at `from` to the cell at
 * `to`: a relative reference keeps its place relative to the cell, turned
 * as the block is turned — the cell above becomes the cell to the left —
 * a reference absolute on both axes stays where it points, and one absolute
 * on a single axis moves along the other as a copy moves it.
 */
export function transposeFormula(formula, from, to) {
  const dr = to.row - from.row;
  const dc = to.col - from.col;
  return shiftFormula(formula, dr, dc, (row, col, rowAbs, colAbs) => {
    if (!rowAbs && !colAbs) return [to.row + (col - from.col), to.col + (row - from.row)];
    return [rowAbs ? row : row + dr, colAbs ? col : col + dc];
  });
}

/** SUMIF and AVERAGEIF read their last range from its top-left corner, in the shape of their first. */
export const SHAPED_LIKE_FIRST = new Set(['SUMIF', 'AVERAGEIF']);
const LAST_ROW = 1048575;
const LAST_COL = 16383;

/** `target` as the range starting at its top-left cell with the shape of `pattern`. Anything but a plain reference is left. */
export function shapedLike(target, pattern) {
  const corners = (n) => (n.type === 'cell'
    ? { top: n.row, left: n.col, bottom: n.row, right: n.col }
    : { top: Math.min(n.start.row, n.end.row), left: Math.min(n.start.col, n.end.col), bottom: Math.max(n.start.row, n.end.row), right: Math.max(n.start.col, n.end.col) });
  const plain = (n) => n && (n.type === 'cell' || n.type === 'range');
  if (!plain(target) || !plain(pattern)) return target;
  const from = corners(target);
  const shape = corners(pattern);
  return {
    type: 'range',
    sheet: target.sheet ?? target.start?.sheet ?? null,
    start: { row: from.top, col: from.left },
    end: { row: Math.min(LAST_ROW, from.top + (shape.bottom - shape.top)), col: Math.min(LAST_COL, from.left + (shape.right - shape.left)) },
  };
}

/** Every cell and range a formula depends on. Drives the recalculation graph. */
export function dependencies(ast, out = []) {
  if (!ast || typeof ast !== 'object') return out;
  if (ast.type === 'cell' || ast.type === 'range' || ast.type === 'name'
    || ast.type === 'structref' || ast.type === 'spillref' || ast.type === 'sheets') out.push(ast);
  for (const key of ['left', 'right', 'operand', 'callee']) if (ast[key]) dependencies(ast[key], out);
  // ROW(ref) and COLUMN(ref) read a reference's POSITION, never its value —
  // the evaluator answers them from the AST. Counting the reference as a
  // dependency here would invent edges (and with them, false cycles: a cell
  // asking =COLUMN(D1) does not depend on what D1 holds).
  if (ast.type === 'call' && (ast.name === 'ROW' || ast.name === 'COLUMN')) return out;
  // OFFSET's anchor is a POSITION too — the evaluator reads it from the AST,
  // and the function is volatile so recalculation covers wherever it lands.
  // Walking the anchor as a value dependency would make =OFFSET(A1,1,0) in A1
  // a false cycle. The remaining arguments are ordinary values.
  if (ast.type === 'call' && ast.name === 'OFFSET') {
    for (const a of (ast.args ?? []).slice(1)) dependencies(a, out);
    return out;
  }
  if (ast.type === 'call' && SHAPED_LIKE_FIRST.has(ast.name) && ast.args?.length === 3) {
    dependencies(ast.args[0], out);
    dependencies(ast.args[1], out);
    dependencies(shapedLike(ast.args[2], ast.args[0]), out);
    return out;
  }
  for (const a of ast.args ?? []) dependencies(a, out);
  return out;
}

export { T as TOKEN };
