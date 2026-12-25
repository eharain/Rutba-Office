/**
 * Evaluate a parsed formula against a sheet.
 *
 * The `resolver` is the whole interface to the outside world:
 *   getCell(sheet, row, col) -> scalar
 *   getRange(sheet, start, end) -> 2-D array of scalars
 *   getName(name) -> { sheet, start, end } | scalar | null
 *   now() -> Date
 *
 * Keeping it that narrow is deliberate. The evaluator never sees a workbook, a
 * file or a UI, which is what lets it be tested exhaustively against plain
 * objects and reused unchanged by the recalculation engine, the binding refresh
 * path and eventually the editor.
 */
import {
  ERR, isError, isBlank, firstError,
  toNumber, toText, toBoolean, compareValues, raised,
} from './values.js';
import { FUNCTIONS } from './functions.js';
import { gapNotKnown, gapValue } from './empty-arguments.js';
import { parse, indexToCol, shapedLike, SHAPED_LIKE_FIRST } from './parser.js';
import { oneInLine } from './intersect.js';
import { answersFirstOnly } from './argument-kinds.js';

const MAX_ROWS = 1048576;

// Parts of parsed formulas, for `watched`: calls gone through, and arguments a function reads one value from.
const LOOKED_AT = new WeakSet();
const FIRST_ONLY = new WeakSet();

/**
 * A LAMBDA: its parameters' names (upper case), the calculation, and the
 * names bound where it was written — what it sees when it is called later,
 * from a LET, a defined name or MAP. A value of its own kind: it is called,
 * never shown, so a cell left holding one is #CALC!.
 */
export class Lambda {
  constructor(params, body, scope) {
    this.params = params;
    this.body = body;
    this.scope = scope;
  }
}
const MAX_COLS = 16384;

/** Above this many cells a range is cut to the cells in use; below it, it keeps its shape. */
const CLIP_ABOVE = 200000;

/** Clip whole-column/row ranges to what the sheet actually uses. */
function clip(resolver, sheet, start, end) {
  // The whole workbook's extent, so two whole columns on different sheets stay the same length.
  const used = resolver.widestBounds ? resolver.widestBounds() : resolver.usedBounds ? resolver.usedBounds(sheet) : null;
  const maxRow = used ? used.maxRow : 1000;
  const maxCol = used ? used.maxCol : 100;
  // Clipping trims a range that runs PAST the used cells; it must never pull
  // an end back BEFORE its start. A range wholly beyond them — D7:D9 on a
  // sheet whose last row is 5 — covers blanks, and clamping its end to that
  // row turned it into D5:D7 once the backwards-range rule normalised it:
  // =SUM(D7:D9) answered with the contents of D5.
  const endRow = Math.min(end.row, maxRow);
  const endCol = Math.min(end.col, maxCol);
  return {
    start: { row: Math.min(start.row, MAX_ROWS - 1), col: Math.min(start.col, MAX_COLS - 1) },
    end: {
      row: endRow < start.row ? Math.min(end.row, MAX_ROWS - 1) : endRow,
      col: endCol < start.col ? Math.min(end.col, MAX_COLS - 1) : endCol,
    },
  };
}

/**
 * Whether an argument hands an aggregate a cell rather than a value: a
 * reference, what INDEX, OFFSET and INDIRECT answer with, or an IF or CHOOSE
 * whose every outcome is one of those.
 */
function answersWithCell(a) {
  if (a.type === 'cell') return true;
  if (a.type !== 'call') return false;
  if (a.name === 'INDEX' || a.name === 'OFFSET' || a.name === 'INDIRECT') return true;
  if (a.name === 'IF' || a.name === 'CHOOSE') return a.args.length > 1 && a.args.slice(1).every(answersWithCell);
  return false;
}

export function evaluate(ast, resolver, context = {}) {
  const ctx = {
    sheet: context.sheet ?? null,
    // Which cell is asking — what ROW() and COLUMN() mean with no argument.
    row: context.row ?? null,
    col: context.col ?? null,
    now: resolver.now ?? (() => new Date()),
    depth: context.depth ?? 0,
    // Where a formula says what it met that this program does not know.
    notes: context.notes ?? null,
    // The same, for an array formula from a file whose other answers would be lost: see watched below.
    lists: context.lists ?? null,
  };
  if (ctx.depth > 128) return ERR.NUM('formula nested too deeply');

  /** Names LET has bound, innermost last. Empty for every other formula. */
  const bindings = new Map();
  /** The parameters the LAMBDA now running was called without — what ISOMITTED asks. */
  let omitted = new Set();

  /**
   * A LAMBDA called with values: its parameters bound to them (those it was
   * not given bound blank, and ISOMITTED says so) over the names it saw when
   * it was written, the calculation worked out, and every name put back.
   */
  const invoke = (fn, values) => {
    if (!(fn instanceof Lambda)) return ERR.VALUE('only a LAMBDA can be called');
    if (values.length > fn.params.length) return ERR.VALUE('the LAMBDA was given more values than it has parameters');
    if (ctx.depth > 128) return ERR.NUM('formula nested too deeply');
    const saved = new Map(bindings);
    const savedOmitted = omitted;
    ctx.depth += 1;
    try {
      bindings.clear();
      for (const [key, value] of fn.scope) bindings.set(key, value);
      omitted = new Set();
      fn.params.forEach((name, i) => {
        if (i < values.length) bindings.set(name, values[i]);
        else { bindings.set(name, ''); omitted.add(name); }
      });
      return evalNode(fn.body);
    } finally {
      ctx.depth -= 1;
      bindings.clear();
      for (const [key, value] of saved) bindings.set(key, value);
      omitted = savedOmitted;
    }
  };

  /** One value a LAMBDA hands back where one is wanted: an array there is #CALC!, as in Excel. */
  const one = (v) => (Array.isArray(v) ? (v.flat(Infinity).length === 1 ? v.flat(Infinity)[0] : ERR.CALC('a LAMBDA here must give one value, not an array')) : v);

  const inLine = (raw) => oneInLine(raw, ctx.row, ctx.col, () => ERR.VALUE('this range does not line up with the cell reading it'));
  /** Where a range that did not come from a reference written in the formula stands. */
  const placed = (grid, row, col, top = row, left = col) => {
    if (Array.isArray(grid)) grid.origin = { row, col, top, left };
    return grid;
  };

  const evalPlain = (node) => {
    switch (node.type) {
      case 'literal':
        return node.value;

      case 'errorLiteral':
        return ERR[
          { '#NULL!': 'NULL', '#DIV/0!': 'DIV0', '#VALUE!': 'VALUE', '#REF!': 'REF',
            '#NAME?': 'NAME', '#NUM!': 'NUM', '#N/A': 'NA', '#CIRCULAR!': 'CIRCULAR',
            '#SPILL!': 'SPILL', '#CALC!': 'CALC' }[node.value]
        ]();

      case 'cell': {
        const sheet = node.sheet ?? ctx.sheet;
        if (node.row < 0 || node.col < 0) return ERR.REF();
        if (resolver.hasSheet?.(sheet) === false) return ERR.REF('there is no sheet called ' + sheet);
        return resolver.getCell(sheet, node.row, node.col);
      }

      case 'range': {
        const sheet = node.sheet ?? node.start.sheet ?? ctx.sheet;
        if (resolver.hasSheet?.(sheet) === false) return ERR.REF('there is no sheet called ' + sheet);
        // ROWS(A1:A100), COUNTBLANK and a range from another sheet need the
        // range as written, whatever is in use; only a vast one is cut, and
        // what it was is kept on the grid for those that ask.
        const rows = Math.abs(node.end.row - node.start.row) + 1;
        const cols = Math.abs(node.end.col - node.start.col) + 1;
        const cut = rows * cols > CLIP_ABOVE;
        const bounds = cut ? clip(resolver, sheet, node.start, node.end) : node;
        // A range written backwards (B2:A1) is normalised, as a spreadsheet does.
        const start = {
          row: Math.min(bounds.start.row, bounds.end.row),
          col: Math.min(bounds.start.col, bounds.end.col),
        };
        const end = {
          row: Math.max(bounds.start.row, bounds.end.row),
          col: Math.max(bounds.start.col, bounds.end.col),
        };
        const grid = resolver.getRange(sheet, start, end);
        if (cut && Array.isArray(grid)) grid.full = { rows, cols };
        // Where it stands, for a formula stored without the array mark, which answers with the one cell in line with it.
        if (Array.isArray(grid)) grid.origin = { row: Math.min(node.start.row, node.end.row), col: Math.min(node.start.col, node.end.col), top: start.row, left: start.col };
        return grid;
      }

      // An array constant, as a grid of values. A row shorter than the widest
      // is padded with #N/A, which is what Excel does and what makes the
      // padding visible rather than a quiet zero.
      case 'array': {
        const width = node.rows.reduce((n, row) => Math.max(n, row.length), 0);
        return node.rows.map((row) => {
          const values = row.map((cell) => scalar(evalNode(cell)));
          while (values.length < width) values.push(ERR.NA('this row of the array is shorter than the widest'));
          return values;
        });
      }

      case 'name': {
        // A name LET bound is this formula's own, and hides a defined name of
        // the same spelling for as long as the calculation runs.
        const bound = String(node.name).toUpperCase();
        if (bindings.has(bound)) return bindings.get(bound);
        const resolved = resolver.getName ? resolver.getName(node.name, ctx.sheet) : null;
        if (resolved === null || resolved === undefined) {
          if (ctx.notes) ctx.notes.unknown = 'it uses a name this program does not know';
          return ERR.NAME('unknown name "' + node.name + '"');
        }
        // A name holding a formula — a constant, a calculation, a LAMBDA — worked out where it is asked for.
        if (typeof resolved === 'object' && resolved.formula) {
          return evaluate(resolved.formula, resolver, { sheet: ctx.sheet, row: ctx.row, col: ctx.col, depth: ctx.depth + 1, spill: true, lambda: true, lists: ctx.lists });
        }
        if (typeof resolved === 'object' && resolved.start && resolved.end) {
          const bounds = clip(resolver, resolved.sheet ?? ctx.sheet, resolved.start, resolved.end);
          const named = resolver.getRange(resolved.sheet ?? ctx.sheet, bounds.start, bounds.end);
          if (Array.isArray(named)) {
            named.full ??= { rows: Math.abs(resolved.end.row - resolved.start.row) + 1, cols: Math.abs(resolved.end.col - resolved.start.col) + 1 };
            placed(named, Math.min(resolved.start.row, resolved.end.row), Math.min(resolved.start.col, resolved.end.col), bounds.start.row, bounds.start.col);
          }
          return named;
        }
        return resolved;
      }

      case 'structref':
        return structref(node);

      // Week1:Week4!F8: the same cells on every sheet from one tab to the
      // other as the tabs stand, one sheet's cells under the last's: what
      // SUM, AVERAGE, COUNT, MAX and MIN add up. Alone in a cell it is #VALUE!.
      case 'sheets': {
        const names = resolver.sheetsBetween ? resolver.sheetsBetween(node.first, node.last) : null;
        if (!names) return ERR.REF('there is no run of sheets from ' + node.first + ' to ' + node.last);
        const out = [];
        for (const sheet of names) {
          const v = evalNode({ ...node.ref, sheet });
          if (!Array.isArray(v)) out.push([v]);
          else for (const line of (Array.isArray(v[0]) ? v : [v])) out.push([...line]);
        }
        out.acrossSheets = true;
        return out;
      }

      // `A1#` — the range a spill anchor covers. A cell that is not
      // currently a live spill anchor has no such range, which is #REF!
      // rather than its own scalar value: the operator PROMISES a range.
      case 'spillref': {
        const sheet = node.sheet ?? ctx.sheet;
        const grid = resolver.spillRange ? resolver.spillRange(sheet, node.row, node.col) : null;
        return placed(grid, node.row, node.col) ?? ERR.REF('nothing spills from ' + indexToCol(node.col) + (node.row + 1));
      }

      case 'unary': {
        if (node.op === '@') return inLine(evalNode(node.operand));
        const operand = evalNode(node.operand);
        if (Array.isArray(operand)) {
          return to2d(operand).map((line) => line.map((v) => applyUnary(node.op, v)));
        }
        return applyUnary(node.op, scalar(operand));
      }

      case 'binary':
        return binary(node);

      case 'call':
        if (node.name === 'SINGLE' && node.args.length === 1) return inLine(evalNode(node.args[0]));
        return call(node);

      // LAMBDA(x, x+1)(5): the callee worked out, then called.
      case 'invoke': {
        if (node.args.some((a) => a.type === 'empty')) return notKnown();
        const fn = evalNode(node.callee);
        if (isError(fn)) return fn;
        return invoke(fn, node.args.map((a) => evalNode(a)));
      }

      // An argument left empty: 0, empty text or FALSE, as what reads it asks.
      case 'empty':
        return null;

      default:
        return ERR.VALUE('cannot evaluate node type ' + node.type);
    }
  };

  /** A range used where one value is expected collapses to its first cell. */
  const scalar = (v) => {
    if (Array.isArray(v)) {
      const flat = v.flat(Infinity);
      return flat.length ? flat[0] : '';
    }
    return v;
  };

  /**
   * A structured reference — `Table1[Qty]`, `[@Price]`, `Table1[#Totals]` —
   * resolved against the resolver's table registry. The table's shape does
   * the arithmetic: header rows on top, totals rows underneath, the data
   * body between them, and a column span narrowing the width. `@` means the
   * ASKING cell's row, which is why this lives in the evaluator.
   */
  function structref(node, boundsOnly = false) {
    const table = node.table
      ? (resolver.getTable ? resolver.getTable(node.table) : null)
      : (resolver.tableAt && ctx.sheet !== null && ctx.row !== null && ctx.col !== null
        ? resolver.tableAt(ctx.sheet, ctx.row, ctx.col)
        : null);
    if (!table) {
      return node.table
        ? ERR.NAME('unknown table "' + node.table + '"')
        : ERR.VALUE('[@…] names "this table", and this cell is not in one');
    }

    const sheet = table.sheet ?? ctx.sheet;
    const headerRows = table.headerRows ?? 1;
    const totalsRows = table.totalsRows ?? 0;
    const dataTop = table.top + headerRows;
    const dataBottom = table.bottom - totalsRows;

    let top;
    let bottom;
    switch (node.area) {
      case 'all': top = table.top; bottom = table.bottom; break;
      case 'headers':
        if (!headerRows) return ERR.REF('this table has no header row');
        top = table.top; bottom = table.top + headerRows - 1; break;
      case 'totals':
        if (!totalsRows) return ERR.REF('this table has no totals row');
        top = dataBottom + 1; bottom = table.bottom; break;
      default: top = dataTop; bottom = dataBottom;
    }

    let left = table.left;
    let right = table.right;
    if (node.startCol) {
      const names = (table.columns ?? []).map((c) => String(c).toLowerCase());
      const a = names.indexOf(String(node.startCol).toLowerCase());
      const b = names.indexOf(String(node.endCol ?? node.startCol).toLowerCase());
      if (a < 0 || b < 0) {
        return ERR.REF('no column "' + (a < 0 ? node.startCol : node.endCol)
          + '" in table ' + (table.name ?? node.table ?? ''));
      }
      left = table.left + Math.min(a, b);
      right = table.left + Math.max(a, b);
    }

    if (node.thisRow) {
      if (ctx.row === null || ctx.row < dataTop || ctx.row > dataBottom) {
        return ERR.VALUE('[@…] means "this row", and this row is outside the table body');
      }
      top = ctx.row;
      bottom = ctx.row;
    }

    if (top > bottom) return ERR.REF();
    // SUBTOTAL asks where the cells are, to leave out the rows a filter hides.
    if (boundsOnly) return { sheet, top, left, bottom, right };
    if (top === bottom && left === right) return resolver.getCell(sheet, top, left);
    return resolver.getRange(sheet, { row: top, col: left }, { row: bottom, col: right });
  }

  /**
   * An operator with an ARRAY on either side broadcasts elementwise, the way
   * `=A1:A5>2` or `=SEQUENCE(3)*10` behave in a modern spreadsheet: a
   * 1-row or 1-column side extends across the other's shape, and a genuine
   * size mismatch is #N/A in the cells that have no partner.
   */
  function binary(node) {
    const left = evalNode(node.left);
    const right = evalNode(node.right);
    if (Array.isArray(left) || Array.isArray(right)) {
      const A = to2d(left);
      const B = to2d(right);
      const rows = Math.max(A.length, B.length);
      const cols = Math.max(A[0]?.length ?? 0, B[0]?.length ?? 0);
      const out = [];
      for (let i = 0; i < rows; i++) {
        const line = [];
        for (let j = 0; j < cols; j++) line.push(applyBinary(node.op, pick2d(A, i, j), pick2d(B, i, j)));
        out.push(line);
      }
      return out;
    }
    return applyBinary(node.op, scalar(left), scalar(right));
  }

  function applyBinary(op, left, right) {
    const e = firstError([left, right]);
    if (e) return e;

    if (op === '&') {
      const a = toText(left);
      const b = toText(right);
      return firstError([a, b]) || a + b;
    }

    if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
      const cmp = compareValues(left, right);
      if (isError(cmp)) return cmp;
      switch (op) {
        case '=': return cmp === 0;
        case '<>': return cmp !== 0;
        case '<': return cmp < 0;
        case '<=': return cmp <= 0;
        case '>': return cmp > 0;
        case '>=': return cmp >= 0;
        default: return ERR.VALUE();
      }
    }

    const a = toNumber(left);
    const b = toNumber(right);
    const numErr = firstError([a, b]);
    if (numErr) return numErr;

    switch (op) {
      case '+': return finite(a + b);
      case '-': return finite(a - b);
      case '*': return finite(a * b);
      case '/': return b === 0 ? ERR.DIV0() : finite(a / b);
      case '^': return raised(a, b);
      default: return ERR.VALUE('unknown operator ' + op);
    }
  }

  function applyUnary(op, value) {
    // A plus sign changes nothing, not even text: =+"x" is x.
    if (op === '+') return value;
    const n = toNumber(value);
    if (isError(n)) return n;
    if (op === '%') return n / 100;
    return op === '-' ? -n : n;
  }

  /** An argument left empty where its meaning is not known: said so, and the file's own answer kept. */
  function notKnown() {
    if (ctx.notes) ctx.notes.unknown = 'it leaves an argument empty whose meaning is not known here';
    return ERR.NAME('an argument is left empty whose meaning is not known here');
  }

  function call(node) {
    if (node.args.some((a) => a.type === 'empty') && gapNotKnown(node, Object.hasOwn(FUNCTIONS, node.name))) return notKnown();
    /**
     * LET names a value and then uses it, which needs the calculation held
     * back while the names are bound: an ordinary function has its arguments
     * evaluated first, and `x` means nothing until `x` is bound.
     *
     * Each value may use the names before it, as Excel's does, and the
     * bindings are put back afterwards so a LET inside a LET cannot leak.
     */
    // LAMBDA: the calculation kept, not worked out, with the names it sees.
    if (node.name === 'LAMBDA') {
      const args = node.args;
      if (!args.length) return ERR.VALUE('LAMBDA needs a calculation');
      const params = [];
      for (const p of args.slice(0, -1)) {
        if (!p || p.type !== 'name') return ERR.VALUE('LAMBDA names each parameter before the calculation');
        const name = String(p.name).toUpperCase();
        if (params.includes(name)) return ERR.VALUE('LAMBDA names a parameter twice');
        params.push(name);
      }
      return new Lambda(params, args[args.length - 1], new Map(bindings));
    }
    // ISOMITTED: whether the LAMBDA now running was called without this parameter.
    if (node.name === 'ISOMITTED') {
      const p = node.args[0];
      if (node.args.length !== 1 || !p || p.type !== 'name') return ERR.VALUE('ISOMITTED takes one parameter name');
      return omitted.has(String(p.name).toUpperCase());
    }
    // The helpers that call a LAMBDA for each value: MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY.
    if (LAMBDA_HELPERS.has(node.name)) return lambdaHelper(node);
    // A name bound to a LAMBDA — by LET, or a defined name — called.
    {
      const bound = bindings.get(String(node.name).toUpperCase());
      if (bound instanceof Lambda) return invoke(bound, node.args.map((a) => evalNode(a)));
      if (!FUNCTIONS[node.name] && !bound && resolver.getName) {
        const named = resolver.getName(node.name, ctx.sheet);
        if (named && named.formula) {
          const fn = evaluate(named.formula, resolver, { sheet: ctx.sheet, row: ctx.row, col: ctx.col, depth: ctx.depth + 1, spill: true, lambda: true, lists: ctx.lists });
          if (fn instanceof Lambda) return invoke(fn, node.args.map((a) => evalNode(a)));
          if (isError(fn)) return fn;
        }
      }
    }

    if (node.name === 'LET') {
      const args = node.args;
      if (args.length < 3 || args.length % 2 === 0) {
        return ERR.VALUE('LET takes a name and a value for each name, and then one calculation');
      }
      const saved = new Map(bindings);
      try {
        for (let i = 0; i + 2 < args.length; i += 2) {
          const named = args[i];
          if (!named || named.type !== 'name') return ERR.VALUE('LET names each value before the calculation that uses it');
          const value = evalNode(args[i + 1]);
          if (isError(value)) return value;
          bindings.set(String(named.name).toUpperCase(), value);
        }
        return evalNode(args[args.length - 1]);
      } finally {
        bindings.clear();
        for (const [key, value] of saved) bindings.set(key, value);
      }
    }

    // ROW and COLUMN read a reference's POSITION, which only the AST still
    // knows — by the time arguments are evaluated a cell is just its value.
    // Handled here rather than in the library, and before evaluation, so
    // ROW(A5) is 5 whatever A5 holds.
    if ((node.name === 'ROW' || node.name === 'COLUMN') && node.args.length <= 1) {
      const wantRow = node.name === 'ROW';
      const arg = node.args[0];
      if (!arg) {
        const at = wantRow ? ctx.row : ctx.col;
        return at === null || at === undefined ? ERR.VALUE(node.name + '() needs a cell to be asked from') : at + 1;
      }
      if (arg.type === 'cell') return (wantRow ? arg.row : arg.col) + 1;
      if (arg.type === 'range') {
        return (wantRow ? Math.min(arg.start.row, arg.end.row) : Math.min(arg.start.col, arg.end.col)) + 1;
      }
      return ERR.VALUE(node.name + ' takes a reference');
    }

    // OFFSET and INDIRECT construct a NEW reference at evaluation time, which
    // needs the two things only the evaluator holds: the AST (for an anchor's
    // position) and the resolver (to read wherever the new reference lands).
    // Both are volatile in the engine — nothing static says what they read.
    if (node.name === 'OFFSET') {
      if (node.args.length < 3 || node.args.length > 5) {
        return ERR.VALUE('OFFSET takes 3 to 5 arguments');
      }
      const anchor = node.args[0];
      if (!anchor || (anchor.type !== 'cell' && anchor.type !== 'range')) {
        return ERR.VALUE('OFFSET needs a cell or range to start from');
      }
      const dr = toNumber(scalar(evalNode(node.args[1])));
      const dc = toNumber(scalar(evalNode(node.args[2])));
      const moveErr = firstError([dr, dc]);
      if (moveErr) return moveErr;
      const sheet = anchor.sheet ?? anchor.start?.sheet ?? ctx.sheet;
      const top = (anchor.type === 'cell' ? anchor.row : Math.min(anchor.start.row, anchor.end.row)) + Math.trunc(dr);
      const left = (anchor.type === 'cell' ? anchor.col : Math.min(anchor.start.col, anchor.end.col)) + Math.trunc(dc);
      let height = anchor.type === 'cell' ? 1 : Math.abs(anchor.end.row - anchor.start.row) + 1;
      let width = anchor.type === 'cell' ? 1 : Math.abs(anchor.end.col - anchor.start.col) + 1;
      // Left empty, either is the size of the reference itself.
      if (node.args[3] !== undefined && node.args[3].type !== 'empty') {
        const h = toNumber(scalar(evalNode(node.args[3])));
        if (isError(h)) return h;
        height = Math.trunc(h);
      }
      if (node.args[4] !== undefined && node.args[4].type !== 'empty') {
        const w = toNumber(scalar(evalNode(node.args[4])));
        if (isError(w)) return w;
        width = Math.trunc(w);
      }
      if (height < 1 || width < 1) return ERR.REF('OFFSET height and width must be at least 1');
      if (top < 0 || left < 0 || top + height > MAX_ROWS || left + width > MAX_COLS) return ERR.REF();
      if (height === 1 && width === 1) return resolver.getCell(sheet, top, left);
      // Asked for most of a sheet, it is cut to the cells in use, as a whole-column range is; left whole it built seventeen billion.
      if (height * width > 1000000) {
        const bounds = clip(resolver, sheet, { row: top, col: left }, { row: top + height - 1, col: left + width - 1 });
        const cut = resolver.getRange(sheet, bounds.start, bounds.end);
        if (Array.isArray(cut)) cut.full = { rows: height, cols: width };
        return placed(cut, top, left, bounds.start.row, bounds.start.col);
      }
      return placed(resolver.getRange(sheet, { row: top, col: left }, { row: top + height - 1, col: left + width - 1 }), top, left);
    }

    if (node.name === 'INDIRECT') {
      if (node.args.length < 1 || node.args.length > 2) {
        return ERR.VALUE('INDIRECT takes 1 or 2 arguments');
      }
      let r1c1 = false;
      if (node.args[1] !== undefined) {
        const a1 = toBoolean(scalar(evalNode(node.args[1])));
        if (isError(a1)) return a1;
        r1c1 = a1 === false;
      }
      let text = toText(scalar(evalNode(node.args[0])));
      if (isError(text)) return text;
      if (r1c1) {
        text = r1c1ToA1(text, ctx);
        if (text === null) return ERR.REF('that is not an R1C1 reference');
      }
      let refAst;
      try {
        refAst = parse('=' + text);
      } catch {
        return ERR.REF('"' + text + '" is not a reference');
      }
      if (refAst.type !== 'cell' && refAst.type !== 'range' && refAst.type !== 'name') {
        return ERR.REF('"' + text + '" is not a reference');
      }
      if (refAst.type === 'name' && !bindings.has(String(refAst.name).toUpperCase()) && !resolver.getName?.(refAst.name, ctx.sheet)) {
        return ERR.REF('"' + text + '" is not a reference');
      }
      // Evaluated as if the formula had contained the reference itself, so
      // sheet qualifiers, defined names and whole-column clipping all apply.
      return evalNode(refAst);
    }

    // IF broadcasts over an ARRAY condition — what a spilled comparison
    // implies. Laziness is a scalar's privilege: an array IF must look at
    // both branches, as Excel's does; a scalar one still takes only the
    // branch its condition picked.
    if (node.name === 'IF' && node.args.length >= 2 && node.args.length <= 3) {
      const cond = evalNode(node.args[0]);
      // A branch left empty answers 0; one not written at all, FALSE.
      const branch = (a) => (a.type === 'empty' ? 0 : evalNode(a));
      if (Array.isArray(cond)) {
        const C = to2d(cond);
        const T = to2d(branch(node.args[1]));
        const F = to2d(node.args[2] ? branch(node.args[2]) : [[false]]);
        const rows = Math.max(C.length, T.length, F.length);
        const cols = Math.max(C[0]?.length ?? 0, T[0]?.length ?? 0, F[0]?.length ?? 0);
        const out = [];
        for (let i = 0; i < rows; i++) {
          const line = [];
          for (let j = 0; j < cols; j++) {
            const c = pick2d(C, i, j);
            const b = isError(c) ? c : toBoolean(c);
            line.push(isError(b) ? b : (b ? pick2d(T, i, j) : pick2d(F, i, j)));
          }
          out.push(line);
        }
        return out;
      }
      const b = toBoolean(scalar(cond));
      if (isError(b)) return b;
      if (b) return branch(node.args[1]);
      return node.args[2] ? branch(node.args[2]) : false;
    }

    // SUBTOTAL leaves out every cell in its ranges that holds a SUBTOTAL
    // itself, as Excel's does: a Grand Total over a list with subtotal rows
    // in it counts the data once, not the data and its subtotals. It leaves
    // out hidden rows too — 1–11 the rows a filter hides, 101–111 every
    // hidden row. Only the AST still knows which cells a range covers, so it
    // is done here.
    const isAggregate = node.name === 'AGGREGATE' && node.args.length >= 3;
    if ((node.name === 'SUBTOTAL' || isAggregate) && node.args.length >= 2 && (resolver.isSubtotalCell || resolver.rowHidden)) {
      const args = [evalNode(node.args[0])];
      if (isAggregate) args.push(evalNode(node.args[1]));
      const which = Math.trunc(Number(scalar(args[isAggregate ? 1 : 0])));
      const everyHidden = isAggregate ? [1, 3, 5, 7].includes(which) : which >= 101 && which <= 111;
      const hiddenRow = (sheet, row) => {
        const why = resolver.rowHidden?.(sheet, row);
        return Boolean(why) && (everyHidden || (!isAggregate && why === 'filter'));
      };
      const nested = !isAggregate || which <= 3;
      const left = (sheet, row, col) => (nested && Boolean(resolver.isSubtotalCell?.(sheet, row, col))) || hiddenRow(sheet, row);
      for (const a of node.args.slice(isAggregate ? 2 : 1)) {
        if (a.type === 'range') {
          const sheet = a.sheet ?? a.start.sheet ?? ctx.sheet;
          const bounds = clip(resolver, sheet, a.start, a.end);
          const top = Math.min(bounds.start.row, bounds.end.row);
          const left0 = Math.min(bounds.start.col, bounds.end.col);
          const grid = resolver.getRange(sheet, { row: top, col: left0 }, {
            row: Math.max(bounds.start.row, bounds.end.row), col: Math.max(bounds.start.col, bounds.end.col),
          });
          args.push(grid.map((line, i) => line.map((v, j) => (left(sheet, top + i, left0 + j) ? null : v))));
        } else if (a.type === 'structref') {
          // A table column by name, which is how Excel writes a total row
          // (SUBTOTAL(109,Table1[Price])): the same rows are left out.
          const b = structref(a, true);
          if (isError(b)) {
            args.push(b);
          } else {
            const grid = resolver.getRange(b.sheet, { row: b.top, col: b.left }, { row: b.bottom, col: b.right });
            args.push(grid.map((line, i) => line.map((v, j) => (left(b.sheet, b.top + i, b.left + j) ? null : v))));
          }
        } else if (a.type === 'cell' && left(a.sheet ?? ctx.sheet, a.row, a.col)) {
          args.push(null);
        } else {
          args.push(evalNode(a));
        }
      }
      const e = isAggregate ? null : firstError(args);
      if (e) return e;
      try {
        return FUNCTIONS[node.name].fn(...args);
      } catch (err) {
        return isError(err) ? err : ERR.VALUE(err.message);
      }
    }

    const entry = FUNCTIONS[node.name];
    if (!entry) {
      if (ctx.notes) ctx.notes.unknown = 'it uses a function this program does not know';
      return ERR.NAME('unknown function ' + node.name);
    }

    if (entry.lazy) {
      // Thunks, so a branch that is not taken is never evaluated.
      const thunks = node.args.map((a) => () => (a.type === 'empty' ? 0 : scalarOrArray(evalNode(a))));
      try {
        return entry.fn(...thunks);
      } catch (e) {
        return isError(e) ? e : ERR.VALUE(e.message);
      }
    }

    // Text and TRUE in a cell an aggregate is pointed at are not counted, as
    // in a range, though typed straight into the formula they are.
    const shaped = SHAPED_LIKE_FIRST.has(node.name) && node.args.length === 3;
    const args = node.args.map((a, i) => {
      if (a.type === 'empty') return gapValue(node.name, i);
      const v = scalarOrArray(evalNode(shaped && i === 2 ? shapedLike(a, node.args[0]) : a));
      return entry.refsAsRanges && answersWithCell(a) && !Array.isArray(v) ? [[v]] : v;
    });
    // A function that shapes arrays passes an error inside one on as an
    // element (`keepsErrors`) and answers for its own scalar arguments.
    if (!entry.wantsContext && !entry.keepsErrors) {
      const e = firstError(args);
      // Aggregates still need to see errors inside ranges, and firstError walks
      // into arrays, so this catches both literal and in-range errors.
      if (e) return e;
    }
    try {
      return entry.wantsContext ? entry.fn(args[0], ctx) : entry.fn(...args);
    } catch (e) {
      return isError(e) ? e : ERR.VALUE(e.message);
    }
  }

  /**
   * MAP, REDUCE, SCAN, BYROW, BYCOL and MAKEARRAY: each calls the LAMBDA it
   * is given, its last argument, once for each value (or row, column or
   * cell) — the arrays laid out as the result, values in reading order.
   */
  function lambdaHelper(node) {
    const values = node.args.map((a) => evalNode(a));
    const fn = values[values.length - 1];
    if (!(fn instanceof Lambda)) return ERR.VALUE(node.name + ' needs a LAMBDA last');
    const lead = values.slice(0, -1);
    const firstErr = lead.find((v) => isError(v));
    if (firstErr) return firstErr;
    switch (node.name) {
      case 'MAP': {
        if (!lead.length) return ERR.VALUE('MAP needs an array');
        const grids = lead.map(to2d);
        const rows = Math.max(...grids.map((g) => g.length));
        const cols = Math.max(...grids.map((g) => g[0]?.length ?? 0));
        return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => one(invoke(fn, grids.map((g) => pick2d(g, i, j))))));
      }
      case 'REDUCE':
      case 'SCAN': {
        const [initial, array] = lead.length >= 2 ? lead : [null, lead[0]];
        if (array === undefined) return ERR.VALUE(node.name + ' needs an array');
        const g = to2d(array);
        let acc = initial;
        const out = g.map((line) => line.map((v) => {
          acc = invoke(fn, [acc, v]);
          return node.name === 'SCAN' ? one(acc) : acc;
        }));
        return node.name === 'SCAN' ? out : acc;
      }
      case 'BYROW':
      case 'BYCOL': {
        const g = to2d(lead[0] ?? '');
        if (node.name === 'BYROW') return g.map((line) => [one(invoke(fn, [[line]]))]);
        const cols = g[0]?.length ?? 0;
        return [Array.from({ length: cols }, (_, j) => one(invoke(fn, [g.map((line) => [line[j]])])))];
      }
      case 'MAKEARRAY': {
        const r = toNumber(scalar(lead[0]));
        const c = toNumber(scalar(lead[1]));
        const e = firstError([r, c]);
        if (e) return e;
        if (r < 1 || c < 1 || r * c > 1048576) return ERR.VALUE('MAKEARRAY needs positive dimensions');
        return Array.from({ length: Math.trunc(r) }, (_, i) => Array.from({ length: Math.trunc(c) }, (_, j) => one(invoke(fn, [i + 1, j + 1]))));
      }
      default:
        if (ctx.notes) ctx.notes.unknown = 'it uses a function this program does not know';
        return ERR.NAME('unknown function ' + node.name);
    }
  }

  const scalarOrArray = (v) => v;

  /**
   * An array formula from a file, where giving one answer in place of several
   * would lose the others: a list that reaches a function answering for its
   * first value alone is noted, however deep in the formula it is.
   */
  const watched = (node) => {
    if (node.type === 'call' && !LOOKED_AT.has(node)) {
      LOOKED_AT.add(node);
      node.args.forEach((a, i) => { if (answersFirstOnly(node.name, i, node.args)) FIRST_ONLY.add(a); });
    }
    // ROW and COLUMN answer for the first line of what they are given, and only for a reference written out.
    if (node.type === 'call' && (node.name === 'ROW' || node.name === 'COLUMN') && node.args.length === 1 && node.args[0].type !== 'cell') {
      const { type, start, end } = node.args[0];
      const along = node.name === 'ROW' ? 'row' : 'col';
      if (type !== 'range' || start[along] !== end[along]) ctx.lists.single = `${node.name} answers for one line at a time in this program`;
    }
    const value = evalPlain(node);
    if (FIRST_ONLY.has(node) && Array.isArray(value)) {
      const grid = to2d(value);
      const many = grid.length > 1 || (grid[0]?.length ?? 0) > 1 || (value.full && value.full.rows * value.full.cols > 1);
      if (many) ctx.lists.single = 'it gives a list to a function that takes one value at a time in this program';
    }
    return value;
  };
  const evalNode = ctx.lists ? watched : evalPlain;

  try {
    const result = evalNode(ast);
    // A LAMBDA is called, never shown — unless the caller asked for it (a
    // defined name holding one, about to be called).
    if (result instanceof Lambda) return context.lambda ? result : ERR.CALC('a LAMBDA must be called with values');
    // In spill mode the caller WANTS the whole array — that is what spills.
    // Everywhere else a top-level array collapses to its first cell, the
    // legacy implicit intersection.
    if (Array.isArray(result) && result.acrossSheets) return ERR.VALUE('cells across sheets go inside a function such as SUM');
    if (context.spill) return result;
    return Array.isArray(result) ? scalar(result) : result;
  } catch (e) {
    return isError(e) ? e : ERR.VALUE(e.message ?? String(e));
  }
}

/**
 * An R1C1 reference as A1, or null: R2C3, R[-1]C, R1C1:R2C2, Sheet!R1C1. A
 * bracket counts from the formula's own cell.
 */
function r1c1ToA1(text, ctx) {
  const bang = String(text).lastIndexOf('!');
  const prefix = bang >= 0 ? String(text).slice(0, bang + 1) : '';
  const body = bang >= 0 ? String(text).slice(bang + 1) : String(text);
  const one = (part) => {
    const m = /^R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?$/i.exec(part);
    if (!m) return null;
    const at = (t, here) => (t === undefined ? here : t[0] === '[' ? here + Number(t.slice(1, -1)) : Number(t) - 1);
    const row = at(m[1], ctx.row ?? 0);
    const col = at(m[2], ctx.col ?? 0);
    return row < 0 || col < 0 ? null : indexToCol(col) + (row + 1);
  };
  const parts = body.split(':').map(one);
  return parts.some((p) => p === null) || parts.length > 2 ? null : prefix + parts.join(':');
}

/** The functions that call a LAMBDA once for each value. */
const LAMBDA_HELPERS = new Set(['MAP', 'REDUCE', 'SCAN', 'BYROW', 'BYCOL', 'MAKEARRAY']);

/** Any value as a rectangular 2-D array — the shape broadcasting works in. */
function to2d(v) {
  if (!Array.isArray(v)) return [[v]];
  return Array.isArray(v[0]) ? v : [v];
}

/** One element of a 2-D array under broadcast rules: 1 extends, else #N/A. */
function pick2d(grid, i, j) {
  const rows = grid.length;
  const cols = grid[0]?.length ?? 0;
  const ri = rows === 1 ? 0 : i;
  const cj = cols === 1 ? 0 : j;
  if (ri >= rows || cj >= (grid[ri]?.length ?? 0)) return ERR.NA();
  return grid[ri][cj];
}

const finite = (n) => (Number.isFinite(n) ? n : ERR.NUM());

/** Parse and evaluate in one step. Convenience for tests and one-off cells. */
export function calculate(formula, resolver, context) {
  let ast;
  try {
    ast = parse(formula);
  } catch (e) {
    return isError(e) ? e : ERR.VALUE(e.message ?? String(e));
  }
  return evaluate(ast, resolver, context);
}

export { isBlank };
