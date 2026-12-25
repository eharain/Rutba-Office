/**
 * What an argument left empty means: `IF(A1>1,,5)`, `SUM(A1,,A2)`.
 *
 * The general rule is a plain one: it is 0 where a number is asked for, empty
 * text where words are, and FALSE where a yes or no is. So `ROUND(A1/3,)`
 * rounds to whole numbers, `VLOOKUP(7,A1:B9,2,)` looks for the exact value,
 * and `SUBSTITUTE("aba","a",)` takes every "a" out. The tables below hold the
 * functions that read one in another way.
 *
 * It is not a reference to an empty cell: `COUNT(1,,2)` is 3, and
 * `COUNT(1,B9,2)` over an empty B9 is 2.
 */

/** Totals count one as a 0 of their own. */
const COUNTED_AS_ZERO = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA']);

/** And these as a FALSE. */
const COUNTED_AS_FALSE = new Set(['AND', 'OR', 'XOR']);

/** Arguments, counted from 0, where one is the same as writing nothing there. */
const AS_LEFT_OUT = { XLOOKUP: [3, 4, 5] };

/** And where it stands for a value of its own: TEXTJOIN leaves empty cells out unless it is told not to, and SEQUENCE makes one row. */
const STANDS_FOR = { TEXTJOIN: { 1: true }, SEQUENCE: { 0: 1 } };

/**
 * Where the meaning is not known for certain. Such a formula is not worked
 * out: it keeps the answer the file stored, as one with an unknown function
 * does, rather than show a number that may be wrong. `true` is every argument.
 */
const NOT_KNOWN = {
  // Totals and measures other than the six above.
  PRODUCT: true, SUMSQ: true, SUMPRODUCT: true, MEDIAN: true, MODE: true, 'MODE.SNGL': true, GCD: true, LCM: true,
  STDEV: true, STDEVP: true, 'STDEV.S': true, 'STDEV.P': true, VAR: true, VARP: true, 'VAR.S': true, 'VAR.P': true,
  AVERAGEA: true, MAXA: true, MINA: true,
  // A criterion, and the range to add up.
  COUNTIF: true, SUMIF: true, AVERAGEIF: true, COUNTIFS: true, SUMIFS: true, AVERAGEIFS: true, MAXIFS: true, MINIFS: true,
  IFS: true, SWITCH: true, LOOKUP: true, VSTACK: true, HSTACK: true,
  NPV: true, COUNTBLANK: true, CORREL: true, SLOPE: true, INTERCEPT: true, FORECAST: true, 'FORECAST.LINEAR': true,
  SUMX2MY2: true, SUMX2PY2: true, SUMXMY2: true, 'FORECAST.ETS': true, 'FORECAST.ETS.CONFINT': true, 'FORECAST.ETS.SEASONALITY': true,
  // What to look for, and the list or table to look in.
  VLOOKUP: [0, 1], HLOOKUP: [0, 1], MATCH: [0, 1], XMATCH: [0, 1], XLOOKUP: [0, 1, 2], INDEX: [0, 3], OFFSET: [0],
  LARGE: [0], SMALL: [0], RANK: [0, 1], 'RANK.EQ': [0, 1], PERCENTILE: [0], 'PERCENTILE.INC': [0], 'PERCENTILE.EXC': [0],
  QUARTILE: [0], 'QUARTILE.INC': [0], 'QUARTILE.EXC': [0], SORT: [0], SORTBY: [0], UNIQUE: [0], TAKE: [0], DROP: [0],
  CHOOSECOLS: [0], CHOOSEROWS: [0], TOCOL: [0], TOROW: [0],
  // An optional argument whose usual value is not 0.
  ADDRESS: [2, 3, 4], BASE: [2], 'CEILING.MATH': [1], DOLLAR: [1], EXPAND: [0, 3], FILTER: [0, 1, 2], FIND: [2], FIXED: [1],
  'FLOOR.MATH': [1], IRR: [1], LOG: [1], 'NETWORKDAYS.INTL': [2], RATE: [5], SEARCH: [2], SUBSTITUTE: [3],
  TEXTAFTER: [5], TEXTBEFORE: [5], TEXTSPLIT: [5], WEEKDAY: [1], WEEKNUM: [1], 'WORKDAY.INTL': [2], WRAPCOLS: [0, 2], WRAPROWS: [0, 2],
  TEXT: [1], BIN2HEX: [1], BIN2OCT: [1], DEC2BIN: [1], DEC2HEX: [1], DEC2OCT: [1], HEX2BIN: [1], HEX2OCT: [1], OCT2BIN: [1], OCT2HEX: [1],
};

/** Whether a call leaves empty an argument whose meaning is not known. `known` says whether the name is a function of the library. */
export function gapNotKnown(node, known) {
  const gaps = node.args.flatMap((a, i) => (a.type === 'empty' ? [i] : []));
  if (!gaps.length) return false;
  // LET, LAMBDA and its helpers, and a LAMBDA called by its name.
  if (!known) return true;
  if (node.name === 'SUBTOTAL') return gaps.some((i) => i > 0);
  if (node.name === 'AGGREGATE') return gaps.some((i) => i > 1);
  const where = Object.hasOwn(NOT_KNOWN, node.name) ? NOT_KNOWN[node.name] : null;
  return where === true || Boolean(where && gaps.some((i) => where.includes(i)));
}

/** The value the function `name` is handed for its argument `index` left empty. */
export function gapValue(name, index) {
  if (COUNTED_AS_ZERO.has(name)) return 0;
  if (COUNTED_AS_FALSE.has(name)) return false;
  if (AS_LEFT_OUT[name]?.includes(index)) return undefined;
  return STANDS_FOR[name]?.[index] ?? null;
}

/** Every function the tables above name. */
export const tableNames = () => [...COUNTED_AS_ZERO, ...COUNTED_AS_FALSE, ...Object.keys(AS_LEFT_OUT), ...Object.keys(STANDS_FOR), ...Object.keys(NOT_KNOWN)];
