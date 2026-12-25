/**
 * How a spreadsheet reads each argument of a formula stored without the array
 * mark. Taken position by position from Excel's own answers: V wants one value,
 * so a range there means the cell in line with the formula; R takes a range as
 * it stands, but what is worked out inside it is still one value; A works on
 * whole arrays. The last two letters repeat for any further arguments.
 */
const BY_KIND = {
  // Not in what Excel was asked, which named each function by one argument and these need a range first; Excel shows =SUMIF(A1:A3,@A1:A3).
  RV_: `COUNTIF`,
  RVR_: `AVERAGEIF SUMIF`,
  RRV_: `AVERAGEIFS MAXIFS MINIFS SUMIFS`,
  RV__: `COUNTIFS`,
  A: `COLUMNS ROWS`,
  AA: `CORREL INTERCEPT SLOPE SUMX2MY2 SUMX2PY2 SUMXMY2`,
  AAAAAAA: `HSTACK MODE MODE.SNGL SUMPRODUCT VSTACK`,
  AAAV: `SORT`,
  AAV: `FILTER`,
  AAVAVAV: `SORTBY`,
  AAVV: `FORECAST.ETS.SEASONALITY`,
  ARRRRRR: `MAP`,
  AV: `ARRAYTOTEXT BYCOL BYROW IRR`,
  AVV: `DROP TAKE TOCOL TOROW UNIQUE WRAPCOLS WRAPROWS`,
  AVVV: `EXPAND INDEX`,
  AVVVVVV: `CHOOSECOLS CHOOSEROWS`,
  R: `BIN2DEC COLUMN HEX2DEC ISEVEN ISODD LAMBDA N OCT2DEC ROW T`,
  RAV: `REDUCE SCAN`,
  RR: `BIN2HEX BIN2OCT DEC2BIN DEC2HEX DEC2OCT EDATE EOMONTH HEX2BIN HEX2OCT MROUND OCT2BIN
    OCT2HEX QUOTIENT RANDBETWEEN WEEKNUM`,
  RRR: `NETWORKDAYS WORKDAY YEARFRAC`,
  RRRRRRR: `AND AVERAGE AVERAGEA CONCAT COUNT COUNTA GCD LCM MAX MAXA MEDIAN MIN MINA OR PRODUCT
    STDEV STDEV.P STDEV.S STDEVP SUM SUMSQ VAR VAR.P VAR.S VARP XOR`,
  RRVR: `NETWORKDAYS.INTL WORKDAY.INTL`,
  RV: `LARGE PERCENTILE PERCENTILE.EXC PERCENTILE.INC QUARTILE QUARTILE.EXC QUARTILE.INC SMALL`,
  RVRRRRR: `TEXTJOIN`,
  RVVVV: `OFFSET`,
  V: `ABS ACOS ACOSH ARABIC ASIN ASINH ATAN ATANH CHAR CLEAN CODE COS COSH DATEVALUE DAY
    DEGREES ERROR.TYPE EVEN EXP FACT HOUR INT ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNUMBER
    ISOWEEKNUM ISTEXT LEN LN LOG10 LOWER MINUTE MONTH NOT ODD PROPER RADIANS SECOND SIGN SIN
    SINGLE SINH SQRT TAN TANH TIMEVALUE TRANSPOSE TRIM TYPE UNICHAR UNICODE UPPER VALUE YEAR`,
  VAA: `FORECAST FORECAST.LINEAR LOOKUP`,
  VAARVV: `XLOOKUP`,
  VAAVVV: `FORECAST.ETS`,
  VAAVVVV: `FORECAST.ETS.CONFINT`,
  VAVV: `XMATCH`,
  VR: `IFERROR IFNA`,
  VRR: `IF MATCH`,
  VRRRRRR: `CHOOSE NPV`,
  VRVRVR: `IFS`,
  VRVV: `HLOOKUP VLOOKUP`,
  VV: `ATAN2 CEILING COMBIN DAYS DECIMAL DOLLAR EXACT FLOOR INDIRECT LEFT LOG MOD PERMUT POWER
    REPT RIGHT ROMAN ROUND ROUNDDOWN ROUNDUP TEXT TRUNC VALUETOTEXT WEEKDAY`,
  VVAR: `AGGREGATE`,
  VVR: `MAKEARRAY`,
  VVRVRVR: `SWITCH`,
  VVV: `BASE CEILING.MATH DATE DATEDIF DAYS360 FIND FIXED FLOOR.MATH MID SEARCH TIME`,
  VVVV: `REPLACE SEQUENCE SUBSTITUTE`,
  VVVVV: `ADDRESS FV NPER PMT PV RANDARRAY`,
  VVVVVV: `CUMIPMT CUMPRINC IPMT PPMT RATE TEXTAFTER TEXTBEFORE TEXTSPLIT`,
  VVVVVVV: `CONCATENATE`,
};

/** A function's letters. */
export const ARGUMENT_KINDS = new Map();
for (const [key, names] of Object.entries(BY_KIND)) for (const name of names.split(/\s+/)) ARGUMENT_KINDS.set(name, key.replace(/_+$/, ''));

/** Functions that can answer with several cells whatever they are given. */
export const ANSWERS_SEVERAL = new Set(`BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK IFS INDIRECT MAKEARRAY MAP
    RANDARRAY REDUCE SCAN SEQUENCE SINGLE SORT SORTBY SWITCH TAKE TEXTSPLIT TOCOL TOROW
    TRANSPOSE UNIQUE VSTACK WRAPCOLS WRAPROWS`.split(/\s+/));

/** Functions that answer with several cells only when given several. */
export const SEVERAL_WHEN_GIVEN = new Set('CHOOSE COLUMN IF IFERROR IFNA ROW XLOOKUP'.split(' '));

/** Of those, the ones whose answer is a reference: under an operator inside SUM it is still narrowed to one cell. */
export const ANSWERS_A_REFERENCE = new Set('CHOOSE IF IFERROR IFNA IFS INDEX INDIRECT OFFSET SWITCH'.split(' '));

function letterAt(kinds, i) {
  if (i < kinds.length) return kinds[i];
  if (kinds.length < 2) return kinds[kinds.length - 1];
  return kinds[kinds.length - 2 + ((i - kinds.length) % 2)];
}

/** Of the places marked R, those that take one value and not a range: by function, how many from the first. */
const ONE_VALUE_NOT_RANGE = new Map();
const oneValueIn = (count, names) => { for (const name of names.split(/\s+/)) ONE_VALUE_NOT_RANGE.set(name, count); };
oneValueIn(1, 'BIN2DEC HEX2DEC ISEVEN ISODD N OCT2DEC T');
oneValueIn(2, 'BIN2HEX BIN2OCT DEC2BIN DEC2HEX DEC2OCT EDATE EOMONTH HEX2BIN HEX2OCT MROUND NETWORKDAYS NETWORKDAYS.INTL OCT2BIN OCT2HEX QUOTIENT RANDBETWEEN WEEKNUM WORKDAY WORKDAY.INTL');
oneValueIn(3, 'YEARFRAC');

/** The places marked V where a list is answered for here, by function: the first and, where there are more, the last. */
const LIST_IS_ANSWERED = new Map(Object.entries({
  CHOOSECOLS: [1, Infinity], CHOOSEROWS: [1, Infinity], COUNTIF: [1, 1], IF: [0, 0], IFERROR: [0, 0], IFNA: [0, 0], SINGLE: [0, 0], SUMIF: [1, 1],
  TEXTAFTER: [1, 1], TEXTBEFORE: [1, 1], TEXTJOIN: [1, 1], TEXTSPLIT: [1, 2], TRANSPOSE: [0, 0], TYPE: [0, 0], VALUETOTEXT: [0, 0], XMATCH: [0, 0],
}));

/**
 * Whether a function works with one value in this place and, given a list,
 * answers for the first of it alone. Excel answers once for each when the
 * formula has the array mark: LEN(A1:A3) is three lengths.
 */
export function answersFirstOnly(name, i, args) {
  if (name === 'SUBTOTAL') return i === 0;
  if (name === 'RANK' || name === 'RANK.EQ') return i !== 1;
  if (name === 'MATCH' && i === 2) return true;
  // AGGREGATE(14,6,range,k) takes k; AGGREGATE(9,6,range,range) takes ranges.
  if (name === 'AGGREGATE' && i === 3) return !(args[0]?.type === 'literal' && args[0].value < 14);
  const kinds = ARGUMENT_KINDS.get(name);
  if (!kinds) return false;
  const kind = letterAt(kinds, i);
  if (kind === 'R') return i < (ONE_VALUE_NOT_RANGE.get(name) ?? 0);
  if (kind !== 'V') return false;
  const answered = LIST_IS_ANSWERED.get(name);
  return !answered || i < answered[0] || i > answered[1];
}
