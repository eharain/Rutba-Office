/**
 * Pivot tables — read, compute, refresh.
 *
 * The last thing in the capability register that was preserved and wholly
 * unmodelled. Worth being precise about what a pivot actually IS in a file,
 * because it decides what "support" can honestly mean:
 *
 *   - The pivot's numbers are MATERIALISED into ordinary sheet cells. A
 *     reader that never heard of pivots still shows the right figures, which
 *     is why a customer's pivot has always looked correct here.
 *   - Beside them sits a `pivotTableDefinition` (which field is on which
 *     axis, how each value is aggregated, where the rectangle lives) and a
 *     `pivotCacheDefinition` + `pivotCacheRecords` pair — a SNAPSHOT of the
 *     source data taken when the pivot was last refreshed.
 *
 * So the gap was never rendering. It was that editing the source changed
 * nothing: the materialised cells kept last week's totals, silently. This
 * module closes that — it reads the definition, recomputes the grid from the
 * LIVE source values, and rewrites the rectangle.
 *
 * **The cache is deliberately not rebuilt.** Rewriting `pivotCacheRecords`
 * means renumbering shared items and every `<item x="n"/>` that indexes them,
 * across parts, for no gain a person can see. Instead a refresh sets
 * `refreshOnLoad="1"` on the cache definition — the same mechanism the
 * formula layer uses with `fullCalcOnLoad` — so Excel rebuilds its own cache
 * from the source the moment it opens the file. Our numbers and Excel's agree
 * because both are computed from the same source range, not because we
 * reverse-engineered its cache format.
 *
 * Sourcing note, as everywhere in this package: this is written from
 * ECMA-376 / ISO/IEC 29500, not from reading another implementation.
 */
import { compareValues, isError } from '@rutba/formula';
import { formatValue } from '@rutba/formula/numfmt';
import { OoxmlPackage } from './package.js';
import { parseRef, makeRef } from './workbook.js';
import { chartPartXml } from './build.js';

const attrsOf = (tag) => {
  const out = {};
  const re = /([\w:.-]+)\s*=\s*"([^"]*)"/g;
  let m;
  while ((m = re.exec(tag ?? ''))) out[m[1]] = m[2];
  return out;
};

const unesc = (s) => String(s)
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
  .replace(/&apos;/g, "'").replace(/&amp;/g, '&');

const esc = (s) => String(s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  .replace(/"/g, '&quot;');

/** A flag attribute: absent means the schema default, which is usually on. */
const flagOn = (v, dflt = true) => (v === undefined ? dflt : v === '1' || v === 'true');

/** `Data!$A$1:$C$9` or `A1:C9` -> {sheet, top, left, bottom, right}. */
function parseArea(ref, fallbackSheet = null) {
  const text = String(ref ?? '').replace(/\$/g, '');
  const bang = text.lastIndexOf('!');
  let sheet = fallbackSheet;
  let body = text;
  if (bang >= 0) {
    sheet = text.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    body = text.slice(bang + 1);
  }
  const [a, b] = body.split(':');
  if (!/^[A-Z]+\d+$/.test(a ?? '')) return null;
  const from = parseRef(a);
  const to = b && /^[A-Z]+\d+$/.test(b) ? parseRef(b) : from;
  return {
    sheet,
    top: Math.min(from.row, to.row),
    left: Math.min(from.col, to.col),
    bottom: Math.max(from.row, to.row),
    right: Math.max(from.col, to.col),
  };
}

const areaRef = (a) => makeRef(a.top, a.left) + ':' + makeRef(a.bottom, a.right);

/** A date field grouped by months: its items, as Excel names them between the two out-of-range ones. */
// The words between the fields of one row or column key in a label, as this
// pivot has always joined them (a spaced long dash).
const KEY_JOIN = ' \u2014 ';
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAY_MS = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);
/** A date serial's month, 1 to 12; '' for what is not a date. */
const monthOf = (v) => (typeof v === 'number' && Number.isFinite(v) && v >= 1 ? new Date(EPOCH + Math.floor(v) * DAY_MS).getUTCMonth() + 1 : '');
/** A date serial as a cache writes a date: `2026-01-03T00:00:00`. */
const isoOf = (v) => new Date(EPOCH + Math.floor(v) * DAY_MS).toISOString().slice(0, 19);
/** A date serial as a group's out-of-range item says it: `03/01/2026`. */
const dayText = (v) => { const d = new Date(EPOCH + Math.floor(v) * DAY_MS); return String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + d.getUTCFullYear(); };

/** The aggregate a data field asks for. `sum` is the schema's default. */
const SUBTOTALS = new Set([
  'sum', 'count', 'countNums', 'average', 'max', 'min', 'product',
  'stdDev', 'stdDevp', 'var', 'varp',
]);

/** A cache field's `<sharedItems>` children, as values: text, numbers, flags, blanks. */
// "Show values as": the calculations a value field is shown through here.
// The three shares are fractions, worn as 0.00%; the difference is from the
// item before, along the first field of the rows (else the columns).
export const SHOW_AS = ['normal', 'percentOfTotal', 'percentOfRow', 'percentOfCol', 'difference'];
const SHARES = new Set(['percentOfTotal', 'percentOfRow', 'percentOfCol']);
/** `baseItem` for "the item before", as Excel writes it. */
const PREVIOUS_ITEM = '1048828';
/** The format a share is shown in. */
export const SHARE_FORMAT = '0.00%';

function readSharedItems(body) {
  const out = [];
  for (const m of String(body).matchAll(/<(s|n|b|e|m|d)\b([^>]*?)(?:\/>|>[\s\S]*?<\/\1>)/g)) {
    const a = attrsOf(m[2]);
    if (m[1] === 'm') out.push('');
    else if (m[1] === 'n') out.push(Number(a.v));
    else if (m[1] === 'b') out.push(a.v === '1' || a.v === 'true');
    else out.push(unesc(a.v ?? ''));
  }
  return out;
}

/**
 * Every pivot table in a workbook, with its cache and its layout, read from
 * the parts each sheet's relationships point at.
 *
 * A pivot this module cannot honestly recompute comes back with `unsupported`
 * set to the reason rather than being omitted — the file HAS one, and saying
 * "there is a pivot here and this is why its Refresh button is missing" is
 * the honest report. Silence would read as "no pivot".
 */
export function readPivots(wb) {
  const out = [];
  for (const { name: sheetName, part } of wb.sheets()) {
    for (const rel of wb.pkg.rels(part)) {
      if (!String(rel.Type).endsWith('/pivotTable')) continue;
      const tablePart = OoxmlPackage.resolveTarget(part, rel.Target);
      if (!wb.pkg.has(tablePart)) continue;
      const pivot = readPivotPart(wb, sheetName, tablePart);
      if (pivot) out.push(pivot);
    }
  }
  return out;
}

function readPivotPart(wb, sheetName, tablePart) {
  const xml = wb.pkg.text(tablePart);
  const head = attrsOf((/<pivotTableDefinition\b([^>]*?)>/.exec(xml) ?? [])[1] ?? '');
  const location = attrsOf((/<location\b([^>]*?)\/?>/.exec(xml) ?? [])[1] ?? '');
  const area = parseArea(location.ref, sheetName);
  if (!area) return null;

  // The cache definition sits behind this part's own relationship.
  const cacheRel = wb.pkg.rels(tablePart).find((r) => String(r.Type).endsWith('/pivotCacheDefinition'));
  const cachePart = cacheRel ? OoxmlPackage.resolveTarget(tablePart, cacheRel.Target) : null;

  const pivot = {
    name: unesc(head.name ?? head.displayName ?? 'PivotTable'),
    sheet: sheetName,
    part: tablePart,
    cachePart,
    location: {
      ...area,
      firstHeaderRow: Number(location.firstHeaderRow ?? 1),
      firstDataRow: Number(location.firstDataRow ?? 1),
      firstDataCol: Number(location.firstDataCol ?? 1),
    },
    // Layout flags. Modern Excel writes compact form by default; a file that
    // says otherwise gets its own look back, which is the whole point of
    // reading them rather than picking one.
    compact: flagOn(head.compact, true),
    outline: flagOn(head.outline, true),
    dataOnRows: flagOn(head.dataOnRows, false),
    rowGrandTotals: flagOn(head.rowGrandTotals, true),
    colGrandTotals: flagOn(head.colGrandTotals, true),
    source: null,
    cacheFields: [],
    rowFields: [],
    colFields: [],
    pageFields: [],
    dataFields: [],
    hidden: new Map(),
    unsupported: null,
  };

  if (!cachePart || !wb.pkg.has(cachePart)) {
    pivot.unsupported = 'its cache definition is missing from the file';
    return pivot;
  }

  const cacheXml = wb.pkg.text(cachePart);
  const sourceTag = /<worksheetSource\b([^>]*?)\/?>/.exec(cacheXml);
  const cacheSource = attrsOf((/<cacheSource\b([^>]*?)\/?>/.exec(cacheXml) ?? [])[1] ?? '');
  if (!sourceTag || (cacheSource.type && cacheSource.type !== 'worksheet')) {
    pivot.unsupported = 'its data comes from outside this workbook';
    return pivot;
  }
  const sa = attrsOf(sourceTag[1]);
  // A source given as a defined name is resolved by the caller, which has the
  // name table; recorded here so the reason is specific.
  if (!sa.ref && sa.name) {
    pivot.sourceName = unesc(sa.name);
    pivot.unsupported = 'its source is the defined name "' + unesc(sa.name) + '"';
    return pivot;
  }
  pivot.source = parseArea(sa.ref, sa.sheet ? unesc(sa.sheet) : sheetName);
  if (pivot.source && sa.sheet) pivot.source.sheet = unesc(sa.sheet);
  if (!pivot.source) {
    pivot.unsupported = 'its source range could not be read';
    return pivot;
  }

  const fieldsBlock = /<cacheFields\b[^>]*>([\s\S]*?)<\/cacheFields>/.exec(cacheXml);
  if (fieldsBlock) {
    for (const m of fieldsBlock[1].matchAll(/<cacheField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cacheField>)/g)) {
      const a = attrsOf(m[1]);
      const body = m[2] ?? '';
      // The field's shared items, when the cache keeps them: the values an
      // `<item x="n"/>` in the table definition — and a slicer's `<i x>` —
      // index. Null when the cache writes the field's values literally.
      const shared = /<sharedItems\b[^>]*?(?:\/>|>([\s\S]*?)<\/sharedItems>)/.exec(body);
      const items = shared && shared[1] !== undefined ? readSharedItems(shared[1]) : null;
      // A date field grouped into months in its own place (base its own
      // index, no parent) is one this editor works out; any other grouping
      // (quarters, years, number bands, a grouped copy) it cannot.
      const group = /<fieldGroup\b([^>]*?)(?:\/>|>([\s\S]*?)<\/fieldGroup>)/.exec(body);
      const ga = group ? attrsOf(group[1]) : null;
      const by = group ? attrsOf((/<rangePr\b([^>]*?)\/?>/.exec(group[2] ?? '') ?? [])[1] ?? '').groupBy : null;
      const months = Boolean(group) && ga.par === undefined && Number(ga.base) === pivot.cacheFields.length && by === 'months';
      pivot.cacheFields.push({ name: unesc(a.name ?? ''), grouped: Boolean(group) && !months, items, ...(months ? { group: 'months' } : {}) });
    }
  }
  const x14 = /<x14:pivotCacheDefinition\b([^>]*?)\/?>/.exec(cacheXml);
  pivot.cacheId = Number(head.cacheId ?? 0) || null;
  pivot.slicerCacheId = x14 && attrsOf(x14[1]).pivotCacheId ? Number(attrsOf(x14[1]).pivotCacheId) : null;
  if (pivot.cacheFields.some((f) => f.grouped)) {
    pivot.unsupported = 'one of its fields is grouped (dates into months, or numbers into bands)';
    return pivot;
  }

  // pivotFields are positional: the Nth is the Nth cache field.
  const pivotFieldsBlock = /<pivotFields\b[^>]*>([\s\S]*?)<\/pivotFields>/.exec(xml);
  const pivotFields = [];
  if (pivotFieldsBlock) {
    for (const m of pivotFieldsBlock[1].matchAll(/<pivotField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/pivotField>)/g)) {
      pivotFields.push({ attrs: attrsOf(m[1]), body: m[2] ?? '' });
    }
  }
  if (pivotFields.some((f) => f.attrs.formula !== undefined)) {
    pivot.unsupported = 'it has a calculated field';
    return pivot;
  }
  // Items hidden in a field — a filter on its row or column labels, or a
  // slicer's choice — by their index into the field's shared items.
  pivot.hidden = new Map();
  // And each field's items in the order the table lists them: what a
  // filter's `item` counts along.
  pivot.itemOrder = new Map();
  pivotFields.forEach((f, fld) => {
    const set = new Set();
    const order = [];
    for (const m of f.body.matchAll(/<item\b([^>]*?)\/?>/g)) {
      const a = attrsOf(m[1]);
      if (a.t !== undefined || a.x === undefined) continue;
      order.push(Number(a.x));
      if (a.h === '1' || a.h === 'true') set.add(Number(a.x));
    }
    if (set.size) pivot.hidden.set(fld, set);
    if (order.length) pivot.itemOrder.set(fld, order);
  });
  // How a field's items are ordered when it is not down the alphabet: up it,
  // or by a value (`by` the value's place in Values), largest or smallest first.
  pivot.sorts = new Map();
  pivotFields.forEach((f, fld) => {
    const type = f.attrs.sortType;
    if (type !== 'ascending' && type !== 'descending') return;
    const scope = /<autoSortScope\b[\s\S]*?<\/autoSortScope>/.exec(f.body);
    const x = scope ? /<x\b([^>]*?)\/?>/.exec(scope[0]) : null;
    const by = scope ? Number((x ? attrsOf(x[1]).v : 0) ?? 0) || 0 : 'label';
    pivot.sorts.set(fld, { descending: type === 'descending', by });
  });

  const indices = (block, tag) => {
    const b = new RegExp('<' + block + '\\b[^>]*>([\\s\\S]*?)</' + block + '>').exec(xml);
    if (!b) return [];
    return [...b[1].matchAll(new RegExp('<' + tag + '\\b([^>]*?)\\/?>', 'g'))]
      .map((m) => Number(attrsOf(m[1]).x ?? attrsOf(m[1]).fld));
  };

  pivot.rowFields = indices('rowFields', 'field').filter((n) => Number.isInteger(n));
  pivot.colFields = indices('colFields', 'field').filter((n) => Number.isInteger(n));

  const pageBlock = /<pageFields\b[^>]*>([\s\S]*?)<\/pageFields>/.exec(xml);
  if (pageBlock) {
    for (const m of pageBlock[1].matchAll(/<pageField\b([^>]*?)\/?>/g)) {
      const a = attrsOf(m[1]);
      pivot.pageFields.push({
        fld: Number(a.fld),
        item: a.item === undefined ? null : Number(a.item),
      });
    }
  }
  // The Filters area sits above the location Excel stores, a blank line
  // between (rowPageCount says how many lines it takes); the rectangle
  // worked with here holds it, so a refresh lays it out where it was.
  const pageRows = Number(location.rowPageCount ?? 0);
  if (pageRows > 0) pivot.location.top = Math.max(0, pivot.location.top - pageRows - 1);

  const dataBlock = /<dataFields\b[^>]*>([\s\S]*?)<\/dataFields>/.exec(xml);
  if (dataBlock) {
    for (const m of dataBlock[1].matchAll(/<dataField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataField>)/g)) {
      const a = attrsOf(m[1]);
      const subtotal = a.subtotal ?? 'sum';
      if (!SUBTOTALS.has(subtotal)) {
        pivot.unsupported = 'it summarises with "' + subtotal + '", which this editor cannot compute';
        return pivot;
      }
      // Show Values As: no calculation, a share of a total, or the difference
      // from the item before. Any other way Excel shows a value (a running
      // total, a rank, % of a parent or of an item; Excel 2010's are in the
      // field's extension as pivotShowAs) this editor cannot work out: the
      // pivot keeps the figures Excel wrote and is not recomputed, as with a
      // summary it cannot compute, where before a refresh put plain sums in
      // their place without a word (B70).
      const asked = a.showDataAs ?? 'normal';
      const later = /\bpivotShowAs="([^"]*)"/.exec(m[2] ?? '')?.[1] ?? 'normal';
      const known = (asked === 'normal' || SHARES.has(asked) || (asked === 'difference' && a.baseItem === PREVIOUS_ITEM)) && later === 'normal';
      if (!known) {
        pivot.unsupported = 'it shows a value as "' + (later !== 'normal' ? later : asked) + '", which this editor cannot compute';
        return pivot;
      }
      const showAs = asked;
      pivot.dataFields.push({
        fld: Number(a.fld),
        subtotal,
        name: a.name !== undefined ? unesc(a.name) : null,
        showAs,
        base: showAs === 'difference' ? Number(a.baseField ?? 0) : null,
      });
    }
  }

  // The `-2` field index is Excel's marker for the Values axis — where the
  // data-field names themselves sit when there is more than one. We place
  // them by rule instead, so the marker is dropped from the axis lists.
  pivot.rowFields = pivot.rowFields.filter((n) => n >= 0);
  pivot.colFields = pivot.colFields.filter((n) => n >= 0);

  if (!pivot.dataFields.length) {
    pivot.unsupported = 'it has no value field to summarise';
  }
  return pivot;
}

/** The label a data field wears: its own name, or "Sum of Qty". */
export function dataFieldLabel(pivot, df) {
  if (df.name) return df.name;
  const field = pivot.cacheFields[df.fld]?.name ?? 'field';
  const verb = {
    sum: 'Sum', count: 'Count', countNums: 'Count', average: 'Average',
    max: 'Max', min: 'Min', product: 'Product',
    stdDev: 'StdDev', stdDevp: 'StdDevp', var: 'Var', varp: 'Varp',
  }[df.subtotal] ?? 'Sum';
  return verb + ' of ' + field;
}

/** Aggregate a list of raw cell values the way a data field asks. */
function aggregate(values, how) {
  const nums = [];
  let nonEmpty = 0;
  for (const v of values) {
    if (isError(v)) return v;
    if (v === '' || v === null || v === undefined) continue;
    nonEmpty += 1;
    if (typeof v === 'number') nums.push(v);
    else if (typeof v === 'boolean') nums.push(v ? 1 : 0);
  }
  if (how === 'count') return nonEmpty;
  if (how === 'countNums') return nums.length;
  if (!nums.length) return how === 'sum' || how === 'product' ? 0 : '';

  const sum = nums.reduce((s, n) => s + n, 0);
  switch (how) {
    case 'sum': return sum;
    case 'average': return sum / nums.length;
    case 'max': return Math.max(...nums);
    case 'min': return Math.min(...nums);
    case 'product': return nums.reduce((p, n) => p * n, 1);
    default: break;
  }
  // The spread family. Sample forms need two points; a single one has no
  // spread to report, which is #DIV/0! in a spreadsheet, not zero.
  const mean = sum / nums.length;
  const ss = nums.reduce((s, n) => s + (n - mean) ** 2, 0);
  const sample = how === 'stdDev' || how === 'var';
  if (sample && nums.length < 2) return '';
  const variance = ss / (sample ? nums.length - 1 : nums.length);
  return how === 'var' || how === 'varp' ? variance : Math.sqrt(variance);
}

/** Pivot item order: spreadsheet collation, blanks last. */
function compareItems(a, b) {
  const aBlank = a === '' || a === null || a === undefined;
  const bBlank = b === '' || b === null || b === undefined;
  if (aBlank || bBlank) return aBlank && bBlank ? 0 : (aBlank ? 1 : -1);
  const c = compareValues(a, b);
  return isError(c) ? 0 : c;
}

// Joined with the UNIT SEPARATOR control character, which no cell value
// contains — a printable separator is a collision: with a plain join,
// ['at:b'] and ['a','b'] key identically and land in one bucket.
const keyOf = (values) => values
  .map((v) => (typeof v === 'string' ? 't:' + v.toLowerCase() : typeof v + ':' + String(v)))
  .join('\u001f');

/**
 * Compute a pivot's grid from LIVE source values.
 *
 * `readCell(sheet, row, col)` is the whole interface to the data, so the
 * caller decides what "live" means — the calculation model in an open editor,
 * the stored values in a file being processed.
 *
 * Returns the rectangle as a list of `{row, col, value}` in ABSOLUTE sheet
 * coordinates, plus its size, so a caller can write it and compare shapes.
 *
 * `dateFormatOf(sheet, row, col)`, when given, names the date format a
 * source cell is shown in (null when it is not a date). A field whose values
 * are dates then shows its items as dates where they head a column or a row,
 * in the format the source shows them in, rather than as day numbers (B68).
 * Where an item is part of a longer text (a compact layout's joined levels,
 * a PivotChart's category or series name) the same test writes it out as
 * that date in words (B99). `date1904` is the workbook's date system.
 */
export function computePivot(pivot, readCell, { dateFormatOf = null, date1904 = false } = {}) {
  if (pivot.unsupported) throw new Error(pivot.unsupported);
  const src = pivot.source;
  const headerRow = src.top;

  // Rows of the source, as arrays indexed by cache field.
  const rows = [];
  // Each field's date format: the one its first number is shown in, when a date.
  const dateFormats = [];
  for (let r = headerRow + 1; r <= src.bottom; r++) {
    const line = [];
    for (let c = src.left; c <= src.right; c++) line.push(readCell(src.sheet, r, c));
    // A wholly empty line is the end of the data as a person reads it.
    if (line.every((v) => v === '' || v === null || v === undefined)) continue;
    if (dateFormatOf) {
      line.forEach((v, f) => {
        if (dateFormats[f] === undefined && typeof v === 'number') dateFormats[f] = dateFormatOf(src.sheet, r, src.left + f) || null;
      });
    }
    rows.push(line);
  }
  // A date field grouped by months is worked out by its month, 1 to 12,
  // which sorts as the calendar does and is shown by its name.
  const grouped = pivot.cacheFields.map((f) => f.group === 'months');
  if (grouped.some(Boolean)) {
    for (const line of rows) grouped.forEach((g, f) => { if (g) line[f] = monthOf(line[f]); });
  }
  const shownAs = (f, v) => (grouped[f] && typeof v === 'number' ? MONTHS[v - 1] ?? v : v);
  const keyText = (fields, key) => key.map((v, i) => shownAs(fields[i], v));

  // Page fields filter before anything is grouped. An item index refers to
  // the field's own distinct values in source order — which is how a cache
  // numbers them — so that ordering is rebuilt here rather than guessed.
  let visible = rows;
  // The item a filter chose: by the field's shared items where the cache
  // keeps them (what the index means in the file), a month's own number in
  // a field grouped by months, else the field's values in source order.
  const pageChoice = (pf) => {
    if (pf.item === null || !Number.isInteger(pf.fld)) return undefined;
    const x = pivot.itemOrder?.get(pf.fld)?.[pf.item] ?? pf.item;
    if (grouped[pf.fld]) return x >= 1 && x <= 12 ? x : undefined;
    const items = pivot.cacheFields[pf.fld]?.items;
    if (items) return items[x];
    const seen = [];
    for (const line of rows) {
      const v = line[pf.fld];
      if (!seen.some((x) => keyOf([x]) === keyOf([v]))) seen.push(v);
    }
    return seen[pf.item];
  };
  for (const pf of pivot.pageFields) {
    const chosen = pageChoice(pf);
    if (chosen === undefined) continue;
    visible = visible.filter((line) => keyOf([line[pf.fld] ?? '']) === keyOf([chosen]));
  }
  // Hidden items — a label filter, or a slicer's choice — leave the grid and
  // its totals, as Excel's own do.
  for (const [fld, set] of pivot.hidden ?? new Map()) {
    const items = pivot.cacheFields[fld]?.items;
    if (!items || !set.size || grouped[fld]) continue;
    const out = new Set([...set].map((x) => items[x]).filter((v) => v !== undefined).map((v) => keyOf([v])));
    visible = visible.filter((line) => !out.has(keyOf([line[fld] ?? ''])));
  }

  const tupleOf = (line, fields) => fields.map((f) => line[f] ?? '');

  const sorts = pivot.sorts ?? new Map();
  const axisKeys = (fields) => {
    if (!fields.length) return [[]];
    const map = new Map();
    for (const line of visible) {
      const t = tupleOf(line, fields);
      const k = keyOf(t);
      if (!map.has(k)) map.set(k, t);
    }
    // A field sorted by a value: each of its items' total of that value, over
    // the lines under the item at its level (what its Grand Total would say).
    const totals = fields.map((f, i) => {
      const s = sorts.get(f);
      const df = s && s.by !== 'label' ? pivot.dataFields[s.by] : null;
      if (!df) return null;
      const groups = new Map();
      for (const line of visible) {
        const k = keyOf(tupleOf(line, fields.slice(0, i + 1)));
        let g = groups.get(k);
        if (!g) { g = []; groups.set(k, g); }
        g.push(line[df.fld]);
      }
      const out = new Map();
      for (const [k, values] of groups) out.set(k, aggregate(values, df.subtotal));
      return out;
    });
    return [...map.values()].sort((a, b) => {
      for (let i = 0; i < a.length; i++) {
        const s = sorts.get(fields[i]);
        const dir = s?.descending ? -1 : 1;
        if (totals[i]) {
          const va = totals[i].get(keyOf(a.slice(0, i + 1)));
          const vb = totals[i].get(keyOf(b.slice(0, i + 1)));
          const na = typeof va === 'number' && Number.isFinite(va);
          const nb = typeof vb === 'number' && Number.isFinite(vb);
          // An item with no number to sort by comes last, either way.
          if (na !== nb) return na ? -1 : 1;
          if (na && va !== vb) return (va < vb ? -1 : 1) * dir;
          // Equal totals: down the alphabet.
          const c = compareItems(a[i], b[i]);
          if (c !== 0) return c;
        } else {
          const c = compareItems(a[i], b[i]) * dir;
          if (c !== 0) return c;
        }
      }
      return 0;
    });
  };

  const rowKeys = axisKeys(pivot.rowFields);
  const colKeys = axisKeys(pivot.colFields);

  // Bucket every source row once, then read the buckets — one pass over the
  // data rather than one per output cell, which is the difference between a
  // pivot that refreshes instantly and one that stalls on a real workbook.
  const buckets = new Map();
  for (const line of visible) {
    const rk = keyOf(tupleOf(line, pivot.rowFields));
    const ck = keyOf(tupleOf(line, pivot.colFields));
    const k = rk + '\u001e' + ck;
    let bucket = buckets.get(k);
    if (!bucket) {
      // The two halves are kept BESIDE the key rather than parsed back out
      // of it: splitting a joined key is exactly where a value containing
      // the separator would land in the wrong bucket.
      bucket = { rk, ck, lines: [] };
      buckets.set(k, bucket);
    }
    bucket.lines.push(line);
  }
  const linesFor = (rowKey, colKey) => {
    if (rowKey === null && colKey === null) return visible;
    const wantRow = rowKey === null ? null : keyOf(rowKey);
    const wantCol = colKey === null ? null : keyOf(colKey);
    const out = [];
    for (const b of buckets.values()) {
      if (wantRow !== null && b.rk !== wantRow) continue;
      if (wantCol !== null && b.ck !== wantCol) continue;
      out.push(...b.lines);
    }
    return out;
  };
  const valueAt = (rowKey, colKey, df) =>
    aggregate(linesFor(rowKey, colKey).map((line) => line[df.fld]), df.subtotal);

  // "Show values as": a share of the grand total, of the row's total or of
  // the column's, or the difference from the item before. The totals a share
  // divides by are worked out once each.
  const wholes = new Map();
  const whole = (rowKey, colKey, df) => {
    const k = (rowKey === null ? '*' : 'k' + keyOf(rowKey)) + '\u001e' + (colKey === null ? '*' : 'k' + keyOf(colKey)) + '\u001e' + pivot.dataFields.indexOf(df);
    if (!wholes.has(k)) wholes.set(k, valueAt(rowKey, colKey, df));
    return wholes.get(k);
  };
  const numberIn = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : null);
  const share = (v, of) => {
    const a = numberIn(v);
    const b = numberIn(of);
    return a === null || b === null || b === 0 ? '' : a / b;
  };
  // The key before each key along one level, the other levels the same.
  const befores = new Map();
  const before = (keys, axis, level, key) => {
    const id = axis + ':' + level;
    if (!befores.has(id)) {
      const prev = new Map();
      const last = new Map();
      for (const k of keys) {
        const rest = keyOf(k.filter((_, i) => i !== level));
        prev.set(keyOf(k), last.get(rest) ?? null);
        last.set(rest, k);
      }
      befores.set(id, prev);
    }
    return befores.get(id).get(keyOf(key)) ?? null;
  };
  const shown = (rowKey, colKey, df) => {
    const raw = valueAt(rowKey, colKey, df);
    if (isError(raw)) return raw;
    switch (df.showAs) {
      case 'percentOfTotal': return share(raw, whole(null, null, df));
      case 'percentOfRow': return share(raw, whole(rowKey, null, df));
      case 'percentOfCol': return share(raw, whole(null, colKey, df));
      case 'difference': {
        const onRows = pivot.rowFields.indexOf(df.base);
        const onCols = pivot.colFields.indexOf(df.base);
        // The first item has nothing before it, and a total is of no item: both stay empty.
        if (onRows >= 0) {
          const prev = rowKey === null ? null : before(rowKeys, 'r', onRows, rowKey);
          const a = numberIn(raw);
          const b = prev ? numberIn(valueAt(prev, colKey, df)) : null;
          return a === null || b === null ? '' : a - b;
        }
        if (onCols >= 0) {
          const prev = colKey === null ? null : before(colKeys, 'c', onCols, colKey);
          const a = numberIn(raw);
          const b = prev ? numberIn(valueAt(rowKey, prev, df)) : null;
          return a === null || b === null ? '' : a - b;
        }
        return raw;
      }
      default: return raw;
    }
  };

  // ---- layout ------------------------------------------------------------
  const multiData = pivot.dataFields.length > 1;
  // Leaf columns: every column key crossed with every data field when there
  // is more than one, which is where Excel's "Values" level comes from.
  const leaves = [];
  for (const ck of colKeys) {
    for (const df of pivot.dataFields) leaves.push({ colKey: ck, df });
  }
  const grandCols = [];
  if (pivot.rowGrandTotals && (pivot.colFields.length > 0)) {
    for (const df of pivot.dataFields) grandCols.push({ colKey: null, df, grand: true });
  }

  // Row-header columns: compact form stacks every row field into one column,
  // tabular gives each its own.
  const rowHeaderCols = pivot.rowFields.length === 0
    ? 1
    : (pivot.compact ? 1 : pivot.rowFields.length);
  // Column-header rows: one per column field, plus a Values row when needed.
  const colHeaderRows = Math.max(1, pivot.colFields.length + (multiData ? 1 : 0));
  const pageRows = pivot.pageFields.length;

  const cells = [];
  const put = (r, c, value) => {
    if (value === undefined) return;
    cells.push({ row: pivot.location.top + r, col: pivot.location.left + c, value });
  };
  // The cells that hold a share, for whoever writes the grid to show as
  // percentages, and the dates among the headings, each with its format.
  const formats = [];
  // An item of a date field, where it stands alone in its cell, wears the
  // field's date format; a month's name, text and blanks wear nothing.
  const dateFormatFor = (fld, raw) => (!grouped[fld] && typeof raw === 'number' && dateFormats[fld]) || null;
  const putItem = (r, c, fld, raw, value) => {
    put(r, c, value);
    const format = dateFormatFor(fld, raw);
    if (format && value === raw) formats.push({ row: pivot.location.top + r, col: pivot.location.left + c, format });
  };
  // A key's items as words: a date field's item written out in its date
  // format, by the same test putItem wears it by, else as shownAs gives it.
  // For wherever an item is part of a longer text (B99).
  const keyLabels = (fields, key) => key.map((raw, i) => {
    const format = dateFormatFor(fields[i], raw);
    return format ? formatValue(raw, format, { date1904 }).text : shownAs(fields[i], raw);
  });
  const putValue = (r, c, rowKey, leaf) => {
    const value = shown(rowKey, leaf.grand ? null : leaf.colKey, leaf.df);
    put(r, c, value);
    if (SHARES.has(leaf.df.showAs) && typeof value === 'number') {
      formats.push({ row: pivot.location.top + r, col: pivot.location.left + c, format: SHARE_FORMAT });
    }
  };

  let cursor = 0;
  for (const pf of pivot.pageFields) {
    const field = pivot.cacheFields[pf.fld];
    put(cursor, 0, field ? field.name : 'Filter');
    const chosen = pageChoice(pf);
    if (chosen === undefined) put(cursor, 1, '(All)');
    else putItem(cursor, 1, pf.fld, chosen, shownAs(pf.fld, chosen));
    cursor += 1;
  }
  // Excel leaves a blank line between the filters and the body.
  if (pageRows) cursor += 1;

  const headTop = cursor;
  const bodyTop = headTop + colHeaderRows;

  // The corner. In compact form one cell says "Row Labels"; in tabular each
  // row field names its own column on the last header row.
  if (pivot.rowFields.length === 0) {
    put(bodyTop - 1, 0, '');
  } else if (pivot.compact) {
    put(bodyTop - 1, 0, 'Row Labels');
  } else {
    pivot.rowFields.forEach((f, i) => put(bodyTop - 1, i, pivot.cacheFields[f]?.name ?? ''));
  }
  // The column field names sit above the corner where there is room for them.
  pivot.colFields.forEach((f, i) => {
    if (i < colHeaderRows - 1 || pivot.rowFields.length === 0) {
      put(headTop + i, Math.max(0, rowHeaderCols - 1), pivot.cacheFields[f]?.name ?? '');
    }
  });

  const allCols = [...leaves, ...grandCols];
  allCols.forEach((leaf, i) => {
    const c = rowHeaderCols + i;
    if (leaf.grand) {
      put(headTop, c, 'Grand Total');
      if (multiData) put(bodyTop - 1, c, dataFieldLabel(pivot, leaf.df));
      return;
    }
    keyText(pivot.colFields, leaf.colKey).forEach((v, level) => putItem(headTop + level, c, pivot.colFields[level], leaf.colKey[level], v));
    if (multiData) put(bodyTop - 1, c, dataFieldLabel(pivot, leaf.df));
    else if (!pivot.colFields.length) put(bodyTop - 1, c, dataFieldLabel(pivot, leaf.df));
  });

  rowKeys.forEach((rk, i) => {
    const r = bodyTop + i;
    if (pivot.compact) {
      // Compact form stacks every level into one column; the joined label is
      // the whole tuple. ONE put — the first cut emitted the leaf and then
      // the joined label at the same coordinate, and only survived because
      // every consumer happened to let the later write win.
      const text = keyText(pivot.rowFields, rk);
      // One level holding a date stays a number, worn as a date; else the
      // joined text, each date in it written out as a date (B99).
      if (text.length === 1 && dateFormatFor(pivot.rowFields[0], rk[0])) putItem(r, 0, pivot.rowFields[0], rk[0], text[0]);
      else put(r, 0, keyLabels(pivot.rowFields, rk).join(KEY_JOIN));
    } else {
      keyText(pivot.rowFields, rk).forEach((v, level) => putItem(r, level, pivot.rowFields[level], rk[level], v));
    }
    allCols.forEach((leaf, j) => putValue(r, rowHeaderCols + j, rk, leaf));
  });

  let height = bodyTop + rowKeys.length;
  if (pivot.colGrandTotals && pivot.rowFields.length) {
    const r = height;
    put(r, 0, 'Grand Total');
    allCols.forEach((leaf, j) => putValue(r, rowHeaderCols + j, null, leaf));
    height += 1;
  }
  const width = rowHeaderCols + allCols.length;

  // What a PivotChart plots: each row label a category, each column of values
  // (not the grand totals) a series — in absolute sheet coordinates, so the
  // chart's references point at the cells the pivot has just written.
  const top = pivot.location.top;
  const left = pivot.location.left;
  const numberOr = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : null);
  const chart = {
    catLeft: left,
    catRight: left + rowHeaderCols - 1,
    firstRow: top + bodyTop,
    lastRow: top + bodyTop + rowKeys.length - 1,
    categories: rowKeys.map((rk) => (rk.length ? keyLabels(pivot.rowFields, rk).map((v) => (v === '' || v === null || v === undefined ? '(blank)' : String(v))).join(KEY_JOIN) : 'Total')),
    series: leaves.map((leaf, j) => {
      const label = dataFieldLabel(pivot, leaf.df);
      const colText = keyLabels(pivot.colFields, leaf.colKey).map((v) => (v === '' || v === null || v === undefined ? '(blank)' : String(v))).join(KEY_JOIN);
      return {
        col: left + rowHeaderCols + j,
        nameRow: top + bodyTop - 1,
        name: colText ? (multiData ? colText + KEY_JOIN + label : colText) : label,
        values: rowKeys.map((rk) => numberOr(shown(rk, leaf.colKey, leaf.df))),
      };
    }),
  };

  return {
    cells,
    formats,
    height,
    width,
    chart,
    // The three offsets the stored `location` carries, as THIS layout put
    // them — so a caller updating the definition states what it actually
    // wrote rather than preserving numbers that no longer describe the grid.
    firstHeaderRow: headTop,
    firstDataRow: bodyTop,
    firstDataCol: rowHeaderCols,
    area: {
      sheet: pivot.sheet,
      top: pivot.location.top,
      left: pivot.location.left,
      bottom: pivot.location.top + height - 1,
      right: pivot.location.left + width - 1,
    },
  };
}

/**
 * Point a pivot's stored `location` at a new rectangle, and mark its cache to
 * be rebuilt by whatever opens the file next. See the note at the top: we do
 * not rewrite the records ourselves.
 */
export function updatePivotLocation(wb, pivot, area, { headerRows, dataRow, dataCol }) {
  const xml = wb.pkg.text(pivot.part);
  // The Filters area's lines, and the blank under them, sit above the
  // location Excel stores, which says how many with rowPageCount.
  const pages = (pivot.pageFields ?? []).length;
  const above = pages ? pages + 1 : 0;
  const body = { ...area, top: area.top + above };
  const next = xml.replace(/<location\b([^>]*?)\/>/, (whole, a) => {
    let out = a
      .replace(/\s+ref="[^"]*"/, '')
      .replace(/\s+firstHeaderRow="[^"]*"/, '')
      .replace(/\s+firstDataRow="[^"]*"/, '')
      .replace(/\s+firstDataCol="[^"]*"/, '')
      .replace(/\s+rowPageCount="[^"]*"/, '')
      .replace(/\s+colPageCount="[^"]*"/, '');
    out += ' ref="' + esc(areaRef(body)) + '"'
      + ' firstHeaderRow="' + (headerRows - above) + '"'
      + ' firstDataRow="' + (dataRow - above) + '"'
      + ' firstDataCol="' + dataCol + '"'
      + (pages ? ' rowPageCount="' + pages + '" colPageCount="1"' : '');
    return '<location' + out + '/>';
  });
  if (next !== xml) wb.pkg.write_(pivot.part, next);

  if (pivot.cachePart && wb.pkg.has(pivot.cachePart)) {
    const cache = wb.pkg.text(pivot.cachePart);
    if (!/\brefreshOnLoad="1"/.test(cache)) {
      const marked = cache.replace(/<pivotCacheDefinition\b([^>]*?)>/, (whole, a) =>
        '<pivotCacheDefinition' + a.replace(/\s+refreshOnLoad="[^"]*"/, '') + ' refreshOnLoad="1">');
      if (marked !== cache) wb.pkg.write_(pivot.cachePart, marked);
    }
  }
  return wb;
}

// ---- item filters: what a slicer on a pivot writes -------------------------

/** One value's identity as a pivot groups it: text case-blind, blanks one item. */
export const pivotKey = (v) => keyOf([v === null || v === undefined ? '' : v]);

/** A value as a slicer button or a filter list shows it. */
export function itemLabel(v) {
  if (v === '' || v === null || v === undefined) return '(blank)';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

/**
 * The distinct values of one of the pivot's source columns, in source order —
 * the order a cache numbers a field's items in — read LIVE.
 */
export function sourceValues(pivot, readCell, fld) {
  const src = pivot.source;
  const seen = new Map();
  for (let r = src.top + 1; r <= src.bottom; r++) {
    let empty = true;
    for (let c = src.left; c <= src.right && empty; c++) {
      const v = readCell(src.sheet, r, c);
      if (!(v === '' || v === null || v === undefined)) empty = false;
    }
    if (empty) continue;
    const v = readCell(src.sheet, r, src.left + fld);
    const value = v === null || v === undefined ? '' : v;
    const k = keyOf([value]);
    if (!seen.has(k)) seen.set(k, value);
  }
  return [...seen.values()];
}

/** The type flags a `<sharedItems>` carries for a list of values, checked by Excel on open. */
function sharedFlags(values) {
  const blank = values.some((v) => v === '' || v === null || v === undefined);
  const real = values.filter((v) => !(v === '' || v === null || v === undefined));
  const nums = real.filter((v) => typeof v === 'number');
  const text = real.length - nums.length;
  let a = '';
  const range = nums.length
    ? (nums.every(Number.isInteger) ? ' containsInteger="1"' : '') + ' minValue="' + Math.min(...nums) + '" maxValue="' + Math.max(...nums) + '"'
    : '';
  if (nums.length && !text) {
    a = (blank ? ' containsString="0" containsBlank="1"' : ' containsSemiMixedTypes="0" containsString="0"') + ' containsNumber="1"' + range;
  } else if (nums.length) {
    a = (blank ? ' containsBlank="1"' : '') + ' containsMixedTypes="1" containsNumber="1"' + range;
  } else if (blank) {
    a = ' containsBlank="1"';
  }
  return a;
}

/** `<sharedItems>` for a list of values, flags and items. */
function sharedItemsXml(values) {
  return '<sharedItems' + sharedFlags(values) + ' count="' + values.length + '">' + values.map(itemXml).join('') + '</sharedItems>';
}

/** One record child (`<n v="3"/>`, `<s v="North"/>`, `<m/>`…) as the value it holds. */
function recordValue(tag, attrsText) {
  const a = attrsOf(attrsText);
  if (tag === 'm') return '';
  if (tag === 'n') return Number(a.v);
  if (tag === 'b') return a.v === '1' || a.v === 'true';
  return unesc(a.v ?? '');
}

/** The `i`th `<cacheField>` of a cache definition, located. */
function cacheFieldAt(cacheXml, fld) {
  const re = /<cacheField\b[^>]*?(?:\/>|>[\s\S]*?<\/cacheField>)/g;
  let m;
  let i = 0;
  while ((m = re.exec(cacheXml))) {
    if (i === fld) return { start: m.index, end: m.index + m[0].length, xml: m[0] };
    i += 1;
  }
  return null;
}

/** The `i`th `<pivotField>` of a table definition, located. */
function pivotFieldAt(xml, fld) {
  const block = /<pivotFields\b[^>]*>/.exec(xml);
  if (!block) return null;
  const re = /<pivotField\b[^>]*?(?:\/>|>[\s\S]*?<\/pivotField>)/g;
  re.lastIndex = block.index;
  let m;
  let i = 0;
  while ((m = re.exec(xml))) {
    if (i === fld) return { start: m.index, end: m.index + m[0].length, xml: m[0] };
    i += 1;
  }
  return null;
}

/**
 * Make sure the cache keeps shared items for a field, holding every value the
 * source has now — the list a hidden item and a slicer's `<i x>` index. A
 * field kept as literal values is turned into shared items and its records
 * into indices; a field that has them gains any value added since, at the
 * end, so no index already written moves. Returns the item list.
 */
export function ensureSharedItems(wb, pivot, fld, live) {
  let cacheXml = wb.pkg.text(pivot.cachePart);
  const field = cacheFieldAt(cacheXml, fld);
  if (!field) throw new Error('the pivot cache has no field ' + fld);
  const had = pivot.cacheFields[fld]?.items;
  const items = had ? [...had] : [];
  const indexOf = (v) => {
    const k = keyOf([v === null || v === undefined ? '' : v]);
    return items.findIndex((x) => keyOf([x]) === k);
  };
  let converted = false;
  if (!had) {
    // The records carry this field's values literally: read them in order,
    // number them, and write each record's cell back as an index.
    const recRel = wb.pkg.rels(pivot.cachePart).find((r) => String(r.Type).endsWith('/pivotCacheRecords'));
    const recPart = recRel ? OoxmlPackage.resolveTarget(pivot.cachePart, recRel.Target) : null;
    if (recPart && wb.pkg.has(recPart)) {
      const recXml = wb.pkg.text(recPart);
      const next = recXml.replace(/<r>([\s\S]*?)<\/r>/g, (whole, inner) => {
        let i = 0;
        const out = inner.replace(/<(x|n|s|b|e|m|d)\b([^>]*?)(?:\/>|>[\s\S]*?<\/\1>)/g, (child, tag, attrsText) => {
          const at = i;
          i += 1;
          if (at !== fld || tag === 'x') return child;
          const v = recordValue(tag, attrsText);
          let n = indexOf(v);
          if (n < 0) { items.push(v); n = items.length - 1; }
          return '<x v="' + n + '"/>';
        });
        return '<r>' + out + '</r>';
      });
      if (next !== recXml) wb.pkg.write_(recPart, next);
    }
    converted = true;
  }
  const before = items.length;
  for (const v of live) if (indexOf(v) < 0) items.push(v === null || v === undefined ? '' : v);
  if (converted || items.length !== before) {
    cacheXml = wb.pkg.text(pivot.cachePart);
    const at = cacheFieldAt(cacheXml, fld);
    const shared = sharedItemsXml(items);
    let fieldXml = at.xml;
    if (/<sharedItems\b[^>]*?(?:\/>|>[\s\S]*?<\/sharedItems>)/.test(fieldXml)) {
      fieldXml = fieldXml.replace(/<sharedItems\b[^>]*?(?:\/>|>[\s\S]*?<\/sharedItems>)/, () => shared);
    } else if (/\/>$/.test(fieldXml)) {
      fieldXml = fieldXml.replace(/\s*\/>$/, () => '>' + shared + '</cacheField>');
    } else {
      fieldXml = fieldXml.replace(/^(<cacheField\b[^>]*>)/, (m) => m + shared);
    }
    wb.pkg.write_(pivot.cachePart, cacheXml.slice(0, at.start) + fieldXml + cacheXml.slice(at.end));
    if (pivot.cacheFields[fld]) pivot.cacheFields[fld].items = items;
  }
  return items;
}

/**
 * Show only some of a field's items in a pivot — the rest hidden, `h="1"` on
 * the field's items, the way a slicer or a label filter leaves them. `selected`
 * lists the values to keep (compared as the pivot compares them); null shows
 * every item. The field need not be on an axis: a slicer filters a pivot by a
 * field it does not show, and Excel writes that the same way.
 */
export function setPivotItemsShown(wb, pivot, fld, selected, readCell) {
  const live = sourceValues(pivot, readCell, fld);
  const items = ensureSharedItems(wb, pivot, fld, live);
  const keep = selected === null || selected === undefined ? null : new Set(selected.map((v) => keyOf([v === null || v === undefined ? '' : v])));
  if (keep && !keep.size) throw new Error('a filter must leave at least one item showing');
  const hiddenOf = (x) => Boolean(keep) && !keep.has(keyOf([items[x]]));

  const xml = wb.pkg.text(pivot.part);
  const at = pivotFieldAt(xml, fld);
  if (!at) throw new Error('the pivot table has no field ' + fld);
  const head = /^<pivotField\b[^>]*?(?=\/?>)/.exec(at.xml)[0];
  const itemsBlock = /<items\b[^>]*>([\s\S]*?)<\/items>/.exec(at.xml);
  const listed = [];
  const totals = [];
  if (itemsBlock) {
    for (const m of itemsBlock[1].matchAll(/<item\b([^>]*?)\/?>/g)) {
      const a = attrsOf(m[1]);
      if (a.t !== undefined || a.x === undefined) totals.push(m[0]);
      else listed.push({ x: Number(a.x), attrs: m[1] });
    }
  }
  const onAxis = /\baxis="/.test(head);
  if (!itemsBlock && onAxis) totals.push('<item t="default"/>');
  const seen = new Set(listed.map((l) => l.x));
  for (let x = 0; x < items.length; x++) if (!seen.has(x)) listed.push({ x, attrs: ' x="' + x + '"' });
  const itemXmls = listed.map((l) => {
    const rest = l.attrs.replace(/\s+h="[^"]*"/, '').replace(/\s*\/$/, '');
    return '<item' + rest + (hiddenOf(l.x) ? ' h="1"' : '') + '/>';
  }).concat(totals);
  const body = at.xml.replace(/^<pivotField\b[^>]*?\/?>/, '').replace(/<\/pivotField>$/, '').replace(/<items\b[^>]*>[\s\S]*?<\/items>/, '');
  const next = head + '><items count="' + itemXmls.length + '">' + itemXmls.join('') + '</items>' + body + '</pivotField>';
  wb.pkg.write_(pivot.part, xml.slice(0, at.start) + next + xml.slice(at.end));

  pivot.hidden = pivot.hidden ?? new Map();
  const hiddenSet = new Set();
  for (let x = 0; x < items.length; x++) if (hiddenOf(x)) hiddenSet.add(x);
  if (hiddenSet.size) pivot.hidden.set(fld, hiddenSet);
  else pivot.hidden.delete(fld);
  return { items, hidden: hiddenSet };
}

// ---- PivotCharts -------------------------------------------------------------

/** The chart kinds a PivotChart can be — every kind but scatter, as in Excel. */
export const PIVOT_CHART_KINDS = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];

const quoteSheet = (s) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(s) ? s : "'" + String(s).replace(/'/g, "''") + "'");

/**
 * The name a chart's `c:pivotSource` gives its pivot: `[Book.xlsx]Sheet!Name`
 * as Excel writes it. The file name is what Excel wrote when it made the
 * chart; it matches the pivot by sheet and name, whatever the file is called.
 */
export function pivotSourceName(fileName, pivot) {
  return '[' + String(fileName || 'Book1.xlsx').replace(/[[\]]/g, '') + ']' + quoteSheet(pivot.sheet) + '!' + pivot.name;
}

/** `[Book.xlsx]'Sales 2026'!PivotTable1` -> { sheet, name }, or null. */
export function parsePivotSource(text) {
  const t = unesc(String(text ?? '')).replace(/^\[[^\]]*\]/, '');
  const bang = t.lastIndexOf('!');
  if (bang < 0) return null;
  return { sheet: t.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'"), name: t.slice(bang + 1) };
}

/**
 * A PivotChart's part, as Excel writes one: `c:pivotSource` naming the pivot
 * and `c:pivotFmts` beside the plot, and ordinary series whose references
 * point into the pivot's rectangle with caches holding its current values —
 * so Excel re-plots it from the pivot, and every other reader, this one
 * included, draws the numbers it was given.
 */
export function pivotChartXml({ sourceName, kind = 'column', title = '', sheet, chart }) {
  const q = quoteSheet(sheet);
  const cell = (row, col) => {
    const m = /^([A-Z]+)(\d+)$/.exec(makeRef(row, col));
    return '$' + m[1] + '$' + m[2];
  };
  const range = (r1, c1, r2, c2) => q + '!' + cell(r1, c1) + (r1 === r2 && c1 === c2 ? '' : ':' + cell(r2, c2));
  const rows = chart.lastRow >= chart.firstRow;
  const xml = chartPartXml({
    kind: PIVOT_CHART_KINDS.includes(kind) ? kind : 'column',
    title: String(title ?? '').trim() || undefined,
    categories: {
      ref: rows ? range(chart.firstRow, chart.catLeft, chart.lastRow, chart.catRight) : null,
      values: chart.categories,
    },
    series: chart.series.map((s) => ({
      name: s.name,
      nameRef: range(s.nameRow, s.col, s.nameRow, s.col),
      ref: rows ? range(chart.firstRow, s.col, chart.lastRow, s.col) : null,
      values: s.values,
    })),
  });
  return xml
    .replace('<c:chart>', () => '<c:pivotSource><c:name>' + esc(sourceName) + '</c:name><c:fmtId val="0"/></c:pivotSource><c:chart>')
    .replace('<c:plotArea>', '<c:pivotFmts><c:pivotFmt><c:idx val="0"/></c:pivotFmt></c:pivotFmts><c:plotArea>')
    .replace('<c:plotVisOnly val="1"/>', (m) => (chart.series.length > 1 || kind === 'pie' || kind === 'doughnut' ? '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>' : '') + m);
}

/** What a chart part says about its pivot: the source's name, its kind and its title. */
export function readPivotChart(chartXml) {
  const src = /<c:pivotSource>\s*<c:name>([\s\S]*?)<\/c:name>/.exec(String(chartXml ?? ''));
  if (!src) return null;
  const kind = /<c:barChart>[\s\S]*?<c:barDir val="bar"/.test(chartXml) ? 'bar'
    : /<c:barChart\b|<c:bar3DChart\b/.test(chartXml) ? 'column'
      : /<c:lineChart\b|<c:line3DChart\b/.test(chartXml) ? 'line'
        : /<c:areaChart\b|<c:area3DChart\b/.test(chartXml) ? 'area'
          : /<c:doughnutChart\b/.test(chartXml) ? 'doughnut'
            : /<c:pieChart\b|<c:pie3DChart\b/.test(chartXml) ? 'pie' : 'column';
  const t = /<c:title>([\s\S]*?)<\/c:title>/.exec(chartXml);
  const title = t ? [...t[1].matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((m) => unesc(m[1])).join('') : '';
  return { source: unesc(src[1]), ...parsePivotSource(src[1]), kind, title };
}

// ---- creation --------------------------------------------------------------

const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const CT = {
  cacheDefinition: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
  cacheRecords: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml',
  table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
};

/**
 * Add a relationship to a part, creating its `.rels` when there is none.
 * Returns the id it was given, because the caller usually has to reference it.
 */
// Both delegates: the one implementation lives on OoxmlPackage now, shared
// with the drawing and chart inserters. The wrappers keep this module's call
// sites unchanged.
function addRelationship(pkg, fromPart, type, target) {
  return pkg.addRelationshipTo(fromPart, type, target);
}

function nextPartNumber(pkg, dir, prefix) {
  return pkg.nextPartNumber(dir, prefix);
}

/** A cache item element for one distinct source value. */
function itemXml(v) {
  if (v === '' || v === null || v === undefined) return '<m/>';
  if (typeof v === 'number') return '<n v="' + v + '"/>';
  if (typeof v === 'boolean') return '<b v="' + (v ? 1 : 0) + '"/>';
  if (isError(v)) return '<e v="' + esc(v.type) + '"/>';
  return '<s v="' + esc(String(v)) + '"/>';
}

/**
 * Create a pivot table over a source range.
 *
 * Unlike a refresh — where rebuilding the cache would mean renumbering
 * somebody else's shared items — creation AUTHORS both halves, so the cache
 * is written honestly here: shared items for the fields on an axis, literal
 * values for the rest, and records that index them. `refreshOnLoad` still
 * rides along, so Excel re-derives everything from the source on open and
 * any disagreement resolves in the source's favour rather than ours.
 *
 * @param {object} wb Workbook
 * @param {object} spec
 * @param {string} spec.name
 * @param {{sheet: string, top: number, left: number, bottom: number, right: number}} spec.source
 * @param {{sheet: string, row: number, col: number}} spec.target
 * @param {string[]} spec.rowFields column names from the source's header row
 * @param {string[]} spec.colFields
 * @param {Array<{field: string, subtotal?: string}>} spec.dataFields
 * @param {(sheet: string, row: number, col: number) => any} spec.readCell
 * @returns {object} the pivot descriptor, ready for `computePivot`
 */
export function planPivot(wb, spec) {
  const { source, readCell } = spec;
  const name = String(spec.name ?? '').trim();
  if (!/^[^\\/?*[\]:]{1,255}$/.test(name)) throw new Error('a pivot table needs a name');
  if (!wb.sheetNames().includes(source.sheet)) throw new Error('no sheet "' + source.sheet + '"');
  if (source.bottom <= source.top) throw new Error('the source needs a header row and at least one row of data');

  const headers = [];
  for (let c = source.left; c <= source.right; c++) {
    const v = readCell(source.sheet, source.top, c);
    const text = v === '' || v === null || v === undefined ? '' : String(v);
    if (!text) throw new Error('every source column needs a heading — ' + makeRef(source.top, c) + ' is empty');
    if (headers.includes(text)) throw new Error('two source columns are both called "' + text + '"');
    headers.push(text);
  }
  const indexOfField = (label) => {
    const i = headers.findIndex((h) => h.toLowerCase() === String(label ?? '').toLowerCase());
    if (i < 0) throw new Error('no source column called "' + label + '"');
    return i;
  };

  const rowFields = (spec.rowFields ?? []).map(indexOfField);
  const colFields = (spec.colFields ?? []).map(indexOfField);
  const dataFields = (spec.dataFields ?? []).map((d) => {
    const subtotal = d.subtotal ?? 'sum';
    if (!SUBTOTALS.has(subtotal)) throw new Error('"' + subtotal + '" is not a way to summarise');
    return { fld: indexOfField(d.field), subtotal, name: d.name ?? null };
  });
  if (!dataFields.length) throw new Error('a pivot needs at least one value to summarise');
  const overlap = rowFields.filter((f) => colFields.includes(f));
  if (overlap.length) throw new Error('"' + headers[overlap[0]] + '" cannot be on both axes');

  // The source rows, once — they seed both the cache and the first render.
  const rows = [];
  for (let r = source.top + 1; r <= source.bottom; r++) {
    const line = [];
    for (let c = source.left; c <= source.right; c++) line.push(readCell(source.sheet, r, c));
    rows.push(line);
  }
  return { name, headers, rowFields, colFields, dataFields, rows };
}

/**
 * Write the parts a planned pivot needs.
 *
 * Validation lives in `planPivot` so a caller can refuse BEFORE it records an
 * undo step — the house rule that a refused edit leaves no history behind.
 * By the time this runs, nothing is left to reject.
 */
export function createPivot(wb, spec, plan = planPivot(wb, spec)) {
  const { source, target } = spec;
  const { name, headers, rowFields, colFields, dataFields, rows } = plan;

  // Axis fields get shared items; a value field keeps its literals, which is
  // how Excel writes a cache and keeps the records small.
  const axisFields = new Set([...rowFields, ...colFields]);
  const shared = headers.map((_, f) => {
    if (!axisFields.has(f)) return null;
    const seen = new Map();
    for (const line of rows) {
      const v = line[f] ?? '';
      const k = keyOf([v]);
      if (!seen.has(k)) seen.set(k, v);
    }
    return [...seen.values()];
  });

  const num = nextPartNumber(wb.pkg, 'xl/pivotTables/', 'pivotTable');
  const cacheNum = nextPartNumber(wb.pkg, 'xl/pivotCache/', 'pivotCacheDefinition');
  const tablePart = 'xl/pivotTables/pivotTable' + num + '.xml';
  const cachePart = 'xl/pivotCache/pivotCacheDefinition' + cacheNum + '.xml';
  const recordsPart = 'xl/pivotCache/pivotCacheRecords' + cacheNum + '.xml';

  // A cacheId unique in the workbook, so two pivots never collide.
  const wbXml = wb.pkg.text(wb.mainPart);
  const usedIds = [...wbXml.matchAll(/<pivotCache\b[^>]*\bcacheId="(\d+)"/g)].map((m) => Number(m[1]));
  const cacheId = (usedIds.length ? Math.max(...usedIds) : 0) + 1;

  // ---- the records ------------------------------------------------------
  const recordsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<pivotCacheRecords xmlns="' + SHEET_NS + '" count="' + rows.length + '">'
    + rows.map((line) => '<r>' + headers.map((_, f) => {
      const v = line[f] ?? '';
      if (!shared[f]) return itemXml(v);
      const at = shared[f].findIndex((x) => keyOf([x]) === keyOf([v]));
      return '<x v="' + (at < 0 ? 0 : at) + '"/>';
    }).join('') + '</r>').join('')
    + '</pivotCacheRecords>';
  wb.pkg.addPart(recordsPart, recordsXml, CT.cacheRecords);

  // ---- the cache definition ---------------------------------------------
  const cacheFieldsXml = headers.map((h, f) => {
    const items = shared[f];
    const body = items
      ? sharedItemsXml(items)
      : '<sharedItems' + sharedFlags(rows.map((line) => line[f])) + '/>';
    return '<cacheField name="' + esc(h) + '" numFmtId="0">' + body + '</cacheField>';
  }).join('');
  wb.pkg.addPart(cachePart,
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<pivotCacheDefinition xmlns="' + SHEET_NS + '" xmlns:r="' + OFFICE_REL.slice(0, -1) + '"'
    + ' refreshOnLoad="1" refreshedVersion="6" minRefreshableVersion="3" createdVersion="6"'
    + ' recordCount="' + rows.length + '">'
    + '<cacheSource type="worksheet"><worksheetSource ref="' + esc(areaRef(source)) + '" sheet="' + esc(source.sheet) + '"/></cacheSource>'
    + '<cacheFields count="' + headers.length + '">' + cacheFieldsXml + '</cacheFields>'
    + '</pivotCacheDefinition>',
    CT.cacheDefinition);
  // The records hang off the cache definition's own relationship, and the
  // r:id must name it — a cache pointing at nothing is a file Excel refuses.
  const recordsRelId = addRelationship(wb.pkg, cachePart, OFFICE_REL + 'pivotCacheRecords',
    'pivotCacheRecords' + cacheNum + '.xml');
  wb.pkg.write_(cachePart, wb.pkg.text(cachePart)
    .replace('<pivotCacheDefinition ', () => '<pivotCacheDefinition r:id="' + recordsRelId + '" '));

  // ---- the pivot table definition ---------------------------------------
  const axisAttr = (f) => (rowFields.includes(f) ? ' axis="axisRow"'
    : colFields.includes(f) ? ' axis="axisCol"' : '');
  const pivotFieldsXml = headers.map((_, f) => {
    const isData = dataFields.some((d) => d.fld === f);
    const items = shared[f];
    const body = items
      ? '<items count="' + (items.length + 1) + '">'
        + items.map((_v, i) => '<item x="' + i + '"/>').join('')
        + '<item t="default"/></items>'
      : '';
    const attrsText = axisAttr(f) + (isData ? ' dataField="1"' : '') + ' showAll="0"';
    return body
      ? '<pivotField' + attrsText + '>' + body + '</pivotField>'
      : '<pivotField' + attrsText + '/>';
  }).join('');

  // Item lists for each axis: every member, then the grand total line.
  const axisItems = (fields, tag) => {
    if (!fields.length) return '<' + tag + ' count="1"><i/></' + tag + '>';
    const count = shared[fields[0]]?.length ?? 0;
    const lines = [];
    for (let i = 0; i < count; i++) lines.push('<i>' + (i === 0 ? '<x/>' : '<x v="' + i + '"/>') + '</i>');
    lines.push('<i t="grand"><x/></i>');
    return '<' + tag + ' count="' + lines.length + '">' + lines.join('') + '</' + tag + '>';
  };

  const dataFieldsXml = '<dataFields count="' + dataFields.length + '">'
    + dataFields.map((d) => '<dataField name="' + esc(d.name ?? defaultDataName(headers[d.fld], d.subtotal))
      + '" fld="' + d.fld + '"'
      + (d.subtotal === 'sum' ? '' : ' subtotal="' + d.subtotal + '"')
      + ' baseField="0" baseItem="0"/>').join('')
    + '</dataFields>';

  wb.pkg.addPart(tablePart,
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<pivotTableDefinition xmlns="' + SHEET_NS + '" name="' + esc(name) + '" cacheId="' + cacheId + '"'
    + ' applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0"'
    + ' applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values"'
    + ' updatedVersion="6" minRefreshableVersion="3" createdVersion="6"'
    + ' useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0"'
    + ' outline="0" outlineData="0" multipleFieldFilters="0">'
    + '<location ref="' + esc(makeRef(target.row, target.col)) + ':' + esc(makeRef(target.row, target.col)) + '"'
    + ' firstHeaderRow="0" firstDataRow="1" firstDataCol="' + Math.max(1, rowFields.length) + '"/>'
    + '<pivotFields count="' + headers.length + '">' + pivotFieldsXml + '</pivotFields>'
    + (rowFields.length ? '<rowFields count="' + rowFields.length + '">'
      + rowFields.map((f) => '<field x="' + f + '"/>').join('') + '</rowFields>' : '')
    + axisItems(rowFields, 'rowItems')
    + (colFields.length ? '<colFields count="' + colFields.length + '">'
      + colFields.map((f) => '<field x="' + f + '"/>').join('') + '</colFields>' : '')
    + axisItems(colFields, 'colItems')
    + dataFieldsXml
    + '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1"'
    + ' showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
    + '</pivotTableDefinition>',
    CT.table);

  addRelationship(wb.pkg, tablePart, OFFICE_REL + 'pivotCacheDefinition',
    '../pivotCache/pivotCacheDefinition' + cacheNum + '.xml');
  const targetPart = wb.partNameFor(target.sheet);
  addRelationship(wb.pkg, targetPart, OFFICE_REL + 'pivotTable',
    '../pivotTables/pivotTable' + num + '.xml');

  // The workbook lists its caches, and points at each definition. Schema
  // order puts `pivotCaches` late, so it goes at the end of the element
  // rather than beside `sheets`.
  const wbRelId = addRelationship(wb.pkg, wb.mainPart, OFFICE_REL + 'pivotCacheDefinition',
    'pivotCache/pivotCacheDefinition' + cacheNum + '.xml');
  const cacheEntry = '<pivotCache cacheId="' + cacheId + '" r:id="' + wbRelId + '"/>';
  let nextWbXml = wb.pkg.text(wb.mainPart);
  if (/<pivotCaches>/.test(nextWbXml)) {
    nextWbXml = nextWbXml.replace('</pivotCaches>', () => cacheEntry + '</pivotCaches>');
  } else {
    // Before the extension list when there is one: extLst is always last.
    const tail = /<(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b|<\/workbook>/.exec(nextWbXml);
    nextWbXml = nextWbXml.slice(0, tail.index) + '<pivotCaches>' + cacheEntry + '</pivotCaches>' + nextWbXml.slice(tail.index);
  }
  // A workbook built without one has no r: namespace declared, and an
  // undeclared prefix is a corrupt package rather than a cosmetic problem.
  if (!/xmlns:r=/.test(nextWbXml)) {
    nextWbXml = nextWbXml.replace('<workbook ', () => '<workbook xmlns:r="' + OFFICE_REL.slice(0, -1) + '" ');
  }
  wb.pkg.write_(wb.mainPart, nextWbXml);

  return readPivotPart(wb, target.sheet, tablePart);
}

/**
 * PivotTable Fields: the fields on the rows, the columns and the values of
 * a pivot changed (`layout` by field index: `rowFields`, `colFields`,
 * `dataFields` as `{ fld, subtotal, name? }`). The table definition is
 * written again — each field's axis and data flag, a field newly on an axis
 * given shared items in the cache and its items, the Values marker when
 * there is more than one value — and the cache asked to refresh when Excel
 * next opens the file, so Excel lays the new rows out itself. A field on an
 * axis keeps the items it hides. The caller recomputes and writes the cells.
 */
export function setPivotLayout(wb, pivot, layout, readCell) {
  const count = pivot.cacheFields.length;
  const rowFields = [...(layout.rowFields ?? [])];
  const colFields = [...(layout.colFields ?? [])];
  const dataFields = (layout.dataFields ?? []).map((d) => ({ fld: d.fld, subtotal: d.subtotal ?? 'sum', name: d.name ?? null, showAs: d.showAs }));
  for (const d of dataFields) if (d.showAs !== undefined && !SHOW_AS.includes(d.showAs)) throw new Error('"' + d.showAs + '" is not a way to show a value');
  for (const f of [...rowFields, ...colFields, ...dataFields.map((d) => d.fld)]) {
    if (!Number.isInteger(f) || f < 0 || f >= count) throw new Error('the pivot has no field ' + f);
  }
  if (!dataFields.length) throw new Error('a pivot needs at least one value to summarise');
  for (const d of dataFields) if (!SUBTOTALS.has(d.subtotal)) throw new Error('"' + d.subtotal + '" is not a way to summarise');
  const both = rowFields.find((f) => colFields.includes(f));
  if (both !== undefined) throw new Error('"' + pivot.cacheFields[both].name + '" cannot be on both axes');
  if (new Set(rowFields).size !== rowFields.length || new Set(colFields).size !== colFields.length) throw new Error('a field is on an axis once');
  // The Filters area: each field and the value it shows (none: all of them).
  // Left out, the filters the pivot has stay, less any field now on an axis.
  const pages = layout.pageFields === undefined ? null : layout.pageFields.map((p) => ({ fld: p.fld, value: p.value ?? null }));
  for (const p of pages ?? []) {
    if (!Number.isInteger(p.fld) || p.fld < 0 || p.fld >= count) throw new Error('the pivot has no field ' + p.fld);
    if (rowFields.includes(p.fld) || colFields.includes(p.fld)) throw new Error('"' + pivot.cacheFields[p.fld].name + '" cannot be a filter and on an axis');
  }
  if (pages && new Set(pages.map((p) => p.fld)).size !== pages.length) throw new Error('a field is a filter once');
  const grouped = (f) => pivot.cacheFields[f]?.group === 'months';

  // A field on an axis or a filter is counted by its items, which the cache must share.
  for (const f of [...rowFields, ...colFields, ...(pages ?? []).map((p) => p.fld)]) {
    if (!pivot.cacheFields[f].items && !grouped(f)) ensureSharedItems(wb, pivot, f, sourceValues(pivot, readCell, f));
  }
  // Each filter's choice as the item it is: a month by its number, else its place in the shared items.
  const pageXml = pages ? pages.map((p) => {
    let item = null;
    if (p.value !== null) {
      if (grouped(p.fld)) item = Number(p.value) >= 1 && Number(p.value) <= 12 ? Number(p.value) : null;
      else {
        const at = (pivot.cacheFields[p.fld].items ?? []).findIndex((x) => keyOf([x]) === keyOf([p.value]));
        item = at < 0 ? null : at;
      }
      // Counted along the field's items in the table where it lists them already.
      const order = pivot.itemOrder?.get(p.fld);
      if (item !== null && order) item = order.includes(item) ? order.indexOf(item) : null;
    }
    return '<pageField fld="' + p.fld + '"' + (item === null ? '' : ' item="' + item + '"') + ' hier="-1"/>';
  }) : null;
  const pageSet = new Set((pages ?? []).map((p) => p.fld));
  // A field's items in the table: a month field's fourteen (the two out of range and the twelve).
  const itemsXmlFor = (i) => {
    const n = grouped(i) ? 14 : (pivot.cacheFields[i].items ?? []).length;
    let out = '';
    for (let k = 0; k < n; k++) out += '<item x="' + k + '"/>';
    return '<items count="' + (n + 1) + '">' + out + '<item t="default"/></items>';
  };

  let xml = wb.pkg.text(pivot.part);
  const block = /<pivotFields\b[^>]*>([\s\S]*?)<\/pivotFields>/.exec(xml);
  const fields = block ? [...block[1].matchAll(/<pivotField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/pivotField>)/g)].map((m) => ({ attrs: m[1], body: m[2] ?? '' })) : [];
  while (fields.length < count) fields.push({ attrs: ' showAll="0"', body: '' });
  // A filter kept from before: its field still neither on an axis nor dropped.
  const keptPages = pages ? null : pivot.pageFields.filter((p) => !rowFields.includes(p.fld) && !colFields.includes(p.fld)).map((p) => p.fld);
  const isPage = (i) => (pages ? pageSet.has(i) : keptPages.includes(i));
  const fieldsXml = fields.map((f, i) => {
    let attrsText = f.attrs.replace(/\s+axis="[^"]*"/, '').replace(/\s+dataField="[^"]*"/, '');
    if (rowFields.includes(i)) attrsText = ' axis="axisRow"' + attrsText;
    else if (colFields.includes(i)) attrsText = ' axis="axisCol"' + attrsText;
    else if (isPage(i)) attrsText = ' axis="axisPage"' + attrsText;
    if (dataFields.some((d) => d.fld === i)) attrsText += ' dataField="1"';
    let body = f.body;
    const onAxis = rowFields.includes(i) || colFields.includes(i) || isPage(i);
    if (onAxis && !/<items\b/.test(body)) body = itemsXmlFor(i) + body;
    return body ? '<pivotField' + attrsText + '>' + body + '</pivotField>' : '<pivotField' + attrsText + '/>';
  }).join('');
  const pivotFieldsXml = '<pivotFields count="' + count + '">' + fieldsXml + '</pivotFields>';

  // More than one value: Excel keeps a Values field (-2) on the columns, or the rows.
  const values = dataFields.length > 1 ? [-2] : [];
  const rowList = pivot.dataOnRows ? [...rowFields, ...values] : rowFields;
  const colList = pivot.dataOnRows ? colFields : [...colFields, ...values];
  const list = (tag, items) => (items.length ? '<' + tag + ' count="' + items.length + '">' + items.map((f) => '<field x="' + f + '"/>').join('') + '</' + tag + '>' : '');
  const axisItems = (fieldsOn, tag) => {
    const first = fieldsOn.find((f) => f >= 0);
    const lines = [];
    if (first !== undefined && grouped(first)) {
      for (let i = 1; i <= 12; i++) lines.push('<i><x v="' + i + '"/></i>');
    } else {
      const n = first === undefined ? 0 : (pivot.cacheFields[first].items?.length ?? 0);
      for (let i = 0; i < n; i++) lines.push('<i>' + (i === 0 ? '<x/>' : '<x v="' + i + '"/>') + '</i>');
    }
    const n = lines.length;
    lines.push(n ? '<i t="grand"><x/></i>' : '<i/>');
    return '<' + tag + ' count="' + lines.length + '">' + lines.join('') + '</' + tag + '>';
  };
  // A value field keeps the name it had for the same field and sum.
  const named = new Map(pivot.dataFields.map((d) => [d.fld + ':' + d.subtotal, d.name]));
  // And, where the layout does not say, the calculation it was shown through.
  const shownAs = new Map(pivot.dataFields.map((d) => [d.fld + ':' + d.subtotal, d]));
  const showXml = (d) => {
    const had = shownAs.get(d.fld + ':' + d.subtotal);
    const as = d.showAs ?? had?.showAs ?? 'normal';
    if (as === 'normal') return ' baseField="0" baseItem="0"';
    if (as === 'difference') {
      // From the item before, along the field it was (while that is on an
      // axis), else the first field of the rows, else of the columns.
      const kept = had?.showAs === 'difference' && (rowFields.includes(had.base) || colFields.includes(had.base)) ? had.base : null;
      return ' showDataAs="difference" baseField="' + (kept ?? rowFields[0] ?? colFields[0] ?? 0) + '" baseItem="' + PREVIOUS_ITEM + '"';
    }
    return ' showDataAs="' + as + '" baseField="0" baseItem="0" numFmtId="10"';
  };
  const dataFieldsXml = '<dataFields count="' + dataFields.length + '">'
    + dataFields.map((d) => '<dataField name="' + esc(d.name ?? named.get(d.fld + ':' + d.subtotal) ?? defaultDataName(pivot.cacheFields[d.fld].name, d.subtotal))
      + '" fld="' + d.fld + '"' + (d.subtotal === 'sum' ? '' : ' subtotal="' + d.subtotal + '"') + showXml(d) + '/>').join('')
    + '</dataFields>';
  // The filters as asked for; or, asked for none, a page filter on a field
  // now on an axis gives way to it.
  const taken = new Set([...rowFields, ...colFields]);
  const oldPages = /<pageFields\b[^>]*>([\s\S]*?)<\/pageFields>/.exec(xml);
  const pageList = pageXml ?? (oldPages ? [...oldPages[1].matchAll(/<pageField\b[^>]*?\/>/g)].map((m) => m[0]).filter((p) => !taken.has(Number(/\bfld="(-?\d+)"/.exec(p)?.[1]))) : []);
  const pageFieldsXml = pageList.length ? '<pageFields count="' + pageList.length + '">' + pageList.join('') + '</pageFields>' : '';
  xml = xml.replace(/<pageFields\b[^>]*>[\s\S]*?<\/pageFields>|<pageFields\b[^>]*\/>/, '');
  xml = xml
    .replace(/<pivotFields\b[^>]*>[\s\S]*?<\/pivotFields>/, () => pivotFieldsXml)
    .replace(/<rowFields\b[^>]*>[\s\S]*?<\/rowFields>|<rowFields\b[^>]*\/>/, '')
    .replace(/<rowItems\b[^>]*>[\s\S]*?<\/rowItems>|<rowItems\b[^>]*\/>/, '')
    .replace(/<colFields\b[^>]*>[\s\S]*?<\/colFields>|<colFields\b[^>]*\/>/, '')
    .replace(/<colItems\b[^>]*>[\s\S]*?<\/colItems>|<colItems\b[^>]*\/>/, '')
    .replace(/<dataFields\b[^>]*>[\s\S]*?<\/dataFields>/, '');
  // In the schema's order: after pivotFields, the rows, the columns, the filters, then the values.
  xml = xml.replace(pivotFieldsXml, () => pivotFieldsXml + list('rowFields', rowList) + axisItems(rowList, 'rowItems') + list('colFields', colList) + axisItems(colList, 'colItems') + pageFieldsXml + dataFieldsXml);
  wb.pkg.write_(pivot.part, xml);

  // Excel lays the rows out again from the cache when the file next opens.
  const cacheXml = wb.pkg.text(pivot.cachePart);
  const refreshed = /\brefreshOnLoad="/.test(cacheXml)
    ? cacheXml.replace(/\brefreshOnLoad="[^"]*"/, 'refreshOnLoad="1"')
    : cacheXml.replace('<pivotCacheDefinition ', () => '<pivotCacheDefinition refreshOnLoad="1" ');
  if (refreshed !== cacheXml) wb.pkg.write_(pivot.cachePart, refreshed);
  return readPivotPart(wb, pivot.sheet, pivot.part);
}

/**
 * One field's items sorted: by their labels (`by` 'label') or by a value
 * (`by` its place in Values), up (`descending` false: A to Z, smallest
 * first) or down. Written as Excel writes it: `sortType` on the field and,
 * for a value, an `autoSortScope` naming the value. The cache is asked to
 * refresh when Excel next opens the file. Returns the pivot read again.
 */
export function setPivotSort(wb, pivot, fld, { by = 'label', descending = false } = {}) {
  if (!Number.isInteger(fld) || fld < 0 || fld >= pivot.cacheFields.length) throw new Error('the pivot has no field ' + fld);
  if (by !== 'label' && !(Number.isInteger(by) && by >= 0 && by < pivot.dataFields.length)) throw new Error('the pivot has no value ' + by);
  const xml = wb.pkg.text(pivot.part);
  const at = pivotFieldAt(xml, fld);
  if (!at) throw new Error('the pivot table has no field ' + fld);
  const head = /^<pivotField\b[^>]*?(?=\/?>)/.exec(at.xml)[0].replace(/\s+sortType="[^"]*"/, '');
  let body = at.xml.replace(/^<pivotField\b[^>]*?\/?>/, '').replace(/<\/pivotField>$/, '')
    .replace(/<autoSortScope\b[\s\S]*?<\/autoSortScope>/, '');
  if (by !== 'label') {
    const scope = '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1">'
      + '<reference field="4294967294" count="1" selected="0"><x v="' + by + '"/></reference>'
      + '</references></pivotArea></autoSortScope>';
    // In the schema's order: after the field's items, before anything else.
    const items = /<items\b[^>]*?(?:\/>|>[\s\S]*?<\/items>)/.exec(body);
    body = items ? body.slice(0, items.index + items[0].length) + scope + body.slice(items.index + items[0].length) : scope + body;
  }
  const next = head + ' sortType="' + (descending ? 'descending' : 'ascending') + '"' + (body ? '>' + body + '</pivotField>' : '/>');
  wb.pkg.write_(pivot.part, xml.slice(0, at.start) + next + xml.slice(at.end));

  const cacheXml = wb.pkg.text(pivot.cachePart);
  const refreshed = /\brefreshOnLoad="/.test(cacheXml)
    ? cacheXml.replace(/\brefreshOnLoad="[^"]*"/, 'refreshOnLoad="1"')
    : cacheXml.replace('<pivotCacheDefinition ', () => '<pivotCacheDefinition refreshOnLoad="1" ');
  if (refreshed !== cacheXml) wb.pkg.write_(pivot.cachePart, refreshed);
  return readPivotPart(wb, pivot.sheet, pivot.part);
}

/**
 * A date field grouped by months in its own place, as Excel's Group does
 * (`by` 'months'), or its grouping taken away (`by` null). The cache keeps
 * the field's dates as dates, its group's range and its fourteen items (the
 * dates before, the twelve months, the dates after); the records index the
 * dates; the table lists the field's items again, and the cache is asked to
 * refresh when Excel next opens the file. Returns the pivot read again.
 */
export function groupPivotField(wb, pivot, fld, by, readCell) {
  if (by !== null && by !== 'months') throw new Error('"' + by + '" is not a grouping this editor writes');
  const field = pivot.cacheFields[fld];
  if (!field) throw new Error('the pivot has no field ' + fld);
  const values = sourceValues(pivot, readCell, fld);
  const dates = values.filter((v) => typeof v === 'number' && Number.isFinite(v));
  if (by && (!dates.length || values.some((v) => !(v === '' || (typeof v === 'number' && Number.isFinite(v)))))) {
    throw new Error('"' + field.name + '" can be grouped by months only when every value in it is a date');
  }

  // The records: this field's value in each, as its index in the new list.
  const recRel = wb.pkg.rels(pivot.cachePart).find((r) => String(r.Type).endsWith('/pivotCacheRecords'));
  const recPart = recRel ? OoxmlPackage.resolveTarget(pivot.cachePart, recRel.Target) : null;
  if (recPart && wb.pkg.has(recPart)) {
    const old = field.items;
    const recXml = wb.pkg.text(recPart);
    const next = recXml.replace(/<r>([\s\S]*?)<\/r>/g, (whole, inner) => {
      let i = 0;
      const out = inner.replace(/<(x|n|s|b|e|m|d)\b([^>]*?)(?:\/>|>[\s\S]*?<\/\1>)/g, (child, tag, attrsText) => {
        const at = i;
        i += 1;
        if (at !== fld) return child;
        let v = tag === 'x' ? (old ? old[Number(attrsOf(attrsText).v)] : undefined) : recordValue(tag, attrsText);
        // A date the old list kept as a date reads back as its text: matched by its serial.
        if (typeof v === 'string' && /^\d{4}-\d\d-\d\dT/.test(v)) v = Math.round((Date.parse(v + 'Z') - EPOCH) / DAY_MS);
        const k = values.findIndex((x) => keyOf([x]) === keyOf([v ?? '']));
        return '<x v="' + (k < 0 ? 0 : k) + '"/>';
      });
      return '<r>' + out + '</r>';
    });
    if (next !== recXml) wb.pkg.write_(recPart, next);
  }

  // The cache field: its items, and its group when it has one.
  const blank = values.some((v) => v === '');
  let shared;
  let group = '';
  if (by) {
    const lo = Math.min(...dates);
    const hi = Math.max(...dates);
    shared = '<sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0"'
      + (blank ? ' containsBlank="1"' : '') + ' minDate="' + isoOf(lo) + '" maxDate="' + isoOf(hi + 1) + '" count="' + values.length + '">'
      + values.map((v) => (v === '' ? '<m/>' : '<d v="' + isoOf(v) + '"/>')).join('') + '</sharedItems>';
    group = '<fieldGroup base="' + fld + '"><rangePr groupBy="months" startDate="' + isoOf(lo) + '" endDate="' + isoOf(hi + 1) + '"/>'
      + '<groupItems count="14"><s v="&lt;' + dayText(lo) + '"/>' + MONTHS.map((m) => '<s v="' + m + '"/>').join('')
      + '<s v="&gt;' + dayText(hi + 1) + '"/></groupItems></fieldGroup>';
  } else {
    shared = sharedItemsXml(values);
  }
  const cacheXml = wb.pkg.text(pivot.cachePart);
  const at = cacheFieldAt(cacheXml, fld);
  const head = /^<cacheField\b[^>]*?(?=\/?>)/.exec(at.xml)[0];
  const fieldXml = head + '>' + shared + group + '</cacheField>';
  let nextCache = cacheXml.slice(0, at.start) + fieldXml + cacheXml.slice(at.end);
  nextCache = /\brefreshOnLoad="/.test(nextCache)
    ? nextCache.replace(/\brefreshOnLoad="[^"]*"/, 'refreshOnLoad="1"')
    : nextCache.replace('<pivotCacheDefinition ', () => '<pivotCacheDefinition refreshOnLoad="1" ');
  wb.pkg.write_(pivot.cachePart, nextCache);

  // The table's items for the field, when it is on an axis or a filter.
  const xml = wb.pkg.text(pivot.part);
  const pf = pivotFieldAt(xml, fld);
  if (pf && /\baxis="/.test(pf.xml)) {
    const n = by ? 14 : values.length;
    let items = '';
    for (let k = 0; k < n; k++) items += '<item x="' + k + '"/>';
    const pfHead = /^<pivotField\b[^>]*?(?=\/?>)/.exec(pf.xml)[0];
    const rest = pf.xml.replace(/^<pivotField\b[^>]*?\/?>/, '').replace(/<\/pivotField>$/, '').replace(/<items\b[^>]*>[\s\S]*?<\/items>/, '');
    const nextPf = pfHead + '><items count="' + (n + 1) + '">' + items + '<item t="default"/></items>' + rest + '</pivotField>';
    // A filter that chose an item of the old list shows all again.
    const cleared = (xml.slice(0, pf.start) + nextPf + xml.slice(pf.end))
      .replace(new RegExp('<pageField fld="' + fld + '" item="\\d+"'), () => '<pageField fld="' + fld + '"');
    wb.pkg.write_(pivot.part, cleared);
  }
  return readPivotPart(wb, pivot.sheet, pivot.part);
}

/** "Sum of Qty" — the name Excel gives a value field nobody renamed. */
function defaultDataName(field, subtotal) {
  const verb = {
    sum: 'Sum', count: 'Count', countNums: 'Count', average: 'Average',
    max: 'Max', min: 'Min', product: 'Product',
    stdDev: 'StdDev', stdDevp: 'StdDevp', var: 'Var', varp: 'Varp',
  }[subtotal] ?? 'Sum';
  return verb + ' of ' + field;
}

export { parseArea, areaRef, aggregate, addRelationship };
