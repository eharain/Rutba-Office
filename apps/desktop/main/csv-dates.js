/**
 * Dates in a delimited file (B95). A bank's CSV writes 02/12/2026, and which
 * of the first two numbers is the day the file does not say. A column is
 * read as dates when it is settled: by its own fields (a 25 in the first
 * place can only be a day, in the second only a month's day), else by the
 * region, which writes its dates day first (en-GB) or month first (en-US).
 * Where neither settles it (fields that could be either, in a region that
 * writes its dates year first), or the column's fields disagree, the fields
 * stay as the file wrote them: a guess would sort the year wrongly with no
 * sign of it. Each date keeps the look the file gave it, 02/12/2026 or
 * 2.12.2026, so the sheet shows what the file said and Save writes it back so.
 */

const DATE = /^(\d{1,2})([/.-])(\d{1,2})\2(\d{4})$/;
const EPOCH = Date.UTC(1899, 11, 30);
const DAY_MS = 86400000;

/**
 * The order `locale`'s region writes a short date in: 'dmy', 'mdy' or
 * 'ymd'; null when it cannot be told. With none given, this computer's.
 */
export function dateOrderOf(locale = null) {
  try {
    const parts = new Intl.DateTimeFormat(locale || undefined, { year: 'numeric', month: '2-digit', day: '2-digit' })
      .formatToParts(new Date(Date.UTC(2026, 11, 25, 12)));
    const order = parts.filter((p) => p.type === 'day' || p.type === 'month' || p.type === 'year').map((p) => p.type[0]).join('');
    return ['dmy', 'mdy', 'ymd'].includes(order) ? order : null;
  } catch {
    return null;
  }
}

/** A date's serial, or null where there is no such day. */
function serialOf(year, month, day) {
  if (year < 1900 || month < 1 || month > 12 || day < 1) return null;
  const at = Date.UTC(year, month - 1, day);
  const d = new Date(at);
  if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) return null;
  return Math.round((at - EPOCH) / DAY_MS);
}

/** The number format that writes a date back as this field wrote it. */
function formatOf(first, sep, second, dayFirst) {
  const run = (text, letter) => (text.length === 2 ? letter + letter : letter);
  const s = sep === '.' ? '\\.' : sep;
  return dayFirst
    ? run(first, 'd') + s + run(second, 'm') + s + 'yyyy'
    : run(first, 'm') + s + run(second, 'd') + s + 'yyyy';
}

/**
 * The dates among a delimited file's fields: `at(row, col)` gives
 * `{ value, format }` for a field read as a date, else null.
 *
 * @param {string[][]} rows
 * @param {{ order?: 'dmy'|'mdy'|'ymd'|null }} [opts] the region's order; this computer's when not given
 */
export function delimitedDates(rows, { order = dateOrderOf() } = {}) {
  // A loop, not Math.max(...rows): spreading a file of some 125,000 rows or
  // more as arguments overflows the stack, and the file does not open.
  let width = 0;
  for (const r of rows) if (r.length > width) width = r.length;
  const dayFirstOf = [];
  for (let c = 0; c < width; c++) {
    let firstOver = false;
    let secondOver = false;
    let any = false;
    for (const row of rows) {
      const m = DATE.exec(String(row[c] ?? '').trim());
      if (!m) continue;
      any = true;
      if (Number(m[1]) > 12) firstOver = true;
      if (Number(m[3]) > 12) secondOver = true;
    }
    if (!any || (firstOver && secondOver)) dayFirstOf.push(null);
    else if (firstOver) dayFirstOf.push(true);
    else if (secondOver) dayFirstOf.push(false);
    else dayFirstOf.push(order === 'dmy' ? true : order === 'mdy' ? false : null);
  }
  return {
    columns: dayFirstOf.map((d) => (d === null ? null : d ? 'dmy' : 'mdy')),
    at(row, col) {
      const dayFirst = dayFirstOf[col];
      if (dayFirst === null || dayFirst === undefined) return null;
      const m = DATE.exec(String(rows[row]?.[col] ?? '').trim());
      if (!m) return null;
      const [day, month] = dayFirst ? [Number(m[1]), Number(m[3])] : [Number(m[3]), Number(m[1])];
      const value = serialOf(Number(m[4]), month, day);
      return value === null ? null : { value, format: formatOf(m[1], m[2], m[3], dayFirst) };
    },
  };
}
