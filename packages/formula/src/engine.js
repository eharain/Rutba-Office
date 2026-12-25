/**
 * The calculation engine: a sheet model plus dependency-ordered recalculation.
 *
 * Three things a spreadsheet must get right, and they are the reason this is a
 * graph rather than a loop over cells:
 *
 * 1. **Order.** If C1 is `=B1*2` and B1 is `=A1+1`, changing A1 must recalculate
 *    B1 before C1. Evaluating in row order gives the right answer only by luck,
 *    and gives the WRONG answer silently when luck runs out.
 * 2. **Cycles.** `A1 = B1`, `B1 = A1` must be reported, not hang. Excel warns and
 *    yields 0; we yield `#CIRCULAR!` on every cell in the cycle, because a
 *    silent 0 in a finance sheet is worse than a visible error.
 * 3. **Minimal work.** Editing one cell should recalculate its dependents, not
 *    the whole workbook. A 50,000-cell sheet recalculated in full on every
 *    keystroke is unusable, and that is a correctness-shaped performance
 *    problem: people work around slow sheets by turning calculation off.
 *
 * Volatile functions (TODAY, NOW) are always dirty, since nothing in the graph
 * tells us the clock moved.
 */
import { parse, dependencies, indexToCol, colToIndex } from './parser.js';
import { evaluate } from './evaluator.js';
import { needsAt, addAt, singleAsAt, formulaForFile } from './intersect.js';
import { ERR, isError, isBlank, withDate1904 } from './values.js';
import { isVolatile, FUNCTIONS } from './functions.js';

const key = (sheet, row, col) => sheet + '!' + row + ':' + col;
/** Cells past which a range is worked out once and kept for every formula reading it (the resolver's wide cache). */
const WIDE_RANGE = 4096;
/**
 * Cells past which a range a formula reads is kept whole in the dependency graph, not expanded.
 * It was WIDE_RANGE: 3,000 formulas each reading a 3,000-cell range were nine million edges and
 * fifteen seconds, and a column of SUMIFs over a few thousand rows is an ordinary workbook.
 */
const RANGE_EXPANDED = 64;
/** More formulas than this inside one wide range, and the range is a node of its own in the order (recalculate). */
const VIA_RANGE_NODE = 64;

/**
 * What a formula reads from a cell: null when nothing is there, which is not
 * the same as a formula's empty text. Clearing a cell leaves '' on a lazy
 * sheet, and that is nothing too.
 */
function readable(cell, spilled) {
  if (!cell) return spilled() ?? null;
  if (!cell.formula && cell.value === '') return null;
  return cell.value ?? null;
}

/**
 * An answer shaped to a fixed block: one row or column repeats across it, a
 * single value fills it, and a cell past the answer's edge is #N/A.
 */
function fitted(raw, { h, w }) {
  const grid = Array.isArray(raw) ? (Array.isArray(raw[0]) ? raw : [raw]) : [[raw]];
  return Array.from({ length: h }, (_, i) => Array.from({ length: w }, (__, j) => {
    const line = grid.length === 1 ? grid[0] : grid[i];
    if (!line) return ERR.NA();
    const v = line.length === 1 ? line[0] : line[j];
    return v === undefined ? ERR.NA() : v;
  }));
}

const MOST_NAMED_PASSES = 8;
const sameAnswer = (a, b) => Object.is(a, b) || (isError(a) && isError(b) && a.type === b.type);

/** Whether a formula calls INDIRECT or OFFSET, once asked. */
function readsByName(cell) {
  if (cell.readsByName === undefined) {
    const walk = (n) => {
      if (!n || typeof n !== 'object') return false;
      if (n.type === 'call' && (n.name === 'INDIRECT' || n.name === 'OFFSET')) return true;
      return ['left', 'right', 'operand', 'callee'].some((key) => walk(n[key])) || (n.args ?? []).some(walk);
    };
    cell.readsByName = walk(cell.ast);
  }
  return cell.readsByName;
}

export class Spreadsheet {
  /**
   * @param {object} [opts]
   * @param {() => Date} [opts.now] clock, injectable so tests are deterministic
   */
  constructor({ now = () => new Date(), date1904 = false } = {}) {
    /** Serials count from 1904 in this workbook. */
    this.date1904 = date1904;
    /** @type {Map<string, Map<string, object>>} sheet -> cellKey -> cell */
    this.sheets = new Map();
    /** Sheets answered by a provider rather than held here — see addLazySheet. */
    this.lazy = new Map();

    /** @type {Map<string, {sheet: string|null, start: object, end: object}>} */
    this.names = new Map();
    /** Names that belong to one sheet, keyed `SHEET\0NAME`; they hide a workbook name there. */
    this.localNames = new Map();
    /** @type {Map<string, object>} UPPER table name -> {sheet, top, left, bottom, right, headerRows, totalsRows, columns, name} */
    this.tables = new Map();
    this.now = now;
    this.dirty = new Set();
    this.volatileCells = new Set();
    /**
     * Spilled ranges, by their ANCHOR's key. A formula whose result is an
     * array writes its top-left value into its own cell and "spills" the
     * rest into empty neighbours — ghosts that display a value but hold no
     * input. A blocked spill (something real in the way) records its
     * would-be coverage with `blocked: true`, so clearing the blocker
     * re-seeds the anchor.
     * @type {Map<string, {sheet: string, top: number, left: number, h: number, w: number, values: any[][], blocked: boolean}>}
     */
    this.spills = new Map();
    /** What a file stored for a formula an edit replaced, so an undo can have it back. */
    this.heldBefore = new Map();

    /**
     * Bumped whenever a cell or a spill changes shape, and used to date the
     * `usedBounds` cache below.
     *
     * `usedBounds` walks every cell in a sheet. That is cheap on a small sheet
     * and quadratic on a large one, because the evaluator asks for it while
     * resolving whole-column references — measured on 30,000 rows, opening the
     * file spent six seconds in it, and each subsequent frame spent fifteen
     * milliseconds calling it three more times.
     */
    this.revision = 0;
    this._boundsCache = new Map();

    /**
     * Manual calculation, Excel's Calculation Options → Manual. An edit then
     * calculates only a formula typed into the cell being edited; everything
     * that depends on an edit waits in `pending` until a forced pass —
     * Calculate Now or Calculate Sheet — which is what the status bar's
     * "Calculate" says.
     */
    this.manual = false;
    /** Cell keys whose dependents have not been calculated since they changed. */
    this.pending = new Set();
  }

  /** Whether something waits for Calculate Now (only ever in manual mode). */
  get calculationPending() { return this.pending.size > 0; }

  /** Something changed the extent of the grid; the cached bounds are stale. */
  _touch() {
    this.revision += 1;
  }

  addSheet(name) {
    // Only a sheet that did not exist changes anything; `setCell` calls this on
    // every write, and invalidating on a mere lookup would defeat the cache.
    if (!this.sheets.has(name)) {
      this.sheets.set(name, new Map());
      this._touch();
    }
    return this;
  }
  sheetNames() { return [...this.sheets.keys()]; }

  /**
   * The sheets from one to another as the tabs stand, both included (given
   * either way round), for =SUM(Week1:Week4!F8); null when either is no
   * sheet. `sheetOrder`, set by whoever knows the tabs, gives their order.
   */
  sheetsBetween(first, last) {
    const order = this.sheetOrder ? this.sheetOrder() : [...new Set([...this.sheets.keys(), ...this.lazy.keys()])];
    const at = (name) => order.findIndex((s) => s.toUpperCase() === String(name).toUpperCase());
    const a = at(first);
    const b = at(last);
    if (a < 0 || b < 0) return null;
    return order.slice(Math.min(a, b), Math.max(a, b) + 1);
  }

  /**
   * A sheet whose cells live somewhere else until asked for.
   *
   * A workbook of eighteen million plain values and no formula was being
   * copied, cell by cell, into this model before its window could paint:
   * twenty seconds and two gigabytes in node, two minutes in the
   * application. A sheet like that has nothing to calculate. It is
   * registered with a PROVIDER — `cell(row, col)` answering `{ value, input }`
   * or null from the file's own part, `bounds()` answering `{ maxRow, maxCol }`
   * — and the model holds only what is written to it afterwards. An edit
   * overlays the provider; a cleared cell leaves a tombstone so the file's
   * value does not show through; formulas read through `cell()` like any
   * other, so `SUM` over the provider's cells works.
   */
  addLazySheet(name, provider) {
    this.addSheet(name);
    this.lazy.set(name, provider);
    return this;
  }

  /** A sheet's own name for what a formula wrote: sheet1 means Sheet1. */
  _sheetName(name) {
    if (this.sheets.has(name) || this.lazy.has(name)) return name;
    const wanted = String(name).toUpperCase();
    for (const known of this.sheets.keys()) if (known.toUpperCase() === wanted) return known;
    for (const known of this.lazy.keys()) if (known.toUpperCase() === wanted) return known;
    return name;
  }

  _sheet(name) {
    const s = this.sheets.get(name);
    if (!s) throw new Error('no such sheet: ' + name);
    return s;
  }

  /**
   * Set a cell. A leading `=` makes it a formula; anything else is a literal.
   * Parse errors are stored as the cell's value so the user sees the problem in
   * the cell rather than losing what they typed.
   *
   * `cached` and `block` are what the file last stored for a formula: its own
   * result, and `{ h, w, values }` for the cells an array formula fills.
   */
  setCell(sheetName, row, col, input, { cached, plain = false, fixed = null, block = null } = {}) {
    this.addSheet(sheetName);
    const cells = this._sheet(sheetName);
    const k = key(sheetName, row, col);
    const was = cells.get(k);
    if (was?.held !== undefined) this.heldBefore.set(k, { input: was.input, held: was.held, block: was.heldBlock, fixed: was.fixed, foreign: Boolean(was.foreign) });

    if (isBlank(input)) {
      // On a lazy sheet a cleared cell is a tombstone, or the file's own
      // value would show through the gap.
      if (this.lazy.has(sheetName)) cells.set(k, { sheet: sheetName, row, col, input: '', formula: null, ast: null, value: '', error: null, tombstone: true });
      else cells.delete(k);
      this.volatileCells.delete(k);
      this.spills.delete(k);
      this._touch();
      this._invalidate(sheetName, row, col);
      return this;
    }


    // A leading apostrophe makes the rest words, as in Excel: how a cell holds
    // text that starts with "=" (a tender's "=<96% of sessions ...") without
    // it becoming a formula. The apostrophe is the input's, never the value's.
    const quoted = typeof input === 'string' && input.startsWith("'");
    const isFormula = !quoted && typeof input === 'string' && input.startsWith('=');
    const cell = { sheet: sheetName, row, col, input, formula: null, ast: null, value: null, error: null };

    if (isFormula) {
      input = singleAsAt(input);
      cell.input = input;
      cell.formula = input;
      // An undo that brings the file's own words back brings what the file stored for them.
      const before = cached === undefined ? this.heldBefore.get(k) : null;
      if (before?.input === input) {
        cached = before.held;
        block = before.block ?? null;
        // A block that cannot be worked out here is the one the file gave it.
        if (block && before.foreign) fixed = before.fixed;
      }
      if (fixed) cell.fixed = fixed;
      // What the file last stored, for a formula that cannot be worked out here.
      if (cached !== undefined) {
        cell.held = cached;
        if (block) cell.heldBlock = block;
        cell.external = EXTERNAL_BOOK.test(input.replace(/"(?:[^"]|"")*"/g, '""'));
      }
      try {
        cell.ast = parse(input);
        // Stored with no array mark: shown, and worked out, with the `@` that has always been implied.
        if (plain && needsAt(cell.ast, (name) => this.nameIsSeveral(name, sheetName))) {
          input = addAt(input, (name) => this.nameIsSeveral(name, sheetName));
          cell.input = input;
          cell.formula = input;
          cell.ast = parse(input);
        }
        cell.deps = dependencies(cell.ast);
        // A call to a name no function has — a LAMBDA kept in a defined name —
        // depends on what that name's formula reads, as a name's range does.
        for (const name of calledNames(cell.ast)) if (!FUNCTIONS[name] && !FORMS.has(name)) cell.deps.push({ type: 'name', name });
        cell.volatile = hasVolatileCall(cell.ast);
      } catch (e) {
        cell.ast = null;
        cell.value = isError(e) ? e : ERR.VALUE(e.message ?? String(e));
        cell.error = cell.value;
        if (cell.held !== undefined) {
          cell.foreign = 'written in a form this program cannot read';
          cell.value = cell.held;
          cell.error = isError(cell.held) ? cell.held : null;
        }
      }
    } else {
      cell.value = quoted ? input.slice(1) : input;
    }

    cells.set(k, cell);
    if (cell.volatile) this.volatileCells.add(k);
    else this.volatileCells.delete(k);
    this.spills.delete(k);
    this._touch();
    this._invalidate(sheetName, row, col);
    // One that cannot even be read is never worked out: its stored answers show from here.
    if (cell.foreign) this._holdBlock(cell, k, this.dirty);
    return this;
  }

  setByRef(sheetName, a1, input) {
    const m = /^([A-Za-z]+)(\d+)$/.exec(a1);
    if (!m) throw new Error('bad cell reference: ' + a1);
    return this.setCell(sheetName, Number(m[2]) - 1, colToIndex(m[1]), input);
  }

  /** Stored cell record, or null. */
  cell(sheetName, row, col) {
    const own = this.sheets.get(sheetName)?.get(key(sheetName, row, col));
    if (own) return own.tombstone ? null : own;
    const provider = this.lazy.get(sheetName);
    if (!provider) return null;
    const p = provider.cell(row, col);
    return p ? { sheet: sheetName, row, col, input: p.input ?? p.value ?? '', formula: null, ast: null, value: p.value ?? '', error: null, lazy: true } : null;
  }


  /** A spilled value covering a cell that holds nothing of its own. */
  spillValueAt(sheetName, row, col) {
    for (const s of this.spills.values()) {
      if (s.blocked) continue;
      if (s.sheet === sheetName && row >= s.top && row < s.top + s.h && col >= s.left && col < s.left + s.w) {
        return s.values[row - s.top][col - s.left] ?? '';
      }
    }
    return undefined;
  }

  /** Calculated value of a cell — the number a user sees. */
  getValue(sheetName, row, col) {
    if (this.dirty.size) this.recalculate();
    const c = this.cell(sheetName, row, col);
    if (!c) return this.spillValueAt(sheetName, row, col) ?? '';
    return c.value ?? '';
  }

  getByRef(sheetName, a1) {
    const m = /^([A-Za-z]+)(\d+)$/.exec(a1);
    if (!m) throw new Error('bad cell reference: ' + a1);
    return this.getValue(sheetName, Number(m[2]) - 1, colToIndex(m[1]));
  }

  /** What the user typed, for the formula bar. */
  getInput(sheetName, row, col) {
    return this.cell(sheetName, row, col)?.input ?? '';
  }

  /** A name for the workbook, or for one sheet when `scope` is that sheet's name. */
  defineName(name, target, scope = null) {
    if (scope === null) this.names.set(name.toUpperCase(), target);
    else this.localNames.set(scope.toUpperCase() + '\u0000' + name.toUpperCase(), target);
    return this;
  }

  /** Whether a defined name can stand for more than one cell. */
  nameIsSeveral(name, sheet = null) {
    const target = this._name(name, sheet);
    if (target === null || target === undefined || typeof target !== 'object') return false;
    if (target.formula) return !['cell', 'literal', 'errorLiteral'].includes(target.formula.type);
    if (target.start && target.end) return target.start.row !== target.end.row || target.start.col !== target.end.col;
    return false;
  }

  /** How a cell's formula goes in a file: see `formulaForFile`. */
  fileShape(cell) {
    return formulaForFile(cell.formula, cell.ast, (name) => this.nameIsSeveral(name, cell.sheet));
  }

  /** Forget every defined name, of the workbook and of its sheets. */
  clearNames() { this.names.clear(); this.localNames.clear(); return this; }

  /** What a name means on a sheet: its own first, then the workbook's. `Sheet!Name` asks that sheet. */
  _name(name, sheet = null) {
    let upper = String(name).toUpperCase();
    let on = sheet === null || sheet === undefined ? null : String(sheet).toUpperCase();
    const bang = upper.lastIndexOf('!');
    if (bang >= 0) {
      on = upper.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
      upper = upper.slice(bang + 1);
    }
    return (on === null ? undefined : this.localNames.get(on + '\u0000' + upper)) ?? this.names.get(upper) ?? null;
  }

  /**
   * Register a table (a ListObject) so structured references resolve.
   * @param {string} name
   * @param {{sheet: string, top: number, left: number, bottom: number, right: number,
   *          headerRows?: number, totalsRows?: number, columns?: string[]}} def
   */
  defineTable(name, def) {
    this.tables.set(String(name).toUpperCase(), { name, headerRows: 1, totalsRows: 0, columns: [], ...def });
    return this;
  }

  /** The table containing a cell, or null — what a bare `[@Col]` asks. */
  tableAt(sheetName, row, col) {
    for (const t of this.tables.values()) {
      if (t.sheet === sheetName && row >= t.top && row <= t.bottom && col >= t.left && col <= t.right) return t;
    }
    return null;
  }

  _invalidate(sheetName, row, col) {
    // Cheap and correct: any edit dirties the graph. The recalculation pass
    // then does the ordering. Fine-grained invalidation is an optimisation for
    // when a real sheet proves it necessary, not a correctness requirement.
    this.dirty.add(key(sheetName, row, col));
  }

  // ---- resolver ----------------------------------------------------------

  usedBounds(sheetName) {
    const cached = this._boundsCache.get(sheetName);
    if (cached && cached.revision === this.revision) return cached.bounds;

    const cells = this.sheets.get(sheetName);
    let maxRow = 0;
    let maxCol = 0;
    if (cells) {
      for (const c of cells.values()) {
        if (c.row > maxRow) maxRow = c.row;
        if (c.col > maxCol) maxCol = c.col;
      }
    }
    // A spill is used space too — a whole-column SUM over it must see the
    // ghosts, and the grid must extend to them.
    for (const s of this.spills.values()) {
      if (s.blocked || s.sheet !== sheetName) continue;
      if (s.top + s.h - 1 > maxRow) maxRow = s.top + s.h - 1;
      if (s.left + s.w - 1 > maxCol) maxCol = s.left + s.w - 1;
    }

    const provided = this.lazy.get(sheetName)?.bounds?.();
    if (provided) {
      maxRow = Math.max(maxRow, provided.maxRow || 0);
      maxCol = Math.max(maxCol, provided.maxCol || 0);
    }

    const bounds = { maxRow, maxCol };
    this._boundsCache.set(sheetName, { revision: this.revision, bounds });
    return bounds;

  }

  /**
   * What the evaluator reads cells through. `{ wideCache: true }`, for one
   * recalculation pass, keeps each wide range's grid once read: twenty
   * thousand lookups into the same A:O built the same hundred thousand cells
   * twenty thousand times. `changed(sheet, row, col)` lets go of every grid
   * over a cell that pass has just worked out, and `changedAll()` of all.
   */
  resolver({ wideCache = false } = {}) {
    const self = this;
    const wide = wideCache ? new Map() : null;
    return {
      now: self.now,
      usedBounds: (sheet) => self.usedBounds(self._sheetName(sheet)),
      widestBounds() {
        let maxRow = 0;
        let maxCol = 0;
        for (const name of new Set([...self.sheets.keys(), ...self.lazy.keys()])) {
          const b = self.usedBounds(name);
          maxRow = Math.max(maxRow, b.maxRow);
          maxCol = Math.max(maxCol, b.maxCol);
        }
        return { maxRow, maxCol };
      },
      hasSheet(sheet) {
        const name = self._sheetName(sheet);
        return self.sheets.has(name) || self.lazy.has(name);
      },
      sheetsBetween: (first, last) => self.sheetsBetween(first, last),
      getCell(sheetName, row, col) {
        const sheet = self._sheetName(sheetName);
        return readable(self.cell(sheet, row, col), () => self.spillValueAt(sheet, row, col));
      },
      changed(sheet, row, col) {
        if (!wide?.size) return;
        for (const [k, w] of wide) {
          if (w.sheet === sheet && row >= w.start.row && row <= w.end.row && col >= w.start.col && col <= w.end.col) wide.delete(k);
        }
      },
      changedAll() {
        wide?.clear();
      },
      getRange(sheetName, start, end) {
        const sheet = self._sheetName(sheetName);
        const cached = wide && (end.row - start.row + 1) * (end.col - start.col + 1) > WIDE_RANGE;
        const cacheKey = cached ? sheet + '!' + start.row + ':' + start.col + ':' + end.row + ':' + end.col : null;
        if (cached && wide.has(cacheKey)) return wide.get(cacheKey).grid;
        const grid = [];
        for (let r = start.row; r <= end.row; r++) {
          const line = [];
          for (let c = start.col; c <= end.col; c++) {
            const cell = self.cell(sheet, r, c);
            line.push(readable(cell, () => self.spillValueAt(sheet, r, c)));
          }
          grid.push(line);
        }
        if (cached) wide.set(cacheKey, { sheet, start, end, grid });
        return grid;
      },
      getName(name, sheet) {
        return self._name(name, sheet);
      },
      // Whether a row is hidden, and whether a filter hid it ('filter' or
      // 'manual', null when it shows) — what SUBTOTAL leaves out. The sheet
      // view knows; on its own the engine sees every row.
      rowHidden(sheet, row) {
        return self.rowHidden ? self.rowHidden(self._sheetName(sheet), row) : null;
      },
      // Whether a cell's own formula is a SUBTOTAL, which a SUBTOTAL over
      // it leaves out. The flag is worked out once per formula text.
      isSubtotalCell(sheet, row, col) {
        const c = self.cell(self._sheetName(sheet), row, col);
        if (!c || !c.ast) return false;
        if (c._subtotalOf !== c.input) {
          c._subtotalOf = c.input;
          c._subtotal = /\b(SUBTOTAL|AGGREGATE)\s*\(/i.test(String(c.input ?? ''));
        }
        return c._subtotal;
      },
      getTable(name) {
        return self.tables.get(String(name).toUpperCase()) ?? null;
      },
      tableAt(sheet, row, col) {
        return self.tableAt(sheet, row, col);
      },
      // The live spill at an anchor, for the `A1#` operator. A blocked spill
      // has no range to give.
      spillRange(sheet, row, col) {
        const s = self.spills.get(key(self._sheetName(sheet), row, col));
        if (!s || s.blocked) return null;
        return s.values.map((line) => [...line]);
      },
    };
  }

  // ---- recalculation ------------------------------------------------------

  /** Every formula cell in the workbook, in insertion order. */
  /**
   * Rows were hidden or shown: every SUBTOTAL formula is worked out again
   * on the next pass. Answers whether there were any.
   */
  subtotalsChanged() {
    let any = false;
    for (const c of this._formulaCells()) {
      if (!/\b(SUBTOTAL|AGGREGATE)\s*\(/i.test(String(c.input ?? ''))) continue;
      this.dirty.add(key(c.sheet, c.row, c.col));
      any = true;
    }
    return any;
  }

  _formulaCells() {
    const out = [];
    for (const cells of this.sheets.values()) {
      for (const c of cells.values()) if (c.ast) out.push(c);
    }
    return out;
  }

  /**
   * Cell keys a formula cell reads. Ranges expand to their members, except
   * that with `wide` given, a range of more than WIDE_RANGE cells is pushed
   * there whole, `{ sheet, r0, r1, c0, c1 }`, and not expanded.
   */
  _dependencyKeys(cell, wide = null) {
    const out = new Set();
    const area = (sheet, r0, r1, c0, c1) => {
      if (wide && (r1 - r0 + 1) * (c1 - c0 + 1) > RANGE_EXPANDED) wide.push({ sheet, r0, r1, c0, c1 });
      else for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) out.add(key(sheet, r, c));
    };
    for (const dep of cell.deps ?? []) {
      if (dep.type === 'cell') {
        out.add(key(this._sheetName(dep.sheet ?? cell.sheet), dep.row, dep.col));
      } else if (dep.type === 'range') {
        const sheet = this._sheetName(dep.sheet ?? dep.start.sheet ?? cell.sheet);
        const bounds = this.usedBounds(sheet);
        const r0 = Math.min(dep.start.row, dep.end.row);
        const r1 = Math.min(Math.max(dep.start.row, dep.end.row), bounds.maxRow);
        const c0 = Math.min(dep.start.col, dep.end.col);
        const c1 = Math.min(Math.max(dep.start.col, dep.end.col), bounds.maxCol);
        area(sheet, r0, r1, c0, c1);
      } else if (dep.type === 'sheets') {
        // The same cells on each sheet of the run.
        for (const sheet of this.sheetsBetween(dep.first, dep.last) ?? []) {
          if (dep.ref.type === 'cell') { out.add(key(sheet, dep.ref.row, dep.ref.col)); continue; }
          const bounds = this.usedBounds(sheet);
          area(sheet,
            Math.min(dep.ref.start.row, dep.ref.end.row), Math.min(Math.max(dep.ref.start.row, dep.ref.end.row), bounds.maxRow),
            Math.min(dep.ref.start.col, dep.ref.end.col), Math.min(Math.max(dep.ref.start.col, dep.ref.end.col), bounds.maxCol));
        }
      } else if (dep.type === 'name') {
        const target = this._name(dep.name, cell.sheet);
        // A name holding a formula reads what its formula reads.
        if (target && target.formula) {
          // Names that name each other stop somewhere: the evaluator answers such a loop #NUM!.
          if ((cell.nameDepth ?? 0) > 16) continue;
          for (const k of this._dependencyKeys({ sheet: cell.sheet, row: cell.row, col: cell.col, deps: dependencies(target.formula), nameDepth: (cell.nameDepth ?? 0) + 1 }, wide)) out.add(k);
          continue;
        }
        if (target && target.start && target.end) {
          area(target.sheet ?? cell.sheet, target.start.row, target.end.row, target.start.col, target.end.col);
        }
      } else if (dep.type === 'spillref') {
        // The anchor is a real formula-to-formula edge, so the reader always
        // evaluates AFTER it; the coverage keys are the previous pass's — a
        // spill that changes shape re-runs its readers through the touched
        // ghosts of the follow-up pass, whose graph sees the new coverage.
        const sheet = this._sheetName(dep.sheet ?? cell.sheet);
        const anchorKey = key(sheet, dep.row, dep.col);
        out.add(anchorKey);
        const s = this.spills.get(anchorKey);
        if (s && !s.blocked) {
          for (let r = s.top; r < s.top + s.h; r++) {
            for (let c = s.left; c < s.left + s.w; c++) out.add(key(s.sheet, r, c));
          }
        }
      } else if (dep.type === 'structref') {
        // The same shape arithmetic the evaluator does, minus the errors —
        // an unresolvable reference simply contributes no edges. `@` is
        // resolvable HERE because the asking cell is in hand: its own row.
        const table = dep.table
          ? this.tables.get(String(dep.table).toUpperCase())
          : this.tableAt(cell.sheet, cell.row, cell.col);
        if (!table) continue;
        const headerRows = table.headerRows ?? 1;
        const totalsRows = table.totalsRows ?? 0;
        const dataTop = table.top + headerRows;
        const dataBottom = table.bottom - totalsRows;
        let top = dep.area === 'all' ? table.top
          : dep.area === 'headers' ? table.top
            : dep.area === 'totals' ? dataBottom + 1 : dataTop;
        let bottom = dep.area === 'all' ? table.bottom
          : dep.area === 'headers' ? table.top + headerRows - 1
            : dep.area === 'totals' ? table.bottom : dataBottom;
        let left = table.left;
        let right = table.right;
        if (dep.startCol) {
          const names = (table.columns ?? []).map((c) => String(c).toLowerCase());
          const a = names.indexOf(String(dep.startCol).toLowerCase());
          const b = names.indexOf(String(dep.endCol ?? dep.startCol).toLowerCase());
          if (a < 0 || b < 0) continue;
          left = table.left + Math.min(a, b);
          right = table.left + Math.max(a, b);
        }
        if (dep.thisRow) {
          if (cell.row < dataTop || cell.row > dataBottom) continue;
          top = cell.row;
          bottom = cell.row;
        }
        for (let r = top; r <= bottom; r++) {
          for (let c = left; c <= right; c++) out.add(key(table.sheet ?? cell.sheet, r, c));
        }
      }
    }
    return out;
  }

  /**
   * Recalculate every formula in dependency order.
   *
   * Kahn's algorithm over the dependency graph. Anything left with a non-zero
   * in-degree at the end is in a cycle — that is the detection, and it costs
   * nothing extra.
   *
   * @returns {{calculated: number, cycles: string[]}}
   */
  recalculate({ all = false, _depth = 0, force = false, sheet = null } = {}) {
    // Manual calculation: the edit's own formula cells are worked out — a
    // formula typed in shows its answer, as Excel's does — and everything
    // the edit reaches waits for a forced pass.
    if (this.manual && !force) return this._deferred();
    if (this.pending.size) {
      for (const k of this.pending) this.dirty.add(k);
      this.pending.clear();
    }
    const formulas = this._formulaCells();
    const byKey = new Map(formulas.map((c) => [key(c.sheet, c.row, c.col), c]));

    // Edges: dependency -> dependents.
    //
    // Built for EVERY dependency, including literal cells, because that is what
    // makes an incremental pass possible: typing a number in B2 has to reach the
    // formulas that read B2, and B2 is not a formula. In-degree, by contrast,
    // counts only formula-to-formula edges — ordering matters only among things
    // that have to be evaluated.
    //
    // A wide range is not expanded. Twenty thousand formulas each reading
    // A:O of a seven-thousand-row table is two billion edges, and a lookup
    // workbook took minutes to open before any formula was worked out. Such
    // a range keeps edges only to the formulas inside it, which are all the
    // order needs, and is kept whole for a typed value to find its readers.
    const dependents = new Map();
    const indegree = new Map();
    for (const k of byKey.keys()) indegree.set(k, 0);

    // Formula cells by sheet and column, their rows in order.
    const formulaRows = new Map();
    for (const c of formulas) {
      if (!formulaRows.has(c.sheet)) formulaRows.set(c.sheet, new Map());
      const cols = formulaRows.get(c.sheet);
      if (!cols.has(c.col)) cols.set(c.col, []);
      cols.get(c.col).push(c.row);
    }
    for (const cols of formulaRows.values()) for (const rows of cols.values()) rows.sort((a, b) => a - b);
    const formulasIn = ({ sheet, r0, r1, c0, c1 }) => {
      const out = [];
      const cols = formulaRows.get(sheet);
      if (!cols) return out;
      const inColumn = (col, rows) => {
        let lo = 0;
        let hi = rows.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (rows[mid] < r0) lo = mid + 1; else hi = mid; }
        for (let i = lo; i < rows.length && rows[i] <= r1; i++) out.push(key(sheet, rows[i], col));
      };
      // Through the range's own columns or the sheet's formula columns, whichever is fewer.
      if (c1 - c0 + 1 < cols.size) for (let col = c0; col <= c1; col++) { const rows = cols.get(col); if (rows) inColumn(col, rows); }
      else for (const [col, rows] of cols) if (col >= c0 && col <= c1) inColumn(col, rows);
      return out;
    };
    // The wide ranges read, each once, with the formulas that read it. By column, it was an entry for every
    // reader in every column: 16,000 readers of a 16,000-column range, a quarter of a billion of them.
    const wideRanges = new Map();
    // Each formula's formula dependencies, and whether it reads itself.
    const formulaDeps = new Map();
    // A wide range holding many formulas is one node between them and its readers, never worked out
    // itself: 32,000 formulas each reading the whole sheet were a billion edges, and a 23 KB file never
    // finished opening. The same order, with an edge for each formula in it and one for each reader.
    const ranges = new Map();
    const insideOf = new Map();

    for (const cell of formulas) {
      const k = key(cell.sheet, cell.row, cell.col);
      const wide = [];
      const keys = this._dependencyKeys(cell, wide);
      for (const w of wide) {
        const rk = `${w.sheet}!\u0000${w.r0}:${w.r1}:${w.c0}:${w.c1}`;
        // Looked for once for each range, not once for each reader of it.
        let inside = insideOf.get(rk);
        if (!inside) { inside = formulasIn(w); insideOf.set(rk, inside); }
        if (inside.length > VIA_RANGE_NODE) {
          if (!ranges.has(rk)) {
            ranges.set(rk, inside);
            formulaDeps.set(rk, { self: 0, formulas: inside });
            for (const f of inside) {
              if (!dependents.has(f)) dependents.set(f, new Set());
              dependents.get(f).add(rk);
            }
          }
          keys.add(rk);
        } else for (const f of inside) keys.add(f);
        let read = wideRanges.get(rk);
        if (!read) wideRanges.set(rk, (read = { sheet: w.sheet, r0: w.r0, r1: w.r1, c0: w.c0, c1: w.c1, readers: [] }));
        read.readers.push(k);
      }
      const reads = { self: 0, formulas: [] };
      formulaDeps.set(k, reads);
      for (const depKey of keys) {
        if (depKey === k) { reads.self = 1; indegree.set(k, (indegree.get(k) ?? 0) + 1); continue; } // self-reference
        if (!dependents.has(depKey)) dependents.set(depKey, new Set());
        dependents.get(depKey).add(k);
        if (byKey.has(depKey) || ranges.has(depKey)) {
          reads.formulas.push(depKey);
          indegree.set(k, (indegree.get(k) ?? 0) + 1);
        }
      }
    }

    /*
     * Only what the edit can actually have changed.
     *
     * Recalculating every formula on every keystroke is correct and was fine
     * until a real sheet turned up: four thousand formulas cost 149ms a
     * keypress, and the sheet a customer sends is bigger than the one we tested
     * with. So the scope is the transitive closure of the dirty cells over the
     * dependency edges — everything downstream of what was touched, and nothing
     * else. A cell nothing changed keeps the value it already had.
     */
    const scope = new Set();
    if (all || this.dirty.size === 0) {
      for (const k of byKey.keys()) scope.add(k);
      for (const rk of ranges.keys()) scope.add(rk);
    } else {
      // Volatile cells are dirty by definition — nothing in the graph says the
      // clock moved or what INDIRECT will read this time — so every incremental
      // pass includes them, and their dependents through the closure below.
      const seeds = new Set(this.dirty);
      for (const k of this.volatileCells) if (byKey.has(k)) seeds.add(k);
      // An edit inside a spill's coverage re-seeds its ANCHOR: a blocker
      // typed in makes it #SPILL!, a blocker cleared lets it spill again.
      for (const k of this.dirty) {
        const anchor = this._spillAnchorTouching(k);
        if (anchor && byKey.has(anchor)) seeds.add(anchor);
      }
      const stack = [...seeds];
      for (const k of seeds) if (byKey.has(k)) scope.add(k);
      // A seed reaches the formulas reading a wide range over it; past the
      // seeds every key is a formula, whose wide readers are its edges. Each
      // wide range looks for a seed inside it, not each seed through every
      // range: opening a file seeds every cell it holds.
      if (wideRanges.size) {
        const wideSheets = new Set([...wideRanges.values()].map((w) => w.sheet));
        const seedRows = new Map();
        for (const k of seeds) {
          const bang = k.lastIndexOf('!');
          const sheetName = k.slice(0, bang);
          if (!wideSheets.has(sheetName)) continue;
          const [row, col] = k.slice(bang + 1).split(':').map(Number);
          if (!seedRows.has(sheetName)) seedRows.set(sheetName, new Map());
          const cols = seedRows.get(sheetName);
          if (!cols.has(col)) cols.set(col, []);
          cols.get(col).push(row);
        }
        for (const cols of seedRows.values()) for (const rows of cols.values()) rows.sort((a, b) => a - b);
        const seedIn = (rows, w) => {
          let lo = 0;
          let hi = rows.length;
          while (lo < hi) { const mid = (lo + hi) >> 1; if (rows[mid] < w.r0) lo = mid + 1; else hi = mid; }
          return lo < rows.length && rows[lo] <= w.r1;
        };
        for (const w of wideRanges.values()) {
          const cols = seedRows.get(w.sheet);
          if (!cols) continue;
          // Through its own columns or through the seeds', whichever is fewer.
          let hit = false;
          if (w.c1 - w.c0 + 1 < cols.size) {
            for (let c = w.c0; c <= w.c1 && !hit; c++) { const rows = cols.get(c); if (rows && seedIn(rows, w)) hit = true; }
          } else {
            for (const [c, rows] of cols) if (c >= w.c0 && c <= w.c1 && seedIn(rows, w)) { hit = true; break; }
          }
          if (!hit) continue;
          for (const k of w.readers) {
            if (scope.has(k)) continue;
            scope.add(k);
            stack.push(k);
          }
        }
      }
      while (stack.length) {
        for (const d of dependents.get(stack.pop()) ?? []) {
          if (scope.has(d)) continue;
          scope.add(d);
          stack.push(d);
        }
      }
    }

    // Calculate Sheet (Shift+F9): only this sheet's formulas are worked out;
    // the rest the edits reached stay waiting for the next pass.
    if (sheet !== null) {
      const prefix = sheet + '!';
      for (const k of [...scope]) {
        if (k.startsWith(prefix)) continue;
        scope.delete(k);
        if (!ranges.has(k)) this.pending.add(k);
      }
    }
    // What the last pass worked out, its spill follow-ups with it: a writer of
    // the file stores new results for these and leaves every other cell's.
    this.lastScope = _depth ? new Set([...this.lastScope, ...scope]) : scope;

    // In-degree within the scope: a dependency outside it already holds its
    // final value, so it imposes no ordering on this pass.
    const pending = new Map();
    for (const k of scope) {
      const reads = formulaDeps.get(k);
      let n = reads.self;
      for (const depKey of reads.formulas) if (scope.has(depKey)) n += 1;
      pending.set(k, n);
    }

    const queue = [...pending.entries()].filter(([, n]) => n === 0).map(([k]) => k);
    const order = [];
    // Read by an index: shift() moved every key left for each one taken, sixteen thousand of them a quarter of a billion moves.
    for (let head = 0; head < queue.length; head++) {
      const k = queue[head];
      order.push(k);
      for (const d of dependents.get(k) ?? []) {
        if (!pending.has(d)) continue;
        pending.set(d, pending.get(d) - 1);
        if (pending.get(d) === 0) queue.push(d);
      }
    }

    const resolver = this.resolver({ wideCache: true });
    // Ghost cells whose spilled value changed this pass — they are the dirty
    // seeds of the follow-up pass, so readers of a spill catch up.
    const spillTouched = new Set();
    for (const k of order) {
      const cell = byKey.get(k);
      if (!cell) continue; // a wide range's node: only an order
      const raw = this._evaluate(cell.ast, resolver, {
        sheet: cell.sheet, row: cell.row, col: cell.col, spill: true,
      }, cell);
      const ghosts = spillTouched.size;
      this._settle(cell, k, raw, spillTouched);
      // A wide range read before this cell was worked out is read again.
      if (spillTouched.size !== ghosts || this.spills.has(k)) resolver.changedAll();
      else resolver.changed(cell.sheet, cell.row, cell.col);
    }
    this._settleNamedReads({ order, scope, byKey, dependents, formulaDeps, resolver, spillTouched });

    // Whatever never reached in-degree zero is circular. A Set, not
    // `order.includes` — that was O(n) inside a loop over n, sixteen million
    // comparisons on a four-thousand-formula sheet, and it looked innocent.
    const evaluated = new Set(order);
    const cycles = [...scope].filter((k) => !evaluated.has(k) && !ranges.has(k));
    const worked = ranges.size ? order.filter((k) => !ranges.has(k)).length : order.length;
    for (const k of cycles) {
      const cell = byKey.get(k);
      cell.value = ERR.CIRCULAR('this cell is part of a circular reference');
      cell.error = cell.value;
    }

    this.dirty.clear();

    // A spill that changed shape or values is only half-delivered: readers of
    // its ghost cells may have computed BEFORE the anchor did. One follow-up
    // pass seeded with the touched ghosts settles them; the depth guard stops
    // a pathological pair of interfering spills from ping-ponging forever.
    if (spillTouched.size && _depth < 4) {
      for (const gk of spillTouched) this.dirty.add(gk);
      const again = this.recalculate({ _depth: _depth + 1, force: true, sheet });
      return {
        calculated: worked + again.calculated,
        cycles: [...cycles.map(prettyKey), ...again.cycles],
      };
    }
    return { calculated: worked, cycles: cycles.map(prettyKey) };
  }

  /**
   * INDIRECT and OFFSET name the cell they read only when they are worked out,
   * so no edge orders them after it: they may have read a formula not yet
   * calculated. They are worked out again, and whatever reads them, until
   * nothing moves. Only cells whose answer changed pass the change on.
   */
  _settleNamedReads({ order, scope, byKey, dependents, formulaDeps, resolver, spillTouched }) {
    const named = new Set(order.filter((k) => byKey.has(k) && readsByName(byKey.get(k))));
    if (!named.size) return;
    const reached = new Set(named);
    const stack = [...named];
    while (stack.length) {
      for (const d of dependents.get(stack.pop()) ?? []) {
        if (!scope.has(d) || reached.has(d)) continue;
        reached.add(d);
        stack.push(d);
      }
    }
    const again = order.filter((k) => reached.has(k));
    let movedLast = new Set();
    for (let pass = 0; pass < MOST_NAMED_PASSES; pass++) {
      const moved = new Set();
      // Back and forth: a column of these reading downwards settles in one sweep up.
      for (const k of pass % 2 ? again : [...again].reverse()) {
        if (!named.has(k) && !formulaDeps.get(k).formulas.some((d) => moved.has(d) || movedLast.has(d))) continue;
        const cell = byKey.get(k);
        // A wide range's node moves when a formula in it moved, and passes that on to its readers.
        if (!cell) { moved.add(k); continue; }
        const before = cell.value;
        // One that reads itself reads nothing, as it did the first time, or each sweep would add it to itself.
        cell.value = null;
        resolver.changed(cell.sheet, cell.row, cell.col);
        const raw = this._evaluate(cell.ast, resolver, { sheet: cell.sheet, row: cell.row, col: cell.col, spill: true }, cell);
        const ghosts = spillTouched.size;
        this._settle(cell, k, raw, spillTouched);
        if (spillTouched.size !== ghosts || this.spills.has(k)) resolver.changedAll();
        else resolver.changed(cell.sheet, cell.row, cell.col);
        if (!sameAnswer(before, cell.value)) moved.add(k);
      }
      if (!moved.size) return;
      movedLast = moved;
    }
  }

  /**
   * The manual-mode pass: each changed cell that holds a formula is worked
   * out on its own (a new formula shows its answer), and every change waits
   * in `pending` for the forced pass that brings its dependents up to date.
   */
  _deferred() {
    const resolver = this.resolver();
    const spillTouched = new Set();
    let calculated = 0;
    for (const k of this.dirty) {
      const bang = k.lastIndexOf('!');
      const [row, col] = k.slice(bang + 1).split(':').map(Number);
      const cell = this.sheets.get(k.slice(0, bang))?.get(k);
      if (cell?.ast) {
        const raw = this._evaluate(cell.ast, resolver, { sheet: cell.sheet, row, col, spill: true }, cell);
        this._settle(cell, k, raw, spillTouched);
        calculated += 1;
      }
      this.pending.add(k);
    }
    for (const g of spillTouched) this.pending.add(g);
    this.dirty.clear();
    return { calculated, cycles: [], deferred: this.pending.size };
  }

  /** The anchor whose spill (live or blocked) covers a cell key, or null. */
  _spillAnchorTouching(cellKey) {
    const bang = cellKey.lastIndexOf('!');
    const sheet = cellKey.slice(0, bang);
    const rc = cellKey.slice(bang + 1);
    const [row, col] = rc.split(':').map(Number);
    for (const [anchorKey, s] of this.spills) {
      if (s.sheet === sheet && row >= s.top && row < s.top + s.h && col >= s.left && col < s.left + s.w) {
        return anchorKey;
      }
    }
    return null;
  }

  /** Is (row, col) covered by an UNBLOCKED spill other than `exceptKey`? */
  _spillCovering(sheetName, row, col, exceptKey) {
    for (const [anchorKey, s] of this.spills) {
      if (anchorKey === exceptKey || s.blocked) continue;
      if (s.sheet === sheetName && row >= s.top && row < s.top + s.h && col >= s.left && col < s.left + s.w) {
        return anchorKey;
      }
    }
    return null;
  }

  /** Forget a spill, marking every ghost it was painting as touched. */
  _dropSpill(anchorKey, spillTouched) {
    const prev = this.spills.get(anchorKey);
    this.spills.delete(anchorKey);
    this._touch();
    if (!prev || prev.blocked) return;
    for (let r = 0; r < prev.h; r++) {
      for (let c = 0; c < prev.w; c++) {
        if (r === 0 && c === 0) continue;
        spillTouched.add(key(prev.sheet, prev.top + r, prev.left + c));
      }
    }
  }

  /**
   * Land one formula's freshly evaluated result: a scalar into the cell, an
   * array as a SPILL — the anchor keeps the top-left value, empty neighbours
   * become ghosts, and anything real in the way makes the whole thing
   * #SPILL! rather than a silent partial overwrite.
   */
  _evaluate(ast, resolver, ctx, cell) {
    // What the evaluation met that this program does not know, for _settle: an IFERROR around it hides it from the answer.
    this._notes = {};
    return withDate1904(this.date1904, () => evaluate(ast, resolver, { ...ctx, notes: this._notes, lists: cell.heldBlock ? this._notes : null }));
  }

  /** Why a formula's stored result stands in for one it cannot work out, or null. */
  _heldReason(cell, raw) {
    if (cell.held === undefined) return null;
    if (cell.external) return 'it reads another workbook';
    if (isError(raw) && raw.type === '#NAME?') return raw.detail ?? 'it uses a name this program does not know';
    if (this._notes?.unknown) return this._notes.unknown;
    if (cell.heldBlock && this._notes?.single) return this._notes.single;
    return null;
  }

  /** The answers the file stored, in every cell of the array they were stored for. */
  _holdBlock(cell, k, spillTouched) {
    const block = cell.heldBlock;
    if (block && this.spills.get(k)?.values === block.values) return;
    if (this.spills.has(k)) this._dropSpill(k, spillTouched);
    if (!block) return;
    this.spills.set(k, { sheet: cell.sheet, top: cell.row, left: cell.col, h: block.h, w: block.w, values: block.values, blocked: false });
    this._touch();
    for (let r = 0; r < block.h; r++) {
      for (let c = r ? 0 : 1; c < block.w; c++) spillTouched.add(key(cell.sheet, cell.row + r, cell.col + c));
    }
  }

  _settle(cell, k, raw, spillTouched) {
    if (typeof raw === 'number' && !Number.isFinite(raw)) raw = ERR.NUM();
    cell.arrayAnswer = Array.isArray(raw);
    cell.foreign = this._heldReason(cell, raw);
    if (cell.foreign) {
      this._holdBlock(cell, k, spillTouched);
      cell.value = cell.held;
      cell.error = isError(cell.held) ? cell.held : null;
      return;
    }
    // An array entered over a fixed block of cells fills exactly that block.
    if (cell.fixed) raw = fitted(raw, cell.fixed);
    if (!Array.isArray(raw)) {
      if (this.spills.has(k)) this._dropSpill(k, spillTouched);
      // A formula that lands on an empty cell shows 0, as =A7 does.
      cell.value = raw ?? 0;
      cell.error = isError(raw) ? raw : null;
      return;
    }

    const grid = raw.length && Array.isArray(raw[0]) ? raw : [raw];
    const h = Math.max(1, grid.length);
    const w = Math.max(1, ...grid.map((line) => line.length));
    const values = grid.map((line) => Array.from({ length: w }, (_, j) => (line[j] === null ? 0 : line[j] ?? '')));
    if (h === 1 && w === 1) {
      if (this.spills.has(k)) this._dropSpill(k, spillTouched);
      cell.value = values[0][0];
      cell.error = isError(cell.value) ? cell.value : null;
      return;
    }

    let blocked = false;
    for (let r = cell.row; !cell.fixed && !blocked && r < cell.row + h; r++) {
      for (let c = cell.col; c < cell.col + w; c++) {
        if (r === cell.row && c === cell.col) continue;
        if (this.cell(cell.sheet, r, c) || this._spillCovering(cell.sheet, r, c, k)) {
          blocked = true;
          break;
        }
      }
    }

    const prev = this.spills.get(k);
    if (blocked) {
      if (prev && !prev.blocked) this._dropSpill(k, spillTouched);
      this.spills.set(k, { sheet: cell.sheet, top: cell.row, left: cell.col, h, w, values: null, blocked: true });
      this._touch();
      cell.value = ERR.SPILL('something is in the way of this formula’s spill');
      cell.error = cell.value;
      return;
    }

    if (prev && !prev.blocked) {
      const maxH = Math.max(prev.h, h);
      const maxW = Math.max(prev.w, w);
      for (let r = 0; r < maxH; r++) {
        for (let c = 0; c < maxW; c++) {
          if (r === 0 && c === 0) continue;
          const before = r < prev.h && c < prev.w ? prev.values[r][c] : undefined;
          const after = r < h && c < w ? values[r][c] : undefined;
          if (!sameCellValue(before, after)) spillTouched.add(key(cell.sheet, cell.row + r, cell.col + c));
        }
      }
    } else {
      for (let r = 0; r < h; r++) {
        for (let c = 0; c < w; c++) {
          if (r === 0 && c === 0) continue;
          spillTouched.add(key(cell.sheet, cell.row + r, cell.col + c));
        }
      }
    }
    this.spills.set(k, { sheet: cell.sheet, top: cell.row, left: cell.col, h, w, values, blocked: false });
    this._touch();
    cell.value = values[0][0];
    cell.error = isError(cell.value) ? cell.value : null;
  }

  /** A snapshot for a UI or a test: displayed values, row-major. */
  grid(sheetName) {
    const { maxRow, maxCol } = this.usedBounds(sheetName);
    if (this.dirty.size) this.recalculate();
    const out = [];
    for (let r = 0; r <= maxRow; r++) {
      const line = [];
      for (let c = 0; c <= maxCol; c++) {
        const cell = this.cell(sheetName, r, c);
        line.push(cell ? (cell.value ?? '') : (this.spillValueAt(sheetName, r, c) ?? ''));
      }
      out.push(line);
    }
    return out;
  }
}

/** Value equality for spill diffing — two errors of one type are the same. */
function sameCellValue(a, b) {
  if (isError(a) && isError(b)) return a.type === b.type;
  return a === b;
}

/** The calls the evaluator answers itself rather than the library. */
const FORMS = new Set(['LET', 'LAMBDA', 'ISOMITTED', 'MAP', 'REDUCE', 'SCAN', 'BYROW', 'BYCOL', 'MAKEARRAY', 'ROW', 'COLUMN', 'OFFSET', 'INDIRECT', 'SUBTOTAL']);

/** Every function name a formula calls. */
function calledNames(node, out = new Set()) {
  if (!node || typeof node !== 'object') return out;
  if (node.type === 'call') out.add(node.name);
  for (const k of ['left', 'right', 'operand', 'callee']) calledNames(node[k], out);
  for (const a of node.args ?? []) calledNames(a, out);
  return out;
}

/** `[1]Book!A1`, as a file writes a reference to another workbook. */
const EXTERNAL_BOOK = /(^|[^\p{L}\p{N}_.\[\]])\[\d+\]|'\[\d+\]/u;

/** Does a formula call a volatile function, at any depth? */
function hasVolatileCall(node) {
  if (!node || typeof node !== 'object') return false;
  if (node.type === 'call' && isVolatile(node.name)) return true;
  for (const k of ['left', 'right', 'operand', 'callee']) if (hasVolatileCall(node[k])) return true;
  return (node.args ?? []).some(hasVolatileCall);
}

function prettyKey(k) {
  const bang = k.lastIndexOf('!');
  const sheet = k.slice(0, bang);
  const [row, col] = k.slice(bang + 1).split(':').map(Number);
  return sheet + '!' + indexToCol(col) + (row + 1);
}

export { prettyKey };
