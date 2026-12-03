/**
 * An in-memory stand-in for the few Excel JavaScript API calls the add-in uses.
 *
 * It follows the parts of Office.js that commonly hide bugs: a property must be
 * loaded and synced before it is read, value arrays must match the range size,
 * tables may not overlap and table headers must be unique. It is not a
 * spreadsheet engine: formulas are recorded, never calculated.
 */
import { boxAddress, overlaps, parseAddress, type Box } from "../../src/excel/layout";

type Value = string | number | boolean;

interface CellState {
  value: Value;
  formula?: string;
  format?: string;
  italic?: boolean;
  color?: string;
}

interface TableState {
  name: string;
  sheet: string;
  box: Box; // header row included
}

export class FakeWorkbook {
  readonly sheets = new Map<string, Map<string, CellState>>();
  readonly tables: TableState[] = [];
  readonly settings = new Map<string, unknown>();
  activeSheet = "Sheet1";
  selection = "A1";
  syncCount = 0;

  constructor() {
    this.sheets.set("Sheet1", new Map());
  }

  /** The same shape as Excel.run. */
  run = async <T>(batch: (ctx: FakeContext) => Promise<T>): Promise<T> => batch(new FakeContext(this));

  cells(sheet: string): Map<string, CellState> {
    let s = this.sheets.get(sheet);
    if (!s) {
      s = new Map();
      this.sheets.set(sheet, s);
    }
    return s;
  }

  get(sheet: string, row: number, col: number): CellState | undefined {
    return this.cells(sheet).get(`${row},${col}`);
  }

  put(sheet: string, row: number, col: number, patch: Partial<CellState>): void {
    const key = `${row},${col}`;
    const map = this.cells(sheet);
    const next = { value: "", ...map.get(key), ...patch } as CellState;
    if (next.value === "" && !next.formula && !next.format && !next.italic && !next.color) map.delete(key);
    else map.set(key, next);
  }

  /** Test helper: types a value into a cell, as an analyst would. */
  setCell(address: string, value: Value, sheet = this.activeSheet): void {
    const { row, col } = parseAddress(address);
    this.put(sheet, row, col, { value });
  }

  cell(address: string, sheet = this.activeSheet): CellState | undefined {
    const { row, col } = parseAddress(address);
    return this.get(sheet, row, col);
  }

  values(box: Box, sheet = this.activeSheet): Value[][] {
    return Array.from({ length: box.rows }, (_, r) =>
      Array.from({ length: box.cols }, (_, c) => this.get(sheet, box.row + r, box.col + c)?.value ?? ""),
    );
  }

  table(name: string): TableState | undefined {
    return this.tables.find((t) => t.name.toLowerCase() === name.toLowerCase());
  }

  /** Test helper: a plain picture of one table. */
  dumpTable(name: string): { address: string; headers: Value[]; rows: Value[][] } | undefined {
    const t = this.table(name);
    if (!t) return undefined;
    const all = this.values(t.box, t.sheet);
    return { address: boxAddress(t.box), headers: all[0] ?? [], rows: all.slice(1) };
  }

  /** Every cell that holds a formula; the add-in must never create one. */
  formulas(): string[] {
    const out: string[] = [];
    for (const [sheet, cells] of this.sheets) {
      for (const [key, c] of cells) if (c.formula) out.push(`${sheet}!${key}`);
    }
    return out;
  }
}

class NotLoadedError extends Error {
  constructor(prop: string) {
    super(`PropertyNotLoaded: ${prop} was read before load() and sync().`);
  }
}

/** Base for objects whose properties must be loaded before they are read. */
class Loadable {
  private readonly loaded = new Set<string>();
  private readonly pending = new Set<string>();
  constructor(protected readonly ctx: FakeContext) {}

  load(spec?: string | string[]): this {
    const list = spec === undefined ? ["*"] : Array.isArray(spec) ? spec : spec.split(",");
    for (const p of list) this.pending.add(p.trim());
    this.ctx.track(this);
    return this;
  }

  commit(): void {
    for (const p of this.pending) this.loaded.add(p);
    this.pending.clear();
  }

  /** Office.js fills isNullObject once anything about the object was loaded. */
  protected needAny(): void {
    if (this.loaded.size === 0) throw new NotLoadedError("isNullObject");
  }

  protected need(prop: string): void {
    if (!this.loaded.has(prop) && !this.loaded.has("*")) throw new NotLoadedError(prop);
  }
}

export class FakeContext {
  private readonly tracked = new Set<Loadable>();
  readonly workbook: FakeWorkbookProxy;

  constructor(readonly state: FakeWorkbook) {
    this.workbook = new FakeWorkbookProxy(this);
  }

  track(obj: Loadable): void {
    this.tracked.add(obj);
  }

  async sync(): Promise<void> {
    this.state.syncCount++;
    for (const obj of this.tracked) obj.commit();
    this.tracked.clear();
  }
}

class FakeWorkbookProxy {
  readonly tables: FakeTableCollection;
  readonly settings: FakeSettings;
  readonly worksheets: { getActiveWorksheet: () => FakeWorksheet };

  constructor(private readonly ctx: FakeContext) {
    this.tables = new FakeTableCollection(ctx, undefined);
    this.settings = new FakeSettings(ctx);
    this.worksheets = { getActiveWorksheet: () => new FakeWorksheet(ctx, ctx.state.activeSheet) };
  }

  getSelectedRange(): FakeRange {
    const s = this.ctx.state;
    return new FakeRange(this.ctx, s.activeSheet, parseAddress(s.selection));
  }
}

class FakeWorksheet extends Loadable {
  readonly tables: FakeTableCollection;
  constructor(
    ctx: FakeContext,
    readonly name: string,
  ) {
    super(ctx);
    this.tables = new FakeTableCollection(ctx, name);
  }

  getRange(address: string): FakeRange {
    return new FakeRange(this.ctx, this.name, parseAddress(address));
  }
}

class FakeFont {
  constructor(private readonly range: FakeRange) {}
  set italic(v: boolean) {
    this.range.eachCell((row, col) => this.range.state.put(this.range.sheet, row, col, { italic: v }));
  }
  set color(v: string) {
    this.range.eachCell((row, col) => this.range.state.put(this.range.sheet, row, col, { color: v }));
  }
}

class FakeRange extends Loadable {
  readonly format: { font: FakeFont };
  constructor(
    ctx: FakeContext,
    readonly sheet: string,
    readonly box: Box,
    private readonly nullObject = false,
  ) {
    super(ctx);
    this.format = { font: new FakeFont(this) };
  }

  get state(): FakeWorkbook {
    return this.ctx.state;
  }

  eachCell(fn: (row: number, col: number, r: number, c: number) => void): void {
    for (let r = 0; r < this.box.rows; r++) for (let c = 0; c < this.box.cols; c++) fn(this.box.row + r, this.box.col + c, r, c);
  }

  get isNullObject(): boolean {
    this.needAny();
    return this.nullObject;
  }

  get address(): string {
    this.need("address");
    return `${this.sheet}!${boxAddress(this.box)}`;
  }

  get rowCount(): number {
    this.need("rowCount");
    return this.box.rows;
  }

  get columnCount(): number {
    this.need("columnCount");
    return this.box.cols;
  }

  get worksheet(): FakeWorksheet {
    return new FakeWorksheet(this.ctx, this.sheet);
  }

  get values(): Value[][] {
    this.need("values");
    return this.state.values(this.box, this.sheet);
  }

  set values(rows: Value[][]) {
    this.checkShape(rows, "values");
    this.eachCell((row, col, r, c) => {
      const v = rows[r]![c]!;
      if (typeof v === "string" && v.startsWith("'")) {
        this.state.put(this.sheet, row, col, { value: v.slice(1), formula: undefined });
      } else if (typeof v === "string" && v.startsWith("=")) {
        this.state.put(this.sheet, row, col, { value: "", formula: v });
      } else {
        this.state.put(this.sheet, row, col, { value: v, formula: undefined });
      }
    });
  }

  set numberFormat(rows: string[][]) {
    this.checkShape(rows, "numberFormat");
    this.eachCell((row, col, r, c) => this.state.put(this.sheet, row, col, { format: rows[r]![c]! }));
  }

  getUsedRangeOrNullObject(_valuesOnly?: boolean): FakeRange {
    let minR = Infinity,
      minC = Infinity,
      maxR = -1,
      maxC = -1;
    this.eachCell((row, col) => {
      const c = this.state.get(this.sheet, row, col);
      if (c && (c.value !== "" || c.formula)) {
        minR = Math.min(minR, row);
        minC = Math.min(minC, col);
        maxR = Math.max(maxR, row);
        maxC = Math.max(maxC, col);
      }
    });
    if (maxR < 0) return new FakeRange(this.ctx, this.sheet, this.box, true);
    return new FakeRange(this.ctx, this.sheet, { row: minR, col: minC, rows: maxR - minR + 1, cols: maxC - minC + 1 });
  }

  private checkShape(rows: unknown[][], what: string): void {
    if (!Array.isArray(rows) || rows.length !== this.box.rows || rows.some((r) => !Array.isArray(r) || r.length !== this.box.cols)) {
      throw new Error(`InvalidArgument: ${what} must be ${this.box.rows} x ${this.box.cols} for ${boxAddress(this.box)}.`);
    }
  }
}

class FakeTableCollection extends Loadable {
  constructor(
    ctx: FakeContext,
    private readonly sheet: string | undefined,
  ) {
    super(ctx);
  }

  get items(): FakeTable[] {
    this.need("items/name");
    return this.ctx.state.tables
      .filter((t) => this.sheet === undefined || t.sheet === this.sheet)
      .map((t) => new FakeTable(this.ctx, t, true));
  }

  getItemOrNullObject(name: string): FakeTable {
    const t = this.ctx.state.table(name);
    return new FakeTable(this.ctx, t, false);
  }

  add(address: string, hasHeaders: boolean): FakeTable {
    if (!this.sheet) throw new Error("Use worksheet.tables.add in this fake.");
    if (!hasHeaders) throw new Error("This fake only supports tables with headers.");
    const box = parseAddress(address);
    const s = this.ctx.state;
    for (const t of s.tables) {
      if (t.sheet === this.sheet && overlaps(t.box, box)) throw new Error("InvalidOperation: tables cannot overlap.");
    }
    const headers = s.values({ ...box, rows: 1 }, this.sheet)[0]!;
    const seen = new Set<string>();
    for (const h of headers) {
      const k = String(h).toLowerCase();
      if (k === "" || seen.has(k)) throw new Error("This fake expects unique, non-empty headers.");
      seen.add(k);
    }
    let n = s.tables.length + 1;
    while (s.table(`Table${n}`)) n++;
    const state: TableState = { name: `Table${n}`, sheet: this.sheet, box };
    s.tables.push(state);
    return new FakeTable(this.ctx, state, true);
  }
}

class FakeTable extends Loadable {
  readonly columns: {
    add: (index?: number, values?: unknown) => void;
    getItemAt: (i: number) => { delete: () => void };
  };
  readonly rows: {
    add: (index?: number, values?: Value[][]) => void;
    getItemAt: (i: number) => { delete: () => void };
  };

  constructor(
    ctx: FakeContext,
    private readonly t: TableState | undefined,
    loadedName: boolean,
  ) {
    super(ctx);
    if (loadedName) {
      this.load("name");
      this.commit();
    }
    this.columns = {
      add: (index) => {
        if (index !== undefined) throw new Error("This fake only appends columns.");
        const t = this.live();
        t.box = { ...t.box, cols: t.box.cols + 1 };
        const col = t.box.col + t.box.cols - 1;
        ctx.state.put(t.sheet, t.box.row, col, { value: `Column${t.box.cols}` });
      },
      getItemAt: (i) => ({ delete: () => this.deleteColumn(i) }),
    };
    this.rows = {
      add: (index, values) => {
        if (index !== undefined) throw new Error("This fake only appends rows.");
        const t = this.live();
        const rows = values ?? [new Array(t.box.cols).fill("")];
        const first = t.box.row + t.box.rows;
        t.box = { ...t.box, rows: t.box.rows + rows.length };
        new FakeRange(ctx, t.sheet, { row: first, col: t.box.col, rows: rows.length, cols: t.box.cols }).values = rows;
      },
      getItemAt: (i) => ({ delete: () => this.deleteRow(i) }),
    };
  }

  private live(): TableState {
    if (!this.t || !this.ctx.state.tables.includes(this.t)) throw new Error("ItemNotFound: the table no longer exists.");
    return this.t;
  }

  get isNullObject(): boolean {
    this.needAny();
    return !this.t;
  }

  get name(): string {
    this.need("name");
    return this.live().name;
  }

  set name(value: string) {
    if (!/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(value)) throw new Error("InvalidArgument: bad table name.");
    const other = this.ctx.state.table(value);
    if (other && other !== this.t) throw new Error("InvalidArgument: table name already used.");
    this.live().name = value;
  }

  get worksheet(): FakeWorksheet {
    return new FakeWorksheet(this.ctx, this.live().sheet);
  }

  getRange(): FakeRange {
    const t = this.live();
    return new FakeRange(this.ctx, t.sheet, t.box);
  }

  getHeaderRowRange(): FakeRange {
    const t = this.live();
    return new FakeRange(this.ctx, t.sheet, { ...t.box, rows: 1 });
  }

  getDataBodyRange(): FakeRange {
    const t = this.live();
    return new FakeRange(this.ctx, t.sheet, { ...t.box, row: t.box.row + 1, rows: t.box.rows - 1 });
  }

  private deleteRow(i: number): void {
    const t = this.live();
    const bodyRows = t.box.rows - 1;
    if (i < 0 || i >= bodyRows) throw new Error("InvalidArgument: row index out of range.");
    if (bodyRows === 1) throw new Error("This fake keeps at least one data row.");
    const s = this.ctx.state;
    for (let r = t.box.row + 1 + i; r < t.box.row + t.box.rows - 1; r++) {
      for (let c = t.box.col; c < t.box.col + t.box.cols; c++) {
        const below = s.get(t.sheet, r + 1, c);
        s.cells(t.sheet).delete(`${r},${c}`);
        if (below) s.put(t.sheet, r, c, below);
      }
    }
    const last = t.box.row + t.box.rows - 1;
    for (let c = t.box.col; c < t.box.col + t.box.cols; c++) s.cells(t.sheet).delete(`${last},${c}`);
    t.box = { ...t.box, rows: t.box.rows - 1 };
  }

  private deleteColumn(i: number): void {
    const t = this.live();
    if (i < 0 || i >= t.box.cols) throw new Error("InvalidArgument: column index out of range.");
    if (t.box.cols === 1) throw new Error("A table keeps at least one column.");
    const s = this.ctx.state;
    for (let r = t.box.row; r < t.box.row + t.box.rows; r++) {
      for (let c = t.box.col + i; c < t.box.col + t.box.cols - 1; c++) {
        const right = s.get(t.sheet, r, c + 1);
        s.cells(t.sheet).delete(`${r},${c}`);
        if (right) s.put(t.sheet, r, c, right);
      }
      s.cells(t.sheet).delete(`${r},${t.box.col + t.box.cols - 1}`);
    }
    t.box = { ...t.box, cols: t.box.cols - 1 };
  }
}

class FakeSettings {
  constructor(private readonly ctx: FakeContext) {}

  getItemOrNullObject(key: string): FakeSetting {
    return new FakeSetting(this.ctx, key);
  }

  add(key: string, value: unknown): void {
    this.ctx.state.settings.set(key, value);
  }
}

class FakeSetting extends Loadable {
  constructor(
    ctx: FakeContext,
    private readonly key: string,
  ) {
    super(ctx);
  }

  get isNullObject(): boolean {
    this.need("value");
    return !this.ctx.state.settings.has(this.key);
  }

  get value(): unknown {
    this.need("value");
    return this.ctx.state.settings.get(this.key);
  }
}
