/**
 * The logic behind the cell formulas, matching the Google Sheets add-on:
 *
 *   =NEURONIX.GET(ticker or range, field, [dataset])
 *   =NEURONIX.TABLE(ticker, dataset, [option1], [option2], [option3], [option4])
 *   =NEURONIX.HISTORY(ticker, [start], [end])
 *
 * It has no Excel calls, so it is tested in Node; src/functions/register.ts
 * connects it to Excel. Each distinct ticker, dataset and set of request
 * options is fetched once and reused for the dataset's cache time, however
 * many cells ask for it, and all requests share one pacer with the pane's limit.
 */
import { ApiError, type ApiResult, type NeuronixClient } from "../core/client";
import { getDataset, type DatasetDef, type Options } from "../core/datasets";
import { defaultDatasetFor, FORMULA_MAX_TICKERS, formulaCell, pickField } from "../core/fields";
import { noRowsText, notFoundText } from "../core/messages";
import { normalizeOptions, requestSignature } from "../core/options";
import { Pacer, realClock, type Clock } from "../core/pacer";
import { REQUESTS_PER_MINUTE } from "../core/plan";
import { parseTickers } from "../core/tickers";
import type { Cell } from "../core/types";

export type FormulaValue = string | number | boolean;
export type FormulaGrid = FormulaValue[][];

/** An error shown in the cell; kind picks Excel's error value. */
export class FormulaError extends Error {
  constructor(
    readonly kind: "invalid" | "unavailable",
    message: string,
  ) {
    super(message);
    this.name = "FormulaError";
  }
}

export interface FormulaDeps {
  getKey(): Promise<string | null>;
  makeClient(key: string): NeuronixClient;
  clock?: Clock;
  perMinute?: number;
}

/** Failed answers are kept briefly so a sheet full of bad tickers does not loop. */
const ERROR_CACHE_SECONDS = 60;
/** Most rows and columns NEURONIX.TABLE spills. */
const TABLE_MAX_ROWS = 5000;
const TABLE_MAX_COLUMNS = 100;

interface Entry {
  expires: number;
  result: Promise<ApiResult>;
}

type Fetched = { ok: true; data: unknown } | { ok: false; message: string };

export class FormulaService {
  private readonly cache = new Map<string, Entry>();
  private readonly clock: Clock;
  private readonly pacer: Pacer;
  private client?: { key: string; client: NeuronixClient };

  constructor(private readonly deps: FormulaDeps) {
    this.clock = deps.clock ?? realClock;
    this.pacer = new Pacer(deps.perMinute ?? REQUESTS_PER_MINUTE, this.clock);
  }

  /** Forget cached answers, for example after the key changes. */
  reset(): void {
    this.cache.clear();
    this.client = undefined;
  }

  /**
   * One value per ticker. A single ticker gives its value or an error; a range
   * gives a grid of the same size, with "#N/A: reason" text in cells that failed.
   */
  async get(tickerArg: unknown, fieldArg: unknown, datasetArg?: unknown): Promise<FormulaGrid> {
    const field = text(fieldArg);
    if (!field) throw new FormulaError("invalid", 'Name a field, for example "pe_ratio" or "price".');
    const ds = datasetFrom(datasetArg, defaultDatasetFor(field));
    if (ds.layout !== "wide") throw new FormulaError("invalid", `${ds.label} has many rows per ticker; use NEURONIX.TABLE.`);
    const opts = this.options(ds, {});

    const grid = asGrid(tickerArg);
    const single = grid.length === 1 && grid[0]!.length === 1;
    // One ticker per cell: a cell such as "AAPL MSFT" is not a ticker.
    const tickers = [...new Set(grid.flat().map(cellTicker).filter((t): t is string => t !== undefined))];
    if (tickers.length > FORMULA_MAX_TICKERS) {
      throw new FormulaError("invalid", `At most ${FORMULA_MAX_TICKERS} tickers per formula.`);
    }
    if (tickers.length === 0) {
      if (single && text(grid[0]![0]) !== "") throw new FormulaError("invalid", `"${text(grid[0]![0]).slice(0, 20)}" is not a ticker.`);
      return grid.map((row) => row.map(() => ""));
    }

    const fetched = new Map<string, Fetched>();
    await Promise.all(tickers.map(async (t) => fetched.set(t, await this.fetchOne(ds, t, opts))));

    let suggestions: string[] = [];
    const valueFor = (raw: unknown): FormulaValue => {
      if (!text(raw)) return "";
      const ticker = cellTicker(raw);
      const f = ticker ? fetched.get(ticker) : undefined;
      if (!f) return "#N/A: not a ticker";
      if (!f.ok) return `#N/A: ${f.message}`;
      const picked = pickField(ds.shape(f.data, opts), field);
      if (picked.found) return out(formulaCell(picked.value));
      suggestions = picked.suggestions;
      return "#N/A: no such field";
    };

    if (single) {
      const v = valueFor(grid[0]![0]);
      if (v === "#N/A: no such field") {
        throw new FormulaError("invalid", `${ds.label} has no field "${field}". Try: ${suggestions.join(", ")}`);
      }
      if (v === "#N/A: not a ticker") throw new FormulaError("invalid", `"${text(grid[0]![0]).slice(0, 20)}" is not a ticker.`);
      if (typeof v === "string" && v.startsWith("#N/A: ")) throw new FormulaError("unavailable", v.slice(6));
      return [[v]];
    }
    return grid.map((row) => row.map(valueFor));
  }

  /** A dataset's whole table for one ticker, header first. */
  async table(tickerArg: unknown, datasetArg: unknown, ...optionArgs: unknown[]): Promise<FormulaGrid> {
    const ds = datasetFrom(datasetArg, getDataset("ratios"));
    return this.tableFor(ds, tickerArg, positional(ds, optionArgs));
  }

  /** Daily prices for one ticker, both dates included. */
  async history(tickerArg: unknown, start?: unknown, end?: unknown): Promise<FormulaGrid> {
    const ds = getDataset("history");
    return this.tableFor(ds, tickerArg, positional(ds, [start, end]));
  }

  private async tableFor(ds: DatasetDef, tickerArg: unknown, given: Record<string, string>): Promise<FormulaGrid> {
    const ticker = oneTicker(tickerArg);
    const opts = this.options(ds, given);
    const f = await this.fetchOne(ds, ticker, opts);
    if (!f.ok) throw new FormulaError("unavailable", `${ticker}: ${f.message}`);
    const flat = ds.shape(f.data, opts);
    if (flat.rows.length === 0) return [[noRowsText(ds, f.data, opts)]];
    const cols = flat.columns.slice(0, TABLE_MAX_COLUMNS);
    const rows = flat.rows.slice(0, TABLE_MAX_ROWS).map((r) => cols.map((c) => out(formulaCell(r[c] ?? null))));
    return [cols.map((c) => out(formulaCell(c))), ...rows];
  }

  private options(ds: DatasetDef, given: Record<string, string>): Options {
    try {
      return normalizeOptions(ds, given, this.clock.now());
    } catch (err) {
      throw new FormulaError("invalid", err instanceof Error ? err.message : String(err));
    }
  }

  private async clientFor(): Promise<NeuronixClient> {
    const key = await this.deps.getKey();
    if (!key) throw new FormulaError("unavailable", "Connect your API key in the Neuronix Metrics pane.");
    if (this.client?.key !== key) {
      this.cache.clear();
      this.client = { key, client: this.deps.makeClient(key) };
    }
    return this.client.client;
  }

  /** One ticker's answer. A rejected key or used-up units throw; other failures are returned. */
  private async fetchOne(ds: DatasetDef, ticker: string, opts: Options): Promise<Fetched> {
    try {
      return { ok: true, data: (await this.fetch(ds, ticker, opts)).data };
    } catch (err) {
      if (err instanceof FormulaError) throw err;
      if (err instanceof ApiError && err.fatal) throw new FormulaError("unavailable", err.message);
      if (err instanceof ApiError) return { ok: false, message: err.kind === "not-found" ? notFoundText(ticker, err) : err.message };
      return { ok: false, message: "Could not reach Neuronix Metrics." };
    }
  }

  private async fetch(ds: DatasetDef, ticker: string, opts: Options): Promise<ApiResult> {
    const client = await this.clientFor();
    const id = `${ds.id}|${ticker}|${requestSignature(ds, opts)}`;
    const now = this.clock.now();
    const cached = this.cache.get(id);
    if (cached && cached.expires > now) return cached.result;

    const result = (async () => {
      await this.pacer.wait();
      return client.fetchPath(ds.path(ticker, opts));
    })();
    const entry: Entry = { expires: now + ds.ttlSeconds * 1000, result };
    this.cache.set(id, entry);
    result.catch(() => {
      entry.expires = Math.min(entry.expires, this.clock.now() + ERROR_CACHE_SECONDS * 1000);
    });
    return result;
  }
}

/** Excel passes a range as rows of values and a single value as itself. */
function asGrid(v: unknown): unknown[][] {
  if (Array.isArray(v)) return v.map((row) => (Array.isArray(row) ? row : [row]));
  return [[v]];
}

function text(v: unknown): string {
  if (Array.isArray(v)) return text(v.flat()[0]);
  return v === null || v === undefined ? "" : String(v).trim();
}

function out(v: Cell): FormulaValue {
  return v === null ? "" : v;
}

/** The ticker in one cell, or undefined when the cell holds anything else. */
function cellTicker(v: unknown): string | undefined {
  const t = text(v);
  return !t || /[\s,;]/.test(t) ? undefined : parseTickers([t], 1).tickers[0];
}

function oneTicker(v: unknown): string {
  const t = text(v);
  const ticker = cellTicker(v);
  if (!ticker) throw new FormulaError("invalid", t ? `"${t.slice(0, 20)}" is not a ticker.` : 'Give one ticker, such as "AAPL".');
  return ticker;
}

function datasetFrom(v: unknown, fallback: DatasetDef): DatasetDef {
  const id = text(v).toLowerCase();
  if (!id) return fallback;
  try {
    return getDataset(id);
  } catch {
    throw new FormulaError("invalid", `Unknown dataset "${id.slice(0, 30)}".`);
  }
}

/** Days since 1899-12-30 as YYYY-MM-DD, for a date cell passed to a formula. */
export function serialToIso(serial: number): string {
  return new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86_400_000).toISOString().slice(0, 10);
}

/** A dataset's options, in the order the formula takes them. Date cells arrive as serial numbers. */
function positional(ds: DatasetDef, values: unknown[]): Record<string, string> {
  const given: Record<string, string> = {};
  ds.options.forEach((o, i) => {
    const v = values[i];
    if (o.kind === "date" && typeof v === "number" && Number.isFinite(v)) given[o.id] = serialToIso(v);
    else if (text(v) !== "") given[o.id] = text(v);
  });
  return given;
}
