/**
 * The logic behind =NEURONIX.GET(ticker, field, [dataset]). It has no Excel
 * calls, so it is tested in Node; src/functions/register.ts connects it to Excel.
 *
 * Each distinct ticker and dataset is fetched once and reused for the
 * dataset's cache time, however many cells ask for it, and all requests share
 * one pacer with the pane's limit.
 */
import { ApiError, type ApiResult, type NeuronixClient } from "../core/client";
import { FORMULA_DATASETS, findDataset, type DatasetSpec } from "../core/datasets";
import { Pacer, realClock, type Clock } from "../core/pacer";
import { REQUESTS_PER_MINUTE } from "../core/plan";
import { excelSerial } from "../core/shape";
import { parseTickers } from "../core/tickers";

export type FormulaValue = string | number | boolean;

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

interface Entry {
  expires: number;
  result: Promise<ApiResult>;
}

const DATE_ONLY = /^\d{4}-\d{2}-\d{2}$/;
const DATE_TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/;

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

  async get(tickerArg: unknown, fieldArg: unknown, datasetArg?: unknown): Promise<FormulaValue> {
    const ticker = this.ticker(tickerArg);
    const field = typeof fieldArg === "string" ? fieldArg.trim() : "";
    if (!field) throw new FormulaError("invalid", "Give a field name, such as \"pe_ratio\".");
    const dataset = this.dataset(datasetArg);

    const res = await this.fetch(dataset, ticker);
    const row = dataset.extract(res.data)[0];
    if (!row) throw new FormulaError("unavailable", `No ${dataset.label} data for ${ticker}.`);
    const hit = row.has(field) ? field : [...row.keys()].find((k) => k.toLowerCase() === field.toLowerCase());
    if (hit === undefined) {
      const some = [...row.keys()].filter((k) => k !== "ticker").slice(0, 6).join(", ");
      throw new FormulaError("invalid", `${dataset.label} has no field "${field}". Try: ${some}.`);
    }
    return toValue(row.get(hit));
  }

  private ticker(arg: unknown): string {
    const parsed = parseTickers(typeof arg === "string" ? arg : String(arg ?? ""));
    if (parsed.tickers.length !== 1 || parsed.invalid.length > 0) {
      throw new FormulaError("invalid", "Give one ticker, such as \"AAPL\".");
    }
    return parsed.tickers[0]!;
  }

  private dataset(arg: unknown): DatasetSpec {
    if (arg === undefined || arg === null || arg === "") return findDataset("ratios")!;
    const found = typeof arg === "string" ? findDataset(arg) : undefined;
    if (!found || !FORMULA_DATASETS.includes(found)) {
      throw new FormulaError("invalid", `Dataset must be one of: ${FORMULA_DATASETS.map((d) => d.id).join(", ")}.`);
    }
    return found;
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

  private async fetch(dataset: DatasetSpec, ticker: string): Promise<ApiResult> {
    const client = await this.clientFor();
    const id = `${dataset.id}|${ticker}`;
    const now = this.clock.now();
    const cached = this.cache.get(id);
    if (cached && cached.expires > now) return cached.result.catch(rethrow);

    const result = (async () => {
      await this.pacer.wait();
      return client.fetchDataset(dataset, ticker);
    })();
    const entry: Entry = { expires: now + dataset.cacheSeconds * 1000, result };
    this.cache.set(id, entry);
    result.catch(() => {
      entry.expires = Math.min(entry.expires, this.clock.now() + ERROR_CACHE_SECONDS * 1000);
    });
    return result.catch(rethrow);
  }
}

function rethrow(err: unknown): never {
  if (err instanceof FormulaError) throw err;
  if (err instanceof ApiError) {
    throw new FormulaError(err.kind === "not-found" ? "invalid" : "unavailable", err.message);
  }
  throw new FormulaError("unavailable", "Could not reach Neuronix Metrics.");
}

/** Numbers stay numbers, ISO dates become Excel dates, nothing becomes a formula. */
export function toValue(v: unknown): FormulaValue {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return Number.isFinite(v) ? v : "";
  if (typeof v === "boolean") return v;
  if (typeof v === "string") {
    if (DATE_ONLY.test(v) || (DATE_TIME.test(v) && !Number.isNaN(Date.parse(v)))) return excelSerial(v);
    return v;
  }
  if (Array.isArray(v)) return v.map((x) => (x === null ? "" : String(x))).join("; ");
  return JSON.stringify(v);
}
