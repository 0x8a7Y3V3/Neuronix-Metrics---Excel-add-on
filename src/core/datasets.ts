// Kept in step with the Google Sheets add-on's src/core/datasets.ts: change both together.
import type { FlatTable } from "./flatten";
import * as shapes from "./shapes";
import type { DatasetId } from "./types";

/** Option values as the API takes them: plain strings, already checked. */
export type Options = Record<string, string>;

export interface OptionDef {
  id: string;
  label: string;
  kind: "date" | "int" | "choice";
  /** The API rejects a request without it */
  required: boolean;
  /**
   * "request" options are sent to the API and are part of the cache key.
   * "view" options only choose which part of the answer becomes the table,
   * so changing them costs nothing.
   */
  role: "request" | "view";
  min?: number;
  max?: number;
  choices?: Array<{ value: string; label: string }>;
  /** Default value; dates are counted back from today */
  initial?: { daysAgo: number } | string;
  help?: string;
}

export interface DatasetDef {
  id: DatasetId;
  label: string;
  group: "Prices" | "Fundamentals" | "Forecasts" | "News and research";
  /** API units one call costs */
  unitsPerTicker: number;
  /** How long a result may be reused from the per-user cache */
  ttlSeconds: number;
  /** "wide": one row per ticker; "long": many rows per ticker */
  layout: "wide" | "long";
  options: OptionDef[];
  /** Path and query after the API's base path, for one ticker */
  path(ticker: string, opts: Options): string;
  /** Turns the API's answer into rows */
  shape(body: unknown, opts: Options): FlatTable;
  /**
   * Keeps only what `shape` reads, before the answer goes into the cache.
   * For answers too large to cache whole.
   */
  compact?(body: unknown): unknown;
  /**
   * A first call can take longer than Google allows a cell formula (30 s),
   * so formulas read it only from the cache and the sidebar fetches fewer at once.
   */
  slow?: boolean;
}

const MINUTE = 60;
const HOUR = 60 * MINUTE;
const SIX_HOURS = 6 * HOUR; // the longest the cache service keeps a value

const enc = encodeURIComponent;
const company = (t: string, segment = "") => `/companies/${enc(t)}/${segment ? `${segment}/` : ""}`;

function query(params: Array<[string, string | undefined]>): string {
  const parts = params.filter(([, v]) => v !== undefined && v !== "").map(([k, v]) => `${enc(k)}=${enc(v as string)}`);
  return parts.length ? `?${parts.join("&")}` : "";
}

const startOpt = (required: boolean, daysAgo: number): OptionDef => ({
  id: "start",
  label: "From",
  kind: "date",
  required,
  role: "request",
  initial: { daysAgo },
});
const endOpt = (required: boolean): OptionDef => ({
  id: "end",
  label: "To",
  kind: "date",
  required,
  role: "request",
  initial: { daysAgo: 0 },
});
/** The day after an ISO date; the API's end date is taken as exclusive. */
export function nextDay(iso: string | undefined): string | undefined {
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso;
  const d = new Date(`${iso}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}

const choice = (values: string[]) => values.map((v) => ({ value: v, label: v.replace(/_/g, " ") }));

export const RESEARCH_CATEGORIES = [
  "product",
  "customer",
  "customer_group",
  "supplier",
  "competitor",
  "distributor_partner",
  "geography",
  "dependency",
];

export const DATASETS: readonly DatasetDef[] = [
  {
    id: "quote",
    label: "Quote",
    group: "Prices",
    unitsPerTicker: 1,
    ttlSeconds: 5 * MINUTE,
    layout: "wide",
    options: [],
    path: (t) => `/market/quote/${query([["ticker", t]])}`,
    shape: shapes.singleRow,
  },
  {
    id: "history",
    label: "Price history",
    group: "Prices",
    unitsPerTicker: 2,
    ttlSeconds: HOUR,
    layout: "long",
    options: [startOpt(true, 365), { ...endOpt(true), help: "Daily prices, both days included." }],
    // The end day is asked for as the day after and trimmed again, so the
    // table includes it whether the API treats end as inclusive or not.
    path: (t, o) => `/market/history/${query([["ticker", t], ["start", o.start], ["end", nextDay(o.end)]])}`,
    shape: (b, o) => shapes.upTo(shapes.listAt(b, ["observations"]), "date", o.end),
  },
  {
    id: "overview",
    label: "Company overview",
    group: "Fundamentals",
    unitsPerTicker: 1,
    ttlSeconds: SIX_HOURS,
    layout: "wide",
    options: [],
    path: (t) => company(t),
    shape: shapes.singleRow,
  },
  {
    id: "ratios",
    label: "Ratios",
    group: "Fundamentals",
    unitsPerTicker: 2,
    ttlSeconds: SIX_HOURS,
    layout: "wide",
    options: [],
    path: (t) => company(t, "ratios"),
    shape: (b) => shapes.keyedValues(b, "ratios"),
  },
  {
    id: "financials",
    label: "Financials",
    group: "Fundamentals",
    unitsPerTicker: 3,
    ttlSeconds: SIX_HOURS,
    layout: "long",
    options: [
      {
        id: "period",
        label: "Periods",
        kind: "choice",
        required: true,
        role: "view",
        choices: [
          { value: "annual", label: "Annual" },
          { value: "quarterly", label: "Quarterly" },
        ],
        initial: "annual",
        help: "One row per period, one column per line item.",
      },
    ],
    path: (t) => company(t, "financials"),
    shape: (b, o) => shapes.financials(b, o.period === "quarterly" ? "quarterly" : "annual"),
    compact: shapes.compactFinancials,
    slow: true,
  },
  {
    id: "valuation",
    label: "Valuation",
    group: "Fundamentals",
    unitsPerTicker: 3,
    ttlSeconds: SIX_HOURS,
    layout: "wide",
    options: [],
    path: (t) => company(t, "valuation"),
    shape: (b) => shapes.keyedValues(b, "models"),
  },
  {
    id: "valuation-v2",
    label: "Valuation (v2 models)",
    group: "Fundamentals",
    unitsPerTicker: 6,
    ttlSeconds: SIX_HOURS,
    layout: "wide",
    options: [],
    path: (t) => company(t, "valuation-v2"),
    shape: (b) => shapes.keyedValues(b, "models"),
  },
  {
    id: "score",
    label: "Score",
    group: "Fundamentals",
    unitsPerTicker: 8,
    ttlSeconds: SIX_HOURS,
    layout: "wide",
    options: [startOpt(true, 365), endOpt(true)],
    path: (t, o) => `${company(t, "score")}${query([["start", o.start], ["end", o.end]])}`,
    shape: shapes.score,
  },
  {
    id: "forecast",
    label: "Price forecast",
    group: "Forecasts",
    unitsPerTicker: 6,
    ttlSeconds: SIX_HOURS,
    layout: "long",
    options: [
      { ...startOpt(true, 365), label: "History from" },
      { ...endOpt(true), label: "History to" },
      { id: "horizon", label: "Days ahead", kind: "int", required: false, role: "request", min: 1, max: 365, initial: "30" },
      {
        id: "part",
        label: "Show",
        kind: "choice",
        required: true,
        role: "view",
        choices: [
          { value: "models", label: "Model paths" },
          { value: "band", label: "Monte Carlo band" },
          { value: "risk", label: "Risk measures" },
        ],
        initial: "models",
      },
    ],
    path: (t, o) => `${company(t, "forecast")}${query([["start", o.start], ["end", o.end], ["horizon", o.horizon]])}`,
    shape: (b, o) => shapes.forecast(b, o.part),
  },
  {
    id: "fundamental-forecast",
    label: "Fundamental forecast",
    group: "Forecasts",
    unitsPerTicker: 5,
    ttlSeconds: SIX_HOURS,
    layout: "long",
    options: [{ id: "horizon", label: "Years ahead", kind: "int", required: false, role: "request", min: 1, max: 10, initial: "5" }],
    path: (t, o) => `${company(t, "fundamental-forecast")}${query([["horizon", o.horizon]])}`,
    shape: shapes.fundamentalForecast,
  },
  {
    id: "news",
    label: "News",
    group: "News and research",
    unitsPerTicker: 2,
    ttlSeconds: HOUR,
    layout: "long",
    options: [],
    path: (t) => company(t, "news"),
    shape: (b) => shapes.listAt(b, ["items"]),
  },
  {
    id: "sentiment",
    label: "Sentiment",
    group: "News and research",
    unitsPerTicker: 2,
    ttlSeconds: HOUR,
    layout: "wide",
    options: [
      { id: "days", label: "Days back", kind: "int", required: false, role: "request", min: 1, max: 365, initial: "30" },
      {
        id: "part",
        label: "Show",
        kind: "choice",
        required: true,
        role: "view",
        choices: [
          { value: "summary", label: "Current scores" },
          { value: "history", label: "Daily history" },
          { value: "items", label: "Scored headlines" },
        ],
        initial: "summary",
      },
    ],
    path: (t, o) => `${company(t, "sentiment")}${query([["days", o.days]])}`,
    shape: (b, o) => shapes.sentiment(b, o.part),
  },
  {
    id: "research",
    label: "Research",
    group: "News and research",
    unitsPerTicker: 4,
    ttlSeconds: SIX_HOURS,
    layout: "long",
    options: [
      {
        id: "category",
        label: "Category",
        kind: "choice",
        required: false,
        role: "request",
        choices: [{ value: "", label: "all" }, ...choice(RESEARCH_CATEGORIES)],
        initial: "",
      },
      {
        id: "part",
        label: "Show",
        kind: "choice",
        required: true,
        role: "view",
        choices: choice(["claims", "relationships", "events", "sources", "domains"]),
        initial: "claims",
      },
    ],
    path: (t, o) => `${company(t, "research")}${query([["category", o.category]])}`,
    shape: (b, o) => shapes.listAt(b, [o.part || "claims"]),
  },
];

/** What goes into the cache for one answer. */
export function cacheable(ds: DatasetDef, body: unknown): unknown {
  return ds.compact ? ds.compact(body) : body;
}

/** Tickers fetched per sidebar step; fewer for slow datasets. */
export function chunkSizeFor(ds: DatasetDef, chunkSize: number): number {
  return ds.slow ? Math.max(1, Math.min(chunkSize, 5)) : chunkSize;
}

export function getDataset(id: string): DatasetDef {
  const found = DATASETS.find((d) => d.id === id);
  if (!found) throw new Error(`Unknown dataset: ${id}`);
  return found;
}
