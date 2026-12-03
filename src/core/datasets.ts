/**
 * The stock datasets the pane and the cell formulas offer, with their API
 * paths, unit prices and how each answer becomes table rows.
 *
 * Every success body is {schema_version, data, meta} and data is an object.
 */
export interface DatasetSpec {
  id: string;
  label: string;
  /** Path under the API base path; {ticker} is replaced and URL-encoded. */
  path: string;
  /** Send the ticker as ?ticker= instead of in the path. */
  tickerInQuery?: boolean;
  /** "record": one row per ticker. "list": many rows per ticker. */
  shape: "record" | "list";
  /** API units one successful request costs. */
  unitsPerRequest: number;
  /** The analyst picks a date range, sent as start and end. */
  dateRange?: DateRangeRule;
  /** How long cell formulas may reuse an answer, in seconds. */
  cacheSeconds: number;
  /** Turns one ticker's data object into rows of named values. */
  extract: (data: unknown) => Row[];
}

/** One table row before it becomes Excel cells; keys become headers. */
export type Row = Map<string, unknown>;

export interface DateRangeRule {
  /** Default range as day offsets from today, such as [-365, 0]. */
  defaultDays: [number, number];
  /** The API may leave out the end day; send one day more and trim. */
  endExclusive?: boolean;
}

const HOUR = 3600;
const LAST_YEAR: DateRangeRule = { defaultDays: [-365, 0] };

export const DATASETS: readonly DatasetSpec[] = [
  { id: "ratios", label: "Ratios", path: "/companies/{ticker}/ratios/", shape: "record", unitsPerRequest: 2, cacheSeconds: HOUR, extract: ratiosRows },
  { id: "valuation", label: "Valuation", path: "/companies/{ticker}/valuation/", shape: "record", unitsPerRequest: 3, cacheSeconds: HOUR, extract: recordRows },
  { id: "score", label: "Score", path: "/companies/{ticker}/score/", shape: "list", unitsPerRequest: 8, dateRange: LAST_YEAR, cacheSeconds: HOUR, extract: listRows },
  { id: "financials", label: "Financials", path: "/companies/{ticker}/financials/", shape: "list", unitsPerRequest: 3, cacheSeconds: HOUR, extract: financialsRows },
  { id: "forecast", label: "Forecast", path: "/companies/{ticker}/forecast/", shape: "list", unitsPerRequest: 6, dateRange: { defaultDays: [0, 30] }, cacheSeconds: HOUR, extract: listRows },
  { id: "news", label: "News", path: "/companies/{ticker}/news/", shape: "list", unitsPerRequest: 2, cacheSeconds: HOUR, extract: (d) => itemRows(d, "items") },
  { id: "sentiment", label: "Sentiment", path: "/companies/{ticker}/sentiment/", shape: "record", unitsPerRequest: 2, cacheSeconds: HOUR, extract: sentimentRows },
  { id: "research", label: "Research", path: "/companies/{ticker}/research/", shape: "record", unitsPerRequest: 4, cacheSeconds: HOUR, extract: recordRows },
  { id: "quote", label: "Quote", path: "/market/quote/", tickerInQuery: true, shape: "record", unitsPerRequest: 1, cacheSeconds: 60, extract: recordRows },
  { id: "history", label: "Price history", path: "/market/history/", tickerInQuery: true, shape: "list", unitsPerRequest: 2, dateRange: { defaultDays: [-365, 0], endExclusive: true }, cacheSeconds: HOUR, extract: (d) => itemRows(d, "observations") },
];

/** The cheap call used to test a key: the company overview, 1 unit. */
export const CONNECTION_CHECK_PATH = "/companies/AAPL/";

export function findDataset(id: string): DatasetSpec | undefined {
  const key = id.trim().toLowerCase();
  return DATASETS.find((d) => d.id === key);
}

/** Datasets a cell formula can read one value from. */
export const FORMULA_DATASETS = DATASETS.filter((d) => d.shape === "record");

export interface DateRange {
  /** First day, YYYY-MM-DD. */
  start: string;
  /** Last day to include, YYYY-MM-DD. */
  end: string;
}

const ISO_DAY = /^\d{4}-\d{2}-\d{2}$/;

/** Checks a range typed in the pane; returns a message, or undefined when it is fine. */
export function checkDateRange(range: Partial<DateRange> | undefined): string | undefined {
  if (!range?.start || !range.end) return "Pick a start and an end date.";
  if (!ISO_DAY.test(range.start) || !ISO_DAY.test(range.end)) return "Dates must look like 2026-01-31.";
  if (Number.isNaN(Date.parse(range.start)) || Number.isNaN(Date.parse(range.end))) return "That is not a real date.";
  if (range.start > range.end) return "The start date is after the end date.";
  return undefined;
}

export function defaultRange(rule: DateRangeRule, today: Date): DateRange {
  const day = today.toISOString().slice(0, 10);
  return { start: addDays(day, rule.defaultDays[0]), end: addDays(day, rule.defaultDays[1]) };
}

export function addDays(day: string, n: number): string {
  return new Date(Date.parse(day) + n * 86_400_000).toISOString().slice(0, 10);
}

/**
 * The request path for one ticker. Where the API may treat end as exclusive,
 * end is sent one day later and rows after the analyst's end are dropped.
 */
export function requestPath(dataset: DatasetSpec, ticker: string, range?: DateRange): string {
  const path = dataset.path.replace("{ticker}", encodeURIComponent(ticker));
  const q = new URLSearchParams();
  if (dataset.tickerInQuery) q.set("ticker", ticker);
  if (dataset.dateRange && range) {
    q.set("start", range.start);
    q.set("end", dataset.dateRange.endExclusive ? addDays(range.end, 1) : range.end);
  }
  const query = q.toString();
  return query ? `${path}?${query}` : path;
}

// ---- turning answers into rows ----

const isObject = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);
const isObjectArray = (v: unknown): v is Record<string, unknown>[] => Array.isArray(v) && v.length > 0 && v.every(isObject);

/**
 * Flattens nested objects into dotted names. Lists of objects are left out of
 * a one-row record (they belong in a list dataset); lists of plain values are
 * kept and joined when the row becomes cells.
 */
export function flatten(value: unknown, prefix = "", out: Row = new Map()): Row {
  if (isObject(value)) {
    for (const [k, v] of Object.entries(value)) {
      if (isObjectArray(v)) continue;
      flatten(v, prefix ? `${prefix}.${k}` : k, out);
    }
    return out;
  }
  out.set(prefix || "value", value);
  return out;
}

function recordRows(data: unknown): Row[] {
  return [flatten(data)];
}

/** A list answer holds its rows in one array of objects. */
function listRows(data: unknown): Row[] {
  if (isObject(data)) {
    const arrays = Object.entries(data).filter(([, v]) => Array.isArray(v));
    if (arrays.length === 1) return (arrays[0]![1] as unknown[]).map((item) => flatten(item));
  }
  return Array.isArray(data) ? data.map((item) => flatten(item)) : [flatten(data)];
}

function itemRows(data: unknown, key: string): Row[] {
  const items = isObject(data) ? data[key] : undefined;
  return Array.isArray(items) ? items.map((item) => flatten(item)) : [];
}

/** One row per company: currency, then every ratio by its key. */
function ratiosRows(data: unknown): Row[] {
  if (!isObject(data)) return [];
  const row: Row = new Map();
  if (data.currency !== undefined) row.set("currency", data.currency);
  for (const r of Array.isArray(data.ratios) ? data.ratios : []) {
    if (isObject(r) && typeof r.key === "string") row.set(r.key, r.value);
  }
  return [row];
}

/** The company's current sentiment, without its history and items. */
function sentimentRows(data: unknown): Row[] {
  return isObject(data) && isObject(data.company) ? [flatten(data.company)] : [flatten(data)];
}

/** One row per reported value: frequency, statement, metric and period. */
function financialsRows(data: unknown): Row[] {
  if (!isObject(data)) return [];
  const rows: Row[] = [];
  for (const frequency of ["annual", "quarterly"] as const) {
    const statements = data[frequency];
    if (!Array.isArray(statements)) continue;
    for (const st of statements) {
      if (!isObject(st) || !Array.isArray(st.metrics)) continue;
      for (const m of st.metrics) {
        if (!isObject(m) || !Array.isArray(m.observations)) continue;
        for (const o of m.observations) {
          if (!isObject(o)) continue;
          rows.push(
            new Map<string, unknown>([
              ["frequency", frequency],
              ["statement", st.statement],
              ["metric", m.key],
              ["label", m.label],
              ["period_end", o.period_end],
              ["period_start", o.period_start],
              ["fiscal_year", o.fiscal_year],
              ["fiscal_period", o.fiscal_period],
              ["value", o.value],
              ["unit", o.unit],
              ["form", o.form],
              ["filed_at", o.filed_at],
            ]),
          );
        }
      }
    }
  }
  return rows;
}
