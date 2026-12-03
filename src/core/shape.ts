import type { DatasetSpec } from "./datasets";
import type { TickerResult } from "./importer";

/** A value Excel stores as is. */
export type Cell = string | number | boolean;

export interface ShapedTable {
  headers: string[];
  rows: Cell[][];
  /** Excel number format per column, or null to leave the column alone. */
  formats: (string | null)[];
}

/** Excel keeps at most 32,767 characters in a cell. */
export const MAX_CELL_CHARS = 32_000;
const DATE_FORMAT = "yyyy-mm-dd";
const DATETIME_FORMAT = "yyyy-mm-dd hh:mm";

const DATE_ONLY = /^(\d{4})-(\d{2})-(\d{2})$/;
const DATE_TIME = /^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?$/;

type Flat = Map<string, unknown>;

/**
 * Turns API answers into one table: Ticker, Status, then the data columns in
 * the order they first appear. One bad ticker gives one row with its error.
 */
export function shapeTable(dataset: DatasetSpec, results: readonly TickerResult[]): ShapedTable {
  const columns: string[] = [];
  const seen = new Set<string>();
  const records: { ticker: string; status: string; flat: Flat }[] = [];

  const addColumns = (flat: Flat) => {
    for (const key of flat.keys()) {
      if (!seen.has(key)) {
        seen.add(key);
        columns.push(key);
      }
    }
  };

  for (const r of results) {
    if (!r.ok) {
      records.push({ ticker: r.ticker, status: r.error, flat: new Map() });
      continue;
    }
    const items = dataset.shape === "list" ? listItems(r.data) : [r.data];
    if (items.length === 0) {
      records.push({ ticker: r.ticker, status: "No data", flat: new Map() });
      continue;
    }
    for (const item of items) {
      const flat = flatten(item);
      addColumns(flat);
      records.push({ ticker: r.ticker, status: "OK", flat });
    }
  }

  // Columns whose filled values are all ISO dates become real Excel dates.
  const kinds = columns.map((col) => dateKind(records.map((rec) => rec.flat.get(col))));
  const rows = records.map((rec) => [
    toCell(rec.ticker),
    toCell(rec.status),
    ...columns.map((col, i) => toCell(rec.flat.get(col), kinds[i])),
  ]);
  const formats = [
    null,
    null,
    ...kinds.map((k) => (k === "date" ? DATE_FORMAT : k === "datetime" ? DATETIME_FORMAT : null)),
  ];
  return { headers: uniqueHeaders(["Ticker", "Status", ...columns]), rows, formats };
}

/** Excel table headers must be unique regardless of case. */
export function uniqueHeaders(names: readonly string[]): string[] {
  const used = new Set<string>();
  return names.map((name) => {
    let candidate = name.slice(0, 250) || "Column";
    for (let n = 2; used.has(candidate.toLowerCase()); n++) candidate = `${name} (${n})`;
    used.add(candidate.toLowerCase());
    return candidate;
  });
}

/** A list payload is an array, or an object holding exactly one array. */
function listItems(data: unknown): unknown[] {
  if (Array.isArray(data)) return data;
  if (data && typeof data === "object") {
    const arrays = Object.values(data).filter(Array.isArray);
    if (arrays.length === 1) return arrays[0] as unknown[];
    return [data];
  }
  return data === null || data === undefined ? [] : [data];
}

function flatten(value: unknown, prefix = "", out: Flat = new Map()): Flat {
  if (value && typeof value === "object" && !Array.isArray(value)) {
    for (const [k, v] of Object.entries(value)) flatten(v, prefix ? `${prefix}.${k}` : k, out);
    return out;
  }
  out.set(prefix || "value", value);
  return out;
}

type DateKind = "date" | "datetime" | undefined;

function dateKind(values: unknown[]): DateKind {
  let kind: DateKind;
  let any = false;
  for (const v of values) {
    if (v === null || v === undefined || v === "") continue;
    if (typeof v !== "string") return undefined;
    any = true;
    if (DATE_ONLY.test(v)) kind ??= "date";
    else if (DATE_TIME.test(v) && !Number.isNaN(Date.parse(v))) kind = "datetime";
    else return undefined;
  }
  return any ? kind : undefined;
}

/** Days since 1899-12-30, the Excel serial date, in UTC. */
export function excelSerial(iso: string): number {
  const m = DATE_ONLY.exec(iso);
  const ms = m ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : Date.parse(iso);
  return ms / 86_400_000 + 25_569;
}

export function toCell(value: unknown, kind?: DateKind): Cell {
  if (value === null || value === undefined) return "";
  if (typeof value === "number") return Number.isFinite(value) ? value : "";
  if (typeof value === "boolean") return value;
  if (typeof value === "string") {
    if (kind && value !== "") return excelSerial(value);
    return safeText(value);
  }
  if (Array.isArray(value) && value.every((v) => v === null || ["string", "number", "boolean"].includes(typeof v))) {
    return safeText(value.map((v) => (v === null ? "" : String(v))).join("; "));
  }
  return safeText(JSON.stringify(value));
}

/**
 * Text Excel must never read as a formula. A leading apostrophe makes Excel
 * keep the text as typed and is not shown in the cell.
 */
export function safeText(text: string): string {
  const clipped = text.length > MAX_CELL_CHARS ? `${text.slice(0, MAX_CELL_CHARS - 1)}…` : text;
  return /^[=+\-@\t\r]/.test(clipped) ? `'${clipped}` : clipped;
}

/** The line written above each table. */
export function sourceNote(dataset: DatasetSpec, fetchedAt: Date): string {
  const t = fetchedAt.toISOString().slice(0, 16).replace("T", " ");
  return `Neuronix Metrics · ${dataset.label} · fetched ${t} UTC`;
}
