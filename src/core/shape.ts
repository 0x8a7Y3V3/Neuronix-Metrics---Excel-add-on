import type { DatasetDef, Options } from "./datasets";
import type { TickerResult } from "./importer";
import { noRowsText } from "./messages";
import { describeOptions } from "./options";

/** A value Excel stores as is. */
export type XlValue = string | number | boolean;

export interface ShapedTable {
  headers: string[];
  rows: XlValue[][];
  /** Excel number format per column, or null to leave the column alone. */
  formats: (string | null)[];
}

/** Excel keeps at most 32,767 characters in a cell. */
export const MAX_CELL_CHARS = 32_000;
const DATE_FORMAT = "yyyy-mm-dd";
const DATETIME_FORMAT = "yyyy-mm-dd hh:mm";

const DATE_ONLY = /^(\d{4})-(\d{2})-(\d{2})$/;
const DATE_TIME = /^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?$/;

type Flat = Record<string, unknown>;

/** Data fields named like the first two columns are written as data.ticker and data.status. */
const RESERVED = new Set(["ticker", "status"]);

/**
 * The status column's text, the same words as the Google Sheets add-on
 * (which also has "ok (cached)"; the pane always fetches).
 */
export function statusText(r: TickerResult): string {
  if (r.ok) return "ok";
  if (r.reason === "not-found") return r.error;
  if (r.reason === "not-fetched") return `not fetched: ${r.error}`;
  return `error: ${r.error}`;
}

/**
 * Turns API answers into one table with the Google Sheets add-on's headers:
 * ticker, status, then the data columns in the order they first appear. Each
 * dataset's shape (shared with the Sheets add-on) decides the rows; one bad
 * ticker gives one row with its status.
 */
export function shapeTable(dataset: DatasetDef, results: readonly TickerResult[], options: Options): ShapedTable {
  const columns: string[] = [];
  const seen = new Set<string>();
  const records: { ticker: string; status: string; flat: Flat }[] = [];

  for (const r of results) {
    if (!r.ok) {
      records.push({ ticker: r.ticker, status: statusText(r), flat: {} });
      continue;
    }
    const table = dataset.shape(r.data, options);
    for (const col of table.columns) {
      if (!seen.has(col)) {
        seen.add(col);
        columns.push(col);
      }
    }
    if (table.rows.length === 0) {
      records.push({ ticker: r.ticker, status: `ok (${noRowsText(dataset, r.data, options)})`, flat: {} });
      continue;
    }
    for (const flat of table.rows) records.push({ ticker: r.ticker, status: "ok", flat });
  }

  // Columns whose filled values are all ISO dates become real Excel dates.
  const kinds = columns.map((col) => dateKind(records.map((rec) => rec.flat[col])));
  const rows = records.map((rec) => [
    toCell(rec.ticker),
    toCell(rec.status),
    ...columns.map((col, i) => toCell(rec.flat[col], kinds[i])),
  ]);
  const formats = [
    null,
    null,
    ...kinds.map((k) => (k === "date" ? DATE_FORMAT : k === "datetime" ? DATETIME_FORMAT : null)),
  ];
  const dataHeaders = columns.map((c) => (RESERVED.has(c) ? `data.${c}` : c));
  return { headers: uniqueHeaders(["ticker", "status", ...dataHeaders]), rows, formats };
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

export function toCell(value: unknown, kind?: DateKind): XlValue {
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
export function sourceNote(dataset: DatasetDef, fetchedAt: Date, options: Options): string {
  const t = fetchedAt.toISOString().slice(0, 16).replace("T", " ");
  const described = describeOptions(dataset, options);
  return `Neuronix Metrics · ${dataset.label}${described ? ` · ${described}` : ""} · fetched ${t} UTC`;
}
