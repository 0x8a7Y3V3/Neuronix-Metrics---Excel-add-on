// Formula helpers kept in step with the Google Sheets add-on's
// src/core/formulas.ts (QUOTE_FIELDS, defaultDatasetFor, pickField,
// formulaCell): the same formula picks the same value in both add-ons.
import { getDataset, type DatasetDef } from "./datasets";
import type { FlatTable } from "./flatten";
import type { Cell } from "./types";

/** Most tickers one formula may ask for. */
export const FORMULA_MAX_TICKERS = 50;

/** Fields answered by the quote dataset when a formula names no dataset. */
export const QUOTE_FIELDS = [
  "price",
  "currency",
  "observed_at",
  "retrieved_at",
  "exchange_timezone",
  "trading_session",
  "source",
];

export function defaultDatasetFor(field: string): DatasetDef {
  return getDataset(QUOTE_FIELDS.includes(field.trim().toLowerCase()) ? "quote" : "ratios");
}

const norm = (s: string) => s.trim().toLowerCase();

/**
 * Finds a field in a one-row table: by exact name, then ignoring case, then by
 * the last part of a dotted name when that is unambiguous.
 */
export function pickField(t: FlatTable, field: string): { found: true; value: Cell } | { found: false; suggestions: string[] } {
  const row = t.rows[0] ?? {};
  const want = norm(field);
  const exact = t.columns.find((c) => c === field) ?? t.columns.find((c) => norm(c) === want);
  if (exact !== undefined) return { found: true, value: row[exact] ?? null };
  const tails = t.columns.filter((c) => norm(c.split(".").pop() ?? "") === want);
  if (tails.length === 1) return { found: true, value: row[tails[0] as string] ?? null };
  return { found: false, suggestions: t.columns.slice(0, 12) };
}

/** Text from the API, made safe to return from a formula (control characters out, length capped). */
export function formulaCell(v: Cell): Cell {
  if (typeof v !== "string") return v;
  // eslint-disable-next-line no-control-regex
  const s = v.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "");
  return s.length > 2000 ? `${s.slice(0, 2000)}…` : s;
}
