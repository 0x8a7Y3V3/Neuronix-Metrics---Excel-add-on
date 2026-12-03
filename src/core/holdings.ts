// Kept in step with the Google Sheets add-on's src/core/holdings.ts: change both together.
// Holdings read from a selected range, for portfolio analysis. Neuronix does
// not analyse holdings yet, so this only reads, checks and previews them, and
// defines the payload and the interface a future analysis service will take.
// The same format is used by the Excel add-in.
import { parseTickers } from "./tickers";
import type { Cell } from "./types";

export const HOLDINGS_MAX_ROWS = 2000;

export interface Holding {
  ticker: string;
  quantity?: number;
  /** Fraction of the portfolio, 0 to 1 */
  weight?: number;
  cost_basis?: number;
  currency?: string;
  account?: string;
}

export interface HoldingsWarning {
  /** Row in the selected range, counting the header as row 1 */
  row: number;
  message: string;
}

export interface HoldingsPayload {
  schema_version: 1;
  source: "sheets" | "excel";
  /** When the payload was built, ISO time in UTC */
  as_of: string;
  holdings: Holding[];
  warnings: HoldingsWarning[];
}

/** What a future analysis service plugs into. */
export interface HoldingsAnalyzer {
  analyze(payload: HoldingsPayload): unknown;
}

type Field = "ticker" | "quantity" | "weight" | "cost_basis" | "currency" | "account";

const ALIASES: Record<Field, string[]> = {
  ticker: ["ticker", "symbol"],
  quantity: ["quantity", "shares", "qty"],
  weight: ["weight", "weight %", "allocation", "pct"],
  cost_basis: ["cost basis", "cost", "avg cost"],
  currency: ["currency"],
  account: ["account", "portfolio"],
};

const normHeader = (h: string) =>
  h
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, " ")
    .replace(/\s*%\s*/g, " %")
    .trim();

function fieldOf(header: string): Field | null {
  const h = normHeader(header);
  for (const [field, names] of Object.entries(ALIASES) as Array<[Field, string[]]>) {
    if (names.some((n) => normHeader(n) === h)) return field;
  }
  // "Weight (%)" and similar
  if (h.replace(/[()]/g, "").replace(/\s+/g, " ").trim() === "weight %") return "weight";
  return null;
}

function num(v: Cell | undefined): number | undefined | "bad" {
  if (v === null || v === undefined || v === "") return undefined;
  if (typeof v === "number") return Number.isFinite(v) ? v : "bad";
  if (typeof v === "boolean") return "bad";
  const s = v.trim().replace(/[\s,]/g, "").replace(/%$/, "");
  if (s === "") return undefined;
  const n = Number(s);
  return Number.isFinite(n) ? n : "bad";
}

const text = (v: Cell | undefined) => (v === null || v === undefined ? "" : String(v).trim());

/**
 * Reads holdings from cell values whose first row is a header. Rows with the
 * same ticker and account are summed. Throws an Error with a message for the
 * user when the range cannot be holdings at all.
 */
export function parseHoldings(values: Cell[][], asOfMs: number, source: "sheets" | "excel" = "sheets"): HoldingsPayload {
  const [header, ...body] = values;
  if (!header || body.length === 0) throw new Error("Select a range with a header row and at least one holding.");
  if (body.length > HOLDINGS_MAX_ROWS) throw new Error(`Select at most ${HOLDINGS_MAX_ROWS} holdings.`);

  const col: Partial<Record<Field, number>> = {};
  header.forEach((h, i) => {
    const f = fieldOf(text(h));
    if (f && col[f] === undefined) col[f] = i;
  });
  if (col.ticker === undefined) throw new Error('The header row needs a "ticker" (or "symbol") column.');
  if (col.quantity === undefined && col.weight === undefined) {
    throw new Error('The header row needs a "quantity" or a "weight" column.');
  }

  const weightHeader = col.weight !== undefined ? text(header[col.weight]) : "";
  const weights = col.weight !== undefined ? body.map((r) => num(r[col.weight as number])) : [];
  const percent = weightHeader.includes("%") || weights.some((w) => typeof w === "number" && w > 1);

  const warnings: HoldingsWarning[] = [];
  const merged = new Map<string, Holding & { costQty?: number }>();
  const get = (r: Cell[], f: Field) => (col[f] === undefined ? undefined : r[col[f] as number]);

  body.forEach((r, i) => {
    const row = i + 2;
    if (r.every((c) => text(c) === "")) return;
    const rawTicker = text(get(r, "ticker"));
    if (!rawTicker) return void warnings.push({ row, message: "No ticker; row skipped." });
    const ticker = /[\s,;]/.test(rawTicker) ? undefined : parseTickers([rawTicker], 1).tickers[0];
    if (!ticker) return void warnings.push({ row, message: `"${rawTicker.slice(0, 20)}" is not a ticker; row skipped.` });

    const quantity = num(get(r, "quantity"));
    let weight = num(get(r, "weight"));
    const cost = num(get(r, "cost_basis"));
    if (quantity === "bad" || weight === "bad" || cost === "bad") {
      return void warnings.push({ row, message: "A number could not be read; row skipped." });
    }
    if (quantity === undefined && weight === undefined) {
      return void warnings.push({ row, message: "Needs a quantity or a weight; row skipped." });
    }
    if (weight !== undefined && percent) weight = weight / 100;
    if ((quantity ?? 0) < 0 || (weight ?? 0) < 0) {
      warnings.push({ row, message: "Negative position (short) kept as given." });
    }

    const currency = text(get(r, "currency")).toUpperCase().slice(0, 10) || undefined;
    const account = text(get(r, "account")).slice(0, 100) || undefined;
    const key = `${account ?? ""}\u0000${ticker}`;
    const prev = merged.get(key);
    if (!prev) {
      merged.set(key, {
        ticker,
        ...(quantity !== undefined ? { quantity } : {}),
        ...(weight !== undefined ? { weight } : {}),
        ...(cost !== undefined ? { cost_basis: cost, costQty: quantity ?? 0 } : {}),
        ...(currency ? { currency } : {}),
        ...(account ? { account } : {}),
      });
      return;
    }
    warnings.push({ row, message: `${ticker} appears again${account ? ` in ${account}` : ""}; the rows are added together.` });
    if (quantity !== undefined) prev.quantity = (prev.quantity ?? 0) + quantity;
    if (weight !== undefined) prev.weight = (prev.weight ?? 0) + weight;
    if (cost !== undefined) {
      const q0 = prev.costQty ?? 0;
      const q1 = quantity ?? 0;
      prev.cost_basis = prev.cost_basis === undefined || q0 + q1 === 0 ? cost : (prev.cost_basis * q0 + cost * q1) / (q0 + q1);
      prev.costQty = q0 + q1;
    }
    if (currency && prev.currency && currency !== prev.currency) {
      warnings.push({ row, message: `${ticker} has two currencies; the first is kept.` });
    }
  });

  const holdings: Holding[] = [...merged.values()].map(({ costQty: _unused, ...h }) => h);
  if (holdings.length === 0) throw new Error("No holdings could be read from the selection.");
  if (holdings.every((h) => h.weight !== undefined)) {
    const sum = holdings.reduce((s, h) => s + (h.weight ?? 0), 0);
    if (Math.abs(sum - 1) > 0.005) {
      warnings.push({ row: 1, message: `Weights add up to ${(sum * 100).toFixed(1)}%, not 100%.` });
    }
  }

  return { schema_version: 1, source, as_of: new Date(asOfMs).toISOString(), holdings, warnings: warnings.slice(0, 100) };
}

/** A short summary for the preview. */
export function summarizeHoldings(p: HoldingsPayload): string {
  const accounts = new Set(p.holdings.map((h) => h.account ?? "")).size;
  const tickers = new Set(p.holdings.map((h) => h.ticker)).size;
  return `${p.holdings.length} holdings, ${tickers} tickers${accounts > 1 ? `, ${accounts} accounts` : ""}.`;
}
