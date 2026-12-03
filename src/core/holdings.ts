/**
 * Holdings for analysis. Neuronix Metrics has no holdings API yet, so this
 * module only reads, checks and shapes holdings into the payload a future
 * endpoint will take. The same format is used by the Google Sheets add-on.
 */
import { parseTickers } from "./tickers";

export interface Holding {
  ticker: string;
  quantity?: number;
  /** Share of the portfolio, 0 to 1. */
  weight?: number;
  cost_basis?: number;
  currency?: string;
  account?: string;
}

export interface HoldingsWarning {
  /** 1-based row in the selected range, header included; 0 for the whole list. */
  row: number;
  message: string;
}

export interface HoldingsPayload {
  schema_version: 1;
  source: "excel" | "sheets";
  as_of: string;
  holdings: Holding[];
  warnings: HoldingsWarning[];
}

/** What a future Neuronix holdings endpoint will plug into. */
export interface HoldingsAnalyzer {
  readonly available: boolean;
  analyze(payload: HoldingsPayload): Promise<unknown>;
}

/** The analyzer until the API exists: it says so and never calls anything. */
export const comingSoonAnalyzer: HoldingsAnalyzer = {
  available: false,
  analyze: async () => {
    throw new Error("Holdings analysis is coming soon to Neuronix Metrics.");
  },
};

type Column = "ticker" | "quantity" | "weight" | "cost_basis" | "currency" | "account";

const ALIASES: Record<Column, string[]> = {
  ticker: ["ticker", "symbol"],
  quantity: ["quantity", "shares", "qty"],
  weight: ["weight", "weight %", "weight%", "allocation", "allocation %", "pct"],
  cost_basis: ["cost_basis", "cost", "avg_cost", "average_cost"],
  currency: ["currency", "ccy"],
  account: ["account", "portfolio"],
};

/** The headers "Insert headers" writes; each matches a column above. */
export const HOLDINGS_HEADERS = ["Ticker", "Quantity", "Weight %", "Cost basis", "Currency", "Account"] as const;

/** Most rows read from a selection, header excluded. */
export const MAX_ROWS = 2000;
const WEIGHT_TOLERANCE = 0.005;

/** Trims, ignores case, and treats spaces, dashes and underscores the same. */
const norm = (s: string) => s.trim().toLowerCase().replace(/[\s_-]+/g, "_");

function columnFor(header: unknown): Column | undefined {
  const h = norm(String(header ?? ""));
  return (Object.keys(ALIASES) as Column[]).find((c) => ALIASES[c].some((a) => norm(a) === h));
}

function toNumber(v: unknown): number | undefined {
  if (typeof v === "number") return Number.isFinite(v) ? v : undefined;
  if (typeof v === "string" && v.trim() !== "") {
    const n = Number(v.replace(/[,%\s]/g, ""));
    return Number.isFinite(n) ? n : undefined;
  }
  return undefined;
}

/**
 * Reads holdings from a range of cell values whose first row is a header.
 * Blank rows are skipped quietly; other dropped rows get a warning with their
 * 1-based row number in the range, the header being row 1.
 */
export function readHoldings(values: readonly unknown[][], source: HoldingsPayload["source"], now: Date): HoldingsPayload {
  const warnings: HoldingsWarning[] = [];
  const header = values[0] ?? [];
  const cols = new Map<Column, number>();
  const percentHeader = new Set<number>();
  header.forEach((h, i) => {
    const c = columnFor(h);
    if (c && !cols.has(c)) cols.set(c, i);
    if (c === "weight" && String(h).includes("%")) percentHeader.add(i);
  });

  const empty = (): HoldingsPayload => ({ schema_version: 1, source, as_of: now.toISOString(), holdings: [], warnings });
  if (!cols.has("ticker")) {
    warnings.push({ row: 1, message: "Select a range whose first row has a Ticker column." });
    return empty();
  }
  if (!cols.has("quantity") && !cols.has("weight")) {
    warnings.push({ row: 1, message: "Add a Quantity or a Weight column." });
    return empty();
  }

  const byKey = new Map<string, Holding>();
  const weightCol = cols.get("weight");
  const percentWeights = weightCol !== undefined && (percentHeader.has(weightCol) || values.slice(1).some((r) => (toNumber(r[weightCol]) ?? 0) > 1));

  if (values.length - 1 > MAX_ROWS) {
    warnings.push({ row: 0, message: `Only the first ${MAX_ROWS.toLocaleString("en-US")} rows are read.` });
  }
  for (let i = 1; i < Math.min(values.length, MAX_ROWS + 1); i++) {
    const row = values[i]!;
    const rowNo = i + 1;
    if (row.every((v) => v === null || v === undefined || String(v).trim() === "")) continue;
    const get = (c: Column) => (cols.has(c) ? row[cols.get(c)!] : undefined);
    const rawTicker = String(get("ticker") ?? "").trim();
    if (!rawTicker) {
      warnings.push({ row: rowNo, message: "No ticker; row skipped." });
      continue;
    }
    // One cell, one ticker: "BRK B" or "AAPL, MSFT" is not read as a holding.
    const parsed = parseTickers(rawTicker);
    if (parsed.tickers.length !== 1 || parsed.invalid.length > 0 || /[\s,;]/.test(rawTicker)) {
      warnings.push({ row: rowNo, message: `"${rawTicker}" is not a ticker; row skipped.` });
      continue;
    }
    const ticker = parsed.tickers[0]!;
    const quantity = toNumber(get("quantity"));
    let weight = toNumber(get("weight"));
    if (weight !== undefined && percentWeights) weight /= 100;
    if (quantity === undefined && weight === undefined) {
      warnings.push({ row: rowNo, message: `${ticker} has no quantity or weight; row skipped.` });
      continue;
    }
    if ((quantity ?? 0) < 0 || (weight ?? 0) < 0) {
      warnings.push({ row: rowNo, message: `${ticker} has a negative quantity or weight (a short position).` });
    }
    const cost = toNumber(get("cost_basis"));
    const currency = String(get("currency") ?? "").trim().toUpperCase();
    const account = String(get("account") ?? "").trim();

    const key = `${account}|${ticker}`;
    const prev = byKey.get(key);
    if (prev) {
      warnings.push({ row: rowNo, message: `${ticker} appears again${account ? ` in ${account}` : ""}; the rows were added together.` });
      if (quantity !== undefined) prev.quantity = (prev.quantity ?? 0) + quantity;
      if (weight !== undefined) prev.weight = (prev.weight ?? 0) + weight;
      continue;
    }
    const h: Holding = { ticker };
    if (quantity !== undefined) h.quantity = quantity;
    if (weight !== undefined) h.weight = weight;
    if (cost !== undefined) h.cost_basis = cost;
    if (/^[A-Z]{3}$/.test(currency)) h.currency = currency;
    if (account) h.account = account;
    byKey.set(key, h);
  }

  const holdings = [...byKey.values()];
  if (holdings.length === 0) warnings.push({ row: 0, message: "No holdings found in the selection." });
  const weights = holdings.map((h) => h.weight).filter((w): w is number => w !== undefined);
  if (weights.length === holdings.length && holdings.length > 0) {
    const sum = weights.reduce((a, b) => a + b, 0);
    if (Math.abs(sum - 1) > WEIGHT_TOLERANCE) {
      warnings.push({ row: 0, message: `Weights add up to ${(sum * 100).toFixed(1)}%, not 100%.` });
    }
  }
  return { schema_version: 1, source, as_of: now.toISOString(), holdings, warnings };
}

/** A one-line summary for the pane. */
export function describeHoldings(p: HoldingsPayload): string {
  const n = p.holdings.length;
  if (n === 0) return "No holdings read.";
  const accounts = new Set(p.holdings.map((h) => h.account ?? "")).size;
  const acc = accounts > 1 ? ` in ${accounts} accounts` : "";
  const w = p.warnings.length ? `, ${p.warnings.length} ${p.warnings.length === 1 ? "note" : "notes"}` : "";
  return `${n} ${n === 1 ? "holding" : "holdings"}${acc}${w}.`;
}
