import type { DatasetDef, Options } from "./datasets";
import { parseTickers } from "./tickers";

/** Most tickers one import may ask for; protects the analyst's monthly units. */
export const MAX_TICKERS_PER_IMPORT = 200;
/** Requests a minute the pane allows itself, under the API's 120 a minute per key. */
export const REQUESTS_PER_MINUTE = 100;
/** What "Test and save" fetches: one company overview, 1 unit. */
export const CONNECTION_CHECK_PATH = "/companies/AAPL/";

export interface ImportPlan {
  dataset: DatasetDef;
  /** Checked options, as normalizeOptions returns them. */
  options: Options;
  tickers: string[];
  invalid: string[];
  duplicates: number;
  /** True when tickers were dropped because the list was over the cap. */
  truncated: boolean;
  requests: number;
  /** Estimated units if every request succeeds; failed requests cost nothing. */
  units: number;
  /** Rough lower bound in seconds, from the pacing limit. */
  seconds: number;
}

export function planImport(dataset: DatasetDef, input: string | readonly unknown[], options: Options): ImportPlan {
  const list = typeof input === "string" ? input : flatCells(input);
  const parsed = parseTickers(list, MAX_TICKERS_PER_IMPORT);
  const requests = parsed.tickers.length;
  return {
    dataset,
    options,
    tickers: parsed.tickers,
    invalid: parsed.invalid,
    duplicates: parsed.duplicates,
    truncated: parsed.truncated,
    requests,
    units: requests * dataset.unitsPerTicker,
    seconds: requests <= 1 ? 0 : Math.ceil(((requests - 1) * 60) / REQUESTS_PER_MINUTE),
  };
}

/** Cell values from a selection, as text, skipping empty cells. */
function flatCells(values: readonly unknown[]): string[] {
  const out: string[] = [];
  const walk = (v: unknown) => {
    if (Array.isArray(v)) v.forEach(walk);
    else if (v !== null && v !== undefined && v !== "") out.push(String(v));
  };
  walk(values);
  return out;
}

/** The one-line cost summary shown before Import. */
export function describeCost(plan: ImportPlan, unitsLeft?: number): string {
  if (plan.requests === 0) return "Add at least one ticker.";
  const what = `${plan.requests} ${plan.requests === 1 ? "ticker" : "tickers"}`;
  const cost = `up to ${plan.units.toLocaleString("en-US")} units`;
  const left = unitsLeft === undefined ? "" : `, ${unitsLeft.toLocaleString("en-US")} left`;
  return `${what}: ${cost}${left}.`;
}
