import type { DatasetSpec } from "./datasets";
import { parseTickers } from "./tickers";

/** Most tickers one import may ask for; protects the analyst's monthly units. */
export const MAX_TICKERS_PER_IMPORT = 200;
/** Requests a minute the pane allows itself, under the API's 120 a minute per key. */
export const REQUESTS_PER_MINUTE = 100;

export interface ImportPlan {
  dataset: DatasetSpec;
  tickers: string[];
  invalid: string[];
  duplicates: number;
  /** Tickers dropped because the list was over the cap. */
  overCap: number;
  requests: number;
  /** Estimated units, or undefined when the dataset's price is not known. */
  units?: number;
  /** Rough lower bound in seconds, from the pacing limit. */
  seconds: number;
}

export function planImport(dataset: DatasetSpec, input: string | readonly unknown[]): ImportPlan {
  const parsed = parseTickers(input);
  const tickers = parsed.tickers.slice(0, MAX_TICKERS_PER_IMPORT);
  const requests = tickers.length;
  return {
    dataset,
    tickers,
    invalid: parsed.invalid,
    duplicates: parsed.duplicates,
    overCap: parsed.tickers.length - tickers.length,
    requests,
    units: dataset.unitsPerRequest === undefined ? undefined : requests * dataset.unitsPerRequest,
    seconds: requests <= 1 ? 0 : Math.ceil(((requests - 1) * 60) / REQUESTS_PER_MINUTE),
  };
}

/** The one-line cost summary shown before Import. */
export function describeCost(plan: ImportPlan, unitsLeft?: number): string {
  if (plan.requests === 0) return "Add at least one ticker.";
  const what = `${plan.requests} ${plan.requests === 1 ? "ticker" : "tickers"}`;
  const cost =
    plan.units === undefined
      ? `the unit price of ${plan.dataset.label} is not known yet`
      : `about ${plan.units.toLocaleString("en-US")} units`;
  const left = unitsLeft === undefined ? "" : `, ${unitsLeft.toLocaleString("en-US")} left`;
  return `${what}: ${cost}${left}.`;
}
