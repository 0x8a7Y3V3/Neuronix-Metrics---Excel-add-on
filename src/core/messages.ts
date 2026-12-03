// Words shown in the status column, in formula results and in the pane for
// answers that are not plain data. They match the Google Sheets add-on.
import type { DatasetDef, Options } from "./datasets";
import { financials } from "./shapes";

/**
 * The text for a 404. A price range with no trading days says so; otherwise
 * the API's message (which suggests BRK-B for BRK.B), or for an older API
 * without one, the dash form of a dotted ticker.
 */
export function notFoundText(ticker: string, err: { code?: string; apiMessage?: string } = {}): string {
  if (err.code === "HISTORY_UNAVAILABLE") return "not found: no prices in this date range";
  if (err.apiMessage) return `not found: ${err.apiMessage.slice(0, 160)}`;
  if (ticker.includes(".")) return `not found: try ${ticker.replace(/\./g, "-")}`;
  return "not found";
}

/** True for annual financials, where an empty answer may mean the company files only quarterly. */
export function wantsAnnualFinancials(ds: DatasetDef, options: Options): boolean {
  return ds.id === "financials" && options.period !== "quarterly";
}

/** What an answer with no rows says, without the "ok (...)" around it. */
export function noRowsText(ds: DatasetDef, data: unknown, options: Options): string {
  if (ds.id !== "financials") return "no rows";
  const period = options.period === "quarterly" ? "quarterly" : "annual";
  const other = period === "annual" ? "quarterly" : "annual";
  if (financials(data, other).rows.length === 0) return "no statements";
  return period === "annual" ? "no annual statements; try Quarterly" : "no quarterly statements; try Annual";
}
