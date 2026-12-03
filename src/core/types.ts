// Kept in step with the Google Sheets add-on's src/core/types.ts (Cell and DatasetId only).

export type Cell = string | number | boolean | null;

export type DatasetId =
  | "quote"
  | "history"
  | "overview"
  | "ratios"
  | "financials"
  | "valuation"
  | "valuation-v2"
  | "score"
  | "forecast"
  | "fundamental-forecast"
  | "news"
  | "sentiment"
  | "research";
