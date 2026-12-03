/**
 * The stock datasets the pane offers in version 1.
 *
 * Paths are placeholders written against the stub server used in tests. They
 * must be checked against the public OpenAPI file before the first live call
 * (milestone E2). Quotes and price history are left out on purpose until their
 * data terms are confirmed.
 */
export type DatasetShape = "record" | "list";

export interface DatasetSpec {
  id: string;
  label: string;
  /** Path under the API base path; {ticker} is replaced and URL-encoded. */
  path: string;
  /** "record": one row per ticker. "list": one row per item, many per ticker. */
  shape: DatasetShape;
  /** API units one request costs, when known. */
  unitsPerRequest?: number;
}

export const DATASETS: readonly DatasetSpec[] = [
  { id: "ratios", label: "Ratios", path: "/stocks/{ticker}/ratios", shape: "record", unitsPerRequest: 2 },
  { id: "valuation", label: "Valuation", path: "/stocks/{ticker}/valuation", shape: "record" },
  { id: "score", label: "Score", path: "/stocks/{ticker}/score", shape: "record", unitsPerRequest: 8 },
  { id: "financials", label: "Financials", path: "/stocks/{ticker}/financials", shape: "list", unitsPerRequest: 3 },
  { id: "forecasts", label: "Forecasts", path: "/stocks/{ticker}/forecasts", shape: "list" },
  { id: "news", label: "News", path: "/stocks/{ticker}/news", shape: "list" },
  { id: "sentiment", label: "Sentiment", path: "/stocks/{ticker}/sentiment", shape: "record" },
];

export function findDataset(id: string): DatasetSpec | undefined {
  return DATASETS.find((d) => d.id === id);
}
