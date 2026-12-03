/**
 * A made-up Neuronix API for the browser tests. It answers the way API v1 is
 * documented to, including the CORS headers the live API must send before the
 * add-in can work in real Excel.
 */
import type { Route } from "@playwright/test";

export const PANE_ORIGIN = "https://addin.example.com";
export const API_ORIGIN = "https://api.example.com";
export const TEST_KEY = "e2e-test-key";

const CORS = {
  "Access-Control-Allow-Origin": PANE_ORIGIN,
  "Access-Control-Allow-Headers": "Authorization, Accept",
  "Access-Control-Allow-Methods": "GET",
  "Access-Control-Expose-Headers":
    "Retry-After, X-Neuronix-Units-Charged, X-Neuronix-Quota-Remaining, X-Neuronix-Quota-Reset",
  "Access-Control-Max-Age": "600",
  Vary: "Origin",
};

const PE: Record<string, number> = { AAPL: 28.1, MSFT: 33.4, NVDA: 51.2 };

const ratios = (ticker: string) => ({
  ticker,
  currency: "USD",
  ratios: [
    { key: "pe_ratio", label: "P/E", value: PE[ticker] },
    { key: "gross_margin", label: "Gross margin", value: 0.5 },
  ],
  health_history: [{ year: 2025, value: 1 }],
});

/** Made-up statements: one annual and two quarterly periods. */
const financials = (ticker: string) => ({
  ticker,
  annual: [{ statement: "income", metrics: [{ key: "revenue", observations: [{ period_end: "2025-09-27", fiscal_year: 2025, fiscal_period: "FY", value: 400 }] }] }],
  quarterly: [
    {
      statement: "income",
      metrics: [
        {
          key: "revenue",
          observations: [
            { period_end: "2025-12-27", fiscal_year: 2026, fiscal_period: "Q1", value: 120 },
            { period_end: "2025-09-27", fiscal_year: 2025, fiscal_period: "Q4", value: 100 },
          ],
        },
      ],
    },
  ],
});

/** Made-up daily prices; like the API, end is not included. */
function history(ticker: string, start: string, end: string) {
  const observations = [];
  for (let d = Date.parse(start); d < Date.parse(end); d += 86_400_000) {
    const date = new Date(d).toISOString().slice(0, 10);
    observations.push({ date, open: 10, high: 11, low: 9, close: 10.5, adjusted_close: 10.5, volume: 1000 });
  }
  return { ticker, currency: "USD", stale: false, observations };
}

export function createStubApi() {
  let remaining = 10_000;
  const seen: { path: string; query: string; auth: string | undefined }[] = [];

  const handler = async (route: Route) => {
    const req = route.request();
    if (req.method() === "OPTIONS") return route.fulfill({ status: 204, headers: CORS });
    const url = new URL(req.url());
    const auth = req.headers()["authorization"];
    seen.push({ path: url.pathname, query: url.search, auth });
    const json = (status: number, body: unknown, extra: Record<string, string> = {}) =>
      route.fulfill({ status, headers: { ...CORS, "Content-Type": "application/json", ...extra }, body: JSON.stringify(body) });

    if (auth !== `Bearer ${TEST_KEY}`) {
      return json(401, { schema_version: 1, error: { code: "AUTHENTICATION_REQUIRED", message: "No valid key.", retryable: false }, meta: {} });
    }
    const notFound = () =>
      json(404, { schema_version: 1, error: { code: "NOT_FOUND", message: "Unknown ticker.", retryable: false }, meta: {} });
    const q = url.searchParams;
    let data: unknown;
    let units = 2;
    const company = /^\/api\/v1\/companies\/([^/]+)\/(?:(ratios|financials)\/)?$/.exec(url.pathname);
    if (company && PE[company[1]!] !== undefined) {
      const t = company[1]!;
      data = company[2] === "ratios" ? ratios(t) : company[2] === "financials" ? financials(t) : { ticker: t, name: "Made-up Inc." };
      units = company[2] === "financials" ? 3 : company[2] ? 2 : 1;
    } else if (url.pathname === "/api/v1/market/quote/" && PE[q.get("ticker") ?? ""] !== undefined) {
      data = { ticker: q.get("ticker"), price: 231.5, currency: "USD", observed_at: "2026-12-03T15:59:00Z" };
      units = 1;
    } else if (url.pathname === "/api/v1/market/history/" && PE[q.get("ticker") ?? ""] !== undefined) {
      data = history(q.get("ticker")!, q.get("start")!, q.get("end")!);
    } else {
      return notFound();
    }
    remaining -= units;
    return json(
      200,
      { schema_version: 1, data, meta: {} },
      {
        "X-Neuronix-Units-Charged": String(units),
        "X-Neuronix-Quota-Remaining": String(remaining),
        "X-Neuronix-Quota-Reset": "2027-01-01T00:00:00Z",
      },
    );
  };
  return { handler, seen };
}
