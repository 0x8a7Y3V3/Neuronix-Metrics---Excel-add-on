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

const MADE_UP: Record<string, { pe_ratio: number; margins: { gross: number }; as_of: string }> = {
  AAPL: { pe_ratio: 28.1, margins: { gross: 0.46 }, as_of: "2026-11-28" },
  MSFT: { pe_ratio: 33.4, margins: { gross: 0.69 }, as_of: "2026-11-28" },
  NVDA: { pe_ratio: 51.2, margins: { gross: 0.75 }, as_of: "2026-11-28" },
};

export function createStubApi() {
  let remaining = 10_000;
  const seen: { path: string; auth: string | undefined }[] = [];

  const handler = async (route: Route) => {
    const req = route.request();
    if (req.method() === "OPTIONS") return route.fulfill({ status: 204, headers: CORS });
    const url = new URL(req.url());
    const auth = req.headers()["authorization"];
    seen.push({ path: url.pathname, auth });
    const json = (status: number, body: unknown, extra: Record<string, string> = {}) =>
      route.fulfill({ status, headers: { ...CORS, "Content-Type": "application/json", ...extra }, body: JSON.stringify(body) });

    if (auth !== `Bearer ${TEST_KEY}`) {
      return json(401, { schema_version: 1, error: { code: "AUTHENTICATION_REQUIRED", message: "No valid key.", retryable: false }, meta: {} });
    }
    const m = /^\/api\/v1\/stocks\/([^/]+)\/ratios$/.exec(url.pathname);
    const data = m ? MADE_UP[decodeURIComponent(m[1]!)] : undefined;
    if (!data) {
      return json(404, { schema_version: 1, error: { code: "NOT_FOUND", message: "Unknown ticker.", retryable: false }, meta: {} });
    }
    remaining -= 2;
    return json(
      200,
      { schema_version: 1, data, meta: {} },
      {
        "X-Neuronix-Units-Charged": "2",
        "X-Neuronix-Quota-Remaining": String(remaining),
        "X-Neuronix-Quota-Reset": "2027-01-01T00:00:00Z",
      },
    );
  };
  return { handler, seen };
}
