// API answers seen in the live test: unknown and dotted tickers,
// empty price ranges, financials without annual figures, and calls with no answer.
import { describe, expect, it } from "vitest";
import { NeuronixClient, type FetchLike } from "../src/core/client";
import { getDataset } from "../src/core/datasets";
import { runImport } from "../src/core/importer";
import { noRowsText, notFoundText } from "../src/core/messages";
import type { Clock } from "../src/core/pacer";
import { planImport } from "../src/core/plan";
import { shapeTable } from "../src/core/shape";
import { FormulaService } from "../src/functions/service";

const config = { apiOrigin: "https://api.example.com", apiBasePath: "/api/v1", authHeader: "Authorization", authScheme: "Bearer", holdingsAnalysis: false };
const clock = (): Clock => {
  let t = Date.UTC(2026, 11, 3, 12);
  return { now: () => t, sleep: async (ms) => void (t += ms) };
};
type Reply = { status: number; body: unknown; units?: number };
function api(handler: (url: URL) => Reply) {
  const calls: string[] = [];
  const fetch: FetchLike = async (url) => {
    calls.push(url);
    const r = handler(new URL(url));
    const headers = new Map([["x-neuronix-units-charged", String(r.units ?? 0)]]);
    return { status: r.status, headers: { get: (n: string) => headers.get(n.toLowerCase()) ?? null }, text: async () => JSON.stringify(r.body) };
  };
  return { fetch, calls };
}
const notFound = (code: string, message?: string): Reply => ({
  status: 404,
  body: { schema_version: 1, error: { code, ...(message ? { message } : {}), retryable: false }, meta: {} },
});
const fin = (annual: unknown[], quarterly: unknown[]) => ({ schema_version: 1, data: { ticker: "X", annual, quarterly } });
const income = (end: string) => [{ statement: "income", metrics: [{ key: "revenue", observations: [{ period_end: end, fiscal_year: 2026, fiscal_period: "Q1", value: 5 }] }] }];

describe("not found", () => {
  it("shows the API's message, or the dash form of a dotted ticker", () => {
    expect(notFoundText("BRK.B", { code: "TICKER_NOT_FOUND", apiMessage: "Unknown ticker BRK.B. Try BRK-B." })).toBe(
      "not found: Unknown ticker BRK.B. Try BRK-B.",
    );
    expect(notFoundText("BRK.B", { code: "NOT_FOUND" })).toBe("not found: try BRK-B");
    expect(notFoundText("ZZZZ")).toBe("not found");
    expect(notFoundText("AAPL", { code: "HISTORY_UNAVAILABLE", apiMessage: "x" })).toBe("not found: no prices in this date range");
    expect(notFoundText("X", { apiMessage: "y".repeat(300) })).toHaveLength("not found: ".length + 160);
  });

  it("is not retried, costs nothing, and lands in the status column", async () => {
    const { fetch, calls } = api((u) => (u.searchParams.get("ticker") === "BRK.B" ? notFound("TICKER_NOT_FOUND", "Try BRK-B.") : notFound("HISTORY_UNAVAILABLE", "none")));
    const client = new NeuronixClient(config, "fake-key", { fetch, clock: clock(), maxRetries: 3 });
    const history = getDataset("history");
    const opts = { start: "2026-01-03", end: "2026-01-04" };
    const out = await runImport(planImport(history, "BRK.B AAPL", opts), client, { clock: clock() });
    expect(calls).toHaveLength(2);
    expect(out.unitsCharged).toBe(0);
    expect(shapeTable(history, out.results, opts).rows.map((r) => r.slice(0, 2))).toEqual([
      ["BRK.B", "not found: Try BRK-B."],
      ["AAPL", "not found: no prices in this date range"],
    ]);
  });

  it("shows the same text in formulas", async () => {
    const { fetch } = api(() => notFound("TICKER_NOT_FOUND", "Try BRK-B."));
    const service = new FormulaService({ getKey: async () => "k", makeClient: (k) => new NeuronixClient(config, k, { fetch, clock: clock() }), clock: clock() });
    expect(await service.get([["BRK.B"], ["AAPL"]], "pe_ratio")).toEqual([["#N/A: not found: Try BRK-B."], ["#N/A: not found: Try BRK-B."]]);
    await expect(service.get("BRK.B", "pe_ratio")).rejects.toThrow("not found: Try BRK-B.");
  });
});

describe("financials without statements for the chosen period", () => {
  const ds = getDataset("financials");
  it("says which period to try instead", () => {
    expect(noRowsText(ds, fin([], income("2025-12-27")), { period: "annual" })).toBe("no annual statements; try Quarterly");
    expect(noRowsText(ds, fin(income("2025-09-27"), []), { period: "quarterly" })).toBe("no quarterly statements; try Annual");
    expect(noRowsText(ds, fin([], []), { period: "annual" })).toBe("no statements");
    expect(noRowsText(getDataset("news"), {}, {})).toBe("no rows");
  });

  it("writes the note in the status column and in NEURONIX.TABLE", async () => {
    const data = fin([], income("2025-12-27"));
    const t = shapeTable(ds, [{ ticker: "X", ok: true, data }], { period: "annual" });
    expect(t.rows).toEqual([["X", "ok (no annual statements; try Quarterly)"]]);
    const { fetch } = api(() => ({ status: 200, body: data, units: 0 }));
    const service = new FormulaService({ getKey: async () => "k", makeClient: (k) => new NeuronixClient(config, k, { fetch, clock: clock() }), clock: clock() });
    expect(await service.table("X", "financials")).toEqual([["no annual statements; try Quarterly"]]);
  });

  it("reads units used from the answer's header, so these cost 0", async () => {
    const { fetch } = api(() => ({ status: 200, body: fin([], []), units: 0 }));
    const client = new NeuronixClient(config, "fake-key", { fetch, clock: clock() });
    const out = await runImport(planImport(ds, "X", { period: "annual" }), client, { clock: clock() });
    expect(out.unitsCharged).toBe(0);
  });
});

describe("no answer", () => {
  it("is never sent again, since the API may already have counted it", async () => {
    let calls = 0;
    const fetch: FetchLike = async () => {
      calls++;
      throw new Error("connection reset");
    };
    const client = new NeuronixClient(config, "fake-key", { fetch, clock: clock(), maxRetries: 3 });
    await expect(client.fetchPath("/companies/AAPL/ratios/")).rejects.toMatchObject({ kind: "network" });
    expect(calls).toBe(1);
  });
});
