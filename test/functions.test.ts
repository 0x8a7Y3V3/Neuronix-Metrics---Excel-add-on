import { describe, expect, it } from "vitest";
import { NeuronixClient, type FetchLike } from "../src/core/client";
import type { Clock } from "../src/core/pacer";
import { FormulaError, FormulaService, serialToIso } from "../src/functions/service";
import { excelSerial } from "../src/core/shape";

const config = { apiOrigin: "https://api.example.com", apiBasePath: "/api/v1", authHeader: "Authorization", authScheme: "Bearer", holdingsAnalysis: false };
const BASE = "https://api.example.com/api/v1";

function bodyFor(url: string): unknown {
  const u = new URL(url);
  if (u.pathname.endsWith("/market/quote/")) {
    return { ticker: u.searchParams.get("ticker"), price: 231.5, currency: "USD", observed_at: "2026-12-03T15:59:00Z" };
  }
  if (u.pathname.endsWith("/market/history/")) {
    return { ticker: "AAPL", observations: [{ date: "2026-01-02", close: 1 }, { date: "2026-01-05", close: 2 }, { date: "2026-01-06", close: 3 }] };
  }
  if (u.pathname.endsWith("/financials/")) {
    return {
      annual: [{ statement: "income", metrics: [{ key: "revenue", observations: [{ period_end: "2025-09-27", value: 416 }] }] }],
      quarterly: [{ statement: "income", metrics: [{ key: "revenue", observations: [{ period_end: "2025-12-27", value: 120 }] }] }],
    };
  }
  if (u.pathname.endsWith("/sentiment/")) return { company: { current: { score: 0.4 } }, market: { current: { score: 0.1 } } };
  return { ticker: "X", currency: "USD", ratios: [{ key: "pe_ratio", value: 28.1 }, { key: "ROE", value: 1.5 }] };
}

function setup(opts: { key?: string | null; status?: (url: string) => number } = {}) {
  let t = Date.UTC(2026, 11, 3, 12);
  const clock: Clock = { now: () => t, sleep: async (ms) => void (t += ms) };
  const calls: string[] = [];
  const fetch: FetchLike = async (url) => {
    calls.push(url);
    const status = opts.status?.(url) ?? 200;
    const body =
      status !== 200
        ? { schema_version: 1, error: { code: status === 401 ? "AUTHENTICATION_REQUIRED" : "NOT_FOUND", message: "x", retryable: false } }
        : { schema_version: 1, data: bodyFor(url) };
    return { status, headers: { get: () => null }, text: async () => JSON.stringify(body) };
  };
  let key: string | null = opts.key === undefined ? "fake-key" : opts.key;
  const service = new FormulaService({
    getKey: async () => key,
    makeClient: (k) => new NeuronixClient(config, k, { fetch, clock, maxRetries: 0 }),
    clock,
  });
  return { service, calls, advance: (ms: number) => void (t += ms), setKey: (k: string | null) => (key = k) };
}

describe("=NEURONIX.GET", () => {
  it("returns a ratio, with ratios as the default dataset", async () => {
    const { service, calls } = setup();
    expect(await service.get("aapl", "pe_ratio")).toEqual([[28.1]]);
    expect(calls).toEqual([`${BASE}/companies/AAPL/ratios/`]);
  });

  it("finds fields regardless of case, or by the last part of a dotted name", async () => {
    const { service } = setup();
    expect(await service.get([["AAPL"]], "roe")).toEqual([[1.5]]);
    expect(await service.get("AAPL", "company.current.score", "sentiment")).toEqual([[0.4]]);
  });

  it("uses the quote for price fields, and returns times as text like the Sheets add-on", async () => {
    const { service, calls } = setup();
    expect(await service.get("AAPL", "price")).toEqual([[231.5]]);
    expect(await service.get("AAPL", "observed_at", "QUOTE")).toEqual([["2026-12-03T15:59:00Z"]]);
    expect(calls).toEqual([`${BASE}/market/quote/?ticker=AAPL`]);
  });

  it("gives one value per ticker for a range, with reasons in cells that failed", async () => {
    const { service, calls } = setup({ status: (u) => (u.includes("/ZZZZ/") ? 404 : 200) });
    const out = await service.get([["AAPL", "MSFT"], ["ZZZZ", ""], ["a b", "aapl"]], "pe_ratio");
    expect(out).toEqual([
      [28.1, 28.1],
      ["#N/A: not found: x", ""],
      ["#N/A: not a ticker", 28.1],
    ]);
    expect(calls).toHaveLength(3);
  });

  it("caps a range at 50 tickers", async () => {
    const many = Array.from({ length: 51 }, (_, i) => [`T${i}`]);
    await expect(setup().service.get(many, "pe_ratio")).rejects.toThrow("At most 50 tickers per formula.");
  });

  it("fetches each ticker and dataset once while the cache holds", async () => {
    const { service, calls, advance } = setup();
    await Promise.all([service.get("AAPL", "pe_ratio"), service.get("AAPL", "roe"), service.get("aapl", "PE_RATIO")]);
    expect(calls).toHaveLength(1);
    advance(6 * 3_600_000 + 1);
    await service.get("AAPL", "pe_ratio");
    expect(calls).toHaveLength(2);
  });

  it("explains bad arguments", async () => {
    const { service } = setup();
    await expect(service.get("a b", "pe_ratio")).rejects.toThrow('"a b" is not a ticker.');
    await expect(service.get("AAPL", "")).rejects.toThrow("Name a field");
    await expect(service.get("AAPL", "close", "history")).rejects.toThrow("Price history has many rows per ticker; use NEURONIX.TABLE.");
    await expect(service.get("AAPL", "x", "nope")).rejects.toThrow('Unknown dataset "nope".');
    await expect(service.get("AAPL", "nope")).rejects.toThrow('Ratios has no field "nope". Try: ticker, currency, pe_ratio, ROE');
  });

  it("returns blanks for an empty range", async () => {
    expect(await setup().service.get([[""], [""]], "pe_ratio")).toEqual([[""], [""]]);
  });

  it("asks for a key when none is saved, without calling the API", async () => {
    const { service, calls } = setup({ key: null });
    const err = await service.get("AAPL", "pe_ratio").catch((e: unknown) => e);
    expect(err).toBeInstanceOf(FormulaError);
    expect((err as FormulaError).message).toBe("Connect your API key in the Neuronix Metrics pane.");
    expect(calls).toHaveLength(0);
  });

  it("stops on a rejected key, even in a range", async () => {
    const { service } = setup({ status: () => 401 });
    await expect(service.get([["AAPL"], ["MSFT"]], "pe_ratio")).rejects.toMatchObject({ kind: "unavailable", message: "The API key was not accepted." });
  });

  it("turns API errors into cell errors and keeps them only briefly", async () => {
    const { service, calls, advance } = setup({ status: (u) => (u.includes("/ZZZZ/") ? 404 : 200) });
    await expect(service.get("ZZZZ", "pe_ratio")).rejects.toMatchObject({ kind: "unavailable", message: "not found: x" });
    await expect(service.get("ZZZZ", "pe_ratio")).rejects.toThrow("not found");
    expect(calls).toHaveLength(1);
    advance(61_000);
    await expect(service.get("ZZZZ", "pe_ratio")).rejects.toThrow();
    expect(calls).toHaveLength(2);
  });

  it("starts over when the key changes", async () => {
    const { service, calls, setKey } = setup();
    await service.get("AAPL", "pe_ratio");
    setKey("another-fake-key");
    await service.get("AAPL", "pe_ratio");
    expect(calls).toHaveLength(2);
  });
});

describe("=NEURONIX.TABLE and =NEURONIX.HISTORY", () => {
  it("spills a dataset with its header, taking the dataset's options in order", async () => {
    const { service, calls } = setup();
    expect(await service.table("AAPL", "financials")).toEqual([
      ["period_end", "fiscal_year", "fiscal_period", "revenue"],
      ["2025-09-27", "", "", 416],
    ]);
    expect(await service.table("AAPL", "financials", "quarterly")).toEqual([
      ["period_end", "fiscal_year", "fiscal_period", "revenue"],
      ["2025-12-27", "", "", 120],
    ]);
    // The period is a view: both answers come from one call.
    expect(calls).toEqual([`${BASE}/companies/AAPL/financials/`]);
  });

  it("checks options like the pane does", async () => {
    const { service } = setup();
    await expect(service.table("AAPL", "financials", "monthly")).rejects.toThrow('"monthly" is not a choice for "Periods"');
    await expect(service.table("AAPL MSFT", "ratios")).rejects.toThrow("is not a ticker");
  });

  it("gives daily prices with both days included, from text or date cells", async () => {
    const { service, calls } = setup();
    const out = await service.history("AAPL", "2026-01-01", excelSerial("2026-01-05"));
    expect(out).toEqual([
      ["date", "close"],
      ["2026-01-02", 1],
      ["2026-01-05", 2],
    ]);
    expect(calls).toEqual([`${BASE}/market/history/?ticker=AAPL&start=2026-01-01&end=2026-01-06`]);
  });

  it("defaults history to the last year", async () => {
    const { service, calls } = setup();
    await service.history("AAPL");
    expect(calls).toEqual([`${BASE}/market/history/?ticker=AAPL&start=2025-12-03&end=2026-12-04`]);
  });

  it("reads Excel date serials", () => {
    expect(serialToIso(excelSerial("2026-01-05"))).toBe("2026-01-05");
    expect(serialToIso(25_569)).toBe("1970-01-01");
  });
});
