import { describe, expect, it } from "vitest";
import { NeuronixClient, type FetchLike } from "../src/core/client";
import type { Clock } from "../src/core/pacer";
import { FormulaError, FormulaService, toValue } from "../src/functions/service";
import { excelSerial } from "../src/core/shape";

const config = { apiOrigin: "https://api.example.com", apiBasePath: "/api/v1", authHeader: "Authorization", authScheme: "Bearer", holdingsAnalysis: false };

function setup(opts: { key?: string | null; status?: (url: string) => number } = {}) {
  let t = 0;
  const clock: Clock = { now: () => t, sleep: async (ms) => void (t += ms) };
  const calls: string[] = [];
  const fetch: FetchLike = async (url) => {
    calls.push(url);
    const status = opts.status?.(url) ?? 200;
    const body =
      status !== 200
        ? { schema_version: 1, error: { code: status === 401 ? "AUTHENTICATION_REQUIRED" : "NOT_FOUND", message: "x", retryable: false } }
        : url.includes("/market/quote/")
          ? { schema_version: 1, data: { ticker: "AAPL", price: 231.5, currency: "USD", observed_at: "2026-12-03T15:59:00Z" } }
          : { schema_version: 1, data: { ticker: "AAPL", currency: "USD", ratios: [{ key: "pe_ratio", value: 28.1 }, { key: "ROE", value: 1.5 }] } };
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
    expect(await service.get("aapl", "pe_ratio")).toBe(28.1);
    expect(calls).toEqual(["https://api.example.com/api/v1/companies/AAPL/ratios/"]);
  });

  it("finds fields regardless of case", async () => {
    expect(await setup().service.get("AAPL", "roe")).toBe(1.5);
  });

  it("reads the quote dataset and returns times as Excel dates", async () => {
    const { service } = setup();
    expect(await service.get("AAPL", "price", "quote")).toBe(231.5);
    expect(await service.get("AAPL", "observed_at", "QUOTE")).toBeCloseTo(excelSerial("2026-12-03T15:59:00Z"));
  });

  it("fetches each ticker and dataset once while the cache holds", async () => {
    const { service, calls, advance } = setup();
    await Promise.all([service.get("AAPL", "pe_ratio"), service.get("AAPL", "roe"), service.get("AAPL", "currency")]);
    expect(calls).toHaveLength(1);
    advance(3_600_001);
    await service.get("AAPL", "pe_ratio");
    expect(calls).toHaveLength(2);
  });

  it("explains bad arguments", async () => {
    const { service } = setup();
    await expect(service.get("", "pe_ratio")).rejects.toThrow("Give one ticker");
    await expect(service.get("AAPL MSFT", "pe_ratio")).rejects.toThrow("Give one ticker");
    await expect(service.get("AAPL", "")).rejects.toThrow("Give a field name");
    await expect(service.get("AAPL", "pe_ratio", "history")).rejects.toThrow("Dataset must be one of: ratios, valuation, sentiment, research, quote.");
    await expect(service.get("AAPL", "nope")).rejects.toThrow('Ratios has no field "nope". Try: currency, pe_ratio, ROE.');
  });

  it("asks for a key when none is saved, without calling the API", async () => {
    const { service, calls } = setup({ key: null });
    const err = await service.get("AAPL", "pe_ratio").catch((e: unknown) => e);
    expect(err).toBeInstanceOf(FormulaError);
    expect((err as FormulaError).message).toBe("Connect your API key in the Neuronix Metrics pane.");
    expect(calls).toHaveLength(0);
  });

  it("turns API errors into cell errors and keeps them only briefly", async () => {
    const { service, calls, advance } = setup({ status: (u) => (u.includes("/ZZZZ/") ? 404 : 200) });
    await expect(service.get("ZZZZ", "pe_ratio")).rejects.toMatchObject({ kind: "invalid", message: "Not found." });
    await expect(service.get("ZZZZ", "pe_ratio")).rejects.toThrow("Not found.");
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

  it("converts values for cells", () => {
    expect(toValue(null)).toBe("");
    expect(toValue(["a", 1])).toBe("a; 1");
    expect(toValue({ a: 1 })).toBe('{"a":1}');
    expect(toValue("2026-01-02")).toBe(excelSerial("2026-01-02"));
    expect(toValue("=1+1")).toBe("=1+1");
  });
});
