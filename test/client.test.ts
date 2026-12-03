import { describe, expect, it } from "vitest";
import { ApiError, DEFAULT_TIMEOUT_MS, NeuronixClient, type FetchLike } from "../src/core/client";
import type { RuntimeConfig } from "../src/core/config";
import { getDataset } from "../src/core/datasets";
import { runImport } from "../src/core/importer";
import { planImport } from "../src/core/plan";
import type { Clock } from "../src/core/pacer";

const config: RuntimeConfig = {
  apiOrigin: "https://api.example.com",
  apiBasePath: "/api/v1",
  authHeader: "Authorization",
  authScheme: "Bearer",
  holdingsAnalysis: false,
};
const ratios = getDataset("ratios");
const FAKE_KEY = "fake-key-for-tests";

interface Reply {
  status: number;
  body?: unknown;
  headers?: Record<string, string>;
}

function fakeFetch(handler: (url: string) => Reply | Promise<Reply>) {
  const calls: { url: string; headers: Record<string, string> }[] = [];
  const fetch: FetchLike = async (url, init) => {
    calls.push({ url, headers: init.headers });
    const r = await handler(url);
    const headers = new Map(Object.entries(r.headers ?? {}).map(([k, v]) => [k.toLowerCase(), v]));
    return {
      status: r.status,
      headers: { get: (name: string) => headers.get(name.toLowerCase()) ?? null },
      text: async () => (r.body === undefined ? "" : JSON.stringify(r.body)),
    };
  };
  return { fetch, calls };
}

function fakeClock(): Clock & { slept: number[] } {
  let t = 0;
  const slept: number[] = [];
  return { slept, now: () => t, sleep: async (ms) => { slept.push(ms); t += ms; } };
}

const ok = (data: unknown, units = 2): Reply => ({
  status: 200,
  body: { schema_version: 1, data, meta: {} },
  headers: { "X-Neuronix-Units-Charged": String(units), "X-Neuronix-Quota-Remaining": "9990", "X-Neuronix-Quota-Reset": "2027-01-01T00:00:00Z" },
});
const apiError = (status: number, code: string, extra: Record<string, unknown> = {}, headers: Record<string, string> = {}): Reply => ({
  status,
  body: { schema_version: 1, error: { code, message: "from the server", retryable: false, ...extra }, meta: {} },
  headers,
});

describe("NeuronixClient", () => {
  it("waits longer than the API's own deadline by default", () => {
    expect(DEFAULT_TIMEOUT_MS).toBeGreaterThanOrEqual(180_000);
  });

  it("never sends a timed-out request again", async () => {
    let calls = 0;
    const fetch: FetchLike = (_url, init) => {
      calls++;
      return new Promise((_resolve, reject) => init.signal?.addEventListener("abort", () => reject(new Error("aborted"))));
    };
    const client = new NeuronixClient(config, FAKE_KEY, { fetch, clock: fakeClock(), timeoutMs: 20, maxRetries: 3 });
    await expect(client.fetchPath(ratios.path("AAPL", {}))).rejects.toMatchObject({ kind: "timeout" });
    expect(calls).toBe(1);
  });

  it("builds the URL and sends the key in the configured header", async () => {
    const { fetch, calls } = fakeFetch(() => ok({ pe_ratio: 1 }));
    const client = new NeuronixClient(config, ` ${FAKE_KEY} `, { fetch, clock: fakeClock() });
    const res = await client.fetchPath(ratios.path("BRK.B", {}));
    expect(calls[0]!.url).toBe("https://api.example.com/api/v1/companies/BRK.B/ratios/");
    expect(calls[0]!.headers.Authorization).toBe(`Bearer ${FAKE_KEY}`);
    expect(calls[0]!.url).not.toContain(FAKE_KEY);
    expect(res.data).toEqual({ pe_ratio: 1 });
    expect(res.usage).toEqual({ unitsCharged: 2, quotaRemaining: 9990, quotaReset: "2027-01-01T00:00:00Z" });
  });

  it("sends a bare key when the scheme is empty", () => {
    const client = new NeuronixClient({ ...config, authScheme: "" }, FAKE_KEY, { fetch: fakeFetch(() => ok({})).fetch });
    expect(client.headers().Authorization).toBe(FAKE_KEY);
  });

  it("waits for Retry-After on a rate limit, then succeeds", async () => {
    let n = 0;
    const { fetch } = fakeFetch(() => (n++ === 0 ? apiError(429, "API_RATE_LIMITED", { retryable: true }, { "Retry-After": "7" }) : ok({})));
    const clock = fakeClock();
    await new NeuronixClient(config, FAKE_KEY, { fetch, clock }).fetchPath(ratios.path("AAPL", {}));
    expect(clock.slept).toEqual([7000]);
  });

  it("uses retry_after_seconds from the body when there is no header", async () => {
    let n = 0;
    const { fetch } = fakeFetch(() => (n++ === 0 ? apiError(429, "API_RATE_LIMITED", { retry_after_seconds: 3 }) : ok({})));
    const clock = fakeClock();
    await new NeuronixClient(config, FAKE_KEY, { fetch, clock }).fetchPath(ratios.path("AAPL", {}));
    expect(clock.slept).toEqual([3000]);
  });

  it("backs off on server errors and gives up after the retry limit", async () => {
    const { fetch, calls } = fakeFetch(() => ({ status: 503 }));
    const clock = fakeClock();
    const client = new NeuronixClient(config, FAKE_KEY, { fetch, clock, maxRetries: 2 });
    await expect(client.fetchPath(ratios.path("AAPL", {}))).rejects.toMatchObject({ kind: "server" });
    expect(calls).toHaveLength(3);
    expect(clock.slept).toEqual([1000, 2000]);
  });

  it.each([
    [apiError(401, "AUTHENTICATION_REQUIRED"), "auth"],
    [apiError(403, "SUBSCRIPTION_REQUIRED"), "subscription"],
    [apiError(429, "API_QUOTA_EXHAUSTED", {}, { "X-Neuronix-Quota-Reset": "2027-01-01T00:00:00Z" }), "quota"],
  ] as const)("stops at once on fatal errors (%#)", async (reply, kind) => {
    const { fetch, calls } = fakeFetch(() => reply);
    const err = await new NeuronixClient(config, FAKE_KEY, { fetch, clock: fakeClock() })
      .fetchPath(ratios.path("AAPL", {}))
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(ApiError);
    expect(err).toMatchObject({ kind, fatal: true });
    expect(calls).toHaveLength(1);
    expect((err as Error).message).not.toContain(FAKE_KEY);
  });

  it("reports a network failure, such as a blocked cross-origin request", async () => {
    const fetch: FetchLike = async () => {
      throw new TypeError("Failed to fetch");
    };
    const err = await new NeuronixClient(config, FAKE_KEY, { fetch, clock: fakeClock(), maxRetries: 0 })
      .fetchPath(ratios.path("AAPL", {}))
      .catch((e: unknown) => e);
    expect(err).toMatchObject({ kind: "network", message: "Could not reach Neuronix Metrics." });
  });

  it("rejects a non-JSON success", async () => {
    const fetch: FetchLike = async () => ({ status: 200, headers: { get: () => null }, text: async () => "<html>" });
    await expect(
      new NeuronixClient(config, FAKE_KEY, { fetch, clock: fakeClock() }).fetchPath(ratios.path("AAPL", {})),
    ).rejects.toMatchObject({ kind: "invalid-response" });
  });
});

describe("runImport", () => {
  it("keeps going past a bad ticker and adds up units", async () => {
    const { fetch } = fakeFetch((url) => (url.includes("/ZZZZ/") ? apiError(404, "NOT_FOUND") : ok({ pe_ratio: 1 })));
    const clock = fakeClock();
    const client = new NeuronixClient(config, FAKE_KEY, { fetch, clock });
    const progress: number[] = [];
    const out = await runImport(planImport(ratios, "AAPL ZZZZ MSFT", {}), client, { clock, onProgress: (d) => progress.push(d) });
    expect(out.results.map((r) => r.ok)).toEqual([true, false, true]);
    expect(out.results[1]).toEqual({ ticker: "ZZZZ", ok: false, error: "not found: from the server", reason: "not-found" });
    expect(out.unitsCharged).toBe(4);
    expect(out.usage.quotaRemaining).toBe(9990);
    expect(progress).toEqual([1, 2, 3]);
    expect(out.stoppedBy).toBeUndefined();
  });

  it("stops the whole import when the key is rejected", async () => {
    const { fetch, calls } = fakeFetch(() => apiError(401, "AUTHENTICATION_REQUIRED"));
    const clock = fakeClock();
    const client = new NeuronixClient(config, FAKE_KEY, { fetch, clock });
    const out = await runImport(planImport(ratios, "A B C D E F G H", {}), client, { clock, concurrency: 1 });
    expect(calls).toHaveLength(1);
    expect(out.stoppedBy?.kind).toBe("auth");
    expect(out.results.every((r) => !r.ok)).toBe(true);
    expect(out.results[7]).toMatchObject({ ok: false, error: "The API key was not accepted.", reason: "not-fetched" });
  });

  it("stops when cancelled and marks the rest", async () => {
    const controller = new AbortController();
    const { fetch } = fakeFetch(() => {
      controller.abort();
      return ok({});
    });
    const clock = fakeClock();
    const client = new NeuronixClient(config, FAKE_KEY, { fetch, clock });
    const out = await runImport(planImport(ratios, "A B C", {}), client, { clock, concurrency: 1, signal: controller.signal });
    expect(out.cancelled).toBe(true);
    expect(out.results[2]).toMatchObject({ ok: false, error: "cancelled", reason: "not-fetched" });
  });

  it("paces requests under the per-minute limit", async () => {
    const { fetch } = fakeFetch(() => ok({}));
    const clock = fakeClock();
    const client = new NeuronixClient(config, FAKE_KEY, { fetch, clock });
    await runImport(planImport(ratios, "A B C D", {}), client, { clock, perMinute: 60, concurrency: 1 });
    expect(clock.slept).toEqual([1000, 1000, 1000]);
  });
});
