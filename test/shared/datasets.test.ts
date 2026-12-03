// Copied from the Google Sheets add-on's test/core/datasets.test.ts; paths are read from path() directly.
import { describe, expect, it } from "vitest";
import { DATASETS, getDataset, nextDay } from "../../src/core/datasets";
import { describeOptions, initialOptions, normalizeOptions, requestSignature } from "../../src/core/options";

const today = Date.UTC(2025, 5, 15); // 2025-06-15
const url = (id: string, ticker: string, opts: Record<string, string> = {}) => getDataset(id).path(ticker, opts);

describe("dataset paths", () => {
  it("end every path with a slash, since redirects are not followed", () => {
    for (const ds of DATASETS) {
      const path = url(ds.id, "AAA", initialOptions(ds, today)).split("?")[0] as string;
      expect(path.endsWith("/"), ds.id).toBe(true);
    }
  });

  it("build the paths and queries the API expects", () => {
    expect(url("quote", "BRK.B")).toBe("/market/quote/?ticker=BRK.B");
    expect(url("overview", "AAA")).toBe("/companies/AAA/");
    expect(url("ratios", "AAA")).toBe("/companies/AAA/ratios/");
    expect(url("valuation-v2", "AAA")).toBe("/companies/AAA/valuation-v2/");
    expect(url("score", "AAA", { start: "2024-01-01", end: "2024-12-31" })).toBe(
      "/companies/AAA/score/?start=2024-01-01&end=2024-12-31",
    );
    expect(url("forecast", "AAA", { start: "2024-01-01", end: "2024-12-31", horizon: "60", part: "band" })).toBe(
      "/companies/AAA/forecast/?start=2024-01-01&end=2024-12-31&horizon=60",
    );
    expect(url("fundamental-forecast", "AAA", { horizon: "3" })).toBe("/companies/AAA/fundamental-forecast/?horizon=3");
    expect(url("sentiment", "AAA", { days: "90", part: "history" })).toBe("/companies/AAA/sentiment/?days=90");
    expect(url("research", "AAA", { part: "events" })).toBe("/companies/AAA/research/");
    expect(url("research", "AAA", { category: "supplier", part: "events" })).toBe("/companies/AAA/research/?category=supplier");
    expect(url("news", "AAA")).toBe("/companies/AAA/news/");
  });

  it("asks price history for the day after the end, so the end day is included", () => {
    expect(url("history", "AAA", { start: "2024-01-01", end: "2024-12-31" })).toBe(
      "/market/history/?ticker=AAA&start=2024-01-01&end=2025-01-01",
    );
    expect(nextDay("2024-02-28")).toBe("2024-02-29");
  });
});

describe("options", () => {
  it("fill in defaults from today", () => {
    expect(normalizeOptions(getDataset("history"), {}, today)).toEqual({ start: "2024-06-15", end: "2025-06-15" });
    expect(normalizeOptions(getDataset("sentiment"), {}, today)).toEqual({ days: "30", part: "summary" });
    expect(normalizeOptions(getDataset("research"), {}, today)).toEqual({ part: "claims" });
    expect(normalizeOptions(getDataset("ratios"), { anything: "x" }, today)).toEqual({});
  });

  it("reject bad values with a message for the user", () => {
    const h = getDataset("history");
    expect(() => normalizeOptions(h, { start: "2024-02-30" }, today)).toThrow("YYYY-MM-DD");
    expect(() => normalizeOptions(h, { start: "2025-01-02", end: "2025-01-01" }, today)).toThrow("before the end");
    expect(() => normalizeOptions(getDataset("sentiment"), { days: "400" }, today)).toThrow("from 1 to 365");
    expect(() => normalizeOptions(getDataset("sentiment"), { days: "2.5" }, today)).toThrow("whole number");
    expect(() => normalizeOptions(getDataset("research"), { category: "rumours" }, today)).toThrow("not a choice");
  });

  it("key the cache only on options sent to the API", () => {
    const s = getDataset("sentiment");
    expect(requestSignature(s, { days: "30", part: "summary" })).toBe(requestSignature(s, { days: "30", part: "items" }));
    expect(requestSignature(s, { days: "30" })).not.toBe(requestSignature(s, { days: "31" }));
  });

  it("describe themselves for captions", () => {
    expect(describeOptions(getDataset("financials"), { period: "quarterly" })).toBe("periods Quarterly");
  });
});
