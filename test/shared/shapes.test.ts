// Copied from the Google Sheets add-on's test/core/shapes.test.ts: both add-ons shape answers the same way.
import { describe, expect, it } from "vitest";
import { getDataset, type Options } from "../../src/core/datasets";

// Every figure below is made up.
const env = (data: unknown) => ({ schema_version: 1, data, meta: { request_id: "x" } });
const shape = (id: string, data: unknown, opts: Options = {}) => getDataset(id).shape(env(data), opts);

describe("shapes", () => {
  it("quote and overview give one row, without the envelope", () => {
    const t = shape("quote", { ticker: "AAA", price: 10.5, currency: "USD" });
    expect(t.columns).toEqual(["ticker", "price", "currency"]);
    expect(t.rows).toEqual([{ ticker: "AAA", price: 10.5, currency: "USD" }]);
  });

  it("ratios give one column per ratio key", () => {
    const t = shape("ratios", {
      currency: "USD",
      ratios: [
        { key: "pe_ratio", label: "P/E", value: 12.3, format: "multiple" },
        { key: "net_margin", label: "Net margin", value: 0.2, format: "percent" },
      ],
    });
    expect(t.rows).toEqual([{ currency: "USD", pe_ratio: 12.3, net_margin: 0.2 }]);
  });

  it("valuation gives its scalars and one column per model", () => {
    const t = shape("valuation", {
      consensus_value: 50,
      upside_percent: 5,
      models: [{ key: "dcf", label: "DCF", value: 55, status: "ok" }],
    });
    expect(t.rows).toEqual([{ consensus_value: 50, upside_percent: 5, dcf: 55 }]);
  });

  it("score gives its scalars and each section's score", () => {
    const t = shape("score", {
      score: 70,
      label: "Good",
      sections: [{ section: "quality", label: "Quality", score: 80, components: [{ key: "x" }] }],
    });
    expect(t.rows).toEqual([{ score: 70, label: "Good", "quality.score": 80 }]);
  });

  it("financials pivot to one row per period and one column per line item", () => {
    const obs = (period_end: string, value: number) => ({ period_end, value, unit: "USD", fiscal_year: Number(period_end.slice(0, 4)), fiscal_period: "FY" });
    const data = {
      annual: [
        { statement: "income", metrics: [{ key: "revenue", label: "Revenue", observations: [obs("2023-12-31", 100), obs("2024-12-31", 120)] }] },
        { statement: "balance", metrics: [{ key: "assets", label: "Assets", observations: [obs("2024-12-31", 900)] }] },
      ],
      quarterly: [{ statement: "income", metrics: [{ key: "revenue", observations: [obs("2024-12-31", 30)] }] }],
    };
    const annual = shape("financials", data, { period: "annual" });
    expect(annual.columns).toEqual(["period_end", "fiscal_year", "fiscal_period", "revenue", "assets"]);
    expect(annual.rows.map((r) => [r.period_end, r.revenue, r.assets ?? null])).toEqual([
      ["2024-12-31", 120, 900],
      ["2023-12-31", 100, null],
    ]);
    expect(shape("financials", data, { period: "quarterly" }).rows).toHaveLength(1);
  });

  it("price history reads the observations and trims days after the end", () => {
    const t = shape(
      "history",
      { observations: [{ date: "2024-12-30", close: 1 }, { date: "2024-12-31", close: 2 }, { date: "2025-01-01", close: 3 }] },
      { start: "2024-12-30", end: "2024-12-31" },
    );
    expect(t.rows.map((r) => r.close)).toEqual([1, 2]);
  });

  it("forecast shows model paths, the band or the risk measures", () => {
    const data = {
      models: [{ key: "drift", points: [{ date: "2025-01-01", value: 10 }, { date: "2025-01-02", value: 11 }] }],
      risk_metrics: [{ key: "var_95", value: -0.05, format: "percent" }],
      monte_carlo_band: [{ date: "2025-01-01", lower: 9, upper: 12 }],
    };
    expect(shape("forecast", data, { part: "models" }).rows).toEqual([
      { model: "drift", date: "2025-01-01", value: 10 },
      { model: "drift", date: "2025-01-02", value: 11 },
    ]);
    expect(shape("forecast", data, { part: "band" }).rows).toEqual([{ date: "2025-01-01", lower: 9, upper: 12 }]);
    expect(shape("forecast", data, { part: "risk" }).rows).toEqual([{ var_95: -0.05 }]);
  });

  it("fundamental forecast gives one row per case and year", () => {
    const t = shape("fundamental-forecast", {
      cases: [{ key: "base", label: "Base", years: [{ year: 2026, revenue: 1 }, { year: 2027, revenue: 2 }] }],
    });
    expect(t.rows).toEqual([
      { case: "base", case_label: "Base", year: 2026, revenue: 1 },
      { case: "base", case_label: "Base", year: 2027, revenue: 2 },
    ]);
  });

  it("sentiment shows current scores, history or headlines", () => {
    const data = {
      company: { current: { score: 0.4 }, history: [{ date: "2025-01-01", score: 0.1 }], items: [{ title: "Up", score: 0.9 }] },
      market: { current: { score: 0.2 }, history: [] },
    };
    expect(shape("sentiment", data, { part: "summary" }).rows).toEqual([
      { "company.current.score": 0.4, "market.current.score": 0.2 },
    ]);
    expect(shape("sentiment", data, { part: "history" }).rows).toEqual([{ date: "2025-01-01", score: 0.1 }]);
    expect(shape("sentiment", data, { part: "items" }).rows).toEqual([{ title: "Up", score: 0.9 }]);
  });

  it("news and research give one row per item", () => {
    expect(shape("news", { items: [{ title: "A", url: "https://example.com/a" }] }).rows).toHaveLength(1);
    const research = { claims: [{ text: "c" }], events: [{ name: "e1" }, { name: "e2" }] };
    expect(shape("research", research, { part: "events" }).rows).toEqual([{ name: "e1" }, { name: "e2" }]);
    expect(shape("research", research, {}).rows).toEqual([{ text: "c" }]);
  });

  it("fall back to the generic flattener when the answer looks different", () => {
    const t = shape("ratios", { pe: 3 });
    expect(t.rows).toEqual([{ pe: 3 }]);
    expect(shape("news", { items: [] }).rows).toEqual([]);
  });
});
