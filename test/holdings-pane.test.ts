import { describe, expect, it } from "vitest";
import { parseHoldings } from "../src/core/holdings";
import { comingSoonAnalyzer, HOLDINGS_HEADERS } from "../src/core/holdings-pane";

describe("Excel holdings pieces", () => {
  it("Insert headers writes columns the shared reader knows", () => {
    const p = parseHoldings([[...HOLDINGS_HEADERS], ["aapl", 10, "", 150.5, "usd", "IRA"]], Date.UTC(2026, 11, 3), "excel");
    expect(p.source).toBe("excel");
    expect(p.holdings).toEqual([{ ticker: "AAPL", quantity: 10, cost_basis: 150.5, currency: "USD", account: "IRA" }]);
    expect(p.warnings).toEqual([]);
  });

  it("the coming-soon analyzer is unavailable and calls nothing", async () => {
    expect(comingSoonAnalyzer.available).toBe(false);
    const p = parseHoldings([["Ticker", "Quantity"], ["AAPL", 1]], 0, "excel");
    await expect(comingSoonAnalyzer.analyze(p)).rejects.toThrow("coming soon");
  });
});
