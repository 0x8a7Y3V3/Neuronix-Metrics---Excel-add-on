// Copied from the Google Sheets add-on's test/core/holdings.test.ts: both add-ons read holdings the same way.
import { describe, expect, it } from "vitest";
import { parseHoldings, summarizeHoldings } from "../../src/core/holdings";

const at = Date.UTC(2025, 0, 2, 3, 4, 5);

describe("parseHoldings", () => {
  it("reads quantities with header aliases and builds the payload", () => {
    const p = parseHoldings(
      [
        ["Symbol", "Shares", "Avg Cost", "Currency", "Portfolio"],
        ["aaa", 10, 5, "usd", "Main"],
        ["BBB", "1,000", "", "", ""],
        ["", "", "", "", ""],
      ],
      at,
    );
    expect(p).toEqual({
      schema_version: 1,
      source: "sheets",
      as_of: "2025-01-02T03:04:05.000Z",
      holdings: [
        { ticker: "AAA", quantity: 10, cost_basis: 5, currency: "USD", account: "Main" },
        { ticker: "BBB", quantity: 1000 },
      ],
      warnings: [],
    });
    expect(summarizeHoldings(p)).toBe("2 holdings, 2 tickers, 2 accounts.");
  });

  it("reads weights as percentages when any is over 1 or the header has %", () => {
    const over = parseHoldings([["ticker", "weight"], ["AAA", 60], ["BBB", 40]], at);
    expect(over.holdings.map((h) => h.weight)).toEqual([0.6, 0.4]);
    const header = parseHoldings([["Ticker", "Weight (%)"], ["AAA", 0.5], ["BBB", 0.5]], at);
    expect(header.holdings.map((h) => h.weight)).toEqual([0.005, 0.005]);
    expect(header.warnings.at(-1)?.message).toContain("add up to 1.0%");
    const plain = parseHoldings([["ticker", "allocation"], ["AAA", 0.7], ["BBB", 0.3]], at);
    expect(plain.warnings).toEqual([]);
  });

  it("adds up repeated tickers within an account and keeps accounts apart", () => {
    const p = parseHoldings(
      [
        ["ticker", "qty", "cost", "account"],
        ["AAA", 10, 10, "A"],
        ["AAA", 30, 20, "A"],
        ["AAA", 5, 1, "B"],
      ],
      at,
    );
    expect(p.holdings).toEqual([
      { ticker: "AAA", quantity: 40, cost_basis: 17.5, account: "A" },
      { ticker: "AAA", quantity: 5, cost_basis: 1, account: "B" },
    ]);
    expect(p.warnings).toEqual([{ row: 3, message: "AAA appears again in A; the rows are added together." }]);
  });

  it("skips bad rows with the row number and refuses unusable ranges", () => {
    const p = parseHoldings(
      [
        ["ticker", "quantity"],
        ["", 3],
        ["not a ticker!", 1],
        ["CCC", ""],
        ["DDD", "abc"],
        ["EEE", 2],
      ],
      at,
    );
    expect(p.holdings).toEqual([{ ticker: "EEE", quantity: 2 }]);
    expect(p.warnings.map((w) => w.row)).toEqual([2, 3, 4, 5]);
    expect(() => parseHoldings([["ticker", "quantity"]], at)).toThrow("at least one");
    expect(() => parseHoldings([["name", "quantity"], ["x", 1]], at)).toThrow('"ticker"');
    expect(() => parseHoldings([["ticker", "price"], ["AAA", 1]], at)).toThrow('"quantity" or a "weight"');
  });
});
