import { describe, expect, it } from "vitest";
import { comingSoonAnalyzer, describeHoldings, HOLDINGS_HEADERS, MAX_ROWS, readHoldings } from "../src/core/holdings";

const now = new Date("2026-12-03T12:00:00Z");
const read = (values: unknown[][]) => readHoldings(values, "excel", now);

describe("readHoldings", () => {
  it("reads the inserted headers and aliases", () => {
    const p = read([
      [...HOLDINGS_HEADERS],
      ["aapl", 10, "", 150.5, "usd", "IRA"],
      ["MSFT", "5", "", "", "", ""],
    ]);
    expect(p).toMatchObject({ schema_version: 1, source: "excel", as_of: "2026-12-03T12:00:00.000Z", warnings: [] });
    expect(p.holdings).toEqual([
      { ticker: "AAPL", quantity: 10, cost_basis: 150.5, currency: "USD", account: "IRA" },
      { ticker: "MSFT", quantity: 5 },
    ]);
  });

  it.each([
    [["Symbol", "Shares"]],
    [["ticker", "qty"]],
    [[" TICKER ", "Quantity"]],
  ])("matches header %o", (header) => {
    expect(read([header, ["NVDA", 3]]).holdings).toEqual([{ ticker: "NVDA", quantity: 3 }]);
  });

  it("treats a % header or values over 1 as percents", () => {
    expect(read([["Ticker", "Weight %"], ["A", 0.6], ["B", 0.4]]).holdings.map((h) => h.weight)).toEqual([0.006, 0.004]);
    expect(read([["Ticker", "Weight"], ["A", 60], ["B", 40]]).holdings.map((h) => h.weight)).toEqual([0.6, 0.4]);
    expect(read([["Ticker", "Weight"], ["A", 0.6], ["B", 0.4]]).holdings.map((h) => h.weight)).toEqual([0.6, 0.4]);
    expect(read([["Ticker", "pct"], ["A", "60%"], ["B", "40%"]]).holdings.map((h) => h.weight)).toEqual([0.6, 0.4]);
  });

  it("warns when weights do not add up to 100%", () => {
    const p = read([["Ticker", "Weight"], ["A", 50], ["B", 40]]);
    expect(p.warnings).toEqual([{ row: 0, message: "Weights add up to 90.0%, not 100%." }]);
  });

  it("skips blank rows quietly and warns on bad ones by row number", () => {
    const p = read([
      ["Ticker", "Quantity"],
      ["", ""],
      ["", 4],
      ["not a ticker!", 1],
      ["TSLA", ""],
      ["AMZN", -2],
    ]);
    expect(p.holdings).toEqual([{ ticker: "AMZN", quantity: -2 }]);
    expect(p.warnings).toEqual([
      { row: 3, message: "No ticker; row skipped." },
      { row: 4, message: '"not a ticker!" is not a ticker; row skipped.' },
      { row: 5, message: "TSLA has no quantity or weight; row skipped." },
      { row: 6, message: "AMZN has a negative quantity or weight (a short position)." },
    ]);
  });

  it("adds duplicates within an account and keeps accounts apart", () => {
    const p = read([
      ["Ticker", "Quantity", "Account"],
      ["AAPL", 1, "A"],
      ["AAPL", 2, "A"],
      ["AAPL", 4, "B"],
    ]);
    expect(p.holdings).toEqual([
      { ticker: "AAPL", quantity: 3, account: "A" },
      { ticker: "AAPL", quantity: 4, account: "B" },
    ]);
    expect(p.warnings).toEqual([{ row: 3, message: "AAPL appears again in A; the rows were added together." }]);
    expect(describeHoldings(p)).toBe("2 holdings in 2 accounts, 1 note.");
  });

  it("explains a missing column", () => {
    expect(read([["Name", "Quantity"], ["Apple", 1]]).warnings[0]!.message).toMatch("Ticker column");
    expect(read([["Ticker", "Price"], ["AAPL", 1]]).warnings[0]!.message).toMatch("Quantity or a Weight");
    expect(read([]).holdings).toEqual([]);
  });

  it("reads at most MAX_ROWS rows", () => {
    const rows = Array.from({ length: MAX_ROWS + 5 }, (_, i) => [`T${i % 900}`, 1]);
    const p = read([["Ticker", "Quantity"], ...rows]);
    expect(p.warnings[0]).toEqual({ row: 0, message: "Only the first 2,000 rows are read." });
  });
});

describe("comingSoonAnalyzer", () => {
  it("is unavailable and says so", async () => {
    expect(comingSoonAnalyzer.available).toBe(false);
    await expect(comingSoonAnalyzer.analyze(read([["Ticker", "Quantity"], ["AAPL", 1]]))).rejects.toThrow("coming soon");
  });
});
