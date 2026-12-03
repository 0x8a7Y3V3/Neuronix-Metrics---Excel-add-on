import { describe, expect, it } from "vitest";
import { addDays, checkDateRange, DATASETS, defaultRange, findDataset, FORMULA_DATASETS, requestPath } from "../src/core/datasets";
import { parseTickers } from "../src/core/tickers";
import { describeCost, MAX_TICKERS_PER_IMPORT, planImport } from "../src/core/plan";
import { Pacer, type Clock } from "../src/core/pacer";
import { excelSerial, safeText, shapeTable, sourceNote, toCell, uniqueHeaders } from "../src/core/shape";

const ratios = findDataset("ratios")!;
const news = findDataset("news")!;
const valuation = findDataset("valuation")!;

describe("parseTickers", () => {
  it("splits on commas, spaces and new lines, upper-cases and removes duplicates", () => {
    expect(parseTickers("aapl, MSFT\nbrk.b  aapl;^GSPC")).toEqual({
      tickers: ["AAPL", "MSFT", "BRK.B"],
      invalid: ["^GSPC"],
      duplicates: 1,
    });
  });

  it("reads selected cells, skipping blanks", () => {
    expect(parseTickers([["AAPL", ""], ["msft", null], [42, "NVDA"]])).toMatchObject({
      tickers: ["AAPL", "MSFT", "NVDA"],
      invalid: ["42"],
    });
  });

  it("rejects things that cannot be tickers", () => {
    expect(parseTickers("A$B TOOLONGTICKER 1ABC ok").invalid).toEqual(["A$B", "TOOLONGTICKER", "1ABC"]);
  });
});

describe("planImport", () => {
  it("estimates units from the dataset price", () => {
    const plan = planImport(ratios, "AAPL MSFT NVDA");
    expect(plan.requests).toBe(3);
    expect(plan.units).toBe(6);
    expect(describeCost(plan, 9_994)).toBe("3 tickers: up to 6 units, 9,994 left.");
    expect(planImport(valuation, "AAPL").units).toBe(3);
  });

  it("caps the number of tickers per import", () => {
    const many = Array.from({ length: MAX_TICKERS_PER_IMPORT + 5 }, (_, i) => `T${i}`).join(" ");
    const plan = planImport(ratios, many);
    expect(plan.tickers).toHaveLength(MAX_TICKERS_PER_IMPORT);
    expect(plan.overCap).toBe(5);
  });

  it("asks for a ticker when the list is empty", () => {
    expect(describeCost(planImport(ratios, "  "))).toBe("Add at least one ticker.");
  });

  it("keeps the date range only for datasets that take one", () => {
    const range = { start: "2026-01-01", end: "2026-01-31" };
    expect(planImport(findDataset("history")!, "AAPL", range).range).toEqual(range);
    expect(planImport(ratios, "AAPL", range).range).toBeUndefined();
  });
});

describe("Pacer", () => {
  it("spaces request starts evenly", async () => {
    let t = 0;
    const waits: number[] = [];
    const clock: Clock = { now: () => t, sleep: async (ms) => { waits.push(ms); t += ms; } };
    const pacer = new Pacer(120, clock);
    for (let i = 0; i < 4; i++) await pacer.wait();
    expect(waits).toEqual([500, 500, 500]);
  });
});

describe("datasets", () => {
  it("builds paths with trailing slashes and query parameters", () => {
    expect(requestPath(ratios, "BRK.B")).toBe("/companies/BRK.B/ratios/");
    expect(requestPath(findDataset("quote")!, "AAPL")).toBe("/market/quote/?ticker=AAPL");
    expect(requestPath(findDataset("history")!, "AAPL", { start: "2026-01-01", end: "2026-01-31" })).toBe(
      "/market/history/?ticker=AAPL&start=2026-01-01&end=2026-02-01",
    );
    expect(requestPath(findDataset("forecast")!, "AAPL", { start: "2026-12-03", end: "2027-01-02" })).toBe(
      "/companies/AAPL/forecast/?start=2026-12-03&end=2027-01-02",
    );
  });

  it("checks date ranges and gives each dataset a default", () => {
    expect(checkDateRange({ start: "2026-02-01", end: "2026-01-01" })).toBe("The start date is after the end date.");
    expect(checkDateRange({ start: "2026-1-1", end: "2026-01-02" })).toBe("Dates must look like 2026-01-31.");
    expect(checkDateRange({ start: "2026-01-01", end: "2026-01-01" })).toBeUndefined();
    const today = new Date(Date.UTC(2026, 11, 3));
    expect(defaultRange(findDataset("history")!.dateRange!, today)).toEqual({ start: "2025-12-03", end: "2026-12-03" });
    expect(defaultRange(findDataset("forecast")!.dateRange!, today)).toEqual({ start: "2026-12-03", end: "2027-01-02" });
    expect(addDays("2026-12-31", 1)).toBe("2027-01-01");
  });

  it("offers formulas only for one-row datasets", () => {
    expect(FORMULA_DATASETS.map((d) => d.id)).toEqual(["ratios", "valuation", "sentiment", "research", "quote"]);
    expect(DATASETS.every((d) => d.path.endsWith("/"))).toBe(true);
  });

  it("turns ratios into one column per ratio key", () => {
    const rows = ratios.extract({
      ticker: "AAPL",
      currency: "USD",
      ratios: [
        { key: "pe_ratio", label: "P/E", value: 28.1 },
        { key: "roe", label: "ROE", value: 1.5 },
      ],
      health_history: [{ year: 2025 }],
    });
    expect([...rows[0]!]).toEqual([["currency", "USD"], ["pe_ratio", 28.1], ["roe", 1.5]]);
  });

  it("turns financials into one row per reported value", () => {
    const rows = findDataset("financials")!.extract({
      ticker: "AAPL",
      annual: [{ statement: "income", metrics: [{ key: "revenue", label: "Revenue", observations: [{ period_end: "2025-09-27", fiscal_year: 2025, value: 416, unit: "USD" }] }] }],
      quarterly: [],
    });
    expect(rows).toHaveLength(1);
    expect(Object.fromEntries(rows[0]!)).toMatchObject({ frequency: "annual", statement: "income", metric: "revenue", value: 416 });
  });

  it("reads price history and news from their arrays, and the company part of sentiment", () => {
    expect(findDataset("history")!.extract({ ticker: "AAPL", observations: [{ date: "2026-01-02", close: 1 }] })).toHaveLength(1);
    expect(findDataset("news")!.extract({ ticker: "AAPL", items: [] })).toEqual([]);
    const s = findDataset("sentiment")!.extract({ company: { current: { score: 0.4 }, items: [{ t: 1 }] }, market: { current: { score: 0.1 } } });
    expect([...s[0]!]).toEqual([["current.score", 0.4]]);
  });
});

describe("shapeTable", () => {
  it("makes one row per ticker with flattened columns and a status per row", () => {
    const table = shapeTable(valuation, [
      { ticker: "AAPL", ok: true, data: { ticker: "AAPL", pe_ratio: 28.1, margins: { gross: 0.46 }, as_of: "2026-11-28", cases: [{ a: 1 }] } },
      { ticker: "ZZZZ", ok: false, error: "Not found." },
      { ticker: "MSFT", ok: true, data: { pe_ratio: 33.4, sector_peers: ["ORCL", "GOOGL"] } },
    ]);
    expect(table.headers).toEqual(["Ticker", "Status", "pe_ratio", "margins.gross", "as_of", "sector_peers"]);
    expect(table.rows[0]).toEqual(["AAPL", "OK", 28.1, 0.46, excelSerial("2026-11-28"), ""]);
    expect(table.rows[1]).toEqual(["ZZZZ", "Not found.", "", "", "", ""]);
    expect(table.rows[2]).toEqual(["MSFT", "OK", 33.4, "", "", "ORCL; GOOGL"]);
    expect(table.formats).toEqual([null, null, null, null, "yyyy-mm-dd", null]);
  });

  it("drops price rows after the chosen end day", () => {
    const history = findDataset("history")!;
    const table = shapeTable(
      history,
      [{ ticker: "AAPL", ok: true, data: { observations: [{ date: "2026-01-30", close: 1 }, { date: "2026-02-01", close: 2 }] } }],
      { start: "2026-01-01", end: "2026-01-31" },
    );
    expect(table.rows).toHaveLength(1);
    expect(table.formats[2]).toBe("yyyy-mm-dd");
  });

  it("makes one row per item for list datasets", () => {
    const table = shapeTable(news, [
      { ticker: "AAPL", ok: true, data: { items: [{ title: "a", published_at: "2026-12-01T09:30:00Z" }, { title: "b" }] } },
      { ticker: "MSFT", ok: true, data: [] },
    ]);
    expect(table.rows.map((r) => r.slice(0, 3))).toEqual([
      ["AAPL", "OK", "a"],
      ["AAPL", "OK", "b"],
      ["MSFT", "No data", ""],
    ]);
    expect(table.formats[3]).toBe("yyyy-mm-dd hh:mm");
  });

  it("never lets API text become a formula", () => {
    expect(safeText("=HYPERLINK(\"x\")")).toBe("'=HYPERLINK(\"x\")");
    expect(safeText("+1")).toBe("'+1");
    expect(safeText("@SUM")).toBe("'@SUM");
    expect(safeText("plain")).toBe("plain");
    const table = shapeTable(news, [{ ticker: "AAPL", ok: true, data: { items: [{ title: "=1+1" }] } }]);
    expect(table.rows[0]![2]).toBe("'=1+1");
  });

  it("clips text to what a cell can hold and drops non-finite numbers", () => {
    expect((toCell("x".repeat(40_000)) as string).length).toBe(32_000);
    expect(toCell(Number.NaN)).toBe("");
    expect(toCell({ a: 1 })).toBe('{"a":1}');
  });

  it("keeps headers unique regardless of case", () => {
    expect(uniqueHeaders(["Ticker", "Status", "ticker", "status", "x"])).toEqual([
      "Ticker",
      "Status",
      "ticker (2)",
      "status (2)",
      "x",
    ]);
  });

  it("converts dates to Excel serial numbers in UTC", () => {
    expect(excelSerial("1970-01-01")).toBe(25_569);
    expect(excelSerial("2026-12-03T12:00:00Z")).toBeCloseTo(excelSerial("2026-12-03") + 0.5);
  });

  it("writes a source note with the fetch time in UTC", () => {
    expect(sourceNote(ratios, new Date(Date.UTC(2026, 11, 3, 16, 5)))).toBe(
      "Neuronix Metrics · Ratios · fetched 2026-12-03 16:05 UTC",
    );
    expect(sourceNote(findDataset("history")!, new Date(Date.UTC(2026, 11, 3, 16, 5)), { start: "2026-01-01", end: "2026-01-31" })).toBe(
      "Neuronix Metrics · Price history · 2026-01-01 to 2026-01-31 · fetched 2026-12-03 16:05 UTC",
    );
  });
});
