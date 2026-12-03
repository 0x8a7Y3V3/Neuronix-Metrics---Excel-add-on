import { describe, expect, it } from "vitest";
import { getDataset } from "../src/core/datasets";
import { parseTickers } from "../src/core/tickers";
import { describeCost, MAX_TICKERS_PER_IMPORT, planImport } from "../src/core/plan";
import { Pacer, type Clock } from "../src/core/pacer";
import { excelSerial, safeText, shapeTable, sourceNote, toCell, uniqueHeaders } from "../src/core/shape";

const ratios = getDataset("ratios");
const news = getDataset("news");
const quote = getDataset("quote");
const env = (data: unknown) => ({ schema_version: 1, data });

describe("parseTickers", () => {
  it("splits on commas, spaces and new lines, upper-cases and removes duplicates", () => {
    expect(parseTickers("aapl, MSFT\nbrk.b  aapl;^GSPC", 10)).toEqual({
      tickers: ["AAPL", "MSFT", "BRK.B"],
      invalid: ["^GSPC"],
      duplicates: 1,
      truncated: false,
    });
  });

  it("rejects things that cannot be tickers", () => {
    expect(parseTickers("A$B TOOLONGTICKERNAME1 ok", 10).invalid).toEqual(["A$B", "TOOLONGTICKERNAME1"]);
  });
});

describe("planImport", () => {
  it("estimates units from the dataset price", () => {
    const plan = planImport(ratios, "AAPL MSFT NVDA", {});
    expect(plan.requests).toBe(3);
    expect(plan.units).toBe(6);
    expect(describeCost(plan, 9_994)).toBe("3 tickers: up to 6 units, 9,994 left.");
    expect(planImport(getDataset("score"), "AAPL", {}).units).toBe(8);
  });

  it("reads selected cells, skipping blanks", () => {
    expect(planImport(ratios, [["AAPL", ""], ["msft", null], [42, "NVDA"]], {}).tickers).toEqual(["AAPL", "MSFT", "42", "NVDA"]);
  });

  it("caps the number of tickers per import", () => {
    const many = Array.from({ length: MAX_TICKERS_PER_IMPORT + 5 }, (_, i) => `T${i}`).join(" ");
    const plan = planImport(ratios, many, {});
    expect(plan.tickers).toHaveLength(MAX_TICKERS_PER_IMPORT);
    expect(plan.truncated).toBe(true);
  });

  it("asks for a ticker when the list is empty", () => {
    expect(describeCost(planImport(ratios, "  ", {}))).toBe("Add at least one ticker.");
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

describe("shapeTable", () => {
  it("makes one row per ticker from each dataset's shape, with a status per row", () => {
    const table = shapeTable(
      quote,
      [
        { ticker: "AAPL", ok: true, data: env({ ticker: "AAPL", price: 231.5, observed_at: "2026-11-28", peers: ["ORCL", "GOOGL"] }) },
        { ticker: "ZZZZ", ok: false, error: "Not found.", reason: "not-found" },
        { ticker: "MSFT", ok: true, data: env({ ticker: "MSFT", price: 433.4 }) },
      ],
      {},
    );
    expect(table.headers).toEqual(["ticker", "status", "data.ticker", "price", "observed_at", "peers"]);
    expect(table.rows[0]).toEqual(["AAPL", "ok", "AAPL", 231.5, excelSerial("2026-11-28"), "ORCL, GOOGL"]);
    expect(table.rows[1]).toEqual(["ZZZZ", "not found", "", "", "", ""]);
    expect(table.rows[2]).toEqual(["MSFT", "ok", "MSFT", 433.4, "", ""]);
    expect(table.formats).toEqual([null, null, null, null, "yyyy-mm-dd", null]);
  });

  it("gives ratios one column per ratio key", () => {
    const table = shapeTable(
      ratios,
      [{ ticker: "AAPL", ok: true, data: env({ currency: "USD", ratios: [{ key: "pe_ratio", value: 28.1 }, { key: "roe", value: 1.5 }] }) }],
      {},
    );
    expect(table.headers).toEqual(["ticker", "status", "currency", "pe_ratio", "roe"]);
  });

  it("drops price rows after the chosen end day", () => {
    const history = getDataset("history");
    const table = shapeTable(
      history,
      [{ ticker: "AAPL", ok: true, data: env({ observations: [{ date: "2026-01-30", close: 1 }, { date: "2026-02-01", close: 2 }] }) }],
      { start: "2026-01-01", end: "2026-01-31" },
    );
    expect(table.rows).toHaveLength(1);
    expect(table.formats[2]).toBe("yyyy-mm-dd");
  });

  it("pivots financials to one row per period, by the chosen view", () => {
    const data = env({
      annual: [
        { statement: "income", metrics: [{ key: "revenue", observations: [{ period_end: "2025-09-27", fiscal_year: 2025, value: 416 }] }] },
      ],
      quarterly: [
        { statement: "income", metrics: [{ key: "revenue", observations: [{ period_end: "2025-12-27", value: 120 }, { period_end: "2025-09-27", value: 102 }] }] },
      ],
    });
    const fin = getDataset("financials");
    expect(shapeTable(fin, [{ ticker: "AAPL", ok: true, data }], { period: "annual" }).rows).toHaveLength(1);
    const q = shapeTable(fin, [{ ticker: "AAPL", ok: true, data }], { period: "quarterly" });
    expect(q.headers).toEqual(["ticker", "status", "period_end", "fiscal_year", "fiscal_period", "revenue"]);
    expect(q.rows.map((r) => r[5])).toEqual([120, 102]);
  });

  it("makes one row per item for list datasets", () => {
    const table = shapeTable(
      news,
      [
        { ticker: "AAPL", ok: true, data: env({ items: [{ title: "a", published_at: "2026-12-01T09:30:00Z" }, { title: "b" }] }) },
        { ticker: "MSFT", ok: true, data: env({ items: [] }) },
      ],
      {},
    );
    expect(table.rows.map((r) => r.slice(0, 3))).toEqual([
      ["AAPL", "ok", "a"],
      ["AAPL", "ok", "b"],
      ["MSFT", "ok (no rows)", ""],
    ]);
    expect(table.formats[3]).toBe("yyyy-mm-dd hh:mm");
  });

  it("never lets API text become a formula", () => {
    expect(safeText("=HYPERLINK(\"x\")")).toBe("'=HYPERLINK(\"x\")");
    expect(safeText("+1")).toBe("'+1");
    expect(safeText("@SUM")).toBe("'@SUM");
    expect(safeText("plain")).toBe("plain");
    const table = shapeTable(news, [{ ticker: "AAPL", ok: true, data: env({ items: [{ title: "=1+1" }] }) }], {});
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

  it("writes a source note with the options and the fetch time in UTC", () => {
    const at = new Date(Date.UTC(2026, 11, 3, 16, 5));
    expect(sourceNote(ratios, at, {})).toBe("Neuronix Metrics · Ratios · fetched 2026-12-03 16:05 UTC");
    expect(sourceNote(getDataset("history"), at, { start: "2026-01-01", end: "2026-01-31" })).toBe(
      "Neuronix Metrics · Price history · from 2026-01-01, to 2026-01-31 · fetched 2026-12-03 16:05 UTC",
    );
  });
});
