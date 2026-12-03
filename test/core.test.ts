import { describe, expect, it } from "vitest";
import { DATASETS, findDataset } from "../src/core/datasets";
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
    expect(parseTickers([["AAPL", ""], ["msft", null], [42, "NVDA"]]).tickers).toEqual(["AAPL", "MSFT", "42", "NVDA"]);
  });

  it("rejects things that cannot be tickers", () => {
    expect(parseTickers("A$B TOO-LONG-FOR-A-TICKER ok").invalid).toEqual(["A$B", "TOO-LONG-FOR-A-TICKER"]);
  });
});

describe("planImport", () => {
  it("estimates units from the dataset price", () => {
    const plan = planImport(ratios, "AAPL MSFT NVDA");
    expect(plan.requests).toBe(3);
    expect(plan.units).toBe(6);
    expect(describeCost(plan, 9_994)).toBe("3 tickers: about 6 units, 9,994 left.");
  });

  it("says so when a dataset's price is not known", () => {
    expect(describeCost(planImport(valuation, "AAPL"))).toBe(
      "1 ticker: the unit price of Valuation is not known yet.",
    );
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

  it("offers no quote or price history datasets", () => {
    expect(DATASETS.map((d) => d.id)).not.toContain("quotes");
    expect(DATASETS.map((d) => d.id)).not.toContain("history");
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
  it("makes one row per ticker with flattened columns and a status per row", () => {
    const table = shapeTable(ratios, [
      { ticker: "AAPL", ok: true, data: { pe_ratio: 28.1, margins: { gross: 0.46 }, as_of: "2026-11-28" } },
      { ticker: "ZZZZ", ok: false, error: "Not found." },
      { ticker: "MSFT", ok: true, data: { pe_ratio: 33.4, sector_peers: ["ORCL", "GOOGL"] } },
    ]);
    expect(table.headers).toEqual(["Ticker", "Status", "pe_ratio", "margins.gross", "as_of", "sector_peers"]);
    expect(table.rows[0]).toEqual(["AAPL", "OK", 28.1, 0.46, excelSerial("2026-11-28"), ""]);
    expect(table.rows[1]).toEqual(["ZZZZ", "Not found.", "", "", "", ""]);
    expect(table.rows[2]).toEqual(["MSFT", "OK", 33.4, "", "", "ORCL; GOOGL"]);
    expect(table.formats).toEqual([null, null, null, null, "yyyy-mm-dd", null]);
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
    const table = shapeTable(news, [{ ticker: "AAPL", ok: true, data: [{ title: "=1+1" }] }]);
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
  });
});
