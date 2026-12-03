import { beforeEach, describe, expect, it } from "vitest";
import { flatten, type DatasetSpec } from "../src/core/datasets";
import { shapeTable, sourceNote } from "../src/core/shape";
import type { TickerResult } from "../src/core/importer";
import { Workbook, type ExcelRun } from "../src/excel/workbook";
import { boxAddress, chunkRows, columnLetters, parseAddress, uniqueTableName } from "../src/excel/layout";
import { parseRecords } from "../src/excel/records";
import { FakeWorkbook } from "./fakes/fake-excel";

/** A plain one-row dataset, so these tests are about Excel, not about any API shape. */
const ratios: DatasetSpec = {
  id: "ratios",
  label: "Ratios",
  path: "/companies/{ticker}/ratios/",
  shape: "record",
  unitsPerRequest: 2,
  cacheSeconds: 60,
  extract: (d) => [flatten(d)],
};
const when = new Date(Date.UTC(2026, 11, 3, 16, 5));

function input(results: TickerResult[]) {
  return { table: shapeTable(ratios, results), note: sourceNote(ratios, when), label: ratios.label };
}

const three: TickerResult[] = [
  { ticker: "AAPL", ok: true, data: { pe_ratio: 28.1, as_of: "2026-11-28" } },
  { ticker: "ZZZZ", ok: false, error: "Not found." },
  { ticker: "MSFT", ok: true, data: { pe_ratio: 33.4, as_of: "2026-11-28" } },
];

let fake: FakeWorkbook;
let wb: Workbook;
const yes = async () => true;
const no = async () => false;

beforeEach(() => {
  fake = new FakeWorkbook();
  wb = new Workbook(fake.run as unknown as ExcelRun);
});

describe("layout helpers", () => {
  it("converts addresses both ways", () => {
    expect(columnLetters(0)).toBe("A");
    expect(columnLetters(27)).toBe("AB");
    expect(parseAddress("'My Sheet'!$B$2:D9")).toEqual({ row: 1, col: 1, rows: 8, cols: 3 });
    expect(boxAddress({ row: 1, col: 1, rows: 8, cols: 3 })).toBe("B2:D9");
    expect(boxAddress({ row: 0, col: 0, rows: 1, cols: 1 })).toBe("A1");
  });

  it("splits big writes into chunks", () => {
    const rows = Array.from({ length: 10 }, () => ["x".repeat(50)]);
    const chunks = chunkRows(rows, 200);
    expect(chunks.length).toBeGreaterThan(1);
    expect(chunks[0]![0]).toBe(0);
    expect(chunks.at(-1)![1]).toBe(10);
  });

  it("names tables uniquely", () => {
    expect(uniqueTableName("NX_Ratios", ["nx_ratios_1"])).toBe("NX_Ratios_2");
  });
});

describe("Workbook.writeNew", () => {
  it("writes a note and a real table at the selected cell", async () => {
    fake.selection = "B2";
    const out = await wb.writeNew(input(three), yes);
    expect(out).toEqual({ status: "written", tableName: "NX_Ratios_1", address: "B3:E6" });
    expect(fake.cell("B2")).toMatchObject({ value: "Neuronix Metrics · Ratios · fetched 2026-12-03 16:05 UTC", italic: true });
    const t = fake.dumpTable("NX_Ratios_1")!;
    expect(t.headers).toEqual(["Ticker", "Status", "pe_ratio", "as_of"]);
    expect(t.rows.map((r) => r.slice(0, 3))).toEqual([
      ["AAPL", "OK", 28.1],
      ["ZZZZ", "Not found.", ""],
      ["MSFT", "OK", 33.4],
    ]);
    expect(fake.cell("E4")?.format).toBe("yyyy-mm-dd");
    expect(fake.formulas()).toEqual([]);
  });

  it("asks before overwriting data and stops if the analyst says no", async () => {
    fake.setCell("C5", "keep me");
    const asked: string[] = [];
    const out = await wb.writeNew(input(three), async (m) => {
      asked.push(m);
      return false;
    });
    expect(out).toEqual({ status: "declined" });
    expect(asked[0]).toContain("A1:D5");
    expect(fake.cell("C5")?.value).toBe("keep me");
    expect(fake.tables).toHaveLength(0);
  });

  it("refuses to overlap another table", async () => {
    await wb.writeNew(input(three), yes);
    fake.selection = "C3";
    const out = await wb.writeNew(input(three), yes);
    expect(out).toMatchObject({ status: "blocked" });
  });

  it("stores formula-looking text as plain text", async () => {
    await wb.writeNew(input([{ ticker: "AAPL", ok: true, data: { note: "=1+1" } }]), yes);
    expect(fake.cell("C3")?.value).toBe("=1+1");
    expect(fake.formulas()).toEqual([]);
  });
});

describe("Workbook.refresh", () => {
  beforeEach(async () => {
    await wb.writeNew(input(three), yes);
  });

  it("grows the same table in place and updates the note", async () => {
    const more: TickerResult[] = [...three, { ticker: "NVDA", ok: true, data: { pe_ratio: 50, as_of: "2026-11-28", beta: 1.7 } }];
    const later = { ...input(more), note: "Neuronix Metrics · Ratios · fetched 2026-12-04 09:00 UTC" };
    const out = await wb.refresh("NX_Ratios_1", later, no);
    expect(out).toEqual({ status: "written", tableName: "NX_Ratios_1", address: "A2:E6" });
    const t = fake.dumpTable("NX_Ratios_1")!;
    expect(t.headers).toEqual(["Ticker", "Status", "pe_ratio", "as_of", "beta"]);
    expect(t.rows.at(-1)!.slice(0, 3)).toEqual(["NVDA", "OK", 50]);
    expect(fake.cell("A1")?.value).toContain("2026-12-04 09:00");
  });

  it("shrinks the table when there are fewer rows and columns", async () => {
    const out = await wb.refresh("NX_Ratios_1", input([{ ticker: "AAPL", ok: true, data: { pe_ratio: 29 } }]), no);
    expect(out).toMatchObject({ status: "written", address: "A2:C3" });
    expect(fake.dumpTable("NX_Ratios_1")).toEqual({ address: "A2:C3", headers: ["Ticker", "Status", "pe_ratio"], rows: [["AAPL", "OK", 29]] });
    expect(fake.cell("A4")).toBeUndefined();
  });

  it("asks before growing into cells that hold data", async () => {
    fake.setCell("A6", "below the table");
    const more: TickerResult[] = [...three, { ticker: "NVDA", ok: true, data: { pe_ratio: 50 } }];
    expect(await wb.refresh("NX_Ratios_1", input(more), no)).toEqual({ status: "declined" });
    expect(fake.dumpTable("NX_Ratios_1")!.rows).toHaveLength(3);
  });

  it("reports a table that was deleted or renamed", async () => {
    expect(await wb.refresh("NX_Gone_1", input(three), yes)).toEqual({ status: "missing" });
  });
});

describe("import records", () => {
  it("saves, replaces and forgets records in the workbook settings", async () => {
    const rec = { tableName: "NX_Ratios_1", datasetId: "ratios", tickers: ["AAPL"], createdAt: "a", refreshedAt: "a" };
    await wb.saveRecord(rec);
    await wb.saveRecord({ ...rec, refreshedAt: "b" });
    expect(await wb.loadRecords()).toEqual([{ ...rec, refreshedAt: "b" }]);
    expect(String(fake.settings.get("neuronix.imports"))).not.toMatch(/key/i);
    expect(await wb.forgetRecord("nx_ratios_1")).toEqual([]);
  });

  it("ignores damaged settings", () => {
    expect(parseRecords("not json")).toEqual([]);
    expect(parseRecords(JSON.stringify([{ tableName: 1 }]))).toEqual([]);
  });
});

describe("writeHeaderRow", () => {
  it("writes headers at the selection", async () => {
    fake.selection = "B2";
    expect(await wb.writeHeaderRow(["Ticker", "Quantity"], no)).toBe("written");
    expect([fake.cell("B2")?.value, fake.cell("C2")?.value]).toEqual(["Ticker", "Quantity"]);
  });

  it("asks before writing over data", async () => {
    fake.setCell("C2", "keep");
    fake.selection = "B2";
    expect(await wb.writeHeaderRow(["Ticker", "Quantity"], no)).toBe("declined");
    expect(fake.cell("C2")?.value).toBe("keep");
    expect(await wb.writeHeaderRow(["Ticker", "Quantity"], yes)).toBe("written");
    expect(fake.cell("C2")?.value).toBe("Quantity");
  });
});
