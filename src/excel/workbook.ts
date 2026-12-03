/**
 * The thin layer that talks to Excel through Office.js. Everything here works
 * with ExcelApi 1.4. Tests run it against an in-memory fake of the same calls.
 */
import type { ShapedTable } from "../core/shape";
import {
  boxAddress,
  chunkRows,
  overlaps,
  parseAddress,
  tableBaseName,
  uniqueTableName,
  type Box,
} from "./layout";
import { parseRecords, RECORDS_SETTING, removeRecord, upsertRecord, type ImportRecord } from "./records";

export type ExcelRun = <T>(batch: (context: Excel.RequestContext) => Promise<T>) => Promise<T>;

/** Asks the analyst before anything in the workbook is overwritten. */
export type Confirm = (message: string) => Promise<boolean>;

export interface WriteInput {
  table: ShapedTable;
  note: string;
  label: string;
}

export type WriteOutcome =
  | { status: "written"; tableName: string; address: string }
  | { status: "declined" }
  | { status: "blocked"; reason: string }
  | { status: "missing" };

const NOTE_PREFIX = "Neuronix Metrics ·";
const NOTE_COLOR = "#605E5C";

const defaultRun: ExcelRun = (batch) => Excel.run(batch);

export class Workbook {
  constructor(private readonly run: ExcelRun = defaultRun) {}

  /** Values of the selected cells, to use as tickers. */
  readSelection(): Promise<unknown[][]> {
    return this.run(async (ctx) => {
      const range = ctx.workbook.getSelectedRange();
      range.load("values");
      await ctx.sync();
      return range.values;
    });
  }

  /** Writes one row of headers at the selected cell, asking first if a cell holds data. */
  writeHeaderRow(headers: string[], confirm: Confirm): Promise<"written" | "declined"> {
    return this.run(async (ctx) => {
      const selected = ctx.workbook.getSelectedRange();
      selected.load("address");
      const sheet = selected.worksheet;
      await ctx.sync();
      const start = parseAddress(selected.address);
      const range = sheet.getRange(boxAddress({ row: start.row, col: start.col, rows: 1, cols: headers.length }));
      const used = range.getUsedRangeOrNullObject(true);
      used.load("address");
      await ctx.sync();
      if (!used.isNullObject && !(await confirm("Cells there already hold data. Write the headers over them?"))) {
        return "declined" as const;
      }
      range.values = [headers];
      await ctx.sync();
      return "written" as const;
    });
  }

  /** Writes a new table with its note above it, starting at the selected cell. */
  writeNew(input: WriteInput, confirm: Confirm): Promise<WriteOutcome> {
    return this.run(async (ctx) => {
      const { headers, rows } = input.table;
      const selected = ctx.workbook.getSelectedRange();
      selected.load("address");
      const sheet = selected.worksheet;
      const sheetTables = sheet.tables;
      sheetTables.load("items/name");
      const allTables = ctx.workbook.tables;
      allTables.load("items/name");
      await ctx.sync();

      const start = parseAddress(selected.address);
      const area: Box = { row: start.row, col: start.col, rows: rows.length + 2, cols: headers.length };

      const ranges = sheetTables.items.map((t) => {
        const r = t.getRange();
        r.load("address");
        return { name: t.name, range: r };
      });
      const used = sheet.getRange(boxAddress(area)).getUsedRangeOrNullObject(true);
      used.load("address");
      await ctx.sync();

      const clash = ranges.find((t) => overlaps(area, parseAddress(t.range.address)));
      if (clash) {
        return {
          status: "blocked",
          reason: `The new table would overlap the table ${clash.name}. Select an empty cell and try again.`,
        } as const;
      }
      if (!used.isNullObject) {
        const ok = await confirm(
          `Cells in ${boxAddress(area)} already hold data. Import anyway and overwrite them?`,
        );
        if (!ok) return { status: "declined" } as const;
      }

      const tableName = uniqueTableName(
        tableBaseName(input.label),
        allTables.items.map((t) => t.name),
      );
      writeNote(sheet, area.row, area.col, input.note);
      const tableBox: Box = { row: area.row + 1, col: area.col, rows: rows.length + 1, cols: headers.length };
      sheet.getRange(boxAddress({ ...tableBox, rows: 1 })).values = [headers];
      await writeBody(ctx, sheet, { ...tableBox, row: tableBox.row + 1, rows: rows.length }, input.table);

      const table = sheet.tables.add(boxAddress(tableBox), true);
      table.name = tableName;
      await ctx.sync();
      return { status: "written", tableName, address: boxAddress(tableBox) } as const;
    });
  }

  /** Re-fills an existing table in place, keeping its name so formulas that use it keep working. */
  refresh(tableName: string, input: WriteInput, confirm: Confirm): Promise<WriteOutcome> {
    return this.run(async (ctx) => {
      const { headers, rows } = input.table;
      const table = ctx.workbook.tables.getItemOrNullObject(tableName);
      table.load("isNullObject");
      await ctx.sync();
      if (table.isNullObject) return { status: "missing" } as const;

      const sheet = table.worksheet;
      const whole = table.getRange();
      whole.load("address");
      const body = table.getDataBodyRange();
      body.load("rowCount");
      await ctx.sync();

      const current = parseAddress(whole.address);
      const oldRows = body.rowCount;
      const oldCols = current.cols;
      const newRows = rows.length;
      const newCols = headers.length;

      // Cells the table grows into must be empty, or the analyst agrees.
      const growth: Box[] = [];
      if (newCols > oldCols) {
        growth.push({ row: current.row, col: current.col + oldCols, rows: 1 + Math.max(oldRows, newRows), cols: newCols - oldCols });
      }
      if (newRows > oldRows) {
        growth.push({ row: current.row + 1 + oldRows, col: current.col, rows: newRows - oldRows, cols: Math.min(oldCols, newCols) });
      }
      const used = growth.map((box) => {
        const u = sheet.getRange(boxAddress(box)).getUsedRangeOrNullObject(true);
        u.load("address");
        return u;
      });
      await ctx.sync();
      if (used.some((u) => !u.isNullObject)) {
        const ok = await confirm(
          `${tableName} will grow into cells that already hold data. Refresh anyway and overwrite them?`,
        );
        if (!ok) return { status: "declined" } as const;
      }

      for (let c = oldCols; c < newCols; c++) table.columns.add(undefined, undefined);
      for (let c = oldCols - 1; c >= newCols; c--) table.columns.getItemAt(c).delete();
      await ctx.sync();
      if (newRows > oldRows) {
        const blank = Array.from({ length: newRows - oldRows }, () => new Array<string>(newCols).fill(""));
        table.rows.add(undefined, blank);
      }
      for (let r = oldRows - 1; r >= newRows; r--) table.rows.getItemAt(r).delete();
      await ctx.sync();

      table.getHeaderRowRange().values = [headers];
      await writeBody(ctx, sheet, { row: current.row + 1, col: current.col, rows: newRows, cols: newCols }, input.table);

      if (current.row > 0) {
        const noteCell = sheet.getRange(boxAddress({ row: current.row - 1, col: current.col, rows: 1, cols: 1 }));
        noteCell.load("values");
        await ctx.sync();
        const text = noteCell.values[0]?.[0];
        if (text === "" || (typeof text === "string" && text.startsWith(NOTE_PREFIX))) {
          writeNote(sheet, current.row - 1, current.col, input.note);
        }
      }
      await ctx.sync();
      const address = boxAddress({ row: current.row, col: current.col, rows: newRows + 1, cols: newCols });
      return { status: "written", tableName, address } as const;
    });
  }

  loadRecords(): Promise<ImportRecord[]> {
    return this.run(async (ctx) => {
      const item = ctx.workbook.settings.getItemOrNullObject(RECORDS_SETTING);
      item.load("value");
      await ctx.sync();
      return item.isNullObject ? [] : parseRecords(item.value);
    });
  }

  saveRecord(record: ImportRecord): Promise<ImportRecord[]> {
    return this.updateRecords((list) => upsertRecord(list, record));
  }

  forgetRecord(tableName: string): Promise<ImportRecord[]> {
    return this.updateRecords((list) => removeRecord(list, tableName));
  }

  private updateRecords(change: (list: ImportRecord[]) => ImportRecord[]): Promise<ImportRecord[]> {
    return this.run(async (ctx) => {
      const item = ctx.workbook.settings.getItemOrNullObject(RECORDS_SETTING);
      item.load("value");
      await ctx.sync();
      const next = change(item.isNullObject ? [] : parseRecords(item.value));
      ctx.workbook.settings.add(RECORDS_SETTING, JSON.stringify(next));
      await ctx.sync();
      return next;
    });
  }
}

function writeNote(sheet: Excel.Worksheet, row: number, col: number, note: string): void {
  const cell = sheet.getRange(boxAddress({ row, col, rows: 1, cols: 1 }));
  cell.values = [[note]];
  cell.format.font.italic = true;
  cell.format.font.color = NOTE_COLOR;
}

/** Writes body rows in chunks small enough for Excel on the web, then the column formats. */
async function writeBody(
  ctx: Excel.RequestContext,
  sheet: Excel.Worksheet,
  box: Box,
  table: ShapedTable,
): Promise<void> {
  for (const [from, to] of chunkRows(table.rows)) {
    const part = { ...box, row: box.row + from, rows: to - from };
    sheet.getRange(boxAddress(part)).values = table.rows.slice(from, to);
    await ctx.sync();
  }
  if (box.rows === 0) return;
  table.formats.forEach((format, c) => {
    if (!format) return;
    const column = sheet.getRange(boxAddress({ row: box.row, col: box.col + c, rows: box.rows, cols: 1 }));
    column.numberFormat = Array.from({ length: box.rows }, () => [format]);
  });
}
