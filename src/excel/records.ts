/** What the workbook remembers about each import, so Refresh can re-run it. Never the key. */
export interface ImportRecord {
  tableName: string;
  datasetId: string;
  tickers: string[];
  /** Date range for datasets that take one. */
  range?: { start: string; end: string };
  createdAt: string;
  refreshedAt: string;
}

export const RECORDS_SETTING = "neuronix.imports";

export function parseRecords(value: unknown): ImportRecord[] {
  let list: unknown = value;
  if (typeof value === "string") {
    try {
      list = JSON.parse(value);
    } catch {
      return [];
    }
  }
  if (!Array.isArray(list)) return [];
  return list.filter(isRecord);
}

function isRecord(v: unknown): v is ImportRecord {
  if (!v || typeof v !== "object") return false;
  const r = v as Record<string, unknown>;
  return (
    typeof r.tableName === "string" &&
    typeof r.datasetId === "string" &&
    Array.isArray(r.tickers) &&
    r.tickers.every((t) => typeof t === "string") &&
    typeof r.createdAt === "string" &&
    typeof r.refreshedAt === "string" &&
    (r.range === undefined || isRange(r.range))
  );
}

function isRange(v: unknown): boolean {
  const r = v as Record<string, unknown> | null;
  return !!r && typeof r === "object" && typeof r.start === "string" && typeof r.end === "string";
}

export function upsertRecord(list: readonly ImportRecord[], rec: ImportRecord): ImportRecord[] {
  const key = rec.tableName.toLowerCase();
  const rest = list.filter((r) => r.tableName.toLowerCase() !== key);
  return [...rest, rec];
}

export function removeRecord(list: readonly ImportRecord[], tableName: string): ImportRecord[] {
  const key = tableName.toLowerCase();
  return list.filter((r) => r.tableName.toLowerCase() !== key);
}
