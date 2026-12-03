/** What the workbook remembers about each import, so Refresh can re-run it. Never the key. */
export interface ImportRecord {
  tableName: string;
  datasetId: string;
  tickers: string[];
  /** The dataset's options (dates, period, view...), as checked when imported. */
  options: Record<string, string>;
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
    isOptions(r.options)
  );
}

function isOptions(v: unknown): boolean {
  return !!v && typeof v === "object" && !Array.isArray(v) && Object.values(v).every((x) => typeof x === "string");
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
