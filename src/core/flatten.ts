// Kept in step with the Google Sheets add-on's src/core/flatten.ts: change both together.
import type { Cell } from "./types";

export interface FlatTable {
  columns: string[];
  rows: Array<Record<string, Cell>>;
}

const MAX_DEPTH = 4;
const MAX_JOINED = 20;
const MAX_JSON_CELL = 300;

function isPlainObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function isObjectArray(v: unknown): v is Array<Record<string, unknown>> {
  return Array.isArray(v) && v.length > 0 && v.every(isPlainObject);
}

function isScalar(v: unknown): v is string | number | boolean | null {
  return v === null || ["string", "number", "boolean"].includes(typeof v);
}

function asJsonCell(v: unknown): string {
  const s = JSON.stringify(v) ?? "";
  return s.length > MAX_JSON_CELL ? `${s.slice(0, MAX_JSON_CELL)}…` : s;
}

/** Flattens one object into dotted column names. */
export function flattenObject(obj: Record<string, unknown>, prefix = "", depth = 0, out: Record<string, Cell> = {}): Record<string, Cell> {
  for (const [k, v] of Object.entries(obj)) {
    const name = prefix ? `${prefix}.${k}` : k;
    if (isScalar(v)) {
      out[name] = typeof v === "number" && !Number.isFinite(v) ? null : v;
    } else if (Array.isArray(v)) {
      out[name] = v.every(isScalar)
        ? v.slice(0, MAX_JOINED).map((x) => (x === null ? "" : String(x))).join(", ") + (v.length > MAX_JOINED ? ", …" : "")
        : asJsonCell(v);
    } else if (isPlainObject(v) && depth < MAX_DEPTH) {
      flattenObject(v, name, depth + 1, out);
    } else if (v !== undefined) {
      out[name] = asJsonCell(v);
    }
  }
  return out;
}

function columnsOf(rows: Array<Record<string, Cell>>): string[] {
  const seen = new Set<string>();
  const cols: string[] = [];
  for (const r of rows) for (const k of Object.keys(r)) if (!seen.has(k)) (seen.add(k), cols.push(k));
  return cols;
}

function scalarContext(obj: Record<string, unknown>): Record<string, Cell> {
  const ctx: Record<string, Cell> = {};
  for (const [k, v] of Object.entries(obj)) if (isScalar(v)) ctx[k] = v;
  return ctx;
}

/**
 * Turns an API answer of unknown shape into rows:
 * - an array of objects gives one row per object;
 * - an object with one or more arrays of objects gives one row per element,
 *   with a "section" column when there is more than one array, and the
 *   object's own plain fields repeated on each row;
 * - an object whose only nested value is "data" is unwrapped;
 * - anything else gives a single row.
 */
export function flattenResponse(body: unknown): FlatTable {
  // The API wraps answers as {schema_version, data, meta}: keep only data.
  const data =
    isPlainObject(body) && "data" in body && ("schema_version" in body || "meta" in body) ? body.data : body;
  if (isScalar(data)) return { columns: ["value"], rows: [{ value: data }] };
  if (Array.isArray(data)) {
    const rows = isObjectArray(data) ? data.map((o) => flattenObject(o)) : data.map((v) => ({ value: isScalar(v) ? v : asJsonCell(v) }));
    return { columns: columnsOf(rows), rows };
  }
  if (!isPlainObject(data)) return { columns: [], rows: [] };

  const entries = Object.entries(data);
  const nested = entries.filter(([, v]) => !isScalar(v));
  if (nested.length === 1 && nested[0]?.[0] === "data" && (isPlainObject(nested[0][1]) || Array.isArray(nested[0][1]))) {
    const inner = flattenResponse(nested[0][1]);
    const ctx = scalarContext(data);
    const rows = inner.rows.map((r) => ({ ...withoutKeys(ctx, r), ...r }));
    return { columns: columnsOf(rows), rows };
  }

  const arrays = entries.filter(([, v]) => isObjectArray(v)) as Array<[string, Array<Record<string, unknown>>]>;
  if (arrays.length === 0) {
    const row = flattenObject(data);
    return { columns: Object.keys(row), rows: [row] };
  }

  const ctxSource: Record<string, unknown> = {};
  for (const [k, v] of entries) if (!arrays.some(([name]) => name === k)) ctxSource[k] = v;
  const ctx = flattenObject(ctxSource);
  const rows: Array<Record<string, Cell>> = [];
  for (const [name, list] of arrays) {
    for (const item of list) {
      const r = flattenObject(item);
      rows.push({ ...(arrays.length > 1 ? { section: name } : {}), ...withoutKeys(ctx, r), ...r });
    }
  }
  return { columns: columnsOf(rows), rows };
}

function withoutKeys(ctx: Record<string, Cell>, row: Record<string, Cell>): Record<string, Cell> {
  const out: Record<string, Cell> = {};
  for (const [k, v] of Object.entries(ctx)) if (!(k in row) && k !== "section") out[k] = v;
  return out;
}
