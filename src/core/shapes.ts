// Kept in step with the Google Sheets add-on's src/core/shapes.ts: change both together.
// Turns each dataset's answer into rows. Every shape falls back to the generic
// flattener when the answer does not look as expected, so a change on the API
// side gives a less tidy table rather than an empty one.
import { flattenObject, flattenResponse, type FlatTable } from "./flatten";
import type { Cell } from "./types";

type Obj = Record<string, unknown>;

export function isObj(v: unknown): v is Obj {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function objList(v: unknown): Obj[] | null {
  return Array.isArray(v) && v.every(isObj) ? (v as Obj[]) : null;
}

function isScalar(v: unknown): v is string | number | boolean | null {
  return v === null || ["string", "number", "boolean"].includes(typeof v);
}

/** The API wraps answers as {schema_version, data, meta}; this returns data. */
export function unwrap(body: unknown): unknown {
  if (isObj(body) && "data" in body && ("schema_version" in body || "meta" in body)) return body.data;
  return body;
}

function columnsOf(rows: Array<Record<string, Cell>>): string[] {
  const seen = new Set<string>();
  const cols: string[] = [];
  for (const r of rows) for (const k of Object.keys(r)) if (!seen.has(k)) (seen.add(k), cols.push(k));
  return cols;
}

export function table(rows: Array<Record<string, Cell>>): FlatTable {
  return { columns: columnsOf(rows), rows };
}

/** The object's own fields without its lists, flattened. */
function withoutLists(o: Obj, prefix = ""): Record<string, Cell> {
  const kept: Obj = {};
  for (const [k, v] of Object.entries(o)) if (!Array.isArray(v)) kept[k] = v;
  return flattenObject(kept, prefix);
}

function cell(v: unknown): Cell {
  if (isScalar(v)) return typeof v === "number" && !Number.isFinite(v) ? null : v;
  return JSON.stringify(v)?.slice(0, 300) ?? null;
}

/** Drops rows whose `column` (an ISO date) is after `last`. */
export function upTo(t: FlatTable, column: string, last: string | undefined): FlatTable {
  if (!last) return t;
  return { columns: t.columns, rows: t.rows.filter((r) => typeof r[column] !== "string" || String(r[column]).slice(0, 10) <= last) };
}

/** One row with every field; lists become text. */
export function singleRow(body: unknown): FlatTable {
  const data = unwrap(body);
  return isObj(data) ? table([flattenObject(data)]) : flattenResponse(data);
}

/** One row per element of the first list found at one of `keys`. */
export function listAt(body: unknown, keys: string[]): FlatTable {
  const data = unwrap(body);
  if (isObj(data)) {
    for (const k of keys) {
      const list = objList(data[k]);
      if (list) return table(list.map((o) => flattenObject(o)));
    }
  }
  return flattenResponse(data);
}

/**
 * One row: the answer's own fields, then one column per entry of a
 * [{key, value, ...}] list, named by its key (ratios, valuation models).
 */
export function keyedValues(body: unknown, listKey: string): FlatTable {
  const data = unwrap(body);
  const list = isObj(data) ? objList(data[listKey]) : null;
  if (!isObj(data) || !list) return flattenResponse(data);
  const row: Record<string, Cell> = withoutLists(data);
  for (const item of list) {
    const key = typeof item.key === "string" ? item.key : null;
    if (key && !(key in row)) row[key] = cell(item.value);
  }
  return table([row]);
}

/** Score, its label and status, then each section's score. */
export function score(body: unknown): FlatTable {
  const data = unwrap(body);
  const sections = isObj(data) ? objList(data.sections) : null;
  if (!isObj(data) || !sections) return flattenResponse(data);
  const row = withoutLists(data);
  for (const s of sections) {
    const name = typeof s.section === "string" ? s.section : typeof s.key === "string" ? s.key : null;
    if (name && !(`${name}.score` in row)) row[`${name}.score`] = cell(s.score);
  }
  return table([row]);
}

/**
 * One row per period end, one column per line item; the statements are merged.
 * Values are the raw numbers the API gives, in the unit it reports.
 */
export function financials(body: unknown, period: "annual" | "quarterly"): FlatTable {
  const data = unwrap(body);
  const statements = isObj(data) ? objList(data[period]) : null;
  if (!statements) return flattenResponse(data);
  const byPeriod = new Map<string, Record<string, Cell>>();
  for (const st of statements) {
    for (const m of objList(st.metrics) ?? []) {
      const key = typeof m.key === "string" ? m.key : null;
      if (!key) continue;
      for (const ob of objList(m.observations) ?? []) {
        const end = typeof ob.period_end === "string" ? ob.period_end : null;
        if (!end) continue;
        let row = byPeriod.get(end);
        if (!row) {
          row = { period_end: end, fiscal_year: cell(ob.fiscal_year ?? null), fiscal_period: cell(ob.fiscal_period ?? null) };
          byPeriod.set(end, row);
        }
        if (!(key in row)) row[key] = cell(ob.value);
      }
    }
  }
  const rows = [...byPeriod.values()].sort((a, b) => String(b.period_end).localeCompare(String(a.period_end)));
  return table(rows);
}

/**
 * The financials answer without the fields the table does not use (units,
 * forms, filing dates, labels per observation). Full answers can pass 1.5 MB.
 */
export function compactFinancials(body: unknown): unknown {
  const data = unwrap(body);
  if (!isObj(data)) return body;
  const out: Obj = {};
  for (const period of ["annual", "quarterly"]) {
    const statements = objList(data[period]);
    if (!statements) continue;
    out[period] = statements.map((st) => ({
      statement: st.statement ?? null,
      metrics: (objList(st.metrics) ?? []).map((m) => ({
        key: m.key ?? null,
        observations: (objList(m.observations) ?? []).map((o) => ({
          period_end: o.period_end ?? null,
          fiscal_year: o.fiscal_year ?? null,
          fiscal_period: o.fiscal_period ?? null,
          value: o.value ?? null,
        })),
      })),
    }));
  }
  return out.annual || out.quarterly ? out : body;
}

/** Model paths (model, date, value), the Monte Carlo band, or the risk measures. */
export function forecast(body: unknown, part: string | undefined): FlatTable {
  const data = unwrap(body);
  if (!isObj(data)) return flattenResponse(data);
  if (part === "risk") return keyedValues(data, "risk_metrics");
  if (part === "band") return listAt(data, ["monte_carlo_band"]);
  const models = objList(data.models);
  if (!models) return flattenResponse(data);
  const rows: Array<Record<string, Cell>> = [];
  for (const m of models) {
    const model = cell(m.key ?? m.label ?? null);
    for (const p of objList(m.points) ?? []) rows.push({ model, ...flattenObject(p) });
  }
  return table(rows);
}

/** One row per case and year. */
export function fundamentalForecast(body: unknown): FlatTable {
  const data = unwrap(body);
  const cases = isObj(data) ? objList(data.cases) : null;
  if (!cases) return flattenResponse(data);
  const rows: Array<Record<string, Cell>> = [];
  for (const c of cases) {
    const lead = { case: cell(c.key ?? null), case_label: cell(c.label ?? null) };
    for (const y of objList(c.years) ?? []) rows.push({ ...lead, ...flattenObject(y) });
  }
  return table(rows);
}

/** Current company and market scores, the company's daily history, or its scored headlines. */
export function sentiment(body: unknown, part: string | undefined): FlatTable {
  const data = unwrap(body);
  if (!isObj(data)) return flattenResponse(data);
  const companyPart = isObj(data.company) ? data.company : null;
  if (part === "history" || part === "items") {
    const list = companyPart ? objList(companyPart[part]) : null;
    return list ? table(list.map((o) => flattenObject(o))) : table([]);
  }
  const row: Record<string, Cell> = {};
  for (const [k, v] of Object.entries(data)) {
    if (isObj(v)) Object.assign(row, withoutLists(v, k));
    else if (!Array.isArray(v)) row[k] = cell(v);
  }
  return table([row]);
}
