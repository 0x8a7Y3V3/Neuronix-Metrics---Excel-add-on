// Kept in step with the Google Sheets add-on's src/core/options.ts: change both together.
import type { DatasetDef, OptionDef, Options } from "./datasets";

const DAY_MS = 24 * 60 * 60 * 1000;
const DATE = /^(\d{4})-(\d{2})-(\d{2})$/;

export function isoDay(ms: number): string {
  return new Date(ms).toISOString().slice(0, 10);
}

function isRealDate(s: string): boolean {
  const m = DATE.exec(s);
  if (!m) return false;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  return isoDay(d.getTime()) === s;
}

/** The value an option starts with, for a given "today". */
export function initialValue(opt: OptionDef, todayMs: number): string {
  if (opt.initial === undefined) return "";
  if (typeof opt.initial === "string") return opt.initial;
  return isoDay(todayMs - opt.initial.daysAgo * DAY_MS);
}

export function initialOptions(ds: DatasetDef, todayMs: number): Options {
  const out: Options = {};
  for (const o of ds.options) out[o.id] = initialValue(o, todayMs);
  return out;
}

/**
 * Checks the options the user gave and fills in the rest with their initial
 * values. Throws an Error with a message meant for the user.
 */
export function normalizeOptions(ds: DatasetDef, input: unknown, todayMs: number): Options {
  const given = input && typeof input === "object" && !Array.isArray(input) ? (input as Record<string, unknown>) : {};
  const out: Options = {};
  for (const o of ds.options) {
    const raw = given[o.id];
    let v = raw === undefined || raw === null ? "" : String(raw).trim();
    if (v === "") v = initialValue(o, todayMs);
    if (v === "" && !o.required) continue;
    if (v === "") throw new Error(`${ds.label}: choose a value for "${o.label}".`);
    if (o.kind === "date" && !isRealDate(v)) {
      throw new Error(`${ds.label}: "${o.label}" must be a date written as YYYY-MM-DD.`);
    }
    if (o.kind === "int") {
      const n = Number(v);
      if (!Number.isInteger(n) || (o.min !== undefined && n < o.min) || (o.max !== undefined && n > o.max)) {
        throw new Error(`${ds.label}: "${o.label}" must be a whole number from ${o.min} to ${o.max}.`);
      }
      v = String(n);
    }
    if (o.kind === "choice" && !(o.choices ?? []).some((c) => c.value === v)) {
      throw new Error(`${ds.label}: "${v.slice(0, 30)}" is not a choice for "${o.label}".`);
    }
    out[o.id] = v;
  }
  if (out.start && out.end && out.start >= out.end) {
    throw new Error(`${ds.label}: the start date must be before the end date.`);
  }
  return out;
}

/** The part of the options that changes what the API sends, for cache keys. */
export function requestSignature(ds: DatasetDef, opts: Options): string {
  return ds.options
    .filter((o) => o.role === "request")
    .map((o) => opts[o.id] ?? "")
    .join(":");
}

/** A short description of the options, for captions and the table list. */
export function describeOptions(ds: DatasetDef, opts: Options): string {
  return ds.options
    .filter((o) => opts[o.id])
    .map((o) => {
      const v = opts[o.id] as string;
      const label = o.choices?.find((c) => c.value === v)?.label ?? v;
      return `${o.label.toLowerCase()} ${label}`;
    })
    .join(", ");
}
