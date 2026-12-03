/** Parses tickers typed by the analyst or read from selected cells. */

/** The API's ticker pattern, applied after upper-casing. */
const TICKER = /^[A-Z][A-Z0-9.-]{0,9}$/;

export interface ParsedTickers {
  tickers: string[];
  invalid: string[];
  duplicates: number;
}

export function parseTickers(input: string | readonly unknown[]): ParsedTickers {
  const raw: string[] = [];
  const pieces = typeof input === "string" ? [input] : flatten(input);
  for (const piece of pieces) {
    for (const part of String(piece).split(/[\s,;]+/)) {
      if (part.trim()) raw.push(part.trim().toUpperCase());
    }
  }
  const seen = new Set<string>();
  const tickers: string[] = [];
  const invalid: string[] = [];
  let duplicates = 0;
  for (const t of raw) {
    if (!TICKER.test(t)) {
      if (!invalid.includes(t)) invalid.push(t);
      continue;
    }
    if (seen.has(t)) {
      duplicates++;
      continue;
    }
    seen.add(t);
    tickers.push(t);
  }
  return { tickers, invalid, duplicates };
}

function flatten(values: readonly unknown[]): unknown[] {
  const out: unknown[] = [];
  for (const v of values) {
    if (Array.isArray(v)) out.push(...flatten(v));
    else if (v !== null && v !== undefined && v !== "") out.push(v);
  }
  return out;
}
