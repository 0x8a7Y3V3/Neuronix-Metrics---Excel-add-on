// Kept in step with the Google Sheets add-on's src/core/tickers.ts: change both together.
export interface ParsedTickers {
  tickers: string[];
  invalid: string[];
  duplicates: number;
  /** True when the list was cut at the limit */
  truncated: boolean;
}

const TICKER = /^[A-Z0-9][A-Z0-9.\-^=]{0,14}$/;

/** Accepts text or cell values; splits on commas, semicolons and whitespace. */
export function parseTickers(input: string | Array<string | number | null | undefined>, max: number): ParsedTickers {
  const parts = (Array.isArray(input) ? input.map((v) => (v == null ? "" : String(v))).join("\n") : input)
    .split(/[\s,;]+/)
    .map((s) => s.trim().toUpperCase())
    .filter(Boolean);

  const seen = new Set<string>();
  const tickers: string[] = [];
  const invalid: string[] = [];
  let duplicates = 0;
  let truncated = false;
  for (const p of parts) {
    if (!TICKER.test(p)) {
      if (invalid.length < 20) invalid.push(p.slice(0, 20));
      continue;
    }
    if (seen.has(p)) {
      duplicates++;
      continue;
    }
    if (tickers.length >= max) {
      truncated = true;
      continue;
    }
    seen.add(p);
    tickers.push(p);
  }
  return { tickers, invalid, duplicates, truncated };
}
