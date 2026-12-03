/** A1-style address helpers. Rows and columns are 0-based here. */

export interface Cellref {
  row: number;
  col: number;
}

export interface Box extends Cellref {
  rows: number;
  cols: number;
}

export function columnLetters(col: number): string {
  let n = col + 1;
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function cellAddress(row: number, col: number): string {
  return `${columnLetters(col)}${row + 1}`;
}

export function boxAddress(box: Box): string {
  const start = cellAddress(box.row, box.col);
  if (box.rows === 1 && box.cols === 1) return start;
  return `${start}:${cellAddress(box.row + box.rows - 1, box.col + box.cols - 1)}`;
}

/** Drops the sheet part of an address such as 'My Sheet'!B2:C4. */
export function stripSheet(address: string): string {
  const i = address.lastIndexOf("!");
  return i >= 0 ? address.slice(i + 1) : address;
}

/** Parses B2 or B2:D9 (with or without a sheet name) into a box. */
export function parseAddress(address: string): Box {
  const [a, b] = stripSheet(address).replaceAll("$", "").split(":");
  const start = parseCell(a!);
  const end = b ? parseCell(b) : start;
  return {
    row: Math.min(start.row, end.row),
    col: Math.min(start.col, end.col),
    rows: Math.abs(end.row - start.row) + 1,
    cols: Math.abs(end.col - start.col) + 1,
  };
}

export function parseCell(ref: string): Cellref {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
  if (!m) throw new Error(`Not a cell address: ${ref}`);
  let col = 0;
  for (const ch of m[1]!.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(m[2]) - 1, col: col - 1 };
}

export function overlaps(a: Box, b: Box): boolean {
  return a.row < b.row + b.rows && b.row < a.row + a.rows && a.col < b.col + b.cols && b.col < a.col + a.cols;
}

/** Excel on the web refuses requests over 5 MB; stay well under it. */
export const MAX_CHUNK_CHARS = 2_000_000;

/** Splits rows into [start, end) slices whose JSON size stays under the limit. */
export function chunkRows(rows: readonly unknown[][], maxChars = MAX_CHUNK_CHARS): [number, number][] {
  const chunks: [number, number][] = [];
  let start = 0;
  let size = 0;
  for (let i = 0; i < rows.length; i++) {
    const rowSize = JSON.stringify(rows[i]).length + 1;
    if (i > start && size + rowSize > maxChars) {
      chunks.push([start, i]);
      start = i;
      size = 0;
    }
    size += rowSize;
  }
  if (rows.length > start) chunks.push([start, rows.length]);
  return chunks;
}

/** A table name Excel accepts: letters, digits and underscores, starting with a letter. */
export function tableBaseName(label: string): string {
  const clean = label.replace(/[^A-Za-z0-9_]/g, "");
  return `NX_${clean || "Data"}`;
}

export function uniqueTableName(base: string, taken: readonly string[]): string {
  const lower = new Set(taken.map((t) => t.toLowerCase()));
  for (let n = 1; ; n++) {
    const name = `${base}_${n}`;
    if (!lower.has(name.toLowerCase())) return name;
  }
}
