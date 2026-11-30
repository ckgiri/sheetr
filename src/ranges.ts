// Cell references and ranges such as "B7" and "A1:C3".

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

const colNameCache: string[] = [];

/** Column letters for a zero-based index: 0 → A, 25 → Z, 26 → AA. */
export function columnName(index: number): string {
  let name = colNameCache[index];
  if (name === undefined) {
    name = "";
    let n = index + 1;
    while (n > 0) {
      const r = (n - 1) % 26;
      name = String.fromCharCode(65 + r) + name;
      n = Math.floor((n - 1) / 26);
    }
    colNameCache[index] = name;
  }
  return name;
}

/** A rectangle of cells with zero-based, inclusive bounds. */
export interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

const REF_RE = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$/;

/** Parses "B7" or "$B$7" into zero-based indexes, or returns null when it isn't a valid cell. */
function parseRef(ref: string): { r: number; c: number } | null {
  const m = REF_RE.exec(ref);
  if (!m) return null;
  let c = 0;
  const letters = m[1]!.toUpperCase();
  for (let i = 0; i < letters.length; i++) c = c * 26 + (letters.charCodeAt(i) - 64);
  const r = Number(m[2]);
  if (c < 1 || c > MAX_COLS || r < 1 || r > MAX_ROWS) return null;
  return { r: r - 1, c: c - 1 };
}

/** Parses "A1:C3" (or a single cell such as "B2"). Reversed corners are put in order. Returns null when invalid. */
export function parseRange(text: unknown): Range | null {
  if (typeof text !== "string") return null;
  const parts = text.trim().split(":");
  if (parts.length > 2) return null;
  const a = parseRef(parts[0]!.trim());
  const b = parts.length === 2 ? parseRef(parts[1]!.trim()) : a;
  if (!a || !b) return null;
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
}

/** Formats a range as "A1:C3", or "A1" for a single cell. */
export function formatRange(range: Range, absolute = false): string {
  const d = absolute ? "$" : "";
  const start = `${d}${columnName(range.c1)}${d}${range.r1 + 1}`;
  if (range.r1 === range.r2 && range.c1 === range.c2) return start;
  return `${start}:${d}${columnName(range.c2)}${d}${range.r2 + 1}`;
}

function overlaps(a: Range, b: Range): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

/** Checks merge ranges: each must be valid, cover two or more cells, and not overlap another. */
export function parseMerges(list: unknown): Range[] {
  if (list === undefined || list === null) return [];
  if (!Array.isArray(list)) throw new TypeError('sheetr: merge must be an array of ranges such as ["A1:C1"]');
  const ranges: { range: Range; text: string }[] = [];
  for (const item of list) {
    const range = parseRange(item);
    if (!range) throw new RangeError(`sheetr: invalid merge range ${JSON.stringify(item)}; use a range such as "A1:C1"`);
    if (range.r1 === range.r2 && range.c1 === range.c2) {
      throw new RangeError(`sheetr: merge range "${String(item)}" must cover at least two cells`);
    }
    ranges.push({ range, text: String(item) });
  }
  // Sweep by top row, keeping only ranges that can still reach the current one.
  const sorted = [...ranges].sort((x, y) => x.range.r1 - y.range.r1);
  let active: typeof ranges = [];
  for (const item of sorted) {
    active = active.filter((a) => a.range.r2 >= item.range.r1);
    for (const a of active) {
      if (overlaps(a.range, item.range)) {
        throw new RangeError(`sheetr: merge ranges "${a.text}" and "${item.text}" overlap`);
      }
    }
    active.push(item);
  }
  return ranges.map((r) => r.range);
}
