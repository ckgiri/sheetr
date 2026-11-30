// Reads .xlsx files with a small linear-time XML scanner.

import { isDateFormat, serialToDate } from "./dates";
import type { ReadOptions, ReadValue, Sheet, SheetLink, Workbook } from "./types";
import { decodeXml, elementRe, getAttr, richText, startTagRe, unescapeCellText } from "./xml";
import { readZipDirectory, readZipEntry, type ZipEntry } from "./zip";

const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;

const SHEET_TAG = startTagRe("sheet");
const REL_TAG = startTagRe("Relationship");
const NUMFMT_TAG = startTagRe("numFmt");
const XF_TAG = startTagRe("xf");
const SI_EL = elementRe("si");
const CELL_XFS_EL = elementRe("cellXfs");
const MERGE_TAG = startTagRe("mergeCell");
const LINK_TAG = startTagRe("hyperlink");
const V_EL = /<(?:[\w.-]+:)?v\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?v>)/;
const IS_EL = /<(?:[\w.-]+:)?is\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?is>)/;
const SHEET_DATA = /<(?:[\w.-]+:)?sheetData\b/;
const ROW_OR_CELL = /<([\w.-]+:)?(row|c)\b([^>]*?)(\/?)>/g;
const DATE_1904 = /<(?:[\w.-]+:)?workbookPr\b[^>]*\bdate1904\s*=\s*["'](?:1|true)["']/;
const REL_ID = "(?:[\\w.-]+:)?id";

function toBytes(input: unknown): Uint8Array {
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  throw new TypeError("sheetr: readXlsx expects a Uint8Array or an ArrayBuffer");
}

function decodeText(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes);
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes);
  return new TextDecoder().decode(bytes);
}

/** Resolves a relationship target against the folder of the part that refers to it. */
function resolvePath(baseDir: string, target: string): string {
  const raw = target.startsWith("/") ? target.slice(1) : baseDir + target;
  const out: string[] = [];
  for (const seg of raw.split("/")) {
    if (seg === "..") out.pop();
    else if (seg && seg !== ".") out.push(seg);
  }
  return out.join("/");
}

function dirOf(path: string): string {
  const i = path.lastIndexOf("/");
  return i < 0 ? "" : path.slice(0, i + 1);
}

interface Rel {
  type: string;
  /** A path inside the file, or the address itself for an external target. */
  target: string;
  external: boolean;
}

function parseRels(xml: string | null, baseDir: string): Map<string, Rel> {
  const rels = new Map<string, Rel>();
  if (!xml) return rels;
  REL_TAG.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = REL_TAG.exec(xml)) !== null) {
    const attrs = m[1] ?? "";
    const id = getAttr(attrs, "Id");
    const target = getAttr(attrs, "Target");
    if (!id || target === undefined) continue;
    const external = getAttr(attrs, "TargetMode") === "External";
    rels.set(id, { type: getAttr(attrs, "Type") ?? "", target: external ? target : resolvePath(baseDir, target), external });
  }
  return rels;
}

function parseSharedStrings(xml: string | null): string[] {
  const list: string[] = [];
  if (!xml) return list;
  SI_EL.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = SI_EL.exec(xml)) !== null) list.push(m[1] ? richText(m[1]) : "");
  return list;
}

/** For each cell style index, whether it shows a date. */
function parseDateStyles(xml: string | null): boolean[] {
  if (!xml) return [];
  const formats = new Map<number, string>();
  NUMFMT_TAG.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = NUMFMT_TAG.exec(xml)) !== null) {
    const id = Number(getAttr(m[1] ?? "", "numFmtId"));
    const code = getAttr(m[1] ?? "", "formatCode");
    if (Number.isInteger(id) && code !== undefined) formats.set(id, code);
  }
  CELL_XFS_EL.lastIndex = 0;
  const section = CELL_XFS_EL.exec(xml)?.[1] ?? "";
  const result: boolean[] = [];
  XF_TAG.lastIndex = 0;
  while ((m = XF_TAG.exec(section)) !== null) {
    const id = Number(getAttr(m[1] ?? "", "numFmtId") ?? 0);
    result.push(isDateFormat(id, formats.get(id)));
  }
  return result;
}

/** Zero-based column index from a reference such as "B7", or -1. */
function columnIndex(ref: string): number {
  let n = 0;
  let i = 0;
  for (; i < ref.length; i++) {
    const c = ref.charCodeAt(i) & ~32; // upper-case
    if (c < 65 || c > 90) break;
    n = n * 26 + (c - 64);
  }
  return i === 0 ? -1 : n - 1;
}

/** Zero-based row index from a reference such as "B7", or -1. */
function rowIndex(ref: string): number {
  let n = 0;
  let scale = 1;
  for (let i = ref.length - 1; i >= 0; i--) {
    const c = ref.charCodeAt(i);
    if (c < 48 || c > 57) break;
    n += (c - 48) * scale;
    scale *= 10;
  }
  return scale > 1 ? n - 1 : -1;
}

const CELL_ATTR = /([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

interface SheetContext {
  strings: string[];
  dateStyles: boolean[];
  date1904: boolean;
  utc: boolean;
}

function cellValue(type: string | undefined, style: number, inner: string, ctx: SheetContext): ReadValue {
  const vMatch = inner ? V_EL.exec(inner) : null;
  const v = vMatch ? vMatch[1] : undefined;
  switch (type) {
    case "s": {
      if (v === undefined) return null;
      return ctx.strings[parseInt(v, 10)] ?? null;
    }
    case "inlineStr": {
      const is = IS_EL.exec(inner);
      return is ? (is[1] ? richText(is[1]) : "") : null;
    }
    case "str":
      return v === undefined ? null : unescapeCellText(decodeXml(v));
    case "b":
      return v === undefined ? null : v.trim() === "1" || v.trim() === "true";
    case "e":
      return v === undefined ? null : decodeXml(v).trim();
    case "d": {
      if (v === undefined) return null;
      const text = decodeXml(v).trim();
      const d = new Date(text);
      return Number.isNaN(d.getTime()) ? text : d;
    }
    default: {
      if (v === undefined) {
        const is = inner ? IS_EL.exec(inner) : null;
        return is ? (is[1] ? richText(is[1]) : "") : null;
      }
      const text = v.trim();
      const n = Number(text);
      if (text === "" || Number.isNaN(n)) return decodeXml(v);
      if (ctx.dateStyles[style] && Number.isFinite(n)) return serialToDate(n, ctx.utc, ctx.date1904);
      return n;
    }
  }
}

function parseSheet(xml: string, ctx: SheetContext): ReadValue[][] {
  const start = SHEET_DATA.exec(xml);
  if (!start) return [];
  const grid: ReadValue[][] = [];
  let width = 0;
  let row = -1;
  let col = -1;
  const dataEnd = xml.lastIndexOf("sheetData>");
  ROW_OR_CELL.lastIndex = start.index;
  let m: RegExpExecArray | null;
  while ((m = ROW_OR_CELL.exec(xml)) !== null) {
    if (m.index > dataEnd) break;
    const prefix = m[1] ?? "";
    const attrs = m[3] ?? "";
    if (m[2] === "row") {
      const r = getAttr(attrs, "r");
      row = r ? Number(r) - 1 : row + 1;
      col = -1;
      continue;
    }

    let inner = "";
    if (!m[4]) {
      const close = `</${prefix}c>`;
      const end = xml.indexOf(close, ROW_OR_CELL.lastIndex);
      if (end < 0) break;
      inner = xml.slice(ROW_OR_CELL.lastIndex, end);
      ROW_OR_CELL.lastIndex = end + close.length;
    }

    // Read r, s and t in one pass over the attributes.
    let ref: string | undefined;
    let type: string | undefined;
    let style = 0;
    CELL_ATTR.lastIndex = 0;
    let a: RegExpExecArray | null;
    while ((a = CELL_ATTR.exec(attrs)) !== null) {
      const value = a[2] ?? a[3] ?? "";
      if (a[1] === "r") ref = value;
      else if (a[1] === "t") type = value;
      else if (a[1] === "s") style = Number(value);
    }
    if (ref) {
      const c = columnIndex(ref);
      col = c >= 0 ? c : col + 1;
      const r = rowIndex(ref);
      if (r >= 0) row = r;
    } else {
      col++;
    }
    if (!inner) continue;
    if (!(row >= 0 && row < MAX_ROWS && col >= 0 && col < MAX_COLS)) continue;

    const value = cellValue(type, style, inner, ctx);
    if (value === null) continue;
    (grid[row] ??= [])[col] = value;
    if (col + 1 > width) width = col + 1;
  }

  const rows: ReadValue[][] = new Array(grid.length);
  for (let r = 0; r < grid.length; r++) {
    const src = grid[r];
    const out: ReadValue[] = new Array(width);
    for (let c = 0; c < width; c++) out[c] = src?.[c] ?? null;
    rows[r] = out;
  }
  return rows;
}

/** Merged ranges, found after the cell data. */
function parseMerges(xml: string, from: number): string[] {
  const merges: string[] = [];
  MERGE_TAG.lastIndex = from;
  let m: RegExpExecArray | null;
  while ((m = MERGE_TAG.exec(xml)) !== null) {
    const ref = getAttr(m[1] ?? "", "ref");
    if (ref) merges.push(ref);
  }
  return merges;
}

/** Hyperlinks, found after the cell data. External addresses come from the sheet's relationships. */
function parseLinks(xml: string, from: number, rels: Map<string, Rel>): SheetLink[] {
  const links: SheetLink[] = [];
  LINK_TAG.lastIndex = from;
  let m: RegExpExecArray | null;
  while ((m = LINK_TAG.exec(xml)) !== null) {
    const attrs = m[1] ?? "";
    const ref = getAttr(attrs, "ref");
    if (!ref) continue;
    const id = getAttr(attrs, REL_ID);
    const rel = id ? rels.get(id) : undefined;
    const location = getAttr(attrs, "location");
    if (rel?.external) links.push({ ref, url: location ? `${rel.target}#${location}` : rel.target });
    else if (location) links.push({ ref, url: `#${location}` });
  }
  return links;
}

/**
 * Reads an .xlsx file. Returns every sheet with its rows; empty cells are
 * null, dates become Date objects and formulas return their cached value.
 */
export async function readXlsx(data: Uint8Array | ArrayBuffer, options: ReadOptions = {}): Promise<Workbook> {
  const bytes = toBytes(data);
  const entries = readZipDirectory(bytes);

  const read = async (path: string): Promise<string | null> => {
    const entry: ZipEntry | undefined = entries.get(path.toLowerCase());
    return entry ? decodeText(await readZipEntry(bytes, entry)) : null;
  };

  const rootRels = parseRels(await read("_rels/.rels"), "");
  let workbookPath = "xl/workbook.xml";
  for (const rel of rootRels.values()) {
    if (rel.type.endsWith("/officeDocument") && !rel.external) workbookPath = rel.target;
  }
  const workbookXml = await read(workbookPath);
  if (workbookXml === null) {
    throw new Error("sheetr: not a valid .xlsx file (the ZIP archive has no workbook)");
  }

  const baseDir = dirOf(workbookPath);
  const relsPath = `${baseDir}_rels/${workbookPath.slice(baseDir.length)}.rels`;
  const rels = parseRels(await read(relsPath), baseDir);
  let stringsPath = `${baseDir}sharedStrings.xml`;
  let stylesPath = `${baseDir}styles.xml`;
  for (const rel of rels.values()) {
    if (rel.external) continue;
    if (rel.type.endsWith("/sharedStrings")) stringsPath = rel.target;
    else if (rel.type.endsWith("/styles")) stylesPath = rel.target;
  }

  const ctx: SheetContext = {
    strings: parseSharedStrings(await read(stringsPath)),
    dateStyles: parseDateStyles(await read(stylesPath)),
    date1904: DATE_1904.test(workbookXml),
    utc: options.utc === true,
  };

  const sheets: Sheet[] = [];
  SHEET_TAG.lastIndex = 0;
  const tags: string[] = [];
  let m: RegExpExecArray | null;
  while ((m = SHEET_TAG.exec(workbookXml)) !== null) tags.push(m[1] ?? "");
  for (const attrs of tags) {
    const name = getAttr(attrs, "name") ?? `Sheet${sheets.length + 1}`;
    const id = getAttr(attrs, REL_ID);
    const rel = id ? rels.get(id) : undefined;
    const path = rel && !rel.external ? rel.target : null;
    const xml = path ? await read(path) : null;
    if (!xml || !path) {
      sheets.push({ name, rows: [], merges: [], links: [] });
      continue;
    }
    const after = Math.max(0, xml.lastIndexOf("sheetData>"));
    const merges = parseMerges(xml, after);
    let links: SheetLink[] = [];
    LINK_TAG.lastIndex = after;
    if (LINK_TAG.test(xml)) {
      const sheetRels = parseRels(await read(`${dirOf(path)}_rels/${path.slice(dirOf(path).length)}.rels`), dirOf(path));
      links = parseLinks(xml, after, sheetRels);
    }
    sheets.push({ name, rows: parseSheet(xml, ctx), merges, links });
  }
  return { sheets };
}

/**
 * Turns rows into objects, using the first row as keys. Empty or repeated
 * header names get unique fallbacks ("Column3", "Name_2"). Rows with no
 * values are skipped.
 */
export function toObjects<T = Record<string, ReadValue>>(rows: readonly (readonly unknown[])[]): T[] {
  const [head, ...body] = rows;
  if (!head) return [];
  let width = head.length;
  for (const row of body) if (row.length > width) width = row.length;

  const keys: string[] = [];
  const used = new Set<string>();
  for (let i = 0; i < width; i++) {
    const cell = head[i];
    let key =
      cell === null || cell === undefined || cell === ""
        ? `Column${i + 1}`
        : cell instanceof Date
          ? cell.toISOString()
          : String(cell);
    if (used.has(key)) {
      let n = 2;
      while (used.has(`${key}_${n}`)) n++;
      key = `${key}_${n}`;
    }
    used.add(key);
    keys.push(key);
  }

  const out: T[] = [];
  for (const row of body) {
    if (!row.some((v) => v !== null && v !== undefined && v !== "")) continue;
    const obj: Record<string, unknown> = {};
    keys.forEach((key, i) => {
      obj[key] = row[i] ?? null;
    });
    out.push(obj as T);
  }
  return out;
}
