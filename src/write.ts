// Builds the parts of an .xlsx file and zips them.

import { dateToSerial, isDateOnly } from "./dates";
import type { Formula, WorkbookInput, WriteOptions } from "./types";
import { cleanXmlText, escapeCellText, escapeXml, stripControls } from "./xml";
import { deflateRaw, writeZip, type ZipInput } from "./zip";

/** MIME type of .xlsx files, for Blob downloads and HTTP responses. */
export const XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
const MAX_TEXT = 32_767;
const MAX_SHEET_NAME = 31;
const AUTO_WIDTH_MIN = 6;
const AUTO_WIDTH_MAX = 60;

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// Cell style indexes in styles.xml.
const STYLE_BOLD = 1;
const STYLE_DATE = 2;
const STYLE_DATETIME = 3;
const STYLE_BOLD_DATE = 4;
const STYLE_BOLD_DATETIME = 5;

const STYLES_XML =
  XML_HEAD +
  `<styleSheet xmlns="${NS_MAIN}">` +
  '<numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm:ss"/></numFmts>' +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="6">' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>' +
  '<xf numFmtId="165" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>' +
  "</cellXfs>" +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  "</styleSheet>";

class SharedStrings {
  private readonly index = new Map<string, number>();
  private readonly list: string[] = [];
  count = 0;

  add(text: string): number {
    this.count++;
    let i = this.index.get(text);
    if (i === undefined) {
      i = this.list.length;
      this.index.set(text, i);
      this.list.push(text);
    }
    return i;
  }

  get size(): number {
    return this.list.length;
  }

  toXml(): string {
    const parts: string[] = [
      XML_HEAD,
      `<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.list.length}">`,
    ];
    for (const s of this.list) {
      parts.push(needsPreserve(s) ? `<si><t xml:space="preserve">${escapeCellText(s)}</t></si>` : `<si><t>${escapeCellText(s)}</t></si>`);
    }
    parts.push("</sst>");
    return parts.join("");
  }
}

function needsPreserve(s: string): boolean {
  if (!s) return false;
  return s.charCodeAt(0) <= 32 || s.charCodeAt(s.length - 1) <= 32 || s.indexOf("\n") !== -1 || s.indexOf("  ") !== -1;
}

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

/** Cuts a string to `max` UTF-16 units without splitting a surrogate pair. */
function truncate(s: string, max: number): string {
  if (s.length <= max) return s;
  let cut = max;
  const c = s.charCodeAt(cut - 1);
  if (c >= 0xd800 && c <= 0xdbff) cut--;
  return s.slice(0, cut);
}

const SHEET_NAME_INVALID = /[[\]:*?/\\]/g;

/** Makes a valid, unique sheet name: at most 31 characters, none of []:*?/\ */
export function sanitizeSheetName(name: unknown, used: Set<string>, index: number): string {
  let base = stripControls(cleanXmlText(String(name ?? "")))
    .replace(SHEET_NAME_INVALID, "_")
    .trim();
  base = truncate(base, MAX_SHEET_NAME).replace(/^'+|'+$/g, "").trim();
  if (!base) base = `Sheet${index + 1}`;
  if (base.toLowerCase() === "history") base = `${base}_`;
  let result = base;
  for (let n = 2; used.has(result.toLowerCase()); n++) {
    const suffix = ` (${n})`;
    result = truncate(base, MAX_SHEET_NAME - suffix.length) + suffix;
  }
  used.add(result.toLowerCase());
  return result;
}

function isFormula(v: object): v is Formula {
  return typeof (v as Formula).formula === "string";
}

function textLength(s: string): number {
  if (s.indexOf("\n") === -1) return s.length;
  let max = 0;
  for (const line of s.split("\n")) max = Math.max(max, line.length);
  return max;
}

interface CellResult {
  xml: string;
  width: number;
}

const EMPTY: CellResult = { xml: "", width: 0 };

class SheetWriter {
  constructor(
    private readonly sst: SharedStrings,
    private readonly utc: boolean,
  ) {}

  hasFormulas = false;

  private text(ref: string, style: string, value: string): CellResult {
    const text = truncate(cleanXmlText(value), MAX_TEXT);
    return { xml: `<c r="${ref}"${style} t="s"><v>${this.sst.add(text)}</v></c>`, width: textLength(text) };
  }

  cell(value: unknown, ref: string, bold: boolean): CellResult {
    const style = bold ? ` s="${STYLE_BOLD}"` : "";
    switch (typeof value) {
      case "string":
        return this.text(ref, style, value);
      case "number":
        if (!Number.isFinite(value)) return this.text(ref, style, String(value));
        return { xml: `<c r="${ref}"${style}><v>${Object.is(value, -0) ? 0 : value}</v></c>`, width: String(value).length };
      case "boolean":
        return { xml: `<c r="${ref}"${style} t="b"><v>${value ? 1 : 0}</v></c>`, width: 5 };
      case "bigint":
        return Number.isSafeInteger(Number(value))
          ? { xml: `<c r="${ref}"${style}><v>${value}</v></c>`, width: String(value).length }
          : this.text(ref, style, String(value));
      case "object": {
        if (value === null) return EMPTY;
        if (value instanceof Date) return this.date(value, ref, bold);
        if (isFormula(value)) return this.formula(value, ref, style);
        let json: string | undefined;
        try {
          json = JSON.stringify(value);
        } catch {
          json = undefined;
        }
        return this.text(ref, style, json ?? String(value));
      }
      default:
        return EMPTY;
    }
  }

  private date(d: Date, ref: string, bold: boolean): CellResult {
    if (Number.isNaN(d.getTime())) return EMPTY;
    const serial = dateToSerial(d, this.utc);
    if (serial === null) return this.text(ref, bold ? ` s="${STYLE_BOLD}"` : "", d.toISOString());
    const dateOnly = isDateOnly(d, this.utc);
    const s = dateOnly ? (bold ? STYLE_BOLD_DATE : STYLE_DATE) : bold ? STYLE_BOLD_DATETIME : STYLE_DATETIME;
    return { xml: `<c r="${ref}" s="${s}"><v>${serial}</v></c>`, width: dateOnly ? 10 : 19 };
  }

  private formula(f: Formula, ref: string, style: string): CellResult {
    const expr = f.formula.trim().replace(/^=/, "");
    if (!expr) return EMPTY;
    this.hasFormulas = true;
    const fx = `<f>${escapeXml(expr)}</f>`;
    const v = f.value;
    if (typeof v === "number" && Number.isFinite(v)) {
      return { xml: `<c r="${ref}"${style}>${fx}<v>${v}</v></c>`, width: String(v).length };
    }
    if (typeof v === "boolean") {
      return { xml: `<c r="${ref}"${style} t="b">${fx}<v>${v ? 1 : 0}</v></c>`, width: 5 };
    }
    if (typeof v === "string") {
      const text = truncate(cleanXmlText(v), MAX_TEXT);
      return { xml: `<c r="${ref}"${style} t="str">${fx}<v>${escapeCellText(text)}</v></c>`, width: textLength(text) };
    }
    return { xml: `<c r="${ref}"${style}>${fx}</c>`, width: 10 };
  }
}

function isObjectRow(row: unknown): row is Record<string, unknown> {
  return typeof row === "object" && row !== null && !Array.isArray(row);
}

/** Turns rows (arrays or objects) into a table of cell arrays. */
function toTable(rows: readonly unknown[]): { table: unknown[][]; objects: boolean } {
  let keys: string[] | null = null;
  const seen = new Set<string>();
  for (const row of rows) {
    if (!isObjectRow(row)) continue;
    keys ??= [];
    for (const key of Object.keys(row)) {
      if (!seen.has(key)) {
        seen.add(key);
        keys.push(key);
      }
    }
  }
  const table: unknown[][] = [];
  if (keys) table.push(keys);
  for (const row of rows) {
    if (Array.isArray(row)) table.push(row);
    else if (keys && isObjectRow(row)) table.push(keys.map((k) => row[k]));
    else table.push([]);
  }
  return { table, objects: keys !== null };
}

function sheetXml(rows: readonly unknown[], options: WriteOptions, writer: SheetWriter): string {
  const { table, objects } = toTable(rows);
  if (table.length > MAX_ROWS) throw new RangeError(`sheetr: a sheet can have at most ${MAX_ROWS} rows`);
  const boldHeader = options.header ?? objects;
  const widths: number[] = [];
  const body: string[] = [];
  let maxCol = -1;
  let maxRow = -1;

  for (let r = 0; r < table.length; r++) {
    const row = table[r]!;
    if (row.length > MAX_COLS) throw new RangeError(`sheetr: a row can have at most ${MAX_COLS} columns`);
    const bold = boldHeader && r === 0;
    const rowNum = r + 1;
    let cells = "";
    for (let c = 0; c < row.length; c++) {
      const result = writer.cell(row[c], columnName(c) + rowNum, bold);
      if (!result.xml) continue;
      cells += result.xml;
      if (c > maxCol) maxCol = c;
      const w = bold ? result.width + 1 : result.width;
      if (w > (widths[c] ?? 0)) widths[c] = w;
    }
    if (cells) {
      body.push(`<row r="${rowNum}">${cells}</row>`);
      maxRow = r;
    }
  }

  const parts: string[] = [XML_HEAD, `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`];
  parts.push(`<dimension ref="${maxRow < 0 ? "A1" : `A1:${columnName(maxCol)}${maxRow + 1}`}"/>`);
  if (options.freezeHeader && table.length > 0) {
    parts.push(
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>',
    );
  } else {
    parts.push('<sheetViews><sheetView workbookViewId="0"/></sheetViews>');
  }
  parts.push('<sheetFormatPr defaultRowHeight="15"/>');

  const cols: string[] = [];
  // Given widths win; other columns are sized to their content.
  const custom = Array.isArray(options.columnWidths) ? options.columnWidths : [];
  const count = Math.min(Math.max(widths.length, custom.length), MAX_COLS);
  for (let i = 0; i < count; i++) {
    const given = custom[i];
    let width: number | undefined;
    if (typeof given === "number" && Number.isFinite(given) && given > 0) {
      width = Math.min(given, 255);
    } else if (widths[i]) {
      width = Math.min(Math.max(widths[i]! + 2, AUTO_WIDTH_MIN), AUTO_WIDTH_MAX);
    }
    if (width !== undefined) cols.push(`<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`);
  }
  if (cols.length) parts.push(`<cols>${cols.join("")}</cols>`);

  parts.push(body.length ? `<sheetData>${body.join("")}</sheetData>` : "<sheetData/>");
  parts.push('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>');
  parts.push("</worksheet>");
  return parts.join("");
}

function sheetList(data: WorkbookInput, options: WriteOptions): [string, readonly unknown[]][] {
  if (Array.isArray(data)) return [[options.sheetName ?? "Sheet1", data]];
  if (typeof data === "object" && data !== null) {
    const entries = Object.entries(data as Record<string, unknown>);
    if (!entries.length) throw new TypeError("sheetr: the workbook needs at least one sheet");
    return entries.map(([name, rows]) => {
      if (!Array.isArray(rows)) throw new TypeError(`sheetr: sheet "${name}" must be an array of rows`);
      return [name, rows];
    });
  }
  throw new TypeError('sheetr: data must be an array of rows or an object like { "Sheet name": rows }');
}

function buildParts(data: WorkbookInput, options: WriteOptions): ZipInput[] {
  const sheets = sheetList(data, options);
  const sst = new SharedStrings();
  const writer = new SheetWriter(sst, options.utc === true);
  const encoder = new TextEncoder();
  const used = new Set<string>();
  const n = sheets.length;

  const sheetParts: ZipInput[] = [];
  const sheetEntries: string[] = [];
  const sheetRels: string[] = [];
  const overrides: string[] = [];
  sheets.forEach(([name, rows], i) => {
    const safeName = sanitizeSheetName(name, used, i);
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    sheetParts.push({ name: path, data: encoder.encode(sheetXml(rows, options, writer)) });
    sheetEntries.push(`<sheet name="${escapeXml(safeName)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`);
    sheetRels.push(`<Relationship Id="rId${i + 1}" Type="${NS_REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`);
    overrides.push(
      `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    );
  });

  const hasStrings = sst.size > 0;
  const contentTypes =
    XML_HEAD +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    overrides.join("") +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    (hasStrings
      ? '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
      : "") +
    "</Types>";

  const rootRels =
    XML_HEAD +
    `<Relationships xmlns="${NS_PKG_REL}">` +
    `<Relationship Id="rId1" Type="${NS_REL}/officeDocument" Target="xl/workbook.xml"/>` +
    "</Relationships>";

  const workbook =
    XML_HEAD +
    `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16384" windowHeight="8192"/></bookViews>' +
    `<sheets>${sheetEntries.join("")}</sheets>` +
    (writer.hasFormulas ? '<calcPr calcId="0" fullCalcOnLoad="1"/>' : "") +
    "</workbook>";

  const workbookRels =
    XML_HEAD +
    `<Relationships xmlns="${NS_PKG_REL}">` +
    sheetRels.join("") +
    `<Relationship Id="rId${n + 1}" Type="${NS_REL}/styles" Target="styles.xml"/>` +
    (hasStrings ? `<Relationship Id="rId${n + 2}" Type="${NS_REL}/sharedStrings" Target="sharedStrings.xml"/>` : "") +
    "</Relationships>";

  const parts: ZipInput[] = [
    { name: "[Content_Types].xml", data: encoder.encode(contentTypes) },
    { name: "_rels/.rels", data: encoder.encode(rootRels) },
    { name: "xl/workbook.xml", data: encoder.encode(workbook) },
    { name: "xl/_rels/workbook.xml.rels", data: encoder.encode(workbookRels) },
    { name: "xl/styles.xml", data: encoder.encode(STYLES_XML) },
    ...sheetParts,
  ];
  if (hasStrings) parts.push({ name: "xl/sharedStrings.xml", data: encoder.encode(sst.toXml()) });
  return parts;
}

/**
 * Creates an .xlsx file. `data` is rows for one sheet (arrays or objects), or
 * `{ "Sheet name": rows }` for several sheets. Entries are stored without
 * compression; use `toXlsxAsync` for smaller files.
 */
export function toXlsx(data: WorkbookInput, options: WriteOptions = {}): Uint8Array {
  return writeZip(buildParts(data, options));
}

/**
 * Like `toXlsx`, but compresses the file with CompressionStream when the
 * runtime supports "deflate-raw". Falls back to an uncompressed file otherwise.
 */
export async function toXlsxAsync(data: WorkbookInput, options: WriteOptions = {}): Promise<Uint8Array> {
  const parts = buildParts(data, options);
  for (const part of parts) {
    const deflated = await deflateRaw(part.data);
    if (deflated === null) break;
    if (deflated.length < part.data.length) part.deflated = deflated;
  }
  return writeZip(parts);
}
