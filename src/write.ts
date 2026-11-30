// Builds the parts of an .xlsx file and zips them.

import { dateToSerial, isDateOnly } from "./dates";
import { columnName, formatRange, MAX_COLS, MAX_ROWS, parseMerges, parseRange, type Range } from "./ranges";
import { formattedWidth, KIND_DATE, KIND_DATETIME, KIND_GENERAL, StyleSheet } from "./styles";
import type { CellStyle, ColumnSettings, Formula, SheetOptions, StyledCell, WorkbookInput, WriteOptions } from "./types";
import { cleanXmlText, escapeCellText, escapeXml, stripControls } from "./xml";
import { deflateRawSync } from "./deflate";
import { deflateRaw, writeZip, type ZipInput } from "./zip";

/** MIME type of .xlsx files, for Blob downloads and HTTP responses. */
export const XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const MAX_TEXT = 32_767;
const MAX_SHEET_NAME = 31;
const MAX_LINK = 2_079;
const AUTO_WIDTH_MIN = 6;
const AUTO_WIDTH_MAX = 60;

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const BOLD: CellStyle = { bold: true };
const LINK_STYLE: CellStyle = { color: "#0563C1", underline: true };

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
    for (const s of this.list) parts.push(`<si>${textElement(s)}</si>`);
    parts.push("</sst>");
    return parts.join("");
  }
}

function needsPreserve(s: string): boolean {
  if (!s) return false;
  return s.charCodeAt(0) <= 32 || s.charCodeAt(s.length - 1) <= 32 || s.indexOf("\n") !== -1 || s.indexOf("  ") !== -1;
}

function textElement(s: string): string {
  return needsPreserve(s) ? `<t xml:space="preserve">${escapeCellText(s)}</t>` : `<t>${escapeCellText(s)}</t>`;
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

const CELL_KEYS = new Set(["value", "style", "link"]);

/** A plain object made only of `value`, `style` and `link`. */
function isStyledCell(v: object): v is StyledCell {
  const proto = Object.getPrototypeOf(v);
  if (proto !== Object.prototype && proto !== null) return false;
  let any = false;
  for (const key in v) {
    if (!CELL_KEYS.has(key)) return false;
    any = true;
  }
  return any;
}

const LINK_SCHEMES = new Set(["http:", "https:", "mailto:"]);

/** Checks a link and returns it in normal form. Only http, https and mailto are allowed. */
export function checkLink(link: unknown): string {
  let url: URL;
  try {
    url = new URL(String(link).trim());
  } catch {
    throw new TypeError(`sheetr: invalid link ${JSON.stringify(link)}`);
  }
  if (!LINK_SCHEMES.has(url.protocol)) {
    throw new TypeError(`sheetr: links must use http, https or mailto, got ${JSON.stringify(link)}`);
  }
  const href = url.href;
  if (href.length > MAX_LINK) throw new RangeError(`sheetr: links can be at most ${MAX_LINK} characters`);
  return href;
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

/** Turns values into `<c>` elements. Text goes to shared strings, or inline when there are none. */
export class CellWriter {
  constructor(
    private readonly sst: SharedStrings | null,
    readonly styles: StyleSheet,
    private readonly utc: boolean,
  ) {}

  hasFormulas = false;
  /** Links in the sheet being written. */
  links: { ref: string; url: string }[] = [];

  private s(style: CellStyle | undefined): string {
    if (!style) return "";
    const xf = this.styles.xf(style, KIND_GENERAL);
    return xf ? ` s="${xf}"` : "";
  }

  private text(ref: string, s: string, value: string): CellResult {
    const text = truncate(cleanXmlText(value), MAX_TEXT);
    const xml = this.sst
      ? `<c r="${ref}"${s} t="s"><v>${this.sst.add(text)}</v></c>`
      : `<c r="${ref}"${s} t="inlineStr"><is>${textElement(text)}</is></c>`;
    return { xml, width: textLength(text) };
  }

  cell(value: unknown, ref: string, base: CellStyle | undefined): CellResult {
    if (typeof value === "object" && value !== null && !(value instanceof Date)) {
      if (isFormula(value)) return this.formula(value, ref, merge(base, value.style));
      if (isStyledCell(value)) {
        let style = merge(base, value.style);
        let v: unknown = value.value;
        if (value.link !== undefined && value.link !== null) {
          const url = checkLink(value.link);
          this.links.push({ ref, url });
          style = style ? { ...LINK_STYLE, ...style } : LINK_STYLE;
          if (v === undefined || v === null || v === "") v = url;
        }
        if ((v === undefined || v === null) && value.style) {
          const s = this.s(style);
          return s ? { xml: `<c r="${ref}"${s}/>`, width: 0 } : EMPTY;
        }
        return this.plain(v, ref, style);
      }
    }
    return this.plain(value, ref, base);
  }

  private plain(value: unknown, ref: string, style: CellStyle | undefined): CellResult {
    switch (typeof value) {
      case "string":
        return this.text(ref, this.s(style), value);
      case "number": {
        if (!Number.isFinite(value)) return this.text(ref, this.s(style), String(value));
        const code = style ? this.styles.resolve(style).numFmtCode : undefined;
        return {
          xml: `<c r="${ref}"${this.s(style)}><v>${Object.is(value, -0) ? 0 : value}</v></c>`,
          width: formattedWidth(value, code),
        };
      }
      case "boolean":
        return { xml: `<c r="${ref}"${this.s(style)} t="b"><v>${value ? 1 : 0}</v></c>`, width: 5 };
      case "bigint":
        return Number.isSafeInteger(Number(value))
          ? { xml: `<c r="${ref}"${this.s(style)}><v>${value}</v></c>`, width: String(value).length }
          : this.text(ref, this.s(style), String(value));
      case "object": {
        if (value === null) return EMPTY;
        if (value instanceof Date) return this.date(value, ref, style);
        if (isFormula(value)) return this.formula(value, ref, style);
        let json: string | undefined;
        try {
          json = JSON.stringify(value);
        } catch {
          json = undefined;
        }
        return this.text(ref, this.s(style), json ?? String(value));
      }
      default:
        return EMPTY;
    }
  }

  private date(d: Date, ref: string, style: CellStyle | undefined): CellResult {
    if (Number.isNaN(d.getTime())) return EMPTY;
    const serial = dateToSerial(d, this.utc);
    if (serial === null) return this.text(ref, this.s(style), d.toISOString());
    const dateOnly = isDateOnly(d, this.utc);
    const xf = this.styles.xf(style, dateOnly ? KIND_DATE : KIND_DATETIME);
    const code = style ? this.styles.resolve(style).numFmtCode : undefined;
    const width = code ? Math.max(8, code.replace(/"[^"]*"|\[[^\]]*\]|\\/g, "").length) : dateOnly ? 10 : 19;
    return { xml: `<c r="${ref}"${xf ? ` s="${xf}"` : ""}><v>${serial}</v></c>`, width };
  }

  private formula(f: Formula, ref: string, style: CellStyle | undefined): CellResult {
    const expr = f.formula.trim().replace(/^=/, "");
    if (!expr) return EMPTY;
    this.hasFormulas = true;
    const s = this.s(style);
    const fx = `<f>${escapeXml(expr)}</f>`;
    const v = f.value;
    if (typeof v === "number" && Number.isFinite(v)) {
      const code = style ? this.styles.resolve(style).numFmtCode : undefined;
      return { xml: `<c r="${ref}"${s}>${fx}<v>${v}</v></c>`, width: formattedWidth(v, code) };
    }
    if (typeof v === "boolean") {
      return { xml: `<c r="${ref}"${s} t="b">${fx}<v>${v ? 1 : 0}</v></c>`, width: 5 };
    }
    if (typeof v === "string") {
      const text = truncate(cleanXmlText(v), MAX_TEXT);
      return { xml: `<c r="${ref}"${s} t="str">${fx}<v>${escapeCellText(text)}</v></c>`, width: textLength(text) };
    }
    return { xml: `<c r="${ref}"${s}>${fx}</c>`, width: 10 };
  }
}

function merge(base: CellStyle | undefined, own: CellStyle | undefined): CellStyle | undefined {
  if (!own) return base;
  if (!base) return own;
  return { ...base, ...own };
}

/** The text of a header cell, for matching column settings by name. */
function headerText(cell: unknown): string | undefined {
  if (typeof cell === "object" && cell !== null && !(cell instanceof Date) && isStyledCell(cell)) cell = cell.value;
  if (cell === null || cell === undefined) return undefined;
  return String(cell);
}

/** Puts per-column settings in column order, matching object keys against the header row. */
function byColumn<T>(settings: ColumnSettings<T> | undefined, header: readonly unknown[], what: string): (T | undefined)[] {
  const out: (T | undefined)[] = [];
  if (settings === undefined || settings === null) return out;
  if (typeof settings !== "object") throw new TypeError(`sheetr: ${what} must be an array or an object`);
  if (Array.isArray(settings)) {
    settings.forEach((v, i) => {
      if (v !== null && v !== undefined) out[i] = v as T;
    });
    return out;
  }
  const named = settings as Readonly<Record<string, T | null | undefined>>;
  header.forEach((cell, i) => {
    const key = headerText(cell);
    if (key === undefined || !Object.prototype.hasOwnProperty.call(named, key)) return;
    const v = named[key];
    if (v !== null && v !== undefined) out[i] = v;
  });
  return out;
}

/** Builds one worksheet, row by row. Used by both the buffered and the streaming writer. */
export class SheetBuilder {
  readonly widths: number[] = [];
  maxCol = -1;
  maxRow = -1;
  /** The filter range, set by `tail()`. */
  filter: Range | null = null;

  private readonly header: boolean;
  private readonly headerStyle: CellStyle | undefined;
  private columnStyles: (CellStyle | undefined)[] | null = null;
  private readonly merges: Range[];
  private readonly mergeStarts = new Set<number>();
  private readonly filterRange: Range | null = null;

  constructor(
    private readonly options: SheetOptions,
    private readonly cells: CellWriter,
    objects: boolean,
  ) {
    cells.links = [];
    this.header = options.header ?? (objects || options.headerStyle !== undefined);
    this.headerStyle = this.header ? (options.headerStyle ? { bold: true, ...options.headerStyle } : BOLD) : undefined;
    this.merges = parseMerges(options.merge);
    for (const m of this.merges) {
      // Wide merged cells (often titles) don't widen their first column.
      if (m.c2 > m.c1) this.mergeStarts.add(m.r1 * MAX_COLS + m.c1);
    }
    const f = options.autoFilter;
    if (typeof f === "string") {
      this.filterRange = parseRange(f);
      if (!this.filterRange) throw new RangeError(`sheetr: invalid autoFilter range ${JSON.stringify(f)}`);
    } else if (f !== undefined && f !== null && typeof f !== "boolean") {
      throw new TypeError("sheetr: autoFilter must be true or a range such as \"A1:D20\"");
    }
  }

  private setupColumns(first: readonly unknown[]): void {
    const formats = byColumn(this.options.columnFormats, first, "columnFormats");
    const styles = byColumn(this.options.columnStyles, first, "columnStyles");
    const count = Math.max(formats.length, styles.length);
    if (!count) return;
    const list: (CellStyle | undefined)[] = [];
    for (let i = 0; i < count; i++) {
      const fmt = formats[i];
      const style = styles[i];
      if (style !== undefined && (typeof style !== "object" || style === null)) {
        throw new TypeError("sheetr: each entry of columnStyles must be a style object");
      }
      list[i] = fmt !== undefined ? { ...style, numFmt: fmt } : style;
    }
    this.columnStyles = list;
  }

  /** Returns the `<row>` element for a row, or "" when it has no cells. */
  row(cells: readonly unknown[], r: number): string {
    if (r >= MAX_ROWS) throw new RangeError(`sheetr: a sheet can have at most ${MAX_ROWS} rows`);
    if (cells.length > MAX_COLS) throw new RangeError(`sheetr: a row can have at most ${MAX_COLS} columns`);
    if (r === 0) this.setupColumns(cells);
    const isHeader = this.header && r === 0;
    const base = isHeader ? this.headerStyle : undefined;
    const columns = isHeader ? null : this.columnStyles;
    const rowNum = r + 1;
    const widths = this.widths;
    const checkMerges = this.mergeStarts.size > 0;
    let xml = "";
    for (let c = 0; c < cells.length; c++) {
      const result = this.cells.cell(cells[c], columnName(c) + rowNum, columns ? columns[c] : base);
      if (!result.xml) continue;
      xml += result.xml;
      if (c > this.maxCol) this.maxCol = c;
      if (checkMerges && this.mergeStarts.has(r * MAX_COLS + c)) continue;
      const w = isHeader ? result.width + 1 : result.width;
      if (w > (widths[c] ?? 0)) widths[c] = w;
    }
    if (!xml) return "";
    this.maxRow = r;
    return `<row r="${rowNum}">${xml}</row>`;
  }

  /** Everything before `<sheetData>`. */
  head(withDimension: boolean): string {
    const parts: string[] = [XML_HEAD, `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`];
    if (withDimension) {
      parts.push(`<dimension ref="${this.maxRow < 0 ? "A1" : `A1:${columnName(this.maxCol)}${this.maxRow + 1}`}"/>`);
    }
    if (this.options.freezeHeader) {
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
    const custom = Array.isArray(this.options.columnWidths) ? this.options.columnWidths : [];
    const widths = this.widths;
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
    return parts.join("");
  }

  /** Everything after `</sheetData>`. */
  tail(): string {
    const parts: string[] = [];
    if (this.filterRange) {
      this.filter = this.filterRange;
    } else if (this.options.autoFilter === true && this.maxRow >= 0) {
      this.filter = { r1: 0, c1: 0, r2: this.maxRow, c2: Math.max(this.maxCol, 0) };
    }
    if (this.filter) parts.push(`<autoFilter ref="${formatRange(this.filter)}"/>`);
    if (this.merges.length) {
      parts.push(`<mergeCells count="${this.merges.length}">`);
      for (const m of this.merges) parts.push(`<mergeCell ref="${formatRange(m)}"/>`);
      parts.push("</mergeCells>");
    }
    const links = this.cells.links;
    if (links.length) {
      parts.push("<hyperlinks>");
      const ids = this.linkIds();
      for (const link of links) parts.push(`<hyperlink ref="${link.ref}" r:id="${ids.get(link.url)}"/>`);
      parts.push("</hyperlinks>");
    }
    parts.push('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>');
    parts.push("</worksheet>");
    return parts.join("");
  }

  private linkIds(): Map<string, string> {
    const ids = new Map<string, string>();
    for (const link of this.cells.links) if (!ids.has(link.url)) ids.set(link.url, `rId${ids.size + 1}`);
    return ids;
  }

  /** The sheet's relationships part, or null when it has no links. */
  rels(): string | null {
    if (!this.cells.links.length) return null;
    let xml = XML_HEAD + `<Relationships xmlns="${NS_PKG_REL}">`;
    for (const [url, id] of this.linkIds()) {
      xml += `<Relationship Id="${id}" Type="${NS_REL}/hyperlink" Target="${escapeXml(url)}" TargetMode="External"/>`;
    }
    return `${xml}</Relationships>`;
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

/** The options of one sheet: the shared options with the sheet's own on top. */
type SheetEntry = [name: string, rows: readonly unknown[], options: SheetOptions];

function sheetList(data: WorkbookInput, options: WriteOptions): SheetEntry[] {
  if (Array.isArray(data)) return [[options.sheetName ?? "Sheet1", data, options]];
  if (typeof data === "object" && data !== null) {
    const entries = Object.entries(data as Record<string, unknown>);
    if (!entries.length) throw new TypeError("sheetr: the workbook needs at least one sheet");
    return entries.map(([name, value]) => {
      if (Array.isArray(value)) return [name, value, options];
      if (isObjectRow(value) && Array.isArray(value.rows)) {
        const { rows, ...own } = value as unknown as { rows: unknown[] } & SheetOptions;
        return [name, rows, { ...options, ...own }];
      }
      throw new TypeError(`sheetr: sheet "${name}" must be an array of rows or { rows, ...options }`);
    });
  }
  throw new TypeError('sheetr: data must be an array of rows or an object like { "Sheet name": rows }');
}

/** Quotes a sheet name for use in a formula or defined name: 'It''s'. */
function quoteSheet(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

export function contentTypesXml(paths: readonly string[], hasStrings: boolean): string {
  return (
    XML_HEAD +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    paths
      .map(
        (path) =>
          `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
      )
      .join("") +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    (hasStrings
      ? '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
      : "") +
    "</Types>"
  );
}

export const ROOT_RELS_XML =
  XML_HEAD +
  `<Relationships xmlns="${NS_PKG_REL}">` +
  `<Relationship Id="rId1" Type="${NS_REL}/officeDocument" Target="xl/workbook.xml"/>` +
  "</Relationships>";

/** workbook.xml. `filters[i]` is the filter range of sheet i, if any. */
export function workbookXml(names: readonly string[], filters: readonly (Range | null)[], hasFormulas: boolean): string {
  const sheets = names.map((name, i) => `<sheet name="${escapeXml(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`);
  const defined: string[] = [];
  filters.forEach((range, i) => {
    if (!range) return;
    const ref = `${quoteSheet(names[i]!)}!${formatRange(range, true)}`;
    defined.push(`<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${escapeXml(ref)}</definedName>`);
  });
  return (
    XML_HEAD +
    `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16384" windowHeight="8192"/></bookViews>' +
    `<sheets>${sheets.join("")}</sheets>` +
    (defined.length ? `<definedNames>${defined.join("")}</definedNames>` : "") +
    (hasFormulas ? '<calcPr calcId="0" fullCalcOnLoad="1"/>' : "") +
    "</workbook>"
  );
}

export function workbookRelsXml(sheetCount: number, hasStrings: boolean): string {
  let xml = XML_HEAD + `<Relationships xmlns="${NS_PKG_REL}">`;
  for (let i = 1; i <= sheetCount; i++) {
    xml += `<Relationship Id="rId${i}" Type="${NS_REL}/worksheet" Target="worksheets/sheet${i}.xml"/>`;
  }
  xml += `<Relationship Id="rId${sheetCount + 1}" Type="${NS_REL}/styles" Target="styles.xml"/>`;
  if (hasStrings) {
    xml += `<Relationship Id="rId${sheetCount + 2}" Type="${NS_REL}/sharedStrings" Target="sharedStrings.xml"/>`;
  }
  return `${xml}</Relationships>`;
}

function buildParts(data: WorkbookInput, options: WriteOptions): ZipInput[] {
  const sheets = sheetList(data, options);
  const sst = new SharedStrings();
  const styles = new StyleSheet();
  const writer = new CellWriter(sst, styles, options.utc === true);
  const encoder = new TextEncoder();
  const used = new Set<string>();

  const sheetParts: ZipInput[] = [];
  const names: string[] = [];
  const paths: string[] = [];
  const filters: (Range | null)[] = [];
  sheets.forEach(([name, rows, sheetOptions], i) => {
    names.push(sanitizeSheetName(name, used, i));
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    paths.push(path);

    const { table, objects } = toTable(rows);
    if (table.length > MAX_ROWS) throw new RangeError(`sheetr: a sheet can have at most ${MAX_ROWS} rows`);
    const builder = new SheetBuilder(sheetOptions, writer, objects);
    const body: string[] = [];
    for (let r = 0; r < table.length; r++) {
      const xml = builder.row(table[r]!, r);
      if (xml) body.push(xml);
    }
    const head = builder.head(true);
    const tail = builder.tail();
    const xml = head + (body.length ? `<sheetData>${body.join("")}</sheetData>` : "<sheetData/>") + tail;
    sheetParts.push({ name: path, data: encoder.encode(xml) });
    const rels = builder.rels();
    if (rels) sheetParts.push({ name: `xl/worksheets/_rels/sheet${i + 1}.xml.rels`, data: encoder.encode(rels) });
    filters.push(builder.filter);
  });

  const hasStrings = sst.size > 0;
  const parts: ZipInput[] = [
    { name: "[Content_Types].xml", data: encoder.encode(contentTypesXml(paths, hasStrings)) },
    { name: "_rels/.rels", data: encoder.encode(ROOT_RELS_XML) },
    { name: "xl/workbook.xml", data: encoder.encode(workbookXml(names, filters, writer.hasFormulas)) },
    { name: "xl/_rels/workbook.xml.rels", data: encoder.encode(workbookRelsXml(sheets.length, hasStrings)) },
    { name: "xl/styles.xml", data: encoder.encode(styles.toXml()) },
    ...sheetParts,
  ];
  if (hasStrings) parts.push({ name: "xl/sharedStrings.xml", data: encoder.encode(sst.toXml()) });
  return parts;
}

/**
 * Creates an .xlsx file. `data` is rows for one sheet (arrays or objects), or
 * `{ "Sheet name": rows }` for several sheets. The file is compressed unless
 * `compress: false` is set.
 */
export function toXlsx(data: WorkbookInput, options: WriteOptions = {}): Uint8Array {
  const parts = buildParts(data, options);
  if (options.compress !== false) {
    for (const part of parts) {
      const deflated = deflateRawSync(part.data);
      if (deflated.length < part.data.length) part.deflated = deflated;
    }
  }
  return writeZip(parts);
}

/**
 * Like `toXlsx`, but compresses with the runtime's CompressionStream when it
 * supports "deflate-raw" (faster for large files and slightly smaller), and
 * with sheetr's own compressor otherwise.
 */
export async function toXlsxAsync(data: WorkbookInput, options: WriteOptions = {}): Promise<Uint8Array> {
  const parts = buildParts(data, options);
  if (options.compress !== false) {
    for (const part of parts) {
      const deflated = (await deflateRaw(part.data)) ?? deflateRawSync(part.data);
      if (deflated.length < part.data.length) part.deflated = deflated;
    }
  }
  return writeZip(parts);
}

export { MAX_ROWS };
