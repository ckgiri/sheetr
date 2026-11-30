// Builds styles.xml: fonts, fills, borders, number formats and cell formats,
// each written once no matter how many cells use it.

import type { BorderLine, BorderSides, CellStyle } from "./types";
import { cleanXmlText, escapeXml } from "./xml";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** What a cell holds, which picks the number format when the style has none. */
export const KIND_GENERAL = 0;
export const KIND_DATE = 1;
export const KIND_DATETIME = 2;
export type ValueKind = typeof KIND_GENERAL | typeof KIND_DATE | typeof KIND_DATETIME;

const RUPEE = String.fromCodePoint(0x20b9);
const EURO = String.fromCodePoint(0x20ac);

const DATE_CODE = "yyyy-mm-dd";
const DATETIME_CODE = "yyyy-mm-dd hh:mm:ss";

/** Named number formats. */
export const NUMBER_FORMATS: Readonly<Record<string, string>> = {
  integer: "#,##0",
  decimal: "#,##0.00",
  percent: "0%",
  date: DATE_CODE,
  datetime: DATETIME_CODE,
  // Indian grouping (12,34,567.50) whatever the computer's regional settings:
  // the commas are literal text, picked by the size of the number.
  inr:
    `[>=10000000]"${RUPEE}"##\\,##\\,##\\,##0.00;` +
    `[>=100000]"${RUPEE}"##\\,##\\,##0.00;` +
    `"${RUPEE}"#,##0.00`,
  usd: '"$"#,##0.00',
  eur: `"${EURO}"#,##0.00`,
};

// Built-in formats that look the same in every locale.
const BUILTIN_FORMATS: Readonly<Record<string, number>> = {
  General: 0,
  "0": 1,
  "0.00": 2,
  "#,##0": 3,
  "#,##0.00": 4,
  "0%": 9,
  "0.00%": 10,
  "0.00E+00": 11,
  "@": 49,
};

const FIRST_CUSTOM_FORMAT = 164;
const DEFAULT_FONT_SIZE = 11;
const DEFAULT_FONT = "Calibri";
const MAX_FORMAT_LENGTH = 255;
const MAX_FONT_NAME = 31;

/** Checks an Excel format code: closed quotes and brackets, at most four sections. */
function checkFormatCode(code: string): string {
  const clean = cleanXmlText(code);
  if (!clean.trim() || clean.length > MAX_FORMAT_LENGTH) {
    throw new TypeError(`sheetr: invalid number format ${JSON.stringify(code)}`);
  }
  let sections = 1;
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (ch === "\\") {
      i++;
    } else if (ch === '"') {
      const end = clean.indexOf('"', i + 1);
      if (end < 0) throw new TypeError(`sheetr: number format ${JSON.stringify(code)} has an unclosed quote`);
      i = end;
    } else if (ch === "[") {
      const end = clean.indexOf("]", i + 1);
      if (end < 0) throw new TypeError(`sheetr: number format ${JSON.stringify(code)} has an unclosed [`);
      i = end;
    } else if (ch === ";") {
      sections++;
    }
  }
  if (sections > 4) throw new TypeError(`sheetr: number format ${JSON.stringify(code)} has more than four sections`);
  return clean;
}

const HEX_RE = /^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/;

/** "#1a7f37" or "#abc" → "FF1A7F37". */
function argb(color: unknown, what: string): string {
  const m = typeof color === "string" ? HEX_RE.exec(color.trim()) : null;
  if (!m) throw new TypeError(`sheetr: ${what} must be a hex color such as "#1a7f37", got ${JSON.stringify(color)}`);
  let hex = m[1]!;
  if (hex.length === 3) hex = hex[0]! + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
  return `FF${hex.toUpperCase()}`;
}

const LINE_STYLES = new Set(["thin", "medium", "thick"]);

function lineStyle(line: unknown, fallback: string): string | null {
  if (line === undefined || line === null || line === false) return null;
  if (line === true) return fallback;
  if (typeof line === "string" && LINE_STYLES.has(line)) return line;
  throw new TypeError(`sheetr: border must be true, "thin", "medium" or "thick", got ${JSON.stringify(line)}`);
}

function borderXml(border: BorderLine | BorderSides): string | null {
  let sides: (string | null)[];
  let color: string | null = null;
  if (typeof border === "object" && border !== null) {
    const fallback = lineStyle(border.style ?? true, "thin")!;
    if (border.color !== undefined) color = argb(border.color, "border color");
    const { left, right, top, bottom } = border;
    sides =
      left === undefined && right === undefined && top === undefined && bottom === undefined
        ? [fallback, fallback, fallback, fallback]
        : [lineStyle(left, fallback), lineStyle(right, fallback), lineStyle(top, fallback), lineStyle(bottom, fallback)];
  } else {
    const all = lineStyle(border, "thin");
    sides = [all, all, all, all];
  }
  if (sides.every((s) => s === null)) return null;
  const names = ["left", "right", "top", "bottom"];
  let xml = "<border>";
  sides.forEach((s, i) => {
    const name = names[i]!;
    if (!s) xml += `<${name}/>`;
    else if (color) xml += `<${name} style="${s}"><color rgb="${color}"/></${name}>`;
    else xml += `<${name} style="${s}"/>`;
  });
  return `${xml}<diagonal/></border>`;
}

const H_ALIGN = new Set(["left", "center", "right"]);
const V_ALIGN: Readonly<Record<string, string>> = { top: "top", middle: "center", bottom: "bottom" };

/** A style turned into ids in this styles.xml. */
export interface ResolvedStyle {
  fontId: number;
  fillId: number;
  borderId: number;
  /** null: use the format for the kind of value. */
  numFmtId: number | null;
  numFmtCode: string | undefined;
  alignment: string;
}

/** Collects the styles used in a workbook and writes styles.xml. */
export class StyleSheet {
  private readonly fonts = new Map<string, number>();
  private readonly fills = new Map<string, number>();
  private readonly borders = new Map<string, number>();
  private readonly formats = new Map<string, number>();
  private readonly xfs = new Map<string, number>();
  private readonly resolved = new WeakMap<CellStyle, ResolvedStyle>();

  constructor() {
    this.add(this.fonts, `<font><sz val="${DEFAULT_FONT_SIZE}"/><name val="${DEFAULT_FONT}"/><family val="2"/></font>`);
    this.add(this.fills, '<fill><patternFill patternType="none"/></fill>');
    this.add(this.fills, '<fill><patternFill patternType="gray125"/></fill>');
    this.add(this.borders, "<border><left/><right/><top/><bottom/><diagonal/></border>");
    this.formats.set(DATE_CODE, FIRST_CUSTOM_FORMAT);
    this.formats.set(DATETIME_CODE, FIRST_CUSTOM_FORMAT + 1);
    // Fixed cell formats: 0 plain, 1 bold, 2 date, 3 date-time, 4 bold date, 5 bold date-time.
    const bold: CellStyle = { bold: true };
    this.xf(undefined, KIND_GENERAL);
    this.xf(bold, KIND_GENERAL);
    this.xf(undefined, KIND_DATE);
    this.xf(undefined, KIND_DATETIME);
    this.xf(bold, KIND_DATE);
    this.xf(bold, KIND_DATETIME);
  }

  private add(map: Map<string, number>, xml: string): number {
    let id = map.get(xml);
    if (id === undefined) {
      id = map.size;
      map.set(xml, id);
    }
    return id;
  }

  /** Number format id for a preset name or format code. */
  private formatId(numFmt: unknown): { id: number; code: string } {
    if (typeof numFmt !== "string") throw new TypeError(`sheetr: numFmt must be a string, got ${JSON.stringify(numFmt)}`);
    const code = NUMBER_FORMATS[numFmt] ?? checkFormatCode(numFmt);
    const builtin = BUILTIN_FORMATS[code];
    if (builtin !== undefined) return { id: builtin, code };
    let id = this.formats.get(code);
    if (id === undefined) {
      id = FIRST_CUSTOM_FORMAT + this.formats.size;
      this.formats.set(code, id);
    }
    return { id, code };
  }

  /** Checks a style and turns it into ids. The result is cached per style object. */
  resolve(style: CellStyle): ResolvedStyle {
    const cached = this.resolved.get(style);
    if (cached) return cached;
    if (typeof style !== "object" || style === null) {
      throw new TypeError(`sheetr: a style must be an object, got ${JSON.stringify(style)}`);
    }

    let font = "<font>";
    if (style.bold) font += "<b/>";
    if (style.italic) font += "<i/>";
    if (style.strike) font += "<strike/>";
    if (style.underline) font += "<u/>";
    let size = DEFAULT_FONT_SIZE;
    if (style.fontSize !== undefined) {
      size = style.fontSize;
      if (typeof size !== "number" || !Number.isFinite(size) || size < 1 || size > 409) {
        throw new TypeError(`sheetr: fontSize must be a number from 1 to 409, got ${JSON.stringify(style.fontSize)}`);
      }
      size = Math.round(size * 100) / 100;
    }
    font += `<sz val="${size}"/>`;
    if (style.color !== undefined) font += `<color rgb="${argb(style.color, "color")}"/>`;
    if (style.font !== undefined) {
      const name = typeof style.font === "string" ? cleanXmlText(style.font).trim() : "";
      if (!name || name.length > MAX_FONT_NAME) {
        throw new TypeError(`sheetr: font must be a font name of 1 to ${MAX_FONT_NAME} characters`);
      }
      font += name === DEFAULT_FONT ? `<name val="${DEFAULT_FONT}"/><family val="2"/>` : `<name val="${escapeXml(name)}"/>`;
    } else {
      font += `<name val="${DEFAULT_FONT}"/><family val="2"/>`;
    }
    font += "</font>";

    const fillId =
      style.fill === undefined
        ? 0
        : this.add(
            this.fills,
            `<fill><patternFill patternType="solid"><fgColor rgb="${argb(style.fill, "fill")}"/><bgColor indexed="64"/></patternFill></fill>`,
          );

    let borderId = 0;
    if (style.border !== undefined) {
      const xml = borderXml(style.border);
      if (xml) borderId = this.add(this.borders, xml);
    }

    let alignment = "";
    if (style.align !== undefined) {
      if (!H_ALIGN.has(style.align)) {
        throw new TypeError(`sheetr: align must be "left", "center" or "right", got ${JSON.stringify(style.align)}`);
      }
      alignment += ` horizontal="${style.align}"`;
    }
    if (style.valign !== undefined) {
      const v = V_ALIGN[style.valign];
      if (!v) throw new TypeError(`sheetr: valign must be "top", "middle" or "bottom", got ${JSON.stringify(style.valign)}`);
      alignment += ` vertical="${v}"`;
    }
    if (style.wrap) alignment += ' wrapText="1"';

    let numFmtId: number | null = null;
    let numFmtCode: string | undefined;
    if (style.numFmt !== undefined) {
      const f = this.formatId(style.numFmt);
      numFmtId = f.id;
      numFmtCode = f.code;
    }

    const result: ResolvedStyle = {
      fontId: this.add(this.fonts, font),
      fillId,
      borderId,
      numFmtId,
      numFmtCode,
      alignment: alignment ? `<alignment${alignment}/>` : "",
    };
    this.resolved.set(style, result);
    return result;
  }

  /** Cell format index for a style and the kind of value in the cell. */
  xf(style: CellStyle | undefined, kind: ValueKind): number {
    const r = style ? this.resolve(style) : null;
    const fontId = r?.fontId ?? 0;
    const fillId = r?.fillId ?? 0;
    const borderId = r?.borderId ?? 0;
    const alignment = r?.alignment ?? "";
    const numFmtId =
      r?.numFmtId ?? (kind === KIND_DATE ? FIRST_CUSTOM_FORMAT : kind === KIND_DATETIME ? FIRST_CUSTOM_FORMAT + 1 : 0);
    let xml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`;
    if (fontId) xml += ' applyFont="1"';
    if (fillId) xml += ' applyFill="1"';
    if (borderId) xml += ' applyBorder="1"';
    if (numFmtId) xml += ' applyNumberFormat="1"';
    xml += alignment ? ` applyAlignment="1">${alignment}</xf>` : "/>";
    return this.add(this.xfs, xml);
  }

  toXml(): string {
    const list = (tag: string, map: Map<string, number>) => `<${tag} count="${map.size}">${[...map.keys()].join("")}</${tag}>`;
    const formats = [...this.formats].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`);
    return (
      XML_HEAD +
      `<styleSheet xmlns="${NS_MAIN}">` +
      `<numFmts count="${formats.length}">${formats.join("")}</numFmts>` +
      list("fonts", this.fonts) +
      list("fills", this.fills) +
      list("borders", this.borders) +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      list("cellXfs", this.xfs) +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      "</styleSheet>"
    );
  }
}

/** Rough display width of a number in a format, in characters, for automatic column widths. */
export function formattedWidth(value: number, code: string | undefined): number {
  if (!code) return String(value).length;
  // The first section, with conditions and colors removed and each shown literal as one "x".
  const first = (code.split(";")[0] ?? "")
    .replace(/\[[^\]]*\]/g, "")
    .replace(/"([^"]*)"/g, (_m, t: string) => "x".repeat(t.length))
    .replace(/\\.|[_*]./g, "x");
  const dot = first.indexOf(".");
  const decimals = dot < 0 ? 0 : (first.slice(dot + 1).match(/[0#?]/g)?.length ?? 0);
  const percent = first.includes("%");
  const digits = String(Math.trunc(Math.abs(percent ? value * 100 : value))).length;
  const groups = first.includes(",") ? Math.floor((digits - 1) / 3) : 0;
  const extra = first.replace(/[0#?.,%]/g, "").length + (percent ? 1 : 0);
  return digits + groups + (decimals ? decimals + 1 : 0) + extra + (value < 0 ? 1 : 0);
}
