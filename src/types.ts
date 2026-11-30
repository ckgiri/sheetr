/** A cell formula. `value` is an optional cached result shown before Excel recalculates. */
export interface Formula {
  formula: string;
  value?: string | number | boolean;
  /** How the cell looks. */
  style?: CellStyle;
}

/** Values a cell can hold when writing. Anything else is written as text. */
export type CellValue = string | number | boolean | Date | Formula | null | undefined;

/**
 * A cell with a style or a link: `{ value: 1250, style: { bold: true } }` or
 * `{ value: "Docs", link: "https://example.com" }`.
 */
export interface StyledCell {
  value?: string | number | boolean | Date | null;
  style?: CellStyle;
  /** An http, https or mailto address. The cell shows `value`, or the address when there is no value. */
  link?: string;
}

/** Anything a cell can hold when writing. */
export type Cell = CellValue | StyledCell;

/** A border line: `true` is "thin". */
export type BorderLine = boolean | "thin" | "medium" | "thick";

/** Borders on some sides. With no side given, all four sides get `style`. */
export interface BorderSides {
  top?: BorderLine;
  right?: BorderLine;
  bottom?: BorderLine;
  left?: BorderLine;
  /** Line for sides set to `true`, and for all sides when none is given. Default "thin". */
  style?: "thin" | "medium" | "thick";
  /** Hex color such as "#888888". Default: automatic (black). */
  color?: string;
}

/** Named number formats. Any other string is used as an Excel format code. */
export type NumberFormatPreset = "integer" | "decimal" | "percent" | "date" | "datetime" | "inr" | "usd" | "eur";

/** A named format or an Excel format code such as "#,##0.00" or "dd-mm-yyyy". */
export type NumberFormat = NumberFormatPreset | (string & {});

/** How a cell looks. Colors are hex strings such as "#1a7f37" or "#fff". */
export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Text color. */
  color?: string;
  /** Background color. */
  fill?: string;
  /** Font size in points. Default 11. */
  fontSize?: number;
  /** Font name. Default "Calibri". */
  font?: string;
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  /** Wrap long text onto several lines. */
  wrap?: boolean;
  border?: BorderLine | BorderSides;
  numFmt?: NumberFormat;
}

/** One row: an array of cells, or an object whose keys become the header row. */
export type Row = readonly unknown[] | object;

/**
 * Settings per column: an array by position (`[a, null, c]`), or an object
 * keyed by header text (`{ amount: x }`).
 */
export type ColumnSettings<T> = readonly (T | null | undefined)[] | Readonly<Record<string, T | null | undefined>>;

/** Options that can differ from sheet to sheet. */
export interface SheetOptions {
  /** Style the first row as a header (bold). Default: true for object rows or when `headerStyle` is set, false otherwise. */
  header?: boolean;
  /** Style for the header row, added on top of bold. */
  headerStyle?: CellStyle;
  /** Keep the first row visible while scrolling. Default false. */
  freezeHeader?: boolean;
  /** "auto" sizes columns to their content (default). An array sets widths in characters; null entries stay automatic. */
  columnWidths?: "auto" | readonly (number | null | undefined)[];
  /** A number format per column. Header cells are left alone. */
  columnFormats?: ColumnSettings<NumberFormat>;
  /** A style per column. Header cells are left alone. */
  columnStyles?: ColumnSettings<CellStyle>;
  /** Ranges to merge, such as ["A1:C1"]. Ranges must not overlap. */
  merge?: readonly string[];
  /** Add filter buttons: `true` covers the header row and all rows below it, or give a range such as "A1:D20". */
  autoFilter?: boolean | string;
}

/** One sheet with its own options, for `{ "Sheet name": { rows, ...options } }`. */
export interface SheetInput extends SheetOptions {
  rows: readonly Row[];
}

/** Rows for one sheet, or `{ "Sheet name": rows }` (or `{ rows, ...options }`) for several sheets. */
export type WorkbookInput = readonly Row[] | Readonly<Record<string, readonly Row[] | SheetInput>>;

export interface WriteOptions extends SheetOptions {
  /** Name of the sheet when `data` is a single array of rows. Default "Sheet1". */
  sheetName?: string;
  /** Write dates using their UTC time instead of local time. Default false. */
  utc?: boolean;
  /**
   * Compress the file. Default true. `false` writes faster but the file is several times larger.
   * xlsxStream compresses only when the runtime supports CompressionStream("deflate-raw").
   */
  compress?: boolean;
}

export type StreamOptions = WriteOptions;

export interface ReadOptions {
  /** Return dates as UTC instead of local time. Use the same setting you wrote with. Default false. */
  utc?: boolean;
}

/** A value read from a cell. Formulas return their last calculated value. */
export type ReadValue = string | number | boolean | Date | null;

/** A hyperlink read from a sheet. */
export interface SheetLink {
  /** The cell or range, such as "B2". */
  ref: string;
  /** The address. Links to a place in the workbook start with "#", such as "#Sheet2!A1". */
  url: string;
}

export interface Sheet {
  name: string;
  /** Rows of cells. Every row has the same length; empty cells are null. */
  rows: ReadValue[][];
  /** Merged ranges, such as ["A1:C1"]. */
  merges: string[];
  /** Hyperlinks in the sheet. */
  links: SheetLink[];
}

export interface Workbook {
  sheets: Sheet[];
}
