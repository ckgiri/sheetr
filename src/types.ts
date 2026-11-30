/** A cell formula. `value` is an optional cached result shown before Excel recalculates. */
export interface Formula {
  formula: string;
  value?: string | number | boolean;
}

/** Values a cell can hold when writing. Anything else is written as text. */
export type CellValue = string | number | boolean | Date | Formula | null | undefined;

/** One row: an array of cells, or an object whose keys become the header row. */
export type Row = readonly unknown[] | object;

/** Rows for one sheet, or `{ "Sheet name": rows }` for several sheets. */
export type WorkbookInput = readonly Row[] | Readonly<Record<string, readonly Row[]>>;

export interface WriteOptions {
  /** Name of the sheet when `data` is a single array of rows. Default "Sheet1". */
  sheetName?: string;
  /** Make the first row bold. Default: true for object rows, false for array rows. */
  header?: boolean;
  /** Keep the first row visible while scrolling. Default false. */
  freezeHeader?: boolean;
  /** "auto" sizes columns to their content (default). An array sets widths in characters; null entries stay automatic. */
  columnWidths?: "auto" | readonly (number | null | undefined)[];
  /** Write dates using their UTC time instead of local time. Default false. */
  utc?: boolean;
}

export interface ReadOptions {
  /** Return dates as UTC instead of local time. Use the same setting you wrote with. Default false. */
  utc?: boolean;
}

/** A value read from a cell. Formulas return their last calculated value. */
export type ReadValue = string | number | boolean | Date | null;

export interface Sheet {
  name: string;
  /** Rows of cells. Every row has the same length; empty cells are null. */
  rows: ReadValue[][];
}

export interface Workbook {
  sheets: Sheet[];
}
