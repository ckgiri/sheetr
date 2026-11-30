# Changelog

## 1.2.1

No changes to how the library behaves; upgrading is safe.

- A live demo you can try in the browser: https://ckgiri.github.io/sheetr/, linked from the README.

## 1.2.0

Smaller files from `toXlsx`. Existing code keeps working; files are now compressed by default.

- `toXlsx` compresses the file with a new built-in DEFLATE compressor, so the synchronous API makes small files too: a 50,000-row, 5-column sheet is about 1.7 MB instead of 12 MB.
- New `compress` option for `toXlsx` and `toXlsxAsync`: `compress: false` writes uncompressed files, as `toXlsx` did before, which is faster for very large sheets.
- `toXlsxAsync` now compresses on runtimes without `CompressionStream("deflate-raw")` (such as Node.js 18) too, using the built-in compressor.

## 1.1.0

Styles, number formats, merged cells, filters, links and a streaming writer. Existing code keeps working: plain values and options behave as before.

- Cell styles: a cell can be `{ value, style }` with `bold`, `italic`, `underline`, `strike`, `color`, `fill`, `fontSize`, `font`, `align`, `valign`, `wrap`, `border` (all sides, per side, with color) and `numFmt`. Each font, fill, border and cell format is written to styles.xml once.
- `headerStyle` styles the header row, and `columnStyles` styles whole columns, by position or by header text.
- Number formats: any Excel format code, or a preset: `"integer"`, `"decimal"`, `"percent"`, `"date"`, `"datetime"`, `"inr"` (₹ with Indian grouping on any computer), `"usd"` and `"eur"`. `columnFormats` sets a format per column.
- `merge: ["A1:C1"]` merges ranges. Invalid and overlapping ranges throw.
- `autoFilter: true` (or a range) adds filter buttons to the header row.
- Links: `{ value, link }` makes a clickable cell. Only http, https and mailto addresses are allowed.
- Several sheets can each have their own options: `{ "Sales": { rows, merge, columnFormats } }`.
- `xlsxStream(rows, options?)` writes a one-sheet file as a `ReadableStream`, row by row, from any iterable or async iterable. Memory stays flat for millions of rows, and the file is compressed when the runtime supports it.
- `readXlsx` also returns each sheet's merged ranges (`merges`) and hyperlinks (`links`).
- Automatic column widths allow for number formats, and a merged title no longer widens its first column.

## 1.0.1

No changes to how the library behaves; upgrading is safe.

- README: a picture of the library in action, and links to the new contributing guide, Discussions and Code of Conduct.
- The project is open to contributors: contributing guide, code of conduct, security policy, and issue and pull request templates.
- Added a GitHub Actions workflow that publishes new versions to npm with provenance.

## 1.0.0

First release: create and read Excel .xlsx files with zero dependencies.

- `toXlsx(data, options?)` writes an .xlsx file from arrays of rows or arrays of objects (object keys become a bold header row), or from `{ "Sheet name": rows }` for several sheets.
- `toXlsxAsync(data, options?)` writes a compressed file with `CompressionStream("deflate-raw")`, and falls back to an uncompressed file where that isn't available.
- Cells can be text, numbers, booleans, dates (written with date or date-time formats), empty, or formulas (`{ formula, value? }`).
- Options: `sheetName`, `header`, `freezeHeader`, `columnWidths` (automatic or set by hand) and `utc`.
- Valid output: sheet names are cleaned and made unique, text is XML-escaped, characters XML 1.0 forbids are removed, and long text is cut to Excel's 32,767-character limit.
- `readXlsx(file, options?)` reads every sheet: shared and inline strings, numbers, booleans, errors, cached formula values and dates (detected from built-in and custom number formats, including the 1904 date system). Gaps in sparse sheets are filled with `null`.
- `toObjects(rows)` turns rows into objects using the first row as keys.
- Its own small ZIP writer and reader with CRC-32 checks, plus a built-in DEFLATE decoder for runtimes without `DecompressionStream("deflate-raw")`.
- Works in Node.js 18+ and browsers. ESM and CommonJS builds with TypeScript types.

## 0.0.1

Name reservation. No working code.
