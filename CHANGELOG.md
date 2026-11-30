# Changelog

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
