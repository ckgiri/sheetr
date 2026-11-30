<div align="center">

<h1>sheetr</h1>

<h3>Create and read Excel .xlsx files in Node.js and browsers.</h3>

<p>
  <a href="https://www.npmjs.com/package/sheetr"><img src="https://img.shields.io/npm/v/sheetr?color=blue" alt="npm version"></a>
  <a href="https://github.com/ckgiri/sheetr/actions/workflows/ci.yml"><img src="https://github.com/ckgiri/sheetr/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="https://www.npmjs.com/package/sheetr?activeTab=dependencies"><img src="https://img.shields.io/badge/dependencies-0-brightgreen" alt="zero dependencies"></a>
  <a href="https://www.npmjs.com/package/sheetr"><img src="https://img.shields.io/npm/types/sheetr" alt="TypeScript types included"></a>
  <a href="LICENSE"><img src="https://img.shields.io/npm/l/sheetr" alt="MIT license"></a>
  <a href="CONTRIBUTING.md"><img src="https://img.shields.io/badge/contributions-welcome-brightgreen" alt="contributions welcome"></a>
</p>

<p>
  <a href="#installation">Installation</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="#reading-files">Reading files</a> ·
  <a href="#api">API</a> ·
  <a href="#options">Options</a> ·
  <a href="#contributing">Contributing</a>
</p>

</div>

**sheetr** is a lightweight, zero-dependency library that turns rows and objects into real Excel .xlsx files, and reads .xlsx files back into rows. It runs in Node.js and browsers using only standard web APIs. Dates stay dates, numbers stay numbers, and the files open in Excel without repair prompts.

```js
const file = toXlsx([
  { name: "Asha", age: 31, joined: new Date(2024, 0, 15) },
  { name: "Ravi", age: 28, joined: new Date(2024, 2, 1) },
]);
// → Uint8Array with a bold header row: name | age | joined
```

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/ckgiri/sheetr/main/docs/sheetr-preview-dark.png">
    <img src="https://raw.githubusercontent.com/ckgiri/sheetr/main/docs/sheetr-preview.png" alt="Code that passes four invoice rows to toXlsx() and saves invoices.xlsx, next to the resulting sheet read back with readXlsx(): a bold header row, Indian-format amounts, TRUE/FALSE values, dates and Hindi text." width="100%">
  </picture>
</p>

## ✨ Features

- 📝 **Write .xlsx**: from arrays of rows or arrays of objects, in one call
- 📖 **Read .xlsx**: get every sheet back as rows, or as objects with `toObjects`
- 📚 **Several sheets**: pass `{ "Sheet name": rows }` to write a whole workbook
- 📅 **Real dates**: `Date` values become Excel dates, and come back as `Date` objects
- 🧮 **Formulas**: write `{ formula: "SUM(A1:A3)" }`; reading returns the last calculated value
- 🎨 **Tidy output**: bold header, frozen first row and column widths that fit the content
- 🌍 **Any text**: Unicode, emoji and Hindi text are kept; characters XML can't hold are removed
- 🛡️ **Valid files**: sheet names, text and sizes are checked, so Excel never has to repair a file
- 🗜️ **Compression**: `toXlsxAsync` makes smaller files with the built-in CompressionStream
- 📦 **Zero dependencies**: its own small ZIP writer and reader, with TypeScript types included

## Installation

```bash
npm install sheetr
```

## Quick start

**Node.js**: write the file to disk.

```js
import { writeFileSync } from "node:fs";
import { toXlsx } from "sheetr";

const users = [
  { name: "Asha", email: "asha@example.com", active: true },
  { name: "Ravi", email: "ravi@example.com", active: false },
];

writeFileSync("users.xlsx", toXlsx(users, { freezeHeader: true }));
```

**Browser**: download the file.

```js
import { toXlsx, XLSX_MIME_TYPE } from "sheetr";

const blob = new Blob([toXlsx(users)], { type: XLSX_MIME_TYPE });
const link = document.createElement("a");
link.href = URL.createObjectURL(blob);
link.download = "users.xlsx";
link.click();
URL.revokeObjectURL(link.href);
```

**Several sheets, formulas and dates**

```js
const file = toXlsx({
  Orders: [
    ["Item", "Price", "Ordered on"],
    ["Pen", 20, new Date(2024, 4, 2)],
    ["Book", 350, new Date(2024, 4, 3, 14, 30)],
    ["Total", { formula: "SUM(B2:B3)" }],
  ],
  Customers: [{ id: 1, name: "Asha" }],
}, { header: true });
```

Array rows are written as they are. Object rows get a header row made from their keys, in the order they first appear.

## Reading files

`readXlsx` takes a `Uint8Array` (a Node.js `Buffer` works too) or an `ArrayBuffer`, and returns every sheet.

```js
import { readFileSync } from "node:fs";
import { readXlsx, toObjects } from "sheetr";

const book = await readXlsx(readFileSync("users.xlsx"));

book.sheets[0].name;            // "Sheet1"
book.sheets[0].rows;            // [["name", "email", "active"], ["Asha", "asha@example.com", true], ...]
toObjects(book.sheets[0].rows); // [{ name: "Asha", email: "asha@example.com", active: true }, ...]
```

In the browser, read a file from an `<input type="file">`:

```js
const book = await readXlsx(await input.files[0].arrayBuffer());
```

What you get back:

| In the cell | You get |
|---|---|
| Text | `string` |
| Number | `number` |
| TRUE / FALSE | `boolean` |
| Date or time (by its number format) | `Date` |
| Formula | its last calculated value |
| Error such as `#DIV/0!` | the error text as a `string` |
| Empty | `null` |

Every row has the same length. Gaps are filled with `null`.

## API

| Function | Returns | What it does |
|---|---|---|
| `toXlsx(data, options?)` | `Uint8Array` | Creates an .xlsx file. Fast and synchronous; the file is not compressed |
| `toXlsxAsync(data, options?)` | `Promise<Uint8Array>` | Same, but compressed. Large sheets are often several times smaller |
| `readXlsx(file, options?)` | `Promise<Workbook>` | Reads an .xlsx file: `{ sheets: [{ name, rows }] }` |
| `toObjects(rows)` | `object[]` | Turns rows into objects, using the first row as keys |
| `XLSX_MIME_TYPE` | `string` | The .xlsx MIME type, for Blobs and HTTP responses |

`data` is an array of rows for one sheet, or `{ "Sheet name": rows }` for several. A row is an array of cells or an object. A cell can be a `string`, `number`, `boolean`, `Date`, `null`, `undefined` or `{ formula, value? }`.

`toObjects` names empty header cells `Column1`, `Column2` and so on, adds `_2` to repeated names, and skips rows with no values.

## Options

For `toXlsx` and `toXlsxAsync`:

| Option | Default | What it does |
|---|---|---|
| `sheetName` | `"Sheet1"` | Sheet name when `data` is a single array of rows |
| `header` | `true` for object rows, `false` for array rows | Make the first row bold |
| `freezeHeader` | `false` | Keep the first row visible while scrolling |
| `columnWidths` | `"auto"` | `"auto"` fits each column to its content (up to 60 characters). An array such as `[20, null, 12]` sets widths in characters; `null` keeps a column automatic |
| `utc` | `false` | Write dates using UTC time instead of local time |

For `readXlsx`:

| Option | Default | What it does |
|---|---|---|
| `utc` | `false` | Return dates as UTC instead of local time. Use the same setting you wrote with |

## Notes

- **Dates**: Excel dates have no time zone. By default sheetr writes and reads the local time shown by the `Date`. On servers that run in UTC, or when you want the same result everywhere, set `utc: true` on both sides. Dates before 1900 or after 9999 are written as ISO text.
- **Formulas**: Excel calculates them when the file opens. Readers that don't calculate (including `readXlsx`) see `value` if you gave one, and `null` otherwise.
- **Text**: cells hold at most 32,767 characters, so longer text is cut. Control characters that XML 1.0 forbids are removed. Tabs and line breaks are kept.
- **Sheet names**: they are cut to 31 characters, `[ ] : * ? / \` become `_`, and repeated names get a number, such as `Sales (2)`.
- **Limits**: up to 1,048,576 rows and 16,384 columns per sheet, as in Excel. Non-finite numbers (`NaN`, `Infinity`) are written as text. Empty rows and columns at the end of a sheet are not kept when reading.
- **Not supported**: charts, images, pivot tables, comments, merged cells, cell colors and borders, number formats other than dates, password-protected files, the old .xls format and files over 4 GB (ZIP64).
- **Runtimes**: Node.js 18 or newer and current browsers. It uses only standard web APIs, so other modern runtimes should work too. `readXlsx` uses `DecompressionStream` when it can and a built-in decoder otherwise. `toXlsxAsync` writes an uncompressed file if the runtime has no `CompressionStream("deflate-raw")`.

## Contributing

**sheetr is open source and contributions are welcome.** Good places to start:

- **Files that read wrong**: an .xlsx file that `readXlsx` can't read or reads wrongly, reported in an [issue](https://github.com/ckgiri/sheetr/issues) with a small sample file.
- **Compatibility reports**: how the files look in spreadsheet apps you use.
- **New options**: open an issue first to talk about the idea.

```bash
git clone https://github.com/ckgiri/sheetr.git
cd sheetr
npm install
npm test
```

[CONTRIBUTING.md](CONTRIBUTING.md) covers setup, the project layout and the rules that keep sheetr reliable. Questions and ideas are welcome in [Discussions](https://github.com/ckgiri/sheetr/discussions), and everyone taking part follows the [Code of Conduct](CODE_OF_CONDUCT.md).

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE) © CK Giri
