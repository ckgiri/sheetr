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
  <a href="https://ckgiri.github.io/sheetr/"><b>Try it live</b></a> ·
  <a href="#installation">Installation</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="#styles-and-number-formats">Styles</a> ·
  <a href="#merged-cells-filters-and-links">Merges, filters, links</a> ·
  <a href="#large-files">Large files</a> ·
  <a href="#reading-files">Reading files</a> ·
  <a href="#api">API</a> ·
  <a href="#options">Options</a> ·
  <a href="#contributing">Contributing</a> ·
  <a href="#sponsors">Sponsors</a>
</p>

</div>

**sheetr** is a lightweight, zero-dependency library that turns rows and objects into real Excel .xlsx files, and reads .xlsx files back into rows. It runs in Node.js and browsers using only standard web APIs. Dates stay dates, numbers stay numbers, and the files open in Excel without repair prompts.

**[Try it live →](https://ckgiri.github.io/sheetr/)** create a styled Excel file and read your own .xlsx, right in the browser.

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
- 🖌️ **Cell styles**: bold, italic, colors, fills, borders, fonts, alignment and wrapping, per cell, per column or for the header
- 💰 **Number formats**: any Excel format code, plus presets such as `"percent"`, `"date"` and `"inr"` (₹ with Indian grouping)
- 🔗 **Merges, filters and links**: merge ranges, add filter buttons to the header, and link cells to web pages or email
- 🌊 **Streaming**: `xlsxStream` writes millions of rows with flat memory use
- 🌍 **Any text**: Unicode, emoji and Hindi text are kept; characters XML can't hold are removed
- 🛡️ **Valid files**: sheet names, text and sizes are checked, so Excel never has to repair a file
- 🗜️ **Compressed files**: every file is compressed, synchronously too, with a built-in compressor; a 50,000-row sheet is about 1.7 MB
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

Each sheet can have its own options: give `{ rows, ...options }` instead of plain rows. Options passed to `toXlsx` apply to every sheet, and a sheet's own options win.

```js
const file = toXlsx({
  Sales: { rows: sales, autoFilter: true, columnFormats: { amount: "inr" } },
  Notes: notes,
}, { freezeHeader: true });
```

## Styles and number formats

Any cell can be `{ value, style }`. Plain values still work everywhere.

```js
const file = toXlsx([
  { item: "Pen", price: 20, share: 0.125, ordered: new Date(2024, 4, 2) },
  { item: "Book", price: 1234567.5, share: 0.875, ordered: new Date(2024, 4, 3) },
  { item: { value: "Total", style: { bold: true } },
    price: { formula: "SUM(B2:B3)", style: { bold: true, border: { top: true } } } },
], {
  headerStyle: { fill: "#1a7f37", color: "#ffffff" },
  columnFormats: { price: "inr", share: "percent", ordered: "dd-mm-yyyy" },
});
// price shows as ₹12,34,567.50, share as 88%, ordered as 03-05-2024
```

| Style | Example | What it does |
|---|---|---|
| `bold`, `italic`, `underline`, `strike` | `bold: true` | Font emphasis |
| `color` | `color: "#1a7f37"` | Text color (`#rgb` or `#rrggbb`) |
| `fill` | `fill: "#fff3cd"` | Background color |
| `fontSize` | `fontSize: 14` | Font size in points (default 11) |
| `font` | `font: "Arial"` | Font name (default Calibri) |
| `align` | `align: "center"` | `"left"`, `"center"` or `"right"` |
| `valign` | `valign: "top"` | `"top"`, `"middle"` or `"bottom"` |
| `wrap` | `wrap: true` | Wrap long text onto several lines |
| `border` | `border: true` | `true` (thin), `"thin"`, `"medium"`, `"thick"`, or sides: `{ bottom: "thick", color: "#888" }` |
| `numFmt` | `numFmt: "#,##0.00"` | A number format preset or an Excel format code |

Each font, fill, border and format is written to the file once, however many cells use it. A cell with only a style, such as `{ style: { fill: "#eee" } }`, is written as a styled empty cell. A bad style (such as `color: "green"`) throws a `TypeError`.

Styles add up: a column style (`columnStyles`, `columnFormats`) is the base, and a cell's own style overrides it. The header row gets `headerStyle` on top of bold; set `bold: false` in it to turn bold off. Column settings take an array by position (`[null, "inr"]`) or an object keyed by the text in the first row (`{ price: "inr" }`). They skip the header row. When a title sits above the header row, use the array form.

**Number format presets**

| Preset | Format | 1234567.5 shows as |
|---|---|---|
| `"integer"` | `#,##0` | 1,234,568 |
| `"decimal"` | `#,##0.00` | 1,234,567.50 |
| `"percent"` | `0%` | 0.256 shows as 26% |
| `"date"` | `yyyy-mm-dd` | a date shows as 2024-05-06 |
| `"datetime"` | `yyyy-mm-dd hh:mm:ss` | a date shows as 2024-05-06 13:45:10 |
| `"inr"` | ₹ with Indian grouping | ₹12,34,567.50 |
| `"usd"` | `"$"#,##0.00` | $1,234,567.50 |
| `"eur"` | `"€"#,##0.00` | €1,234,567.50 |

Any other string is used as an Excel format code, such as `"0.000"`, `"dd-mm-yyyy"` or `"#,##0.00;[Red]-#,##0.00"`. Dates without a format keep the `yyyy-mm-dd` and `yyyy-mm-dd hh:mm:ss` formats.

## Merged cells, filters and links

```js
const file = toXlsx([
  [{ value: "Team contacts", style: { bold: true, align: "center" } }],
  ["Name", "Email", "Profile"],
  ["Asha", { value: "Mail Asha", link: "mailto:asha@example.com" }, { value: "Profile", link: "https://example.com/asha" }],
  ["Ravi", { value: "Mail Ravi", link: "mailto:ravi@example.com" }, { value: "Profile", link: "https://example.com/ravi" }],
], {
  merge: ["A1:C1"],
  autoFilter: "A2:C4",
});
```

- **`merge`** takes ranges such as `"A1:C1"`. Each range must cover two or more cells, and ranges must not overlap; a bad range throws a `RangeError`. Put the value in the top-left cell. A merged title doesn't widen its first column.
- **`autoFilter: true`** adds filter buttons to the first row, covering all rows below it. Give a range such as `"A2:C4"` to choose the area yourself.
- **Links**: `{ value, link }` makes a clickable cell. Only `http:`, `https:` and `mailto:` addresses are allowed; anything else (such as `javascript:` or `file:`) throws a `TypeError`. Without a `value`, the cell shows the address. Links are blue and underlined unless the cell's style says otherwise.

## Large files

`xlsxStream(rows, options?)` writes a one-sheet file as a `ReadableStream<Uint8Array>`. It takes any iterable or async iterable of rows, such as a generator reading from a database, and writes each row as it comes, so memory use stays flat even for millions of rows. The file is compressed when the runtime supports `CompressionStream("deflate-raw")`.

```js
import { createWriteStream } from "node:fs";
import { Readable } from "node:stream";
import { xlsxStream } from "sheetr";

async function* rows() {
  for await (const order of db.orders()) yield { id: order.id, total: order.total, placed: order.placedAt };
}

Readable.fromWeb(xlsxStream(rows(), { columnFormats: { total: "inr" } })).pipe(createWriteStream("orders.xlsx"));
```

In the browser, or in a server that works with web streams, return it directly: `new Response(xlsxStream(rows()), { headers: { "Content-Type": XLSX_MIME_TYPE } })`.

It takes the same options as `toXlsx`, with a few differences:

- With object rows, the columns are the keys of the first row.
- Text is written inline instead of as shared strings, so files with much repeated text are larger than with `toXlsx`.
- Automatic column widths are based on the first 100 rows.
- Bad options throw at once; a bad value in a row (such as a `javascript:` link) errors the stream.

## Reading files

`readXlsx` takes a `Uint8Array` (a Node.js `Buffer` works too) or an `ArrayBuffer`, and returns every sheet.

```js
import { readFileSync } from "node:fs";
import { readXlsx, toObjects } from "sheetr";

const book = await readXlsx(readFileSync("users.xlsx"));

book.sheets[0].name;            // "Sheet1"
book.sheets[0].rows;            // [["name", "email", "active"], ["Asha", "asha@example.com", true], ...]
book.sheets[0].merges;          // merged ranges, such as ["A1:C1"]
book.sheets[0].links;           // hyperlinks, such as [{ ref: "B2", url: "https://example.com/" }]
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

Every row has the same length. Gaps are filled with `null`. In a merged range, only the top-left cell usually has a value. Links to a place in the workbook come back as `#Sheet2!A1`.

## API

| Function | Returns | What it does |
|---|---|---|
| `toXlsx(data, options?)` | `Uint8Array` | Creates a compressed .xlsx file, synchronously |
| `toXlsxAsync(data, options?)` | `Promise<Uint8Array>` | Same file, compressed with the runtime's CompressionStream when available, which is faster for large sheets |
| `xlsxStream(rows, options?)` | `ReadableStream<Uint8Array>` | Writes a one-sheet file row by row, for very large files |
| `readXlsx(file, options?)` | `Promise<Workbook>` | Reads an .xlsx file: `{ sheets: [{ name, rows, merges, links }] }` |
| `toObjects(rows)` | `object[]` | Turns rows into objects, using the first row as keys |
| `XLSX_MIME_TYPE` | `string` | The .xlsx MIME type, for Blobs and HTTP responses |

`data` is an array of rows for one sheet, or `{ "Sheet name": rows }` for several, where each sheet can also be `{ rows, ...options }`. A row is an array of cells or an object. A cell can be a `string`, `number`, `boolean`, `Date`, `null`, `undefined`, `{ formula, value?, style? }` or `{ value, style?, link? }`.

`toObjects` names empty header cells `Column1`, `Column2` and so on, adds `_2` to repeated names, and skips rows with no values.

## Options

For `toXlsx` and `toXlsxAsync`:

| Option | Default | What it does |
|---|---|---|
| `sheetName` | `"Sheet1"` | Sheet name when `data` is a single array of rows |
| `header` | `true` for object rows or with `headerStyle`, `false` otherwise | Make the first row bold |
| `headerStyle` | none | Style for the header row, added on top of bold, such as `{ fill: "#1a7f37", color: "#fff" }` |
| `freezeHeader` | `false` | Keep the first row visible while scrolling |
| `columnWidths` | `"auto"` | `"auto"` fits each column to its content (up to 60 characters). An array such as `[20, null, 12]` sets widths in characters; `null` keeps a column automatic |
| `columnFormats` | none | A number format per column: `{ price: "inr" }` by header text, or `[null, "inr"]` by position |
| `columnStyles` | none | A style per column, in the same two forms |
| `merge` | none | Ranges to merge, such as `["A1:C1"]` |
| `autoFilter` | `false` | `true` adds filter buttons to the header row; a range such as `"A1:D20"` sets the area |
| `utc` | `false` | Write dates using UTC time instead of local time |
| `compress` | `true` | Compress the file. `false` writes faster, but the file is several times larger. `xlsxStream` compresses only when the runtime supports `CompressionStream("deflate-raw")` |

`sheetName` and `utc` apply to the whole workbook. The other options can also be set per sheet with `{ rows, ...options }`.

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
- **Indian grouping**: the `"inr"` preset shows 12,34,567.50 on any computer, whatever its regional settings, from ₹0 up to ₹99,99,99,999.99. From ₹100 crore up, the digits above the crores are not grouped (₹12345,67,89,012.00), and negative amounts of ₹1 lakh or more follow the computer's own grouping (-₹1,234,567.50 on a computer set to the US). Excel allows only two conditions in a number format, so one format can't cover every range.
- **Format codes**: custom formats are checked for closed quotes and brackets and at most four sections, then passed to Excel as they are.
- **Not supported**: charts, images, pivot tables, comments, conditional formatting, data validation, rich text inside a cell, reading styles back, password-protected files, the old .xls format and files over 4 GB (ZIP64).
- **Runtimes**: Node.js 18 or newer and current browsers. It uses only standard web APIs, so other modern runtimes should work too. `readXlsx` uses `DecompressionStream` when it can and a built-in decoder otherwise. `toXlsx` uses sheetr's own compressor; `toXlsxAsync` uses `CompressionStream("deflate-raw")` when the runtime has it and sheetr's compressor otherwise.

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

## Sponsors

**Free and open source, MIT-licensed.** If this project saves you or your team time, sponsoring is the best way to give back. It funds maintenance, security fixes and new features across all my open-source packages, so they stay reliable, independent and free for everyone.

<p>
  <a href="https://github.com/sponsors/ckgiri"><img src="https://img.shields.io/badge/Sponsor-ckgiri-ea4aaa?logo=githubsponsors&logoColor=white" alt="Sponsor ckgiri on GitHub"></a>
</p>

| Sponsor as | You get |
|---|---|
| **A company** | Your logo here, with a link to your site, and early answers on issues that affect you |
| **An individual** | Your name here, and my thanks |

Thank you to everyone who supports this work. Your logo or name could be the first one here: [become a sponsor](https://github.com/sponsors/ckgiri).

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE) © CK Giri
