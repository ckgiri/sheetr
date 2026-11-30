# Contributing to sheetr

Thanks for helping! sheetr makes Excel files easy to create and read with zero dependencies. Every sample file, fixed edge case and clearer doc makes it more reliable for everyone using it.

Have a question or an idea? Start a [discussion](https://github.com/ckgiri/sheetr/discussions).

## Ways to contribute

| You can… | How |
|---|---|
| Report a file that `readXlsx` can't read or reads wrong | [Open an "A file reads wrong" issue](https://github.com/ckgiri/sheetr/issues/new?template=file-reads-wrong.yml) with a small sample file |
| Report a file that opens wrongly in a spreadsheet app | [Open a bug report](https://github.com/ckgiri/sheetr/issues/new?template=bug-report.yml): which app and version, and what you see |
| Suggest an option (styles, number formats, column options…) | [Open a feature request](https://github.com/ckgiri/sheetr/issues/new?template=feature-request.yml) to talk it through first |
| Add a recipe (Express download, Next.js route, browser button…) | Recipes go in the README |
| Improve the docs | Typos, clearer wording, better examples. Small PRs are welcome without an issue |

New here? Look for issues labelled [good first issue](https://github.com/ckgiri/sheetr/labels/good%20first%20issue).

## Set up

You need Node.js 18 or later.

```bash
git clone https://github.com/ckgiri/sheetr.git
cd sheetr
npm install
npm test           # all tests
npm run typecheck  # TypeScript
npm run build      # builds dist/
```

## Project layout

| Path | What's in it |
|---|---|
| [src/index.ts](src/index.ts) | The public API |
| [src/write.ts](src/write.ts) | Builds the workbook, sheets, cells, shared strings, merges, filters and links |
| [src/styles.ts](src/styles.ts) | Cell styles and number formats: builds styles.xml, writing each style once |
| [src/stream.ts](src/stream.ts) | `xlsxStream`: writes a sheet row by row as a stream |
| [src/ranges.ts](src/ranges.ts) | Cell references and ranges such as `A1:C3`, and merge checks |
| [src/read.ts](src/read.ts) | Reads workbooks: sheets, shared strings, styles, dates, merges and links |
| [src/zip.ts](src/zip.ts) | ZIP writer (whole or streaming) and reader, CRC-32 |
| [src/inflate.ts](src/inflate.ts) | DEFLATE decoder, used when the runtime has no `DecompressionStream` |
| [src/deflate.ts](src/deflate.ts) | DEFLATE compressor (LZ77 and dynamic Huffman codes), used by `toXlsx` |
| [src/xml.ts](src/xml.ts) | XML escaping and entity decoding |
| [src/dates.ts](src/dates.ts) | Excel date serial numbers |
| [src/types.ts](src/types.ts) | Types |
| [test/](test/) | Tests for writing, reading, styles, merges, filters, links, streaming and ZIP |

## Rules that keep sheetr reliable

1. **Never write a file a spreadsheet app has to repair.** Check new XML against the Office Open XML spec, and open the result in Excel (or another app) before opening a PR.
2. **Round trip.** What `toXlsx` writes, `readXlsx` must read back as the same values.
3. **Text stays text.** A string that starts with `=` is written as text, never as a formula. Only `{ formula }` cells are formulas.
4. **Runs everywhere.** Code in `src/` uses web APIs (`Uint8Array`, `CompressionStream`), not Node-only ones like `Buffer` or `fs`.
5. **Stay linear.** Scan XML with `indexOf` and bounded regexes. Large sheets must stay fast; the tests include 50,000-row files.
6. **Untrusted files fail cleanly.** A broken or hostile file must give a clear error, not hang or crash.
7. **No escape sequences for invisible characters.** Write them as numeric code points (`String.fromCodePoint(0x200b)`, `cp === 0x202e`). Escapes have a way of turning into the real, invisible characters in source files.

## Tests

For every change, add:

- a test for the new behaviour,
- a round-trip test (write, then read back),
- for reader changes, a small sample built in the test rather than a binary file where possible.

Run `npm test` and `npm run typecheck` before opening a PR.

## Pull requests

- Keep each PR focused on one thing; several small PRs beat one large one.
- Describe what changed and why, with an example input and output.
- All checks must pass: CI runs the type check, tests and build on Node 18, 20, 22 and 24.
- Don't bump the version or edit the changelog; that happens at release time.

## Releases

A maintainer adds a section for the new version at the top of [CHANGELOG.md](CHANGELOG.md), bumps the version and publishes to npm.

## Code of conduct

Be kind and assume good intent. Everyone taking part agrees to the [Code of Conduct](CODE_OF_CONDUCT.md).
