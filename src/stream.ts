// Writes an .xlsx file as a stream, row by row, for sheets too large to hold in memory.

import { StyleSheet } from "./styles";
import type { Row, StreamOptions } from "./types";
import {
  CellWriter,
  contentTypesXml,
  ROOT_RELS_XML,
  sanitizeSheetName,
  SheetBuilder,
  workbookRelsXml,
  workbookXml,
} from "./write";
import { crc32, ZipStreamWriter } from "./zip";

/** Rows looked at before writing the column widths. */
const SAMPLE_ROWS = 100;
/** Characters of sheet XML gathered into one chunk. */
const CHUNK_CHARS = 64 * 1024;
const MAX_U32 = 0xffffffff;
const SHEET_PATH = "xl/worksheets/sheet1.xml";

function isObjectRow(row: unknown): row is Record<string, unknown> {
  return typeof row === "object" && row !== null && !Array.isArray(row);
}

function canDeflateRaw(): boolean {
  if (typeof CompressionStream !== "function") return false;
  try {
    new CompressionStream("deflate-raw" as CompressionFormat);
    return true;
  } catch {
    return false;
  }
}

/** A ReadableStream that pulls from an async generator. */
function fromGenerator<T>(gen: AsyncGenerator<T>): ReadableStream<T> {
  return new ReadableStream<T>({
    async pull(controller) {
      const { value, done } = await gen.next();
      if (done) controller.close();
      else controller.enqueue(value);
    },
    async cancel() {
      await gen.return(undefined);
    },
  });
}

/** The sheet XML in chunks of text. */
async function* sheetText(
  rows: Iterable<Row> | AsyncIterable<Row>,
  options: StreamOptions,
  writer: CellWriter,
  done: (builder: SheetBuilder) => void,
): AsyncGenerator<string> {
  let builder: SheetBuilder | null = null;
  let keys: string[] | null = null;
  let r = 0;
  let sample: string[] | null = [];
  let buffer = "";

  for await (const row of rows) {
    if (!builder) {
      if (isObjectRow(row)) {
        // The first object's keys are the columns.
        keys = Object.keys(row);
        builder = new SheetBuilder(options, writer, true);
        sample!.push(builder.row(keys, r++));
      } else {
        builder = new SheetBuilder(options, writer, false);
      }
    }
    const cells: readonly unknown[] = Array.isArray(row) ? row : keys && isObjectRow(row) ? keys.map((k) => row[k]) : [];
    const xml = builder.row(cells, r++);
    if (sample) {
      sample.push(xml);
      if (r >= SAMPLE_ROWS) {
        yield builder.head(false) + "<sheetData>" + sample.join("");
        sample = null;
      }
    } else if (xml) {
      buffer += xml;
      if (buffer.length >= CHUNK_CHARS) {
        yield buffer;
        buffer = "";
      }
    }
  }

  builder ??= new SheetBuilder(options, writer, false);
  if (sample) buffer = builder.head(false) + "<sheetData>" + sample.join("");
  yield buffer + "</sheetData>" + builder.tail();
  done(builder);
}

async function* generate(rows: Iterable<Row> | AsyncIterable<Row>, options: StreamOptions): AsyncGenerator<Uint8Array> {
  const compress = options.compress !== false && canDeflateRaw();
  const encoder = new TextEncoder();
  const zip = new ZipStreamWriter();
  const styles = new StyleSheet();
  const writer = new CellWriter(null, styles, options.utc === true);
  const name = sanitizeSheetName(options.sheetName ?? "Sheet1", new Set(), 0);

  yield* zip.file("[Content_Types].xml", encoder.encode(contentTypesXml([SHEET_PATH], false)));
  yield* zip.file("_rels/.rels", encoder.encode(ROOT_RELS_XML));

  let crc = 0;
  let size = 0;
  let builder: SheetBuilder | null = null;
  async function* sheetBytes(): AsyncGenerator<Uint8Array> {
    for await (const text of sheetText(rows, options, writer, (b) => (builder = b))) {
      const bytes = encoder.encode(text);
      crc = crc32(bytes, crc);
      size += bytes.length;
      if (size > MAX_U32) throw new RangeError("sheetr: the sheet is too large for a ZIP file without ZIP64 (over 4 GB)");
      yield bytes;
    }
  }

  yield zip.begin(SHEET_PATH, compress ? 8 : 0);
  let csize = 0;
  if (compress) {
    const compressed = fromGenerator(sheetBytes()).pipeThrough(
      new CompressionStream("deflate-raw" as CompressionFormat) as unknown as ReadableWritablePair<Uint8Array, Uint8Array>,
    );
    const reader = compressed.getReader();
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        csize += value.length;
        yield value;
      }
    } finally {
      reader.releaseLock();
    }
  } else {
    for await (const bytes of sheetBytes()) {
      csize += bytes.length;
      yield bytes;
    }
  }
  yield zip.end(crc, csize, size);

  const sheet = builder as SheetBuilder | null;
  yield* zip.file("xl/workbook.xml", encoder.encode(workbookXml([name], [sheet?.filter ?? null], writer.hasFormulas)));
  yield* zip.file("xl/_rels/workbook.xml.rels", encoder.encode(workbookRelsXml(1, false)));
  yield* zip.file("xl/styles.xml", encoder.encode(styles.toXml()));
  const rels = sheet?.rels();
  if (rels) yield* zip.file("xl/worksheets/_rels/sheet1.xml.rels", encoder.encode(rels));
  yield zip.finish();
}

/**
 * Writes a one-sheet .xlsx file as a stream, so very large files use little
 * memory. `rows` can be any iterable or async iterable of rows (arrays or
 * objects). With object rows, the first row's keys are the columns.
 * Automatic column widths are based on the first 100 rows.
 */
export function xlsxStream(rows: Iterable<Row> | AsyncIterable<Row>, options: StreamOptions = {}): ReadableStream<Uint8Array> {
  const it = rows as { [Symbol.iterator]?: unknown; [Symbol.asyncIterator]?: unknown } | null;
  if (
    it === null ||
    typeof it !== "object" ||
    (typeof it[Symbol.iterator] !== "function" && typeof it[Symbol.asyncIterator] !== "function")
  ) {
    throw new TypeError("sheetr: xlsxStream expects an iterable or async iterable of rows");
  }
  // Check the options now, so mistakes throw here rather than mid-stream.
  new SheetBuilder(options, new CellWriter(null, new StyleSheet(), false), false);
  return fromGenerator(generate(rows, options));
}
