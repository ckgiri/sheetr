import { describe, expect, it } from "vitest";
import { readXlsx, toObjects, xlsxStream, type Row } from "../src/index";
import { readZipDirectory } from "../src/zip";
import { part, partNames } from "./helpers";

// Node 18's CompressionStream has no "deflate-raw"; xlsxStream then stores the sheet uncompressed.
function canDeflateRaw(): boolean {
  try {
    new CompressionStream("deflate-raw" as CompressionFormat);
    return true;
  } catch {
    return false;
  }
}

async function collect(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  let length = 0;
  const reader = stream.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    length += value.length;
  }
  const out = new Uint8Array(length);
  let p = 0;
  for (const c of chunks) {
    out.set(c, p);
    p += c.length;
  }
  return out;
}

describe("xlsxStream", () => {
  it("writes object rows that read back the same, compressed or not", async () => {
    const rows = Array.from({ length: 1000 }, (_, i) => ({
      id: i,
      name: `User ${i}`,
      joined: new Date(2024, 0, 1 + (i % 28)),
      active: i % 2 === 0,
      note: i % 3 ? "  spaced  " : "a & b <c>",
    }));
    for (const compress of [true, false]) {
      const file = await collect(xlsxStream(rows, { compress }));
      const sheet = readZipDirectory(file).get("xl/worksheets/sheet1.xml")!;
      expect(sheet.flags & 8).toBe(8);
      expect(sheet.method).toBe(compress && canDeflateRaw() ? 8 : 0);
      expect(partNames(file)).not.toContain("xl/sharedStrings.xml");
      const book = await readXlsx(file);
      expect(toObjects(book.sheets[0]!.rows)).toEqual(rows);
    }
  });

  it("uses inline strings", async () => {
    const xml = await part(await collect(xlsxStream([["hi", " x "]], { compress: false })), "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<c r="A1" t="inlineStr"><is><t>hi</t></is></c>');
    expect(xml).toContain('<c r="B1" t="inlineStr"><is><t xml:space="preserve"> x </t></is></c>');
  });

  it("reads rows from an async generator, with every 1.1 option", async () => {
    async function* rows(): AsyncGenerator<Row> {
      yield ["Report", null, null];
      yield ["Item", "Amount", "Link"];
      for (let i = 0; i < 250; i++) {
        yield [`Item ${i}`, { value: i * 1000.5, style: { bold: i === 0 } }, { value: "open", link: `https://example.com/${i}` }];
      }
      yield [{ formula: "SUM(B3:B252)" }];
    }
    const file = await collect(
      xlsxStream(rows(), {
        sheetName: "Big",
        merge: ["A1:C1"],
        autoFilter: "A2:C252",
        columnFormats: [null, "inr"],
        freezeHeader: true,
        headerStyle: { fill: "#eeeeee" },
      }),
    );
    const book = await readXlsx(file);
    const sheet = book.sheets[0]!;
    expect(sheet.name).toBe("Big");
    // The last row holds only a formula with no cached value, which reads as empty.
    expect(sheet.rows).toHaveLength(252);
    expect(sheet.rows[2]).toEqual(["Item 0", 0, "open"]);
    expect(sheet.rows[251]).toEqual(["Item 249", 249124.5, "open"]);
    expect(sheet.merges).toEqual(["A1:C1"]);
    expect(sheet.links).toHaveLength(250);
    expect(sheet.links[249]).toEqual({ ref: "C252", url: "https://example.com/249" });
    const workbook = await part(file, "xl/workbook.xml");
    expect(workbook).toContain("'Big'!$A$2:$C$252");
    expect(workbook).toContain("fullCalcOnLoad");
    expect(await part(file, "xl/styles.xml")).toContain("##\\,##");
  });

  it("writes an empty sheet", async () => {
    const book = await readXlsx(await collect(xlsxStream([])));
    expect(book.sheets).toEqual([{ name: "Sheet1", rows: [], merges: [], links: [] }]);
  });

  it("throws bad options at once, and bad rows through the stream", async () => {
    expect(() => xlsxStream([], { merge: ["A1:B2", "B1:C1"] })).toThrow(/overlap/);
    expect(() => xlsxStream("rows" as never)).toThrow(TypeError);
    expect(() => xlsxStream(null as never)).toThrow(TypeError);
    for (const compress of [true, false]) {
      const stream = xlsxStream([[{ value: "x", link: "javascript:alert(1)" }]], { compress });
      await expect(collect(stream)).rejects.toThrow(/http, https or mailto/);
    }
  });

  it("stops reading rows when the stream is cancelled", async () => {
    let made = 0;
    function* rows(): Generator<Row> {
      for (;;) {
        made++;
        yield [made, "row"];
      }
    }
    const reader = xlsxStream(rows()).getReader();
    for (let i = 0; i < 5; i++) await reader.read();
    await reader.cancel();
    const after = made;
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(made).toBe(after);
  });

  it("streams 50,000 rows quickly and reads them back", async () => {
    const count = 50_000;
    function* rows(): Generator<Row> {
      for (let i = 0; i < count; i++) yield [i, `User ${i}`, i % 3 === 0, i / 7];
    }
    // Best of two runs, so a busy test machine doesn't cause a false failure.
    let best = Infinity;
    let file: Uint8Array = new Uint8Array(0);
    for (let run = 0; run < 2; run++) {
      const start = performance.now();
      file = await collect(xlsxStream(rows()));
      best = Math.min(best, performance.now() - start);
    }
    expect(best).toBeLessThan(3000);
    const book = await readXlsx(file);
    const out = book.sheets[0]!.rows;
    expect(out).toHaveLength(count);
    expect(out[count - 1]).toEqual([count - 1, `User ${count - 1}`, (count - 1) % 3 === 0, (count - 1) / 7]);
  }, 60_000);
});
