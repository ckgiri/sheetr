import { inflateRawSync as zlibInflate } from "node:zlib";
import { describe, expect, it } from "vitest";
import { deflateRawSync } from "../src/deflate";
import { inflateRawSync } from "../src/inflate";
import { readXlsx, toXlsx, toXlsxAsync } from "../src/index";
import { readZipDirectory } from "../src/zip";

let seed = 7;
const rand = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
const bytes = (n: number, alphabet = 256) => Uint8Array.from({ length: n }, () => Math.floor(rand() * alphabet));
const text = (s: string) => new TextEncoder().encode(s);

// Every output must decompress with Node's zlib and with sheetr's own decoder.
function roundTrip(data: Uint8Array): Uint8Array {
  const packed = deflateRawSync(data);
  expect(new Uint8Array(zlibInflate(packed))).toEqual(data);
  expect(inflateRawSync(packed, data.length)).toEqual(data);
  return packed;
}

describe("deflateRawSync", () => {
  it("handles empty input and single bytes", () => {
    roundTrip(new Uint8Array(0));
    roundTrip(Uint8Array.of(0));
    roundTrip(Uint8Array.of(255));
    roundTrip(Uint8Array.of(1, 2));
  });

  it("handles random bytes of many sizes", () => {
    for (const n of [3, 4, 17, 258, 259, 1000, 32767, 32768, 32769, 70000]) roundTrip(bytes(n));
  });

  it("handles small alphabets and long runs", () => {
    roundTrip(bytes(100000, 2));
    roundTrip(bytes(100000, 4));
    roundTrip(new Uint8Array(300000).fill(65));
    roundTrip(text("ab".repeat(100000)));
  });

  it("handles matches at the edge of the 32 KB window", () => {
    const block = bytes(32768);
    const data = new Uint8Array(32768 * 3);
    data.set(block, 0);
    data.set(block, 32768);
    data.set(block, 65536);
    roundTrip(data);
  });

  it("spans many Huffman blocks", () => {
    roundTrip(bytes(500000, 40));
  });

  it("compresses sheet XML well", () => {
    const xml = text(
      `<sheetData>${Array.from({ length: 5000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c><c r="B${i + 1}" t="s"><v>${i % 50}</v></c></row>`).join("")}</sheetData>`,
    );
    const packed = roundTrip(xml);
    expect(packed.length).toBeLessThan(xml.length / 5);
  });
});

describe("compressed toXlsx", () => {
  const rows = Array.from({ length: 2000 }, (_, i) => ({ id: i, name: `User ${i}`, score: i * 1.5, active: i % 2 === 0 }));

  it("compresses by default and reads back the same", async () => {
    const file = toXlsx(rows);
    const sheet = readZipDirectory(file).get("xl/worksheets/sheet1.xml")!;
    expect(sheet.method).toBe(8);
    const book = await readXlsx(file);
    expect(book.sheets[0]!.rows.length).toBe(rows.length + 1);
    expect(book.sheets[0]!.rows[1]).toEqual([0, "User 0", 0, true]);
  });

  it("writes stored entries with compress: false", () => {
    const file = toXlsx(rows, { compress: false });
    expect(readZipDirectory(file).get("xl/worksheets/sheet1.xml")!.method).toBe(0);
    expect(file.length).toBeGreaterThan(toXlsx(rows).length * 3);
  });

  it("is close in size to toXlsxAsync", async () => {
    const sync = toXlsx(rows).length;
    const async = (await toXlsxAsync(rows)).length;
    expect(sync).toBeLessThan(async * 1.6);
  });
});
