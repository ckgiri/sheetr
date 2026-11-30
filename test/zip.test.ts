import { crc32 as zlibCrc32, deflateRawSync, constants } from "node:zlib";
import { describe, expect, it } from "vitest";
import { inflateRawSync } from "../src/inflate";
import { crc32, readZipDirectory, readZipEntry, writeZip } from "../src/zip";

const enc = new TextEncoder();

/** Fast byte comparison (deep equality on large typed arrays is slow). */
function same(a: Uint8Array, b: Uint8Array): boolean {
  return Buffer.from(a.buffer, a.byteOffset, a.byteLength).equals(Buffer.from(b.buffer, b.byteOffset, b.byteLength));
}

function sample(size: number): Uint8Array {
  const out = new Uint8Array(size);
  let x = 12345;
  for (let i = 0; i < size; i++) {
    x = (x * 1103515245 + 12345) & 0x7fffffff;
    // Mix of repetitive and random bytes so every block type shows up.
    out[i] = i % 1000 < 600 ? "<row r=\"1\"><c>".charCodeAt(i % 14) : x >>> 16;
  }
  return out;
}

describe("crc32", () => {
  it("matches known values", () => {
    expect(crc32(new Uint8Array(0))).toBe(0);
    expect(crc32(enc.encode("123456789"))).toBe(0xcbf43926);
    expect(crc32(enc.encode("The quick brown fox jumps over the lazy dog"))).toBe(0x414fa339);
  });

  it("agrees with zlib for many lengths", () => {
    const data = sample(5000);
    for (const n of [1, 7, 8, 9, 15, 16, 17, 255, 1024, 4999, 5000]) {
      const part = data.subarray(0, n);
      if (typeof zlibCrc32 === "function") expect(crc32(part)).toBe(zlibCrc32(part));
    }
  });
});

describe("zip", () => {
  it("writes and reads stored and deflated entries with UTF-8 names", async () => {
    const big = sample(200_000);
    const zip = writeZip([
      { name: "a.txt", data: enc.encode("hello") },
      { name: "folder/नमस्ते 😀.xml", data: big, deflated: new Uint8Array(deflateRawSync(big)) },
      { name: "empty", data: new Uint8Array(0) },
    ]);
    const dir = readZipDirectory(zip);
    expect([...dir.values()].map((e) => e.name)).toEqual(["a.txt", "folder/नमस्ते 😀.xml", "empty"]);
    expect(dir.get("folder/नमस्ते 😀.xml")!.method).toBe(8);
    expect(dir.get("folder/नमस्ते 😀.xml")!.flags & 0x0800).toBe(0x0800);
    expect(new TextDecoder().decode(await readZipEntry(zip, dir.get("a.txt")!))).toBe("hello");
    expect(same(await readZipEntry(zip, dir.get("folder/नमस्ते 😀.xml")!), big)).toBe(true);
    expect((await readZipEntry(zip, dir.get("empty")!)).length).toBe(0);
  });

  it("finds the end record after a ZIP comment", () => {
    const zip = writeZip([{ name: "x", data: enc.encode("x") }]);
    const comment = enc.encode("a comment");
    const withComment = new Uint8Array(zip.length + comment.length);
    withComment.set(zip);
    withComment.set(comment, zip.length);
    new DataView(withComment.buffer).setUint16(zip.length - 2, comment.length, true);
    expect(readZipDirectory(withComment).has("x")).toBe(true);
  });
});

describe("built-in inflate (used when DecompressionStream lacks deflate-raw)", () => {
  it("decodes zlib output at every level and strategy", () => {
    const data = sample(300_000);
    for (const level of [0, 1, 6, 9]) {
      const packed = deflateRawSync(data, { level });
      expect(same(inflateRawSync(packed, data.length), data)).toBe(true);
    }
    const fixed = deflateRawSync(data, { strategy: constants.Z_FIXED });
    expect(same(inflateRawSync(fixed, data.length), data)).toBe(true);
    const huffman = deflateRawSync(data, { strategy: constants.Z_HUFFMAN_ONLY });
    expect(same(inflateRawSync(huffman, data.length), data)).toBe(true);
  });

  it("decodes text and empty input", () => {
    const text = enc.encode("नमस्ते ".repeat(1000) + "😀");
    expect(same(inflateRawSync(deflateRawSync(text), text.length), text)).toBe(true);
    expect(inflateRawSync(deflateRawSync(new Uint8Array(0)), 0)).toEqual(new Uint8Array(0));
  });

  it("rejects corrupt data and wrong sizes", () => {
    const data = sample(10_000);
    const packed = new Uint8Array(deflateRawSync(data));
    expect(() => inflateRawSync(packed, data.length - 1)).toThrow(/corrupt/);
    expect(() => inflateRawSync(packed.subarray(0, packed.length >> 1), data.length)).toThrow(/corrupt/);
    expect(() => inflateRawSync(new Uint8Array([0xff, 0xff, 0xff]), 10)).toThrow(/corrupt/);
  });
});
