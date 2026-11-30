// A minimal ZIP writer and reader: just what .xlsx files need.

import { inflateRawSync } from "./inflate";

// Eight 256-entry tables for "slicing-by-8": eight bytes per step.
const CRC_TABLE = /* @__PURE__ */ (() => {
  const t = new Int32Array(256 * 8);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c;
  }
  for (let n = 0; n < 256; n++) {
    for (let k = 1; k < 8; k++) {
      const prev = t[(k - 1) * 256 + n]!;
      t[k * 256 + n] = (prev >>> 8) ^ t[prev & 0xff]!;
    }
  }
  return t;
})();

/** CRC-32 (ISO 3309), as used by ZIP. Pass the previous result as `crc` to continue over more data. */
export function crc32(data: Uint8Array, crc = 0): number {
  const t = CRC_TABLE;
  const len = data.length;
  let c = crc ^ -1;
  let i = 0;
  for (; i + 8 <= len; i += 8) {
    c ^= data[i]! | (data[i + 1]! << 8) | (data[i + 2]! << 16) | (data[i + 3]! << 24);
    c =
      t[1792 + (c & 0xff)]! ^
      t[1536 + ((c >>> 8) & 0xff)]! ^
      t[1280 + ((c >>> 16) & 0xff)]! ^
      t[1024 + (c >>> 24)]! ^
      t[768 + data[i + 4]!]! ^
      t[512 + data[i + 5]!]! ^
      t[256 + data[i + 6]!]! ^
      t[data[i + 7]!]!;
  }
  for (; i < len; i++) c = t[(c ^ data[i]!) & 0xff]! ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}

export interface ZipInput {
  name: string;
  data: Uint8Array;
  /** Raw DEFLATE data for `data`. When missing, the entry is stored. */
  deflated?: Uint8Array;
}

// Fixed timestamp (1980-01-01 00:00) so the same input gives the same bytes.
const DOS_TIME = 0;
const DOS_DATE = (0 << 9) | (1 << 5) | 1;
const UTF8_FLAG = 0x0800;
const MAX_U32 = 0xffffffff;

/** Builds a ZIP archive. Entries with `deflated` data use method 8, others method 0. */
export function writeZip(entries: readonly ZipInput[]): Uint8Array {
  const encoder = new TextEncoder();
  const items = entries.map((e) => {
    const name = encoder.encode(e.name);
    const body = e.deflated ?? e.data;
    return { name, body, size: e.data.length, crc: crc32(e.data), method: e.deflated ? 8 : 0 };
  });

  let localSize = 0;
  let centralSize = 0;
  for (const item of items) {
    localSize += 30 + item.name.length + item.body.length;
    centralSize += 46 + item.name.length;
  }
  const total = localSize + centralSize + 22;
  if (items.length > 0xffff || localSize + centralSize > MAX_U32 || items.some((i) => i.size > MAX_U32)) {
    throw new RangeError("sheetr: the workbook is too large for a ZIP file without ZIP64 (over 4 GB)");
  }

  const out = new Uint8Array(total);
  const view = new DataView(out.buffer);
  const offsets: number[] = [];
  let p = 0;
  for (const item of items) {
    offsets.push(p);
    view.setUint32(p, 0x04034b50, true);
    view.setUint16(p + 4, 20, true); // version needed
    view.setUint16(p + 6, UTF8_FLAG, true);
    view.setUint16(p + 8, item.method, true);
    view.setUint16(p + 10, DOS_TIME, true);
    view.setUint16(p + 12, DOS_DATE, true);
    view.setUint32(p + 14, item.crc, true);
    view.setUint32(p + 18, item.body.length, true);
    view.setUint32(p + 22, item.size, true);
    view.setUint16(p + 26, item.name.length, true);
    view.setUint16(p + 28, 0, true); // extra length
    out.set(item.name, p + 30);
    p += 30 + item.name.length;
    out.set(item.body, p);
    p += item.body.length;
  }

  const centralStart = p;
  items.forEach((item, i) => {
    view.setUint32(p, 0x02014b50, true);
    view.setUint16(p + 4, 20, true); // version made by
    view.setUint16(p + 6, 20, true); // version needed
    view.setUint16(p + 8, UTF8_FLAG, true);
    view.setUint16(p + 10, item.method, true);
    view.setUint16(p + 12, DOS_TIME, true);
    view.setUint16(p + 14, DOS_DATE, true);
    view.setUint32(p + 16, item.crc, true);
    view.setUint32(p + 20, item.body.length, true);
    view.setUint32(p + 24, item.size, true);
    view.setUint16(p + 28, item.name.length, true);
    // extra length, comment length, disk number, internal and external attributes: all 0
    view.setUint32(p + 42, offsets[i]!, true);
    out.set(item.name, p + 46);
    p += 46 + item.name.length;
  });

  view.setUint32(p, 0x06054b50, true);
  view.setUint16(p + 8, items.length, true);
  view.setUint16(p + 10, items.length, true);
  view.setUint32(p + 12, p - centralStart, true);
  view.setUint32(p + 16, centralStart, true);
  return out;
}

/**
 * Writes a ZIP archive piece by piece. Entries of unknown size are followed
 * by a data descriptor (flag bit 3), so nothing has to be held in memory.
 */
export class ZipStreamWriter {
  private readonly encoder = new TextEncoder();
  private readonly central: Uint8Array[] = [];
  private offset = 0;
  private count = 0;

  private header(name: Uint8Array, flags: number, method: number, crc: number, csize: number, size: number): Uint8Array {
    const out = new Uint8Array(30 + name.length);
    const view = new DataView(out.buffer);
    view.setUint32(0, 0x04034b50, true);
    view.setUint16(4, 20, true);
    view.setUint16(6, flags, true);
    view.setUint16(8, method, true);
    view.setUint16(10, DOS_TIME, true);
    view.setUint16(12, DOS_DATE, true);
    view.setUint32(14, crc, true);
    view.setUint32(18, csize, true);
    view.setUint32(22, size, true);
    view.setUint16(26, name.length, true);
    out.set(name, 30);
    return out;
  }

  private record(name: Uint8Array, flags: number, method: number, crc: number, csize: number, size: number, at: number): void {
    if (csize > MAX_U32 || size > MAX_U32 || at > MAX_U32 || this.count >= 0xffff) {
      throw new RangeError("sheetr: the workbook is too large for a ZIP file without ZIP64 (over 4 GB)");
    }
    const out = new Uint8Array(46 + name.length);
    const view = new DataView(out.buffer);
    view.setUint32(0, 0x02014b50, true);
    view.setUint16(4, 20, true);
    view.setUint16(6, 20, true);
    view.setUint16(8, flags, true);
    view.setUint16(10, method, true);
    view.setUint16(12, DOS_TIME, true);
    view.setUint16(14, DOS_DATE, true);
    view.setUint32(16, crc, true);
    view.setUint32(20, csize, true);
    view.setUint32(24, size, true);
    view.setUint16(28, name.length, true);
    view.setUint32(42, at, true);
    out.set(name, 46);
    this.central.push(out);
    this.count++;
  }

  /** A whole entry whose data is known: header and stored data. */
  file(name: string, data: Uint8Array): Uint8Array[] {
    const bytes = this.encoder.encode(name);
    const crc = crc32(data);
    const head = this.header(bytes, UTF8_FLAG, 0, crc, data.length, data.length);
    this.record(bytes, UTF8_FLAG, 0, crc, data.length, data.length, this.offset);
    this.offset += head.length + data.length;
    return [head, data];
  }

  private pending: { name: Uint8Array; method: number; at: number } | null = null;

  /** Starts an entry whose size is not known yet. Send the data next, then call `end`. */
  begin(name: string, method: 0 | 8): Uint8Array {
    const bytes = this.encoder.encode(name);
    const head = this.header(bytes, UTF8_FLAG | 8, method, 0, 0, 0);
    this.pending = { name: bytes, method, at: this.offset };
    this.offset += head.length;
    return head;
  }

  /** Ends the entry started with `begin` and returns its data descriptor. */
  end(crc: number, csize: number, size: number): Uint8Array {
    const p = this.pending;
    if (!p) throw new Error("sheetr: no ZIP entry is open");
    this.pending = null;
    this.record(p.name, UTF8_FLAG | 8, p.method, crc, csize, size, p.at);
    this.offset += csize;
    const out = new Uint8Array(16);
    const view = new DataView(out.buffer);
    view.setUint32(0, 0x08074b50, true);
    view.setUint32(4, crc, true);
    view.setUint32(8, csize, true);
    view.setUint32(12, size, true);
    this.offset += 16;
    return out;
  }

  /** The central directory and end record. */
  finish(): Uint8Array {
    let size = 0;
    for (const c of this.central) size += c.length;
    if (this.offset > MAX_U32 || this.offset + size > MAX_U32) {
      throw new RangeError("sheetr: the workbook is too large for a ZIP file without ZIP64 (over 4 GB)");
    }
    const out = new Uint8Array(size + 22);
    let p = 0;
    for (const c of this.central) {
      out.set(c, p);
      p += c.length;
    }
    const view = new DataView(out.buffer);
    view.setUint32(p, 0x06054b50, true);
    view.setUint16(p + 8, this.count, true);
    view.setUint16(p + 10, this.count, true);
    view.setUint32(p + 12, size, true);
    view.setUint32(p + 16, this.offset, true);
    return out;
  }
}

interface StreamPair {
  readonly writable: WritableStream;
  readonly readable: ReadableStream;
}

async function runStream(stream: StreamPair, data: Uint8Array): Promise<Uint8Array> {
  const writer = stream.writable.getWriter();
  const written = writer.write(data).then(() => writer.close());
  written.catch(() => {}); // the reader below reports the error
  const reader = stream.readable.getReader();
  const chunks: Uint8Array[] = [];
  let length = 0;
  for (;;) {
    const { done, value } = (await reader.read()) as { done: boolean; value?: Uint8Array };
    if (done) break;
    if (value) {
      chunks.push(value);
      length += value.length;
    }
  }
  await written;
  const out = new Uint8Array(length);
  let p = 0;
  for (const chunk of chunks) {
    out.set(chunk, p);
    p += chunk.length;
  }
  return out;
}

/** Raw DEFLATE with CompressionStream, or null when the runtime can't do it. */
export async function deflateRaw(data: Uint8Array): Promise<Uint8Array | null> {
  if (typeof CompressionStream !== "function") return null;
  let stream: CompressionStream;
  try {
    stream = new CompressionStream("deflate-raw" as CompressionFormat);
  } catch {
    return null;
  }
  return runStream(stream, data);
}

async function inflateRaw(data: Uint8Array, size: number): Promise<Uint8Array> {
  let stream: DecompressionStream | null = null;
  if (typeof DecompressionStream === "function") {
    try {
      stream = new DecompressionStream("deflate-raw" as CompressionFormat);
    } catch {
      stream = null;
    }
  }
  if (!stream) return inflateRawSync(data, size);
  try {
    return await runStream(stream, data);
  } catch {
    throw new Error("sheetr: corrupt compressed data");
  }
}

export interface ZipEntry {
  name: string;
  method: number;
  flags: number;
  crc: number;
  compressedSize: number;
  size: number;
  offset: number;
}

const NOT_ZIP =
  "sheetr: not a valid .xlsx file (no ZIP structure found). It may be an older .xls file, a CSV file, or a password-protected workbook.";

/** Reads the central directory. Keys are lower-case names without a leading slash. */
export function readZipDirectory(bytes: Uint8Array): Map<string, ZipEntry> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const len = bytes.length;
  let eocd = -1;
  for (let i = len - 22; i >= 0 && i >= len - 22 - 0xffff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error(NOT_ZIP);
  const count = view.getUint16(eocd + 10, true);
  const cdSize = view.getUint32(eocd + 12, true);
  const cdOffset = view.getUint32(eocd + 16, true);
  if (count === 0xffff || cdOffset === MAX_U32 || cdSize === MAX_U32) {
    throw new Error("sheetr: ZIP64 archives are not supported");
  }
  if (cdOffset + cdSize > len) throw new Error("sheetr: corrupt .xlsx file (central directory is out of range)");

  const decoder = new TextDecoder();
  const entries = new Map<string, ZipEntry>();
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    if (p + 46 > len || view.getUint32(p, true) !== 0x02014b50) {
      throw new Error("sheetr: corrupt .xlsx file (bad central directory entry)");
    }
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));
    const entry: ZipEntry = {
      name,
      flags: view.getUint16(p + 8, true),
      method: view.getUint16(p + 10, true),
      crc: view.getUint32(p + 16, true),
      compressedSize: view.getUint32(p + 20, true),
      size: view.getUint32(p + 24, true),
      offset: view.getUint32(p + 42, true),
    };
    entries.set(name.replace(/^\/+/, "").toLowerCase(), entry);
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

/** Returns the uncompressed bytes of one entry, checking size and CRC. */
export async function readZipEntry(bytes: Uint8Array, entry: ZipEntry): Promise<Uint8Array> {
  if (entry.flags & 1) throw new Error("sheetr: encrypted ZIP entries are not supported");
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const p = entry.offset;
  if (p + 30 > bytes.length || view.getUint32(p, true) !== 0x04034b50) {
    throw new Error(`sheetr: corrupt .xlsx file (bad local header for ${entry.name})`);
  }
  const start = p + 30 + view.getUint16(p + 26, true) + view.getUint16(p + 28, true);
  const end = start + entry.compressedSize;
  if (end > bytes.length) throw new Error(`sheetr: corrupt .xlsx file (${entry.name} is truncated)`);
  const raw = bytes.subarray(start, end);

  let data: Uint8Array;
  if (entry.method === 0) data = raw;
  else if (entry.method === 8) data = await inflateRaw(raw, entry.size);
  else throw new Error(`sheetr: unsupported ZIP compression method ${entry.method} in ${entry.name}`);

  if (data.length !== entry.size || crc32(data) !== entry.crc) {
    throw new Error(`sheetr: corrupt .xlsx file (checksum mismatch in ${entry.name})`);
  }
  return data;
}
