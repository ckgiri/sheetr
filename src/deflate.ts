// A small synchronous DEFLATE compressor (RFC 1951): LZ77 with hash chains, then dynamic
// Huffman blocks. Used by toXlsx so files are compressed without waiting for a stream.
// Output is raw DEFLATE (no zlib or gzip header), as ZIP method 8 expects.

const WINDOW = 32768;
const MIN_MATCH = 3;
const MAX_MATCH = 258;
const HASH_SIZE = 1 << 15;
const MAX_CHAIN = 16; // how many earlier positions to try per match
const NICE_MATCH = 64; // stop searching once a match is this long
const BLOCK_TOKENS = 1 << 15; // tokens per Huffman block, so codes adapt to the data

const LEN_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const LEN_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const DIST_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const DIST_EXTRA = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

// Lookup tables: length 3..258 → code index 0..28, distance 1..32768 → code 0..29.
const LEN_CODE = new Uint8Array(MAX_MATCH + 1);
const DIST_CODE = new Uint8Array(WINDOW + 1);
for (let c = 0; c < 29; c++) {
  const end = c === 28 ? MAX_MATCH : LEN_BASE[c + 1]! - 1;
  for (let l = LEN_BASE[c]!; l <= end; l++) LEN_CODE[l] = c;
}
LEN_CODE[MAX_MATCH] = 28;
for (let c = 0; c < 30; c++) {
  const end = c === 29 ? WINDOW : DIST_BASE[c + 1]! - 1;
  for (let d = DIST_BASE[c]!; d <= end; d++) DIST_CODE[d] = c;
}

class BitWriter {
  buf: Uint8Array;
  pos = 0;
  private bits = 0;
  private count = 0;
  constructor(size: number) {
    this.buf = new Uint8Array(Math.max(1024, size));
  }
  write(value: number, n: number): void {
    this.bits |= value << this.count;
    this.count += n;
    while (this.count >= 8) {
      if (this.pos === this.buf.length) this.grow();
      this.buf[this.pos++] = this.bits & 0xff;
      this.bits >>>= 8;
      this.count -= 8;
    }
  }
  finish(): Uint8Array {
    if (this.count > 0) {
      if (this.pos === this.buf.length) this.grow();
      this.buf[this.pos++] = this.bits & 0xff;
      this.bits = 0;
      this.count = 0;
    }
    return this.buf.subarray(0, this.pos);
  }
  private grow(): void {
    const next = new Uint8Array(this.buf.length * 2);
    next.set(this.buf);
    this.buf = next;
  }
}

/** Huffman code lengths for the given frequencies, none longer than maxBits. */
function codeLengths(freqs: Uint32Array, maxBits: number): Uint8Array {
  const n = freqs.length;
  const lengths = new Uint8Array(n);
  const used: number[] = [];
  for (let i = 0; i < n; i++) if (freqs[i]! > 0) used.push(i);
  if (used.length === 0) return lengths;
  if (used.length === 1) {
    // A code needs two symbols; give the lone symbol a 1-bit code and add a partner.
    lengths[used[0]!] = 1;
    lengths[used[0] === 0 ? 1 : 0] = 1;
    return lengths;
  }
  let f = used.map((i) => freqs[i]!);
  for (;;) {
    const depth = huffmanDepths(f);
    let max = 0;
    for (const d of depth) if (d > max) max = d;
    if (max <= maxBits) {
      used.forEach((sym, k) => (lengths[sym] = depth[k]!));
      return lengths;
    }
    // Too deep: flatten the frequencies and try again.
    f = f.map((x) => (x >>> 1) | 1);
  }
}

/** Depth of each leaf in a Huffman tree built from the weights. */
function huffmanDepths(weights: number[]): number[] {
  const n = weights.length;
  // Nodes 0..n-1 are leaves; internal nodes follow. Two sorted queues give O(n log n).
  const weight = new Float64Array(2 * n);
  const parent = new Int32Array(2 * n).fill(-1);
  const leaves = weights.map((w, i) => i).sort((a, b) => weights[a]! - weights[b]!);
  for (let i = 0; i < n; i++) weight[i] = weights[i]!;
  let li = 0;
  let qi = n;
  let next = n;
  const take = () => (li < n && (qi >= next || weight[leaves[li]!]! <= weight[qi]!) ? leaves[li++]! : qi++);
  while (next < 2 * n - 1) {
    const a = take();
    const b = take();
    weight[next] = weight[a]! + weight[b]!;
    parent[a] = next;
    parent[b] = next;
    next++;
  }
  const depth = new Int32Array(2 * n);
  for (let i = 2 * n - 3; i >= 0; i--) depth[i] = depth[parent[i]!]! + 1;
  return Array.from(depth.subarray(0, n));
}

/** Canonical codes for the lengths, bit-reversed for DEFLATE's least-significant-bit-first order. */
function canonicalCodes(lengths: Uint8Array): Uint16Array {
  const count = new Uint16Array(16);
  for (const l of lengths) count[l]!++;
  count[0] = 0;
  const next = new Uint16Array(16);
  let code = 0;
  for (let bits = 1; bits < 16; bits++) {
    code = (code + count[bits - 1]!) << 1;
    next[bits] = code;
  }
  const codes = new Uint16Array(lengths.length);
  for (let i = 0; i < lengths.length; i++) {
    const len = lengths[i]!;
    if (len === 0) continue;
    let c = next[len]!++;
    let r = 0;
    for (let b = 0; b < len; b++) {
      r = (r << 1) | (c & 1);
      c >>>= 1;
    }
    codes[i] = r;
  }
  return codes;
}

/** Writes one dynamic-Huffman block for tokens[from, to). */
function writeBlock(out: BitWriter, tokens: Uint32Array, from: number, to: number, final: boolean): void {
  const litFreq = new Uint32Array(286);
  const distFreq = new Uint32Array(30);
  for (let i = from; i < to; i++) {
    const t = tokens[i]!;
    if (t < 256) litFreq[t]!++;
    else {
      litFreq[257 + LEN_CODE[(t >>> 16) & 0x1ff]!]!++;
      distFreq[DIST_CODE[t & 0xffff]!]!++;
    }
  }
  litFreq[256] = 1;

  const litLen = codeLengths(litFreq, 15);
  let distLen = codeLengths(distFreq, 15);
  if (distLen.every((l) => l === 0)) {
    distLen = new Uint8Array(30);
    distLen[0] = 1;
    distLen[1] = 1;
  }
  let hlit = 286;
  while (hlit > 257 && litLen[hlit - 1] === 0) hlit--;
  let hdist = 30;
  while (hdist > 1 && distLen[hdist - 1] === 0) hdist--;

  // Run-length encode the code lengths (symbols 16, 17, 18).
  const all = new Uint8Array(hlit + hdist);
  all.set(litLen.subarray(0, hlit));
  all.set(distLen.subarray(0, hdist), hlit);
  const rle: number[] = []; // symbol | extra << 8
  const clFreq = new Uint32Array(19);
  for (let i = 0; i < all.length; ) {
    const v = all[i]!;
    let run = 1;
    while (i + run < all.length && all[i + run] === v) run++;
    if (v === 0 && run >= 3) {
      const r = Math.min(run, 138);
      if (r <= 10) rle.push(17 | ((r - 3) << 8)), clFreq[17]!++;
      else rle.push(18 | ((r - 11) << 8)), clFreq[18]!++;
      i += r;
    } else if (v !== 0 && run >= 4) {
      rle.push(v), clFreq[v]!++;
      const r = Math.min(run - 1, 6);
      rle.push(16 | ((r - 3) << 8)), clFreq[16]!++;
      i += 1 + r;
    } else {
      rle.push(v), clFreq[v]!++;
      i++;
    }
  }
  const clLen = codeLengths(clFreq, 7);
  const clCode = canonicalCodes(clLen);
  let hclen = 19;
  while (hclen > 4 && clLen[CL_ORDER[hclen - 1]!] === 0) hclen--;

  out.write(final ? 1 : 0, 1);
  out.write(2, 2);
  out.write(hlit - 257, 5);
  out.write(hdist - 1, 5);
  out.write(hclen - 4, 4);
  for (let i = 0; i < hclen; i++) out.write(clLen[CL_ORDER[i]!]!, 3);
  for (const item of rle) {
    const sym = item & 0xff;
    out.write(clCode[sym]!, clLen[sym]!);
    if (sym === 16) out.write(item >>> 8, 2);
    else if (sym === 17) out.write(item >>> 8, 3);
    else if (sym === 18) out.write(item >>> 8, 7);
  }

  const litCode = canonicalCodes(litLen);
  const distCode = canonicalCodes(distLen);
  for (let i = from; i < to; i++) {
    const t = tokens[i]!;
    if (t < 256) {
      out.write(litCode[t]!, litLen[t]!);
      continue;
    }
    const len = (t >>> 16) & 0x1ff;
    const dist = t & 0xffff;
    const lc = LEN_CODE[len]!;
    out.write(litCode[257 + lc]!, litLen[257 + lc]!);
    if (LEN_EXTRA[lc]) out.write(len - LEN_BASE[lc]!, LEN_EXTRA[lc]!);
    const dc = DIST_CODE[dist]!;
    out.write(distCode[dc]!, distLen[dc]!);
    if (DIST_EXTRA[dc]) out.write(dist - DIST_BASE[dc]!, DIST_EXTRA[dc]!);
  }
  out.write(litCode[256]!, litLen[256]!);
}

/** Compresses bytes to raw DEFLATE. */
export function deflateRawSync(data: Uint8Array): Uint8Array {
  const n = data.length;
  const out = new BitWriter((n >>> 2) + 64);
  if (n === 0) {
    // One final fixed-Huffman block holding only the end-of-block code.
    out.write(1, 1);
    out.write(1, 2);
    out.write(0, 7);
    return out.finish().slice();
  }

  const head = new Int32Array(HASH_SIZE).fill(-1);
  const prev = new Int32Array(WINDOW);
  const tokens = new Uint32Array(BLOCK_TOKENS);
  let count = 0;
  const hash = (p: number) => ((data[p]! << 10) ^ (data[p + 1]! << 5) ^ data[p + 2]!) & (HASH_SIZE - 1);
  const insert = (p: number) => {
    const h = hash(p);
    prev[p & (WINDOW - 1)] = head[h]!;
    head[h] = p;
  };

  let pos = 0;
  while (pos < n) {
    let bestLen = 0;
    let bestDist = 0;
    if (pos + MIN_MATCH <= n) {
      const limit = Math.min(MAX_MATCH, n - pos);
      let cand = head[hash(pos)]!;
      let chain = MAX_CHAIN;
      while (cand >= 0 && pos - cand <= WINDOW && chain-- > 0) {
        // Check the byte that would extend the best match first: most candidates fail here.
        if (data[cand + bestLen] === data[pos + bestLen] && data[cand] === data[pos] && data[cand + 1] === data[pos + 1]) {
          let len = 2;
          while (len < limit && data[cand + len] === data[pos + len]) len++;
          if (len > bestLen) {
            bestLen = len;
            bestDist = pos - cand;
            if (len >= NICE_MATCH || len === limit) break;
          }
        }
        const p = prev[cand & (WINDOW - 1)]!;
        if (p >= cand) break; // the chain wrapped around the window
        cand = p;
      }
    }

    if (bestLen >= MIN_MATCH) {
      tokens[count++] = ((bestLen << 16) | bestDist | 0x80000000) >>> 0;
      const end = pos + bestLen;
      for (; pos < end; pos++) if (pos + MIN_MATCH <= n) insert(pos);
    } else {
      tokens[count++] = data[pos]!;
      if (pos + MIN_MATCH <= n) insert(pos);
      pos++;
    }
    if (count === BLOCK_TOKENS) {
      writeBlock(out, tokens, 0, count, false);
      count = 0;
    }
  }
  writeBlock(out, tokens, 0, count, true);
  return out.finish().slice();
}
