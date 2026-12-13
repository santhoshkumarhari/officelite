/**
 * Minimal ZIP reader/writer with a pure-JS DEFLATE compressor and inflater.
 * No dependencies; works in Node, browsers, Deno and Bun.
 * Reading supports stored and deflated entries, including ZIP64 archives
 * produced by Excel/Word/PowerPoint. Optional size limits guard against
 * zip-bomb style payloads (see ZipReadOptions / inflate maxBytes).
 */

export type BytesInput = string | Uint8Array | ArrayBuffer | ArrayBufferView;

export interface ZipPart {
  name: string;
  data: BytesInput;
  compression?: string;
}

export interface ZipWriteOptions {
  modified?: Date;
  compression?: string;
}

export interface ZipReadFilteredOptions extends ZipReadOptions {
  /** When given, only entries whose names pass this predicate are decompressed. */
  accept?: (name: string) => boolean;
}

export interface ZipReadOptions {
  /** Maximum total uncompressed bytes across all entries (default: 512 MB; pass Infinity to disable). */
  maxUncompressedBytes?: number;
  /** Maximum number of entries (default: 100000). */
  maxEntries?: number;
}

export interface ZipReadResult {
  files: Map<string, Uint8Array>;
  names: string[];
}

const CRC_TABLE: Int32Array = (() => {
  const table = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c;
  }
  return table;
})();

// Slicing-by-8 tables derived from the basic table: CRC_TABLES[k] advances
// a CRC by k extra zero bytes, letting crc32 process 8 bytes per step.
const CRC_TABLES: Int32Array[] = (() => {
  const tables: Int32Array[] = [CRC_TABLE];
  for (let k = 1; k < 8; k++) {
    const prev = tables[k - 1];
    const table = new Int32Array(256);
    for (let n = 0; n < 256; n++) {
      table[n] = (prev[n] >>> 8) ^ CRC_TABLE[prev[n] & 0xff];
    }
    tables.push(table);
  }
  return tables;
})();

export function crc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  const len = data.length;
  let i = 0;
  const end8 = len - 7;
  while (i < end8) {
    const word = (data[i] | (data[i + 1] << 8) | (data[i + 2] << 16) | (data[i + 3] << 24)) >>> 0;
    const combined = (crc ^ word) | 0;
    crc =
      CRC_TABLES[7][combined & 0xff] ^
      CRC_TABLES[6][(combined >>> 8) & 0xff] ^
      CRC_TABLES[5][(combined >>> 16) & 0xff] ^
      CRC_TABLES[4][(combined >>> 24) & 0xff] ^
      CRC_TABLES[3][data[i + 4]] ^
      CRC_TABLES[2][data[i + 5]] ^
      CRC_TABLES[1][data[i + 6]] ^
      CRC_TABLES[0][data[i + 7]];
    i += 8;
  }
  while (i < len) {
    crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
    i++;
  }
  return (crc ^ 0xffffffff) >>> 0;
}

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder();

export function toBytes(data: BytesInput): Uint8Array {
  if (typeof data === "string") return textEncoder.encode(data);
  if (data instanceof Uint8Array) return data;
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (ArrayBuffer.isView(data)) {
    return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  }
  throw new TypeError("Expected a string, Uint8Array or ArrayBuffer");
}

/** Decode text bytes, honouring UTF-8/UTF-16 byte-order marks. */
export function decodeTextBytes(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder("utf-16le").decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder("utf-16be").decode(bytes.subarray(2));
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return textDecoder.decode(bytes.subarray(3));
  }
  // BOM-less UTF-16 (common in Excel Unicode exports): ASCII code units
  // leave a NUL byte in every second position.
  const sampleLen = Math.min(bytes.length, 1024);
  if (sampleLen >= 8) {
    let evenZeros = 0;
    let oddZeros = 0;
    let pairs = 0;
    for (let i = 0; i + 1 < sampleLen; i += 2) {
      pairs++;
      if (bytes[i] === 0) evenZeros++;
      if (bytes[i + 1] === 0) oddZeros++;
    }
    if (pairs > 0 && oddZeros / pairs > 0.5 && evenZeros / pairs < 0.1) {
      return new TextDecoder("utf-16le").decode(bytes);
    }
    if (pairs > 0 && evenZeros / pairs > 0.5 && oddZeros / pairs < 0.1) {
      return new TextDecoder("utf-16be").decode(bytes);
    }
  }
  return textDecoder.decode(bytes);
}

export function toText(data: BytesInput): string {
  return decodeTextBytes(toBytes(data));
}

/* ------------------------------------------------------------------ */
/* DEFLATE (RFC 1951) decompression                                    */
/* ------------------------------------------------------------------ */

const LENGTH_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
  35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258,
];
const LENGTH_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
  3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
  257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
  7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];
const CLEN_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 15, 1, 14];
const MAX_BITS = 15;

class BitReader {
  readonly bytes: Uint8Array;
  pos = 0;
  private acc = 0;
  private bits = 0;
  constructor(bytes: Uint8Array) {
    this.bytes = bytes;
  }
  get(count: number): number {
    let acc = this.acc;
    let bits = this.bits;
    let pos = this.pos;
    while (bits < count) {
      if (pos >= this.bytes.length) {
        throw new Error("Unexpected end of DEFLATE stream");
      }
      acc |= this.bytes[pos++] << bits;
      bits += 8;
    }
    const value = acc & ((1 << count) - 1);
    this.acc = acc >>> count;
    this.bits = bits - count;
    this.pos = pos;
    return value;
  }
  align(): void {
    // Drop padding bits of the current byte; pos already points past it.
    this.acc = 0;
    this.bits = 0;
  }
}

/** Growable byte buffer for inflate output (avoids per-byte array pushes). */
class ByteBuffer {
  buf: Uint8Array;
  len = 0;
  constructor(capacity = 1 << 16) {
    this.buf = new Uint8Array(capacity);
  }
  ensure(extra: number): void {
    const needed = this.len + extra;
    if (needed <= this.buf.length) return;
    let cap = this.buf.length * 2;
    while (cap < needed) cap *= 2;
    const next = new Uint8Array(cap);
    next.set(this.buf.subarray(0, this.len));
    this.buf = next;
  }
  finish(): Uint8Array {
    return this.buf.slice(0, this.len);
  }
}

interface Huffman {
  counts: Int32Array;
  symbols: Int32Array;
}

function buildHuffman(lengths: number[], allowEmpty = false): Huffman {
  // Canonical Huffman decoding tables (puff-style): symbols sorted by
  // (code length, symbol), decoded by range checks instead of a hash map.
  const counts = new Int32Array(MAX_BITS + 1);
  for (const len of lengths) {
    if (len > MAX_BITS) throw new Error("Invalid DEFLATE code length");
    if (len) counts[len]++;
  }
  // Kraft check: over-subscribed lengths are never valid. Incomplete codes are
  // only valid as a single-symbol code (or an empty distance code, which fails
  // cleanly if a distance is ever decoded from it).
  let left = 1;
  let codeCount = 0;
  for (let len = 1; len <= MAX_BITS; len++) {
    left <<= 1;
    left -= counts[len];
    codeCount += counts[len];
    if (left < 0) throw new Error("Over-subscribed DEFLATE code lengths");
  }
  if (left > 0 && codeCount !== 1 && !(allowEmpty && codeCount === 0)) {
    throw new Error("Incomplete DEFLATE code lengths");
  }
  let total = 0;
  for (let len = 1; len <= MAX_BITS; len++) total += counts[len];
  const symbols = new Int32Array(total);
  const offsets = new Int32Array(MAX_BITS + 2);
  let sum = 0;
  for (let len = 1; len <= MAX_BITS; len++) {
    offsets[len] = sum;
    sum += counts[len];
  }
  const next = Int32Array.from(offsets);
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len) symbols[next[len]++] = sym;
  }
  return { counts, symbols };
}

function decodeSymbol(reader: BitReader, huffman: Huffman): number {
  let code = 0;
  let first = 0;
  let index = 0;
  for (let len = 1; len <= MAX_BITS; len++) {
    code |= reader.get(1);
    const count = huffman.counts[len];
    if (code - first < count) return huffman.symbols[index + (code - first)];
    index += count;
    first = (first + count) << 1;
    code <<= 1;
  }
  throw new Error("Invalid DEFLATE Huffman code");
}

function inflateBlock(
  reader: BitReader,
  litHuffman: Huffman,
  distHuffman: Huffman,
  out: ByteBuffer,
  maxBytes: number
): void {
  for (;;) {
    const symbol = decodeSymbol(reader, litHuffman);
    if (symbol < 256) {
      if (out.len >= maxBytes) throw new Error("DEFLATE output exceeds maximum size");
      out.ensure(1);
      out.buf[out.len++] = symbol;
    } else if (symbol === 256) {
      return;
    } else {
      const li = symbol - 257;
      if (li >= LENGTH_BASE.length) throw new Error("Invalid DEFLATE length symbol");
      const length = LENGTH_BASE[li] + reader.get(LENGTH_EXTRA[li]);
      const distSymbol = decodeSymbol(reader, distHuffman);
      if (distSymbol >= DIST_BASE.length) throw new Error("Invalid DEFLATE distance symbol");
      const distance = DIST_BASE[distSymbol] + reader.get(DIST_EXTRA[distSymbol]);
      const start = out.len - distance;
      if (start < 0) throw new Error("Invalid DEFLATE distance (before start of output)");
      if (out.len + length > maxBytes) {
        throw new Error("DEFLATE output exceeds maximum size");
      }
      out.ensure(length);
      if (length <= distance) {
        out.buf.set(out.buf.subarray(start, start + length), out.len);
        out.len += length;
      } else {
        for (let i = 0; i < length; i++) out.buf[out.len++] = out.buf[start + i];
      }
    }
  }
}

export interface InflateOptions {
  /** Abort with an error once decompressed output exceeds this many bytes (default: 512 MB; pass Infinity to disable). */
  maxBytes?: number;
}

/** Decompress a raw DEFLATE stream (no zlib/gzip wrapper). */
export function inflate(data: BytesInput, options: InflateOptions = {}): Uint8Array {
  const bytes = toBytes(data);
  const maxBytes = options.maxBytes ?? 512 * 1024 * 1024;
  const reader = new BitReader(bytes);
  const out = new ByteBuffer();
  let final = false;
  while (!final) {
    final = reader.get(1) === 1;
    const type = reader.get(2);
    if (type === 0) {
      reader.align();
      if (reader.pos + 4 > bytes.length) throw new Error("Unexpected end of DEFLATE stream");
      const len = bytes[reader.pos] | (bytes[reader.pos + 1] << 8);
      reader.pos += 4; // LEN + NLEN
      if (out.len + len > maxBytes) {
        throw new Error("DEFLATE output exceeds maximum size");
      }
      if (reader.pos + len > bytes.length) throw new Error("Unexpected end of DEFLATE stream");
      out.ensure(len);
      out.buf.set(bytes.subarray(reader.pos, reader.pos + len), out.len);
      out.len += len;
      reader.pos += len;
    } else if (type === 1 || type === 2) {
      let litLengths: number[];
      let distLengths: number[];
      if (type === 1) {
        litLengths = new Array<number>(288);
        for (let i = 0; i < 144; i++) litLengths[i] = 8;
        for (let i = 144; i < 256; i++) litLengths[i] = 9;
        for (let i = 256; i < 280; i++) litLengths[i] = 7;
        for (let i = 280; i < 288; i++) litLengths[i] = 8;
        distLengths = new Array<number>(32).fill(5);
      } else {
        const hlit = reader.get(5) + 257;
        const hdist = reader.get(5) + 1;
        const hclen = reader.get(4) + 4;
        const clenLengths = new Array<number>(19).fill(0);
        for (let i = 0; i < hclen; i++) clenLengths[CLEN_ORDER[i]] = reader.get(3);
        const clenHuffman = buildHuffman(clenLengths);
        const lengths = new Array<number>(hlit + hdist).fill(0);
        let i = 0;
        while (i < lengths.length) {
          const symbol = decodeSymbol(reader, clenHuffman);
          if (symbol < 16) {
            lengths[i++] = symbol;
          } else if (symbol === 16) {
            if (i === 0) throw new Error("Invalid DEFLATE repeat with no previous length");
            const repeat = 3 + reader.get(2);
            if (i + repeat > lengths.length) throw new Error("Invalid DEFLATE code length repeat");
            const prev = lengths[i - 1];
            for (let r = 0; r < repeat; r++) lengths[i++] = prev;
          } else if (symbol === 17) {
            const repeat = 3 + reader.get(3);
            if (i + repeat > lengths.length) throw new Error("Invalid DEFLATE code length repeat");
            for (let r = 0; r < repeat; r++) lengths[i++] = 0;
          } else {
            const repeat = 11 + reader.get(7);
            if (i + repeat > lengths.length) throw new Error("Invalid DEFLATE code length repeat");
            for (let r = 0; r < repeat; r++) lengths[i++] = 0;
          }
        }
        litLengths = lengths.slice(0, hlit);
        distLengths = lengths.slice(hlit);
      }
      inflateBlock(reader, buildHuffman(litLengths), buildHuffman(distLengths, true), out, maxBytes);
    } else {
      throw new Error("Invalid DEFLATE block type");
    }
  }
  return out.finish();
}

/* ------------------------------------------------------------------ */
/* DEFLATE compression (fixed Huffman + greedy LZ77), zlib, gzip       */
/* ------------------------------------------------------------------ */

export function adler32(data: BytesInput): number {
  const bytes = toBytes(data);
  let a = 1;
  let b = 0;
  // Defer the modulo over chunks of 5552 bytes (the largest run for which
  // b cannot overflow exact integer arithmetic in a double).
  const chunk = 5552;
  for (let start = 0; start < bytes.length; start += chunk) {
    const end = Math.min(start + chunk, bytes.length);
    for (let i = start; i < end; i++) {
      a += bytes[i];
      b += a;
    }
    a %= 65521;
    b %= 65521;
  }
  return (((b << 16) | a) >>> 0);
}

class BitWriter {
  private buf = new Uint8Array(1 << 16);
  private len = 0;
  private acc = 0;
  private bits = 0;
  writeBits(value: number, count: number): void {
    this.acc |= (value & ((1 << count) - 1)) << this.bits;
    this.bits += count;
    while (this.bits >= 8) {
      if (this.len === this.buf.length) {
        const next = new Uint8Array(this.buf.length * 2);
        next.set(this.buf);
        this.buf = next;
      }
      this.buf[this.len++] = this.acc & 0xff;
      this.acc >>= 8;
      this.bits -= 8;
    }
  }
  finish(): Uint8Array {
    if (this.bits > 0) {
      if (this.len === this.buf.length) {
        const next = new Uint8Array(this.buf.length * 2);
        next.set(this.buf);
        this.buf = next;
      }
      this.buf[this.len++] = this.acc & 0xff;
    }
    return this.buf.slice(0, this.len);
  }
}

interface CanonicalCode {
  code: number;
  length: number;
}

function canonicalCodes(lengths: number[]): Array<CanonicalCode | null> {
  const counts = new Array<number>(MAX_BITS + 1).fill(0);
  for (const len of lengths) if (len) counts[len]++;
  const nextCode = new Array<number>(MAX_BITS + 1).fill(0);
  let code = 0;
  for (let len = 1; len <= MAX_BITS; len++) {
    code = (code + counts[len - 1]) << 1;
    nextCode[len] = code;
  }
  return lengths.map((len: number) => {
    if (!len) return null;
    const assigned = nextCode[len]++;
    return { code: assigned, length: len };
  });
}

function reversedCanonicalCodes(lengths: number[]): Array<CanonicalCode | null> {
  // Huffman codes are packed most-significant-bit first; pre-reverse each
  // fixed code once so the hot loop is a single writeBits call.
  return canonicalCodes(lengths).map((entry) => {
    if (!entry) return null;
    let rev = 0;
    for (let i = 0; i < entry.length; i++) {
      rev |= ((entry.code >> (entry.length - 1 - i)) & 1) << i;
    }
    return { code: rev, length: entry.length };
  });
}

const FIXED_LIT: Array<CanonicalCode | null> = reversedCanonicalCodes([
  ...new Array<number>(144).fill(8),
  ...new Array<number>(112).fill(9),
  ...new Array<number>(24).fill(7),
  ...new Array<number>(8).fill(8),
]);
const FIXED_DIST: Array<CanonicalCode | null> = reversedCanonicalCodes(new Array<number>(30).fill(5));

interface LengthSymbolResult {
  symbol: number;
  extra: number;
  extraBits: number;
}

function lengthSymbol(length: number): LengthSymbolResult {
  if (length === 258) return { symbol: 285, extra: 0, extraBits: 0 };
  for (let i = 0; i < 28; i++) {
    const max = LENGTH_BASE[i] + (1 << LENGTH_EXTRA[i]) - 1;
    if (length >= LENGTH_BASE[i] && length <= max) {
      return { symbol: 257 + i, extra: length - LENGTH_BASE[i], extraBits: LENGTH_EXTRA[i] };
    }
  }
  return { symbol: 285, extra: 0, extraBits: 0 };
}

function distSymbol(distance: number): LengthSymbolResult {
  for (let i = 29; i >= 0; i--) {
    if (distance >= DIST_BASE[i]) {
      return { symbol: i, extra: distance - DIST_BASE[i], extraBits: DIST_EXTRA[i] };
    }
  }
  return { symbol: 0, extra: 0, extraBits: 0 };
}

/** Compress bytes as a raw DEFLATE stream (single fixed-Huffman block). */
export function deflateCompress(data: BytesInput): Uint8Array {
  const bytes = toBytes(data);
  const writer = new BitWriter();
  writer.writeBits(1, 1); // BFINAL
  writer.writeBits(1, 2); // BTYPE = fixed Huffman

  const HASH_SIZE = 8192;
  // Hash chains as linked lists (head + prev per position): O(1) insert
  // instead of array push/shift on every position.
  const head = new Int32Array(HASH_SIZE).fill(-1);
  const prev = new Int32Array(bytes.length);
  const hashAt = (pos: number): number =>
    ((bytes[pos] << 10) ^ (bytes[pos + 1] << 5) ^ bytes[pos + 2]) & (HASH_SIZE - 1);
  const insert = (pos: number): void => {
    if (pos + 2 >= bytes.length) return;
    const h = hashAt(pos);
    prev[pos] = head[h];
    head[h] = pos;
  };

  let i = 0;
  while (i < bytes.length) {
    let bestLength = 0;
    let bestDistance = 0;
    if (i + 2 < bytes.length) {
      let pos = head[hashAt(i)];
      let chain = 0;
      while (pos >= 0 && chain < 64) {
        const distance = i - pos;
        if (distance > 32768) break;
        const maxMatch = Math.min(258, bytes.length - i);
        // Cheap rejection: a candidate can only beat the current best if
        // it also matches at bestLength.
        if (bestLength === 0 || bytes[pos + bestLength] === bytes[i + bestLength]) {
          let len = 0;
          while (len < maxMatch && bytes[pos + len] === bytes[i + len]) len++;
          if (len > bestLength) {
            bestLength = len;
            bestDistance = distance;
            if (len >= 258) break;
          }
        }
        pos = prev[pos];
        chain++;
      }
    }
    if (bestLength >= 3) {
      const { symbol, extra, extraBits } = lengthSymbol(bestLength);
      const litCode = FIXED_LIT[symbol] as CanonicalCode;
      writer.writeBits(litCode.code, litCode.length);
      if (extraBits) writer.writeBits(extra, extraBits);
      const d = distSymbol(bestDistance);
      const distCode = FIXED_DIST[d.symbol] as CanonicalCode;
      writer.writeBits(distCode.code, distCode.length);
      if (d.extraBits) writer.writeBits(d.extra, d.extraBits);
      for (let k = 0; k < bestLength; k++) insert(i + k);
      i += bestLength;
    } else {
      const code = FIXED_LIT[bytes[i]] as CanonicalCode;
      writer.writeBits(code.code, code.length);
      insert(i);
      i++;
    }
  }
  const endCode = FIXED_LIT[256] as CanonicalCode;
  writer.writeBits(endCode.code, endCode.length);
  return writer.finish();
}

/** Compress with the zlib wrapper (RFC 1950), as used by PNG/PDF streams. */
export function zlibCompress(data: BytesInput): Uint8Array {
  const bytes = toBytes(data);
  const body = deflateCompress(bytes);
  const out = new Uint8Array(2 + body.length + 4);
  out[0] = 0x78;
  out[1] = 0x9c;
  out.set(body, 2);
  const adler = adler32(bytes);
  const trailer = out.length - 4;
  out[trailer] = (adler >>> 24) & 0xff;
  out[trailer + 1] = (adler >>> 16) & 0xff;
  out[trailer + 2] = (adler >>> 8) & 0xff;
  out[trailer + 3] = adler & 0xff;
  return out;
}

/** Compress as a gzip member (RFC 1952). */
export function gzipCompress(data: BytesInput): Uint8Array {
  const bytes = toBytes(data);
  const body = deflateCompress(bytes);
  const out = new Uint8Array(10 + body.length + 8);
  out.set([0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0xff]);
  out.set(body, 10);
  const trailer = out.length - 8;
  const crc = crc32(bytes);
  const size = bytes.length >>> 0;
  out[trailer] = crc & 0xff;
  out[trailer + 1] = (crc >>> 8) & 0xff;
  out[trailer + 2] = (crc >>> 16) & 0xff;
  out[trailer + 3] = (crc >>> 24) & 0xff;
  out[trailer + 4] = size & 0xff;
  out[trailer + 5] = (size >>> 8) & 0xff;
  out[trailer + 6] = (size >>> 16) & 0xff;
  out[trailer + 7] = (size >>> 24) & 0xff;
  return out;
}

/** Decompress a gzip member. */
export function gunzipDecompress(data: BytesInput, options: InflateOptions = {}): Uint8Array {
  const bytes = toBytes(data);
  if (bytes.length < 18 || bytes[0] !== 0x1f || bytes[1] !== 0x8b || bytes[2] !== 8) {
    throw new Error("Not a gzip file");
  }
  const flags = bytes[3];
  let pos = 10;
  if (flags & 0x04) {
    // FEXTRA
    const xlen = bytes[pos] | (bytes[pos + 1] << 8);
    pos += 2 + xlen;
  }
  if (flags & 0x08) {
    while (pos < bytes.length && bytes[pos] !== 0) pos++;
    pos++;
  }
  if (flags & 0x10) {
    while (pos < bytes.length && bytes[pos] !== 0) pos++;
    pos++;
  }
  if (flags & 0x02) pos += 2; // FHCRC
  const body = bytes.subarray(pos, bytes.length - 8);
  const result = inflate(body, options);
  const trailer = bytes.length - 8;
  const expectedCrc =
    (bytes[trailer] |
      (bytes[trailer + 1] << 8) |
      (bytes[trailer + 2] << 16) |
      (bytes[trailer + 3] << 24)) >>>
    0;
  if (crc32(result) !== expectedCrc) throw new Error("gzip CRC mismatch");
  return result;
}
/* ------------------------------------------------------------------ */
/* ZIP writing                                                         */
/* ------------------------------------------------------------------ */

function dosDateTime(date: Date): { dosTime: number; dosDate: number } {
  const d = date instanceof Date ? date : new Date();
  const year = Math.min(127, Math.max(0, d.getFullYear() - 1980));
  const dosTime =
    (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2);
  const dosDate = (year << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  return { dosTime, dosDate };
}

/**
 * Create a ZIP archive.
 * Compression is "store" by default; pass {compression:"deflate"} here or
 * per part to emit deflated entries.
 */
export function zipWrite(parts: ZipPart[], options: ZipWriteOptions = {}): Uint8Array {
  const { dosTime, dosDate } = dosDateTime(options.modified || new Date());
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;

  const push = (bytes: Uint8Array): void => {
    chunks.push(bytes);
    offset += bytes.length;
  };
  const u16 = (v: number): Uint8Array =>
    new Uint8Array([v & 0xff, (v >> 8) & 0xff]);
  const u32 = (v: number): Uint8Array =>
    new Uint8Array([v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, (v >> 24) & 0xff]);
  const concat = (...arrs: Uint8Array[]): Uint8Array => {
    const total = arrs.reduce((sum: number, a: Uint8Array) => sum + a.length, 0);
    const out = new Uint8Array(total);
    let p = 0;
    for (const a of arrs) {
      out.set(a, p);
      p += a.length;
    }
    return out;
  };

  const seenNames = new Set<string>();
  for (const part of parts) {
    if (seenNames.has(part.name)) {
      throw new Error(`zip.write: duplicate entry name "${part.name}"`);
    }
    seenNames.add(part.name);
    const name = textEncoder.encode(part.name);
    const data = toBytes(part.data);
    const compression = part.compression || options.compression || "store";
    const method = compression === "deflate" ? 8 : 0;
    const stored = method === 8 ? deflateCompress(data) : data;
    const crc = crc32(data);
    const localOffset = offset;
    push(
      concat(
        u32(0x04034b50), u16(20), u16(0x0800), u16(method),
        u16(dosTime), u16(dosDate), u32(crc), u32(stored.length), u32(data.length),
        u16(name.length), u16(0), name, stored
      )
    );
    central.push(
      concat(
        u32(0x02014b50), u16(20), u16(20), u16(0x0800), u16(method),
        u16(dosTime), u16(dosDate), u32(crc), u32(stored.length), u32(data.length),
        u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(localOffset), name
      )
    );
  }

  const centralStart = offset;
  let centralSize = 0;
  for (const entry of central) {
    push(entry);
    centralSize += entry.length;
  }
  push(
    concat(
      u32(0x06054b50), u16(0), u16(0), u16(parts.length), u16(parts.length),
      u32(centralSize), u32(centralStart), u16(0)
    )
  );
  return concat(...chunks);
}

/* ------------------------------------------------------------------ */
/* ZIP reading                                                         */
/* ------------------------------------------------------------------ */

function readU16(bytes: Uint8Array, offset: number): number {
  return bytes[offset] | (bytes[offset + 1] << 8);
}
function readU32(bytes: Uint8Array, offset: number): number {
  return (
    (bytes[offset] |
      (bytes[offset + 1] << 8) |
      (bytes[offset + 2] << 16) |
      (bytes[offset + 3] << 24)) >>>
    0
  );
}
function readU64(bytes: Uint8Array, offset: number): number {
  const low = readU32(bytes, offset);
  const high = readU32(bytes, offset + 4);
  return high * 0x100000000 + low;
}

interface ZipEntrySizes {
  compressed: number;
  uncompressed: number;
  localOffset: number;
}

function parseZip64Extra(extra: Uint8Array, sizes: ZipEntrySizes): ZipEntrySizes {
  let p = 0;
  while (p + 4 <= extra.length) {
    const tag = readU16(extra, p);
    const size = readU16(extra, p + 2);
    const start = p + 4;
    if (tag === 0x0001) {
      let q = start;
      if (sizes.uncompressed === 0xffffffff) {
        sizes.uncompressed = readU64(extra, q);
        q += 8;
      }
      if (sizes.compressed === 0xffffffff) {
        sizes.compressed = readU64(extra, q);
        q += 8;
      }
      if (sizes.localOffset === 0xffffffff) {
        sizes.localOffset = readU64(extra, q);
        q += 8;
      }
    }
    p = start + size;
  }
  return sizes;
}

/**
 * Read a ZIP archive into a map of name -> bytes.
 * Supports stored + deflated entries and ZIP64.
 * Entry names are treated as opaque map keys (never used as filesystem
 * paths by this library), so traversal sequences in names are inert.
 */
export const DEFAULT_ZIP_MAX_ENTRIES = 100_000;
export const DEFAULT_ZIP_MAX_UNCOMPRESSED_BYTES = 512 * 1024 * 1024;

interface ZipCentralEntry {
  name: string;
  method: number;
  crc: number;
  compressed: number;
  uncompressed: number;
  localOffset: number;
}

function readCentralDirectory(bytes: Uint8Array): ZipCentralEntry[] {
  if (bytes.length < 22) throw new Error("Not a ZIP file (too small)");

  // Find End Of Central Directory, scanning from the end.
  let eocd = -1;
  const minPos = Math.max(0, bytes.length - 66000);
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (readU32(bytes, i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("Not a ZIP file (end of central directory not found)");

  let totalEntries = readU16(bytes, eocd + 10);
  let centralSize = readU32(bytes, eocd + 12);
  let centralOffset = readU32(bytes, eocd + 16);

  // ZIP64 locator sits directly before the regular EOCD.
  if (
    totalEntries === 0xffff ||
    centralSize === 0xffffffff ||
    centralOffset === 0xffffffff
  ) {
    const locator = eocd - 20;
    if (locator < 0 || readU32(bytes, locator) !== 0x07064b50) {
      throw new Error("ZIP64 end of central directory locator not found");
    }
    const zip64Offset = readU64(bytes, locator + 8);
    if (readU32(bytes, zip64Offset) !== 0x06064b50) {
      throw new Error("ZIP64 end of central directory not found");
    }
    totalEntries = readU64(bytes, zip64Offset + 32);
    centralSize = readU64(bytes, zip64Offset + 40);
    centralOffset = readU64(bytes, zip64Offset + 48);
  }

  const entries: ZipCentralEntry[] = [];
  let p = centralOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (readU32(bytes, p) !== 0x02014b50) {
      throw new Error("Corrupt ZIP central directory");
    }
    const method = readU16(bytes, p + 10);
    const crc = readU32(bytes, p + 16);
    const sizes: ZipEntrySizes = {
      compressed: readU32(bytes, p + 20),
      uncompressed: readU32(bytes, p + 24),
      localOffset: readU32(bytes, p + 42),
    };
    const nameLen = readU16(bytes, p + 28);
    const extraLen = readU16(bytes, p + 30);
    const commentLen = readU16(bytes, p + 32);
    const name = textDecoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));
    const extra = bytes.subarray(p + 46 + nameLen, p + 46 + nameLen + extraLen);
    parseZip64Extra(extra, sizes);
    entries.push({
      name,
      method,
      crc,
      compressed: sizes.compressed,
      uncompressed: sizes.uncompressed,
      localOffset: sizes.localOffset,
    });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

function inflateEntryData(
  bytes: Uint8Array,
  entry: ZipCentralEntry,
  cap: number,
  limit: number
): Uint8Array {
  const local = entry.localOffset;
  if (readU32(bytes, local) !== 0x04034b50) {
    throw new Error(`Corrupt ZIP local header for "${entry.name}"`);
  }
  const localNameLen = readU16(bytes, local + 26);
  const localExtraLen = readU16(bytes, local + 28);
  const dataStart = local + 30 + localNameLen + localExtraLen;
  const compressedData = bytes.subarray(dataStart, dataStart + entry.compressed);

  let data: Uint8Array;
  if (entry.method === 0) {
    if (compressedData.length > cap) {
      throw new Error(`ZIP uncompressed size exceeds limit of ${limit} bytes`);
    }
    data = compressedData.slice();
  } else if (entry.method === 8) {
    data = inflate(compressedData, { maxBytes: cap });
  } else {
    throw new Error(`Unsupported ZIP compression method ${entry.method} for "${entry.name}"`);
  }
  if (entry.crc !== 0 && crc32(data) !== entry.crc) {
    throw new Error(`CRC mismatch in ZIP entry "${entry.name}"`);
  }
  return data;
}

/** Entry names only, without decompressing any entry data. */
export function zipListNames(input: BytesInput): string[] {
  return readCentralDirectory(toBytes(input)).map((entry) => entry.name);
}

/** Decoded text of a single entry, decompressing only that entry. */
export function zipReadEntryText(input: BytesInput, name: string): string | null {
  const bytes = toBytes(input);
  const entry = readCentralDirectory(bytes).find((e) => e.name === name);
  if (!entry) return null;
  const declaredCap =
    entry.uncompressed !== 0xffffffff && Number.isFinite(entry.uncompressed)
      ? Math.min(entry.uncompressed, 64 * 1024 * 1024)
      : 64 * 1024 * 1024;
  return decodeTextBytes(inflateEntryData(bytes, entry, declaredCap, declaredCap));
}

export function zipReadFiltered(input: BytesInput, options: ZipReadFilteredOptions = {}): ZipReadResult {
  const bytes = toBytes(input);
  const entries = readCentralDirectory(bytes);
  const maxEntries = options.maxEntries ?? DEFAULT_ZIP_MAX_ENTRIES;
  if (entries.length > maxEntries) {
    throw new Error(`ZIP entry count ${entries.length} exceeds limit ${maxEntries}`);
  }
  const maxUncompressedBytes = options.maxUncompressedBytes ?? DEFAULT_ZIP_MAX_UNCOMPRESSED_BYTES;
  const files = new Map<string, Uint8Array>();
  const names: string[] = [];
  let totalUncompressed = 0;
  for (const entry of entries) {
    if (options.accept && !options.accept(entry.name)) continue;
    const declared = entry.uncompressed;
    if (
      Number.isFinite(maxUncompressedBytes) &&
      totalUncompressed + declared > maxUncompressedBytes
    ) {
      throw new Error(
        `ZIP uncompressed size exceeds limit of ${maxUncompressedBytes} bytes`
      );
    }
    const remaining = Number.isFinite(maxUncompressedBytes)
      ? maxUncompressedBytes - totalUncompressed
      : Number.POSITIVE_INFINITY;
    const cap =
      entry.method === 8 && declared !== 0xffffffff && Number.isFinite(declared)
        ? Math.min(declared, remaining)
        : remaining;
    const data = inflateEntryData(bytes, entry, cap, maxUncompressedBytes);
    totalUncompressed += data.length;
    files.set(entry.name, data);
    names.push(entry.name);
  }
  return { files, names };
}

export function zipRead(input: BytesInput, options: ZipReadOptions = {}): ZipReadResult {
  return zipReadFiltered(input, options);
}

export function zipGetText(files: Map<string, Uint8Array>, name: string): string | null {
  const data = files.get(name);
  return data ? decodeTextBytes(data) : null;
}

