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

export interface ZipReadOptions {
  /** Maximum total uncompressed bytes across all entries (default: unlimited). */
  maxUncompressedBytes?: number;
  /** Maximum number of entries (default: unlimited). */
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

export function crc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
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

export function toText(data: BytesInput): string {
  return textDecoder.decode(toBytes(data));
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
  bit = 0;
  constructor(bytes: Uint8Array) {
    this.bytes = bytes;
  }
  get(count: number): number {
    let value = 0;
    for (let i = 0; i < count; i++) {
      if (this.pos >= this.bytes.length) {
        throw new Error("Unexpected end of DEFLATE stream");
      }
      value |= ((this.bytes[this.pos] >> this.bit) & 1) << i;
      this.bit++;
      if (this.bit === 8) {
        this.bit = 0;
        this.pos++;
      }
    }
    return value;
  }
  align(): void {
    if (this.bit !== 0) {
      this.bit = 0;
      this.pos++;
    }
  }
}

interface Huffman {
  map: Map<number, number>;
  maxLen: number;
}

function buildHuffman(lengths: number[]): Huffman {
  // Canonical Huffman codes per RFC 1951 section 3.2.2.
  const counts = new Array<number>(MAX_BITS + 1).fill(0);
  for (const len of lengths) if (len) counts[len]++;
  const nextCode = new Array<number>(MAX_BITS + 1).fill(0);
  let code = 0;
  for (let len = 1; len <= MAX_BITS; len++) {
    code = (code + counts[len - 1]) << 1;
    nextCode[len] = code;
  }
  const map = new Map<number, number>();
  let maxLen = 0;
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len) {
      map.set((len << 16) | nextCode[len], sym);
      nextCode[len]++;
      if (len > maxLen) maxLen = len;
    }
  }
  return { map, maxLen };
}

function decodeSymbol(reader: BitReader, huffman: Huffman): number {
  let code = 0;
  for (let len = 1; len <= huffman.maxLen; len++) {
    code = (code << 1) | reader.get(1);
    const symbol = huffman.map.get((len << 16) | code);
    if (symbol !== undefined) return symbol;
  }
  throw new Error("Invalid DEFLATE Huffman code");
}

function inflateBlock(
  reader: BitReader,
  litHuffman: Huffman,
  distHuffman: Huffman,
  out: number[],
  maxBytes: number
): void {
  for (;;) {
    const symbol = decodeSymbol(reader, litHuffman);
    if (symbol < 256) {
      out.push(symbol);
      if (out.length > maxBytes) throw new Error("DEFLATE output exceeds maximum size");
    } else if (symbol === 256) {
      return;
    } else {
      const li = symbol - 257;
      if (li >= LENGTH_BASE.length) throw new Error("Invalid DEFLATE length symbol");
      const length = LENGTH_BASE[li] + reader.get(LENGTH_EXTRA[li]);
      const distSymbol = decodeSymbol(reader, distHuffman);
      if (distSymbol >= DIST_BASE.length) throw new Error("Invalid DEFLATE distance symbol");
      const distance = DIST_BASE[distSymbol] + reader.get(DIST_EXTRA[distSymbol]);
      const start = out.length - distance;
      if (start < 0) throw new Error("Invalid DEFLATE distance (before start of output)");
      if (out.length + length > maxBytes) {
        throw new Error("DEFLATE output exceeds maximum size");
      }
      for (let i = 0; i < length; i++) out.push(out[start + i]);
    }
  }
}

export interface InflateOptions {
  /** Abort with an error once decompressed output exceeds this many bytes. */
  maxBytes?: number;
}

/** Decompress a raw DEFLATE stream (no zlib/gzip wrapper). */
export function inflate(data: BytesInput, options: InflateOptions = {}): Uint8Array {
  const bytes = toBytes(data);
  const maxBytes = options.maxBytes ?? Number.POSITIVE_INFINITY;
  const reader = new BitReader(bytes);
  const out: number[] = [];
  let final = false;
  while (!final) {
    final = reader.get(1) === 1;
    const type = reader.get(2);
    if (type === 0) {
      reader.align();
      if (reader.pos + 4 > bytes.length) throw new Error("Unexpected end of DEFLATE stream");
      const len = bytes[reader.pos] | (bytes[reader.pos + 1] << 8);
      reader.pos += 4; // LEN + NLEN
      if (out.length + len > maxBytes) {
        throw new Error("DEFLATE output exceeds maximum size");
      }
      for (let i = 0; i < len; i++) {
        if (reader.pos >= bytes.length) throw new Error("Unexpected end of DEFLATE stream");
        out.push(bytes[reader.pos++]);
      }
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
            const prev = lengths[i - 1];
            for (let r = 0; r < repeat; r++) lengths[i++] = prev;
          } else if (symbol === 17) {
            const repeat = 3 + reader.get(3);
            for (let r = 0; r < repeat; r++) lengths[i++] = 0;
          } else {
            const repeat = 11 + reader.get(7);
            for (let r = 0; r < repeat; r++) lengths[i++] = 0;
          }
        }
        litLengths = lengths.slice(0, hlit);
        distLengths = lengths.slice(hlit);
      }
      inflateBlock(reader, buildHuffman(litLengths), buildHuffman(distLengths), out, maxBytes);
    } else {
      throw new Error("Invalid DEFLATE block type");
    }
  }
  return Uint8Array.from(out);
}

/* ------------------------------------------------------------------ */
/* DEFLATE compression (fixed Huffman + greedy LZ77), zlib, gzip       */
/* ------------------------------------------------------------------ */

export function adler32(data: BytesInput): number {
  const bytes = toBytes(data);
  let a = 1;
  let b = 0;
  for (let i = 0; i < bytes.length; i++) {
    a += bytes[i];
    if (a >= 65521) a -= 65521;
    b += a;
    if (b >= 65521) b -= 65521;
  }
  return (((b << 16) | a) >>> 0);
}

class BitWriter {
  bytes: number[] = [];
  acc = 0;
  bits = 0;
  writeBits(value: number, count: number): void {
    this.acc |= (value & ((1 << count) - 1)) << this.bits;
    this.bits += count;
    while (this.bits >= 8) {
      this.bytes.push(this.acc & 0xff);
      this.acc >>= 8;
      this.bits -= 8;
    }
  }
  writeCode(code: number, length: number): void {
    // Huffman codes are packed most-significant-bit first.
    let reversed = 0;
    for (let i = 0; i < length; i++) {
      reversed |= ((code >> (length - 1 - i)) & 1) << i;
    }
    this.writeBits(reversed, length);
  }
  finish(): Uint8Array {
    if (this.bits > 0) this.bytes.push(this.acc & 0xff);
    return Uint8Array.from(this.bytes);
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

const FIXED_LIT: Array<CanonicalCode | null> = canonicalCodes([
  ...new Array<number>(144).fill(8),
  ...new Array<number>(112).fill(9),
  ...new Array<number>(24).fill(7),
  ...new Array<number>(8).fill(8),
]);
const FIXED_DIST: Array<CanonicalCode | null> = canonicalCodes(new Array<number>(30).fill(5));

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
  const table = new Map<number, number[]>();
  const hashAt = (pos: number): number =>
    ((bytes[pos] << 10) ^ (bytes[pos + 1] << 5) ^ bytes[pos + 2]) & (HASH_SIZE - 1);
  const insert = (pos: number): void => {
    if (pos + 2 >= bytes.length) return;
    const key = hashAt(pos);
    let list = table.get(key);
    if (!list) table.set(key, (list = []));
    list.push(pos);
    if (list.length > 64) list.shift();
  };

  let i = 0;
  while (i < bytes.length) {
    let bestLength = 0;
    let bestDistance = 0;
    if (i + 2 < bytes.length) {
      const candidates = table.get(hashAt(i));
      if (candidates) {
        for (let c = candidates.length - 1; c >= 0; c--) {
          const pos = candidates[c];
          const distance = i - pos;
          if (distance > 32768) continue;
          const maxMatch = Math.min(258, bytes.length - i);
          let len = 0;
          while (len < maxMatch && bytes[pos + len] === bytes[i + len]) len++;
          if (len > bestLength) {
            bestLength = len;
            bestDistance = distance;
            if (len >= 258) break;
          }
        }
      }
    }
    if (bestLength >= 3) {
      const { symbol, extra, extraBits } = lengthSymbol(bestLength);
      const litCode = FIXED_LIT[symbol] as CanonicalCode;
      writer.writeCode(litCode.code, litCode.length);
      if (extraBits) writer.writeBits(extra, extraBits);
      const d = distSymbol(bestDistance);
      const distCode = FIXED_DIST[d.symbol] as CanonicalCode;
      writer.writeCode(distCode.code, distCode.length);
      if (d.extraBits) writer.writeBits(d.extra, d.extraBits);
      for (let k = 0; k < bestLength; k++) insert(i + k);
      i += bestLength;
    } else {
      const code = FIXED_LIT[bytes[i]] as CanonicalCode;
      writer.writeCode(code.code, code.length);
      insert(i);
      i++;
    }
  }
  const endCode = FIXED_LIT[256] as CanonicalCode;
  writer.writeCode(endCode.code, endCode.length);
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

  for (const part of parts) {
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
export function zipRead(input: BytesInput, options: ZipReadOptions = {}): ZipReadResult {
  const bytes = toBytes(input);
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

  if (options.maxEntries != null && totalEntries > options.maxEntries) {
    throw new Error(
      `ZIP entry count ${totalEntries} exceeds limit ${options.maxEntries}`
    );
  }

  const files = new Map<string, Uint8Array>();
  const names: string[] = [];
  let totalUncompressed = 0;
  let p = centralOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (readU32(bytes, p) !== 0x02014b50) {
      throw new Error("Corrupt ZIP central directory");
    }
    const method = readU16(bytes, p + 10);
    const expectedCrc = readU32(bytes, p + 16);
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

    const declared = sizes.uncompressed;
    if (
      options.maxUncompressedBytes != null &&
      totalUncompressed + declared > options.maxUncompressedBytes
    ) {
      throw new Error(
        `ZIP uncompressed size exceeds limit of ${options.maxUncompressedBytes} bytes`
      );
    }

    const local = sizes.localOffset;
    if (readU32(bytes, local) !== 0x04034b50) {
      throw new Error(`Corrupt ZIP local header for "${name}"`);
    }
    const localNameLen = readU16(bytes, local + 26);
    const localExtraLen = readU16(bytes, local + 28);
    const dataStart = local + 30 + localNameLen + localExtraLen;
    const compressedData = bytes.subarray(dataStart, dataStart + sizes.compressed);

    let data: Uint8Array;
    if (method === 0) {
      if (
        options.maxUncompressedBytes != null &&
        totalUncompressed + compressedData.length > options.maxUncompressedBytes
      ) {
        throw new Error(
          `ZIP uncompressed size exceeds limit of ${options.maxUncompressedBytes} bytes`
        );
      }
      data = compressedData.slice();
    } else if (method === 8) {
      // Cap decompression at the declared size when it is known, so a
      // forged header cannot expand without bound in memory.
      const remaining =
        options.maxUncompressedBytes != null
          ? options.maxUncompressedBytes - totalUncompressed
          : Number.POSITIVE_INFINITY;
      const cap =
        declared !== 0xffffffff && Number.isFinite(declared)
          ? Math.min(declared, remaining)
          : remaining;
      data = inflate(compressedData, { maxBytes: cap });
    } else {
      throw new Error(`Unsupported ZIP compression method ${method} for "${name}"`);
    }
    totalUncompressed += data.length;
    if (expectedCrc !== 0 && crc32(data) !== expectedCrc) {
      throw new Error(`CRC mismatch in ZIP entry "${name}"`);
    }
    files.set(name, data);
    names.push(name);
    p += 46 + nameLen + extraLen + commentLen;
  }
  return { files, names };
}

export function zipGetText(files: Map<string, Uint8Array>, name: string): string | null {
  const data = files.get(name);
  return data ? textDecoder.decode(data) : null;
}

