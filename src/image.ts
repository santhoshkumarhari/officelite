/**
 * Image tools with zero dependencies.
 *
 * PNG: pure-JS decode (gray/RGB/palette/gray-alpha/RGBA, 1-16 bit) and
 * encode (RGBA, per-row filter selection, DEFLATE-compressed IDAT).
 * SVG: generate shapes/tables and parse metadata/text.
 * JPEG: sequential and progressive Huffman files decode in pure JS
 * (grayscale/YCbCr/CMYK, restart markers); arithmetic-coded files throw
 * in Node and decode via browser Canvas where available. JPEG encoding
 * (baseline, standard Huffman tables) is pure JS everywhere.
 * GIF/BMP decode pure JS (uncompressed BMP); WebP needs browser Canvas.
 *
 * convertImage/compressImage tie it together, e.g. Blob -> PNG bytes.
 */
import { crc32, inflate, zlibCompress, toBytes, type BytesInput } from "./zip.js";
import { escapeXml, escapeAttr, parseXml, findAll, textContent } from "./xml.js";
import { isPlainObject, toBytesAsync } from "./utils.js";

export interface ImageDataLike {
  width: number;
  height: number;
  /** RGBA pixels, row-major, length = width*height*4. */
  data: Uint8Array;
}

export interface PngDecodeResult extends ImageDataLike {
  bitDepth: number;
  colorType: number;
}

export interface PngEncodeOptions {
  /** Per-row filter strategy: "auto" (default, heuristic) or 0-4. */
  filter?: "auto" | 0 | 1 | 2 | 3 | 4;
  [key: string]: unknown;
}

export interface SvgShape {
  type: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  cx?: number;
  cy?: number;
  r?: number;
  rx?: number;
  ry?: number;
  text?: string;
  fontSize?: number;
  fontFamily?: string;
  fill?: string;
  stroke?: string;
  strokeWidth?: number;
  opacity?: number;
  anchor?: string;
  d?: string;
  points?: string;
  [key: string]: unknown;
}

export interface SvgInfo {
  width?: number;
  height?: number;
  viewBox?: string;
  title?: string;
  texts: string[];
  shapes: number;
}

export interface ImageInfo {
  format: string;
  mime: string;
  width?: number;
  height?: number;
}

export interface ConvertImageOptions {
  to?: "png" | "jpg" | "jpeg" | "svg";
  quality?: number;
  maxWidth?: number;
  maxHeight?: number;
  [key: string]: unknown;
}

const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

function readU32BE(bytes: Uint8Array, offset: number): number {
  return (
    (bytes[offset] * 0x1000000 +
      (bytes[offset + 1] << 16) +
      (bytes[offset + 2] << 8) +
      bytes[offset + 3]) >>>
    0
  );
}

/** Pixel ceiling for decoders (~400 MB RGBA), guarding tiny headers that claim huge dimensions. */
const MAX_IMAGE_PIXELS = 100_000_000;

function assertSaneImageDims(width: number, height: number, what: string): void {
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    throw new Error(`${what}: invalid dimensions`);
  }
  if (width * height > MAX_IMAGE_PIXELS) {
    throw new Error(`${what}: image too large (${width}x${height} exceeds ${MAX_IMAGE_PIXELS} pixels)`);
  }
}

function writeU32BE(out: Uint8Array, offset: number, value: number): void {
  out[offset] = (value >>> 24) & 0xff;
  out[offset + 1] = (value >>> 16) & 0xff;
  out[offset + 2] = (value >>> 8) & 0xff;
  out[offset + 3] = value & 0xff;
}

export function sniffImageFormat(bytes: Uint8Array): string | null {
  if (
    bytes.length >= 8 &&
    PNG_SIGNATURE.every((b, i) => bytes[i] === b)
  ) {
    return "png";
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return "jpg";
  }
  if (bytes.length >= 6 && bytes.toString !== undefined) {
    const gif = String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3], bytes[4], bytes[5]);
    if (gif === "GIF87a" || gif === "GIF89a") return "gif";
  }
  if (
    bytes.length >= 12 &&
    String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) === "RIFF" &&
    String.fromCharCode(bytes[8], bytes[9], bytes[10], bytes[11]) === "WEBP"
  ) {
    return "webp";
  }
  if (bytes.length >= 2 && bytes[0] === 0x42 && bytes[1] === 0x4d) return "bmp";
  const head = new TextDecoder().decode(bytes.subarray(0, Math.min(512, bytes.length)));
  if (/^\s*(<\?xml[^>]*>\s*)?<svg[\s>]/i.test(head) || /<svg[\s>]/.test(head.slice(0, 512))) {
    return "svg";
  }
  return null;
}

/** Dimensions/format without decoding pixels. */
export function imageInfo(input: BytesInput): ImageInfo {
  const bytes = toBytes(input);
  const format = sniffImageFormat(bytes);
  const mimeByFormat: Record<string, string> = {
    png: "image/png",
    jpg: "image/jpeg",
    gif: "image/gif",
    webp: "image/webp",
    bmp: "image/bmp",
    svg: "image/svg+xml",
  };
  if (!format) return { format: "unknown", mime: "application/octet-stream" };
  const info: ImageInfo = { format, mime: mimeByFormat[format] || "application/octet-stream" };
  try {
    if (format === "png" && bytes.length >= 24) {
      info.width = readU32BE(bytes, 16);
      info.height = readU32BE(bytes, 20);
    } else if (format === "gif" && bytes.length >= 10) {
      info.width = bytes[6] | (bytes[7] << 8);
      info.height = bytes[8] | (bytes[9] << 8);
    } else if (format === "bmp" && bytes.length >= 26) {
      info.width = bytes[18] | (bytes[19] << 8) | (bytes[20] << 16) | (bytes[21] << 24);
      info.height = Math.abs(
        bytes[22] | (bytes[23] << 8) | (bytes[24] << 16) | (bytes[25] << 24)
      );
    } else if (format === "jpg") {
      let pos = 2;
      while (pos + 9 < bytes.length) {
        if (bytes[pos] !== 0xff) break;
        const marker = bytes[pos + 1];
        if (marker >= 0xc0 && marker <= 0xc3) {
          info.height = (bytes[pos + 5] << 8) | bytes[pos + 6];
          info.width = (bytes[pos + 7] << 8) | bytes[pos + 8];
          break;
        }
        const len = (bytes[pos + 2] << 8) | bytes[pos + 3];
        if (len < 2) break;
        pos += 2 + len;
      }
    } else if (format === "svg") {
      const svg = parseSvg(bytes);
      info.width = svg.width;
      info.height = svg.height;
      if (info.width == null && svg.viewBox) {
        const parts = svg.viewBox.trim().split(/[\s,]+/).map(Number);
        if (parts.length === 4) {
          info.width = parts[2];
          info.height = parts[3];
        }
      }
    }
  } catch {
    // Dimension sniffing is best-effort.
  }
  return info;
}

/* ------------------------------------------------------------------ */
/* PNG decoding                                                        */
/* ------------------------------------------------------------------ */

const CHANNELS_BY_COLOR_TYPE: Record<number, number> = {
  0: 1,
  2: 3,
  3: 1,
  4: 2,
  6: 4,
};

function paeth(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

/** Decode a PNG to RGBA pixels (including Adam7-interlaced files). */
export function decodePng(input: BytesInput): PngDecodeResult {
  const bytes = toBytes(input);
  if (
    bytes.length < 8 ||
    !PNG_SIGNATURE.every((b: number, i: number) => bytes[i] === b)
  ) {
    throw new Error("png.decode: not a PNG file (bad signature)");
  }
  let width = 0;
  let height = 0;
  let bitDepth = 8;
  let colorType = 6;
  let interlace = 0;
  let palette: Uint8Array | null = null;
  let transparency: Uint8Array | null = null;
  const idatParts: Uint8Array[] = [];
  let pos = 8;
  let sawIend = false;
  while (pos + 8 <= bytes.length) {
    const length = readU32BE(bytes, pos);
    const type = String.fromCharCode(bytes[pos + 4], bytes[pos + 5], bytes[pos + 6], bytes[pos + 7]);
    const dataStart = pos + 8;
    const dataEnd = dataStart + length;
    if (dataEnd + 4 > bytes.length) throw new Error(`png.decode: truncated ${type} chunk`);
    const chunkData = bytes.subarray(dataStart, dataEnd);
    const expectedCrc = readU32BE(bytes, dataEnd);
    const crcInput = new Uint8Array(4 + length);
    crcInput.set(bytes.subarray(pos + 4, pos + 8), 0);
    crcInput.set(chunkData, 4);
    if (type === "IHDR") {
      if (crc32(crcInput) !== expectedCrc) throw new Error("png.decode: IHDR CRC mismatch");
      width = readU32BE(chunkData, 0);
      height = readU32BE(chunkData, 4);
      bitDepth = chunkData[8];
      colorType = chunkData[9];
      interlace = chunkData[12];
    } else if (type === "PLTE") {
      palette = chunkData.slice();
    } else if (type === "tRNS") {
      transparency = chunkData.slice();
    } else if (type === "IDAT") {
      idatParts.push(chunkData.slice());
    } else if (type === "IEND") {
      if (crc32(crcInput) !== expectedCrc) throw new Error("png.decode: IEND CRC mismatch");
      sawIend = true;
      break;
    }
    pos = dataEnd + 4;
  }
  if (!sawIend) throw new Error("png.decode: missing IEND chunk");
  assertSaneImageDims(width, height, "png.decode");
  const channels = CHANNELS_BY_COLOR_TYPE[colorType];
  if (channels == null) throw new Error(`png.decode: unsupported color type ${colorType}`);
  if (colorType === 3 && !palette) throw new Error("png.decode: palette image missing PLTE chunk");

  if (interlace > 1) throw new Error(`png.decode: invalid interlace method ${interlace}`);
  const bitsPerPixel = channels * bitDepth;
  const rowBytes = Math.ceil((width * bitsPerPixel) / 8);
  // Adam7 passes: [xStart, yStart, xStep, yStep]. Non-interlaced is one pass.
  const passes: Array<[number, number, number, number]> =
    interlace === 1
      ? [
          [0, 0, 8, 8],
          [4, 0, 8, 8],
          [0, 4, 4, 8],
          [2, 0, 4, 4],
          [0, 2, 2, 4],
          [1, 0, 2, 2],
          [0, 1, 1, 2],
        ]
      : [[0, 0, 1, 1]];
  const passDims = passes.map(([xStart, yStart, xStep, yStep]) => ({
    xStart,
    yStart,
    xStep,
    yStep,
    w: width > xStart ? Math.ceil((width - xStart) / xStep) : 0,
    h: height > yStart ? Math.ceil((height - yStart) / yStep) : 0,
  }));
  const expectedRaw = passDims.reduce(
    (sum, p) => sum + (p.w > 0 && p.h > 0 ? p.h * (Math.ceil((p.w * bitsPerPixel) / 8) + 1) : 0),
    0
  );
  const compressed = concatAll(idatParts);
  // PNG IDAT uses the zlib wrapper (2-byte header + DEFLATE + Adler-32).
  const raw = inflate(compressed.subarray(2), { maxBytes: expectedRaw });
  if (raw.length < expectedRaw) throw new Error("png.decode: truncated image data");

  // Unfilter each pass, then scatter its pixels into the full-size buffer.
  const bytesPerPixel = Math.max(1, Math.ceil(bitsPerPixel / 8));
  const unfiltered = new Uint8Array(height * rowBytes);
  let src = 0;
  for (const pass of passDims) {
    if (pass.w === 0 || pass.h === 0) continue;
    const passRowBytes = Math.ceil((pass.w * bitsPerPixel) / 8);
    const passBuf = new Uint8Array(pass.h * passRowBytes);
    for (let y = 0; y < pass.h; y++) {
      const filterType = raw[src];
      const rowStart = src + 1;
      const outStart = y * passRowBytes;
      const priorStart = (y - 1) * passRowBytes;
      for (let x = 0; x < passRowBytes; x++) {
        const rawByte = raw[rowStart + x];
        const left = x >= bytesPerPixel ? passBuf[outStart + x - bytesPerPixel] : 0;
        const up = y > 0 ? passBuf[priorStart + x] : 0;
        const upLeft = y > 0 && x >= bytesPerPixel ? passBuf[priorStart + x - bytesPerPixel] : 0;
        let value: number;
        switch (filterType) {
          case 0:
            value = rawByte;
            break;
          case 1:
            value = rawByte + left;
            break;
          case 2:
            value = rawByte + up;
            break;
          case 3:
            value = rawByte + Math.floor((left + up) / 2);
            break;
          case 4:
            value = rawByte + paeth(left, up, upLeft);
            break;
          default:
            throw new Error(`png.decode: unknown filter type ${filterType}`);
        }
        passBuf[outStart + x] = value & 0xff;
      }
      src += passRowBytes + 1;
    }
    // Scatter pass pixels into the full image.
    const pixelBytes = channels * (bitDepth / 8);
    for (let py = 0; py < pass.h; py++) {
      const fullY = pass.yStart + py * pass.yStep;
      const passRowStart = py * passRowBytes;
      const fullRowStart = fullY * rowBytes;
      for (let px = 0; px < pass.w; px++) {
        const fullX = pass.xStart + px * pass.xStep;
        if (bitDepth >= 8) {
          const from = passRowStart + px * pixelBytes;
          const to = fullRowStart + fullX * pixelBytes;
          for (let b = 0; b < pixelBytes; b++) unfiltered[to + b] = passBuf[from + b];
        } else {
          const bitPos = px * bitDepth;
          const byte = passBuf[passRowStart + Math.floor(bitPos / 8)];
          const shift = 8 - bitDepth - (bitPos % 8);
          const mask = (1 << bitDepth) - 1;
          const v = (byte >> shift) & mask;
          const fullBitPos = fullX * bitDepth;
          const fullByteIdx = fullRowStart + Math.floor(fullBitPos / 8);
          const fullShift = 8 - bitDepth - (fullBitPos % 8);
          unfiltered[fullByteIdx] =
            (unfiltered[fullByteIdx] & ~(mask << fullShift)) | (v << fullShift);
        }
      }
    }
  }

  // Expand to RGBA.
  const rgba = new Uint8Array(width * height * 4);
  const sample = (rowStart: number, pixelIndex: number, channel: number): number => {
    if (bitDepth === 8) {
      return unfiltered[rowStart + pixelIndex * channels + channel];
    }
    if (bitDepth === 16) {
      // Take the high byte (down-convert 16-bit to 8-bit).
      return unfiltered[rowStart + (pixelIndex * channels + channel) * 2];
    }
    // Sub-byte depths (1/2/4): only gray (type 0) and palette (type 3).
    const bitPos = pixelIndex * bitDepth;
    const byte = unfiltered[rowStart + Math.floor(bitPos / 8)];
    const shift = 8 - bitDepth - (bitPos % 8);
    const mask = (1 << bitDepth) - 1;
    const v = (byte >> shift) & mask;
    if (colorType === 3) return v; // palette index (channel unused)
    return Math.round((v * 255) / mask);
  };
  for (let y = 0; y < height; y++) {
    const rowStart = y * rowBytes;
    for (let x = 0; x < width; x++) {
      const outIdx = (y * width + x) * 4;
      if (colorType === 0) {
        const g = sample(rowStart, x, 0);
        rgba[outIdx] = g;
        rgba[outIdx + 1] = g;
        rgba[outIdx + 2] = g;
        rgba[outIdx + 3] = 255;
      } else if (colorType === 2) {
        rgba[outIdx] = sample(rowStart, x, 0);
        rgba[outIdx + 1] = sample(rowStart, x, 1);
        rgba[outIdx + 2] = sample(rowStart, x, 2);
        rgba[outIdx + 3] = 255;
      } else if (colorType === 3) {
        const idx = sample(rowStart, x, 0);
        const pal = palette as Uint8Array;
        const pIdx = idx * 3;
        rgba[outIdx] = pal[pIdx] ?? 0;
        rgba[outIdx + 1] = pal[pIdx + 1] ?? 0;
        rgba[outIdx + 2] = pal[pIdx + 2] ?? 0;
        rgba[outIdx + 3] = transparency?.[idx] ?? 255;
      } else if (colorType === 4) {
        const g = sample(rowStart, x, 0);
        rgba[outIdx] = g;
        rgba[outIdx + 1] = g;
        rgba[outIdx + 2] = g;
        rgba[outIdx + 3] = sample(rowStart, x, 1);
      } else {
        rgba[outIdx] = sample(rowStart, x, 0);
        rgba[outIdx + 1] = sample(rowStart, x, 1);
        rgba[outIdx + 2] = sample(rowStart, x, 2);
        rgba[outIdx + 3] = sample(rowStart, x, 3);
      }
    }
  }
  return { width, height, data: rgba, bitDepth, colorType };
}

function concatAll(parts: Uint8Array[]): Uint8Array {
  const total = parts.reduce((sum: number, p: Uint8Array) => sum + p.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const p of parts) {
    out.set(p, offset);
    offset += p.length;
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* PNG encoding                                                        */
/* ------------------------------------------------------------------ */

function filterRow(
  filterType: number,
  row: Uint8Array,
  priorRow: Uint8Array | null,
  out: Uint8Array,
  outStart: number
): void {
  const bpp = 4;
  for (let x = 0; x < row.length; x++) {
    const rawByte = row[x];
    const left = x >= bpp ? row[x - bpp] : 0;
    const up = priorRow ? priorRow[x] : 0;
    const upLeft = priorRow && x >= bpp ? priorRow[x - bpp] : 0;
    let predictor = 0;
    if (filterType === 1) predictor = left;
    else if (filterType === 2) predictor = up;
    else if (filterType === 3) predictor = Math.floor((left + up) / 2);
    else if (filterType === 4) predictor = paeth(left, up, upLeft);
    out[outStart + x] = (rawByte - predictor) & 0xff;
  }
}

/** Filter a row and score it in one pass; stops early once the score
 *  exceeds bestScore (the row is then known to lose). */
function filterRowScored(
  filterType: number,
  row: Uint8Array,
  priorRow: Uint8Array | null,
  out: Uint8Array,
  bestScore: number
): number {
  let score = 0;
  if (filterType === 0) {
    for (let x = 0; x < row.length; x++) {
      const b = row[x];
      out[x] = b;
      score += b < 128 ? b : 256 - b;
      if (score > bestScore) return score;
    }
  } else if (filterType === 1) {
    for (let x = 0; x < row.length; x++) {
      const left = x >= 4 ? row[x - 4] : 0;
      const b = (row[x] - left) & 0xff;
      out[x] = b;
      score += b < 128 ? b : 256 - b;
      if (score > bestScore) return score;
    }
  } else if (filterType === 2) {
    for (let x = 0; x < row.length; x++) {
      const up = priorRow ? priorRow[x] : 0;
      const b = (row[x] - up) & 0xff;
      out[x] = b;
      score += b < 128 ? b : 256 - b;
      if (score > bestScore) return score;
    }
  } else if (filterType === 3) {
    for (let x = 0; x < row.length; x++) {
      const left = x >= 4 ? row[x - 4] : 0;
      const up = priorRow ? priorRow[x] : 0;
      const b = (row[x] - Math.floor((left + up) / 2)) & 0xff;
      out[x] = b;
      score += b < 128 ? b : 256 - b;
      if (score > bestScore) return score;
    }
  } else {
    for (let x = 0; x < row.length; x++) {
      const left = x >= 4 ? row[x - 4] : 0;
      const up = priorRow ? priorRow[x] : 0;
      const upLeft = priorRow && x >= 4 ? priorRow[x - 4] : 0;
      const p = left + up - upLeft;
      const pa = Math.abs(p - left);
      const pb = Math.abs(p - up);
      const pc = Math.abs(p - upLeft);
      const predictor = pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft;
      const b = (row[x] - predictor) & 0xff;
      out[x] = b;
      score += b < 128 ? b : 256 - b;
      if (score > bestScore) return score;
    }
  }
  return score;
}

function pngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  writeU32BE(out, 0, data.length);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  writeU32BE(out, 8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}

/** Encode RGBA pixels as a PNG (DEFLATE-compressed IDAT). */
export function encodePng(image: ImageDataLike, options: PngEncodeOptions = {}): Uint8Array {
  const { width, height, data } = image;
  if (!Number.isInteger(width) || !Number.isInteger(height) || width <= 0 || height <= 0) {
    throw new Error("png.encode: width and height must be positive integers");
  }
  if (data.length !== width * height * 4) {
    throw new Error(
      `png.encode: expected ${width * height * 4} RGBA bytes, got ${data.length}`
    );
  }
  const rowBytes = width * 4;
  const filtered = new Uint8Array(height * (rowBytes + 1));
  const candidate = new Uint8Array(rowBytes);
  const best = new Uint8Array(rowBytes);
  for (let y = 0; y < height; y++) {
    const rowStart = y * rowBytes;
    const row = data.subarray(rowStart, rowStart + rowBytes);
    const prior = y > 0 ? data.subarray((y - 1) * rowBytes, y * rowBytes) : null;
    const outStart = y * (rowBytes + 1);
    if (options.filter === "auto" || options.filter == null) {
      let bestScore = Number.POSITIVE_INFINITY;
      let chosen = 0;
      for (let f = 0; f <= 4; f++) {
        const score = filterRowScored(f, row, prior, candidate, bestScore);
        if (score < bestScore) {
          bestScore = score;
          chosen = f;
          best.set(candidate);
        }
      }
      filtered[outStart] = chosen;
      filtered.set(best, outStart + 1);
    } else {
      filtered[outStart] = options.filter;
      filterRow(options.filter, row, prior, filtered, outStart + 1);
    }
  }
  const compressed = zlibCompress(filtered);
  const ihdr = new Uint8Array(13);
  writeU32BE(ihdr, 0, width);
  writeU32BE(ihdr, 4, height);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // color type RGBA
  return concatAll([
    new Uint8Array(PNG_SIGNATURE),
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", compressed),
    pngChunk("IEND", new Uint8Array(0)),
  ]);
}
/* ------------------------------------------------------------------ */
/* GIF decoding (first frame, pure JS incl. LZW)                       */
/* ------------------------------------------------------------------ */

function gifLzwDecode(data: Uint8Array, minCodeSize: number, expected: number): number[] {
  const clearCode = 1 << minCodeSize;
  const eoiCode = clearCode + 1;
  let dict: number[][] = [];
  let codeSize = minCodeSize + 1;
  const reset = (): void => {
    dict = [];
    for (let i = 0; i < clearCode; i++) dict.push([i]);
    dict.push([], []); // clear + EOI slots
    codeSize = minCodeSize + 1;
  };
  reset();
  let bitPos = 0;
  const readCode = (): number | null => {
    if (bitPos + codeSize > data.length * 8) return null;
    let value = 0;
    for (let i = 0; i < codeSize; i++) {
      const byte = data[Math.floor(bitPos / 8)];
      value |= ((byte >> (bitPos % 8)) & 1) << i;
      bitPos++;
    }
    return value;
  };
  const out: number[] = [];
  let prev: number[] | null = null;
  for (;;) {
    const code = readCode();
    if (code == null) break;
    if (code === clearCode) {
      reset();
      prev = null;
      continue;
    }
    if (code === eoiCode) break;
    let entry: number[];
    if (code < dict.length && dict[code].length > 0) {
      entry = dict[code];
    } else if (prev) {
      entry = [...prev, prev[0]];
    } else {
      throw new Error("gif.decode: corrupt LZW stream");
    }
    out.push(...entry);
    if (prev) {
      dict.push([...prev, entry[0]]);
      if (dict.length === 1 << codeSize && codeSize < 12) codeSize++;
    }
    prev = entry;
    if (out.length >= expected) break;
  }
  return out;
}

/** Decode the first frame of a GIF87a/GIF89a to RGBA pixels. */
export function decodeGif(input: BytesInput): ImageDataLike {
  const bytes = toBytes(input);
  const header = bytes.length >= 6 ? String.fromCharCode(...bytes.subarray(0, 6)) : "";
  if (header !== "GIF87a" && header !== "GIF89a") {
    throw new Error("gif.decode: not a GIF file (bad header)");
  }
  if (bytes.length < 13) throw new Error("gif.decode: truncated header");
  const width = bytes[6] | (bytes[7] << 8);
  const height = bytes[8] | (bytes[9] << 8);
  assertSaneImageDims(width, height, "gif.decode");
  const packed = bytes[10];
  const gctSize = packed & 0x80 ? 3 * 2 ** ((packed & 0x07) + 1) : 0;
  const globalPalette = bytes.subarray(13, 13 + gctSize);
  let pos = 13 + gctSize;
  const canvas = new Uint8Array(width * height * 4);
  let transparentIndex = -1;
  let frames = 0;

  const skipSubBlocks = (): void => {
    for (;;) {
      if (pos >= bytes.length) throw new Error("gif.decode: truncated data");
      const size = bytes[pos++];
      if (size === 0) break;
      pos += size;
    }
  };

  while (pos < bytes.length) {
    const marker = bytes[pos];
    if (marker === 0x3b) break; // trailer
    if (marker === 0x21) {
      // Extension block.
      const label = bytes[pos + 1];
      pos += 2;
      if (label === 0xf9) {
        // Graphic Control Extension: size(1) packed(1) delay(2) transIdx(1) term(1)
        const blockSize = bytes[pos];
        const gcePacked = bytes[pos + 1];
        transparentIndex = gcePacked & 1 ? bytes[pos + 3] : -1;
        pos += 1 + blockSize;
        if (bytes[pos] === 0) pos++; // terminator
      } else {
        skipSubBlocks();
      }
      continue;
    }
    if (marker !== 0x2c) throw new Error(`gif.decode: unknown block 0x${marker.toString(16)}`);
    // Image descriptor.
    const left = bytes[pos + 1] | (bytes[pos + 2] << 8);
    const top = bytes[pos + 3] | (bytes[pos + 4] << 8);
    const imgW = bytes[pos + 5] | (bytes[pos + 6] << 8);
    const imgH = bytes[pos + 7] | (bytes[pos + 8] << 8);
    const iPacked = bytes[pos + 9];
    pos += 10;
    const lctSize = iPacked & 0x80 ? 3 * 2 ** ((iPacked & 0x07) + 1) : 0;
    const palette = lctSize > 0 ? bytes.subarray(pos, pos + lctSize) : globalPalette;
    pos += lctSize;
    const minCodeSize = bytes[pos++];
    const dataParts: Uint8Array[] = [];
    for (;;) {
      if (pos >= bytes.length) throw new Error("gif.decode: truncated image data");
      const size = bytes[pos++];
      if (size === 0) break;
      dataParts.push(bytes.subarray(pos, pos + size));
      pos += size;
    }
    const compressed = concatAll(dataParts);
    const indices = gifLzwDecode(compressed, minCodeSize, imgW * imgH);
    const interlaced = (iPacked & 0x40) !== 0;
    const rowOrder: number[] = [];
    if (interlaced) {
      const passes: Array<[number, number]> = [
        [0, 8],
        [4, 8],
        [2, 4],
        [1, 2],
      ];
      for (const [start, step] of passes) {
        for (let yy = start; yy < imgH; yy += step) rowOrder.push(yy);
      }
    } else {
      for (let yy = 0; yy < imgH; yy++) rowOrder.push(yy);
    }
    if (frames === 0) {
      for (let rowIdx = 0; rowIdx < rowOrder.length; rowIdx++) {
        const destY = top + rowOrder[rowIdx];
        if (destY >= height) continue;
        for (let x = 0; x < imgW; x++) {
          const destX = left + x;
          if (destX >= width) continue;
          const paletteIndex = indices[rowIdx * imgW + x] ?? 0;
          if (paletteIndex === transparentIndex) continue;
          const outIdx = (destY * width + destX) * 4;
          const pIdx = paletteIndex * 3;
          canvas[outIdx] = palette[pIdx] ?? 0;
          canvas[outIdx + 1] = palette[pIdx + 1] ?? 0;
          canvas[outIdx + 2] = palette[pIdx + 2] ?? 0;
          canvas[outIdx + 3] = 255;
        }
      }
    }
    frames++;
    transparentIndex = -1;
    if (frames >= 1) break; // first frame only
  }
  if (frames === 0) throw new Error("gif.decode: no image frame found");
  return { width, height, data: canvas };
}

/* ------------------------------------------------------------------ */
/* SVG                                                                 */
/* ------------------------------------------------------------------ */

function shapeSvg(shape: SvgShape): string {
  const common: Record<string, string | number | undefined> = {};
  if (shape.fill != null) common.fill = shape.fill;
  if (shape.stroke != null) common.stroke = shape.stroke;
  if (shape.strokeWidth != null) common["stroke-width"] = shape.strokeWidth;
  if (shape.opacity != null) common.opacity = shape.opacity;
  const attrs = (extra: Record<string, string | number | undefined>): string => {
    const merged = { ...common, ...extra };
    return Object.entries(merged)
      .filter(([, v]) => v != null)
      .map(([k, v]) => ` ${k}="${escapeAttr(v)}"`)
      .join("");
  };
  switch (shape.type) {
    case "rect":
      return `<rect${attrs({ x: shape.x ?? 0, y: shape.y ?? 0, width: shape.w ?? 0, height: shape.h ?? 0, rx: shape.rx })} />`;
    case "circle":
      return `<circle${attrs({ cx: shape.cx ?? shape.x ?? 0, cy: shape.cy ?? shape.y ?? 0, r: shape.r ?? 0 })} />`;
    case "ellipse":
      return `<ellipse${attrs({ cx: shape.cx ?? shape.x ?? 0, cy: shape.cy ?? shape.y ?? 0, rx: shape.rx ?? shape.r ?? 0, ry: shape.ry ?? shape.r ?? 0 })} />`;
    case "line":
      return `<line${attrs({ x1: shape.x ?? 0, y1: shape.y ?? 0, x2: shape.w ?? 0, y2: shape.h ?? 0 })} />`;
    case "path":
      return `<path${attrs({ d: shape.d || "" })} />`;
    case "polyline":
    case "polygon":
      return `<${shape.type}${attrs({ points: shape.points || "" })} />`;
    case "text":
      return `<text${attrs({
        x: shape.x ?? 0,
        y: shape.y ?? 0,
        "font-size": shape.fontSize ?? 14,
        "font-family": shape.fontFamily || "sans-serif",
        "text-anchor": shape.anchor || "start",
      })}>${escapeXml(shape.text || "")}</text>`;
    default:
      return "";
  }
}

/* ------------------------------------------------------------------ */
/* JPEG decoding (sequential Huffman, pure JS)                         */
/* ------------------------------------------------------------------ */

const JPEG_ZIGZAG: readonly number[] = [
  0, 1, 8, 16, 9, 2, 3, 10,
  17, 24, 32, 25, 18, 11, 4, 5,
  12, 19, 26, 33, 40, 48, 41, 34,
  27, 20, 13, 6, 7, 14, 21, 28,
  35, 42, 49, 56, 57, 50, 43, 36,
  29, 22, 15, 23, 30, 37, 44, 51,
  58, 59, 52, 45, 38, 31, 39, 46,
  53, 60, 61, 54, 47, 55, 62, 63,
];

/** IDCT cosines scaled by 0.5 * Cu: JPEG_IDCT_COS[u*8+x]. */
const JPEG_IDCT_COS: readonly number[] = (() => {
  const table: number[] = [];
  for (let u = 0; u < 8; u++) {
    for (let x = 0; x < 8; x++) {
      table.push(0.5 * (u === 0 ? Math.SQRT1_2 : 1) * Math.cos(((2 * x + 1) * u * Math.PI) / 16));
    }
  }
  return table;
})();

interface JpegHuffTable {
  /** Keyed by code*17+len. */
  map: Map<number, number>;
}

function buildJpegHuff(counts: Uint8Array, symbols: Uint8Array): JpegHuffTable {
  const map = new Map<number, number>();
  let code = 0;
  let idx = 0;
  for (let len = 1; len <= 16; len++) {
    for (let i = 0; i < counts[len - 1]; i++) {
      if (idx >= symbols.length) throw new Error("jpeg.decode: corrupt Huffman table");
      map.set(code * 17 + len, symbols[idx++]);
      code++;
    }
    code <<= 1;
  }
  return { map };
}

class JpegBitReader {
  private pos = 0;
  private acc = 0;
  private cnt = 0;
  private restartIdx = 0;

  constructor(
    private data: Uint8Array,
    private restarts: number[]
  ) {}

  getBit(): number {
    if (this.cnt === 0) {
      if (this.pos >= this.data.length) throw new Error("jpeg.decode: corrupt entropy data (truncated scan)");
      this.acc = this.data[this.pos++];
      this.cnt = 8;
    }
    this.cnt--;
    return (this.acc >> this.cnt) & 1;
  }

  getBits(n: number): number {
    let v = 0;
    for (let i = 0; i < n; i++) v = (v << 1) | this.getBit();
    return v;
  }

  /** Jump to the next restart marker position in the cleaned stream. */
  restart(): void {
    if (this.restartIdx < this.restarts.length) {
      this.pos = this.restarts[this.restartIdx++];
    }
    this.acc = 0;
    this.cnt = 0;
  }
}

function jpegHuffDecode(reader: JpegBitReader, table: JpegHuffTable): number {
  let code = 0;
  for (let len = 1; len <= 16; len++) {
    code = (code << 1) | reader.getBit();
    const hit = table.map.get(code * 17 + len);
    if (hit !== undefined) return hit;
  }
  throw new Error("jpeg.decode: corrupt entropy data (bad Huffman code)");
}

function jpegReceiveExtend(reader: JpegBitReader, size: number): number {
  if (size === 0) return 0;
  const v = reader.getBits(size);
  return v < 2 ** (size - 1) ? v - (2 ** size - 1) : v;
}

/** Dequantised-block IDCT written into a component plane at (ox, oy). */
function jpegIdctToPlane(
  coef: Float64Array,
  plane: Uint8Array,
  planeW: number,
  planeH: number,
  ox: number,
  oy: number
): void {
  const tmp = new Float64Array(64);
  // Rows: for each row y, transform over u (frequency across x).
  for (let y = 0; y < 8; y++) {
    for (let x = 0; x < 8; x++) {
      let s = 0;
      for (let u = 0; u < 8; u++) s += coef[y * 8 + u] * JPEG_IDCT_COS[u * 8 + x];
      tmp[y * 8 + x] = s;
    }
  }
  // Columns over v, with level shift +128 and clamping.
  for (let x = 0; x < 8; x++) {
    const px = ox + x;
    if (px >= planeW) continue;
    for (let y = 0; y < 8; y++) {
      const py = oy + y;
      if (py >= planeH) continue;
      let s = 0;
      for (let v = 0; v < 8; v++) s += tmp[v * 8 + x] * JPEG_IDCT_COS[v * 8 + y];
      const val = Math.round(s + 128);
      plane[py * planeW + px] = val < 0 ? 0 : val > 255 ? 255 : val;
    }
  }
}

interface JpegComponent {
  id: number;
  h: number;
  v: number;
  tq: number;
  cw: number;
  ch: number;
  plane: Uint8Array;
  dcPred: number;
  /** Progressive scans accumulate quantised coefficients here (raster block order). */
  coefBlocks?: Int32Array;
}

/**
 * Decode a Huffman JPEG to RGBA: sequential (baseline/extended) and
 * progressive (spectral selection + successive approximation).
 * Arithmetic-coded files throw a clear error (in browsers,
 * image.decode falls back to Canvas for those).
 */
export function decodeJpeg(input: BytesInput): ImageDataLike {
  const bytes = toBytes(input);
  function fail(msg: string): never {
    throw new Error(`jpeg.decode: ${msg}`);
  }
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) {
    fail("not a JPEG file (missing SOI)");
  }
  const u16 = (o: number): number => (bytes[o] << 8) | bytes[o + 1];

  const qtables: Array<Float64Array | undefined> = [];
  const dcTables: Array<JpegHuffTable | undefined> = [];
  const acTables: Array<JpegHuffTable | undefined> = [];
  let adobeTransform: number | undefined;
  let restartInterval = 0;

  let width = 0;
  let height = 0;
  let components: JpegComponent[] = [];
  let hMax = 1;
  let vMax = 1;
  let progressive = false;

  const decodeBlock = (
    reader: JpegBitReader,
    comp: JpegComponent,
    dcTable: JpegHuffTable,
    acTable: JpegHuffTable,
    ox: number,
    oy: number
  ): void => {
    const qt = qtables[comp.tq];
    if (!qt) fail(`missing quantisation table ${comp.tq}`);
    const coef = new Float64Array(64);
    const diff = jpegReceiveExtend(reader, jpegHuffDecode(reader, dcTable));
    comp.dcPred += diff;
    coef[0] = comp.dcPred * qt[0];
    let k = 1;
    while (k < 64) {
      const rs = jpegHuffDecode(reader, acTable);
      const run = rs >> 4;
      const size = rs & 15;
      if (size === 0) {
        if (run === 15) {
          k += 16;
          continue;
        }
        break;
      }
      k += run;
      if (k > 63) fail("AC coefficient overrun");
      const idx = JPEG_ZIGZAG[k];
      coef[idx] = jpegReceiveExtend(reader, size) * qt[idx];
      k++;
    }
    jpegIdctToPlane(coef, comp.plane, comp.cw, comp.ch, ox, oy);
  };

  /** Decode one progressive scan (DC first/refine, AC first/refine) into coefBlocks. */
  const decodeProgressiveScan = (
    reader: JpegBitReader,
    scanComps: Array<{ comp: JpegComponent; dc: JpegHuffTable; ac: JpegHuffTable }>,
    ss: number,
    se: number,
    ah: number,
    al: number
  ): void => {
    const p1 = 1 << al;
    const blocksXOf = (comp: JpegComponent): number => Math.ceil(comp.cw / 8);
    const coefAt = (comp: JpegComponent, blockIdx: number): Int32Array => {
      if (!comp.coefBlocks) fail("internal: progressive coefficients not allocated");
      return comp.coefBlocks.subarray(blockIdx * 64, blockIdx * 64 + 64);
    };
    let units = 0;
    const maybeRestart = (totalUnits: number): boolean => {
      units++;
      if (restartInterval > 0 && units % restartInterval === 0 && units < totalUnits) {
        reader.restart();
        for (const c of components) c.dcPred = 0;
        return true;
      }
      return false;
    };

    if (ss === 0) {
      if (se !== 0) fail("DC scan with Se != 0");
      const decodeDcBlock = (comp: JpegComponent, dcTable: JpegHuffTable, blockIdx: number): void => {
        const coef = coefAt(comp, blockIdx);
        if (ah === 0) {
          if (!dcTable) fail("scan references missing DC Huffman table");
          const diff = jpegReceiveExtend(reader, jpegHuffDecode(reader, dcTable));
          comp.dcPred += diff;
          coef[0] = comp.dcPred << al;
        } else if (reader.getBit()) {
          coef[0] |= p1;
        }
      };
      if (scanComps.length > 1) {
        const mcusX = Math.ceil(width / (hMax * 8));
        const mcusY = Math.ceil(height / (vMax * 8));
        const total = mcusX * mcusY;
        for (const { comp } of scanComps) comp.dcPred = 0;
        for (let my = 0; my < mcusY; my++) {
          for (let mx = 0; mx < mcusX; mx++) {
            for (const { comp, dc } of scanComps) {
              const bx = blocksXOf(comp);
              for (let vy = 0; vy < comp.v; vy++) {
                for (let hx = 0; hx < comp.h; hx++) {
                  decodeDcBlock(comp, dc, (my * comp.v + vy) * bx + (mx * comp.h + hx));
                }
              }
            }
            maybeRestart(total);
          }
        }
      } else {
        const { comp, dc } = scanComps[0];
        comp.dcPred = 0;
        const total = blocksXOf(comp) * Math.ceil(comp.ch / 8);
        for (let b = 0; b < total; b++) {
          decodeDcBlock(comp, dc, b);
          maybeRestart(total);
        }
      }
      return;
    }

    // AC scans are single-component.
    if (scanComps.length !== 1) fail("interleaved AC scan in progressive JPEG");
    const { comp, ac } = scanComps[0];
    if (!ac) fail("scan references missing AC Huffman table");
    const totalBlocks = blocksXOf(comp) * Math.ceil(comp.ch / 8);
    let eobrun = 0;
    const refineExisting = (coef: Int32Array, idx: number): void => {
      if (reader.getBit()) coef[idx] += coef[idx] >= 0 ? p1 : -p1;
    };
    for (let b = 0; b < totalBlocks; b++) {
      const coef = coefAt(comp, b);
      if (ah === 0) {
        if (eobrun === 0) {
          let k = ss;
          while (k <= se) {
            const rs = jpegHuffDecode(reader, ac);
            const r = rs >> 4;
            const s = rs & 15;
            if (s === 0) {
              if (r < 15) {
                eobrun = (1 << r) + (r ? reader.getBits(r) : 0);
                break;
              }
              k += 16;
              continue;
            }
            k += r;
            if (k > se) fail("AC coefficient overrun in progressive scan");
            coef[JPEG_ZIGZAG[k]] = jpegReceiveExtend(reader, s) << al;
            k++;
          }
        }
        if (eobrun > 0) eobrun--;
      } else if (eobrun > 0) {
        for (let k = ss; k <= se; k++) {
          const idx = JPEG_ZIGZAG[k];
          if (coef[idx] !== 0) refineExisting(coef, idx);
        }
        eobrun--;
      } else {
        let k = ss;
        while (k <= se) {
          const rs = jpegHuffDecode(reader, ac);
          const r = rs >> 4;
          const s = rs & 15;
          if (s === 0) {
            if (r < 15) {
              eobrun = (1 << r) + (r ? reader.getBits(r) : 0);
              while (k <= se) {
                const idx = JPEG_ZIGZAG[k];
                if (coef[idx] !== 0) refineExisting(coef, idx);
                k++;
              }
              eobrun--;
              break;
            }
            // ZRL: skip 16 still-zero coefficients, refining nonzeros passed.
            let count = 16;
            while (count > 0 && k <= se) {
              const idx = JPEG_ZIGZAG[k];
              if (coef[idx] !== 0) {
                refineExisting(coef, idx);
              } else {
                count--;
              }
              k++;
            }
            continue;
          }
          if (s !== 1) fail("bad symbol in refinement scan");
          const signBit = reader.getBit();
          let runZeros = r;
          for (;;) {
            if (k > se) fail("AC coefficient overrun in refinement scan");
            const idx = JPEG_ZIGZAG[k];
            if (coef[idx] !== 0) {
              refineExisting(coef, idx);
              k++;
            } else if (runZeros === 0) {
              coef[idx] = signBit ? p1 : -p1;
              k++;
              break;
            } else {
              runZeros--;
              k++;
            }
          }
        }
      }
      units++;
      if (restartInterval > 0 && units % restartInterval === 0 && units < totalBlocks) {
        reader.restart();
        eobrun = 0;
      }
    }
  };

  let pos = 2;
  let decoded: ImageDataLike | null = null;

  while (pos + 1 < bytes.length && !decoded) {
    if (bytes[pos] !== 0xff) fail(`expected marker at offset ${pos}`);
    while (pos + 1 < bytes.length && bytes[pos] === 0xff && bytes[pos + 1] === 0xff) pos++;
    const marker = bytes[pos + 1];
    if (marker === 0xd9) break;
    if (marker === 0x01 || marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7)) {
      pos += 2;
      continue;
    }
    if (pos + 3 >= bytes.length) fail("truncated segment");
    const segLen = u16(pos + 2);
    if (segLen < 2 || pos + 2 + segLen > bytes.length + 2) fail("truncated segment");
    const seg = bytes.subarray(pos + 4, pos + 2 + segLen);

    if (marker === 0xda) {
      // SOS: decode the (single) scan.
      if (components.length === 0) fail("scan before frame");
      const ns = seg[0];
      if (ns < 1 || seg.length < 1 + 2 * ns + 3) fail("bad scan header");
      const scanComps: Array<{ comp: JpegComponent; dc: JpegHuffTable; ac: JpegHuffTable }> = [];
      for (let i = 0; i < ns; i++) {
        const id = seg[1 + 2 * i];
        const tt = seg[2 + 2 * i];
        const comp = components.find((c) => c.id === id);
        if (!comp) fail(`scan references unknown component ${id}`);
        const dc = dcTables[tt >> 4];
        const ac = acTables[tt & 15];
        // Progressive scans reference only the tables they use (DC-only
        // scans may precede any AC table definition and vice versa);
        // decodeProgressiveScan checks at the point of use.
        if (!progressive && (!dc || !ac)) fail("scan references missing Huffman table");
        scanComps.push({ comp, dc: dc as JpegHuffTable, ac: ac as JpegHuffTable });
      }
      const ss = seg[1 + 2 * ns];
      const se = seg[2 + 2 * ns];
      if (!progressive && (ss !== 0 || se !== 63)) fail("only full sequential scans are supported");

      // Extract entropy data: unstuff FF00, record restart positions,
      // stop at the first real marker.
      const scanDataStart = pos + 2 + segLen;
      const cleaned: number[] = [];
      const restarts: number[] = [];
      let i = scanDataStart;
      while (i < bytes.length) {
        const b = bytes[i];
        if (b === 0xff && i + 1 < bytes.length) {
          const n = bytes[i + 1];
          if (n === 0x00) {
            cleaned.push(0xff);
            i += 2;
            continue;
          }
          if (n === 0xff) {
            i += 1;
            continue;
          }
          if (n >= 0xd0 && n <= 0xd7) {
            restarts.push(cleaned.length);
            i += 2;
            continue;
          }
          break;
        }
        cleaned.push(b);
        i++;
      }
      const reader = new JpegBitReader(new Uint8Array(cleaned), restarts);
      if (progressive) {
        decodeProgressiveScan(
          reader,
          scanComps,
          ss,
          se,
          seg[3 + 2 * ns] >> 4,
          seg[3 + 2 * ns] & 15
        );
        pos = i;
        continue;
      }
      for (const c of components) c.dcPred = 0;

      const interleaved = scanComps.length > 1;
      const mcusX = interleaved
        ? Math.ceil(width / (hMax * 8))
        : Math.ceil(scanComps[0].comp.cw / 8);
      const mcusY = interleaved
        ? Math.ceil(height / (vMax * 8))
        : Math.ceil(scanComps[0].comp.ch / 8);
      const totalMcus = mcusX * mcusY;
      let mcuCount = 0;
      for (let my = 0; my < mcusY; my++) {
        for (let mx = 0; mx < mcusX; mx++) {
          for (const { comp, dc, ac } of scanComps) {
            if (interleaved) {
              for (let vy = 0; vy < comp.v; vy++) {
                for (let hx = 0; hx < comp.h; hx++) {
                  decodeBlock(reader, comp, dc, ac, (mx * comp.h + hx) * 8, (my * comp.v + vy) * 8);
                }
              }
            } else {
              decodeBlock(reader, comp, dc, ac, mx * 8, my * 8);
            }
          }
          mcuCount++;
          if (restartInterval > 0 && mcuCount % restartInterval === 0 && mcuCount < totalMcus) {
            reader.restart();
            for (const c of components) c.dcPred = 0;
          }
        }
      }
      decoded = jpegComponentsToRgba(components, width, height, hMax, vMax, adobeTransform);
      break;
    }

    if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
      progressive = marker === 0xc2;
      if (seg.length < 6) fail("bad frame header");
      const precision = seg[0];
      if (precision !== 8) fail(`only 8-bit JPEG is supported (precision ${precision})`);
      height = (seg[1] << 8) | seg[2];
      width = (seg[3] << 8) | seg[4];
      try {
        assertSaneImageDims(width, height, "jpeg.decode");
      } catch (err) {
        fail((err as Error).message.replace(/^jpeg\.decode:\s*/, ""));
      }
      const n = seg[5];
      if (n < 1 || n > 4 || seg.length < 6 + 3 * n) fail("bad component count");
      components = [];
      hMax = 1;
      vMax = 1;
      for (let c = 0; c < n; c++) {
        const id = seg[6 + 3 * c];
        const hv = seg[7 + 3 * c];
        const h = hv >> 4;
        const v = hv & 15;
        if (h < 1 || h > 4 || v < 1 || v > 4) fail(`unsupported sampling ${h}x${v}`);
        if (h > hMax) hMax = h;
        if (v > vMax) vMax = v;
        components.push({ id, h, v, tq: seg[8 + 3 * c], cw: 0, ch: 0, plane: new Uint8Array(0), dcPred: 0 });
      }
      for (const comp of components) {
        comp.cw = Math.ceil((width * comp.h) / hMax);
        comp.ch = Math.ceil((height * comp.v) / vMax);
        comp.plane = new Uint8Array(comp.cw * comp.ch);
        if (progressive) {
          const blocksX = Math.ceil(comp.cw / 8);
          const blocksY = Math.ceil(comp.ch / 8);
          comp.coefBlocks = new Int32Array(blocksX * blocksY * 64);
        }
      }
    } else if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      fail(`unsupported JPEG frame type 0x${marker.toString(16)}`);
    } else if (marker === 0xdb) {
      let o = 0;
      while (o < seg.length) {
        const pq = seg[o] >> 4;
        const tq = seg[o] & 15;
        o++;
        const table = new Float64Array(64);
        for (let k = 0; k < 64; k++) {
          let val: number;
          if (pq === 0) {
            if (o >= seg.length) fail("truncated quantisation table");
            val = seg[o++];
          } else {
            if (o + 1 >= seg.length) fail("truncated quantisation table");
            val = (seg[o] << 8) | seg[o + 1];
            o += 2;
          }
          table[JPEG_ZIGZAG[k]] = val;
        }
        qtables[tq] = table;
      }
    } else if (marker === 0xc4) {
      let o = 0;
      while (o < seg.length) {
        const tc = seg[o] >> 4;
        const th = seg[o] & 15;
        o++;
        if (o + 16 > seg.length) fail("truncated Huffman table");
        const counts = seg.subarray(o, o + 16);
        o += 16;
        const total = counts.reduce((a, b) => a + b, 0);
        if (o + total > seg.length) fail("truncated Huffman table");
        const table = buildJpegHuff(counts, seg.subarray(o, o + total));
        o += total;
        if (tc === 0) dcTables[th] = table;
        else if (tc === 1) acTables[th] = table;
        else fail(`bad Huffman class ${tc}`);
      }
    } else if (marker === 0xdd) {
      if (seg.length < 2) fail("bad restart interval");
      restartInterval = (seg[0] << 8) | seg[1];
    } else if (marker === 0xee) {
      // APP14 Adobe: "Adobe" + version/flags + transform flag at offset 11.
      if (
        seg.length >= 12 &&
        seg[0] === 0x41 && seg[1] === 0x64 && seg[2] === 0x6f && seg[3] === 0x62 && seg[4] === 0x65
      ) {
        adobeTransform = seg[11];
      }
    }
    pos += 2 + segLen;
  }

  if (!decoded && progressive && components.length > 0) {
    const deq = new Float64Array(64);
    for (const comp of components) {
      const qt = qtables[comp.tq];
      if (!qt) fail(`missing quantisation table ${comp.tq}`);
      if (!comp.coefBlocks) fail("internal: progressive coefficients missing");
      const blocksX = Math.ceil(comp.cw / 8);
      const blocksY = Math.ceil(comp.ch / 8);
      for (let by = 0; by < blocksY; by++) {
        for (let bx = 0; bx < blocksX; bx++) {
          const base = (by * blocksX + bx) * 64;
          for (let n = 0; n < 64; n++) deq[n] = comp.coefBlocks[base + n] * qt[n];
          jpegIdctToPlane(deq, comp.plane, comp.cw, comp.ch, bx * 8, by * 8);
        }
      }
    }
    decoded = jpegComponentsToRgba(components, width, height, hMax, vMax, adobeTransform);
  }
  if (!decoded) fail("no scan data found");
  return decoded;
}

/**
 * Triangle ("fancy") 2x chroma upsampling, matching libjpeg:
 * out[2i] = (3*in[i] + in[i-1] + 2) >> 2, out[2i+1] = (3*in[i] + in[i+1] + 2) >> 2
 * with edge samples clamped. Separable; each axis only when its ratio is 2.
 */
function jpegUpsamplePlane(
  comp: JpegComponent,
  width: number,
  height: number,
  h2: boolean,
  v2: boolean
): Uint8Array {
  let src = comp.plane;
  let sw = comp.cw;
  let sh = comp.ch;
  if (h2) {
    const dst = new Uint8Array(width * sh);
    for (let y = 0; y < sh; y++) {
      const rowIn = y * sw;
      const rowOut = y * width;
      for (let x = 0; x < width; x++) {
        const i = Math.min(sw - 1, x >> 1);
        const other = x % 2 === 0 ? src[rowIn + Math.max(0, i - 1)] : src[rowIn + Math.min(sw - 1, i + 1)];
        dst[rowOut + x] = (3 * src[rowIn + i] + other + 2) >> 2;
      }
    }
    src = dst;
    sw = width;
  }
  if (v2) {
    const dst = new Uint8Array(sw * height);
    for (let x = 0; x < sw; x++) {
      for (let y = 0; y < height; y++) {
        const i = Math.min(sh - 1, y >> 1);
        const other = y % 2 === 0 ? src[Math.max(0, i - 1) * sw + x] : src[Math.min(sh - 1, i + 1) * sw + x];
        dst[y * sw + x] = (3 * src[i * sw + x] + other + 2) >> 2;
      }
    }
    src = dst;
  }
  return src;
}

function jpegComponentsToRgba(
  components: JpegComponent[],
  width: number,
  height: number,
  hMax: number,
  vMax: number,
  adobeTransform: number | undefined
): ImageDataLike {
  const out = new Uint8Array(width * height * 4);
  const idStr = components.map((c) => String.fromCharCode(c.id)).join("");
  // Pre-upsample components sampled at half rate on either axis;
  // other ratios use nearest-neighbour sampling below.
  const upsampled = new Map<JpegComponent, Uint8Array>();
  for (const comp of components) {
    const h2 = hMax === comp.h * 2;
    const v2 = vMax === comp.v * 2;
    if (h2 || v2) upsampled.set(comp, jpegUpsamplePlane(comp, width, height, h2, v2));
  }
  const sample = (comp: JpegComponent, x: number, y: number): number => {
    const up = upsampled.get(comp);
    if (up) return up[y * width + x];
    const sx = Math.min(comp.cw - 1, Math.floor((x * comp.h) / hMax));
    const sy = Math.min(comp.ch - 1, Math.floor((y * comp.v) / vMax));
    return comp.plane[sy * comp.cw + sx];
  };
  const clamp255 = (v: number): number => (v < 0 ? 0 : v > 255 ? 255 : Math.round(v));
  const ycbcr = (compY: JpegComponent, compB: JpegComponent, compR: JpegComponent, x: number, y: number) => {
    const Y = sample(compY, x, y);
    const Cb = sample(compB, x, y) - 128;
    const Cr = sample(compR, x, y) - 128;
    return [
      clamp255(Y + 1.402 * Cr),
      clamp255(Y - 0.344136 * Cb - 0.714136 * Cr),
      clamp255(Y + 1.772 * Cb),
    ];
  };

  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const o = (y * width + x) * 4;
      let r = 0;
      let g = 0;
      let b = 0;
      if (components.length === 1) {
        r = g = b = sample(components[0], x, y);
      } else if (components.length === 3) {
        if (adobeTransform === 0 || idStr === "RGB") {
          r = sample(components[0], x, y);
          g = sample(components[1], x, y);
          b = sample(components[2], x, y);
        } else {
          [r, g, b] = ycbcr(components[0], components[1], components[2], x, y);
        }
      } else if (components.length === 4) {
        let c: number;
        let m: number;
        let yy: number;
        let k: number;
        if (adobeTransform === 2 || idStr === "YCCK") {
          const [rr, gg, bb] = ycbcr(components[0], components[1], components[2], x, y);
          c = 255 - rr;
          m = 255 - gg;
          yy = 255 - bb;
          k = 255 - sample(components[3], x, y);
        } else {
          // CMYK with inverted samples (Adobe convention).
          c = 255 - sample(components[0], x, y);
          m = 255 - sample(components[1], x, y);
          yy = 255 - sample(components[2], x, y);
          k = 255 - sample(components[3], x, y);
        }
        // Multiplicative CMYK->RGB (matches libjpeg/PIL conversion).
        r = Math.round(((255 - c) * (255 - k)) / 255);
        g = Math.round(((255 - m) * (255 - k)) / 255);
        b = Math.round(((255 - yy) * (255 - k)) / 255);
      }
      out[o] = r;
      out[o + 1] = g;
      out[o + 2] = b;
      out[o + 3] = 255;
    }
  }
  return { width, height, data: out };
}

/* ------------------------------------------------------------------ */
/* JPEG encoding (baseline, standard Huffman tables, pure JS)          */
/* ------------------------------------------------------------------ */

const JPEG_STD_Q_LUMA: readonly number[] = [
  16, 11, 10, 16, 24, 40, 51, 61,
  12, 12, 14, 19, 26, 58, 60, 55,
  14, 13, 16, 24, 40, 57, 69, 56,
  14, 17, 22, 29, 51, 87, 80, 62,
  18, 22, 37, 56, 68, 109, 103, 77,
  24, 35, 55, 64, 81, 104, 113, 92,
  49, 64, 78, 87, 103, 121, 120, 101,
  72, 92, 95, 98, 112, 100, 103, 99,
];

const JPEG_STD_Q_CHROMA: readonly number[] = [
  17, 18, 24, 47, 99, 99, 99, 99,
  18, 21, 26, 66, 99, 99, 99, 99,
  24, 26, 56, 99, 99, 99, 99, 99,
  47, 66, 99, 99, 99, 99, 99, 99,
  99, 99, 99, 99, 99, 99, 99, 99,
  99, 99, 99, 99, 99, 99, 99, 99,
  99, 99, 99, 99, 99, 99, 99, 99,
  99, 99, 99, 99, 99, 99, 99, 99,
];

/** Standard Huffman tables (counts per code length, then symbols). */
const JPEG_DC_LUMA = {
  counts: [0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0],
  symbols: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11],
};
const JPEG_DC_CHROMA = {
  counts: [0, 3, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0],
  symbols: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11],
};
const JPEG_AC_LUMA = {
  counts: [0, 2, 1, 3, 3, 2, 4, 3, 5, 5, 4, 4, 0, 0, 1, 125],
  symbols: [
    1, 2, 3, 0, 4, 17, 5, 18, 33, 49, 65, 6, 19, 81, 97, 7, 34, 113, 20, 50, 129, 145, 161, 8, 35, 66, 177, 193, 21, 82, 209, 240, 36, 51, 98, 114, 130, 9, 10, 22, 23, 24, 25, 26, 37, 38, 39, 40, 41, 42, 52, 53, 54, 55, 56, 57, 58, 67, 68, 69, 70, 71, 72, 73, 74, 83, 84, 85, 86, 87, 88, 89, 90, 99, 100, 101, 102, 103, 104, 105, 106, 115, 116, 117, 118, 119, 120, 121, 122, 131, 132, 133, 134, 135, 136, 137, 138, 146, 147, 148, 149, 150, 151, 152, 153, 154, 162, 163, 164, 165, 166, 167, 168, 169, 170, 178, 179, 180, 181, 182, 183, 184, 185, 186, 194, 195, 196, 197, 198, 199, 200, 201, 202, 210, 211, 212, 213, 214, 215, 216, 217, 218, 225, 226, 227, 228, 229, 230, 231, 232, 233, 234, 241, 242, 243, 244, 245, 246, 247, 248, 249, 250,
  ],
};
const JPEG_AC_CHROMA = {
  counts: [0, 2, 1, 2, 4, 4, 3, 4, 7, 5, 4, 4, 0, 1, 2, 119],
  symbols: [
    0, 1, 2, 3, 17, 4, 5, 33, 49, 6, 18, 65, 81, 7, 97, 113, 19, 34, 50, 129, 8, 20, 66, 145, 161, 177, 193, 9, 35, 51, 82, 240, 21, 98, 114, 209, 10, 22, 36, 52, 225, 37, 241, 23, 24, 25, 26, 38, 39, 40, 41, 42, 53, 54, 55, 56, 57, 58, 67, 68, 69, 70, 71, 72, 73, 74, 83, 84, 85, 86, 87, 88, 89, 90, 99, 100, 101, 102, 103, 104, 105, 106, 115, 116, 117, 118, 119, 120, 121, 122, 130, 131, 132, 133, 134, 135, 136, 137, 138, 146, 147, 148, 149, 150, 151, 152, 153, 154, 162, 163, 164, 165, 166, 167, 168, 169, 170, 178, 179, 180, 181, 182, 183, 184, 185, 186, 194, 195, 196, 197, 198, 199, 200, 201, 202, 210, 211, 212, 213, 214, 215, 216, 217, 218, 226, 227, 228, 229, 230, 231, 232, 233, 234, 242, 243, 244, 245, 246, 247, 248, 249, 250,
  ],
};

interface JpegEncodeTable {
  codes: Map<number, { code: number; len: number }>;
}

function jpegBuildEncodeTable(spec: { counts: number[]; symbols: number[] }): JpegEncodeTable {
  const codes = new Map<number, { code: number; len: number }>();
  let code = 0;
  let idx = 0;
  for (let len = 1; len <= 16; len++) {
    for (let i = 0; i < spec.counts[len - 1]; i++) {
      codes.set(spec.symbols[idx++], { code, len });
      code++;
    }
    code <<= 1;
  }
  return { codes };
}

class JpegBitWriter {
  private bytes: number[] = [];
  private acc = 0;
  private cnt = 0;

  put(code: number, len: number): void {
    this.acc = (this.acc << len) | (code & ((1 << len) - 1));
    this.cnt += len;
    while (this.cnt >= 8) {
      this.cnt -= 8;
      const byte = (this.acc >> this.cnt) & 0xff;
      this.bytes.push(byte);
      if (byte === 0xff) this.bytes.push(0x00);
    }
    this.acc &= (1 << this.cnt) - 1;
  }

  finish(): Uint8Array {
    if (this.cnt > 0) {
      const byte = ((this.acc << (8 - this.cnt)) | ((1 << (8 - this.cnt)) - 1)) & 0xff;
      this.bytes.push(byte);
      if (byte === 0xff) this.bytes.push(0x00);
      this.acc = 0;
      this.cnt = 0;
    }
    return Uint8Array.from(this.bytes);
  }
}

function jpegCategory(value: number): number {
  let v = Math.abs(value);
  let s = 0;
  while (v > 0) {
    s++;
    v >>= 1;
  }
  return s;
}

function jpegScaleQuantTable(base: readonly number[], quality: number): number[] {
  const scale = quality <= 50 ? 5000 / quality : 200 - quality * 2;
  return base.map((v) => Math.min(255, Math.max(1, Math.floor((v * scale + 50) / 100))));
}

export interface JpegEncodeOptions {
  /** 1..100 (values ≤1 are treated as 0..1 fractions ×100). Default 85. */
  quality?: number;
  /** Chroma subsampling. Default "4:2:0". */
  subsampling?: "4:2:0" | "4:4:4";
  [key: string]: unknown;
}

/**
 * Encode RGBA pixels as a baseline JPEG (standard Huffman tables).
 * Alpha is ignored (JPEG has no alpha channel).
 */
export function encodeJpeg(image: ImageDataLike, options: JpegEncodeOptions = {}): Uint8Array {
  const { width, height, data } = image;
  assertSaneImageDims(width, height, "jpeg.encode");
  if (data.length !== width * height * 4) {
    throw new Error(`jpeg.encode: expected ${width * height * 4} RGBA bytes, got ${data.length}`);
  }
  let quality = options.quality == null ? 85 : Number(options.quality);
  if (quality <= 1) quality = Math.round(quality * 100);
  quality = Math.min(100, Math.max(1, Math.round(quality) || 85));
  const subsampling = options.subsampling === "4:4:4" ? "444" : "420";

  // RGB -> YCbCr planes (alpha ignored).
  const yPlane = new Float64Array(width * height);
  const chromaW = subsampling === "420" ? Math.ceil(width / 2) : width;
  const chromaH = subsampling === "420" ? Math.ceil(height / 2) : height;
  const cbPlane = new Float64Array(chromaW * chromaH);
  const crPlane = new Float64Array(chromaW * chromaH);
  const cbBuf = new Float64Array(width * height);
  const crBuf = new Float64Array(width * height);
  for (let i = 0, p = 0; i < width * height; i++, p += 4) {
    const r = data[p];
    const g = data[p + 1];
    const b = data[p + 2];
    yPlane[i] = 0.299 * r + 0.587 * g + 0.114 * b;
    cbBuf[i] = 128 - 0.168736 * r - 0.331264 * g + 0.5 * b;
    crBuf[i] = 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
  }
  if (subsampling === "420") {
    for (let y = 0; y < chromaH; y++) {
      for (let x = 0; x < chromaW; x++) {
        let cb = 0;
        let cr = 0;
        let n = 0;
        for (let dy = 0; dy < 2; dy++) {
          for (let dx = 0; dx < 2; dx++) {
            const sx = Math.min(width - 1, x * 2 + dx);
            const sy = Math.min(height - 1, y * 2 + dy);
            const si = sy * width + sx;
            cb += cbBuf[si];
            cr += crBuf[si];
            n++;
          }
        }
        cbPlane[y * chromaW + x] = cb / n;
        crPlane[y * chromaW + x] = cr / n;
      }
    }
  } else {
    cbPlane.set(cbBuf);
    crPlane.set(crBuf);
  }

  const qtLuma = jpegScaleQuantTable(JPEG_STD_Q_LUMA, quality);
  const qtChroma = jpegScaleQuantTable(JPEG_STD_Q_CHROMA, quality);
  const dcLuma = jpegBuildEncodeTable(JPEG_DC_LUMA);
  const dcChroma = jpegBuildEncodeTable(JPEG_DC_CHROMA);
  const acLuma = jpegBuildEncodeTable(JPEG_AC_LUMA);
  const acChroma = jpegBuildEncodeTable(JPEG_AC_CHROMA);

  const writer = new JpegBitWriter();
  const state = { dcY: 0, dcCb: 0, dcCr: 0 };

  const encodeBlock = (
    plane: Float64Array,
    pw: number,
    ph: number,
    ox: number,
    oy: number,
    qt: number[],
    dcTable: JpegEncodeTable,
    acTable: JpegEncodeTable,
    dcKey: "dcY" | "dcCb" | "dcCr"
  ): void => {
    // Gather (edge-replicated), level-shift, separable FDCT.
    const f = new Float64Array(64);
    for (let y = 0; y < 8; y++) {
      const sy = Math.min(ph - 1, oy + y);
      for (let x = 0; x < 8; x++) {
        const sx = Math.min(pw - 1, ox + x);
        f[y * 8 + x] = plane[sy * pw + sx] - 128;
      }
    }
    const tmp = new Float64Array(64);
    for (let y = 0; y < 8; y++) {
      for (let u = 0; u < 8; u++) {
        let s = 0;
        for (let x = 0; x < 8; x++) {
          s += f[y * 8 + x] * Math.cos((((2 * x + 1) * u) / 16) * Math.PI);
        }
        tmp[y * 8 + u] = s * (u === 0 ? Math.SQRT1_2 : 1);
      }
    }
    const coef = new Array<number>(64).fill(0);
    for (let v = 0; v < 8; v++) {
      for (let u = 0; u < 8; u++) {
        let s = 0;
        for (let y = 0; y < 8; y++) {
          s += tmp[y * 8 + u] * Math.cos((((2 * y + 1) * v) / 16) * Math.PI);
        }
        const idx = v * 8 + u;
        const val = (s * (v === 0 ? Math.SQRT1_2 : 1)) / 4;
        coef[idx] = Math.max(-1023, Math.min(1023, Math.round(val / qt[idx])));
      }
    }

    const putSym = (table: JpegEncodeTable, sym: number): void => {
      const entry = table.codes.get(sym);
      if (!entry) throw new Error(`jpeg.encode: no Huffman code for symbol ${sym}`);
      writer.put(entry.code, entry.len);
    };
    const putValue = (value: number, size: number): void => {
      if (size > 0) writer.put(value < 0 ? value + (1 << size) - 1 : value, size);
    };

    const diff = coef[0] - state[dcKey];
    state[dcKey] = coef[0];
    const dcSize = jpegCategory(diff);
    putSym(dcTable, dcSize);
    putValue(diff, dcSize);

    let run = 0;
    for (let k = 1; k < 64; k++) {
      const v = coef[JPEG_ZIGZAG[k]];
      if (v === 0) {
        run++;
        continue;
      }
      while (run > 15) {
        putSym(acTable, 0xf0);
        run -= 16;
      }
      const size = jpegCategory(v);
      putSym(acTable, (run << 4) | size);
      putValue(v, size);
      run = 0;
    }
    if (run > 0) putSym(acTable, 0x00);
  };

  const ySampling = subsampling === "420" ? 0x22 : 0x11;
  const mcusX = subsampling === "420" ? Math.ceil(width / 16) : Math.ceil(width / 8);
  const mcusY = subsampling === "420" ? Math.ceil(height / 16) : Math.ceil(height / 8);
  for (let my = 0; my < mcusY; my++) {
    for (let mx = 0; mx < mcusX; mx++) {
      if (subsampling === "420") {
        encodeBlock(yPlane, width, height, mx * 16, my * 16, qtLuma, dcLuma, acLuma, "dcY");
        encodeBlock(yPlane, width, height, mx * 16 + 8, my * 16, qtLuma, dcLuma, acLuma, "dcY");
        encodeBlock(yPlane, width, height, mx * 16, my * 16 + 8, qtLuma, dcLuma, acLuma, "dcY");
        encodeBlock(yPlane, width, height, mx * 16 + 8, my * 16 + 8, qtLuma, dcLuma, acLuma, "dcY");
        encodeBlock(cbPlane, chromaW, chromaH, mx * 8, my * 8, qtChroma, dcChroma, acChroma, "dcCb");
        encodeBlock(crPlane, chromaW, chromaH, mx * 8, my * 8, qtChroma, dcChroma, acChroma, "dcCr");
      } else {
        encodeBlock(yPlane, width, height, mx * 8, my * 8, qtLuma, dcLuma, acLuma, "dcY");
        encodeBlock(cbPlane, chromaW, chromaH, mx * 8, my * 8, qtChroma, dcChroma, acChroma, "dcCb");
        encodeBlock(crPlane, chromaW, chromaH, mx * 8, my * 8, qtChroma, dcChroma, acChroma, "dcCr");
      }
    }
  }
  const entropy = writer.finish();

  // Assemble marker segments.
  const out: number[] = [];
  const marker = (m: number, payload: number[]): void => {
    out.push(0xff, m, ((payload.length + 2) >> 8) & 0xff, (payload.length + 2) & 0xff, ...payload);
  };
  out.push(0xff, 0xd8); // SOI
  marker(0xe0, [0x4a, 0x46, 0x49, 0x46, 0x00, 0x01, 0x01, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00]); // JFIF APP0
  const dqt = (id: number, qt: number[]): void => {
    const payload = [id];
    for (let k = 0; k < 64; k++) payload.push(qt[JPEG_ZIGZAG[k]]);
    marker(0xdb, payload);
  };
  dqt(0, qtLuma);
  dqt(1, qtChroma);
  marker(0xc0, [
    8,
    (height >> 8) & 0xff, height & 0xff,
    (width >> 8) & 0xff, width & 0xff,
    3,
    1, ySampling, 0,
    2, 0x11, 1,
    3, 0x11, 1,
  ]);
  const dht = (clsId: number, spec: { counts: number[]; symbols: number[] }): void => {
    marker(0xc4, [clsId, ...spec.counts, ...spec.symbols]);
  };
  dht(0x00, JPEG_DC_LUMA); // DC table 0
  dht(0x01, JPEG_DC_CHROMA); // DC table 1
  dht(0x10, JPEG_AC_LUMA); // AC table 0
  dht(0x11, JPEG_AC_CHROMA); // AC table 1
  marker(0xda, [3, 1, 0x00, 2, 0x11, 3, 0x11, 0, 63, 0]);
  out.push(...entropy);
  out.push(0xff, 0xd9); // EOI
  return Uint8Array.from(out);
}

/** Extract one channel from a bitfield mask, scaled to 0..255. */
function bmpMaskChannel(pixel: number, mask: number): number {
  let shift = 0;
  while (shift < 32 && ((mask >> shift) & 1) === 0) shift++;
  let bits = 0;
  let m = mask >> shift;
  while (m & 1) {
    bits++;
    m >>= 1;
  }
  if (bits === 0) return 0;
  const c = (pixel & mask) >>> shift;
  return Math.round((c * 255) / ((1 << bits) - 1));
}

/**
 * Decode an uncompressed BMP (BI_RGB / BI_BITFIELDS, 1/4/8/24/32 bpp,
 * BITMAPCOREHEADER or BITMAPINFOHEADER+) to RGBA. RLE-compressed BMPs
 * throw a clear error (browsers fall back to Canvas in image.decode).
 */
export function decodeBmp(input: BytesInput): ImageDataLike {
  const bytes = toBytes(input);
  function fail(msg: string): never {
    throw new Error(`bmp.decode: ${msg}`);
  }
  if (bytes.length < 18 || bytes[0] !== 0x42 || bytes[1] !== 0x4d) {
    fail("not a BMP file (missing BM signature)");
  }
  const u16le = (o: number): number => bytes[o] | (bytes[o + 1] << 8);
  const u32le = (o: number): number =>
    (bytes[o] | (bytes[o + 1] << 8) | (bytes[o + 2] << 16) | (bytes[o + 3] << 24)) >>> 0;
  const i32le = (o: number): number => u32le(o) | 0;

  const dataOffset = u32le(10);
  const headerSize = u32le(14);
  let width: number;
  let heightRaw: number;
  let bpp: number;
  let compression = 0;
  let colorsUsed = 0;
  let paletteStart: number;
  let paletteEntrySize = 4;
  if (headerSize === 12) {
    // BITMAPCOREHEADER (OS/2): u16 dimensions, 3-byte palette entries.
    width = u16le(18);
    heightRaw = u16le(20);
    bpp = u16le(24);
    paletteStart = 26;
    paletteEntrySize = 3;
  } else if (headerSize >= 40) {
    width = i32le(18);
    heightRaw = i32le(22);
    bpp = u16le(28);
    compression = u32le(30);
    colorsUsed = u32le(46);
    paletteStart = 14 + headerSize;
  } else {
    fail(`unsupported BMP header size ${headerSize}`);
  }
  const topDown = heightRaw < 0;
  const height = Math.abs(heightRaw);
  if (width <= 0 || height === 0) fail("invalid dimensions");
  try {
    assertSaneImageDims(width, height, "bmp.decode");
  } catch (err) {
    fail((err as Error).message.replace(/^bmp\.decode:\s*/, ""));
  }
  if (compression === 1 || compression === 2) fail("RLE-compressed BMP is not supported");
  if (compression !== 0 && compression !== 3) fail(`unsupported BMP compression ${compression}`);
  if (![1, 4, 8, 24, 32].includes(bpp)) fail(`unsupported bits-per-pixel ${bpp}`);

  // Bitfield masks (BI_BITFIELDS with a 40-byte header stores them after
  // the header; larger headers embed them). Alpha mask only when the
  // header variant carries one (V4/V5: at header offset 92 from file start+... use dataOffset bound).
  let masks: [number, number, number, number] | null = null;
  if (compression === 3) {
    const maskOffset = headerSize === 40 ? 14 + headerSize : 14 + 40;
    if (maskOffset + 12 <= bytes.length) {
      const r = u32le(maskOffset);
      const g = u32le(maskOffset + 4);
      const b = u32le(maskOffset + 8);
      let a = 0;
      if (headerSize >= 108 && maskOffset + 16 <= bytes.length) a = u32le(maskOffset + 12);
      masks = [r, g, b, a];
      paletteStart = Math.max(paletteStart, maskOffset + 12 + (a ? 4 : 0));
    }
  }

  const paletteCount = bpp <= 8 ? colorsUsed || 1 << bpp : 0;
  const paletteAt = (idx: number): [number, number, number] => {
    const o = paletteStart + idx * paletteEntrySize;
    if (o + 2 >= bytes.length) fail("truncated palette");
    return [bytes[o + 2], bytes[o + 1], bytes[o]];
  };

  const stride = Math.floor((bpp * width + 31) / 32) * 4;
  if (dataOffset + stride * height > bytes.length + stride) {
    // Tolerate a missing final-row padding, but nothing shorter.
    if (dataOffset + stride * (height - 1) + Math.ceil((bpp * width) / 8) > bytes.length) {
      fail("truncated pixel data");
    }
  }
  const out = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    const fileRow = topDown ? y : height - 1 - y;
    const rowStart = dataOffset + fileRow * stride;
    for (let x = 0; x < width; x++) {
      const o = (y * width + x) * 4;
      if (bpp === 32) {
        const p = rowStart + x * 4;
        if (p + 3 >= bytes.length) fail("truncated pixel data");
        if (masks) {
          const v = u32le(p);
          out[o] = bmpMaskChannel(v, masks[0]);
          out[o + 1] = bmpMaskChannel(v, masks[1]);
          out[o + 2] = bmpMaskChannel(v, masks[2]);
          out[o + 3] = masks[3] ? bmpMaskChannel(v, masks[3]) : 255;
        } else {
          // BI_RGB 32bpp: the 4th byte is reserved (GDI/PIL convention),
          // so pixels are opaque; BI_BITFIELDS alpha is handled above.
          out[o] = bytes[p + 2];
          out[o + 1] = bytes[p + 1];
          out[o + 2] = bytes[p];
          out[o + 3] = 255;
        }
      } else if (bpp === 24) {
        const p = rowStart + x * 3;
        if (p + 2 >= bytes.length) fail("truncated pixel data");
        out[o] = bytes[p + 2];
        out[o + 1] = bytes[p + 1];
        out[o + 2] = bytes[p];
        out[o + 3] = 255;
      } else {
        let idx: number;
        if (bpp === 8) {
          const p = rowStart + x;
          if (p >= bytes.length) fail("truncated pixel data");
          idx = bytes[p];
        } else if (bpp === 4) {
          const p = rowStart + (x >> 1);
          if (p >= bytes.length) fail("truncated pixel data");
          idx = x % 2 === 0 ? bytes[p] >> 4 : bytes[p] & 15;
        } else {
          const p = rowStart + (x >> 3);
          if (p >= bytes.length) fail("truncated pixel data");
          idx = (bytes[p] >> (7 - (x % 8))) & 1;
        }
        if (idx >= paletteCount && paletteCount > 0) fail("palette index out of range");
        const [r, g, b] = paletteAt(idx);
        out[o] = r;
        out[o + 1] = g;
        out[o + 2] = b;
        out[o + 3] = 255;
      }
    }
  }
  return { width, height, data: out };
}

/** Build an SVG document from shapes. */
export function writeSvg(options: {
  width: number;
  height: number;
  shapes: SvgShape[];
  title?: string;
  background?: string;
  [key: string]: unknown;
}): string {
  const { width, height } = options;
  const body: string[] = [];
  if (options.background) {
    body.push(`<rect x="0" y="0" width="${escapeAttr(width)}" height="${escapeAttr(height)}" fill="${escapeAttr(options.background)}" />`);
  }
  for (const shape of options.shapes || []) body.push(shapeSvg(shape));
  const title = options.title ? `<title>${escapeXml(options.title)}</title>` : "";
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${escapeAttr(width)}" height="${escapeAttr(height)}" viewBox="0 0 ${escapeAttr(width)} ${escapeAttr(height)}">${title}${body.join("")}</svg>`;
}

/** Render rows as a simple SVG table (header row shaded). */
export function svgTable(
  rows: unknown[][],
  options: {
    cellWidth?: number;
    cellHeight?: number;
    fontSize?: number;
    headerFill?: string;
    [key: string]: unknown;
  } = {}
): string {
  const cellW = options.cellWidth ?? 120;
  const cellH = options.cellHeight ?? 24;
  const fontSize = options.fontSize ?? 12;
  const colCount = Math.max(1, ...rows.map((r) => r.length));
  const width = colCount * cellW;
  const height = Math.max(1, rows.length) * cellH;
  const shapes: SvgShape[] = [];
  rows.forEach((row, rIdx) => {
    const y = rIdx * cellH;
    for (let c = 0; c < colCount; c++) {
      const fill = rIdx === 0 ? options.headerFill ?? "#4472C4" : "#FFFFFF";
      shapes.push({ type: "rect", x: c * cellW, y, w: cellW, h: cellH, fill, stroke: "#BFBFBF" });
      const text = row?.[c] == null ? "" : String(row[c]);
      shapes.push({
        type: "text",
        x: c * cellW + 6,
        y: y + cellH - 7,
        text,
        fontSize,
        fill: rIdx === 0 ? "#FFFFFF" : "#262626",
        fontFamily: "Calibri, sans-serif",
      });
    }
  });
  return writeSvg({ width, height, shapes, background: "#FFFFFF" });
}

/** Parse SVG metadata and text content. */
export function parseSvg(input: BytesInput): SvgInfo {
  const text = typeof input === "string" ? input : new TextDecoder().decode(toBytes(input));
  const info: SvgInfo = { texts: [], shapes: 0 };
  const svgTag = text.match(/<svg\b([^>]*)>/i);
  if (svgTag) {
    const attrs = svgTag[1];
    const attr = (name: string): string | undefined => {
      const m = attrs.match(new RegExp(`${name}\\s*=\\s*"([^"]*)"`));
      return m ? m[1] : undefined;
    };
    const w = attr("width");
    const h = attr("height");
    if (w) info.width = parseFloat(w);
    if (h) info.height = parseFloat(h);
    info.viewBox = attr("viewBox");
  }
  const shapeCount = text.match(/<(rect|circle|ellipse|line|path|polyline|polygon|text)\b/gi);
  info.shapes = shapeCount ? shapeCount.length : 0;
  try {
    const root = parseXml(text);
    const titleNode = findAll(root, "title")[0];
    if (titleNode) info.title = textContent(titleNode);
    info.texts = findAll(root, "text").map((t) => textContent(t));
  } catch {
    const textRe = /<text\b[^>]*>([\s\S]*?)<\/text>/gi;
    let m: RegExpExecArray | null;
    while ((m = textRe.exec(text))) {
      info.texts.push(m[1].replace(/<[^>]+>/g, "").trim());
    }
  }
  return info;
}

/* ------------------------------------------------------------------ */
/* Decode / encode / convert (browser canvas for raster formats)       */
/* ------------------------------------------------------------------ */

function bytesToBase64(bytes: Uint8Array): string {
  const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  let out = "";
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i];
    const b = bytes[i + 1];
    const c = bytes[i + 2];
    out += alphabet[a >> 2];
    out += alphabet[((a & 3) << 4) | (b != null ? b >> 4 : 0)];
    out += b != null ? alphabet[((b & 15) << 2) | (c != null ? c >> 6 : 0)] : "=";
    out += c != null ? alphabet[c & 63] : "=";
  }
  return out;
}

async function rasterizeWithCanvas(
  bytes: Uint8Array,
  mime: string
): Promise<ImageDataLike> {
  const doc = (globalThis as { document?: Document }).document;
  const Img = (globalThis as { Image?: typeof Image }).Image;
  if (!doc || !Img || typeof URL === "undefined") {
    throw new Error(
      "Decoding this image format requires a browser (Canvas API). PNG and SVG are supported in Node."
    );
  }
  const blob = new Blob([bytes.slice() as BlobPart], { type: mime });
  const url = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Img();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("Failed to decode image"));
      el.src = url;
    });
    const canvas = doc.createElement("canvas");
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("Canvas 2D context unavailable");
    ctx.drawImage(img, 0, 0);
    const imageData = ctx.getImageData(0, 0, canvas.width, canvas.height);
    return {
      width: canvas.width,
      height: canvas.height,
      data: new Uint8Array(imageData.data),
    };
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** Resize pixels down (nearest-neighbour), preserving aspect ratio. */
export function resizeImage(
  image: ImageDataLike,
  maxWidth?: number,
  maxHeight?: number
): ImageDataLike {
  const { width, height, data } = image;
  let scale = 1;
  if (maxWidth != null && width > maxWidth) scale = Math.min(scale, maxWidth / width);
  if (maxHeight != null && height > maxHeight) scale = Math.min(scale, maxHeight / height);
  if (scale >= 1) return image;
  const newW = Math.max(1, Math.round(width * scale));
  const newH = Math.max(1, Math.round(height * scale));
  const out = new Uint8Array(newW * newH * 4);
  for (let y = 0; y < newH; y++) {
    const srcY = Math.min(height - 1, Math.floor((y * height) / newH));
    for (let x = 0; x < newW; x++) {
      const srcX = Math.min(width - 1, Math.floor((x * width) / newW));
      const srcIdx = (srcY * width + srcX) * 4;
      const dstIdx = (y * newW + x) * 4;
      out[dstIdx] = data[srcIdx];
      out[dstIdx + 1] = data[srcIdx + 1];
      out[dstIdx + 2] = data[srcIdx + 2];
      out[dstIdx + 3] = data[srcIdx + 3];
    }
  }
  return { width: newW, height: newH, data: out };
}

/** Decode any supported image (PNG in Node; raster formats in browsers). */
export async function decodeImage(
  input: BytesInput | Blob
): Promise<ImageDataLike & { format: string }> {
  const bytes = await toBytesAsync(input);
  const format = sniffImageFormat(bytes);
  if (format === "png") {
    return { ...decodePng(bytes), format };
  }
  if (format === "gif") {
    return { ...decodeGif(bytes), format };
  }
  if (format === "jpg") {
    // Browsers prefer native Canvas (handles progressive files too);
    // Node uses the pure-JS sequential decoder.
    if (typeof document !== "undefined") {
      try {
        const decoded = await rasterizeWithCanvas(bytes, "image/jpeg");
        return { ...decoded, format };
      } catch {
        // Fall through to the pure-JS decoder.
      }
    }
    return { ...decodeJpeg(bytes), format };
  }
  if (format === "bmp") {
    // Pure-JS uncompressed decode first (exact); Canvas fallback in
    // browsers for exotic variants (e.g. RLE) the pure decoder rejects.
    try {
      return { ...decodeBmp(bytes), format };
    } catch (err) {
      if (typeof document !== "undefined") {
        try {
          const decoded = await rasterizeWithCanvas(bytes, "image/bmp");
          return { ...decoded, format };
        } catch {
          // Report the pure-JS error below.
        }
      }
      throw err;
    }
  }
  if (format == null) {
    throw new Error("image.decode: unrecognized image format");
  }
  const mimeByFormat: Record<string, string> = {
    jpg: "image/jpeg",
    gif: "image/gif",
    webp: "image/webp",
    bmp: "image/bmp",
    svg: "image/svg+xml",
  };
  const decoded = await rasterizeWithCanvas(bytes, mimeByFormat[format] || "application/octet-stream");
  return { ...decoded, format };
}

/** Encode pixels as PNG (pure JS), JPEG (browser), or SVG-embedded PNG. */
export async function encodeImage(
  image: ImageDataLike,
  options: { format?: string; quality?: number; [key: string]: unknown } = {}
): Promise<Uint8Array | string> {
  const format = (options.format || "png").toLowerCase();
  if (format === "png") return encodePng(image);
  if (format === "jpg" || format === "jpeg") {
    return encodeJpeg(image, {
      quality: options.quality,
      subsampling: (options as { subsampling?: "4:2:0" | "4:4:4" }).subsampling,
    });
  }
  if (format === "svg") {
    const png = encodePng(image);
    const href = `data:image/png;base64,${bytesToBase64(png)}`;
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${image.width}" height="${image.height}" viewBox="0 0 ${image.width} ${image.height}"><image width="${image.width}" height="${image.height}" href="${href}" /></svg>`;
  }
  throw new Error(`image.encode: unsupported output format "${format}"`);
}

/**
 * Convert an image (bytes or Blob) to another format.
 * PNG works everywhere; JPEG/SVG-rasterisation need a browser canvas.
 */
export async function convertImage(
  input: BytesInput | Blob,
  options: ConvertImageOptions = {}
): Promise<Uint8Array | string> {
  const to = (options.to || "png").toLowerCase();
  const bytes = await toBytesAsync(input);
  const format = sniffImageFormat(bytes);
  if (to === "svg" && format !== "svg") {
    if (format === "png") {
      const img = decodePng(bytes);
      return encodeImage(img, { format: "svg" });
    }
    const decoded = await decodeImage(bytes);
    return encodeImage(decoded, { format: "svg" });
  }
  if (to === "svg" && format === "svg") {
    return new TextDecoder().decode(bytes);
  }
  const decoded = await decodeImage(bytes);
  const resized = resizeImage(decoded, options.maxWidth, options.maxHeight);
  return encodeImage(resized, { format: to, quality: options.quality });
}

/**
 * Compress an image: decode, optionally downscale, re-encode.
 * In Node this recompresses PNGs losslessly; JPEG quality compression
 * is available in browsers via Canvas.
 */
export async function compressImage(
  input: BytesInput | Blob,
  options: ConvertImageOptions & { to?: string } = {}
): Promise<Uint8Array | string> {
  return convertImage(input, options);
}

export const png = {
  decode: decodePng,
  encode: encodePng,
};

export const gif = {
  decode: decodeGif,
  info: (input: BytesInput) => imageInfo(input),
};

export const jpeg = {
  decode: decodeJpeg,
  encode: encodeJpeg,
  info: (input: BytesInput) => imageInfo(input),
};

export const bmp = {
  decode: decodeBmp,
  info: (input: BytesInput) => imageInfo(input),
};

export const svg = {
  parse: parseSvg,
  write: writeSvg,
  table: svgTable,
};

export const image = {
  decodePng,
  encodePng,
  decodeJpeg,
  encodeJpeg,
  decodeBmp,
  parseSvg,
  writeSvg,
  svgTable,
  info: imageInfo,
  decode: decodeImage,
  encode: encodeImage,
  convert: convertImage,
  compress: compressImage,
  resize: resizeImage,
  sniff: sniffImageFormat,
};

export default image;

