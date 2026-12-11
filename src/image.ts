/**
 * Image tools with zero dependencies.
 *
 * PNG: pure-JS decode (gray/RGB/palette/gray-alpha/RGBA, 1-16 bit) and
 * encode (RGBA, per-row filter selection, DEFLATE-compressed IDAT).
 * SVG: generate shapes/tables and parse metadata/text.
 * JPEG/GIF/WebP/BMP: sniff dimensions everywhere; full decode and
 * JPEG encoding use the browser Canvas API when available (they throw
 * a clear error in Node, where PNG/SVG remain fully supported).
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
  if (width <= 0 || height <= 0) throw new Error("png.decode: invalid dimensions");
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

function filteredScore(bytes: Uint8Array, start: number, length: number): number {
  let score = 0;
  for (let i = 0; i < length; i++) {
    const b = bytes[start + i];
    score += Math.abs(b < 128 ? b : b - 256);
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
  for (let y = 0; y < height; y++) {
    const rowStart = y * rowBytes;
    const row = data.subarray(rowStart, rowStart + rowBytes);
    const prior = y > 0 ? data.subarray((y - 1) * rowBytes, y * rowBytes) : null;
    let chosen = 0;
    if (options.filter === "auto" || options.filter == null) {
      let bestScore = Number.POSITIVE_INFINITY;
      for (let f = 0; f <= 4; f++) {
        filterRow(f, row, prior, candidate, 0);
        const score = filteredScore(candidate, 0, rowBytes);
        if (score < bestScore) {
          bestScore = score;
          chosen = f;
        }
      }
    } else {
      chosen = options.filter;
    }
    const outStart = y * (rowBytes + 1);
    filtered[outStart] = chosen;
    filterRow(chosen, row, prior, filtered, outStart + 1);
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

async function encodeJpegWithCanvas(
  image: ImageDataLike,
  quality: number
): Promise<Uint8Array> {
  const doc = (globalThis as { document?: Document }).document;
  if (!doc) {
    throw new Error(
      "JPEG encoding requires a browser (Canvas API). Use PNG in Node, or encode in the browser."
    );
  }
  const canvas = doc.createElement("canvas");
  canvas.width = image.width;
  canvas.height = image.height;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("Canvas 2D context unavailable");
  const imageData = new ImageData(
    new Uint8ClampedArray(image.data),
    image.width,
    image.height
  );
  ctx.putImageData(imageData, 0, 0);
  const blob = await new Promise<Blob | null>((resolve) =>
    canvas.toBlob(resolve, "image/jpeg", quality)
  );
  if (!blob) throw new Error("JPEG encoding failed");
  return new Uint8Array(await blob.arrayBuffer());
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
    return encodeJpegWithCanvas(image, options.quality ?? 0.85);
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

export const svg = {
  parse: parseSvg,
  write: writeSvg,
  table: svgTable,
};

export const image = {
  decodePng,
  encodePng,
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

