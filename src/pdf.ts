/**
 * Minimal PDF writer and text extractor (no dependencies).
 *
 * The writer produces standards-compliant PDFs with Helvetica text:
 *   pdf.write("Hello\nWorld")
 *   pdf.write(["line 1", "line 2"])
 *   pdf.write({ pages: [{ lines: [{ text: "Hi", bold: true, fontSize: 20 }] }] })
 *
 * The reader extracts text from Tj/TJ operators in content streams,
 * inflating FlateDecode streams when present. It is best-effort:
 * complex layouts, embedded font subsets, and Type1/CID encodings
 * may yield partial text.
 */
import { inflate, zlibCompress, type BytesInput } from "./zip.js";
import { isPlainObject, toBytesAsync } from "./utils.js";

export interface PdfLine {
  text: string;
  x?: number;
  y?: number;
  fontSize?: number;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  [key: string]: unknown;
}

export type PdfPageInput =
  | string
  | string[]
  | { lines: PdfLine[]; [key: string]: unknown };

export interface PdfWriteOptions {
  fontSize?: number;
  /** Line-height multiplier (default 1.35). */
  lineHeight?: number;
  margin?: number;
  pageSize?: "Letter" | "A4" | { width: number; height: number };
  /** Word-wrap long lines (default true). */
  wrap?: boolean;
  compress?: boolean;
  title?: string;
  author?: string;
  creator?: string;
  [key: string]: unknown;
}

export interface PdfReadOptions {
  maxBytes?: number;
  [key: string]: unknown;
}

export interface PdfImageInfo {
  /** Object number of the image XObject. */
  object: number;
  width?: number;
  height?: number;
  /** Named color space (e.g. "DeviceRGB"); omitted for array color spaces. */
  colorSpace?: string;
  bitsPerComponent?: number;
  filter?: string;
}

export interface PdfAnnotation {
  /** Object number of the annotation. */
  object: number;
  /** Annotation subtype, e.g. "Text", "Link", "FreeText". */
  type: string;
  contents?: string;
  title?: string;
}

export interface PdfFormField {
  /** Object number of the field dictionary. */
  object: number;
  /** Partial field name (/T). */
  name: string;
  /** Field type (/FT), e.g. "Tx", "Btn", "Ch", "Sig"; "unknown" when inherited/absent. */
  type: string;
  /** Field value (/V): string, name, number, boolean, or array of strings; omitted when unset. */
  value?: string | number | boolean | string[];
}

export interface PdfDocument {
  text: string;
  pages: string[];
  images: PdfImageInfo[];
  annotations: PdfAnnotation[];
  /** AcroForm fields found (/T named field dictionaries); empty when none. */
  fields: PdfFormField[];
}

const NAMED_COLORS: Record<string, [number, number, number]> = {
  black: [0, 0, 0],
  white: [1, 1, 1],
  red: [1, 0, 0],
  green: [0, 0.5, 0],
  blue: [0, 0, 1],
  gray: [0.5, 0.5, 0.5],
  grey: [0.5, 0.5, 0.5],
};

function parseColor(color: string | undefined): [number, number, number] {
  if (!color) return [0, 0, 0];
  const named = NAMED_COLORS[color.toLowerCase()];
  if (named) return named;
  let c = color.trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{3}$/.test(c)) c = c.split("").map((ch) => ch + ch).join("");
  if (/^[0-9a-fA-F]{6}$/.test(c)) {
    return [
      parseInt(c.slice(0, 2), 16) / 255,
      parseInt(c.slice(2, 4), 16) / 255,
      parseInt(c.slice(4, 6), 16) / 255,
    ];
  }
  return [0, 0, 0];
}

function fmtNum(n: number): string {
  return String(Math.round(n * 1000) / 1000);
}

const PDF_ASCII_EQUIVALENTS: Record<string, string> = {
  "—": "-", "–": "-", "−": "-",
  "‘": "'", "’": "'", "‚": "'", "`": "'",
  "“": '"', "”": '"', "„": '"',
  "…": "...", "•": "-",
  "€": "EUR",
  "→": "->", "←": "<-", "↔": "<->",
  "≥": ">=", "≤": "<=", "≠": "!=",
  "∞": "inf",
};

function sanitizePdfText(text: string): string {
  // Standard 14 fonts use WinAnsiEncoding (Latin-1 range). Common
  // punctuation is transliterated to ASCII; anything else outside
  // Latin-1 is an error rather than silent '?' corruption.
  let out = "";
  const unsupported: string[] = [];
  for (const ch of text) {
    const equivalent = PDF_ASCII_EQUIVALENTS[ch];
    if (equivalent != null) {
      out += equivalent;
      continue;
    }
    const code = ch.codePointAt(0) ?? 63;
    if (code <= 255) {
      out += ch;
    } else if (!unsupported.includes(ch)) {
      unsupported.push(ch);
    }
  }
  if (unsupported.length > 0) {
    const shown = unsupported.slice(0, 5).join(" ");
    throw new Error(
      `pdf.write: text contains characters not representable with the standard PDF fonts: ${shown}. ` +
        "Use Latin-1/WinAnsi text, or remove the unsupported characters."
    );
  }
  return out;
}

function escapePdfText(text: string): string {
  return sanitizePdfText(text)
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)")
    .replace(/\r/g, " ")
    .replace(/\n/g, " ");
}

function latin1Bytes(text: string): Uint8Array {
  const out = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) out[i] = text.charCodeAt(i) & 0xff;
  return out;
}

function wrapLine(text: string, maxChars: number): string[] {
  if (maxChars <= 0 || text.length <= maxChars) return [text];
  const lines: string[] = [];
  let rest = text;
  while (rest.length > maxChars) {
    let cut = rest.lastIndexOf(" ", maxChars);
    if (cut <= 0) cut = maxChars;
    lines.push(rest.slice(0, cut).trimEnd());
    rest = rest.slice(cut).trimStart();
  }
  if (rest.length > 0) lines.push(rest);
  return lines;
}

interface ResolvedLine {
  text: string;
  fontSize: number;
  bold: boolean;
  italic: boolean;
  color?: string;
  x?: number;
  y?: number;
}

function resolvePages(
  input: unknown,
  options: PdfWriteOptions,
  pageW: number,
  margin: number
): ResolvedLine[][] {
  const defaultSize = options.fontSize ?? 12;
  const avgCharWidth = defaultSize * 0.52;
  const maxChars =
    options.wrap === false
      ? Number.POSITIVE_INFINITY
      : Math.max(10, Math.floor((pageW - margin * 2) / avgCharWidth));

  const toLines = (pageInput: PdfPageInput): ResolvedLine[] => {
    const rawLines: PdfLine[] = [];
    if (typeof pageInput === "string") {
      for (const text of pageInput.split(/\r\n|\n|\r/)) rawLines.push({ text });
    } else if (Array.isArray(pageInput)) {
      for (const text of pageInput) rawLines.push({ text: String(text) });
    } else if (isPlainObject(pageInput) && Array.isArray(pageInput.lines)) {
      for (const line of pageInput.lines as PdfLine[]) {
        rawLines.push({
          text: line?.text != null ? String(line.text) : "",
          fontSize: line.fontSize ?? line.size,
          bold: line.bold,
          italic: line.italic,
          color: line.color,
          x: line.x,
          y: line.y,
        });
      }
    }
    const out: ResolvedLine[] = [];
    for (const line of rawLines) {
      const size = line.fontSize ?? defaultSize;
      const lineMax =
        options.wrap === false
          ? Number.POSITIVE_INFINITY
          : Math.max(10, Math.floor((pageW - margin * 2) / (size * 0.52)));
      const effectiveMax = Math.min(maxChars, lineMax);
      for (const piece of wrapLine(line.text, effectiveMax)) {
        out.push({
          text: piece,
          fontSize: size,
          bold: Boolean(line.bold),
          italic: Boolean(line.italic),
          color: line.color,
          x: line.x,
          y: line.y,
        });
      }
    }
    return out;
  };

  let pageInputs: PdfPageInput[];
  if (isPlainObject(input) && Array.isArray(input.pages)) {
    pageInputs = input.pages as PdfPageInput[];
  } else if (typeof input === "string" || Array.isArray(input)) {
    pageInputs = [input as PdfPageInput];
  } else if (isPlainObject(input) && Array.isArray((input as { lines?: unknown }).lines)) {
    pageInputs = [input as PdfPageInput];
  } else {
    pageInputs = [];
  }
  return pageInputs.map(toLines);
}

function fontKey(line: ResolvedLine): string {
  if (line.bold && line.italic) return "F4";
  if (line.bold) return "F2";
  if (line.italic) return "F3";
  return "F1";
}

/**
 * Write a PDF file.
 * @returns {Uint8Array}
 */
export function writePdf(
  input: string | string[] | PdfPageInput[] | { pages: PdfPageInput[] } | PdfPageInput,
  options: PdfWriteOptions = {}
): Uint8Array {
  const pageSize =
    options.pageSize === "A4"
      ? { width: 595.28, height: 841.89 }
      : isPlainObject(options.pageSize)
        ? (options.pageSize as { width: number; height: number })
        : { width: 612, height: 792 };
  const margin = options.margin ?? 40;
  const lineHeightMult = options.lineHeight ?? 1.35;
  const compress = options.compress === true;

  const resolvedPages = resolvePages(input, options, pageSize.width, margin);

  // Paginate flowing lines that overflow a page.
  const pages: ResolvedLine[][] = [];
  for (const pageLines of resolvedPages) {
    let current: ResolvedLine[] = [];
    let y = pageSize.height - margin;
    for (const line of pageLines) {
      const lh = line.fontSize * lineHeightMult;
      if (line.y == null && y - lh < margin && current.length > 0) {
        pages.push(current);
        current = [];
        y = pageSize.height - margin;
      }
      current.push(line);
      if (line.y == null) y -= lh;
    }
    pages.push(current);
  }
  if (pages.length === 0) pages.push([]);

  const objects: Uint8Array[] = [];
  const addObject = (body: string | Uint8Array): number => {
    objects.push(typeof body === "string" ? latin1Bytes(body) : body);
    return objects.length; // 1-based object number
  };

  // Object layout: 1=Catalog, 2=Pages, 3-6=fonts, then per-page pairs, info last.
  const fontDefs = [
    { key: "F1", base: "Helvetica" },
    { key: "F2", base: "Helvetica-Bold" },
    { key: "F3", base: "Helvetica-Oblique" },
    { key: "F4", base: "Helvetica-BoldOblique" },
  ];
  const fontObjNum: Record<string, number> = {};
  // Reserve slots so numbering is stable: catalog(1), pages(2), fonts(3-6).
  objects.push(new Uint8Array(0), new Uint8Array(0));
  for (const fd of fontDefs) {
    fontObjNum[fd.key] = addObject(
      `<< /Type /Font /Subtype /Type1 /BaseFont /${fd.base} /Encoding /WinAnsiEncoding >>`
    );
  }

  const pageObjNums: number[] = [];
  for (const pageLines of pages) {
    const contentParts: string[] = [];
    let y = pageSize.height - margin;
    for (const line of pageLines) {
      const lh = line.fontSize * lineHeightMult;
      const lineY = line.y ?? y - line.fontSize;
      const lineX = line.x ?? margin;
      const [r, g, b] = parseColor(line.color);
      contentParts.push(
        `BT /${fontKey(line)} ${fmtNum(line.fontSize)} Tf ${fmtNum(r)} ${fmtNum(g)} ${fmtNum(b)} rg ` +
          `1 0 0 1 ${fmtNum(lineX)} ${fmtNum(lineY)} Tm (${escapePdfText(line.text)}) Tj ET`
      );
      if (line.y == null) y -= lh;
    }
    const contentText = contentParts.join("\n");
    let streamBytes: Uint8Array;
    let filter = "";
    if (compress) {
      streamBytes = zlibCompress(latin1Bytes(contentText));
      filter = " /Filter /FlateDecode";
    } else {
      streamBytes = latin1Bytes(contentText);
    }
    const header = latin1Bytes(
      `<< /Length ${streamBytes.length}${filter} >>\nstream\n`
    );
    const contentObj = addObject(concatBytes(header, streamBytes, latin1Bytes("\nendstream")));
    const pageObj = addObject(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmtNum(pageSize.width)} ${fmtNum(pageSize.height)}] ` +
        `/Contents ${contentObj} 0 R /Resources << /Font << ${fontDefs
          .map((fd) => `/${fd.key} ${fontObjNum[fd.key]} 0 R`)
          .join(" ")} >> >> >>`
    );
    pageObjNums.push(pageObj);
  }

  const escapeInfo = (s: string): string =>
    sanitizePdfText(s).replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");
  const infoObj = addObject(
    `<< /Title (${escapeInfo(options.title || "")}) /Author (${escapeInfo(options.author || "")}) ` +
      `/Creator (${escapeInfo(options.creator || "officelite")}) /Producer (officelite) >>`
  );

  objects[0] = latin1Bytes("<< /Type /Catalog /Pages 2 0 R >>");
  objects[1] = latin1Bytes(
    `<< /Type /Pages /Kids [${pageObjNums.map((n) => `${n} 0 R`).join(" ")}] /Count ${pageObjNums.length} >>`
  );

  const chunks: Uint8Array[] = [];
  let byteLen = 0;
  const pushChunk = (b: Uint8Array): void => {
    chunks.push(b);
    byteLen += b.length;
  };
  pushChunk(latin1Bytes("%PDF-1.4\n%\xe2\xe3\xcf\xd3\n"));
  const offsets: number[] = [0];
  objects.forEach((body, idx) => {
    offsets[idx + 1] = byteLen;
    pushChunk(latin1Bytes(`${idx + 1} 0 obj\n`));
    pushChunk(body);
    pushChunk(latin1Bytes("\nendobj\n"));
  });
  const xrefStart = byteLen;
  const xrefLines: string[] = [
    "xref",
    `0 ${objects.length + 1}`,
    "0000000000 65535 f ",
  ];
  for (let i = 1; i <= objects.length; i++) {
    xrefLines.push(`${String(offsets[i]).padStart(10, "0")} 00000 n `);
  }
  xrefLines.push(
    "trailer",
    `<< /Size ${objects.length + 1} /Root 1 0 R /Info ${infoObj} 0 R >>`,
    "startxref",
    String(xrefStart),
    "%%EOF",
    ""
  );
  pushChunk(latin1Bytes(xrefLines.join("\n")));
  return concatBytes(...chunks);
}

function concatBytes(...arrs: Uint8Array[]): Uint8Array {
  const total = arrs.reduce((sum, a) => sum + a.length, 0);
  const out = new Uint8Array(total);
  let p = 0;
  for (const a of arrs) {
    out.set(a, p);
    p += a.length;
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* Reading                                                             */
/* ------------------------------------------------------------------ */

function bytesToLatin1(bytes: Uint8Array): string {
  let out = "";
  const CHUNK = 8192;
  for (let i = 0; i < bytes.length; i += CHUNK) {
    out += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  }
  return out;
}

function decodePdfStringLiteral(raw: string): string {
  let out = "";
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (ch !== "\\") {
      out += ch;
      continue;
    }
    const next = raw[++i];
    if (next == null) break;
    switch (next) {
      case "n":
        out += "\n";
        break;
      case "r":
        out += "\r";
        break;
      case "t":
        out += "\t";
        break;
      case "b":
        out += "\b";
        break;
      case "f":
        out += "\f";
        break;
      case "(":
        out += "(";
        break;
      case ")":
        out += ")";
        break;
      case "\\":
        out += "\\";
        break;
      case "\r":
        if (raw[i + 1] === "\n") i++;
        break;
      case "\n":
        break;
      default:
        if (/[0-7]/.test(next)) {
          let octal = next;
          for (let k = 0; k < 2 && /[0-7]/.test(raw[i + 1] || ""); k++) {
            octal += raw[++i];
          }
          out += String.fromCharCode(parseInt(octal, 8) & 0xff);
        } else {
          out += next;
        }
    }
  }
  return out;
}

function hexToBytes(hex: string): number[] {
  const clean = hex.replace(/[\s<>]/g, "");
  const padded = clean.length % 2 === 0 ? clean : clean + "0";
  const bytes: number[] = [];
  for (let i = 0; i < padded.length; i += 2) {
    bytes.push(parseInt(padded.slice(i, i + 2), 16));
  }
  return bytes;
}

function utf16beFromBytes(bytes: number[]): string {
  let out = "";
  for (let i = 0; i + 1 < bytes.length; i += 2) {
    out += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
  }
  if (bytes.length % 2 === 1) out += String.fromCharCode(bytes[bytes.length - 1]);
  return out;
}

function decodePdfHexString(hex: string): string {
  const bytes = hexToBytes(hex);
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    // UTF-16BE with byte-order mark (common for metadata strings).
    return utf16beFromBytes(bytes.slice(2));
  }
  return bytes.map((b) => String.fromCharCode(b)).join("");
}

type PdfCMap = Map<number, string>;

function parseCMap(text: string): PdfCMap {
  const map: PdfCMap = new Map();
  for (const block of text.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
    for (const pair of block[1].matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/g)) {
      map.set(parseInt(pair[1], 16), utf16beFromBytes(hexToBytes(pair[2])));
    }
  }
  for (const block of text.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)) {
    for (const line of block[1].split(/\r?\n/)) {
      const arrayMatch = line.match(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*\[([^\]]*)\]/);
      if (arrayMatch) {
        const lo = parseInt(arrayMatch[1], 16);
        const dsts = [...arrayMatch[3].matchAll(/<([0-9a-fA-F]+)>/g)].map((x) => x[1]);
        dsts.forEach((d, i) => map.set(lo + i, utf16beFromBytes(hexToBytes(d))));
        continue;
      }
      const rangeMatch = line.match(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/);
      if (rangeMatch) {
        const lo = parseInt(rangeMatch[1], 16);
        const hi = parseInt(rangeMatch[2], 16);
        const dst = parseInt(rangeMatch[3], 16);
        let byteLen = Math.max(2, Math.ceil(rangeMatch[3].length / 2));
        if (byteLen % 2 === 1) byteLen++;
        for (let c = lo; c <= hi; c++) {
          const v = dst + (c - lo);
          const bytes: number[] = [];
          for (let shift = (byteLen - 1) * 8; shift >= 0; shift -= 8) {
            bytes.push((v >>> shift) & 0xff);
          }
          map.set(c, utf16beFromBytes(bytes));
        }
      }
    }
  }
  return map;
}

function decodeBytesWithCmap(bytes: number[], cmap: PdfCMap | null): string {
  if (!cmap) return bytes.map((b) => String.fromCharCode(b)).join("");
  let out = "";
  for (let i = 0; i < bytes.length; i += 2) {
    if (i + 1 >= bytes.length) {
      out += String.fromCharCode(bytes[i]);
      break;
    }
    const code = (bytes[i] << 8) | bytes[i + 1];
    const mapped = cmap.get(code);
    if (mapped !== undefined) out += mapped;
    else if (code < 128) out += String.fromCharCode(code);
    else out += String.fromCharCode(bytes[i], bytes[i + 1]);
  }
  return out;
}

function pdfStringTokenText(token: string): string {
  if (token.startsWith("<")) return decodePdfHexString(token);
  return decodePdfStringLiteral(token.slice(1, -1));
}

function pdfStringTokenBytes(token: string): number[] {
  if (token.startsWith("<")) return hexToBytes(token);
  const decoded = decodePdfStringLiteral(token.slice(1, -1));
  const bytes: number[] = [];
  for (let i = 0; i < decoded.length; i++) bytes.push(decoded.charCodeAt(i) & 0xff);
  return bytes;
}

function extractTextFromContent(
  content: string,
  fonts?: Map<string, PdfCMap> | null,
  fallbackCmap?: PdfCMap | null
): string {
  let text = "";
  let currentCmap: PdfCMap | null = fallbackCmap ?? null;
  const tokenRe =
    /\/[A-Za-z0-9]+\s+[\d.]+\s+Tf|\((?:\\.|[^()\\])*\)|<[0-9a-fA-F\s]+>|TJ|Tj|'|\"|\bT\*|\bTd\b|\bTD\b|\bBT\b|\bET\b|\[(?:[^\[\]]|\((?:\\.|[^()\\])*\)|<[0-9a-fA-F\s]+>)*\]/g;
  let match: RegExpExecArray | null;
  let lastWasText = false;
  while ((match = tokenRe.exec(content))) {
    const token = match[0];
    if (token.endsWith("Tf")) {
      const nameMatch = token.match(/^\/([A-Za-z0-9]+)/);
      const name = nameMatch ? nameMatch[1] : "";
      currentCmap = fonts?.get(name) ?? fallbackCmap ?? null;
    } else if (token.startsWith("(") || token.startsWith("<")) {
      text += currentCmap
        ? decodeBytesWithCmap(pdfStringTokenBytes(token), currentCmap)
        : pdfStringTokenText(token);
      lastWasText = true;
    } else if (token === "'" || token === '"') {
      if (!text.endsWith("\n")) text += "\n";
      lastWasText = false;
    } else if (token.startsWith("[")) {
      const strings = token.match(/\((?:\\.|[^()\\])*\)|<[0-9a-fA-F\s]+>/g) || [];
      for (const s of strings) {
        text += currentCmap
          ? decodeBytesWithCmap(pdfStringTokenBytes(s), currentCmap)
          : pdfStringTokenText(s);
      }
      lastWasText = true;
    } else if (token === "T*" || token === "Td" || token === "TD") {
      if (lastWasText && !text.endsWith("\n")) text += "\n";
      lastWasText = false;
    } else if (token === "ET") {
      if (lastWasText && !text.endsWith("\n")) text += "\n";
      lastWasText = false;
    }
  }
  return text.trim();
}

function extractStreams(
  bytes: Uint8Array,
  maxBytes: number
): Map<number, string> {
  // Map object number -> decoded content text (best effort).
  const text = bytesToLatin1(bytes);
  const streams = new Map<number, string>();
  const objRe = /(\d+)\s+0\s+obj/g;
  let m: RegExpExecArray | null;
  const objStarts: Array<{ num: number; start: number }> = [];
  while ((m = objRe.exec(text))) {
    objStarts.push({ num: parseInt(m[1], 10), start: m.index });
  }
  objStarts.forEach((entry, idx) => {
    const end = idx + 1 < objStarts.length ? objStarts[idx + 1].start : text.length;
    const slice = text.slice(entry.start, end);
    const streamIdx = slice.indexOf("stream");
    if (streamIdx === -1) return;
    let dataStart = entry.start + streamIdx + "stream".length;
    if (text[dataStart] === "\r") dataStart++;
    if (text[dataStart] === "\n") dataStart++;
    const endIdx = text.indexOf("endstream", dataStart);
    if (endIdx === -1) return;
    let dataEnd = endIdx;
    if (text[dataEnd - 1] === "\n") dataEnd--;
    if (text[dataEnd - 1] === "\r") dataEnd--;
    const rawBytes = bytes.subarray(dataStart, dataEnd);
    const dict = slice.slice(0, streamIdx);
    let contentBytes: Uint8Array = rawBytes;
    if (/FlateDecode/.test(dict)) {
      try {
        // Skip the 2-byte zlib header; trailing Adler-32 is ignored by inflate.
        contentBytes = inflate(rawBytes.subarray(2), { maxBytes });
      } catch {
        try {
          contentBytes = inflate(rawBytes, { maxBytes });
        } catch {
          contentBytes = rawBytes;
        }
      }
    }
    streams.set(entry.num, bytesToLatin1(contentBytes));
  });
  return streams;
}

/**
 * Decode compressed object streams (/Type /ObjStm) into a map of
 * object number -> body text, so objects stored there (pages, fonts,
 * annotations) are visible to the same regex scans as plain objects.
 */
function parseObjectStreams(bytes: Uint8Array, maxBytes: number): Map<number, string> {
  const text = bytesToLatin1(bytes);
  const objects = new Map<number, string>();
  const objRe = /(\d+)\s+(\d+)\s+obj/g;
  let m: RegExpExecArray | null;
  const starts: Array<{ start: number }> = [];
  while ((m = objRe.exec(text))) starts.push({ start: m.index });
  for (let i = 0; i < starts.length; i++) {
    const start = starts[i].start;
    const end = i + 1 < starts.length ? starts[i + 1].start : text.length;
    const slice = text.slice(start, end);
    const streamIdx = slice.indexOf("stream");
    if (streamIdx === -1) continue;
    const dict = slice.slice(0, streamIdx);
    if (!/\/Type\s*\/ObjStm\b/.test(dict)) continue;
    const count = intField(dict, "N") ?? 0;
    const first = intField(dict, "First") ?? 0;
    if (count <= 0 || first <= 0) continue;
    let dataStart = start + streamIdx + "stream".length;
    if (text[dataStart] === "\r") dataStart++;
    if (text[dataStart] === "\n") dataStart++;
    const endIdx = text.indexOf("endstream", dataStart);
    if (endIdx === -1) continue;
    let dataEnd = endIdx;
    if (text[dataEnd - 1] === "\n") dataEnd--;
    if (text[dataEnd - 1] === "\r") dataEnd--;
    const raw = bytes.subarray(dataStart, dataEnd);
    let decoded: Uint8Array = raw;
    if (/FlateDecode/.test(dict)) {
      try {
        decoded = inflate(raw.subarray(2), { maxBytes });
      } catch {
        try {
          decoded = inflate(raw, { maxBytes });
        } catch {
          continue;
        }
      }
    }
    const body = bytesToLatin1(decoded);
    if (first >= body.length) continue;
    const pairs = [...body.slice(0, first).matchAll(/(\d+)\s+(\d+)/g)]
      .slice(0, count)
      .map((x) => ({ num: parseInt(x[1], 10), off: parseInt(x[2], 10) }))
      .sort((a, b) => a.off - b.off);
    pairs.forEach((pair, j) => {
      const s = first + pair.off;
      const e = j + 1 < pairs.length ? first + pairs[j + 1].off : body.length;
      if (s >= 0 && e > s && s < body.length) objects.set(pair.num, body.slice(s, Math.min(e, body.length)));
    });
  }
  return objects;
}

function intField(dict: string, name: string): number | undefined {
  const m = dict.match(new RegExp(`/\\b${name}\\s+(-?\\d+)`));
  if (!m) return undefined;
  const n = parseInt(m[1], 10);
  return Number.isFinite(n) ? n : undefined;
}

function nameField(dict: string, name: string): string | undefined {
  const m = dict.match(new RegExp(`/${name}\\s*(?:\\[\\s*)?\\/([A-Za-z0-9]+)`));
  return m ? m[1] : undefined;
}

function extractPdfImages(latin: string): PdfImageInfo[] {
  const images: PdfImageInfo[] = [];
  const objRe = /(\d+)\s+0\s+obj/g;
  let m: RegExpExecArray | null;
  while ((m = objRe.exec(latin))) {
    const dictEnd = latin.indexOf(">>", m.index);
    if (dictEnd === -1) continue;
    const dict = latin.slice(m.index, dictEnd);
    if (!/\/Subtype\s*\/Image\b/.test(dict)) continue;
    const info: PdfImageInfo = { object: parseInt(m[1], 10) };
    const width = intField(dict, "Width");
    if (width !== undefined) info.width = width;
    const height = intField(dict, "Height");
    if (height !== undefined) info.height = height;
    const colorSpace = nameField(dict, "ColorSpace");
    if (colorSpace) info.colorSpace = colorSpace;
    const bits = intField(dict, "BitsPerComponent");
    if (bits !== undefined) info.bitsPerComponent = bits;
    const filter = nameField(dict, "Filter");
    if (filter) info.filter = filter;
    images.push(info);
  }
  return images;
}

function pdfDictString(dict: string, name: string): string | undefined {
  const literal = dict.match(new RegExp(`/${name}\\s*\\(((?:\\\\.|[^()\\\\])*)\\)`));
  if (literal) return decodePdfStringLiteral(literal[1]);
  const hex = dict.match(new RegExp(`/${name}\\s*<([0-9a-fA-F\\s]+)>`));
  if (hex) return decodePdfHexString(hex[1]);
  return undefined;
}

const ANNOT_SUBTYPES = new Set([
  "Text", "Link", "FreeText", "Line", "Square", "Circle", "Polygon", "PolyLine",
  "Highlight", "Underline", "Squiggly", "StrikeOut", "Stamp", "Caret", "Ink",
  "Popup", "FileAttachment", "Sound", "Movie", "Widget", "Screen", "PrinterMark",
  "TrapNet", "Watermark", "3D", "Redact", "Projection", "RichMedia",
]);

function extractPdfAnnotations(latin: string): PdfAnnotation[] {
  const annotations: PdfAnnotation[] = [];
  const objRe = /(\d+)\s+0\s+obj([\s\S]*?)endobj/g;
  let m: RegExpExecArray | null;
  while ((m = objRe.exec(latin))) {
    const body = m[2];
    const subtypeMatch = body.match(/\/Subtype\s*\/([A-Za-z0-9]+)/);
    if (!subtypeMatch || !ANNOT_SUBTYPES.has(subtypeMatch[1])) continue;
    if (!/\/Type\s*\/Annot\b/.test(body) && !/\/Contents\b/.test(body) && subtypeMatch[1] !== "Link") {
      continue;
    }
    const annotation: PdfAnnotation = {
      object: parseInt(m[1], 10),
      type: subtypeMatch[1],
    };
    const contents = pdfDictString(body, "Contents");
    if (contents) annotation.contents = contents;
    const title = pdfDictString(body, "Title");
    if (title) annotation.title = title;
    annotations.push(annotation);
  }
  return annotations;
}

/** Extract AcroForm fields: dictionaries carrying a partial name (/T). */
function extractPdfFormFields(latin: string): PdfFormField[] {
  const fields: PdfFormField[] = [];
  const objRe = /(\d+)\s+0\s+obj([\s\S]*?)endobj/g;
  let m: RegExpExecArray | null;
  while ((m = objRe.exec(latin))) {
    const body = m[2];
    const name = pdfDictString(body, "T");
    if (name === undefined) continue;
    const type = body.match(/\/FT\s*\/([A-Za-z0-9]+)/)?.[1] ?? "unknown";
    const field: PdfFormField = { object: parseInt(m[1], 10), name, type };
    const valueText = pdfDictString(body, "V");
    if (valueText !== undefined) {
      field.value = valueText;
    } else {
      const nameVal = body.match(/\/V\s*\/([^\s/<>\[\]()]+)/)?.[1];
      const numVal = body.match(/\/V\s*(-?\d+(?:\.\d+)?)(?![\d.])/);
      const boolVal = body.match(/\/V\s*(true|false)\b/);
      const arrMatch = body.match(/\/V\s*\[((?:[^\[\]]|\([^()]*\))*\]\s*)/);
      if (nameVal !== undefined) field.value = nameVal;
      else if (boolVal) field.value = boolVal[1] === "true";
      else if (numVal) field.value = parseFloat(numVal[1]);
      else if (arrMatch) {
        const items: string[] = [];
        const tokRe = /\(((?:\\.|[^()\\])*)\)|<([0-9a-fA-F\s]+)>/g;
        let t: RegExpExecArray | null;
        while ((t = tokRe.exec(arrMatch[1]))) {
          items.push(t[1] !== undefined ? decodePdfStringLiteral(t[1]) : decodePdfHexString(t[2]));
        }
        if (items.length > 0) field.value = items;
      }
    }
    fields.push(field);
  }
  return fields;
}

function buildFontCmaps(latin: string, streams: Map<number, string>): Map<number, PdfCMap> {
  const byFont = new Map<number, PdfCMap>();
  const objRe = /(\d+)\s+0\s+obj([\s\S]*?)endobj/g;
  let m: RegExpExecArray | null;
  while ((m = objRe.exec(latin))) {
    const tu = m[2].match(/\/ToUnicode\s+(\d+)\s+0\s+R/);
    if (!tu) continue;
    const cmapText = streams.get(parseInt(tu[1], 10));
    if (cmapText && cmapText.includes("beginbf")) {
      byFont.set(parseInt(m[1], 10), parseCMap(cmapText));
    }
  }
  return byFont;
}

function pageFontMaps(
  pageBody: string,
  objBody: (num: number) => string,
  cmapByFont: Map<number, PdfCMap>
): Map<string, PdfCMap> {
  const fonts = new Map<string, PdfCMap>();
  if (cmapByFont.size === 0) return fonts;
  let fontDictText = "";
  const inline = pageBody.match(/\/Font\s*<<([\s\S]*?)>>/);
  const indirect = pageBody.match(/\/Font\s+(\d+)\s+0\s+R/);
  if (inline) {
    fontDictText = inline[1];
  } else if (indirect) {
    const body = objBody(parseInt(indirect[1], 10));
    const dictMatch = body.match(/<<([\s\S]*?)>>/);
    fontDictText = dictMatch ? dictMatch[1] : body;
  }
  if (!fontDictText) return fonts;
  for (const m of fontDictText.matchAll(/\/([A-Za-z0-9]+)\s+(\d+)\s+0\s+R/g)) {
    const cmap = cmapByFont.get(parseInt(m[2], 10));
    if (cmap) fonts.set(m[1], cmap);
  }
  return fonts;
}

/**
 * Extract text from a PDF (best effort).
 */
export async function readPdf(
  input: BytesInput | Blob,
  options: PdfReadOptions = {}
): Promise<PdfDocument> {
  const bytes = await toBytesAsync(input);
  const head = bytesToLatin1(bytes.subarray(0, Math.min(1024, bytes.length)));
  if (!head.includes("%PDF")) throw new Error("pdf.read: not a PDF file (%PDF header missing)");
  const maxBytes = options.maxBytes ?? 64 * 1024 * 1024;
  const streams = extractStreams(bytes, maxBytes);
  // Objects inside compressed object streams are invisible in the raw
  // text; append them as synthetic plain objects so every scan below
  // (Pages/Kids, page bodies, fonts, annotations) sees them too.
  const compressed = parseObjectStreams(bytes, maxBytes);
  const synthetic = [...compressed.entries()]
    .map(([num, body]) => `${num} 0 obj\n${body}\nendobj`)
    .join("\n");
  const latin = bytesToLatin1(bytes) + (synthetic ? `\n${synthetic}\n` : "");
  // Encrypted files scramble strings/streams; refuse loudly instead of
  // returning gibberish. Only trailer / xref-stream dictionaries count,
  // so the literal text "/Encrypt …" inside page content cannot trip it.
  const encryptRe = /\/Encrypt\s+\d+\s+\d+\s+R/;
  const trailerIdx = latin.lastIndexOf("trailer");
  const inTrailer = trailerIdx !== -1 && encryptRe.test(latin.slice(trailerIdx));
  const inXrefStream =
    !inTrailer &&
    [...latin.matchAll(/<<[^>]*>>\s*stream/g)].some((m) => encryptRe.test(m[0]));
  if (inTrailer || inXrefStream) {
    throw new Error("pdf.read: encrypted PDFs are not supported (decrypt the file first)");
  }

  // Order pages by the Pages object's Kids list when available.
  const pages: string[] = [];
  const pagesMatch = latin.match(/\/Type\s*\/Pages[\s\S]*?\/Kids\s*\[([^\]]*)\]/);
  const pageObjNums: number[] = [];
  if (pagesMatch) {
    const kidRe = /(\d+)\s+0\s+R/g;
    let km: RegExpExecArray | null;
    while ((km = kidRe.exec(pagesMatch[1]))) pageObjNums.push(parseInt(km[1], 10));
  }

  const objBody = (num: number): string => {
    const re = new RegExp(`(?:^|\\n)${num}\\s+0\\s+obj([\\s\\S]*?)endobj`);
    const mm = latin.match(re);
    return mm ? mm[1] : "";
  };

  const cmapByFont = buildFontCmaps(latin, streams);
  const distinctCmaps = new Set(cmapByFont.values());
  const fallbackCmap = distinctCmaps.size === 1 ? [...distinctCmaps][0] : null;

  if (pageObjNums.length > 0) {
    for (const pageNum of pageObjNums) {
      const body = objBody(pageNum);
      const contentsRefs = [...body.matchAll(/\/Contents\s+(\d+)\s+0\s+R/g)].map((x) =>
        parseInt(x[1], 10)
      );
      const arrayMatch = body.match(/\/Contents\s*\[([^\]]*)\]/);
      if (arrayMatch) {
        const arrRe = /(\d+)\s+0\s+R/g;
        let am: RegExpExecArray | null;
        while ((am = arrRe.exec(arrayMatch[1]))) contentsRefs.push(parseInt(am[1], 10));
      }
      const fontMaps = pageFontMaps(body, objBody, cmapByFont);
      const pageText = contentsRefs
        .map((ref) => streams.get(ref) || "")
        .map((content) => extractTextFromContent(content, fontMaps, fallbackCmap))
        .filter((t) => t !== "")
        .join("\n");
      pages.push(pageText);
    }
  } else {
    for (const content of streams.values()) {
      const t = extractTextFromContent(content, null, fallbackCmap);
      if (t !== "") pages.push(t);
    }
  }

  return {
    text: pages.join("\n\n"),
    pages,
    images: extractPdfImages(latin),
    annotations: extractPdfAnnotations(latin),
    fields: extractPdfFormFields(latin),
  };
}

/** Extract plain text from a PDF. */
export async function pdfToText(
  input: BytesInput | Blob,
  options: PdfReadOptions = {}
): Promise<string> {
  const doc = await readPdf(input, options);
  return doc.text;
}

export const pdf = {
  write: writePdf,
  read: readPdf,
  toText: pdfToText,
};

export default pdf;
