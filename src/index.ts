/**
 * officelite — lightweight zero-dependency office file toolkit.
 *
 * One unified API over XLSX, CSV/TSV, DOCX, PPTX, PDF, XML, JSON,
 * images (PNG/SVG/JPEG) and compression (ZIP/gzip):
 *
 *   import { parse, stringify, convert, xlsx, csv } from "@officelite/officelite";
 *   const wb = await parse(arrayBuffer);                 // auto-detect
 *   const buf = await stringify(rows, { format: "xlsx" });
 *   const md = await convert(docxBytes, { to: "md" });
 *
 * Every format is also available as a namespace (xlsx.write, docx.read,
 * csv.parse, ...). Behaviour is customisable per call, globally via
 * configure(), through hooks/partials in writers, and by registering
 * or overriding formats with registerFormat().
 */
import {
  zipRead,
  zipReadFiltered,
  zipWrite,
  zipListNames,
  zipReadEntryText,
  inflate,
  deflateCompress,
  zlibCompress,
  gzipCompress,
  gunzipDecompress,
  crc32,
  adler32,
  decodeTextBytes,
  toBytes,
  type BytesInput,
} from "./zip.js";
import {
  parseXml,
  nodeToString,
  escapeXml,
  escapeAttr,
  localName,
  textContent,
  childrenOf,
  type XmlNode,
} from "./xml.js";
import {
  toBytesAsync,
  toTextAsync,
  downloadFile,
  saveFile,
  readFileBytes,
  isPlainObject,
} from "./utils.js";
import { parseCsv, parseCsvAsync, parseCsvStream, stringifyCsv } from "./csv.js";
import { writeXlsx, writeXlsxAsync, readXlsx, rowsToObjects } from "./xlsx.js";
import {
  writeDocx,
  readDocx,
  docxToHtml,
  docxToMarkdown,
  docxToText,
  type DocxDocument,
} from "./docx.js";
import { writePptx, readPptx, pptxToText } from "./pptx.js";
import { writePdf, readPdf, pdfToText } from "./pdf.js";
import { writeOds, readOds, writeExcelXml, readExcelXml } from "./ods.js";
import {
  decodePng,
  encodePng,
  decodeJpeg,
  encodeJpeg,
  decodeBmp,
  decodeImage,
  encodeImage,
  convertImage,
  parseSvg,
  writeSvg,
  svgTable,
  imageInfo,
  sniffImageFormat,
  resizeImage,
  decodeGif,
  type ImageDataLike,
  type ConvertImageOptions,
} from "./image.js";

export const version = "__VERSION__";

/* ------------------------------------------------------------------ */
/* Global configuration                                                */
/* ------------------------------------------------------------------ */

let globalConfig: Record<string, unknown> = {};

function cloneConfigValue(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(cloneConfigValue);
  if (isPlainObject(value)) {
    const out: Record<string, unknown> = {};
    for (const [key, entry] of Object.entries(value)) out[key] = cloneConfigValue(entry);
    return out;
  }
  return value;
}

function mergeConfigInto(target: Record<string, unknown>, source: Record<string, unknown>): void {
  for (const [key, value] of Object.entries(source)) {
    const existing = target[key];
    if (isPlainObject(existing) && isPlainObject(value)) {
      mergeConfigInto(existing as Record<string, unknown>, value as Record<string, unknown>);
    } else {
      target[key] = cloneConfigValue(value);
    }
  }
}

export function configure(defaults: Record<string, unknown>): Record<string, unknown> {
  // Deep-merge so setting one format option does not wipe sibling options
  // configured earlier (e.g. xlsx.creator survives a later xlsx.title).
  if (defaults) mergeConfigInto(globalConfig, defaults);
  return getConfig();
}

export function getConfig(): Record<string, unknown> {
  return cloneConfigValue(globalConfig) as Record<string, unknown>;
}

/** Clears every default set with configure(), returning the empty config. */
export function resetConfig(): Record<string, unknown> {
  globalConfig = {};
  return getConfig();
}

function withConfig<T extends Record<string, unknown>>(
  options: T | undefined,
  format?: string
): Record<string, unknown> {
  const merged = cloneConfigValue(globalConfig) as Record<string, unknown>;
  if (format && isPlainObject(globalConfig[format])) {
    for (const [key, value] of Object.entries(globalConfig[format] as Record<string, unknown>)) {
      merged[key] = cloneConfigValue(value);
    }
  }
  return { ...merged, ...(options || {}) };
}

/* ------------------------------------------------------------------ */
/* Format registry (extensible / overridable)                          */
/* ------------------------------------------------------------------ */

export interface FormatHandler {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  parse: (input: any, options?: Record<string, any>) => Promise<any> | any;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  stringify: (data: any, options?: Record<string, any>) => Promise<any> | any;
  extensions?: string[];
  sniff?: (bytes: Uint8Array) => boolean;
}

const formatRegistry = new Map<string, FormatHandler>();

/** Restore built-in format handlers that were overridden or unregistered. */
export function resetFormats(): void {
  registerBuiltins();
}

export function registerFormat(name: string, handler: FormatHandler): void {
  if (!name || typeof name !== "string") throw new TypeError("registerFormat: name is required");
  if (!handler || typeof handler.parse !== "function" || typeof handler.stringify !== "function") {
    throw new TypeError("registerFormat: handler needs parse and stringify functions");
  }
  const normalized: FormatHandler = handler.extensions
    ? {
        ...handler,
        extensions: handler.extensions.map((ext) =>
          String(ext).toLowerCase().replace(/^\./, "")
        ),
      }
    : handler;
  formatRegistry.set(name.toLowerCase(), normalized);
}

export function unregisterFormat(name: string): boolean {
  return formatRegistry.delete(String(name).toLowerCase());
}

export function listFormats(): string[] {
  return [...formatRegistry.keys()];
}

export function getFormat(name: string): FormatHandler | undefined {
  return formatRegistry.get(String(name).toLowerCase());
}

function extensionToFormat(ext: string): string | null {
  const e = ext.toLowerCase().replace(/^\./, "");
  for (const [name, handler] of formatRegistry.entries()) {
    if (handler.extensions?.includes(e)) return name;
  }
  const builtin: Record<string, string> = {
    xls: "legacy-office",
    doc: "legacy-office",
    ppt: "legacy-office",
    xlsm: "xlsx",
    jpeg: "jpg",
    gz: "gzip",
    deflate: "deflate",
    md: "markdown",
    txt: "text",
    html: "html",
    htm: "html",
  };
  return builtin[e] || null;
}

export function formatFromFilename(filename: string): string | null {
  const base = String(filename).split(/[\\/]/).pop() || "";
  const dot = base.lastIndexOf(".");
  if (dot <= 0) return null;
  return extensionToFormat(base.slice(dot + 1));
}

/* ------------------------------------------------------------------ */
/* XML data helpers                                                    */
/* ------------------------------------------------------------------ */

function xmlTagName(key: string): string {
  let tag = String(key).replace(/[^A-Za-z0-9_.-]/g, "_");
  if (!/^[A-Za-z_]/.test(tag)) tag = `f_${tag}`;
  return tag || "field";
}

function xmlCellText(value: unknown): string {
  if (value == null) return "";
  if (value instanceof Date) return value.toISOString();
  return String(value);
}

function xmlFieldXml(tag: string, value: unknown): string {
  if (Array.isArray(value)) {
    return value.map((entry) => xmlFieldXml(tag, entry)).join("");
  }
  if (isPlainObject(value)) {
    const inner = Object.entries(value)
      .map(([k, v]) => xmlFieldXml(xmlTagName(k), v))
      .join("");
    return `<${tag}>${inner}</${tag}>`;
  }
  return `<${tag}>${escapeXml(xmlCellText(value))}</${tag}>`;
}

export function xmlFromData(
  data: unknown,
  options: { rootTag?: string; rowTag?: string } = {}
): string {
  const rootTag = xmlTagName(options.rootTag || "root");
  const rowTag = xmlTagName(options.rowTag || "row");
  let inner = "";
  if (typeof data === "string") {
    inner = escapeXml(data);
  } else if (Array.isArray(data)) {
    const isObjects =
      data.length > 0 &&
      data[0] != null &&
      typeof data[0] === "object" &&
      !Array.isArray(data[0]);
    inner = data
      .map((row) => {
        if (isObjects) {
          const obj = row as Record<string, unknown>;
          const fields = Object.entries(obj)
            .map(([k, v]) => xmlFieldXml(xmlTagName(k), v))
            .join("");
          return `<${rowTag}>${fields}</${rowTag}>`;
        }
        const cells = (row as unknown[])
          .map((v, i) => xmlFieldXml(`c${i + 1}`, v))
          .join("");
        return `<${rowTag}>${cells}</${rowTag}>`;
      })
      .join("");
  } else if (isPlainObject(data)) {
    inner = Object.entries(data)
      .map(([k, v]) => xmlFieldXml(xmlTagName(k), v))
      .join("");
  } else if (data != null) {
    inner = escapeXml(xmlCellText(data));
  }
  return `<?xml version="1.0" encoding="UTF-8"?>\n<${rootTag}>${inner}</${rootTag}>`;
}

function xmlValue(root: XmlNode): unknown {
  // Iterative post-order walk so deep documents cannot overflow the stack.
  // When sibling elements share a local name but different qualified tags
  // (e.g. a:item and b:item), the qualified tag is used as the key so the
  // two values are not merged into one array.
  const compute = (node: XmlNode, childValues: Map<XmlNode, unknown>): unknown => {
    const attrEntries = Object.entries(node.attrs).filter(
      ([k]) => node.tag !== k && !k.includes(":")
    );
    if (node.children.length === 0 && attrEntries.length === 0) {
      return node.text;
    }
    const obj: Record<string, unknown> = {};
    for (const [k, v] of attrEntries) obj[`@${k}`] = v;
    if (node.text.trim() !== "") obj["#text"] = node.text;
    const tagsByLocal = new Map<string, Set<string>>();
    for (const c of node.children) {
      const set = tagsByLocal.get(c.local) || new Set<string>();
      set.add(c.tag);
      tagsByLocal.set(c.local, set);
    }
    for (const c of node.children) {
      const key = (tagsByLocal.get(c.local)?.size ?? 0) > 1 ? c.tag : c.local;
      const value = childValues.get(c);
      if (key in obj) {
        const existing = obj[key];
        obj[key] = Array.isArray(existing) ? [...existing, value] : [existing, value];
      } else {
        obj[key] = value;
      }
    }
    return obj;
  };
  const results = new Map<XmlNode, unknown>();
  const stack: Array<{ node: XmlNode; visited: boolean }> = [{ node: root, visited: false }];
  while (stack.length > 0) {
    const frame = stack.pop() as { node: XmlNode; visited: boolean };
    if (!frame.visited) {
      stack.push({ node: frame.node, visited: true });
      for (let i = frame.node.children.length - 1; i >= 0; i--) {
        stack.push({ node: frame.node.children[i], visited: false });
      }
    } else {
      results.set(frame.node, compute(frame.node, results));
    }
  }
  return results.get(root);
}

export function xmlNodeToObject(node: XmlNode): Record<string, unknown> {
  const value = xmlValue(node);
  if (isPlainObject(value)) return value as Record<string, unknown>;
  return { [node.local]: value };
}

function rowsFromXml(node: XmlNode): unknown[][] {
  const groups = new Map<string, XmlNode[]>();
  for (const c of node.children) {
    const list = groups.get(c.local) || [];
    list.push(c);
    groups.set(c.local, list);
  }
  let bestGroup: XmlNode[] = [];
  for (const list of groups.values()) {
    if (list.length > bestGroup.length) bestGroup = list;
  }
  if (bestGroup.length === 0) {
    return textContent(node).trim() === "" ? [] : [[textContent(node).trim()]];
  }
  const fields: string[] = [];
  for (const row of bestGroup) {
    for (const c of row.children) {
      if (!fields.includes(c.local)) fields.push(c.local);
    }
  }
  if (fields.length === 0) {
    return bestGroup.map((r) => [textContent(r).trim()]);
  }
  return [
    fields,
    ...bestGroup.map((row) =>
      fields.map((f) => {
        const cell = row.children.find((c) => c.local === f);
        return cell ? textContent(cell) : "";
      })
    ),
  ];
}

/* ------------------------------------------------------------------ */
/* Built-in format handlers                                            */
/* ------------------------------------------------------------------ */

function registerBuiltins(): void {
  const imageHandler = (format: string): FormatHandler => ({
    parse: async (input: unknown, options?: Record<string, unknown>) => {
      if (options?.infoOnly) {
        const bytes = await toBytesAsync(input);
        return imageInfo(bytes);
      }
      if (format === "svg") {
        const text = await toTextAsync(input);
        return parseSvg(text);
      }
      if (format === "png") {
        const bytes = await toBytesAsync(input);
        return decodePng(bytes);
      }
      return decodeImage(input as BytesInput | Blob);
    },
    stringify: async (data: unknown, options?: Record<string, unknown>) => {
      if (format === "svg") {
        if (typeof data === "string") return data;
        if (isPlainObject(data) && Array.isArray((data as { shapes?: unknown }).shapes)) {
          return writeSvg(data as Parameters<typeof writeSvg>[0]);
        }
        if (Array.isArray(data)) return svgTable(data as unknown[][]);
        if (
          isPlainObject(data) &&
          typeof (data as unknown as ImageDataLike).width === "number" &&
          (data as unknown as ImageDataLike).data instanceof Uint8Array
        ) {
          return encodeImage(data as unknown as ImageDataLike, { format: "svg" });
        }
        throw new Error("stringify svg: expected a string, {width,height,shapes}, rows, or image data");
      }
      if (format === "png") {
        if (!isPlainObject(data) || !(data as unknown as ImageDataLike).data) {
          throw new Error("stringify png: expected {width, height, data} RGBA image");
        }
        return encodePng(data as unknown as ImageDataLike);
      }
      // jpg/gif/webp: decode pixels then encode via canvas-capable encoder
      const pixelData = data as unknown as ImageDataLike;
      return encodeImage(pixelData, { format, quality: options?.quality as number | undefined });
    },
    extensions:
      format === "jpg"
        ? ["jpg", "jpeg"]
        : [format],
    sniff: (bytes: Uint8Array) => sniffImageFormat(bytes) === (format === "jpg" ? "jpg" : format),
  });

  registerFormat("xlsx", {
    parse: (input, options) => readXlsx(input as BytesInput | Blob, options),
    stringify: (data, options) => writeXlsx(data, options),
    extensions: ["xlsx"],
  });
  registerFormat("csv", {
    parse: async (input, options) => parseCsv(await toTextAsync(input), options),
    stringify: (data, options) => stringifyCsv(data as unknown[], options),
    extensions: ["csv"],
  });
  registerFormat("tsv", {
    parse: async (input, options) =>
      parseCsv(await toTextAsync(input), { delimiter: "\t", ...(options || {}) }),
    stringify: (data, options) =>
      stringifyCsv(data as unknown[], { delimiter: "\t", ...(options || {}) }),
    extensions: ["tsv"],
  });
  registerFormat("json", {
    parse: async (input) => JSON.parse(await toTextAsync(input)) as unknown,
    stringify: (data, options) =>
      JSON.stringify(data, null, options?.space != null ? (options.space as number) : options?.pretty ? 2 : undefined),
    extensions: ["json"],
  });
  registerFormat("docx", {
    parse: (input, options) => readDocx(input as BytesInput | Blob, options),
    stringify: (data, options) => writeDocx(data, options),
    extensions: ["docx"],
  });
  registerFormat("pptx", {
    parse: (input, options) => readPptx(input as BytesInput | Blob, options),
    stringify: (data, options) => writePptx(data, options),
    extensions: ["pptx"],
  });
  registerFormat("pdf", {
    parse: (input, options) => readPdf(input as BytesInput | Blob, options),
    stringify: (data, options) => writePdf(data as string, options),
    extensions: ["pdf"],
  });
  registerFormat("xml", {
    parse: async (input) => parseXml(await toTextAsync(input)),
    stringify: (data, options) => {
      if (typeof data === "string") return data;
      if (isPlainObject(data) && typeof (data as unknown as XmlNode).tag === "string" && Array.isArray((data as unknown as XmlNode).children)) {
        return nodeToString(data as unknown as XmlNode);
      }
      return xmlFromData(data, options);
    },
    extensions: ["xml"],
  });
  registerFormat("text", {
    parse: async (input) => toTextAsync(input),
    stringify: (data, options) => textFromModel(data, String(options?.from || "json"), options || {}),
    extensions: ["txt", "text"],
  });
  registerFormat("markdown", {
    parse: async (input) => toTextAsync(input),
    stringify: async (data, options) => markdownFromData(data, options || {}),
    extensions: ["md", "markdown"],
  });
  registerFormat("html", {
    parse: async (input) => toTextAsync(input),
    stringify: async (data, options) => htmlFromData(data, options || {}),
    extensions: ["html", "htm"],
  });
  registerFormat("bmp", imageHandler("bmp"));
  registerFormat("png", imageHandler("png"));
  registerFormat("jpg", imageHandler("jpg"));
  registerFormat("gif", imageHandler("gif"));
  registerFormat("webp", imageHandler("webp"));
  registerFormat("svg", imageHandler("svg"));
  registerFormat("ods", {
    parse: (input, options) => readOds(input as BytesInput | Blob, options),
    stringify: (data, options) => writeOds(data, options),
    extensions: ["ods"],
  });
  registerFormat("excel-xml", {
    parse: (input, options) => readExcelXml(input as BytesInput | Blob, options),
    stringify: (data, options) => writeExcelXml(data, options),
    extensions: [],
  });
  registerFormat("legacy-office", {
    parse: async () => {
      throw new Error(
        "Legacy binary Office formats (.doc/.xls/.ppt, 97-2003) are not supported. " +
          "Convert the file to DOCX/XLSX/PPTX with Microsoft Office or LibreOffice, then parse the converted file."
      );
    },
    stringify: async () => {
      throw new Error("Legacy binary Office formats (.doc/.xls/.ppt) cannot be written. Use docx/xlsx/pptx instead.");
    },
    extensions: ["xls", "doc", "ppt"],
  });
  registerFormat("gzip", {
    parse: async (input, options) =>
      gunzipDecompress(await toBytesAsync(input), options as { maxBytes?: number }),
    stringify: async (data) => gzipCompress(await toBytesAsync(data)),
    extensions: ["gz"],
  });
  registerFormat("deflate", {
    parse: async (input, options) => inflate(await toBytesAsync(input), options as { maxBytes?: number }),
    stringify: async (data) => deflateCompress(await toBytesAsync(data)),
    extensions: ["deflate"],
  });
  registerFormat("zlib", {
    parse: async (input, options) => {
      const bytes = await toBytesAsync(input);
      try {
        return inflate(bytes.subarray(2), options as { maxBytes?: number });
      } catch {
        return inflate(bytes, options as { maxBytes?: number });
      }
    },
    stringify: async (data) => zlibCompress(await toBytesAsync(data)),
    extensions: ["zlib", "zz"],
  });
  registerFormat("zip", {
    parse: async (input, options) =>
      zipRead(await toBytesAsync(input), {
        maxUncompressedBytes: options?.maxUncompressedBytes as number | undefined,
        maxEntries: options?.maxEntries as number | undefined,
      }),
    stringify: (data, options) => {
      const parts = zipPartsFromData(data);
      return zipWrite(parts, options);
    },
    extensions: ["zip"],
  });
}

function zipPartsFromData(data: unknown): Array<{ name: string; data: BytesInput }> {
  if (Array.isArray(data)) return data as Array<{ name: string; data: BytesInput }>;
  if (data instanceof Map) {
    return [...data.entries()].map(([name, content]) => ({
      name: String(name),
      data: content as BytesInput,
    }));
  }
  if (isPlainObject(data)) {
    return Object.entries(data).map(([name, content]) => ({
      name,
      data: content as BytesInput,
    }));
  }
  throw new Error("stringify zip: expected an array of parts, a Map, or a name->content object");
}

registerBuiltins();

/* ------------------------------------------------------------------ */
/* Detection                                                           */
/* ------------------------------------------------------------------ */

export interface ParseOptions {
  format?: string;
  meta?: boolean;
  [key: string]: unknown;
}

export interface StringifyOptions {
  format?: string;
  [key: string]: unknown;
}

/** Detect the format of bytes/text/Blob by magic numbers and content. */
export async function detectFormat(input: BytesInput | Blob): Promise<string> {
  const bytes = await toBytesAsync(input);
  if (bytes.length >= 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) {
    return "pdf";
  }
  if (bytes.length >= 2 && bytes[0] === 0x1f && bytes[1] === 0x8b) return "gzip";
  const imageFormat = sniffImageFormat(bytes);
  if (imageFormat) return imageFormat === "jpg" ? "jpg" : imageFormat;
  // OLE Compound File magic: legacy binary .doc/.xls/.ppt (1997-2003).
  if (
    bytes.length >= 4 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0
  ) {
    return "legacy-office";
  }
  if (bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b) {
    try {
      // Names only: detection must not inflate every entry, and the
      // format reader would decompress the archive again right after.
      const names = zipListNames(bytes);
      if (names.some((n: string) => n === "xl/workbook.xml")) return "xlsx";
      if (names.some((n: string) => n === "word/document.xml")) return "docx";
      if (names.some((n: string) => n === "ppt/presentation.xml")) return "pptx";
      if (names.includes("content.xml")) {
        const content = zipReadEntryText(bytes, "content.xml") || "";
        if (content.includes("office:spreadsheet")) return "ods";
      }
      return "zip";
    } catch {
      return "zip";
    }
  }
  const sample = bytes.subarray(0, Math.min(bytes.length, 65536));
  const text = decodeTextBytes(sample);
  const trimmed = text.trim();
  if (trimmed.includes("schemas-microsoft-com:office:spreadsheet")) return "excel-xml";
  if (trimmed.startsWith("<")) {
    if (/<svg[\s>]/i.test(trimmed.slice(0, 2048))) return "svg";
    return "xml";
  }
  if (trimmed.startsWith("{") || trimmed.startsWith("[")) {
    try {
      JSON.parse(text);
      return "json";
    } catch {
      // A truncated sample of a large JSON document also fails to parse;
      // the leading bracket still identifies it as JSON, not CSV.
      return bytes.length > sample.length ? "json" : "csv";
    }
  }
  return "csv";
}

/* ------------------------------------------------------------------ */
/* parse / stringify                                                   */
/* ------------------------------------------------------------------ */

/**
 * Parse input (bytes, string, or Blob) into a format-specific model.
 * Format is auto-detected unless options.format is given.
 * Pass { meta: true } to also receive the detected format.
 */
function normalizeFormatName(name: string): string {
  const format = String(name).toLowerCase();
  if (format === "jpeg") return "jpg";
  if (format === "txt") return "text";
  if (format === "md") return "markdown";
  if (format === "htm") return "html";
  return format;
}

export async function parse(
  input: BytesInput | Blob,
  options: ParseOptions = {}
): Promise<unknown> {
  const format = normalizeFormatName(String(options.format || (await detectFormat(input))));
  const handler = formatRegistry.get(format);
  if (!handler) {
    throw new Error(
      `parse: unknown format "${format}". Registered formats: ${listFormats().join(", ")}`
    );
  }
  const merged = withConfig(options, format);
  const data = await handler.parse(input, merged);
  if (options.meta) return { format, data };
  return data;
}

/**
 * Serialise data to a format. Returns bytes (Uint8Array) for binary
 * formats and a string for text formats.
 */
export async function stringify(
  data: unknown,
  options: StringifyOptions = {}
): Promise<unknown> {
  const format = normalizeFormatName(String(options.format || ""));
  if (!format) throw new Error('stringify: options.format is required (e.g. { format: "xlsx" })');
  if (format === "html") {
    return htmlFromData(data, withConfig(options, "html"));
  }
  if (format === "markdown") {
    return markdownFromData(data, options);
  }
  if (format === "text") {
    return textFromData(data, options);
  }
  const handler = formatRegistry.get(format);
  if (!handler) {
    throw new Error(
      `stringify: unknown format "${format}". Registered formats: ${listFormats().join(", ")}`
    );
  }
  const merged = withConfig(options, format);
  return handler.stringify(data, merged);
}

function cellText(value: unknown): string {
  if (value == null) return "";
  if (value instanceof Date) return value.toISOString();
  if (typeof value === "object") return JSON.stringify(value) ?? "";
  return String(value);
}

function isBytesLike(value: unknown): boolean {
  return (
    value instanceof Uint8Array ||
    value instanceof ArrayBuffer ||
    ArrayBuffer.isView(value as ArrayBufferView) ||
    (typeof Blob !== "undefined" && value instanceof Blob)
  );
}

function textFromModel(data: unknown, from: string, options: Record<string, unknown>): string {
  if (typeof data === "string") return data;
  void from;
  if (Array.isArray(data)) {
    return data
      .map((row) => (Array.isArray(row) ? row.map(cellText).join("\t") : cellText(row)))
      .join("\n");
  }
  if (isPlainObject(data)) {
    const obj = data as Record<string, unknown>;
    if (Array.isArray(obj.blocks)) {
      if (typeof obj.text === "string") return obj.text;
      return (obj.blocks as Array<{ text?: unknown }>)
        .map((b) => cellText(b?.text))
        .join("\n");
    }
    if (Array.isArray(obj.slides)) {
      return (obj.slides as Array<{ texts?: string[] }>)
        .flatMap((s) => s?.texts || [])
        .join("\n");
    }
    if (Array.isArray(obj.sheets)) {
      try {
        return modelToRows(data, "xlsx", options as ConvertOptions)
          .map((row) => row.map(cellText).join("\t"))
          .join("\n");
      } catch {
        return JSON.stringify(data, null, 2);
      }
    }
    if (typeof obj.text === "string") return obj.text;
    if (Array.isArray(obj.pages)) return obj.pages.map(cellText).join("\n");
  }
  return JSON.stringify(data, null, 2);
}

async function textFromData(data: unknown, options: Record<string, unknown>): Promise<string> {
  if (typeof data === "string") return data;
  if (isBytesLike(data)) {
    const from = options.from
      ? normalizeFormatName(String(options.from))
      : await detectFormat(data as BytesInput | Blob);
    if (from === "text" || from === "markdown" || from === "html") {
      return toTextAsync(data);
    }
    const parsed = await parse(data as BytesInput | Blob, { format: from });
    return textFromModel(parsed, from, options);
  }
  return textFromModel(data, options.from ? normalizeFormatName(String(options.from)) : "json", options);
}

async function markdownFromData(data: unknown, options: Record<string, unknown>): Promise<string> {
  if (typeof data === "string") return data;
  if (Array.isArray(data)) {
    const lines = data
      .map((row) => (Array.isArray(row) ? row.map(cellText).join(" ").trim() : cellText(row)))
      .filter((line) => line !== "");
    return lines.length > 0 ? `${lines.join("\n\n")}\n` : "";
  }
  if (isBytesLike(data)) {
    const from = options.from
      ? normalizeFormatName(String(options.from))
      : await detectFormat(data as BytesInput | Blob);
    if (from !== "docx") {
      const parsed = await parse(data as BytesInput | Blob, { format: from });
      return markdownFromData(parsed, { ...options, from });
    }
    return docxToMarkdown(data as unknown as BytesInput | Blob);
  }
  if (isPlainObject(data)) {
    const obj = data as Record<string, unknown>;
    if (Array.isArray(obj.blocks)) {
      return docxToMarkdown(data as unknown as DocxDocument);
    }
    if (Array.isArray(obj.sheets)) {
      const lines = modelToTextLines(data, "xlsx", options as ConvertOptions);
      return lines.length > 0 ? `${lines.join("\n\n")}\n` : "";
    }
    if (typeof obj.text === "string") {
      return obj.text.endsWith("\n") ? obj.text : `${obj.text}\n`;
    }
  }
  return textFromModel(data, "json", options);
}

async function htmlFromData(data: unknown, options: Record<string, unknown>): Promise<string> {
  if (typeof data === "string") return data;
  if (Array.isArray(data)) {
    const rows = (
      data.length > 0 && isPlainObject(data[0])
        ? objectsToRowsWithHeader(data as Array<Record<string, unknown>>, options.header !== false)
        : (data as unknown[][])
    );
    const table = htmlTable(rows);
    if (options.fullPage) {
      return `<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8"><title>${escapeXml(String(options.title || "Document"))}</title></head><body>${table}</body></html>`;
    }
    return table;
  }
  if (isBytesLike(data)) {
    const from = options.from
      ? normalizeFormatName(String(options.from))
      : await detectFormat(data as BytesInput | Blob);
    if (from !== "docx") {
      const parsed = await parse(data as BytesInput | Blob, { format: from });
      return htmlFromData(parsed, { ...options, from });
    }
  }
  if (isPlainObject(data) && Array.isArray((data as Record<string, unknown>).sheets)) {
    const rows = modelToRows(data, "xlsx", options as ConvertOptions);
    const table = htmlTable(rows);
    if (options.fullPage) {
      return `<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8"><title>${escapeXml(String(options.title || "Document"))}</title></head><body>${table}</body></html>`;
    }
    return table;
  }
  return docxToHtml(data as unknown as BytesInput | Blob | DocxDocument, options);
}
/* ------------------------------------------------------------------ */
/* convert                                                             */
/* ------------------------------------------------------------------ */

export interface ConvertOptions {
  from?: string;
  to?: string;
  format?: string;
  target?: string;
  sheet?: number | string;
  header?: boolean;
  asObjects?: boolean;
  objects?: boolean;
  mode?: string;
  title?: string;
  space?: number;
  pretty?: boolean;
  [key: string]: unknown;
}

const IMAGE_FORMATS = new Set(["png", "jpg", "jpeg", "gif", "webp", "svg", "bmp"]);

function objectsToRowsWithHeader(
  objects: Array<Record<string, unknown>>,
  includeHeader: boolean
): unknown[][] {
  const fields: string[] = [];
  for (const obj of objects) {
    for (const key of Object.keys(obj || {})) {
      if (!fields.includes(key)) fields.push(key);
    }
  }
  const rows = objects.map((obj) => fields.map((f) => obj?.[f]));
  return includeHeader ? [fields, ...rows] : rows;
}

function isObjectRows(model: unknown): boolean {
  return (
    Array.isArray(model) &&
    model.length > 0 &&
    model[0] != null &&
    typeof model[0] === "object" &&
    !Array.isArray(model[0]) &&
    !(model[0] instanceof Date)
  );
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
function modelToRows(model: any, from: string, options: ConvertOptions): unknown[][] {
  switch (from) {
    case "xlsx":
    case "ods":
    case "excel-xml": {
      const sheets = model?.sheets || [];
      const wanted = options.sheet;
      const sheet =
        wanted == null
          ? sheets[0]
          : typeof wanted === "number"
            ? sheets[wanted]
            : sheets.find((s: { name: string }) => s.name === String(wanted));
      if (!sheet) throw new Error(`convert: sheet not found: ${String(wanted)}`);
      return sheet.rows as unknown[][];
    }
    case "csv":
    case "tsv":
      if (isObjectRows(model)) {
        return objectsToRowsWithHeader(model, options.header !== false);
      }
      return model as unknown[][];
    case "json": {
      if (Array.isArray(model)) {
        if (model.length > 0 && Array.isArray(model[0])) return model as unknown[][];
        if (isObjectRows(model)) {
          return objectsToRowsWithHeader(model, options.header !== false);
        }
        return model.map((v: unknown) => [v]);
      }
      if (isPlainObject(model)) {
        return Object.entries(model).map(([k, v]) => [k, v]);
      }
      return [[model]];
    }
    case "docx": {
      const blocks = (model?.blocks || []) as Array<Record<string, unknown>>;
      const table = blocks.find((b) => b.type === "table") as { rows: string[][] } | undefined;
      if (table && options.useTable !== false) return table.rows;
      const text = typeof model?.text === "string" ? model.text : "";
      return text.split("\n").map((line: string) => [line]);
    }
    case "pptx": {
      const slides = (model?.slides || []) as Array<{ texts: string[] }>;
      return slides.map((s) => [s.texts.join("\n")]);
    }
    case "pdf": {
      const text = typeof model?.text === "string" ? model.text : "";
      return text.split("\n").map((line: string) => [line]);
    }
    case "xml":
      return rowsFromXml(model as XmlNode);
    case "svg": {
      const info = model as { width?: number; height?: number; texts?: string[] };
      const rows: unknown[][] = [
        ["width", info.width ?? ""],
        ["height", info.height ?? ""],
      ];
      for (const t of info.texts || []) rows.push([t]);
      return rows;
    }
    case "text":
    case "markdown":
    case "html": {
      if (typeof model !== "string") return [[cellText(model)]];
      const lines = model.split(/\r\n|\n|\r/);
      // A single trailing newline terminates the last line; it does not
      // start a new empty row.
      if (lines.length > 0 && lines[lines.length - 1] === "" && /(?:\r|\n)$/.test(model)) lines.pop();
      return lines.map((line: string) => [line]);
    }
    default:
      throw new Error(`convert: cannot derive rows from "${from}"`);
  }
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
function modelToTextLines(model: any, from: string, options: ConvertOptions): string[] {
  if (typeof model === "string") return model.split(/\r\n|\n|\r/);
  switch (from) {
    case "docx":
      return String(model?.text || "").split("\n");
    case "pdf":
      return String(model?.text || "").split("\n");
    case "pptx":
      return ((model?.slides || []) as Array<{ texts: string[] }>).flatMap((s) => s.texts);
    case "xlsx":
    case "ods":
    case "excel-xml":
    case "csv":
    case "tsv":
    case "json":
    case "xml": {
      const rows = modelToRows(model, from, options);
      return rows
        .map((row) => row.map(cellText).join(" ").trim())
        .filter((line) => line !== "");
    }
    case "svg":
      return ((model?.texts || []) as string[]).slice();
    case "png": {
      const img = model as ImageDataLike;
      return [`${img.width}x${img.height} image`];
    }
    default:
      if (model instanceof Uint8Array) return [new TextDecoder().decode(model)];
      return [JSON.stringify(model)];
  }
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
function modelToJson(model: any, from: string, options: ConvertOptions): unknown {
  const asObjects = options.asObjects === true || options.objects === true;
  switch (from) {
    case "xlsx":
    case "ods":
    case "excel-xml": {
      const sheets = (model?.sheets || []) as Array<{ name: string; rows: unknown[][] }>;
      const toSheetData = (rows: unknown[][]): unknown =>
        asObjects ? rowsToObjects(rows, typeof options.headerRow === "number" ? options.headerRow : 0) : rows;
      if (options.sheet != null) {
        const wanted = options.sheet;
        const sheet =
          typeof wanted === "number"
            ? sheets[wanted]
            : sheets.find((s) => s.name === String(wanted));
        if (!sheet) throw new Error(`convert: sheet not found: ${String(wanted)}`);
        return toSheetData(sheet.rows);
      }
      if (sheets.length === 1) return toSheetData(sheets[0].rows);
      const out: Record<string, unknown> = {};
      for (const s of sheets) out[s.name] = toSheetData(s.rows);
      return out;
    }
    case "docx":
      return options.mode === "blocks" ? model.blocks : model.text;
    case "pptx":
      if (options.mode === "texts") {
        return ((model?.slides || []) as Array<{ texts: string[] }>).map((s) => s.texts.join("\n"));
      }
      return { slides: ((model?.slides || []) as Array<{ texts: string[] }>).map((s) => s.texts) };
    case "pdf":
      return options.mode === "pages" ? model.pages : model.text;
    case "xml":
      return xmlNodeToObject(model as XmlNode);
    case "png": {
      const img = model as ImageDataLike;
      const base: Record<string, unknown> = {
        format: "png",
        width: img.width,
        height: img.height,
      };
      if (options.raw) base.data = [...img.data];
      return base;
    }
    case "svg":
      return model;
    case "csv":
    case "tsv":
    case "json":
      return model;
    case "zip": {
      const names = (model?.names || []) as string[];
      return { entries: names };
    }
    default:
      if (model instanceof Uint8Array) {
        return { base64: bytesToBase64(model), byteLength: model.length };
      }
      return model;
  }
}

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

function htmlTable(rows: unknown[][]): string {
  const body = rows
    .map(
      (row, rIdx) =>
        `<tr>${row
          .map((c) => {
            const tag = rIdx === 0 ? "th" : "td";
            return `<${tag}>${escapeXml(cellText(c))}</${tag}>`;
          })
          .join("")}</tr>`
    )
    .join("");
  return `<table>${body}</table>`;
}

/**
 * Convert between formats in one call.
 *   await convert(bytes, { from: "docx", to: "md" })
 *   await convert(csvText, { to: "xlsx" })   // from auto-detected
 * Returns bytes for binary targets, a string for text targets
 * (json/csv/xml/html/md/txt/svg).
 */
export async function convert(
  input: BytesInput | Blob,
  options: ConvertOptions = {}
): Promise<unknown> {
  const toRaw = String(options.to || options.target || "").toLowerCase();
  if (!toRaw) throw new Error('convert: options.to is required (e.g. { to: "xlsx" })');
  const to = normalizeFormatName(toRaw);
  const from = normalizeFormatName(
    String(options.from || options.format || (await detectFormat(input)))
  );

  // Image-to-image goes straight through the image converter
  // (avoids a lossy model round-trip and works for SVG sources).
  if (IMAGE_FORMATS.has(from) && IMAGE_FORMATS.has(to)) {
    return convertImage(input, { ...(options as ConvertImageOptionsLike), to: to as "png" | "jpg" | "svg" });
  }

  // The sheet option selects a sheet from the full workbook model below;
  // do not forward it to the reader, which would pre-filter the sheets
  // and make numeric indexes (sheet: 1) miss.
  const { sheet: _convertSheet, ...parseOptions } = options;
  void _convertSheet;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const model: any = await parse(input, { ...parseOptions, format: from });

  if (to === from) {
    return stringify(model, { ...options, format: to });
  }

  switch (to) {
    case "csv":
    case "tsv": {
      const rows = modelToRows(model, from, options);
      return stringifyCsv(rows, {
        delimiter: to === "tsv" ? "\t" : (options.delimiter as string | undefined),
        eol: options.eol as string | undefined,
        quoteAll: options.quoteAll as boolean | undefined,
      });
    }
    case "json": {
      const data = modelToJson(model, from, options);
      const space = options.space != null ? options.space : 2;
      return JSON.stringify(data, null, space);
    }
    case "xlsx": {
      if (from === "xlsx") return writeXlsx(model, options);
      if (from === "docx") {
        const blocks = (model?.blocks || []) as Array<Record<string, unknown>>;
        const tables = blocks.filter((b) => b.type === "table") as Array<{ rows: string[][] }>;
        if (tables.length > 0) {
          return writeXlsx(
            {
              sheets: tables.map((t, i) => ({
                name: options.sheetName ? String(options.sheetName) : `Sheet${i + 1}`,
                rows: t.rows,
              })),
            },
            options
          );
        }
      }
      if (from === "pptx") {
        const slides = (model?.slides || []) as Array<{ texts: string[] }>;
        return writeXlsx(
          {
            sheets: slides.map((s, i) => ({
              name: `Slide${i + 1}`,
              rows: s.texts.map((t: string) => [t]),
            })),
          },
          options
        );
      }
      const rows = modelToRows(model, from, options);
      return writeXlsx(rows, options);
    }
    case "docx": {
      if (from === "docx") return writeDocx(model, options);
      if (from === "pptx") {
        const blocks: unknown[] = [];
        const slides = (model?.slides || []) as Array<{ texts: string[] }>;
        slides.forEach((slide, idx) => {
          const [first, ...rest] = slide.texts;
          if (first) blocks.push({ heading: 1, text: first });
          for (const t of rest) blocks.push(t);
          if (!first) blocks.push("");
          void idx;
        });
        return writeDocx(blocks, options);
      }
      if (IMAGE_FORMATS.has(from)) {
        throw new Error("convert: embedding images in DOCX is not supported; convert to PNG/SVG first");
      }
      if (from === "pdf" || from === "xml") {
        const lines = modelToTextLines(model, from, options);
        return writeDocx(lines, options);
      }
      const rows = modelToRows(model, from, options);
      const blocks: unknown[] = [];
      if (options.title) blocks.push({ heading: 1, text: String(options.title) });
      blocks.push({ table: { rows, header: options.header !== false } });
      return writeDocx(blocks, options);
    }
    case "pptx": {
      if (from === "pptx") return writePptx(model, options);
      if (from === "docx") {
        const blocks = (model?.blocks || []) as Array<Record<string, unknown>>;
        const slides: Array<Record<string, unknown>> = [];
        let current: Record<string, unknown> | null = null;
        const ensure = (): Record<string, unknown> => {
          if (!current) {
            current = { bullets: [] };
            slides.push(current);
          }
          return current;
        };
        for (const block of blocks) {
          if (block.type === "table") {
            slides.push({ table: { rows: block.rows } });
            current = null;
          } else if (block.type === "paragraph") {
            const style = block.style as string | undefined;
            if (style && /^Heading|^Title/.test(style)) {
              current = { title: block.text as string, bullets: [] };
              slides.push(current);
            } else if (block.list) {
              (ensure().bullets as unknown[]).push(block.text as string);
            } else if (typeof block.text === "string" && block.text.trim() !== "") {
              (ensure().bullets as unknown[]).push(block.text);
            }
          }
        }
        if (slides.length === 0) slides.push({ bullets: [] });
        return writePptx({ slides }, options);
      }
      if (IMAGE_FORMATS.has(from)) {
        throw new Error("convert: images to PPTX need a slide model; use pptx.write with an image shape");
      }
      if (from === "pdf") {
        const lines = modelToTextLines(model, from, options).filter((l) => l.trim() !== "");
        return writePptx([{ bullets: lines }], options);
      }
      const rows = modelToRows(model, from, options);
      return writePptx([{ title: options.title ? String(options.title) : undefined, table: { rows } }], options);
    }
    case "pdf": {
      const lines = modelToTextLines(model, from, options);
      return writePdf(lines, options);
    }
    case "xml": {
      if (from === "json") return xmlFromData(model, options as { rootTag?: string; rowTag?: string });
      const rows = modelToRows(model, from, options);
      return xmlFromData(rows, options as { rootTag?: string; rowTag?: string });
    }
    case "html": {
      if (from === "docx") return docxToHtml(model as DocxDocument, options);
      const rows = modelToRows(model, from, options);
      const table = htmlTable(rows);
      if (options.fullPage) {
        return `<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8"><title>${escapeXml(String(options.title || "Document"))}</title></head><body>${table}</body></html>`;
      }
      return table;
    }
    case "markdown":
    case "md": {
      if (from === "docx") return docxToMarkdown(model as DocxDocument);
      const lines = modelToTextLines(model, from, options);
      return lines.join("\n\n") + "\n";
    }
    case "text":
    case "txt": {
      const lines = modelToTextLines(model, from, options);
      return lines.join("\n");
    }
    case "svg": {
      if (isPlainObject(model) && Array.isArray((model as { shapes?: unknown }).shapes)) {
        return writeSvg(model as Parameters<typeof writeSvg>[0]);
      }
      const rows = modelToRows(model, from, options);
      return svgTable(rows, options);
    }
    case "png": {
      // Non-image sources rasterise via SVG (browser) — throws in Node.
      const rows = modelToRows(model, from, options);
      const svgText = svgTable(rows, options);
      return convertImage(new TextEncoder().encode(svgText), { to: "png" });
    }
    case "gzip":
    case "deflate":
    case "zlib": {
      if (model instanceof Uint8Array || typeof model === "string") {
        return stringify(model, { format: to });
      }
      throw new Error(`convert: ${from} -> ${to} needs raw bytes/text; stringify first, then compress`);
    }
    case "zip": {
      if (from === "zip") {
        const files = (model as { files: Map<string, Uint8Array> }).files;
        return zipWrite(
          [...files.entries()].map(([name, data]) => ({ name, data })),
          options as { compression?: string; modified?: Date }
        );
      }
      throw new Error("convert: to zip needs parts; use stringify(parts, {format:'zip'})");
    }
    default: {
      const handler = formatRegistry.get(to);
      if (handler) return handler.stringify(model, withConfig(options, to));
      throw new Error(`convert: ${from} -> ${to} is not supported`);
    }
  }
}

interface ConvertImageOptionsLike {
  to?: string;
  quality?: number;
  maxWidth?: number;
  maxHeight?: number;
  [key: string]: unknown;
}

/* ------------------------------------------------------------------ */
/* Compression helpers                                                 */
/* ------------------------------------------------------------------ */

export interface CompressOptions {
  format?: "gzip" | "deflate" | "zlib" | "zip";
  name?: string;
  maxBytes?: number;
  [key: string]: unknown;
}

/** Compress bytes/text as gzip (default), raw DEFLATE, zlib, or a ZIP archive. */
export async function compressData(
  data: BytesInput | Blob,
  options: CompressOptions = {}
): Promise<Uint8Array> {
  const bytes = await toBytesAsync(data);
  const format = options.format || "gzip";
  switch (format) {
    case "gzip":
      return gzipCompress(bytes);
    case "deflate":
      return deflateCompress(bytes);
    case "zlib":
      return zlibCompress(bytes);
    case "zip":
      return zipWrite([{ name: options.name || "data", data: bytes }], { compression: "deflate" });
    default:
      throw new Error(`compressData: unknown format "${format}"`);
  }
}

/** Decompress gzip/DEFLATE/zlib bytes, or list-extract a ZIP archive. */
export async function decompressData(
  data: BytesInput | Blob,
  options: CompressOptions = {}
): Promise<Uint8Array | Map<string, Uint8Array>> {
  const bytes = await toBytesAsync(data);
  const format = options.format || "gzip";
  switch (format) {
    case "gzip":
      return gunzipDecompress(bytes, { maxBytes: options.maxBytes });
    case "deflate":
      return inflate(bytes, { maxBytes: options.maxBytes });
    case "zlib": {
      try {
        return inflate(bytes.subarray(2), { maxBytes: options.maxBytes });
      } catch {
        return inflate(bytes, { maxBytes: options.maxBytes });
      }
    }
    case "zip":
      return zipRead(bytes, { maxUncompressedBytes: options.maxBytes }).files;
    default:
      throw new Error(`decompressData: unknown format "${format}"`);
  }
}

/* ------------------------------------------------------------------ */
/* File saving / loading                                               */
/* ------------------------------------------------------------------ */

const MIME_BY_EXT: Record<string, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  csv: "text/csv",
  tsv: "text/tab-separated-values",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  pdf: "application/pdf",
  json: "application/json",
  xml: "text/xml",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  svg: "image/svg+xml",
  gif: "image/gif",
  webp: "image/webp",
  zip: "application/zip",
  gz: "application/gzip",
  md: "text/markdown",
  txt: "text/plain",
  html: "text/html",
};

function mimeForFilename(filename: string): string {
  const dot = filename.lastIndexOf(".");
  if (dot === -1) return "application/octet-stream";
  return MIME_BY_EXT[filename.slice(dot + 1).toLowerCase()] || "application/octet-stream";
}

/**
 * Save data: downloads in browsers, writes the file in Node.
 * The filename/path determines the MIME type in browsers.
 */
export async function save(
  filename: string,
  data: string | Uint8Array | Blob,
  options: { mimeType?: string; [key: string]: unknown } = {}
): Promise<string> {
  const isBrowser = typeof document !== "undefined";
  if (isBrowser) {
    return downloadFile(filename, data, options.mimeType || mimeForFilename(filename));
  }
  return saveFile(filename, data);
}

/** Download in browsers; write to disk in Node. */
export async function download(
  filename: string,
  data: string | Uint8Array | Blob,
  mimeType?: string
): Promise<string> {
  if (typeof document !== "undefined") {
    return downloadFile(filename, data, mimeType || mimeForFilename(filename));
  }
  return saveFile(filename, data);
}

/** Read and parse a file from disk in Node (format from extension or options). */
export async function readFile(
  path: string,
  options: ParseOptions = {}
): Promise<unknown> {
  const bytes = await readFileBytes(path);
  const format = options.format || formatFromFilename(path) || undefined;
  return parse(bytes, { ...options, format });
}

export { downloadFile, saveFile, readFileBytes };

/* ------------------------------------------------------------------ */
/* Namespaces                                                          */
/* ------------------------------------------------------------------ */

export const xlsx = {
  write: writeXlsx,
  writeAsync: writeXlsxAsync,
  read: readXlsx,
  rowsToObjects,
};

export const csv = {
  parse: parseCsv,
  stringify: stringifyCsv,
  parseObjects: (text: string, options?: Record<string, unknown>) =>
    parseCsv(text, { ...(options || {}), header: true }),
  parseStream: parseCsvStream,
  parseAsync: parseCsvAsync,
};

export const docx = {
  write: writeDocx,
  read: readDocx,
  toText: docxToText,
  toHtml: docxToHtml,
  toMarkdown: docxToMarkdown,
};

export const pptx = {
  write: writePptx,
  read: readPptx,
  toText: pptxToText,
};

export const pdf = {
  write: writePdf,
  read: readPdf,
  toText: pdfToText,
};

export const ods = {
  write: writeOds,
  read: readOds,
};

export const excelXml = {
  write: writeExcelXml,
  read: readExcelXml,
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

export const png = {
  decode: decodePng,
  encode: encodePng,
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
  compress: async (input: BytesInput | Blob, options?: Record<string, unknown>) =>
    convertImage(input, (options || {}) as unknown as ConvertImageOptions),
  resize: resizeImage,
  sniff: sniffImageFormat,
};

export const xml = {
  parse: parseXml,
  stringify: (data: unknown, options?: { rootTag?: string; rowTag?: string }): string => {
    if (typeof data === "string") return data;
    if (
      isPlainObject(data) &&
      typeof (data as unknown as XmlNode).tag === "string" &&
      Array.isArray((data as unknown as XmlNode).children)
    ) {
      return nodeToString(data as unknown as XmlNode);
    }
    return xmlFromData(data, options);
  },
  fromData: xmlFromData,
  toObject: xmlNodeToObject,
  escape: escapeXml,
  escapeAttr,
  localName,
};

export const zip = {
  read: zipRead,
  readFiltered: zipReadFiltered,
  write: zipWrite,
  listNames: zipListNames,
  readEntryText: zipReadEntryText,
  inflate,
  deflate: deflateCompress,
  zlib: zlibCompress,
  gzip: gzipCompress,
  gunzip: gunzipDecompress,
  crc32,
  adler32,
};

export const compress = {
  data: compressData,
  decompress: decompressData,
  gzip: (data: BytesInput) => gzipCompress(data),
  gunzip: (data: BytesInput, options?: { maxBytes?: number }) => gunzipDecompress(data, options),
  deflate: (data: BytesInput) => deflateCompress(data),
  inflate: (data: BytesInput, options?: { maxBytes?: number }) => inflate(data, options),
};

/* ------------------------------------------------------------------ */
/* Direct function re-exports                                          */
/* ------------------------------------------------------------------ */

export {
  writeXlsx,
  writeXlsxAsync,
  readXlsx,
  parseCsv,
  parseCsvStream,
  parseCsvAsync,
  stringifyCsv,
  writeDocx,
  readDocx,
  writePptx,
  readPptx,
  writePdf,
  readPdf,
  decodePng,
  encodePng,
  decodeJpeg,
  encodeJpeg,
  decodeBmp,
  parseXml,
  textContent,
  zipRead,
  zipReadFiltered,
  zipWrite,
  zipListNames,
  zipReadEntryText,
  inflate,
  deflateCompress,
  zlibCompress,
  gzipCompress,
  gunzipDecompress,
};

export type {
  XlsxWorkbook,
  XlsxSheet,
  XlsxWriteOptions,
  XlsxReadOptions,
  XlsxStyle,
  XlsxCellObject,
  XlsxComment,
  XlsxImage,
  XlsxChart,
  XlsxChartSeries,
  XlsxHyperlink,
  XlsxCommentInput,
  XlsxImageInput,
  XlsxDataValidation,
  XlsxConditionalFormatting,
} from "./xlsx.js";
export type { CsvParseOptions, CsvStringifyOptions, CsvChunk, CsvChunkSource } from "./csv.js";
export type {
  DocxDocument,
  DocxReadBlock,
  DocxWriteOptions,
  DocxHtmlOptions,
  DocxNote,
  DocxSectionPartInput,
  DocxNoteInput,
} from "./docx.js";
export type {
  PptxPresentation,
  PptxWriteOptions,
  PptxSlideInput,
  PptxReadSlide,
  PptxReadImage,
  PptxReadOptions,
} from "./pptx.js";
export type {
  PdfDocument,
  PdfFormField,
  PdfWriteOptions,
  PdfReadOptions,
  PdfImageInfo,
  PdfAnnotation,
} from "./pdf.js";
export type { XmlNode, XmlParseOptions } from "./xml.js";
export type { BytesInput } from "./zip.js";

export default {
  version,
  parse,
  stringify,
  convert,
  detectFormat,
  configure,
  getConfig,
  resetConfig,
  registerFormat,
  unregisterFormat,
  resetFormats,
  listFormats,
  compressData,
  decompressData,
  save,
  download,
  readFile,
  xlsx,
  csv,
  docx,
  pptx,
  pdf,
  ods,
  excelXml,
  gif,
  jpeg,
  bmp,
  png,
  svg,
  xml,
  zip,
  image,
  compress,
};

