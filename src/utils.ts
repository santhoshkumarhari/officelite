/**
 * Shared helpers: Excel dates, cell references, input coercion,
 * browser download and Node file saving.
 */
import { toBytes, toText, type BytesInput } from "./zip.js";

export { toBytes, toText };
export type { BytesInput };

export function isPlainObject(
  value: unknown
): value is Record<string, unknown> {
  if (value == null || typeof value !== "object") return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

/** Accept string | Uint8Array | ArrayBuffer | Blob; always resolve to bytes. */
export async function toBytesAsync(input: unknown): Promise<Uint8Array> {
  if (input == null) throw new TypeError("Input is required");
  if (typeof Blob !== "undefined" && input instanceof Blob) {
    return new Uint8Array(await input.arrayBuffer());
  }
  return toBytes(input as BytesInput);
}

export async function toTextAsync(input: unknown): Promise<string> {
  if (typeof input === "string") return input;
  return toText(await toBytesAsync(input));
}

/* ------------------------------------------------------------------ */
/* Excel serial dates                                                  */
/* ------------------------------------------------------------------ */

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const DAY_MS = 86400000;

export function dateToSerial(date: Date): number {
  const totalDays = (date.getTime() - EXCEL_EPOCH) / DAY_MS;
  // Excel's 1900 leap-year bug: serials 1..60 are one less than the plain
  // epoch difference (serial 60 is the phantom 1900-02-29). Mirrors
  // openpyxl's to_excel adjustment for whole days in (0, 60].
  const wholeDays = Math.floor(totalDays);
  return wholeDays > 0 && wholeDays <= 60 ? totalDays - 1 : totalDays;
}

export function serialToDate(serial: number): Date {
  // Inverse of dateToSerial: serials in [0, 60) sit one day later than the
  // plain epoch mapping. Serial 60 (phantom day) maps to 1900-02-28, the
  // same date as serial 59, matching openpyxl's from_excel.
  const adjusted = serial >= 0 && serial < 60 ? serial + 1 : serial;
  return new Date(Math.round(EXCEL_EPOCH + adjusted * DAY_MS));
}

/** Built-in Excel number-format ids that represent dates/times. */
export const DATE_FMT_IDS: ReadonlySet<number> = new Set([
  14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 57,
]);

const BUILTIN_FMT_BY_ID: Record<number, string> = {
  0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%",
  11: "0.00E+00", 12: "# ?/?", 13: "# ??/??", 14: "mm-dd-yy",
  22: "m/d/yy h:mm", 49: "@",
};

/** Heuristic: does a number-format code look like a date/time format? */
export function isDateFormat(fmt: unknown): boolean {
  if (!fmt || typeof fmt !== "string") return false;
  if (fmt === "General" || fmt === "@") return false;
  // Strip quoted literals and bracketed sections before testing.
  const cleaned = fmt
    .replace(/"[^"]*"/g, "")
    .replace(/\[[^\]]*\]/g, (m: string) => (/elapsed|h|m/i.test(m) ? "h" : ""))
    .replace(/\\./g, "")
    .toLowerCase();
  if (/[ymd]/.test(cleaned)) return true;
  // Time-only formats like h:mm, hh:mm:ss (require a colon with h/m/s).
  if (/\bh{1,2}\b|\bhh+:/.test(cleaned) || /h{1,2}:[m]/.test(cleaned)) return true;
  if (/^[mhsecs:\s.\-/]+$/i.test(cleaned) && /[:hms]/.test(cleaned) && !/[0#?]/.test(cleaned)) return true;
  return false;
}

export function builtinFormat(id: number): string | null {
  return BUILTIN_FMT_BY_ID[id] ?? null;
}

/* ------------------------------------------------------------------ */
/* Cell references                                                     */
/* ------------------------------------------------------------------ */

/** 1 -> A, 26 -> Z, 27 -> AA */
export function colToLetter(col: number): string {
  let n = col;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/** A -> 1, AA -> 27 */
export function letterToCol(letters: string): number {
  let n = 0;
  for (const ch of String(letters).toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n;
}

export interface CellRef {
  col: number;
  row: number;
}

export function parseCellRef(ref: string): CellRef | null {
  const text = String(ref).trim();
  let col = 0;
  let i = 0;
  while (i < text.length) {
    const code = text.charCodeAt(i);
    const letter =
      code >= 65 && code <= 90 ? code - 64 : code >= 97 && code <= 122 ? code - 96 : 0;
    if (letter === 0) break;
    col = col * 26 + letter;
    i++;
  }
  if (i === 0) return null;
  let row = 0;
  let digits = 0;
  while (i < text.length) {
    const code = text.charCodeAt(i);
    if (code < 48 || code > 57) return null;
    row = row * 10 + (code - 48);
    digits++;
    i++;
  }
  if (digits === 0) return null;
  return { col, row };
}

export function cellRef(col: number, row: number): string {
  return `${colToLetter(col)}${row}`;
}

export interface CellRange {
  minCol: number;
  minRow: number;
  maxCol: number;
  maxRow: number;
}

/** "A1:C5" -> {minCol,minRow,maxCol,maxRow} */
export function parseRange(ref: string): CellRange | null {
  const parts = String(ref).split(":");
  const a = parseCellRef(parts[0]);
  if (!a) return null;
  const b = parts[1] ? parseCellRef(parts[1]) : a;
  if (!b) return null;
  return {
    minCol: Math.min(a.col, b.col),
    minRow: Math.min(a.row, b.row),
    maxCol: Math.max(a.col, b.col),
    maxRow: Math.max(a.row, b.row),
  };
}

/* ------------------------------------------------------------------ */
/* Saving: browser download / Node file write                          */
/* ------------------------------------------------------------------ */

/** Trigger a browser download. Throws in Node (use saveFile there). */
export function downloadFile(
  filename: string,
  data: BytesInput | Blob,
  mimeType?: string
): string {
  if (typeof document === "undefined" || typeof URL === "undefined") {
    throw new Error(
      "downloadFile() needs a browser. In Node, use saveFile(path, data) instead."
    );
  }
  const bytes = toBytes(data as BytesInput);
  const blob =
    typeof Blob !== "undefined" && data instanceof Blob
      ? data
      : new Blob([bytes.slice()], { type: mimeType || "application/octet-stream" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return filename;
}

/** Write bytes to disk in Node. Throws in browsers (use downloadFile). */
export async function saveFile(
  path: string,
  data: BytesInput | Blob
): Promise<string> {
  if (typeof process === "undefined" || !process.versions?.node) {
    throw new Error("saveFile() needs Node. In browsers, use downloadFile() instead.");
  }
  const fs = await import("node:fs/promises");
  const bytes =
    typeof Blob !== "undefined" && data instanceof Blob
      ? new Uint8Array(await data.arrayBuffer())
      : toBytes(data as BytesInput);
  await fs.writeFile(path, bytes);
  return path;
}

/** Read a file from disk in Node. */
export async function readFileBytes(path: string): Promise<Uint8Array> {
  const fs = await import("node:fs/promises");
  return new Uint8Array(await fs.readFile(path));
}

export function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

/** Normalise a colour: "FF0000", "#FF0000" -> ARGB "FFFF0000" (or keep named). */
export function normalizeColor(color: unknown): string | null {
  if (color == null) return null;
  let c = String(color).trim();
  if (c.startsWith("#")) c = c.slice(1);
  if (/^[0-9a-fA-F]{6}$/.test(c)) return ("FF" + c).toUpperCase();
  if (/^[0-9a-fA-F]{8}$/.test(c)) return c.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(c)) {
    return ("FF" + c.split("").map((ch) => ch + ch).join("")).toUpperCase();
  }
  return c; // named colour / theme colour passed through
}
