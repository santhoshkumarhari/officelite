/**
 * XLSX (Excel) reader/writer.
 *
 * Write accepts:
 *   - array-of-arrays:            [["Name","Age"],["Ada",36]]
 *   - array-of-objects:           [{Name:"Ada",Age:36}]   (header row added)
 *   - workbook object:            { sheets: [{ name, rows|data, ...sheetOptions }] }
 *   - single sheet object:        { name, rows }
 * Cells may be plain values or { v, f (formula), s (style), t } objects.
 *
 * Read returns:
 *   { sheetNames, sheets: [{ name, rows, merges, freeze, dimension, columns }] }
 */
import { zipRead, zipWrite, zipGetText, type BytesInput } from "./zip.js";
import {
  elem, raw, escapeXml, XML_DECL, parseXml, find, findAll, child, textContent,
  type XmlNode,
} from "./xml.js";
import {
  isPlainObject, dateToSerial, serialToDate, isDateFormat, builtinFormat,
  DATE_FMT_IDS, colToLetter, letterToCol, parseCellRef, cellRef, parseRange,
  normalizeColor, toBytesAsync,
} from "./utils.js";

/* ------------------------------------------------------------------ */
/* Named styles (overridable via options.styles)                       */
/* ------------------------------------------------------------------ */

export const BUILTIN_STYLES: Record<string, XlsxStyle> = {
  header: {
    font: { bold: true, color: "FFFFFF" },
    fill: { fg: "4472C4" },
    alignment: { horizontal: "center", vertical: "center", wrapText: true },
  },
  title: { font: { bold: true, size: 14 } },
  bold: { font: { bold: true } },
  italic: { font: { italic: true } },
  underline: { font: { underline: true } },
  center: { alignment: { horizontal: "center", vertical: "center" } },
  wrap: { alignment: { wrapText: true, vertical: "top" } },
  currency: { numFmt: '"$"#,##0.00' },
  currency0: { numFmt: '"$"#,##0' },
  percent: { numFmt: "0.00%" },
  percent0: { numFmt: "0%" },
  integer: { numFmt: "#,##0" },
  number: { numFmt: "#,##0.00" },
  number2: { numFmt: "0.00" },
  scientific: { numFmt: "0.00E+00" },
  date: { numFmt: "yyyy-mm-dd" },
  datetime: { numFmt: "yyyy-mm-dd hh:mm" },
  time: { numFmt: "hh:mm:ss" },
  text: { numFmt: "@" },
};

const BUILTIN_NUMFMT_IDS: Record<string, number> = {
  General: 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4,
  "0%": 9, "0.00%": 10, "0.00E+00": 11, "@": 49, "mm-dd-yy": 14, "m/d/yy h:mm": 22,
};

/* ------------------------------------------------------------------ */
/* Style registry                                                      */
/* ------------------------------------------------------------------ */

export interface XlsxFontStyle {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
}

export interface XlsxFillStyle {
  fg?: string;
  bg?: string;
  pattern?: string;
}

export interface XlsxAlignmentStyle {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  indent?: number;
  textRotation?: number;
}

export interface XlsxBorderSide {
  style?: string;
  color?: string;
}

export interface XlsxBorderStyle {
  left?: string | XlsxBorderSide;
  right?: string | XlsxBorderSide;
  top?: string | XlsxBorderSide;
  bottom?: string | XlsxBorderSide;
}

export interface XlsxStyle {
  font?: XlsxFontStyle;
  fill?: string | XlsxFillStyle;
  alignment?: XlsxAlignmentStyle;
  border?: string | XlsxBorderStyle;
  numFmt?: string;
  numberFormat?: string;
  [key: string]: unknown;
}

export type XlsxStyleInput = string | XlsxStyle;

interface NormalizedFont {
  name: string;
  size: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string | null;
}

interface NormalizedFill {
  fg: string | null;
  bg: string | null;
  pattern: string;
}

interface NormalizedBorderSide {
  style: string | null;
  color: string | null;
}

interface NormalizedBorder {
  left: NormalizedBorderSide | null;
  right: NormalizedBorderSide | null;
  top: NormalizedBorderSide | null;
  bottom: NormalizedBorderSide | null;
}

export interface XlsxCellObject {
  v?: unknown;
  f?: string;
  s?: XlsxStyleInput;
  t?: string;
  [key: string]: unknown;
}

export type XlsxCellValue =
  | string
  | number
  | boolean
  | Date
  | null
  | undefined
  | XlsxCellObject;

export interface XlsxCommentInput {
  /** Cell reference, e.g. "B2". */
  ref: string;
  author?: string;
  text: string;
}

export interface XlsxImageInput {
  /** Raw PNG/JPEG/GIF/BMP bytes. */
  data: Uint8Array | ArrayBuffer;
  /** Anchor cell, e.g. "B2". Takes precedence over col/row. */
  anchor?: string;
  /** 1-based anchor column. */
  col?: number;
  /** 1-based anchor row. */
  row?: number;
  /** Display width in pixels (default: intrinsic size when detectable). */
  width?: number;
  /** Display height in pixels (default: intrinsic size when detectable). */
  height?: number;
  name?: string;
}

export interface XlsxDataValidation {
  /** any | whole | decimal | list | date | time | textLength | custom */
  type?: string;
  /** between | notBetween | equal | notEqual | greaterThan | lessThan | greaterThanOrEqual | lessThanOrEqual */
  operator?: string;
  /** Space-separated ranges or cells, e.g. "B2:B10 D5". */
  sqref?: string;
  /** Write alias for sqref (array joined with spaces). */
  cells?: string[];
  /** Write alias for sqref. */
  ref?: string;
  allowBlank?: boolean;
  /**
   * Dropdown arrow visibility (UI meaning). Excel stores the inverse:
   * showDropDown="1" hides the arrow, so false writes "1".
   */
  showDropDown?: boolean;
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
  formula1?: string;
  formula2?: string;
}

export interface XlsxSheetInput {
  name?: string;
  rows?: unknown[][];
  data?: unknown[][];
  fields?: string[];
  header?: boolean;
  columnWidths?: unknown;
  columns?: unknown;
  freeze?: unknown;
  autoFilter?: unknown;
  merges?: unknown;
  rowHeights?: number[];
  hiddenRows?: number[];
  tabColor?: string;
  state?: string;
  dimension?: string;
  comments?: XlsxCommentInput[];
  images?: XlsxImageInput[];
  dataValidations?: XlsxDataValidation[];
  [key: string]: unknown;
}

export interface XlsxWriteOptions {
  sheetName?: string;
  header?: boolean;
  headerStyle?: XlsxStyleInput | false;
  styles?: Record<string, XlsxStyle>;
  cellStyle?: (
    row: number,
    col: number,
    value: unknown,
    sheet: string
  ) => XlsxStyleInput | undefined | null;
  columnWidths?: unknown;
  freeze?: unknown;
  autoFilter?: unknown;
  merges?: unknown;
  dateFormat?: string;
  creator?: string;
  title?: string;
  compression?: string;
  parts?: Record<string, string | Uint8Array | null>;
  onBeforeWrite?: (parts: Record<string, string | Uint8Array | null>) => void;
  hooks?: {
    transformCell?: (ctx: {
      value: unknown;
      formula?: string;
      style: XlsxStyleInput | undefined | null;
      row: number;
      col: number;
      sheet: string;
    }) => { value?: unknown; formula?: string; style?: XlsxStyleInput | null } | void;
  };
  dimension?: string;
  rowHeights?: number[];
  hiddenRows?: number[];
  tabColor?: string;
  showGridLines?: boolean;
  pageMargins?: Record<string, number>;
  pageSetup?: {
    orientation?: string;
    paperSize?: number;
    fitToWidth?: number;
    fitToHeight?: number;
    fitToPage?: number | boolean;
  };
  fields?: string[];
  /** Comments for the first sheet (or per-sheet via sheet.comments). */
  comments?: XlsxCommentInput[];
  /** Images for the first sheet (or per-sheet via sheet.images). */
  images?: XlsxImageInput[];
  /** Data validations for the first sheet (or per-sheet via sheet.dataValidations). */
  dataValidations?: XlsxDataValidation[];
  modified?: Date;
  created?: Date;
  [key: string]: unknown;
}

export interface XlsxReadOptions {
  sheet?: number | string | Array<number | string>;
  asObjects?: boolean;
  headerRow?: number;
  formulas?: boolean;
  dates?: boolean;
  keepEmptyCells?: boolean;
  /** Attach sheet comments (default true). */
  includeComments?: boolean;
  /** Attach embedded image bytes per sheet (default true). */
  includeImages?: boolean;
  /** Attach chart summaries (default true). */
  includeCharts?: boolean;
  /** Attach hyperlink targets (default true). */
  includeHyperlinks?: boolean;
  [key: string]: unknown;
}

export interface XlsxComment {
  ref: string;
  author?: string;
  text: string;
}

export interface XlsxImage {
  name: string;
  /** Part name inside the package, e.g. "xl/media/image1.png". */
  target: string;
  /** Raw image bytes; omitted when includeImages is false. */
  data?: Uint8Array;
  /** 1-based anchor cell when the drawing anchor is known. */
  col?: number;
  row?: number;
}

export interface XlsxChartSeries {
  name?: string;
  /** Cell-range reference for values, e.g. "Sheet1!$B$2:$B$5". */
  values?: string;
  /** Cell-range reference for categories. */
  categories?: string;
}

export interface XlsxChart {
  /** Part name inside the package, e.g. "xl/charts/chart1.xml". */
  target: string;
  /** Chart kind without the "Chart" suffix, e.g. "bar", "line", "pie". */
  type: string;
  title?: string;
  series: XlsxChartSeries[];
}

export interface XlsxHyperlink {
  ref: string;
  target?: string;
  location?: string;
  display?: string;
}

export interface XlsxColumnInfo {
  col: number;
  letter: string;
  width?: number;
  hidden: boolean;
}

export interface XlsxSheet {
  name: string;
  rows: unknown[][];
  merges: string[];
  freeze: { col: number; row: number; ref: string | null } | null;
  dimension: string | null;
  columns: XlsxColumnInfo[];
  comments: XlsxComment[];
  images: XlsxImage[];
  charts: XlsxChart[];
  hyperlinks: XlsxHyperlink[];
  dataValidations: XlsxDataValidation[];
  data?: Array<Record<string, unknown>>;
}

export interface XlsxWorkbook {
  sheetNames: string[];
  sheets: XlsxSheet[];
  /** All charts in the package, in sheet order. */
  charts: XlsxChart[];
  props: { title?: string; creator?: string };
}

interface NormalizedImage {
  data: Uint8Array;
  ext: string;
  col: number;
  row: number;
  widthPx: number;
  heightPx: number;
  name: string;
}

export interface NormalizedSheet {
  name: string;
  headerRow: string[] | null;
  rows: unknown[][];
  options: XlsxSheetInput;
  comments: XlsxCommentInput[];
  images: NormalizedImage[];
  dataValidations: XlsxDataValidation[];
}

interface SheetBuildContext {
  registry: StyleRegistry;
  sharedStrings: string[];
  ssMap: Map<string, number>;
  options: XlsxWriteOptions;
  sheetName: string | null;
  sheetIndex: number;
}

function normalizeFont(font: XlsxFontStyle | null | undefined): NormalizedFont {
  const f = typeof font === "object" && font ? font : {};
  return {
    name: f.name || "Calibri",
    size: f.size || 11,
    bold: !!f.bold,
    italic: !!f.italic,
    underline: !!f.underline,
    strike: !!f.strike,
    color: f.color ? normalizeColor(f.color) : null,
  };
}

function normalizeFill(
  fill: string | XlsxFillStyle | null | undefined
): NormalizedFill | null {
  if (!fill) return null;
  if (typeof fill === "string") return { fg: normalizeColor(fill), bg: null, pattern: "solid" };
  return {
    fg: fill.fg ? normalizeColor(fill.fg) : null,
    bg: fill.bg ? normalizeColor(fill.bg) : null,
    pattern: fill.pattern || "solid",
  };
}

const SIDE = (
  side: string | XlsxBorderSide | null | undefined
): NormalizedBorderSide | null => {
  if (!side) return null;
  if (typeof side === "string") return { style: side, color: null };
  return { style: side.style || null, color: side.color ? normalizeColor(side.color) : null };
};

function normalizeBorder(
  border: string | XlsxBorderStyle | null | undefined
): NormalizedBorder | null {
  if (!border) return null;
  if (typeof border === "string") {
    const side = { style: border, color: null };
    return { left: side, right: side, top: side, bottom: side };
  }
  return {
    left: SIDE(border.left),
    right: SIDE(border.right),
    top: SIDE(border.top),
    bottom: SIDE(border.bottom),
  };
}

class StyleRegistry {
  named: Record<string, XlsxStyle>;
  fonts: NormalizedFont[];
  fontMap: Map<string, number>;
  fills: Array<NormalizedFill | null>;
  fillMap: Map<string, number>;
  borders: Array<NormalizedBorder | null>;
  borderMap: Map<string, number>;
  numFmts: Map<string, number>;
  nextNumFmtId: number;
  cellXfs: Array<{
    numFmtId: number;
    fontId: number;
    fillId: number;
    borderId: number;
    alignment?: XlsxAlignmentStyle | null;
  }>;
  xfMap: Map<string, number>;

  constructor(userStyles: Record<string, XlsxStyle> = {}) {
    this.named = { ...BUILTIN_STYLES, ...(userStyles || {}) };
    this.fonts = [];
    this.fontMap = new Map();
    this.fills = [null, null]; // 0: none, 1: gray125 (required)
    this.fillMap = new Map();
    this.borders = [];
    this.borderMap = new Map();
    this.numFmts = new Map(); // code -> id (custom only)
    this.nextNumFmtId = 164;
    this.cellXfs = [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }];
    this.xfMap = new Map([["0|0|0|0", 0]]);
    this.fontIndex(normalizeFont({}));
    this.borderIndex(null);
  }

  fontIndex(font: NormalizedFont): number {
    const key = JSON.stringify(font);
    if (this.fontMap.has(key)) return this.fontMap.get(key)!;
    const idx = this.fonts.length;
    this.fonts.push(font);
    this.fontMap.set(key, idx);
    return idx;
  }

  fillIndex(fill: NormalizedFill | null): number {
    if (!fill) return 0;
    const key = JSON.stringify(fill);
    if (this.fillMap.has(key)) return this.fillMap.get(key)!;
    const idx = this.fills.length;
    this.fills.push(fill);
    this.fillMap.set(key, idx);
    return idx;
  }

  borderIndex(border: NormalizedBorder | null): number {
    const key = JSON.stringify(border);
    if (this.borderMap.has(key)) return this.borderMap.get(key)!;
    const idx = this.borders.length;
    this.borders.push(border);
    this.borderMap.set(key, idx);
    return idx;
  }

  numFmtId(code: string | undefined): number {
    if (!code) return 0;
    if (code in BUILTIN_NUMFMT_IDS) return BUILTIN_NUMFMT_IDS[code];
    if (this.numFmts.has(code)) return this.numFmts.get(code)!;
    const id = this.nextNumFmtId++;
    this.numFmts.set(code, id);
    return id;
  }

  /** Resolve a style name or object to a cellXfs index. */
  resolve(style: XlsxStyleInput | null | undefined): number {
    if (style == null) return 0;
    const obj: XlsxStyle | undefined =
      typeof style === "string" ? this.named[style] : style;
    if (!obj || !isPlainObject(obj)) return 0;
    const fontId = this.fontIndex(normalizeFont(obj.font));
    const fillId = this.fillIndex(normalizeFill(obj.fill));
    const borderId = this.borderIndex(normalizeBorder(obj.border));
    const numFmtId = this.numFmtId(obj.numFmt || obj.numberFormat);
    const key = `${numFmtId}|${fontId}|${fillId}|${borderId}`;
    if (this.xfMap.has(key)) return this.xfMap.get(key)!;
    const idx = this.cellXfs.length;
    this.cellXfs.push({ numFmtId, fontId, fillId, borderId, alignment: obj.alignment || null });
    this.xfMap.set(key, idx);
    return idx;
  }

  toXml(): string {
    const fonts = this.fonts.map((f) =>
      elem(
        "font",
        null,
        f.bold ? raw("<b/>") : "",
        f.italic ? raw("<i/>") : "",
        f.underline ? raw('<u val="single"/>') : "",
        f.strike ? raw("<strike/>") : "",
        raw(elem("sz", { val: f.size })),
        f.color ? raw(elem("color", { rgb: f.color })) : "",
        raw(elem("name", { val: f.name }))
      )
    );
    const fills = this.fills.map((fill, idx) => {
      if (idx === 0) return elem("fill", null, raw('<patternFill patternType="none"/>'));
      if (idx === 1) return elem("fill", null, raw('<patternFill patternType="gray125"/>'));
      const f = fill as NormalizedFill;
      const inner =
        elem("fgColor", f.fg ? { rgb: f.fg } : null) +
        (f.bg ? elem("bgColor", { rgb: f.bg }) : "");
      return elem("fill", null, raw(elem("patternFill", { patternType: f.pattern }, raw(inner))));
    });
    const borders = this.borders.map((border) => {
      const sideXml = (name: string) => {
        const side = border?.[name as keyof NormalizedBorder];
        if (!side || !side.style) return elem(name, null);
        const inner = side.color ? raw(elem("color", { rgb: side.color })) : "";
        return elem(name, { style: side.style }, inner);
      };
      return elem(
        "border",
        null,
        raw(sideXml("left") + sideXml("right") + sideXml("top") + sideXml("bottom") + elem("diagonal", null))
      );
    });
    const numFmts =
      this.numFmts.size === 0
        ? ""
        : elem(
            "numFmts",
            { count: this.numFmts.size },
            raw(
              [...this.numFmts.entries()]
                .map(([code, id]) => elem("numFmt", { numFmtId: id, formatCode: code }))
                .join("")
            )
          );
    const cellXfs = this.cellXfs.map((xf) =>
      elem(
        "xf",
        {
          numFmtId: xf.numFmtId,
          fontId: xf.fontId,
          fillId: xf.fillId,
          borderId: xf.borderId,
          xfId: 0,
          applyNumberFormat: xf.numFmtId ? 1 : undefined,
          applyFont: xf.fontId ? 1 : undefined,
          applyFill: xf.fillId ? 1 : undefined,
          applyBorder: xf.borderId ? 1 : undefined,
          applyAlignment: xf.alignment ? 1 : undefined,
        },
        xf.alignment
          ? raw(
              elem("alignment", {
                horizontal: xf.alignment.horizontal,
                vertical: xf.alignment.vertical,
                wrapText: xf.alignment.wrapText ? 1 : undefined,
                indent: xf.alignment.indent,
                textRotation: xf.alignment.textRotation,
              })
            )
          : ""
      )
    );
    return (
      XML_DECL +
      elem(
        "styleSheet",
        {
          xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        },
        raw(numFmts),
        raw(elem("fonts", { count: fonts.length }, raw(fonts.join("")))),
        raw(elem("fills", { count: fills.length }, raw(fills.join("")))),
        raw(elem("borders", { count: borders.length }, raw(borders.join("")))),
        raw(elem("cellStyleXfs", { count: 1 }, raw('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'))),
        raw(elem("cellXfs", { count: cellXfs.length }, raw(cellXfs.join("")))),
        raw('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
      )
    );
  }
}

/* ------------------------------------------------------------------ */
/* Workbook normalisation (write side)                                 */
/* ------------------------------------------------------------------ */

function sanitizeSheetName(name: unknown, used: Set<string>): string {
  let clean = String(name ?? "Sheet").replace(/[\[\]:*?/\\]/g, "-").trim() || "Sheet";
  clean = clean.slice(0, 31);
  let candidate = clean;
  let suffix = 2;
  while (used.has(candidate.toLowerCase())) {
    const tag = ` (${suffix++})`;
    candidate = clean.slice(0, 31 - tag.length) + tag;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function isCellObject(value: unknown): value is XlsxCellObject {
  return (
    isPlainObject(value) &&
    ("v" in value || "f" in value) &&
    Object.keys(value).every((k) => ["v", "f", "s", "t"].includes(k))
  );
}

function objectsToAoa(
  objs: Array<Record<string, unknown>>,
  fieldsOption?: string[]
): { headerRow: string[]; rows: unknown[][] } {
  const fields = fieldsOption ? [...fieldsOption] : [];
  if (!fieldsOption) {
    for (const obj of objs) {
      for (const key of Object.keys(obj || {})) {
        if (!fields.includes(key)) fields.push(key);
      }
    }
  }
  const rows = objs.map((obj) => fields.map((f) => obj?.[f]));
  return { headerRow: fields, rows };
}

function sniffImage(bytes: Uint8Array): { ext: string; width: number; height: number } {
  const u16be = (o: number): number => (bytes[o] << 8) | bytes[o + 1];
  const u16le = (o: number): number => bytes[o] | (bytes[o + 1] << 8);
  const u32be = (o: number): number =>
    ((bytes[o] << 24) | (bytes[o + 1] << 16) | (bytes[o + 2] << 8) | bytes[o + 3]) >>> 0;
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47
  ) {
    return { ext: "png", width: u32be(16), height: u32be(20) };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    return { ext: "gif", width: u16le(6), height: u16le(8) };
  }
  if (bytes.length >= 26 && bytes[0] === 0x42 && bytes[1] === 0x4d) {
    const i32le = (o: number): number =>
      bytes[o] | (bytes[o + 1] << 8) | (bytes[o + 2] << 16) | (bytes[o + 3] << 24);
    return { ext: "bmp", width: Math.abs(i32le(18)), height: Math.abs(i32le(22)) };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let p = 2;
    while (p + 4 <= bytes.length) {
      if (bytes[p] !== 0xff) break;
      const marker = bytes[p + 1];
      const len = u16be(p + 2);
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        return { ext: "jpg", height: u16be(p + 5), width: u16be(p + 7) };
      }
      if (len < 2) break;
      p += 2 + len;
    }
    return { ext: "jpg", width: 0, height: 0 };
  }
  throw new Error("xlsx.write: unsupported image data (expected PNG/JPEG/GIF/BMP bytes)");
}

function normalizeComments(input: unknown): XlsxCommentInput[] {
  if (!Array.isArray(input)) return [];
  const out: XlsxCommentInput[] = [];
  for (const entry of input) {
    if (!isPlainObject(entry)) continue;
    const ref = String(entry.ref || "").toUpperCase();
    if (!parseCellRef(ref)) continue;
    out.push({
      ref,
      author: entry.author != null ? String(entry.author) : undefined,
      text: entry.text != null ? String(entry.text) : "",
    });
  }
  return out;
}

function normalizeImages(input: unknown): NormalizedImage[] {
  if (!Array.isArray(input)) return [];
  const out: NormalizedImage[] = [];
  input.forEach((entry, idx) => {
    if (!isPlainObject(entry) || entry.data == null) return;
    const data =
      entry.data instanceof Uint8Array
        ? entry.data
        : entry.data instanceof ArrayBuffer
          ? new Uint8Array(entry.data)
          : null;
    if (!data) throw new Error("xlsx.write: sheet image data must be Uint8Array or ArrayBuffer");
    const sniffed = sniffImage(data);
    let col = typeof entry.col === "number" ? entry.col : 1;
    let row = typeof entry.row === "number" ? entry.row : 1;
    if (entry.anchor != null) {
      const parsed = parseCellRef(String(entry.anchor));
      if (!parsed) throw new Error(`xlsx.write: invalid image anchor "${String(entry.anchor)}"`);
      col = parsed.col;
      row = parsed.row;
    }
    out.push({
      data,
      ext: sniffed.ext,
      col: Math.max(1, Math.floor(col)),
      row: Math.max(1, Math.floor(row)),
      widthPx: typeof entry.width === "number" ? entry.width : sniffed.width || 96,
      heightPx: typeof entry.height === "number" ? entry.height : sniffed.height || 96,
      name: entry.name != null ? String(entry.name) : `image${idx + 1}.${sniffed.ext}`,
    });
  });
  return out;
}

function normalizeValidations(input: unknown): XlsxDataValidation[] {
  if (!Array.isArray(input)) return [];
  const out: XlsxDataValidation[] = [];
  for (const entry of input) {
    if (!isPlainObject(entry)) continue;
    const sqref =
      (entry.sqref != null ? String(entry.sqref) : undefined) ??
      (entry.ref != null ? String(entry.ref) : undefined) ??
      (Array.isArray(entry.cells) ? entry.cells.map(String).join(" ") : undefined);
    if (!sqref) continue;
    const v: XlsxDataValidation = { sqref };
    if (entry.type != null) v.type = String(entry.type);
    if (entry.operator != null) v.operator = String(entry.operator);
    if (entry.allowBlank != null) v.allowBlank = Boolean(entry.allowBlank);
    if (entry.showDropDown != null) v.showDropDown = Boolean(entry.showDropDown);
    if (entry.errorTitle != null) v.errorTitle = String(entry.errorTitle);
    if (entry.error != null) v.error = String(entry.error);
    if (entry.promptTitle != null) v.promptTitle = String(entry.promptTitle);
    if (entry.prompt != null) v.prompt = String(entry.prompt);
    if (entry.formula1 != null) v.formula1 = String(entry.formula1);
    if (entry.formula2 != null) v.formula2 = String(entry.formula2);
    out.push(v);
  }
  return out;
}

function isRowIterable(value: unknown): boolean {
  return (
    value != null &&
    typeof value !== "string" &&
    !Array.isArray(value) &&
    typeof (value as { [Symbol.iterator]?: unknown })[Symbol.iterator] === "function"
  );
}

function normalizeSheet(
  sheetInput: unknown,
  options: XlsxWriteOptions,
  usedNames: Set<string>,
  applyOptionExtras: boolean = true
): NormalizedSheet {
  let name: string | undefined;
  let rowsInput: unknown;
  let sheetOptions: XlsxSheetInput = {};
  if (Array.isArray(sheetInput) || isRowIterable(sheetInput)) {
    rowsInput = sheetInput;
    sheetOptions = {};
  } else if (isPlainObject(sheetInput) && ("rows" in sheetInput || "data" in sheetInput || "name" in sheetInput)) {
    name = sheetInput.name as string | undefined;
    rowsInput = sheetInput.rows ?? sheetInput.data;
    sheetOptions = sheetInput;
  } else {
    rowsInput = [sheetInput];
    sheetOptions = {};
  }
  name = sanitizeSheetName(name ?? options.sheetName ?? "Sheet1", usedNames);

  const header = sheetOptions.header ?? options.header ?? true;
  let headerRow: string[] | null = null;
  let rows: unknown[][] = [];
  const input = isRowIterable(rowsInput) ? [...(rowsInput as Iterable<unknown>)] : rowsInput || [];
  if (
    Array.isArray(input) &&
    input.length > 0 &&
    isPlainObject(input[0]) &&
    !isCellObject(input[0]) &&
    !(input[0] instanceof Date)
  ) {
    const converted = objectsToAoa(input, sheetOptions.fields || options.fields);
    if (header !== false) headerRow = converted.headerRow;
    rows = converted.rows;
  } else {
    rows = ((input || []) as unknown[][]).map((r: unknown) =>
      Array.isArray(r) ? r : [r]
    );
  }
  return {
    name,
    headerRow,
    rows,
    options: sheetOptions,
    comments: normalizeComments(
      sheetOptions.comments ?? (applyOptionExtras ? options.comments : undefined)
    ),
    images: normalizeImages(sheetOptions.images ?? (applyOptionExtras ? options.images : undefined)),
    dataValidations: normalizeValidations(
      sheetOptions.dataValidations ?? (applyOptionExtras ? options.dataValidations : undefined)
    ),
  };
}

export function normalizeWorkbook(
  data: unknown,
  options: XlsxWriteOptions
): NormalizedSheet[] {
  const used = new Set<string>();
  if (Array.isArray(data)) {
    return [normalizeSheet(data, options, used)];
  }
  if (isPlainObject(data) && Array.isArray(data.sheets)) {
    return data.sheets.map((s, idx) => normalizeSheet(s, options, used, idx === 0));
  }
  return [normalizeSheet(data, options, used)];
}

/* ------------------------------------------------------------------ */
/* Sheet options helpers                                               */
/* ------------------------------------------------------------------ */

function normalizeColumnWidths(
  sheetOptions: XlsxSheetInput,
  options: XlsxWriteOptions
): Array<{ col: number; width?: number; hidden?: boolean }> {
  const input = sheetOptions.columnWidths ?? sheetOptions.columns ?? options.columnWidths;
  const result: Array<{ col: number; width?: number; hidden?: boolean }> = [];
  if (!input) return result;
  if (Array.isArray(input)) {
    input.forEach((entry, idx) => {
      if (entry == null) return;
      if (typeof entry === "number") result.push({ col: idx + 1, width: entry });
      else if (isPlainObject(entry)) {
        result.push({
          col: letterToCol(String(entry.letter || entry.key || colToLetter(idx + 1))),
          width: entry.width as number | undefined,
          hidden: entry.hidden as boolean | undefined,
        });
      }
    });
    return result;
  }
  if (isPlainObject(input)) {
    for (const [key, value] of Object.entries(input)) {
      const col = /^\d+$/.test(key) ? parseInt(key, 10) : letterToCol(key);
      if (typeof value === "number") result.push({ col, width: value });
      else if (isPlainObject(value))
        result.push({
          col,
          width: value.width as number | undefined,
          hidden: value.hidden as boolean | undefined,
        });
    }
  }
  return result.filter((c) => c.width != null || c.hidden);
}

function normalizeFreeze(freeze: unknown): { row: number; col: number } | null {
  if (!freeze) return null;
  if (typeof freeze === "number") return { row: freeze + 1, col: 1 };
  if (typeof freeze === "string") {
    const ref = parseCellRef(freeze);
    return ref ? { row: ref.row, col: ref.col } : null;
  }
  if (isPlainObject(freeze)) {
    if (freeze.xSplit != null || freeze.ySplit != null) {
      return { row: Number(freeze.ySplit || 0) + 1, col: Number(freeze.xSplit || 0) + 1 };
    }
    return { row: Number(freeze.row || 1), col: Number(freeze.col || 1) };
  }
  return null;
}

function normalizeMerges(
  sheetOptions: XlsxSheetInput,
  options: XlsxWriteOptions
): string[] {
  const input = (sheetOptions.merges ?? options.merges ?? []) as unknown[];
  const out: string[] = [];
  for (const merge of input || []) {
    if (typeof merge === "string") out.push(merge);
    else if (isPlainObject(merge)) {
      if (merge.range) out.push(String(merge.range));
      else if (merge.from && merge.to) out.push(`${merge.from}:${merge.to}`);
      else if (merge.start && merge.end) out.push(`${merge.start}:${merge.end}`);
    } else if (Array.isArray(merge) && merge.length === 4) {
      const [r1, c1, r2, c2] = merge;
      out.push(`${cellRef(Number(c1), Number(r1))}:${cellRef(Number(c2), Number(r2))}`);
    }
  }
  return out;
}

function normalizeRangeRef(value: unknown, dimension: string): string | null {
  if (value == null || value === false) return null;
  if (value === true) return dimension;
  if (typeof value === "string") return value;
  if (isPlainObject(value) && value.ref) return String(value.ref);
  return null;
}

/* ------------------------------------------------------------------ */
/* Sheet XML builder                                                   */
/* ------------------------------------------------------------------ */

function sharedStringIndex(ctx: SheetBuildContext, text: string): number {
  if (ctx.ssMap.has(text)) return ctx.ssMap.get(text)!;
  const idx = ctx.sharedStrings.length;
  ctx.ssMap.set(text, idx);
  ctx.sharedStrings.push(text);
  return idx;
}

function encodeCell(
  rawCell: unknown,
  ctx: SheetBuildContext,
  rowIdx: number,
  colIdx: number,
  isHeaderRow: boolean
): { xml: string; hasValue: boolean } {
  let cell = isCellObject(rawCell) ? { ...rawCell } : { v: rawCell };
  const options = ctx.options;

  let styleInput: XlsxStyleInput | null | undefined = cell.s;
  if (styleInput == null && typeof options.cellStyle === "function") {
    styleInput = options.cellStyle(rowIdx, colIdx, cell.v, ctx.sheetName ?? "");
  }
  if (styleInput == null && isHeaderRow && options.headerStyle !== false) {
    styleInput = (options.headerStyle ?? "header") as XlsxStyleInput;
  }
  if (cell.v instanceof Date && styleInput == null && !cell.f) {
    styleInput = { numFmt: options.dateFormat || "yyyy-mm-dd" };
  }
  // User hook: transformCell({value, style, row, col, sheet}) may return a partial override.
  if (typeof options.hooks?.transformCell === "function") {
    const replacement = options.hooks.transformCell({
      value: cell.v,
      formula: cell.f,
      style: styleInput,
      row: rowIdx,
      col: colIdx,
      sheet: ctx.sheetName ?? "",
    });
    if (replacement && typeof replacement === "object") {
      if ("value" in replacement) cell.v = replacement.value;
      if ("formula" in replacement) cell.f = replacement.formula;
      if ("style" in replacement) styleInput = replacement.style;
    }
  }

  const styleIdx = ctx.registry.resolve(styleInput);
  const ref = cellRef(colIdx + 1, rowIdx + 1);
  const attrs: Record<string, string | number> = { r: ref };
  if (styleIdx) attrs.s = styleIdx;

  const formula = cell.f ? String(cell.f).replace(/^=/, "") : null;
  let value = cell.v;

  if (value == null && !formula) {
    if (!styleIdx) return { xml: "", hasValue: false };
    return { xml: elem("c", attrs), hasValue: false };
  }

  if (formula) {
    let cached;
    let cachedType = null;
    if (value instanceof Date) {
      cached = String(dateToSerial(value));
    } else if (typeof value === "boolean") {
      cached = value ? "1" : "0";
      cachedType = "b";
    } else if (typeof value === "string") {
      cached = value;
      cachedType = cell.t === "e" ? "e" : "str";
    } else if (value == null) {
      cached = "0";
    } else {
      cached = String(value);
    }
    if (cachedType) attrs.t = cachedType;
    return {
      xml: elem("c", attrs, raw(elem("f", null, raw(escapeXml(formula))) + elem("v", null, raw(cached)))),
      hasValue: true,
    };
  }

  const cellXml = (inner: string): string => elem("c", attrs, raw(inner));
  const vXml = (content: string): string => elem("v", null, raw(content));

  if (cell.t === "e") {
    attrs.t = "e";
    return { xml: cellXml(vXml(escapeXml(String(value)))), hasValue: true };
  }
  if (value instanceof Date) {
    return { xml: cellXml(vXml(String(dateToSerial(value)))), hasValue: true };
  }
  if (typeof value === "string") {
    attrs.t = "s";
    const idx = sharedStringIndex(ctx, value);
    return { xml: cellXml(vXml(String(idx))), hasValue: true };
  }
  if (typeof value === "boolean") {
    attrs.t = "b";
    return { xml: cellXml(vXml(value ? "1" : "0")), hasValue: true };
  }
  if (typeof value === "number") {
    if (!Number.isFinite(value)) {
      attrs.t = "e";
      return { xml: cellXml(vXml("#NUM!")), hasValue: true };
    }
    return { xml: cellXml(vXml(String(value))), hasValue: true };
  }
  // Fallback: stringify anything else.
  attrs.t = "s";
  const idx = sharedStringIndex(ctx, String(value));
  return { xml: cellXml(vXml(String(idx))), hasValue: true };
}

interface SheetRelPlan {
  drawing?: string;
  legacyDrawing?: string;
  comments?: string;
}

function sheetRelPlan(sheet: NormalizedSheet): SheetRelPlan {
  const plan: SheetRelPlan = {};
  let next = 1;
  if (sheet.images.length > 0) plan.drawing = `rId${next++}`;
  if (sheet.comments.length > 0) {
    plan.legacyDrawing = `rId${next++}`;
    plan.comments = `rId${next++}`;
  }
  return plan;
}

const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function commentsXml(comments: XlsxCommentInput[]): string {
  const authors: string[] = [];
  const authorIds = comments.map((c) => {
    const name = c.author ?? "";
    let idx = authors.indexOf(name);
    if (idx === -1) {
      idx = authors.length;
      authors.push(name);
    }
    return idx;
  });
  const items = comments
    .map((c, i) => {
      const lines = String(c.text).split("\n");
      const textXml =
        lines.length === 1
          ? elem("t", lines[0] ? null : { "xml:space": "preserve" }, raw(escapeXml(lines[0])))
          : lines
              .map((line) =>
                elem("p", null, raw(elem("r", null, raw(elem("t", null, raw(escapeXml(line)))))))
              )
              .join("");
      return elem(
        "comment",
        { ref: c.ref, authorId: authorIds[i] },
        raw(elem("text", null, raw(textXml)))
      );
    })
    .join("");
  return (
    XML_DECL +
    elem(
      "comments",
      { xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main" },
      raw(
        elem("authors", null, raw(authors.map((a) => elem("author", null, raw(escapeXml(a)))).join(""))) +
          elem("commentList", null, raw(items))
      )
    )
  );
}

function commentsVmlXml(comments: XlsxCommentInput[]): string {
  const shapes = comments
    .map((c, i) => {
      const cell = parseCellRef(c.ref);
      const col0 = (cell?.col ?? 1) - 1;
      const row0 = (cell?.row ?? 1) - 1;
      const marginLeft = col0 * 64 + 56;
      const marginTop = row0 * 15 + 15;
      const text = String(c.text)
        .split("\n")
        .map((line) => escapeXml(line))
        .join("<br/>");
      return (
        `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" ` +
        `style="position:absolute;margin-left:${marginLeft}pt;margin-top:${marginTop}pt;width:96pt;height:59.25pt;z-index:1;visibility:hidden" ` +
        `fillcolor="#ffffe1" o:insetmode="auto">` +
        `<v:fill color2="#ffffe1"/><o:shadow color="black" obscured="t"/>` +
        `<o:textbox style="mso-fit-shape-to-text:t"><div style="text-align:left">` +
        `<font face="Tahoma" size="8">${text}</font></div></o:textbox>` +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>` +
        `<x:Anchor>${col0}, 15, ${row0}, 31, ${col0 + 4}, 15, ${row0 + 3}, 31</x:Anchor>` +
        `<x:AutoFill>False</x:AutoFill><x:Row>${row0}</x:Row><x:Column>${col0}</x:Column>` +
        `</x:ClientData></v:shape>`
      );
    })
    .join("");
  return (
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ` +
    `xmlns:x="urn:schemas-microsoft-com:office:excel">` +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="single" data="1"/></o:shapelayout>` +
    `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">` +
    `<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>` +
    `<o:lock v:ext="edit" text="False" shapetype="True"/>` +
    `<v:textbox style="mso-fit-shape-to-text:t"/></v:shapetype>` +
    shapes +
    `</xml>`
  );
}

function drawingXml(images: NormalizedImage[]): string {
  const anchors = images
    .map((img, i) => {
      const cx = Math.round(img.widthPx * 9525);
      const cy = Math.round(img.heightPx * 9525);
      return elem(
        "xdr:oneCellAnchor",
        null,
        raw(
          elem(
            "xdr:from",
            null,
            raw(
              elem("xdr:col", null, raw(String(img.col - 1))) +
                elem("xdr:colOff", null, raw("0")) +
                elem("xdr:row", null, raw(String(img.row - 1))) +
                elem("xdr:rowOff", null, raw("0"))
            )
          ) +
            elem("xdr:ext", { cx, cy }) +
            elem(
              "xdr:pic",
              null,
              raw(
                elem(
                  "xdr:nvPicPr",
                  null,
                  raw(
                    elem("xdr:cNvPr", { id: i + 2, name: img.name }) +
                      elem("xdr:cNvPicPr", null, raw(elem("a:picLocks", { noChangeAspect: 1 })))
                  )
                ) +
                  elem(
                    "xdr:blipFill",
                    null,
                    raw(
                      elem("a:blip", { "r:embed": `rId${i + 1}` }) +
                        elem("a:stretch", null, raw(elem("a:fillRect", null)))
                    )
                  ) +
                  elem(
                    "xdr:spPr",
                    null,
                    raw(
                      elem(
                        "a:xfrm",
                        null,
                        raw(
                          elem("a:off", { x: 0, y: 0 }) + elem("a:ext", { cx, cy })
                        )
                      ) +
                        elem("a:prstGeom", { prst: "rect" }, raw(elem("a:avLst", null)))
                    )
                  )
              )
            ) +
            elem("xdr:clientData", null)
        )
      );
    })
    .join("");
  return (
    XML_DECL +
    elem(
      "xdr:wsDr",
      {
        "xmlns:xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      },
      raw(anchors)
    )
  );
}

function buildSheetXml(sheet: NormalizedSheet, ctx: SheetBuildContext): string {
  const { options } = ctx;
  const sheetOptions = sheet.options || {};
  const allRows = sheet.headerRow ? [sheet.headerRow, ...sheet.rows] : sheet.rows;
  const rowHeights = sheetOptions.rowHeights ?? options.rowHeights;
  const hiddenRows = new Set(sheetOptions.hiddenRows ?? options.hiddenRows ?? []);

  let maxRow = 0;
  let maxCol = 0;
  const rowXmls: string[] = [];
  allRows.forEach((row, rIdx) => {
    const cells: string[] = [];
    (row || []).forEach((rawCell, cIdx) => {
      const encoded = encodeCell(rawCell, ctx, rIdx, cIdx, rIdx === 0 && !!sheet.headerRow);
      if (encoded.xml) {
        cells.push(encoded.xml);
        if (encoded.hasValue) {
          if (rIdx + 1 > maxRow) maxRow = rIdx + 1;
          if (cIdx + 1 > maxCol) maxCol = cIdx + 1;
        }
      }
    });
    const rowAttrs: Record<string, string | number> = { r: rIdx + 1 };
    const height = Array.isArray(rowHeights) ? rowHeights[rIdx] : undefined;
    if (height != null) {
      rowAttrs.ht = height;
      rowAttrs.customFormat = 1;
    }
    if (hiddenRows.has(rIdx + 1)) rowAttrs.hidden = 1;
    rowXmls.push(elem("row", rowAttrs, raw(cells.join(""))));
  });

  const dimension =
    sheetOptions.dimension || options.dimension ||
    (maxRow > 0 && maxCol > 0 ? `A1:${cellRef(maxCol, maxRow)}` : "A1");

  // sheetViews + freeze pane
  const freeze = normalizeFreeze(sheetOptions.freeze ?? options.freeze);
  let paneXml = "";
  let selectionXml = "";
  const showGridLines = sheetOptions.showGridLines ?? options.showGridLines;
  if (freeze && (freeze.row > 1 || freeze.col > 1)) {
    const xSplit = freeze.col - 1;
    const ySplit = freeze.row - 1;
    const topLeft = cellRef(freeze.col, freeze.row);
    const activePane = xSplit > 0 && ySplit > 0 ? "bottomRight" : ySplit > 0 ? "bottomLeft" : "topRight";
    paneXml = elem("pane", {
      xSplit: xSplit || undefined,
      ySplit: ySplit || undefined,
      topLeftCell: topLeft,
      activePane,
      state: "frozen",
    });
    selectionXml =
      elem("selection", { pane: activePane, activeCell: topLeft, sqref: topLeft }) +
      (activePane === "bottomRight"
        ? elem("selection", { pane: "topRight", activeCell: topLeft, sqref: topLeft }) +
          elem("selection", { pane: "bottomLeft", activeCell: topLeft, sqref: topLeft })
        : "");
  }
  const sheetView = elem(
    "sheetView",
    {
      workbookViewId: 0,
      showGridLines: showGridLines === false ? 0 : undefined,
      tabSelected: ctx.sheetIndex === 0 ? 1 : undefined,
    },
    raw(paneXml + selectionXml)
  );

  const widths = normalizeColumnWidths(sheetOptions, options);
  const colsXml =
    widths.length === 0
      ? ""
      : elem(
          "cols",
          null,
          raw(
            widths
              .map((c) =>
                elem("col", {
                  min: c.col,
                  max: c.col,
                  width: c.width,
                  customWidth: c.width != null ? 1 : undefined,
                  hidden: c.hidden ? 1 : undefined,
                })
              )
              .join("")
          )
        );

  const sheetPrParts = [];
  const tabColor = sheetOptions.tabColor ?? options.tabColor;
  if (tabColor) {
    sheetPrParts.push(elem("tabColor", { rgb: normalizeColor(tabColor) }));
  }
  const sheetPr = sheetPrParts.length ? elem("sheetPr", null, raw(sheetPrParts.join(""))) : "";

  const autoFilterRef = normalizeRangeRef(sheetOptions.autoFilter ?? options.autoFilter, dimension);
  const autoFilterXml = autoFilterRef ? elem("autoFilter", { ref: autoFilterRef }) : "";

  const merges = normalizeMerges(sheetOptions, options);
  const mergesXml =
    merges.length === 0
      ? ""
      : elem("mergeCells", { count: merges.length }, raw(merges.map((m) => elem("mergeCell", { ref: m })).join("")));

  const validationsXml =
    sheet.dataValidations.length === 0
      ? ""
      : elem(
          "dataValidations",
          { count: sheet.dataValidations.length },
          raw(
            sheet.dataValidations
              .map((v) => {
                const hasError = v.error != null || v.errorTitle != null;
                const hasPrompt = v.prompt != null || v.promptTitle != null;
                const attrs: Record<string, string | number | undefined> = {
                  type: v.type,
                  operator: v.operator,
                  sqref: v.sqref,
                  allowBlank: v.allowBlank ? 1 : undefined,
                  // Excel stores showDropDown inverted: "1" hides the arrow.
                  showDropDown:
                    v.showDropDown === undefined ? undefined : v.showDropDown ? 0 : 1,
                  errorStyle: hasError ? "stop" : undefined,
                  showErrorMessage: hasError ? 1 : undefined,
                  errorTitle: v.errorTitle,
                  error: v.error,
                  promptTitle: v.promptTitle,
                  prompt: v.prompt,
                  showInputMessage: hasPrompt ? 1 : undefined,
                };
                const inner =
                  (v.formula1 != null
                    ? elem("formula1", null, raw(escapeXml(v.formula1)))
                    : "") +
                  (v.formula2 != null
                    ? elem("formula2", null, raw(escapeXml(v.formula2)))
                    : "");
                return elem("dataValidation", attrs, raw(inner));
              })
              .join("")
          )
        );

  const margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3, ...(sheetOptions.pageMargins ?? options.pageMargins ?? {}) };
  const pageMarginsXml = elem("pageMargins", margins);

  const pageSetupInput = (sheetOptions.pageSetup ?? options.pageSetup) as
    | XlsxWriteOptions["pageSetup"]
    | undefined;
  const pageSetupXml = pageSetupInput
    ? elem("pageSetup", {
        orientation: pageSetupInput.orientation,
        paperSize: pageSetupInput.paperSize,
        fitToWidth: pageSetupInput.fitToWidth,
        fitToHeight: pageSetupInput.fitToHeight,
        fitToPage: pageSetupInput.fitToWidth != null || pageSetupInput.fitToHeight != null ? 1 : pageSetupInput.fitToPage,
      })
    : "";

  const plan = sheetRelPlan(sheet);
  const drawingXmlPart = plan.drawing ? elem("drawing", { "r:id": plan.drawing }) : "";
  const legacyXmlPart = plan.legacyDrawing
    ? elem("legacyDrawing", { "r:id": plan.legacyDrawing })
    : "";
  const worksheetAttrs: Record<string, string> = {
    xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  };
  if (plan.drawing || plan.legacyDrawing) {
    worksheetAttrs["xmlns:r"] = REL_BASE;
  }

  return (
    XML_DECL +
    elem(
      "worksheet",
      worksheetAttrs,
      raw(sheetPr),
      raw(elem("dimension", { ref: dimension })),
      raw(elem("sheetViews", null, raw(sheetView))),
      raw(elem("sheetFormatPr", { defaultRowHeight: 15 })),
      raw(colsXml),
      raw(elem("sheetData", null, raw(rowXmls.join("")))),
      raw(autoFilterXml),
      raw(mergesXml),
      raw(validationsXml),
      raw(pageMarginsXml),
      raw(pageSetupXml),
      raw(drawingXmlPart),
      raw(legacyXmlPart)
    )
  );
}

/* ------------------------------------------------------------------ */
/* Workbook-level parts                                                */
/* ------------------------------------------------------------------ */

function corePropsXml(options: XlsxWriteOptions, sheetsCount: number): string {
  const now = (options.modified instanceof Date ? options.modified : new Date()).toISOString();
  const created = (options.created instanceof Date ? options.created : new Date()).toISOString();
  const creator = options.creator || "officelite";
  const title = options.title || "";
  return (
    XML_DECL +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    (title ? elem("dc:title", null, raw(escapeXml(title))) : "<dc:title/>") +
    elem("dc:creator", null, raw(escapeXml(creator))) +
    elem("cp:lastModifiedBy", null, raw(escapeXml(creator))) +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${escapeXml(created)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${escapeXml(now)}</dcterms:modified>` +
    `</cp:coreProperties>`
  );
}

/**
 * Write an XLSX file.
 * @param {*} data Array-of-arrays, array-of-objects, single sheet, or {sheets:[...]}.
 * @param {object} [options] sheetName, header, headerStyle, styles, cellStyle,
 *   columnWidths, freeze, autoFilter, merges, dateFormat, creator, title,
 *   compression ("deflate"|"store"), parts (raw part overrides),
 *   onBeforeWrite(parts), hooks.transformCell.
 * @returns {Uint8Array}
 */
export function writeXlsx(data: unknown, options: XlsxWriteOptions = {}): Uint8Array {
  if (data == null) throw new TypeError("xlsx.write: data is required");
  const sheets = normalizeWorkbook(data, options);
  if (sheets.length === 0) throw new Error("xlsx.write: workbook has no sheets");

  const registry = new StyleRegistry(options.styles);
  const ctx: SheetBuildContext = {
    registry,
    sharedStrings: [],
    ssMap: new Map<string, number>(),
    options,
    sheetName: null,
    sheetIndex: 0,
  };
  const sheetXmls = sheets.map((sheet, idx) => {
    ctx.sheetName = sheet.name;
    ctx.sheetIndex = idx;
    return buildSheetXml(sheet, ctx);
  });
  const stylesXml = registry.toXml();
  const hasSharedStrings = ctx.sharedStrings.length > 0;
  const sharedStringsXml = hasSharedStrings
    ? XML_DECL +
      elem(
        "sst",
        {
          xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          count: ctx.sharedStrings.length,
          uniqueCount: ctx.sharedStrings.length,
        },
        raw(
          ctx.sharedStrings
            .map((text) => {
              const preserve = /^\s|\s$/.test(text);
              return elem("si", null, raw(elem("t", preserve ? { "xml:space": "preserve" } : null, raw(escapeXml(text)))));
            })
            .join("")
        )
      )
    : null;

  const workbookXml =
    XML_DECL +
    elem(
      "workbook",
      { xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships" },
      raw(
        elem(
          "sheets",
          null,
          raw(
            sheets
              .map((sheet, i) =>
                elem("sheet", {
                  name: sheet.name,
                  sheetId: i + 1,
                  state: sheet.options?.state,
                  "r:id": `rId${i + 1}`,
                })
              )
              .join("")
          )
        )
      )
    );

  const stylesRelId = sheets.length + 1;
  const sharedRelId = sheets.length + 2;
  const workbookRels =
    XML_DECL +
    elem(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      raw(
        sheets.map((_, i) => elem("Relationship", { Id: `rId${i + 1}`, Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet", Target: `worksheets/sheet${i + 1}.xml` })).join("") +
          elem("Relationship", { Id: `rId${stylesRelId}`, Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", Target: "styles.xml" }) +
          (hasSharedStrings
            ? elem("Relationship", { Id: `rId${sharedRelId}`, Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings", Target: "sharedStrings.xml" })
            : "")
      )
    );

  const rootRels =
    XML_DECL +
    elem(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      raw(
        elem("Relationship", { Id: "rId1", Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", Target: "xl/workbook.xml" }) +
          elem("Relationship", { Id: "rId2", Type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", Target: "docProps/core.xml" })
      )
    );

  const imageContentTypes: Record<string, string> = {
    png: "image/png",
    jpg: "image/jpeg",
    gif: "image/gif",
    bmp: "image/bmp",
  };
  const usedImageExts = new Set<string>();
  for (const s of sheets) for (const img of s.images) usedImageExts.add(img.ext);
  const sheetExtrasXml = sheets
    .map((s, i) => {
      let extra = "";
      if (s.images.length > 0) {
        extra += elem("Override", { PartName: `/xl/drawings/drawing${i + 1}.xml`, ContentType: "application/vnd.openxmlformats-officedocument.drawing+xml" });
      }
      if (s.comments.length > 0) {
        extra += elem("Override", { PartName: `/xl/comments${i + 1}.xml`, ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml" });
      }
      return extra;
    })
    .join("");

  const contentTypes =
    XML_DECL +
    elem(
      "Types",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/content-types" },
      raw(
        elem("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" }) +
          elem("Default", { Extension: "xml", ContentType: "application/xml" }) +
          [...usedImageExts]
            .map((ext) => elem("Default", { Extension: ext, ContentType: imageContentTypes[ext] || "application/octet-stream" }))
            .join("") +
          (sheets.some((s) => s.comments.length > 0)
            ? elem("Default", { Extension: "vml", ContentType: "application/vnd.openxmlformats-officedocument.vmlDrawing" })
            : "") +
          elem("Override", { PartName: "/xl/workbook.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" }) +
          sheets.map((_, i) => elem("Override", { PartName: `/xl/worksheets/sheet${i + 1}.xml`, ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" })).join("") +
          sheetExtrasXml +
          elem("Override", { PartName: "/xl/styles.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" }) +
          (hasSharedStrings
            ? elem("Override", { PartName: "/xl/sharedStrings.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml" })
            : "") +
          elem("Override", { PartName: "/docProps/core.xml", ContentType: "application/vnd.openxmlformats-package.core-properties+xml" })
      )
    );

  const parts: Record<string, string | Uint8Array | null> = {
    "[Content_Types].xml": contentTypes,
    "_rels/.rels": rootRels,
    "docProps/core.xml": corePropsXml(options, sheets.length),
    "xl/workbook.xml": workbookXml,
    "xl/_rels/workbook.xml.rels": workbookRels,
    "xl/styles.xml": stylesXml,
  };
  if (sharedStringsXml) parts["xl/sharedStrings.xml"] = sharedStringsXml;
  let mediaCounter = 0;
  sheets.forEach((sheet, i) => {
    parts[`xl/worksheets/sheet${i + 1}.xml`] = sheetXmls[i];
    const plan = sheetRelPlan(sheet);
    if (plan.drawing || plan.legacyDrawing || plan.comments) {
      let rels = "";
      if (plan.drawing) {
        rels += elem("Relationship", {
          Id: plan.drawing,
          Type: `${REL_BASE}/drawing`,
          Target: `../drawings/drawing${i + 1}.xml`,
        });
      }
      if (plan.legacyDrawing) {
        rels += elem("Relationship", {
          Id: plan.legacyDrawing,
          Type: `${REL_BASE}/vmlDrawing`,
          Target: `../drawings/vmlDrawing${i + 1}.vml`,
        });
      }
      if (plan.comments) {
        rels += elem("Relationship", {
          Id: plan.comments,
          Type: `${REL_BASE}/comments`,
          Target: `../comments${i + 1}.xml`,
        });
      }
      parts[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] =
        XML_DECL +
        elem(
          "Relationships",
          { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
          raw(rels)
        );
    }
    if (sheet.images.length > 0) {
      const drawingRels: string[] = [];
      sheet.images.forEach((img, k) => {
        mediaCounter++;
        const mediaName = `image${mediaCounter}.${img.ext}`;
        parts[`xl/media/${mediaName}`] = img.data;
        drawingRels.push(
          elem("Relationship", {
            Id: `rId${k + 1}`,
            Type: `${REL_BASE}/image`,
            Target: `../media/${mediaName}`,
          })
        );
      });
      parts[`xl/drawings/drawing${i + 1}.xml`] = drawingXml(sheet.images);
      parts[`xl/drawings/_rels/drawing${i + 1}.xml.rels`] =
        XML_DECL +
        elem(
          "Relationships",
          { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
          raw(drawingRels.join(""))
        );
    }
    if (sheet.comments.length > 0) {
      parts[`xl/comments${i + 1}.xml`] = commentsXml(sheet.comments);
      parts[`xl/drawings/vmlDrawing${i + 1}.vml`] = commentsVmlXml(sheet.comments);
    }
  });

  applyPartOverrides(parts, options);
  const partList = Object.entries(parts)
    .filter(([, content]) => content != null)
    .map(([name, content]) => ({ name, data: content as string | Uint8Array }));
  return zipWrite(partList, {
    compression: options.compression ?? "deflate",
    modified: options.modified,
  });
}

async function collectAsyncIterable(value: unknown): Promise<unknown[]> {
  const out: unknown[] = [];
  for await (const item of value as AsyncIterable<unknown>) out.push(item);
  return out;
}

function isAsyncIterable(value: unknown): boolean {
  return (
    value != null &&
    typeof value !== "string" &&
    typeof (value as { [Symbol.asyncIterator]?: unknown })[Symbol.asyncIterator] === "function"
  );
}

async function materializeAsyncRows(data: unknown): Promise<unknown> {
  if (isAsyncIterable(data)) return collectAsyncIterable(data);
  if (isPlainObject(data)) {
    if (Array.isArray(data.sheets)) {
      const sheets = await Promise.all(
        data.sheets.map(async (sheet: unknown) => {
          if (isPlainObject(sheet)) {
            const copy: Record<string, unknown> = { ...sheet };
            if (isAsyncIterable(copy.rows)) copy.rows = await collectAsyncIterable(copy.rows);
            if (isAsyncIterable(copy.data)) copy.data = await collectAsyncIterable(copy.data);
            return copy;
          }
          return isAsyncIterable(sheet) ? collectAsyncIterable(sheet) : sheet;
        })
      );
      return { ...data, sheets };
    }
    const copy: Record<string, unknown> = { ...data };
    if (isAsyncIterable(copy.rows)) copy.rows = await collectAsyncIterable(copy.rows);
    if (isAsyncIterable(copy.data)) copy.data = await collectAsyncIterable(copy.data);
    return copy;
  }
  return data;
}

/**
 * Async variant of writeXlsx for async-iterable rows (e.g. database cursors).
 * Rows are consumed one at a time from the iterable; the finished workbook
 * is still returned as a single Uint8Array.
 */
export async function writeXlsxAsync(
  data: unknown,
  options: XlsxWriteOptions = {}
): Promise<Uint8Array> {
  return writeXlsx(await materializeAsyncRows(data), options);
}

/** Apply options.parts overrides and options.onBeforeWrite(parts) hook. */
export function applyPartOverrides(
  parts: Record<string, string | Uint8Array | null>,
  options: XlsxWriteOptions
): Record<string, string | Uint8Array | null> {
  if (options.parts) {
    for (const [name, content] of Object.entries(options.parts)) {
      parts[name] = content;
    }
  }
  if (typeof options.onBeforeWrite === "function") {
    options.onBeforeWrite(parts);
  }
  return parts;
}

/* ------------------------------------------------------------------ */
/* Reading                                                             */
/* ------------------------------------------------------------------ */

function parseSharedStrings(files: Map<string, Uint8Array>): string[] {
  const text = zipGetText(files, "xl/sharedStrings.xml");
  if (!text) return [];
  const root = parseXml(text);
  return findAll(root, "si").map((si) => {
    // Concatenate all <t> runs except phonetic guides (<rPh>).
    let out = "";
    const walk = (node: XmlNode, inPhonetic: boolean): void => {
      const phonetic = inPhonetic || node.local === "rPh";
      if (node.local === "t" && !phonetic) out += textContent(node);
      for (const c of node.children) walk(c, phonetic);
    };
    walk(si, false);
    return out;
  });
}

function parseStyleFormats(files: Map<string, Uint8Array>): {
  cellXfs: number[];
  customFormats: Map<number, string>;
} {
  const text = zipGetText(files, "xl/styles.xml");
  const cellXfs: number[] = [];
  const customFormats = new Map();
  if (!text) return { cellXfs, customFormats };
  const root = parseXml(text);
  const numFmtsNode = find(root, "numFmts");
  if (numFmtsNode) {
    for (const nf of childrenOf(numFmtsNode, "numFmt")) {
      customFormats.set(parseInt(nf.attrs.numFmtId, 10), nf.attrs.formatCode);
    }
  }
  const cellXfsNode = find(root, "cellXfs");
  if (cellXfsNode) {
    for (const xf of childrenOf(cellXfsNode, "xf")) {
      cellXfs.push(parseInt(xf.attrs.numFmtId || "0", 10));
    }
  }
  return { cellXfs, customFormats };
}

function childrenOf(
  node: XmlNode | null | undefined,
  local?: string
): XmlNode[] {
  return node ? node.children.filter((c) => !local || c.local === local) : [];
}

function sheetIsDateStyle(
  styleIdx: number | null,
  styleInfo: { cellXfs: number[]; customFormats: Map<number, string> }
): boolean {
  if (styleIdx == null || Number.isNaN(styleIdx)) return false;
  const fmtId = styleInfo.cellXfs[styleIdx];
  if (fmtId == null) return false;
  if (DATE_FMT_IDS.has(fmtId)) return true;
  const code = styleInfo.customFormats.get(fmtId) || builtinFormat(fmtId);
  return isDateFormat(code);
}

function parseSheetData(
  sheetXmlText: string,
  sharedStrings: string[],
  styleInfo: { cellXfs: number[]; customFormats: Map<number, string> },
  options: XlsxReadOptions
): {
  rows: unknown[][];
  merges: string[];
  freeze: { col: number; row: number; ref: string | null } | null;
  dimension: string | null;
  columns: XlsxColumnInfo[];
  dataValidations: XlsxDataValidation[];
} {
  const root = parseXml(sheetXmlText);
  const sparse = new Map<number, Map<number, unknown>>(); // rowNumber -> Map(colNumber -> value)
  let maxRow = 0;
  let maxCol = 0;
  const put = (row: number, col: number, value: unknown): void => {
    let rowMap = sparse.get(row);
    if (!rowMap) {
      rowMap = new Map<number, unknown>();
      sparse.set(row, rowMap);
    }
    rowMap.set(col, value);
    if (row > maxRow) maxRow = row;
    if (col > maxCol) maxCol = col;
  };

  const sheetData = find(root, "sheetData");
  let sequentialRow = 0;
  if (sheetData) {
    for (const rowNode of childrenOf(sheetData, "row")) {
      sequentialRow++;
      const rowNum = rowNode.attrs.r ? parseInt(rowNode.attrs.r, 10) : sequentialRow;
      sequentialRow = rowNum;
      let sequentialCol = 0;
      for (const cellNode of childrenOf(rowNode, "c")) {
        sequentialCol++;
        const ref = cellNode.attrs.r ? parseCellRef(cellNode.attrs.r) : null;
        const col = ref ? ref.col : sequentialCol;
        const row = ref ? ref.row : rowNum;
        if (ref) sequentialCol = col;
        const type = cellNode.attrs.t;
        const styleIdx = cellNode.attrs.s != null ? parseInt(cellNode.attrs.s, 10) : null;
        const fNode = child(cellNode, "f");
        const vNode = child(cellNode, "v");
        const isNode = child(cellNode, "is");
        let value = null;
        if (type === "inlineStr" && isNode) {
          value = textContent(isNode);
        } else if (vNode) {
          const rawText = vNode.text;
          if (type === "s") {
            value = sharedStrings[parseInt(rawText, 10)] ?? "";
          } else if (type === "b") {
            value = rawText === "1" || rawText === "true";
          } else if (type === "e" || type === "str") {
            value = rawText;
          } else {
            const num = rawText.trim() === "" ? null : Number(rawText);
            if (num == null || Number.isNaN(num)) value = rawText === "" ? null : rawText;
            else if (options.dates !== false && sheetIsDateStyle(styleIdx, styleInfo)) {
              value = serialToDate(num);
            } else value = num;
          }
        }
        if (options.formulas && fNode) {
          value = { v: value, f: textContent(fNode) };
        }
        if (value !== null && value !== undefined) put(row, col, value);
        else if (options.keepEmptyCells) put(row, col, null);
      }
    }
  }

  const rows = [];
  for (let r = 1; r <= maxRow; r++) {
    const rowArr = new Array(maxCol).fill(null);
    const rowMap = sparse.get(r);
    if (rowMap) for (const [c, v] of rowMap) rowArr[c - 1] = v;
    rows.push(rowArr);
  }
  // Trim trailing all-null rows are already excluded via maxRow.

  const merges = findAll(root, "mergeCell").map((m) => m.attrs.ref).filter(Boolean);
  const pane = find(root, "pane");
  let freeze = null;
  if (pane && pane.attrs.state === "frozen") {
    freeze = {
      col: (parseInt(pane.attrs.xSplit || "0", 10) || 0) + 1,
      row: (parseInt(pane.attrs.ySplit || "0", 10) || 0) + 1,
      ref: pane.attrs.topLeftCell || null,
    };
  }
  const dimensionNode = find(root, "dimension");
  const dimension = dimensionNode?.attrs.ref || null;
  const columns = [];
  const colsNode = find(root, "cols");
  if (colsNode) {
    for (const colNode of childrenOf(colsNode, "col")) {
      const min = parseInt(colNode.attrs.min || "1", 10);
      const max = parseInt(colNode.attrs.max || String(min), 10);
      for (let c = min; c <= max; c++) {
        columns.push({
          col: c,
          letter: colToLetter(c),
          width: colNode.attrs.width != null ? Number(colNode.attrs.width) : undefined,
          hidden: colNode.attrs.hidden === "1" || colNode.attrs.hidden === "true",
        });
      }
    }
  }
  const dataValidations: XlsxDataValidation[] = findAll(root, "dataValidation").map((node) => {
    const v: XlsxDataValidation = {};
    const sqref = node.attrs.sqref;
    if (node.attrs.type) v.type = node.attrs.type;
    if (node.attrs.operator) v.operator = node.attrs.operator;
    if (sqref) {
      v.sqref = sqref;
      const cells: string[] = [];
      let total = 0;
      let tooBig = false;
      for (const part of sqref.split(/\s+/).filter(Boolean)) {
        const range = parseRange(part);
        if (!range) continue;
        const count = (range.maxCol - range.minCol + 1) * (range.maxRow - range.minRow + 1);
        total += count;
        if (total > 10000) {
          tooBig = true;
          break;
        }
        for (let r = range.minRow; r <= range.maxRow; r++) {
          for (let c = range.minCol; c <= range.maxCol; c++) cells.push(cellRef(c, r));
        }
      }
      if (!tooBig && cells.length > 0) v.cells = cells;
    }
    if (node.attrs.allowBlank != null) v.allowBlank = node.attrs.allowBlank === "1" || node.attrs.allowBlank === "true";
    if (node.attrs.showDropDown != null) v.showDropDown = node.attrs.showDropDown !== "1";
    if (node.attrs.errorTitle) v.errorTitle = node.attrs.errorTitle;
    if (node.attrs.error) v.error = node.attrs.error;
    if (node.attrs.promptTitle) v.promptTitle = node.attrs.promptTitle;
    if (node.attrs.prompt) v.prompt = node.attrs.prompt;
    const f1 = child(node, "formula1");
    if (f1) v.formula1 = textContent(f1);
    const f2 = child(node, "formula2");
    if (f2) v.formula2 = textContent(f2);
    return v;
  });
  return { rows, merges, freeze, dimension, columns, dataValidations };
}

/** Convert AOA rows to objects using a header row (0-based index). */
export function rowsToObjects(
  rows: unknown[][],
  headerIndex: number = 0
): Array<Record<string, unknown>> {
  if (!rows || rows.length <= headerIndex) return [];
  const headersRaw = rows[headerIndex] || [];
  const used = new Set();
  const headers = headersRaw.map((h, i) => {
    let name = h == null || h === "" ? `column${i + 1}` : String(h);
    if (used.has(name)) {
      let suffix = 2;
      let candidate = `${name}_${suffix}`;
      while (used.has(candidate)) candidate = `${name}_${++suffix}`;
      name = candidate;
    }
    used.add(name);
    return name;
  });
  return rows.slice(headerIndex + 1).map((row) => {
    const obj: Record<string, unknown> = {};
    headers.forEach((h: string, i: number) => {
      const value = row?.[i] ?? null;
      if (h === "__proto__") {
        // Define as an own property instead of triggering the prototype setter.
        Object.defineProperty(obj, h, {
          value,
          enumerable: true,
          writable: true,
          configurable: true,
        });
      } else {
        obj[h] = value;
      }
    });
    return obj;
  });
}

function normalizeTarget(target: string | undefined): string {
  let t = String(target || "").replace(/\\/g, "/");
  if (t.startsWith("/")) t = t.slice(1);
  if (!t.startsWith("xl/")) t = "xl/" + t;
  return t;
}

interface RelEntry {
  target: string;
  type: string;
}

function parseRelsFile(files: Map<string, Uint8Array>, path: string): Map<string, RelEntry> {
  const map = new Map<string, RelEntry>();
  const text = zipGetText(files, path);
  if (!text) return map;
  const root = parseXml(text);
  for (const rel of findAll(root, "Relationship")) {
    if (rel.attrs.Id) {
      map.set(rel.attrs.Id, { target: rel.attrs.Target || "", type: rel.attrs.Type || "" });
    }
  }
  return map;
}

/** Resolve a relationship target against the directory of its source part. */
function resolvePartPath(sourcePart: string, target: string): string {
  let t = String(target || "").replace(/\\/g, "/");
  if (t.startsWith("/")) return t.slice(1);
  const dir = sourcePart.includes("/") ? sourcePart.slice(0, sourcePart.lastIndexOf("/")) : "";
  const segments = (dir ? dir.split("/") : []).concat(t.split("/"));
  const out: string[] = [];
  for (const seg of segments) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") out.pop();
    else out.push(seg);
  }
  return out.join("/");
}

function relsPathFor(part: string): string {
  const slash = part.lastIndexOf("/");
  if (slash === -1) return `_rels/${part}.rels`;
  return `${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`;
}

function richTextParagraphs(textNode: XmlNode): string {
  const groups = textNode.children.filter((c) => c.local === "p" || c.local === "r");
  if (groups.length === 0) return textContent(textNode);
  return groups
    .map((g) => findAll(g, "t").map((t) => textContent(t)).join(""))
    .join("\n");
}

function parseCommentsPart(files: Map<string, Uint8Array>, part: string): XlsxComment[] {
  const text = zipGetText(files, part);
  if (!text) return [];
  const root = parseXml(text);
  const authors = findAll(root, "author").map((a) => textContent(a));
  const comments: XlsxComment[] = [];
  for (const node of findAll(root, "comment")) {
    const textNode = child(node, "text");
    const authorId = parseInt(node.attrs.authorId || "", 10);
    comments.push({
      ref: node.attrs.ref || "",
      author: Number.isFinite(authorId) ? authors[authorId] : undefined,
      text: textNode ? richTextParagraphs(textNode) : "",
    });
  }
  return comments;
}

function childOf(node: XmlNode | null | undefined, local: string): XmlNode | null {
  return node ? child(node, local) : null;
}

function chartStringValue(node: XmlNode | null | undefined): string | undefined {
  if (!node) return undefined;
  const fromFormula = textContent(childOf(childOf(node, "strRef"), "f")) || undefined;
  if (fromFormula) return fromFormula;
  const cache = childOf(node, "strCache");
  const cached = cache ? find(cache, "v") : null;
  return (cached ? textContent(cached) : "") || undefined;
}

function refOf(container: XmlNode | null | undefined, refLocal: string): string | undefined {
  const refNode = childOf(container, refLocal);
  if (!refNode) return undefined;
  const f = find(refNode, "f");
  return (f ? textContent(f) : "") || undefined;
}

function parseChartPart(files: Map<string, Uint8Array>, part: string): XlsxChart | null {
  const text = zipGetText(files, part);
  if (!text) return null;
  const root = parseXml(text);
  const plotArea = find(root, "plotArea");
  let type = "unknown";
  if (plotArea) {
    for (const n of plotArea.children) {
      if (n.local.endsWith("Chart")) {
        type = n.local.slice(0, -"Chart".length) || "unknown";
        break;
      }
    }
  }
  const titleNode = find(root, "title");
  const title = titleNode ? findAll(titleNode, "t").map((t) => textContent(t)).join("") : "";
  const series: XlsxChartSeries[] = findAll(root, "ser").map((ser) => {
    const entry: XlsxChartSeries = {};
    const name = chartStringValue(child(ser, "tx"));
    if (name) entry.name = name;
    const values = refOf(child(ser, "val"), "numRef");
    if (values) entry.values = values;
    const catNode = child(ser, "cat");
    const categories = refOf(childOf(catNode, "numRef"), "f") || refOf(childOf(catNode, "strRef"), "f");
    if (categories) entry.categories = categories;
    return entry;
  });
  const chart: XlsxChart = { target: part, type, series };
  if (title) chart.title = title;
  return chart;
}

interface SheetExtras {
  comments: XlsxComment[];
  images: XlsxImage[];
  charts: XlsxChart[];
  hyperlinks: XlsxHyperlink[];
}

function readSheetExtras(
  files: Map<string, Uint8Array>,
  sheetPart: string,
  sheetXmlText: string,
  options: XlsxReadOptions
): SheetExtras {
  const extras: SheetExtras = { comments: [], images: [], charts: [], hyperlinks: [] };
  const rels = parseRelsFile(files, relsPathFor(sheetPart));
  const byType = (suffix: string): Array<[string, RelEntry]> =>
    [...rels.entries()].filter(([, e]) => e.type.endsWith(suffix));

  if (options.includeComments !== false) {
    for (const [, rel] of byType("/comments")) {
      extras.comments.push(...parseCommentsPart(files, resolvePartPath(sheetPart, rel.target)));
    }
  }

  if (options.includeHyperlinks !== false) {
    const sheetRoot = parseXml(sheetXmlText);
    for (const link of findAll(sheetRoot, "hyperlink")) {
      const relId = link.attrs["r:id"];
      const rel = relId ? rels.get(relId) : undefined;
      const entry: XlsxHyperlink = { ref: link.attrs.ref || "" };
      if (rel?.target) entry.target = rel.target;
      if (link.attrs.location) entry.location = link.attrs.location;
      if (link.attrs.display) entry.display = link.attrs.display;
      if (entry.target || entry.location) extras.hyperlinks.push(entry);
    }
  }

  const wantMedia = options.includeImages !== false;
  const wantCharts = options.includeCharts !== false;
  if (wantMedia || wantCharts) {
    for (const [, rel] of byType("/drawing")) {
      const drawingPart = resolvePartPath(sheetPart, rel.target);
      const drawingText = zipGetText(files, drawingPart);
      if (!drawingText) continue;
      const drawingRels = parseRelsFile(files, relsPathFor(drawingPart));
      const drawingRoot = parseXml(drawingText);
      const anchors = new Map<string, { col?: number; row?: number }>();
      for (const anchorNode of [...findAll(drawingRoot, "twoCellAnchor"), ...findAll(drawingRoot, "oneCellAnchor")]) {
        const from = child(anchorNode, "from");
        const col = from ? parseInt(child(from, "col")?.text || "", 10) : NaN;
        const row = from ? parseInt(child(from, "row")?.text || "", 10) : NaN;
        for (const blip of findAll(anchorNode, "blip")) {
          const embed = blip.attrs["r:embed"];
          if (embed) {
            anchors.set(embed, {
              col: Number.isFinite(col) ? col + 1 : undefined,
              row: Number.isFinite(row) ? row + 1 : undefined,
            });
          }
        }
      }
      for (const [id, drel] of drawingRels) {
        if (drel.type.endsWith("/image")) {
          const target = resolvePartPath(drawingPart, drel.target);
          const anchor = anchors.get(id);
          const image: XlsxImage = {
            name: target.slice(target.lastIndexOf("/") + 1),
            target,
          };
          if (wantMedia) {
            const data = files.get(target);
            if (data) image.data = data;
          }
          if (anchor?.col != null) image.col = anchor.col;
          if (anchor?.row != null) image.row = anchor.row;
          extras.images.push(image);
        } else if (wantCharts && drel.type.endsWith("/chart")) {
          const chart = parseChartPart(files, resolvePartPath(drawingPart, drel.target));
          if (chart) extras.charts.push(chart);
        }
      }
    }
  }
  return extras;
}

/**
 * Read an XLSX file.
 * @param {Uint8Array|ArrayBuffer|string|Blob} input
 * @param {object} [options]
 * @param {number|string|Array} [options.sheet] Index, name, or list. Default: all sheets.
 * @param {boolean} [options.asObjects=false] Also attach sheet.data as objects.
 * @param {number} [options.headerRow=0] Header row index for asObjects (0-based).
 * @param {boolean} [options.formulas=false] Return {v,f} for formula cells.
 * @param {boolean} [options.dates=true] Convert date-formatted serials to Date.
 * @returns {Promise<{sheetNames:string[], sheets:Array, props:object}>}
 */
export async function readXlsx(
  input: BytesInput | Blob,
  options: XlsxReadOptions = {}
): Promise<XlsxWorkbook> {
  const bytes = await toBytesAsync(input);
  let files;
  try {
    files = zipRead(bytes).files;
  } catch (err) {
    throw new Error(`xlsx.read: ${(err as Error).message}`);
  }
  const workbookText = zipGetText(files, "xl/workbook.xml");
  if (!workbookText) throw new Error("xlsx.read: not an XLSX file (xl/workbook.xml missing)");
  const workbook = parseXml(workbookText);
  const sheetsNode = find(workbook, "sheets");
  const sheetNodes = childrenOf(sheetsNode, "sheet");

  const rels = new Map();
  const relsText = zipGetText(files, "xl/_rels/workbook.xml.rels");
  if (relsText) {
    const relsRoot = parseXml(relsText);
    for (const rel of findAll(relsRoot, "Relationship")) {
      rels.set(rel.attrs.Id, rel.attrs.Target);
    }
  }

  const sharedStrings = parseSharedStrings(files);
  const styleInfo = parseStyleFormats(files);

  const allSheets = sheetNodes.map((node, idx) => ({
    name: node.attrs.name || `Sheet${idx + 1}`,
    sheetId: node.attrs.sheetId,
    state: node.attrs.state || "visible",
    relId: node.attrs["r:id"] || node.attrs.id,
    index: idx,
  }));

  let selected = allSheets;
  if (options.sheet != null) {
    const wanted = Array.isArray(options.sheet) ? options.sheet : [options.sheet];
    selected = wanted
      .map((w) => {
        if (typeof w === "number") return allSheets[w];
        return (
          allSheets.find((s) => s.name === String(w)) ||
          allSheets.find((s) => s.name.toLowerCase() === String(w).toLowerCase())
        );
      })
      .filter((s): s is (typeof allSheets)[number] => Boolean(s));
    if (selected.length === 0) {
      throw new Error(`xlsx.read: sheet not found: ${JSON.stringify(options.sheet)}`);
    }
  }

  const sheets = selected.map((meta) => {
    const target = normalizeTarget(rels.get(meta.relId) || `worksheets/sheet${meta.index + 1}.xml`);
    const xmlText = zipGetText(files, target);
    if (!xmlText) throw new Error(`xlsx.read: missing worksheet part "${target}"`);
    const parsed = parseSheetData(xmlText, sharedStrings, styleInfo, options);
    const extras = readSheetExtras(files, target, xmlText, options);
    const sheet: XlsxSheet = {
      name: meta.name,
      rows: parsed.rows,
      merges: parsed.merges,
      freeze: parsed.freeze,
      dimension: parsed.dimension,
      columns: parsed.columns,
      comments: extras.comments,
      images: extras.images,
      charts: extras.charts,
      hyperlinks: extras.hyperlinks,
      dataValidations: parsed.dataValidations,
    };
    if (options.asObjects) {
      sheet.data = rowsToObjects(parsed.rows, options.headerRow ?? 0);
    }
    return sheet;
  });

  let props: { title?: string; creator?: string } = {};
  const coreText = zipGetText(files, "docProps/core.xml");
  if (coreText) {
    const core = parseXml(coreText);
    props = {
      title: textContent(find(core, "title")) || undefined,
      creator: textContent(find(core, "creator")) || undefined,
    };
    if (!props.title) delete props.title;
    if (!props.creator) delete props.creator;
  }

  return {
    sheetNames: allSheets.map((s) => s.name),
    sheets,
    charts: sheets.flatMap((s) => s.charts),
    props,
  };
}

/** Convenience: read the first sheet (or a named one) as objects. */
export async function toObjects(
  input: BytesInput | Blob,
  options: XlsxReadOptions = {}
): Promise<Array<Record<string, unknown>>> {
  const workbook = await readXlsx(input, { ...options, asObjects: true });
  const sheet = workbook.sheets[0];
  return sheet?.data ?? [];
}

export const xlsx = {
  write: writeXlsx,
  writeAsync: writeXlsxAsync,
  read: readXlsx,
  toObjects,
  rowsToObjects,
  styles: BUILTIN_STYLES,
};

export default xlsx;

