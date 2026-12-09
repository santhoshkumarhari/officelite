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
  [key: string]: unknown;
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
  data?: Array<Record<string, unknown>>;
}

export interface XlsxWorkbook {
  sheetNames: string[];
  sheets: XlsxSheet[];
  props: { title?: string; creator?: string };
}

export interface NormalizedSheet {
  name: string;
  headerRow: string[] | null;
  rows: unknown[][];
  options: XlsxSheetInput;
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

function normalizeSheet(
  sheetInput: unknown,
  options: XlsxWriteOptions,
  usedNames: Set<string>
): NormalizedSheet {
  let name: string | undefined;
  let rowsInput: unknown;
  let sheetOptions: XlsxSheetInput = {};
  if (Array.isArray(sheetInput)) {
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
  const input = rowsInput || [];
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
  return { name, headerRow, rows, options: sheetOptions };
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
    return data.sheets.map((s) => normalizeSheet(s, options, used));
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

  return (
    XML_DECL +
    elem(
      "worksheet",
      { xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main" },
      raw(sheetPr),
      raw(elem("dimension", { ref: dimension })),
      raw(elem("sheetViews", null, raw(sheetView))),
      raw(elem("sheetFormatPr", { defaultRowHeight: 15 })),
      raw(colsXml),
      raw(elem("sheetData", null, raw(rowXmls.join("")))),
      raw(autoFilterXml),
      raw(mergesXml),
      raw(pageMarginsXml),
      raw(pageSetupXml)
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

  const contentTypes =
    XML_DECL +
    elem(
      "Types",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/content-types" },
      raw(
        elem("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" }) +
          elem("Default", { Extension: "xml", ContentType: "application/xml" }) +
          elem("Override", { PartName: "/xl/workbook.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" }) +
          sheets.map((_, i) => elem("Override", { PartName: `/xl/worksheets/sheet${i + 1}.xml`, ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" })).join("") +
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
  sheets.forEach((_, i) => {
    parts[`xl/worksheets/sheet${i + 1}.xml`] = sheetXmls[i];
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
  return { rows, merges, freeze, dimension, columns };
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
    const sheet: XlsxSheet = {
      name: meta.name,
      rows: parsed.rows,
      merges: parsed.merges,
      freeze: parsed.freeze,
      dimension: parsed.dimension,
      columns: parsed.columns,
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

  return { sheetNames: allSheets.map((s) => s.name), sheets, props };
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
  read: readXlsx,
  toObjects,
  rowsToObjects,
  styles: BUILTIN_STYLES,
};

export default xlsx;

