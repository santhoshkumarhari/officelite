/**
 * ODS (OpenDocument Spreadsheet, LibreOffice/OpenOffice/Excel) and
 * Excel 2003 XML SpreadsheetML support.
 *
 * These cover the oldest widely-used spreadsheet interchange formats
 * alongside modern XLSX. Both read into the same workbook model as
 * xlsx.read(): { sheetNames, sheets: [{ name, rows, ... }] }.
 * Legacy binary formats (.xls/.doc/.ppt) are detected separately and
 * reported with a clear error â€” convert them with Excel/LibreOffice
 * to OOXML first.
 */
import { zipReadFiltered, zipWrite, zipGetText, type BytesInput } from "./zip.js";
import {
  elem,
  raw,
  escapeXml,
  XML_DECL,
  parseXml,
  find,
  findAll,
  child,
  childrenOf,
  textContent,
  type XmlNode,
} from "./xml.js";
import { colToLetter, isPlainObject, parseRange, toBytesAsync, toTextAsync } from "./utils.js";
import {
  normalizeFreeze,
  normalizeMerges,
  normalizeWorkbook,
  rowsToObjects,
  type NormalizedSheet,
  type XlsxWorkbook,
  type XlsxWriteOptions,
  type XlsxReadOptions,
} from "./xlsx.js";

export interface OdsWriteOptions extends XlsxWriteOptions {
  [key: string]: unknown;
}

function allRows(sheet: NormalizedSheet): unknown[][] {
  return sheet.headerRow ? [sheet.headerRow, ...sheet.rows] : sheet.rows;
}

function isCellLike(value: unknown): boolean {
  return (
    isPlainObject(value) &&
    ("v" in value || "f" in value) &&
    Object.keys(value).every((k) => ["v", "f", "s", "t"].includes(k))
  );
}

/* ------------------------------------------------------------------ */
/* ODS writing                                                         */
/* ------------------------------------------------------------------ */

interface CellSpan {
  colSpan: number;
  rowSpan: number;
}

function spanAttrs(span: CellSpan | undefined): Record<string, number> {
  if (!span) return {};
  const attrs: Record<string, number> = {};
  if (span.colSpan > 1) attrs["table:number-columns-spanned"] = span.colSpan;
  if (span.rowSpan > 1) attrs["table:number-rows-spanned"] = span.rowSpan;
  return attrs;
}

function odsCellXml(rawCell: unknown, span?: CellSpan): string {
  const cell = isCellLike(rawCell) ? (rawCell as { v?: unknown; f?: string }) : { v: rawCell };
  const value = cell.v;
  const formula = cell.f ? String(cell.f).replace(/^=/, "") : null;
  if (value == null && !formula) {
    return elem("table:table-cell", spanAttrs(span));
  }
  if (value instanceof Date) {
    const iso = value.toISOString();
    return elem(
      "table:table-cell",
      {
        "table:style-name": "cel-date",
        "office:value-type": "date",
        "office:date-value": iso,
        ...spanAttrs(span),
        ...(formula ? { "table:formula": `of:=${formula}` } : {}),
      },
      raw(elem("text:p", null, raw(escapeXml(iso.slice(0, 10)))))
    );
  }
  if (typeof value === "number") {
    return elem(
      "table:table-cell",
      {
        "office:value-type": "float",
        "office:value": String(value),
        ...spanAttrs(span),
        ...(formula ? { "table:formula": `of:=${formula}` } : {}),
      },
      raw(elem("text:p", null, raw(escapeXml(String(value)))))
    );
  }
  if (typeof value === "boolean") {
    return elem(
      "table:table-cell",
      {
        "office:value-type": "boolean",
        "office:boolean-value": value ? "true" : "false",
        ...spanAttrs(span),
        ...(formula ? { "table:formula": `of:=${formula}` } : {}),
      },
      raw(elem("text:p", null, raw(escapeXml(String(value)))))
    );
  }
  const text = String(value ?? "");
  return elem(
    "table:table-cell",
    {
      "office:value-type": "string",
      ...spanAttrs(span),
      ...(formula ? { "table:formula": `of:=${formula}` } : {}),
    },
    raw(elem("text:p", null, raw(escapeXml(text))))
  );
}

function mergeSpans(
  merges: string[]
): { anchors: Map<string, CellSpan>; covered: Set<string> } {
  const anchors = new Map<string, CellSpan>();
  const covered = new Set<string>();
  for (const range of merges) {
    const parsed = parseRange(range);
    if (!parsed) continue;
    const colSpan = parsed.maxCol - parsed.minCol + 1;
    const rowSpan = parsed.maxRow - parsed.minRow + 1;
    anchors.set(`${parsed.minRow},${parsed.minCol}`, { colSpan, rowSpan });
    for (let r = parsed.minRow; r <= parsed.maxRow; r++) {
      for (let c = parsed.minCol; c <= parsed.maxCol; c++) {
        if (r !== parsed.minRow || c !== parsed.minCol) covered.add(`${r},${c}`);
      }
    }
  }
  return { anchors, covered };
}

function odsContentXml(sheets: NormalizedSheet[], options: OdsWriteOptions): string {
  const tables = sheets
    .map((sheet) => {
      const { anchors, covered } = mergeSpans(normalizeMerges(sheet.options, options));
      const rows = allRows(sheet)
        .map((row, rowIdx) => {
          const rowNum = rowIdx + 1;
          const cells = (row || [])
            .map((cell, colIdx) => {
              const colNum = colIdx + 1;
              const key = `${rowNum},${colNum}`;
              if (covered.has(key)) return elem("table:covered-table-cell", null);
              return odsCellXml(cell, anchors.get(key));
            })
            .join("");
          return elem("table:table-row", null, raw(cells));
        })
        .join("");
      return elem(
        "table:table",
        { "table:name": sheet.name },
        raw(rows)
      );
    })
    .join("");
  return (
    XML_DECL +
    `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" office:version="1.2">` +
    `<office:automatic-styles>` +
    `<number:date-style style:name="date1"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style>` +
    `<style:style style:name="cel-date" style:family="table-cell" style:data-style="date1"/>` +
    `</office:automatic-styles>` +
    `<office:body><office:spreadsheet>${tables}</office:spreadsheet></office:body>` +
    `</office:document-content>`
  );
}

function odsSettingsXml(
  sheets: NormalizedSheet[],
  freezes: Array<{ row: number; col: number } | null>
): string {
  const sheetItems = sheets
    .map((sheet, idx) => {
      const freeze = freezes[idx];
      if (!freeze || (freeze.row <= 1 && freeze.col <= 1)) return "";
      return elem(
        "config:config-item",
        { "config:name": sheet.name },
        raw(
          elem(
            "config:config-item",
            { "config:name": "FreezePane" },
            raw(
              elem("config:config-item", { "config:name": "Col" }, raw(String(freeze.col - 1))) +
                elem("config:config-item", { "config:name": "Row" }, raw(String(freeze.row - 1)))
            )
          )
        )
      );
    })
    .join("");
  return (
    XML_DECL +
    elem(
      "office:document-settings",
      {
        "xmlns:office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        "xmlns:config": "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
        "office:version": "1.2",
      },
      raw(
        elem(
          "office:settings",
          null,
          raw(
            elem(
              "config:config-item-set",
              { "config:name": "ooo:application-config" },
              raw(
                elem(
                  "config:config-item-map-indexed",
                  { "config:name": "com.sun.star.sheet" },
                  raw(
                    elem(
                      "config:config-item-entry",
                      { "config:offset": "0" },
                      raw(
                        elem(
                          "config:config-item-map-named",
                          { "config:name": "com.sun.star.sheet" },
                          raw(sheetItems)
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
      )
    )
  );
}

const ODS_STYLES_XML =
  XML_DECL +
  `<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.2"><office:styles/></office:document-styles>`;

const ODS_MANIFEST_XML =
  XML_DECL +
  `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">` +
  `<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>` +
  `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>` +
  `<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>` +
  `</manifest:manifest>`;

/**
 * Write an ODS spreadsheet. Accepts the same inputs as xlsx.write.
 * @returns {Uint8Array}
 */
export function writeOds(data: unknown, options: OdsWriteOptions = {}): Uint8Array {
  if (data == null) throw new TypeError("ods.write: data is required");
  const sheets = normalizeWorkbook(data, options);
  if (sheets.length === 0) throw new Error("ods.write: workbook has no sheets");
  const freezes = sheets.map((sheet) => normalizeFreeze(sheet.options.freeze ?? options.freeze));
  const settingsXml = freezes.some((f) => f && (f.row > 1 || f.col > 1))
    ? odsSettingsXml(sheets, freezes)
    : null;
  const manifestXml = settingsXml
    ? ODS_MANIFEST_XML.replace(
        "</manifest:manifest>",
        `<manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/></manifest:manifest>`
      )
    : ODS_MANIFEST_XML;
  const parts: Record<string, string | Uint8Array | null> = {
    mimetype: "application/vnd.oasis.opendocument.spreadsheet",
    "content.xml": odsContentXml(sheets, options),
    "styles.xml": ODS_STYLES_XML,
    "META-INF/manifest.xml": manifestXml,
    ...(settingsXml ? { "settings.xml": settingsXml } : {}),
  };
  if (options.parts) {
    for (const [name, content] of Object.entries(options.parts)) parts[name] = content;
  }
  if (typeof options.onBeforeWrite === "function") options.onBeforeWrite(parts);
  const partList = Object.entries(parts)
    .filter(([, content]) => content != null)
    .map(([name, content]) => ({
      name,
      data: content as string | Uint8Array,
      // The ODF spec requires the mimetype entry first and stored.
      compression: name === "mimetype" ? "store" : undefined,
    }));
  return zipWrite(partList, {
    compression: options.compression ?? "deflate",
    modified: options.modified,
  });
}

/* ------------------------------------------------------------------ */
/* ODS reading                                                         */
/* ------------------------------------------------------------------ */

const MAX_REPEAT_EXPANSION = 10000;
const MAX_COLUMNS = 16384;

function collectRows(tableNode: XmlNode, out: XmlNode[]): void {
  for (const childNode of tableNode.children) {
    if (childNode.local === "table-row") out.push(childNode);
    else if (childNode.local === "table") continue; // nested table boundary
    else collectRows(childNode, out);
  }
}

function odsCellValue(
  cellNode: XmlNode,
  options: XlsxReadOptions
): unknown {
  if (cellNode.local === "covered-table-cell") return null;
  const attrs = cellNode.attrs;
  const valueType = attrs["office:value-type"] || attrs["value-type"] || "";
  const rawValue = attrs["office:value"] || attrs["value"] || "";
  const formulaAttr = attrs["table:formula"] || attrs["formula"] || "";
  let value: unknown;
  if (valueType === "float" || valueType === "percentage" || valueType === "currency") {
    const num = parseFloat(rawValue);
    value = Number.isNaN(num) ? rawValue : num;
  } else if (valueType === "boolean") {
    value = (attrs["office:boolean-value"] || attrs["boolean-value"] || "") === "true";
  } else if (valueType === "date") {
    const dateRaw = attrs["office:date-value"] || attrs["date-value"] || rawValue;
    value = options.dates !== false ? new Date(dateRaw) : dateRaw;
  } else if (valueType === "string" || valueType === "") {
    const paragraphs = childrenOf(cellNode, "p");
    value =
      paragraphs.length > 0
        ? paragraphs.map((p) => textContent(p)).join("\n")
        : textContent(cellNode);
    if (valueType === "" && value === "") return null;
  } else {
    value = rawValue !== "" ? rawValue : textContent(cellNode);
  }
  if (options.formulas && formulaAttr) {
    const f = formulaAttr.replace(/^(?:[A-Za-z][\w.]*:)+/, "").replace(/^=/, "");
    return { v: value, f };
  }
  return value;
}

function odsFreezeMap(
  files: Map<string, Uint8Array>
): Map<string, { col: number; row: number; ref: string }> {
  const freezes = new Map<string, { col: number; row: number; ref: string }>();
  const text = zipGetText(files, "settings.xml");
  if (!text) return freezes;
  let root: XmlNode;
  try {
    root = parseXml(text);
  } catch {
    return freezes;
  }
  const itemName = (n: XmlNode): string => n.attrs["config:name"] || n.attrs.name || "";
  for (const mapNode of findAll(root, "config-item-map-named")) {
    for (const sheetItem of childrenOf(mapNode, "config-item")) {
      const sheetName = itemName(sheetItem);
      if (!sheetName) continue;
      const freezeNode = findAll(sheetItem, "config-item").find((n) => itemName(n) === "FreezePane");
      if (!freezeNode) continue;
      let colSplit = 0;
      let rowSplit = 0;
      let found = false;
      for (const n of findAll(freezeNode, "config-item")) {
        const nm = itemName(n);
        if (nm === "Col" || nm === "Column") {
          colSplit = parseInt(textContent(n), 10) || 0;
          found = true;
        } else if (nm === "Row") {
          rowSplit = parseInt(textContent(n), 10) || 0;
          found = true;
        }
      }
      if (found) {
        freezes.set(sheetName, {
          col: colSplit + 1,
          row: rowSplit + 1,
          ref: `${colToLetter(colSplit + 1)}${rowSplit + 1}`,
        });
      }
    }
  }
  return freezes;
}

/**
 * Read an ODS spreadsheet into the shared workbook model.
 */
export async function readOds(
  input: BytesInput | Blob,
  options: XlsxReadOptions = {}
): Promise<XlsxWorkbook> {
  const bytes = await toBytesAsync(input);
  let files: Map<string, Uint8Array>;
  try {
    files = zipReadFiltered(bytes, {
      maxUncompressedBytes: options.maxUncompressedBytes,
      maxEntries: options.maxEntries,
      accept: (name) => !name.startsWith("Pictures/") && !name.startsWith("Thumbnails/"),
    }).files;
  } catch (err) {
    throw new Error(`ods.read: ${(err as Error).message}`);
  }
  const contentText = zipGetText(files, "content.xml");
  if (!contentText) throw new Error("ods.read: not an ODS file (content.xml missing)");
  const root = parseXml(contentText);
  const spreadsheet = find(root, "spreadsheet");
  if (!spreadsheet) throw new Error("ods.read: no office:spreadsheet in content.xml");

  const allTables = findAll(spreadsheet, "table");
  const sheetNames = allTables.map(
    (t, i) => t.attrs["table:name"] || t.attrs.name || `Sheet${i + 1}`
  );

  let selectedTables = allTables;
  if (options.sheet != null) {
    const wanted = Array.isArray(options.sheet) ? options.sheet : [options.sheet];
    selectedTables = wanted
      .map((w) => {
        if (typeof w === "number") return allTables[w];
        return allTables.find((t, i) => (t.attrs["table:name"] || `Sheet${i + 1}`) === String(w));
      })
      .filter((t): t is XmlNode => Boolean(t));
    if (selectedTables.length === 0) {
      throw new Error(`ods.read: sheet not found: ${JSON.stringify(options.sheet)}`);
    }
  }

  const freezeMap = odsFreezeMap(files);
  const sheets = selectedTables.map((tableNode, tableIndex) => {
    const name = tableNode.attrs["table:name"] || sheetNames[allTables.indexOf(tableNode)] || `Sheet${tableIndex + 1}`;
    const rowNodes: XmlNode[] = [];
    collectRows(tableNode, rowNodes);
    const rows: unknown[][] = [];
    const merges: string[] = [];
    let maxCol = 0;
    for (const rowNode of rowNodes) {
      const rowRepeat = Math.min(
        MAX_REPEAT_EXPANSION,
        Math.max(1, parseInt(rowNode.attrs["table:number-rows-repeated"] || rowNode.attrs["number-rows-repeated"] || "1", 10) || 1)
      );
      const baseRow: unknown[] = [];
      for (const cellNode of rowNode.children) {
        if (cellNode.local !== "table-cell" && cellNode.local !== "covered-table-cell") continue;
        const cellRepeat = Math.min(
          MAX_COLUMNS,
          Math.max(1, parseInt(cellNode.attrs["table:number-columns-repeated"] || cellNode.attrs["number-columns-repeated"] || "1", 10) || 1)
        );
        if (cellNode.local === "table-cell") {
          const colSpan =
            parseInt(cellNode.attrs["table:number-columns-spanned"] || cellNode.attrs["number-columns-spanned"] || "1", 10) || 1;
          const rowSpan =
            parseInt(cellNode.attrs["table:number-rows-spanned"] || cellNode.attrs["number-rows-spanned"] || "1", 10) || 1;
          if (colSpan > 1 || rowSpan > 1) {
            const anchorRow = rows.length + 1;
            const anchorCol = baseRow.length + 1;
            merges.push(
              `${colToLetter(anchorCol)}${anchorRow}:${colToLetter(anchorCol + colSpan - 1)}${anchorRow + rowSpan - 1}`
            );
          }
        }
        const value = odsCellValue(cellNode, options);
        for (let k = 0; k < cellRepeat; k++) baseRow.push(value);
        if (baseRow.length > maxCol) maxCol = baseRow.length;
      }
      const isEmptyRow = baseRow.every((v) => v == null || v === "");
      const repeats = isEmptyRow ? 1 : rowRepeat;
      for (let r = 0; r < repeats; r++) rows.push([...baseRow]);
    }
    // Rectangularise and trim trailing empty rows/columns.
    let lastNonEmptyRow = -1;
    rows.forEach((row, idx) => {
      if (row.some((v) => v != null && v !== "")) lastNonEmptyRow = idx;
    });
    const trimmed = rows.slice(0, lastNonEmptyRow + 1);
    let lastNonEmptyCol = -1;
    for (const row of trimmed) {
      for (let c = row.length - 1; c >= 0; c--) {
        if (row[c] != null && row[c] !== "" && c > lastNonEmptyCol) lastNonEmptyCol = c;
      }
    }
    const width = Math.max(0, lastNonEmptyCol + 1);
    const dense = trimmed.map((row) => {
      const out = new Array<unknown>(width).fill(null);
      for (let c = 0; c < Math.min(width, row.length); c++) out[c] = row[c] === "" ? null : row[c];
      return out;
    });
    const result: {
      name: string;
      rows: unknown[][];
      merges: string[];
      freeze: { col: number; row: number; ref: string } | null;
      dimension: null;
      columns: never[];
      comments: never[];
      images: never[];
      charts: never[];
      hyperlinks: never[];
      dataValidations: never[];
      conditionalFormatting: never[];
      data?: Array<Record<string, unknown>>;
    } = {
      name, rows: dense, merges, freeze: freezeMap.get(name) ?? null, dimension: null, columns: [],
      comments: [], images: [], charts: [], hyperlinks: [], dataValidations: [], conditionalFormatting: [],
    };
    if (options.asObjects) {
      result.data = rowsToObjects(
        dense,
        typeof options.headerRow === "number" ? options.headerRow : 0
      );
    }
    return result;
  });

  return { sheetNames, sheets, charts: [], props: {} };
}

/* ------------------------------------------------------------------ */
/* Excel 2003 XML SpreadsheetML                                        */
/* ------------------------------------------------------------------ */

function excelXmlCellType(value: unknown): { type: string; text: string } {
  if (value instanceof Date) return { type: "DateTime", text: value.toISOString() };
  if (typeof value === "number") return { type: "Number", text: String(value) };
  if (typeof value === "boolean") return { type: "Boolean", text: value ? "1" : "0" };
  return { type: "String", text: value == null ? "" : String(value) };
}

/** Write Excel 2003 XML SpreadsheetML. Accepts xlsx.write inputs. */
export function writeExcelXml(data: unknown, options: XlsxWriteOptions = {}): string {
  if (data == null) throw new TypeError("excel-xml.write: data is required");
  const sheets = normalizeWorkbook(data, options);
  const worksheets = sheets
    .map((sheet) => {
      const { anchors, covered } = mergeSpans(normalizeMerges(sheet.options, options));
      const rows = allRows(sheet);
      const rowsXml = rows
        .map((row, rowIdx) => {
          const rowNum = rowIdx + 1;
          const cells = (row || [])
            .map((rawCell, colIdx) => {
              const colNum = colIdx + 1;
              const key = `${rowNum},${colNum}`;
              if (covered.has(key)) return `<Cell/>`;
              const cell = isCellLike(rawCell) ? (rawCell as { v?: unknown; f?: string }) : { v: rawCell };
              const { type, text } = excelXmlCellType(cell.v);
              const formulaAttr = cell.f ? ` ss:Formula="${escapeXml(String(cell.f).replace(/^=/, ""))}"` : "";
              const span = anchors.get(key);
              const mergeAttr =
                span && (span.colSpan > 1 || span.rowSpan > 1)
                  ? ` ss:MergeAcross="${span.colSpan - 1}" ss:MergeDown="${span.rowSpan - 1}"`
                  : "";
              return `<Cell${formulaAttr}${mergeAttr}><Data ss:Type="${type}">${escapeXml(text)}</Data></Cell>`;
            })
            .join("");
          return elem("Row", null, raw(cells));
        })
        .join("");
      const freeze = normalizeFreeze(sheet.options.freeze ?? options.freeze);
      const viewXml =
        freeze && (freeze.row > 1 || freeze.col > 1)
          ? elem(
              "WorksheetView",
              null,
              raw(
                elem("Pane", {
                  NumberOfColumnsFrozen: freeze.col - 1 || undefined,
                  NumberOfRowsFrozen: freeze.row - 1 || undefined,
                  ActivePane:
                    freeze.col > 1 && freeze.row > 1
                      ? "bottomRight"
                      : freeze.row > 1
                        ? "bottomLeft"
                        : "topRight",
                  State: "frozen",
                })
              )
            )
          : "";
      return elem(
        "Worksheet",
        { "ss:Name": sheet.name },
        raw(viewXml + elem("Table", null, raw(rowsXml)))
      );
    })
    .join("");
  return (
    `<?xml version="1.0" encoding="UTF-8"?>\n` +
    `<?mso-application progid="Excel.Sheet"?>\n` +
    `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">` +
    worksheets +
    `</Workbook>`
  );
}

/**
 * Read Excel 2003 XML SpreadsheetML into the shared workbook model.
 */
export async function readExcelXml(
  input: BytesInput | Blob | string,
  options: XlsxReadOptions = {}
): Promise<XlsxWorkbook> {
  const text = typeof input === "string" ? input : await toTextAsync(input);
  const root = parseXml(text);
  const worksheets = findAll(root, "Worksheet");
  if (worksheets.length === 0) {
    throw new Error("excel-xml.read: no Worksheet elements (not SpreadsheetML?)");
  }
  const sheets = worksheets.map((ws, wsIdx) => {
    const name = ws.attrs["ss:Name"] || ws.attrs.Name || ws.attrs.name || `Sheet${wsIdx + 1}`;
    const table = find(ws, "Table");
    const rows: unknown[][] = [];
    const merges: string[] = [];
    let maxCol = 0;
    if (table) {
      let nextRowIndex = 1;
      for (const rowNode of childrenOf(table, "Row")) {
        const rowIndexAttr = parseInt(rowNode.attrs["ss:Index"] || "", 10);
        const rowNumber = Number.isNaN(rowIndexAttr) ? nextRowIndex : rowIndexAttr;
        while (rows.length < rowNumber - 1) rows.push([]);
        nextRowIndex = rowNumber + 1;
        const row: unknown[] = [];
        let nextCol = 1;
        for (const cellNode of childrenOf(rowNode, "Cell")) {
          const colIndexAttr = parseInt(cellNode.attrs["ss:Index"] || "", 10);
          const colNumber = Number.isNaN(colIndexAttr) ? nextCol : colIndexAttr;
          while (row.length < colNumber - 1) row.push(null);
          nextCol = colNumber + 1;
          const dataNode = child(cellNode, "Data");
          const type = dataNode?.attrs["ss:Type"] || dataNode?.attrs.Type || "String";
          const rawText = dataNode ? textContent(dataNode) : "";
          let value: unknown;
          if (type === "Number") {
            const n = Number(rawText);
            value = Number.isNaN(n) ? rawText : n;
          } else if (type === "Boolean") {
            value = rawText === "1" || rawText.toLowerCase() === "true";
          } else if (type === "DateTime") {
            value = options.dates !== false ? new Date(rawText) : rawText;
          } else {
            value = rawText;
          }
          const formula = cellNode.attrs["ss:Formula"] || cellNode.attrs.Formula || "";
          if (options.formulas && formula) {
            value = { v: value, f: String(formula).replace(/^=/, "") };
          }
          const mergeAcross =
            parseInt(cellNode.attrs["ss:MergeAcross"] || cellNode.attrs.MergeAcross || "0", 10) || 0;
          const mergeDown =
            parseInt(cellNode.attrs["ss:MergeDown"] || cellNode.attrs.MergeDown || "0", 10) || 0;
          if (mergeAcross > 0 || mergeDown > 0) {
            merges.push(
              `${colToLetter(colNumber)}${rowNumber}:${colToLetter(colNumber + mergeAcross)}${rowNumber + mergeDown}`
            );
          }
          row[colNumber - 1] = value;
          if (colNumber > maxCol) maxCol = colNumber;
        }
        rows[rowNumber - 1] = row;
      }
    }
    const dense = rows.map((row) => {
      const out = new Array<unknown>(maxCol).fill(null);
      for (let c = 0; c < row.length; c++) out[c] = row[c] ?? null;
      return out;
    });
    let freeze: { col: number; row: number; ref: string } | null = null;
    const pane = child(find(ws, "WorksheetView"), "Pane");
    if (pane && (pane.attrs.State || pane.attrs.state) === "frozen") {
      const xSplit = parseInt(pane.attrs.NumberOfColumnsFrozen || "0", 10) || 0;
      const ySplit = parseInt(pane.attrs.NumberOfRowsFrozen || "0", 10) || 0;
      if (xSplit > 0 || ySplit > 0) {
        freeze = {
          col: xSplit + 1,
          row: ySplit + 1,
          ref: `${colToLetter(xSplit + 1)}${ySplit + 1}`,
        };
      }
    }
    return {
      name, rows: dense, merges, freeze, dimension: null, columns: [],
      comments: [], images: [], charts: [], hyperlinks: [], dataValidations: [], conditionalFormatting: [],
    };
  });
  return { sheetNames: sheets.map((s) => s.name), sheets, charts: [], props: {} };
}

export const ods = {
  write: writeOds,
  read: readOds,
};

export const excelXml = {
  write: writeExcelXml,
  read: readExcelXml,
};

export default ods;
