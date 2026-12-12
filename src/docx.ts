/**
 * DOCX (Word) writer and reader.
 *
 * Write accepts a block array, a document object, or a plain string:
 *   "Paragraph text"
 *   { heading: 1, text: "Title" }
 *   { text: "Hello", runs: [{ text: " bold", bold: true }] }
 *   { list: ["one", "two"], ordered: true }
 *   { table: { rows: [["A","B"],["1","2"]], header: true } }
 *   { pageBreak: true }
 *
 * Read returns { blocks, text } and can be re-written directly.
 * toHTML / toMarkdown / toText mirror mammoth-style conversions.
 */
import { zipReadFiltered, zipWrite, zipGetText, toBytes, type BytesInput } from "./zip.js";
import { imageInfo, sniffImageFormat } from "./image.js";
import {
  elem,
  raw,
  escapeXml,
  escapeAttr,
  XML_DECL,
  parseXml,
  find,
  findAll,
  child,
  childrenOf,
  textContent,
  type XmlNode,
} from "./xml.js";
import { isPlainObject, toBytesAsync } from "./utils.js";

export interface DocxImage {
  /** Image bytes (write) or decoded bytes (read). */
  data?: BytesInput;
  /** Package part the image was read from (read only). */
  target?: string;
  ext?: string;
  format?: string;
  /** Display width in inches (defaults to native size at 96 dpi). */
  width?: number;
  /** Display height in inches (defaults to native size at 96 dpi). */
  height?: number;
  alt?: string;
  [key: string]: unknown;
}

export interface DocxRun {
  text: string;
  /** Inline image rendered instead of (or alongside) the run text. */
  image?: DocxImage;
  bold?: boolean;
  b?: boolean;
  italic?: boolean;
  i?: boolean;
  underline?: boolean;
  u?: boolean;
  strike?: boolean;
  color?: string;
  size?: number;
  font?: string;
  /** Footnote id to reference at this run (see write option `footnotes`). */
  footnote?: string | number;
  /** Endnote id to reference at this run (see write option `endnotes`). */
  endnote?: string | number;
  /** Link target: a URL or `#anchor` for an internal bookmark link. */
  hyperlink?: string;
  [key: string]: unknown;
}

export interface DocxNoteInput {
  /** Note id; auto-assigned from 2 when omitted (0/1 are separators). */
  id?: string | number;
  /** Plain text (newline-split paragraphs). */
  text?: string;
  /** Formatted blocks. */
  blocks?: DocxBlockInput[];
  [key: string]: unknown;
}

export type DocxRunInput = string | DocxRun;

export interface DocxParagraphStyle {
  font?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  [key: string]: unknown;
}

export interface DocxTableInput {
  rows: unknown[][];
  /** Rich run-cells (as read back by docx.read); overrides `rows` when present. */
  cells?: unknown[][];
  header?: boolean;
  widths?: number[];
  headerFill?: string;
  [key: string]: unknown;
}

export type DocxBlockInput =
  | string
  | DocxRunInput[]
  | {
      heading?: number | string;
      text?: string;
      p?: string;
      paragraph?: string;
      runs?: DocxRunInput[];
      style?: string;
      align?: string;
      type?: string;
      list?: unknown[];
      ordered?: boolean;
      table?: DocxTableInput;
      rows?: unknown[][];
      pageBreak?: boolean;
      spacer?: number;
      [key: string]: unknown;
    };

/**
 * Header/footer input. A string is one part (newline-split paragraphs);
 * a string array is one plain-text part per entry; a block array or
 * `{ blocks }` object is a single formatted part.
 */
export type DocxSectionPartInput =
  | string
  | DocxBlockInput
  | DocxBlockInput[]
  | { blocks: DocxBlockInput[] };

export interface DocxWriteOptions {
  title?: string;
  creator?: string;
  pageSize?: "Letter" | "A4" | { width: number; height: number };
  margins?: { top?: number; right?: number; bottom?: number; left?: number };
  styles?: Record<string, DocxParagraphStyle>;
  /** Header parts (default reference). See DocxSectionPartInput. */
  headers?: DocxSectionPartInput | DocxSectionPartInput[];
  /** Footer parts (default reference). See DocxSectionPartInput. */
  footers?: DocxSectionPartInput | DocxSectionPartInput[];
  /** Footnotes; reference them from runs via `{ text: "", footnote: id }`. */
  footnotes?: DocxNoteInput[];
  /** Endnotes; reference them from runs via `{ text: "", endnote: id }`. */
  endnotes?: DocxNoteInput[];
  compression?: string;
  parts?: Record<string, string | Uint8Array | null>;
  onBeforeWrite?: (parts: Record<string, string | Uint8Array | null>) => void;
  modified?: Date;
  [key: string]: unknown;
}

export interface DocxReadOptions {
  /** ZIP safety limits (defaults: 512 MB total uncompressed, 100000 entries). */
  maxUncompressedBytes?: number;
  maxEntries?: number;
  [key: string]: unknown;
}

export interface DocxReadParagraph {
  type: "paragraph";
  style?: string;
  text: string;
  runs: DocxRun[];
  list?: boolean;
  ordered?: boolean;
}

export interface DocxReadTable {
  type: "table";
  rows: string[][];
  /** True when the first row is marked as a repeating header row. */
  header?: boolean;
  /**
   * Rich run-cells mirroring `rows`, present only when some cell
   * contains an image run (which plain rows cannot carry). Feed back
   * into write via the same table object to keep cell images.
   */
  cells?: DocxRun[][][];
}

export type DocxReadBlock = DocxReadParagraph | DocxReadTable;

export interface DocxNote {
  id: string;
  text: string;
}

export interface DocxDocument {
  blocks: DocxReadBlock[];
  text: string;
  /** Header part texts, in part order. Empty when the file has no headers. */
  headers: string[];
  /** Footer part texts, in part order. Empty when the file has no footers. */
  footers: string[];
  footnotes: DocxNote[];
  endnotes: DocxNote[];
}

interface NormalizedImageData {
  data: Uint8Array;
  ext: string;
  widthIn: number;
  heightIn: number;
  alt?: string;
}

type NormalizedRun = Omit<DocxRun, "image"> & {
  text: string;
  image?: NormalizedImageData;
};

type NormalizedBlock =
  | { kind: "paragraph"; style?: string; align?: string; runs: NormalizedRun[] }
  | { kind: "list"; ordered: boolean; items: NormalizedRun[][] }
  | {
      kind: "table";
      rows: unknown[][];
      header: boolean;
      widths?: number[];
      headerFill?: string;
    }
  | { kind: "pageBreak" }
  | { kind: "spacer"; count: number };

const TWIPS_PER_INCH = 1440;

const DOCX_IMAGE_MIME: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  webp: "image/webp",
};

function imageMime(img: DocxImage): string {
  const data = img.data != null ? toBytes(img.data as BytesInput) : undefined;
  const rawExt = String(
    img.ext ||
      img.format ||
      (img.target ? (img.target.split(".").pop() || "") : "") ||
      (data ? sniffImageFormat(data) || "" : "")
  )
    .toLowerCase()
    .replace(/^\./, "");
  const ext = rawExt === "jpeg" ? "jpg" : rawExt;
  return DOCX_IMAGE_MIME[ext] || "application/octet-stream";
}

function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  if (typeof btoa === "function") return btoa(binary);
  return Buffer.from(bytes).toString("base64");
}

function normalizeImageData(image: unknown): NormalizedImageData {
  const img: DocxImage =
    image instanceof Uint8Array || image instanceof ArrayBuffer || ArrayBuffer.isView(image as ArrayBufferView)
      ? { data: image as BytesInput }
      : (image as DocxImage);
  if (!img || (typeof img === "object" && img.data == null)) {
    throw new Error("docx.write: image needs data (Uint8Array/ArrayBuffer)");
  }
  const data = toBytes(img.data as BytesInput);
  const rawExt = String(img.ext || img.format || sniffImageFormat(data) || "")
    .toLowerCase()
    .replace(/^\./, "");
  const ext = rawExt === "jpeg" ? "jpg" : rawExt;
  if (!(ext in DOCX_IMAGE_MIME)) {
    throw new Error(
      `docx.write: unsupported image format "${ext || "unknown"}" (use PNG/JPEG/GIF/BMP/WebP)`
    );
  }
  let widthIn = img.width != null ? Number(img.width) : undefined;
  let heightIn = img.height != null ? Number(img.height) : undefined;
  if (widthIn == null || heightIn == null) {
    try {
      const info = imageInfo(data);
      if (widthIn == null && info.width) widthIn = info.width / 96;
      if (heightIn == null && info.height) heightIn = info.height / 96;
    } catch {
      throw new Error("docx.write: cannot determine image size; pass width/height in inches");
    }
  }
  if (!widthIn || !heightIn || !Number.isFinite(widthIn) || !Number.isFinite(heightIn)) {
    throw new Error("docx.write: image width/height must be positive inches");
  }
  return { data, ext, widthIn, heightIn, alt: img.alt != null ? String(img.alt) : undefined };
}

function normalizeRun(run: DocxRunInput | unknown): NormalizedRun {
  if (typeof run === "string") return { text: run };
  if (run != null && typeof run === "object") {
    const r = run as DocxRun;
    const text = r.text != null ? String(r.text) : "";
    const { image, ...rest } = r;
    const normalized: NormalizedRun = { ...rest, text };
    if (image != null) normalized.image = normalizeImageData(image);
    return normalized;
  }
  return { text: run == null ? "" : String(run) };
}

function asNormalizedRun(entry: unknown): NormalizedRun {
  if (
    entry != null &&
    typeof entry === "object" &&
    (entry as NormalizedRun).image != null &&
    "widthIn" in ((entry as NormalizedRun).image as object)
  ) {
    return entry as NormalizedRun;
  }
  return normalizeRun(entry);
}

function containsImageKey(value: unknown): boolean {
  if (Array.isArray(value)) return value.some(containsImageKey);
  if (!isPlainObject(value)) return false;
  if ("image" in value) return true;
  return Object.values(value).some(containsImageKey);
}

function normalizeTableCellImages(cell: unknown): unknown {
  if (!containsImageKey(cell)) return cell;
  if (Array.isArray(cell)) return cell.map((entry) => normalizeRun(entry));
  if (isPlainObject(cell) && Array.isArray((cell as DocxRun).runs)) {
    return {
      ...(cell as DocxRun),
      runs: ((cell as { runs: DocxRunInput[] }).runs).map((entry) => normalizeRun(entry)),
    };
  }
  return normalizeRun(cell);
}

function runsFromText(
  text: string | undefined,
  extra?: Partial<Omit<DocxRun, "image">> & { image?: NormalizedImageData }
): NormalizedRun[] {
  if (text == null || text === "") return extra ? [{ text: "", ...extra }] : [];
  return [{ text, ...extra }];
}

function normalizeBlocks(input: unknown): NormalizedBlock[] {
  let blocksInput: unknown[] = [];
  if (typeof input === "string") blocksInput = [input];
  else if (Array.isArray(input)) blocksInput = input;
  else if (isPlainObject(input) && Array.isArray(input.blocks)) blocksInput = input.blocks as unknown[];
  else if (input != null) blocksInput = [input];

  const out: NormalizedBlock[] = [];
  for (const block of blocksInput) {
    if (typeof block === "string") {
      out.push({ kind: "paragraph", runs: runsFromText(block) });
      continue;
    }
    if (Array.isArray(block)) {
      out.push({ kind: "paragraph", runs: block.map(normalizeRun) });
      continue;
    }
    if (!isPlainObject(block)) {
      out.push({ kind: "paragraph", runs: runsFromText(block == null ? "" : String(block)) });
      continue;
    }
    const b = block as Record<string, unknown>;
    if (b.image != null || b.type === "image") {
      const imageInput = (b.image ?? b) as DocxImage;
      out.push({
        kind: "paragraph",
        runs: [normalizeRun({ text: "", image: imageInput })],
      });
      continue;
    }
    if (b.pageBreak === true) {
      out.push({ kind: "pageBreak" });
      continue;
    }
    if (typeof b.spacer === "number") {
      out.push({ kind: "spacer", count: Math.max(1, Math.floor(b.spacer)) });
      continue;
    }
    if (Array.isArray(b.list)) {
      const items = (b.list as unknown[]).map((item) => {
        if (Array.isArray(item)) return item.map(normalizeRun);
        if (isPlainObject(item)) {
          const runs = (item.runs as DocxRunInput[] | undefined) || runsFromText(item.text as string | undefined);
          return runs.map(normalizeRun);
        }
        return runsFromText(item == null ? "" : String(item));
      });
      out.push({ kind: "list", ordered: b.ordered === true, items });
      continue;
    }
    if (isPlainObject(b.table) || (b.type === "table" && Array.isArray(b.rows))) {
      const table = (isPlainObject(b.table) ? b.table : b) as DocxTableInput;
      out.push({
        kind: "table",
        rows: (((table.cells as unknown[][] | undefined) || table.rows || []) as unknown[][]).map(
          (row) => (Array.isArray(row) ? row.map(normalizeTableCellImages) : row)
        ),
        header: table.header !== false,
        widths: table.widths,
        headerFill: table.headerFill,
      });
      continue;
    }
    // Paragraph-like (includes read-model blocks with type:"paragraph").
    const heading = b.heading;
    let style = typeof b.style === "string" ? b.style : undefined;
    if (heading != null) {
      if (typeof heading === "number") style = `Heading${heading}`;
      else if (heading === "title" || heading === "Title") style = "Title";
      else style = String(heading);
    }
    const text = (b.text ?? b.p ?? b.paragraph) as string | undefined;
    const extra: Partial<Omit<DocxRun, "image">> = {};
    if (b.bold != null) extra.bold = Boolean(b.bold);
    if (b.italic != null) extra.italic = Boolean(b.italic);
    if (typeof b.color === "string") extra.color = b.color;
    if (typeof b.size === "number") extra.size = b.size;
    let runs: NormalizedRun[];
    if (Array.isArray(b.runs)) runs = (b.runs as DocxRunInput[]).map(normalizeRun);
    else runs = runsFromText(text, extra);
    out.push({
      kind: "paragraph",
      style,
      align: typeof b.align === "string" ? b.align : undefined,
      runs,
    });
  }
  return out;
}

function runFlags(run: NormalizedRun): { bold: boolean; italic: boolean } {
  return {
    bold: Boolean(run.bold ?? run.b),
    italic: Boolean(run.italic ?? run.i),
  };
}

function runPrXml(run: NormalizedRun): string {
  const { bold, italic } = runFlags(run);
  const underline = Boolean(run.underline ?? run.u);
  const parts: string[] = [];
  parts.push(
    elem("w:rFonts", {
      "w:ascii": run.font || "Calibri",
      "w:hAnsi": run.font || "Calibri",
      "w:cs": run.font || "Calibri",
    })
  );
  if (bold) parts.push("<w:b/>");
  if (italic) parts.push("<w:i/>");
  if (run.strike) parts.push("<w:strike/>");
  if (underline) parts.push('<w:u w:val="single"/>');
  if (run.color) parts.push(elem("w:color", { "w:val": String(run.color).replace(/^#/, "") }));
  if (run.size) {
    const halfPoints = String(Math.round(Number(run.size) * 2));
    parts.push(elem("w:sz", { "w:val": halfPoints }));
    parts.push(elem("w:szCs", { "w:val": halfPoints }));
  }
  return parts.length ? elem("w:rPr", null, raw(parts.join(""))) : "";
}

type HyperlinkRels = Map<string, string>;

interface MediaAssignment {
  relId: string;
  part: string;
  docPrId: number;
}

type MediaRels = Map<NormalizedImageData, MediaAssignment>;

function collectImages(value: unknown, into: NormalizedImageData[]): void {
  if (Array.isArray(value)) {
    for (const item of value) collectImages(item, into);
    return;
  }
  if (!isPlainObject(value)) return;
  const image = (value as NormalizedRun).image as NormalizedImageData | undefined;
  if (image && image.data instanceof Uint8Array && !into.includes(image)) into.push(image);
  for (const childValue of Object.values(value)) collectImages(childValue, into);
}

function imageDrawingXml(image: NormalizedImageData, assignment: MediaAssignment): string {
  const cx = Math.round(image.widthIn * 914400);
  const cy = Math.round(image.heightIn * 914400);
  const extent = elem("wp:extent", { cx: String(cx), cy: String(cy) });
  const docPr = elem("wp:docPr", {
    id: String(assignment.docPrId),
    name: `Picture ${assignment.docPrId}`,
    descr: image.alt || "",
  });
  const graphicFrameLocks = elem("a:graphicFrameLocks", { noChangeAspect: "1" });
  const cNvGraphicFramePr = elem("wp:cNvGraphicFramePr", null, raw(graphicFrameLocks));
  const blip = elem("a:blip", { "r:embed": assignment.relId });
  const fillRect = elem("a:fillRect", null);
  const stretch = elem("a:stretch", null, raw(fillRect));
  const blipFill = elem("pic:blipFill", null, raw(blip + stretch));
  const off = elem("a:off", { x: "0", y: "0" });
  const ext = elem("a:ext", { cx: String(cx), cy: String(cy) });
  const xfrm = elem("a:xfrm", null, raw(off + ext));
  const prstGeom = elem("a:prstGeom", { prst: "rect" }, raw(elem("a:avLst", null)));
  const spPr = elem("pic:spPr", null, raw(xfrm + prstGeom));
  const cNvPr = elem("pic:cNvPr", { id: "0", name: assignment.part.split("/").pop() || "image" });
  const cNvPicPr = elem("pic:cNvPicPr", null);
  const nvPicPr = elem("pic:nvPicPr", null, raw(cNvPr + cNvPicPr));
  const pic = elem("pic:pic", null, raw(nvPicPr + blipFill + spPr));
  const graphicData = elem(
    "a:graphicData",
    { uri: "http://schemas.openxmlformats.org/drawingml/2006/picture" },
    raw(pic)
  );
  const graphic = elem("a:graphic", null, raw(graphicData));
  const inline = elem(
    "wp:inline",
    { distT: "0", distB: "0", distL: "0", distR: "0" },
    raw(
      extent +
        elem("wp:effectExtent", { l: "0", t: "0", r: "0", b: "0" }) +
        docPr +
        cNvGraphicFramePr +
        graphic
    )
  );
  return elem("w:drawing", null, raw(inline));
}

function runXml(run: NormalizedRun, hyperlinkRels?: HyperlinkRels, mediaRels?: MediaRels): string {
  let content = "";
  if (run.footnote != null) {
    content += elem("w:footnoteReference", { "w:id": String(run.footnote) });
  }
  if (run.endnote != null) {
    content += elem("w:endnoteReference", { "w:id": String(run.endnote) });
  }
  if (run.image) {
    const assignment = mediaRels?.get(run.image);
    if (!assignment) {
      throw new Error("docx.write: image run was not allocated a media relationship");
    }
    content += imageDrawingXml(run.image, assignment);
  }
  if (run.text !== "") {
    content += elem("w:t", { "xml:space": "preserve" }, raw(escapeXml(run.text)));
  } else if (!run.image) {
    content += elem("w:t", { "xml:space": "preserve" }, raw(escapeXml(run.text)));
  }
  const runElement = elem("w:r", null, raw(runPrXml(run) + content));
  const target = typeof run.hyperlink === "string" && run.hyperlink !== "" ? run.hyperlink : null;
  if (!target) return runElement;
  if (target.startsWith("#")) {
    return elem("w:hyperlink", { "w:anchor": target.slice(1) }, raw(runElement));
  }
  const relId = hyperlinkRels?.get(target);
  if (!relId) return runElement;
  return elem("w:hyperlink", { "r:id": relId }, raw(runElement));
}

function collectHyperlinkTargets(value: unknown, into: Set<string>): void {
  if (Array.isArray(value)) {
    for (const item of value) collectHyperlinkTargets(item, into);
    return;
  }
  if (!isPlainObject(value)) return;
  const link = (value as DocxRun).hyperlink;
  if (typeof link === "string" && link !== "" && !link.startsWith("#")) into.add(link);
  for (const child of Object.values(value)) collectHyperlinkTargets(child, into);
}

function paragraphXml(
  block: Extract<NormalizedBlock, { kind: "paragraph" }>,
  hyperlinkRels?: HyperlinkRels,
  mediaRels?: MediaRels
): string {
  const pPrParts: string[] = [];
  if (block.style) pPrParts.push(elem("w:pStyle", { "w:val": block.style }));
  if (block.align) pPrParts.push(elem("w:jc", { "w:val": block.align }));
  const pPr = pPrParts.length ? elem("w:pPr", null, raw(pPrParts.join(""))) : "";
  return elem("w:p", null, raw(pPr + block.runs.map((r) => runXml(r, hyperlinkRels, mediaRels)).join("")));
}

function listParagraphXml(runs: NormalizedRun[], numId: number, hyperlinkRels?: HyperlinkRels, mediaRels?: MediaRels): string {
  const pPr = elem(
    "w:pPr",
    null,
    raw(
      elem("w:pStyle", { "w:val": "ListParagraph" }) +
        elem("w:numPr", null, raw(elem("w:ilvl", { "w:val": "0" }) + elem("w:numId", { "w:val": String(numId) })))
    )
  );
  return elem("w:p", null, raw(pPr + runs.map((r) => runXml(r, hyperlinkRels, mediaRels)).join("")));
}

function cellParagraphsXml(cell: unknown, hyperlinkRels?: HyperlinkRels, mediaRels?: MediaRels): string {
  if (Array.isArray(cell)) {
    return elem("w:p", null, raw(cell.map((r) => runXml(asNormalizedRun(r), hyperlinkRels, mediaRels)).join("")));
  }
  if (isPlainObject(cell) && Array.isArray((cell as DocxRun).runs)) {
    return elem(
      "w:p",
      null,
      raw(((cell as { runs: DocxRunInput[] }).runs).map((r) => runXml(asNormalizedRun(r), hyperlinkRels, mediaRels)).join(""))
    );
  }
  const text = isPlainObject(cell) && "text" in cell ? String((cell as DocxRun).text ?? "") : cell == null ? "" : String(cell);
  const runs = isPlainObject(cell) && ("text" in cell)
    ? [asNormalizedRun(cell as DocxRun)]
    : runsFromText(text);
  return elem("w:p", null, raw(runs.map((r) => runXml(r, hyperlinkRels, mediaRels)).join("")));
}

function tableXml(
  block: Extract<NormalizedBlock, { kind: "table" }>,
  pageWidthTwips: number,
  hyperlinkRels?: HyperlinkRels,
  mediaRels?: MediaRels
): string {
  const colCount = Math.max(1, ...block.rows.map((r) => (Array.isArray(r) ? r.length : 1)));
  const widthsTwips = block.widths && block.widths.length === colCount
    ? block.widths.map((w) => Math.round(w * TWIPS_PER_INCH))
    : new Array<number>(colCount).fill(Math.floor(pageWidthTwips / colCount));
  const grid = widthsTwips.map((w) => elem("w:gridCol", { "w:w": String(w) })).join("");
  const border = (name: string) =>
    elem(`w:${name}`, { "w:val": "single", "w:sz": "4", "w:space": "0", "w:color": "BFBFBF" });
  const tblPr = elem(
    "w:tblPr",
    null,
    raw(
      elem("w:tblW", { "w:w": "0", "w:type": "auto" }) +
        elem(
          "w:tblBorders",
          null,
          raw(border("top") + border("left") + border("bottom") + border("right") + border("insideH") + border("insideV"))
        )
    )
  );
  const rowsXml = block.rows
    .map((row, rowIdx) => {
      const cells = (Array.isArray(row) ? row : [row]).map((cell) => {
        const tcPrParts: string[] = [];
        const isHeader = block.header && rowIdx === 0;
        if (isHeader) {
          tcPrParts.push(
            elem("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": (block.headerFill || "D9E1F2").replace(/^#/, "") })
          );
        }
        const tcPr = tcPrParts.length ? elem("w:tcPr", null, raw(tcPrParts.join(""))) : "";
        return elem("w:tc", null, raw(tcPr + cellParagraphsXml(cell, hyperlinkRels, mediaRels)));
      });
      // Pad short rows so every row has the same number of cells.
      while (cells.length < colCount) cells.push(elem("w:tc", null, raw(elem("w:p", null))));
      const trPr =
        block.header && rowIdx === 0
          ? elem("w:trPr", null, raw(elem("w:tblHeader", { "w:val": "true" })))
          : "";
      return elem("w:tr", null, raw(trPr + cells.join("")));
    })
    .join("");
  return elem(
    "w:tbl",
    null,
    raw(tblPr + elem("w:tblGrid", null, raw(grid)) + rowsXml)
  );
}

interface StyleDef {
  id: string;
  name: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  font?: string;
  basedOn?: string;
  next?: string;
  qFormat?: boolean;
  outlineLvl?: number;
}

function styleDefXml(def: StyleDef, overrides: DocxParagraphStyle | undefined): string {
  const size = overrides?.size ?? def.size;
  const bold = overrides?.bold ?? def.bold;
  const italic = overrides?.italic ?? def.italic;
  const color = overrides?.color ?? def.color;
  const font = overrides?.font ?? def.font ?? "Calibri";
  const rPrParts: string[] = [];
  rPrParts.push(
    elem("w:rFonts", { "w:ascii": font, "w:hAnsi": font, "w:cs": font })
  );
  if (bold) rPrParts.push("<w:b/>");
  if (italic) rPrParts.push("<w:i/>");
  if (color) rPrParts.push(elem("w:color", { "w:val": String(color).replace(/^#/, "") }));
  if (size) {
    const half = String(Math.round(size * 2));
    rPrParts.push(elem("w:sz", { "w:val": half }));
    rPrParts.push(elem("w:szCs", { "w:val": half }));
  }
  const pPrParts: string[] = [];
  if (def.outlineLvl != null) pPrParts.push(elem("w:outlineLvl", { "w:val": String(def.outlineLvl) }));
  const parts: string[] = [];
  if (def.basedOn) parts.push(elem("w:basedOn", { "w:val": def.basedOn }));
  if (def.next) parts.push(elem("w:next", { "w:val": def.next }));
  if (def.qFormat) parts.push("<w:qFormat/>");
  if (pPrParts.length) parts.push(elem("w:pPr", null, raw(pPrParts.join(""))));
  parts.push(elem("w:rPr", null, raw(rPrParts.join(""))));
  return elem(
    "w:style",
    {
      "w:type": "paragraph",
      "w:styleId": def.id,
      "w:default": def.id === "Normal" ? "1" : undefined,
    },
    raw(elem("w:name", { "w:val": def.name }) + parts.join(""))
  );
}

function stylesXml(options: DocxWriteOptions): string {
  const overrides = options.styles || {};
  const defs: StyleDef[] = [
    { id: "Normal", name: "Normal", size: 11, qFormat: true },
    { id: "Title", name: "Title", size: 28, bold: true, color: "1F3864", basedOn: "Normal", qFormat: true },
    { id: "Heading1", name: "heading 1", size: 16, bold: true, color: "1F4E79", basedOn: "Normal", next: "Normal", qFormat: true, outlineLvl: 0 },
    { id: "Heading2", name: "heading 2", size: 13, bold: true, color: "2E75B6", basedOn: "Normal", next: "Normal", qFormat: true, outlineLvl: 1 },
    { id: "Heading3", name: "heading 3", size: 12, bold: true, color: "2E75B6", basedOn: "Normal", next: "Normal", qFormat: true, outlineLvl: 2 },
    { id: "Heading4", name: "heading 4", size: 11, bold: true, italic: true, basedOn: "Normal", next: "Normal", qFormat: true, outlineLvl: 3 },
    { id: "ListParagraph", name: "List Paragraph", basedOn: "Normal" },
  ];
  const stylesBody = defs.map((d) => styleDefXml(d, overrides[d.id])).join("");
  return (
    XML_DECL +
    elem(
      "w:styles",
      {
        "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      },
      raw(
        elem(
          "w:docDefaults",
          null,
          raw(
            elem(
              "w:rPrDefault",
              null,
              raw(
                elem(
                  "w:rPr",
                  null,
                  raw(
                    elem("w:rFonts", { "w:ascii": "Calibri", "w:hAnsi": "Calibri", "w:cs": "Calibri" }) +
                      elem("w:sz", { "w:val": "22" }) +
                      elem("w:szCs", { "w:val": "22" })
                  )
                )
              )
            )
          )
        ) + stylesBody
      )
    )
  );
}

function numberingXml(): string {
  const abstractNum = (id: number, fmt: string, text: string) =>
    elem(
      "w:abstractNum",
      { "w:abstractNumId": String(id) },
      raw(
        elem(
          "w:lvl",
          { "w:ilvl": "0" },
          raw(
            elem("w:start", { "w:val": "1" }) +
              elem("w:numFmt", { "w:val": fmt }) +
              elem("w:lvlText", { "w:val": text }) +
              elem("w:lvlJc", { "w:val": "left" }) +
              elem("w:pPr", null, raw(elem("w:ind", { "w:left": "720", "w:hanging": "360" })))
          )
        )
      )
    );
  const num = (numId: number, abstractId: number) =>
    elem("w:num", { "w:numId": String(numId) }, raw(elem("w:abstractNumId", { "w:val": String(abstractId) })));
  return (
    XML_DECL +
    elem(
      "w:numbering",
      { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" },
      raw(
        abstractNum(0, "bullet", "•") +
          abstractNum(1, "decimal", "%1.") +
          num(1, 0) +
          num(2, 1)
      )
    )
  );
}

function pageSetup(options: DocxWriteOptions): {
  widthTwips: number;
  heightTwips: number;
  marginTop: number;
  marginRight: number;
  marginBottom: number;
  marginLeft: number;
} {
  let widthIn = 8.5;
  let heightIn = 11;
  if (options.pageSize === "A4") {
    widthIn = 8.27;
    heightIn = 11.69;
  } else if (isPlainObject(options.pageSize)) {
    widthIn = options.pageSize.width;
    heightIn = options.pageSize.height;
  }
  const m = options.margins || {};
  return {
    widthTwips: Math.round(widthIn * TWIPS_PER_INCH),
    heightTwips: Math.round(heightIn * TWIPS_PER_INCH),
    marginTop: Math.round((m.top ?? 1) * TWIPS_PER_INCH),
    marginRight: Math.round((m.right ?? 1) * TWIPS_PER_INCH),
    marginBottom: Math.round((m.bottom ?? 1) * TWIPS_PER_INCH),
    marginLeft: Math.round((m.left ?? 1) * TWIPS_PER_INCH),
  };
}

function corePropsXml(options: DocxWriteOptions): string {
  const now = (options.modified instanceof Date ? options.modified : new Date()).toISOString();
  const creator = options.creator || "officelite";
  const title = options.title || "";
  return (
    XML_DECL +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    (title ? elem("dc:title", null, raw(escapeXml(title))) : "<dc:title/>") +
    elem("dc:creator", null, raw(escapeXml(creator))) +
    elem("cp:lastModifiedBy", null, raw(escapeXml(creator))) +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${escapeXml(now)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${escapeXml(now)}</dcterms:modified>` +
    `</cp:coreProperties>`
  );
}

function applyParts(
  parts: Record<string, string | Uint8Array | null>,
  options: DocxWriteOptions
): void {
  if (options.parts) {
    for (const [name, content] of Object.entries(options.parts)) parts[name] = content;
  }
  if (typeof options.onBeforeWrite === "function") options.onBeforeWrite(parts);
}

function blocksToXml(
  blocks: NormalizedBlock[],
  contentWidthTwips: number,
  hyperlinkRels?: HyperlinkRels,
  mediaRels?: MediaRels
): string[] {
  const parts: string[] = [];
  for (const block of blocks) {
    if (block.kind === "paragraph") {
      parts.push(paragraphXml(block, hyperlinkRels, mediaRels));
    } else if (block.kind === "list") {
      const numId = block.ordered ? 2 : 1;
      for (const item of block.items) parts.push(listParagraphXml(item, numId, hyperlinkRels, mediaRels));
    } else if (block.kind === "table") {
      parts.push(tableXml(block, contentWidthTwips, hyperlinkRels, mediaRels));
    } else if (block.kind === "pageBreak") {
      parts.push(
        elem("w:p", null, raw(elem("w:r", null, raw(elem("w:br", { "w:type": "page" })))))
      );
    } else if (block.kind === "spacer") {
      for (let i = 0; i < block.count; i++) parts.push(elem("w:p", null));
    }
  }
  return parts;
}

function normalizeSectionParts(
  value: DocxSectionPartInput | DocxSectionPartInput[] | undefined
): NormalizedBlock[][] {
  if (value == null) return [];
  const fromText = (text: string): NormalizedBlock[] =>
    normalizeBlocks(text.split("\n").filter((line) => line !== ""));
  if (typeof value === "string") return [fromText(value)];
  if (Array.isArray(value)) {
    if (value.length > 0 && value.every((v) => typeof v === "string")) {
      return (value as string[]).map(fromText);
    }
    // Entries that are { blocks } objects are separate parts; anything else
    // (block objects, mixed arrays) is one part's block list.
    if (
      value.length > 0 &&
      value.every((v) => isPlainObject(v) && Array.isArray((v as { blocks?: unknown }).blocks))
    ) {
      return value.map((v) => normalizeBlocks(v));
    }
    return [normalizeBlocks(value)];
  }
  return [normalizeBlocks(value)];
}

interface NormalizedNote {
  id: string;
  blocks: NormalizedBlock[];
}

function normalizeNotes(input: unknown): NormalizedNote[] {
  if (!Array.isArray(input)) return [];
  const entries: Array<{ id?: string; blocks: NormalizedBlock[] }> = [];
  for (const item of input) {
    if (typeof item === "string") {
      entries.push({ blocks: normalizeBlocks(item.split("\n").filter((l) => l !== "")) });
    } else if (isPlainObject(item)) {
      const blocks = Array.isArray((item as DocxNoteInput).blocks)
        ? normalizeBlocks((item as DocxNoteInput).blocks)
        : normalizeBlocks(String((item as DocxNoteInput).text ?? "").split("\n").filter((l) => l !== ""));
      entries.push({
        id: (item as DocxNoteInput).id != null ? String((item as DocxNoteInput).id) : undefined,
        blocks,
      });
    }
  }
  const used = new Set(entries.map((e) => e.id).filter((v): v is string => Boolean(v)));
  let next = 2;
  return entries.map((e) => {
    if (e.id) return { id: e.id, blocks: e.blocks };
    while (used.has(String(next))) next++;
    const id = String(next++);
    used.add(id);
    return { id, blocks: e.blocks };
  });
}

function notesPartXml(
  rootName: "w:footnotes" | "w:endnotes",
  itemName: "w:footnote" | "w:endnote",
  notes: NormalizedNote[],
  contentWidthTwips: number,
  hyperlinkRels?: HyperlinkRels,
  mediaRels?: MediaRels
): string {
  const usedIds = new Set(notes.map((n) => n.id));
  const separatorXml = (id: string, type: string, inner: string): string =>
    usedIds.has(id)
      ? ""
      : elem(
          itemName,
          { "w:type": type, "w:id": id },
          raw(elem("w:p", null, raw(elem("w:r", null, raw(elem(inner, null))))))
        );
  const items = notes
    .map((n) =>
      elem(itemName, { "w:id": n.id }, raw(blocksToXml(n.blocks, contentWidthTwips, hyperlinkRels, mediaRels).join("")))
    )
    .join("");
  return elem(
    rootName,
    { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" },
    raw(
      separatorXml("0", "separator", "w:separator") +
        separatorXml("1", "continuationSeparator", "w:continuationSeparator") +
        items
    )
  );
}

function sectionPartXml(
  rootName: "w:hdr" | "w:ftr",
  blocks: NormalizedBlock[],
  contentWidthTwips: number,
  hyperlinkRels?: HyperlinkRels,
  mediaRels?: MediaRels
): string {
  return elem(
    rootName,
    { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" },
    raw(blocksToXml(blocks, contentWidthTwips, hyperlinkRels, mediaRels).join(""))
  );
}

/**
 * Write a DOCX file from blocks or a document object.
 * @returns {Uint8Array}
 */
export function writeDocx(
  input: unknown,
  options: DocxWriteOptions = {}
): Uint8Array {
  if (input == null) throw new TypeError("docx.write: input is required");
  const blocks = normalizeBlocks(input);
  const page = pageSetup(options);
  const contentWidthTwips = page.widthTwips - page.marginLeft - page.marginRight;

  const headerBlocksList = normalizeSectionParts(options.headers);
  const footerBlocksList = normalizeSectionParts(options.footers);
  const footnotes = normalizeNotes(options.footnotes);
  const endnotes = normalizeNotes(options.endnotes);

  // Allocate hyperlink relationships first so every part can reference them.
  const hyperlinkTargets = new Set<string>();
  collectHyperlinkTargets(blocks, hyperlinkTargets);
  for (const list of [...headerBlocksList, ...footerBlocksList]) collectHyperlinkTargets(list, hyperlinkTargets);
  collectHyperlinkTargets(footnotes, hyperlinkTargets);
  collectHyperlinkTargets(endnotes, hyperlinkTargets);
  let nextRelId = 3;
  const hyperlinkRels: HyperlinkRels = new Map();
  for (const target of hyperlinkTargets) hyperlinkRels.set(target, `rId${nextRelId++}`);

  // Allocate media parts/relationships for inline images.
  const mediaImages: NormalizedImageData[] = [];
  collectImages(blocks, mediaImages);
  for (const list of [...headerBlocksList, ...footerBlocksList]) collectImages(list, mediaImages);
  collectImages(footnotes, mediaImages);
  collectImages(endnotes, mediaImages);
  const mediaRels: MediaRels = new Map();
  mediaImages.forEach((image, idx) => {
    mediaRels.set(image, {
      relId: `rId${nextRelId++}`,
      part: `word/media/image${idx + 1}.${image.ext}`,
      docPrId: idx + 1,
    });
  });

  const bodyParts = blocksToXml(blocks, contentWidthTwips, hyperlinkRels, mediaRels);

  const headerRefs: Array<{ id: string; part: string; xml: string }> = [];
  for (const [idx, partBlocks] of headerBlocksList.entries()) {
    const part = `word/header${idx + 1}.xml`;
    headerRefs.push({
      id: `rId${nextRelId++}`,
      part,
      xml: XML_DECL + sectionPartXml("w:hdr", partBlocks, contentWidthTwips, hyperlinkRels, mediaRels),
    });
  }
  const footerRefs: Array<{ id: string; part: string; xml: string }> = [];
  for (const [idx, partBlocks] of footerBlocksList.entries()) {
    const part = `word/footer${idx + 1}.xml`;
    footerRefs.push({
      id: `rId${nextRelId++}`,
      part,
      xml: XML_DECL + sectionPartXml("w:ftr", partBlocks, contentWidthTwips, hyperlinkRels, mediaRels),
    });
  }
  const footnotesRelId = footnotes.length > 0 ? `rId${nextRelId++}` : null;
  const endnotesRelId = endnotes.length > 0 ? `rId${nextRelId++}` : null;

  const sectionRefsXml =
    headerRefs
      .map((r) => elem("w:headerReference", { "w:type": "default", "r:id": r.id }))
      .join("") +
    footerRefs
      .map((r) => elem("w:footerReference", { "w:type": "default", "r:id": r.id }))
      .join("");

  const sectPr = elem(
    "w:sectPr",
    null,
    raw(
      sectionRefsXml +
        elem("w:pgSz", { "w:w": String(page.widthTwips), "w:h": String(page.heightTwips) }) +
        elem("w:pgMar", {
          "w:top": String(page.marginTop),
          "w:right": String(page.marginRight),
          "w:bottom": String(page.marginBottom),
          "w:left": String(page.marginLeft),
          "w:header": "720",
          "w:footer": "720",
          "w:gutter": "0",
        }) +
        elem("w:cols", { "w:space": "720" }) +
        elem("w:docGrid", { "w:linePitch": "360" })
    )
  );

  const documentXml =
    XML_DECL +
    elem(
      "w:document",
      {
        "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "xmlns:wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
      },
      raw(elem("w:body", null, raw(bodyParts.join("") + sectPr)))
    );

  const contentTypes =
    XML_DECL +
    elem(
      "Types",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/content-types" },
      raw(
        elem("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" }) +
          elem("Default", { Extension: "xml", ContentType: "application/xml" }) +
          elem("Override", { PartName: "/word/document.xml", ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" }) +
          elem("Override", { PartName: "/word/styles.xml", ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml" }) +
          elem("Override", { PartName: "/word/numbering.xml", ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml" }) +
          headerRefs
            .map((r, i) =>
              elem("Override", {
                PartName: `/word/header${i + 1}.xml`,
                ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
              })
            )
            .join("") +
          footerRefs
            .map((r, i) =>
              elem("Override", {
                PartName: `/word/footer${i + 1}.xml`,
                ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
              })
            )
            .join("") +
          (footnotesRelId
            ? elem("Override", {
                PartName: "/word/footnotes.xml",
                ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
              })
            : "") +
          (endnotesRelId
            ? elem("Override", {
                PartName: "/word/endnotes.xml",
                ContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
              })
            : "") +
          elem("Override", { PartName: "/docProps/core.xml", ContentType: "application/vnd.openxmlformats-package.core-properties+xml" }) +
          [...new Set(mediaImages.map((img) => img.ext))]
            .map((ext) => elem("Default", { Extension: ext, ContentType: DOCX_IMAGE_MIME[ext] }))
            .join("")
      )
    );

  const rootRels =
    XML_DECL +
    elem(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      raw(
        elem("Relationship", { Id: "rId1", Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", Target: "word/document.xml" }) +
          elem("Relationship", { Id: "rId2", Type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", Target: "docProps/core.xml" })
      )
    );

  const documentRels =
    XML_DECL +
    elem(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      raw(
        elem("Relationship", { Id: "rId1", Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", Target: "styles.xml" }) +
          elem("Relationship", { Id: "rId2", Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", Target: "numbering.xml" }) +
          headerRefs
            .map((r, i) =>
              elem("Relationship", {
                Id: r.id,
                Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
                Target: `header${i + 1}.xml`,
              })
            )
            .join("") +
          footerRefs
            .map((r, i) =>
              elem("Relationship", {
                Id: r.id,
                Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
                Target: `footer${i + 1}.xml`,
              })
            )
            .join("") +
          (footnotesRelId
            ? elem("Relationship", {
                Id: footnotesRelId,
                Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
                Target: "footnotes.xml",
              })
            : "") +
          (endnotesRelId
            ? elem("Relationship", {
                Id: endnotesRelId,
                Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
                Target: "endnotes.xml",
              })
            : "") +
          [...hyperlinkRels.entries()]
            .map(([target, id]) =>
              elem("Relationship", {
                Id: id,
                Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                Target: target,
                TargetMode: "External",
              })
            )
            .join("") +
          [...mediaRels.values()]
            .map((a) =>
              elem("Relationship", {
                Id: a.relId,
                Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                Target: a.part.slice("word/".length),
              })
            )
            .join("")
      )
    );

  const parts: Record<string, string | Uint8Array | null> = {
    "[Content_Types].xml": contentTypes,
    "_rels/.rels": rootRels,
    "docProps/core.xml": corePropsXml(options),
    "word/document.xml": documentXml,
    "word/styles.xml": stylesXml(options),
    "word/numbering.xml": numberingXml(),
    "word/_rels/document.xml.rels": documentRels,
  };
  for (const r of headerRefs) parts[r.part] = r.xml;
  for (const r of footerRefs) parts[r.part] = r.xml;
  for (const image of mediaImages) {
    parts[mediaRels.get(image)?.part as string] = image.data;
  }
  if (footnotesRelId) {
    parts["word/footnotes.xml"] =
      XML_DECL + notesPartXml("w:footnotes", "w:footnote", footnotes, contentWidthTwips, hyperlinkRels, mediaRels);
  }
  if (endnotesRelId) {
    parts["word/endnotes.xml"] =
      XML_DECL + notesPartXml("w:endnotes", "w:endnote", endnotes, contentWidthTwips, hyperlinkRels, mediaRels);
  }
  applyParts(parts, options);
  const partList = Object.entries(parts)
    .filter(([, content]) => content != null)
    .map(([name, content]) => ({ name, data: content as string | Uint8Array }));
  return zipWrite(partList, {
    compression: options.compression ?? "deflate",
    modified: options.modified,
  });
}

/* ------------------------------------------------------------------ */
/* Reading                                                             */
/* ------------------------------------------------------------------ */

function collectRuns(
  node: XmlNode,
  runs: DocxRun[],
  hyperlinkTargets?: Map<string, string>,
  files?: Map<string, Uint8Array>
): void {
  for (const childNode of node.children) {
    if (childNode.local === "hyperlink") {
      const relId = childNode.attrs["r:id"] || childNode.attrs.id || "";
      const anchor = childNode.attrs["w:anchor"] || childNode.attrs.anchor || "";
      const target = anchor ? `#${anchor}` : hyperlinkTargets?.get(relId);
      const start = runs.length;
      collectRuns(childNode, runs, hyperlinkTargets, files);
      if (target) {
        for (let i = start; i < runs.length; i++) runs[i].hyperlink = target;
      }
      continue;
    }
    if (childNode.local === "r") {
      const rPr = child(childNode, "rPr");
      const run: DocxRun = { text: "" };
      if (rPr) {
        const b = child(rPr, "b");
        const i = child(rPr, "i");
        const u = child(rPr, "u");
        const strike = child(rPr, "strike");
        const color = child(rPr, "color");
        const sz = child(rPr, "sz");
        if (b && b.attrs.val !== "false" && b.attrs.val !== "0") run.bold = true;
        if (i && i.attrs.val !== "false" && i.attrs.val !== "0") run.italic = true;
        if (u && u.attrs.val !== "none") run.underline = true;
        if (strike) run.strike = true;
        if (color?.attrs.val && color.attrs.val !== "auto") run.color = color.attrs.val;
        if (sz?.attrs.val) run.size = parseInt(sz.attrs.val, 10) / 2;
      }
      let text = "";
      const collectText = (n: XmlNode): void => {
        if (n.local === "t") text += textContent(n);
        else if (n.local === "tab") text += "\t";
        else if (n.local === "br") text += "\n";
        for (const c of n.children) collectText(c);
      };
      collectText(childNode);
      run.text = text;
      const footnoteRef = findAll(childNode, "footnoteReference")[0];
      if (footnoteRef) {
        const id = footnoteRef.attrs["w:id"] || footnoteRef.attrs.id || "";
        run.footnote = /^\d+$/.test(id) ? parseInt(id, 10) : id;
      }
      const endnoteRef = findAll(childNode, "endnoteReference")[0];
      if (endnoteRef) {
        const id = endnoteRef.attrs["w:id"] || endnoteRef.attrs.id || "";
        run.endnote = /^\d+$/.test(id) ? parseInt(id, 10) : id;
      }
      const drawing = find(childNode, "drawing");
      if (drawing) {
        const blip = find(drawing, "blip");
        const embed = blip?.attrs["r:embed"] || blip?.attrs.embed || blip?.attrs["r:id"] || "";
        const target = embed ? hyperlinkTargets?.get(embed) : undefined;
        const image: DocxImage = {};
        if (target) {
          image.target = target;
          const part = target.startsWith("/")
            ? target.slice(1)
            : target.startsWith("word/")
              ? target
              : `word/${target}`;
          const data = files?.get(part);
          if (data) image.data = data;
        }
        const extent = find(drawing, "extent");
        const cx = parseInt(extent?.attrs.cx || "0", 10);
        const cy = parseInt(extent?.attrs.cy || "0", 10);
        if (cx > 0) image.width = Math.round((cx / 914400) * 1000) / 1000;
        if (cy > 0) image.height = Math.round((cy / 914400) * 1000) / 1000;
        const docPr = find(drawing, "docPr");
        const alt = docPr?.attrs.descr || docPr?.attrs.title;
        if (alt) image.alt = alt;
        run.image = image;
      }
      runs.push(run);
    } else {
      collectRuns(childNode, runs, hyperlinkTargets, files);
    }
  }
}

function parseNumbering(files: Map<string, Uint8Array>): Map<number, boolean> {
  // numId -> ordered?
  const result = new Map<number, boolean>();
  const text = zipGetText(files, "word/numbering.xml");
  if (!text) return result;
  const root = parseXml(text);
  const abstractFormats = new Map<number, boolean>();
  for (const abs of findAll(root, "abstractNum")) {
    const id = parseInt(abs.attrs.abstractNumId || "", 10);
    const lvl = child(abs, "lvl");
    const fmt = child(lvl, "numFmt")?.attrs.val || "bullet";
    abstractFormats.set(id, fmt !== "bullet" && fmt !== "none");
  }
  for (const num of findAll(root, "num")) {
    const numId = parseInt(num.attrs.numId || "", 10);
    const absId = parseInt(child(num, "abstractNumId")?.attrs.val || "", 10);
    if (!Number.isNaN(numId)) result.set(numId, abstractFormats.get(absId) ?? false);
  }
  return result;
}

function paragraphFromNode(
  pNode: XmlNode,
  numbering: Map<number, boolean>,
  hyperlinkTargets?: Map<string, string>,
  files?: Map<string, Uint8Array>
): DocxReadParagraph {
  const pPr = child(pNode, "pPr");
  const style = child(pPr, "pStyle")?.attrs.val || undefined;
  const numPr = child(pPr, "numPr");
  const runs: DocxRun[] = [];
  collectRuns(pNode, runs, hyperlinkTargets, files);
  const text = runs.map((r) => r.text).join("");
  const block: DocxReadParagraph = { type: "paragraph", style, text, runs };
  if (numPr) {
    const numId = parseInt(child(numPr, "numId")?.attrs.val || "0", 10);
    block.list = true;
    block.ordered = numbering.get(numId) ?? false;
  }
  return block;
}

/**
 * Cell content: paragraphs in order, with nested tables flattened to
 * tab/newline-joined text (and their runs appended) instead of dropped.
 */
function collectCellContent(
  tc: XmlNode,
  numbering: Map<number, boolean>,
  hyperlinkTargets: Map<string, string> | undefined,
  files: Map<string, Uint8Array> | undefined,
  depth: number
): { text: string; runs: DocxRun[] } {
  const texts: string[] = [];
  const runs: DocxRun[] = [];
  for (const node of tc.children) {
    if (node.local === "p") {
      const para = paragraphFromNode(node, numbering, hyperlinkTargets, files);
      texts.push(para.text);
      runs.push(...para.runs);
    } else if (node.local === "tbl" && depth < 16) {
      const rowTexts: string[] = [];
      for (const tr of childrenOf(node, "tr")) {
        const cellTexts: string[] = [];
        for (const innerTc of childrenOf(tr, "tc")) {
          const inner = collectCellContent(innerTc, numbering, hyperlinkTargets, files, depth + 1);
          cellTexts.push(inner.text);
          runs.push(...inner.runs);
        }
        rowTexts.push(cellTexts.join("\t"));
      }
      texts.push(rowTexts.join("\n"));
    }
  }
  return { text: texts.join("\n"), runs };
}

function tableFromNode(
  tblNode: XmlNode,
  numbering: Map<number, boolean>,
  hyperlinkTargets?: Map<string, string>,
  files?: Map<string, Uint8Array>
): DocxReadTable {
  const rows: string[][] = [];
  const richCells: DocxRun[][][] = [];
  let hasCellImage = false;
  let header = false;
  for (const [rowIdx, tr] of childrenOf(tblNode, "tr").entries()) {
    if (rowIdx === 0) {
      const trPr = child(tr, "trPr");
      const tblHeader = trPr ? child(trPr, "tblHeader") : null;
      header = Boolean(tblHeader && tblHeader.attrs.val !== "false" && tblHeader.attrs.val !== "0");
    }
    const row: string[] = [];
    const richRow: DocxRun[][] = [];
    for (const tc of childrenOf(tr, "tc")) {
      const cell = collectCellContent(tc, numbering, hyperlinkTargets, files, 0);
      if (cell.runs.some((r) => r.image)) hasCellImage = true;
      row.push(cell.text);
      richRow.push(cell.runs);
    }
    rows.push(row);
    richCells.push(richRow);
  }
  const table: DocxReadTable = { type: "table", rows };
  if (header) table.header = true;
  if (hasCellImage) table.cells = richCells;
  return table;
}

function parseHyperlinkTargets(files: Map<string, Uint8Array>): Map<string, string> {
  const targets = new Map<string, string>();
  const relsText = zipGetText(files, "word/_rels/document.xml.rels");
  if (!relsText) return targets;
  const root = parseXml(relsText);
  for (const rel of findAll(root, "Relationship")) {
    const id = rel.attrs.Id || rel.attrs.id || "";
    const target = rel.attrs.Target || rel.attrs.target || "";
    if (id && target) targets.set(id, target);
  }
  return targets;
}

function partTextFromRoot(root: XmlNode, numbering: Map<number, boolean>): string {
  const lines: string[] = [];
  for (const node of root.children) {
    if (node.local === "p") lines.push(paragraphFromNode(node, numbering).text);
    else if (node.local === "tbl") {
      for (const row of tableFromNode(node, numbering).rows) lines.push(row.join("\t"));
    }
  }
  return lines.filter((l) => l !== "").join("\n");
}

function readHeaderFooterParts(
  files: Map<string, Uint8Array>,
  kind: "header" | "footer",
  numbering: Map<number, boolean>
): string[] {
  const pattern = new RegExp(`^word/${kind}\\d*\\.xml$`);
  const names = [...files.keys()].filter((n) => pattern.test(n)).sort();
  const texts: string[] = [];
  for (const name of names) {
    const text = zipGetText(files, name);
    if (!text) continue;
    const partText = partTextFromRoot(parseXml(text), numbering);
    if (partText !== "") texts.push(partText);
  }
  return texts;
}

function readNotesPart(
  files: Map<string, Uint8Array>,
  part: string,
  itemLocal: string,
  numbering: Map<number, boolean>
): DocxNote[] {
  const text = zipGetText(files, part);
  if (!text) return [];
  const root = parseXml(text);
  const notes: DocxNote[] = [];
  for (const item of childrenOf(root, itemLocal)) {
    const kind = item.attrs.type || "";
    if (kind === "separator" || kind === "continuationSeparator" || kind === "continuationNotice") {
      continue;
    }
    const lines: string[] = [];
    for (const p of childrenOf(item, "p")) {
      lines.push(paragraphFromNode(p, numbering).text);
    }
    notes.push({ id: item.attrs.id || "", text: lines.filter((l) => l !== "").join("\n") });
  }
  return notes;
}

/**
 * Read a DOCX file into { blocks, text, headers, footers, footnotes, endnotes }.
 */
export async function readDocx(
  input: BytesInput | Blob,
  options: DocxReadOptions = {}
): Promise<DocxDocument> {
  const bytes = await toBytesAsync(input);
  let files: Map<string, Uint8Array>;
  try {
    files = zipReadFiltered(bytes, {
      maxUncompressedBytes: options.maxUncompressedBytes,
      maxEntries: options.maxEntries,
      // Embedded OLE objects are never surfaced; media is read for images.
      accept: (name) => !name.startsWith("word/embeddings/"),
    }).files;
  } catch (err) {
    throw new Error(`docx.read: ${(err as Error).message}`);
  }
  const docText = zipGetText(files, "word/document.xml");
  if (!docText) throw new Error("docx.read: not a DOCX file (word/document.xml missing)");
  const root = parseXml(docText);
  const body = find(root, "body");
  const numbering = parseNumbering(files);
  const hyperlinkTargets = parseHyperlinkTargets(files);
  const blocks: DocxReadBlock[] = [];
  if (body) {
    for (const node of body.children) {
      if (node.local === "p") blocks.push(paragraphFromNode(node, numbering, hyperlinkTargets, files));
      else if (node.local === "tbl") blocks.push(tableFromNode(node, numbering, hyperlinkTargets, files));
    }
  }
  return {
    blocks,
    text: blocksToText(blocks),
    headers: readHeaderFooterParts(files, "header", numbering),
    footers: readHeaderFooterParts(files, "footer", numbering),
    footnotes: readNotesPart(files, "word/footnotes.xml", "footnote", numbering),
    endnotes: readNotesPart(files, "word/endnotes.xml", "endnote", numbering),
  };
}

export function blocksToText(blocks: DocxReadBlock[]): string {
  const lines: string[] = [];
  blocks.forEach((block, idx) => {
    if (block.type === "table") {
      for (const row of block.rows) lines.push(row.join("\t"));
    } else if (block.list) {
      lines.push(`${block.ordered ? `${idx + 1}.` : "-"} ${block.text}`);
    } else {
      lines.push(block.text);
    }
  });
  return lines.join("\n");
}

/* ------------------------------------------------------------------ */
/* HTML / Markdown conversions (mammoth-style, customisable)           */
/* ------------------------------------------------------------------ */

export interface DocxHtmlOptions {
  /** Map Word style names to HTML tags, e.g. { Heading1: "h2" }. */
  styleMap?: Record<string, string>;
  /** Wrap in a full HTML document. */
  fullPage?: boolean;
  title?: string;
  /** Render the first row of each table as <th>. */
  tableHeader?: boolean;
  [key: string]: unknown;
}

const DEFAULT_HEADING_TAGS: Record<string, string> = {
  Title: "h1",
  Heading1: "h1",
  Heading2: "h2",
  Heading3: "h3",
  Heading4: "h4",
  Heading5: "h5",
  Heading6: "h6",
};

function runToHtml(run: DocxRun): string {
  let html = escapeXml(run.text);
  if (run.image) {
    const img = run.image;
    const src = img.data ? `data:${imageMime(img)};base64,${bytesToBase64(toBytes(img.data))}` : img.target || "";
    const styleParts: string[] = [];
    if (img.width) styleParts.push(`width:${img.width}in`);
    if (img.height) styleParts.push(`height:${img.height}in`);
    html += `<img src="${escapeAttr(src)}" alt="${escapeAttr(img.alt || "")}"${styleParts.length ? ` style="${styleParts.join(";")}"` : ""}>`;
  }
  if (run.underline) html = `<u>${html}</u>`;
  if (run.italic ?? run.i) html = `<em>${html}</em>`;
  if (run.bold ?? run.b) html = `<strong>${html}</strong>`;
  if (typeof run.hyperlink === "string" && run.hyperlink !== "") {
    html = `<a href="${escapeAttr(run.hyperlink)}">${html}</a>`;
  }
  const styles: string[] = [];
  if (run.color) styles.push(`color:#${String(run.color).replace(/^#/, "")}`);
  if (run.size) styles.push(`font-size:${run.size}pt`);
  if (styles.length) html = `<span style="${escapeAttr(styles.join(";"))}">${html}</span>`;
  return html;
}

function runsToHtml(runs: DocxRun[]): string {
  return runs.map(runToHtml).join("");
}

async function resolveDocument(
  input: BytesInput | Blob | DocxDocument | DocxBlockInput[] | unknown
): Promise<DocxDocument> {
  if (input != null && typeof input === "object" && !Array.isArray(input)) {
    const maybe = input as DocxDocument;
    if (Array.isArray(maybe.blocks)) return maybe;
  }
  return readDocx(input as BytesInput | Blob);
}

/** Convert a DOCX (bytes, Blob, or read model) to HTML. */
export async function docxToHtml(
  input: BytesInput | Blob | DocxDocument,
  options: DocxHtmlOptions = {}
): Promise<string> {
  const doc = await resolveDocument(input);
  const tagMap = { ...DEFAULT_HEADING_TAGS, ...(options.styleMap || {}) };
  const parts: string[] = [];
  let listOpen: "ul" | "ol" | null = null;
  const closeList = (): void => {
    if (listOpen) {
      parts.push(`</${listOpen}>`);
      listOpen = null;
    }
  };
  for (const block of doc.blocks) {
    if (block.type === "paragraph" && block.list) {
      const wanted = block.ordered ? "ol" : "ul";
      if (listOpen !== wanted) {
        closeList();
        parts.push(`<${wanted}>`);
        listOpen = wanted;
      }
      parts.push(`<li>${runsToHtml(block.runs)}</li>`);
      continue;
    }
    closeList();
    if (block.type === "table") {
      const rowsHtml = block.rows
        .map((row, rIdx) => {
          const tag = rIdx === 0 && (options.tableHeader || block.header) ? "th" : "td";
          const cells = row
            .map((cell, cIdx) => {
              const rich = block.cells?.[rIdx]?.[cIdx];
              const inner =
                rich && rich.some((r) => r.image) ? rich.map((r) => runToHtml(r)).join("") : escapeXml(cell);
              return `<${tag}>${inner}</${tag}>`;
            })
            .join("");
          return `<tr>${cells}</tr>`;
        })
        .join("");
      parts.push(`<table>${rowsHtml}</table>`);
    } else {
      const tag = (block.style && tagMap[block.style]) || "p";
      parts.push(`<${tag}>${runsToHtml(block.runs)}</${tag}>`);
    }
  }
  closeList();
  const bodyHtml = parts.join("\n");
  if (options.fullPage) {
    const title = options.title || "Document";
    return `<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8"><title>${escapeXml(title)}</title><style>body{font-family:Calibri,Arial,sans-serif;line-height:1.5;max-width:800px;margin:2rem auto;padding:0 1rem}table{border-collapse:collapse}td,th{border:1px solid #bfbfbf;padding:4px 8px}</style></head><body>\n${bodyHtml}\n</body></html>`;
  }
  return bodyHtml;
}

function runToMarkdown(run: DocxRun): string {
  let text = run.text;
  if (run.image) {
    const img = run.image;
    const src = img.data ? `data:${imageMime(img)};base64,${bytesToBase64(toBytes(img.data))}` : img.target || "";
    text += `![${(img.alt || "").replace(/[\[\]]/g, "")}](${src.replace(/\)/g, "%29")})`;
  }
  if (run.bold ?? run.b) text = `**${text}**`;
  if (run.italic ?? run.i) text = `*${text}*`;
  if (run.underline) text = `<u>${text}</u>`;
  if (typeof run.hyperlink === "string" && run.hyperlink !== "") {
    text = `[${text}](${run.hyperlink.replace(/\)/g, "%29")})`;
  }
  return text;
}

/** Convert a DOCX (bytes, Blob, or read model) to Markdown. */
export async function docxToMarkdown(
  input: BytesInput | Blob | DocxDocument
): Promise<string> {
  const doc = await resolveDocument(input);
  const lines: string[] = [];
  let listIndex = 0;
  for (const block of doc.blocks) {
    if (block.type === "table") {
      listIndex = 0;
      if (block.rows.length === 0) continue;
      const cellText = (c: string, rIdx: number, cIdx: number): string => {
        const rich = block.cells?.[rIdx]?.[cIdx];
        if (rich && rich.some((r) => r.image)) {
          return rich.map((r) => runToMarkdown(r)).join("").replace(/\|/g, "\\|");
        }
        return escapeXml(c).replace(/\|/g, "\\|");
      };
      const header = block.rows[0];
      lines.push(`| ${header.map((c, cIdx) => cellText(c, 0, cIdx)).join(" | ")} |`);
      lines.push(`| ${header.map(() => "---").join(" | ")} |`);
      block.rows.slice(1).forEach((row, i) => {
        lines.push(`| ${row.map((c, cIdx) => cellText(c, i + 1, cIdx)).join(" | ")} |`);
      });
      lines.push("");
    } else if (block.list) {
      listIndex++;
      const prefix = block.ordered ? `${listIndex}.` : "-";
      lines.push(`${prefix} ${block.runs.map(runToMarkdown).join("")}`);
    } else {
      listIndex = 0;
      const text = block.runs.map(runToMarkdown).join("");
      const heading =
        block.style === "Title"
          ? 1
          : block.style && /^Heading(\d)$/.test(block.style)
            ? parseInt(block.style.slice(-1), 10)
            : 0;
      if (heading > 0) lines.push(`${"#".repeat(heading)} ${text}`);
      else lines.push(text);
      lines.push("");
    }
  }
  return lines.join("\n").trimEnd() + "\n";
}

/** Extract plain text from a DOCX. */
export async function docxToText(
  input: BytesInput | Blob | DocxDocument
): Promise<string> {
  const doc = await resolveDocument(input);
  return doc.text;
}

export const docx = {
  write: writeDocx,
  read: readDocx,
  toText: docxToText,
  toHtml: docxToHtml,
  toMarkdown: docxToMarkdown,
};

export default docx;
