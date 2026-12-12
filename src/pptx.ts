/**
 * PPTX (PowerPoint) writer and reader.
 *
 * Write accepts a slide array, a presentation object, or a single slide:
 *   [{ title: "Hi", bullets: ["one", "two"] }, { shapes: [...] }]
 *   { slides: [{ title, subtitle, text, shapes, table, background }] }
 * Shapes use inches (like pptxgenjs):
 *   { type: "rect", x: 1, y: 1, w: 3, h: 2, text: "Box", fill: "4472C4" }
 *   { type: "image", x, y, w, h, data: pngBytes }
 *
 * Read returns slide texts, shapes, and tables.
 */
import { zipReadFiltered, zipWrite, zipGetText, toBytes, type BytesInput } from "./zip.js";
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
import { isPlainObject, toBytesAsync } from "./utils.js";

export interface PptxRun {
  text: string;
  bold?: boolean;
  b?: boolean;
  italic?: boolean;
  i?: boolean;
  underline?: boolean;
  color?: string;
  fontSize?: number;
  size?: number;
  fontFace?: string;
  font?: string;
  [key: string]: unknown;
}

export type PptxRunInput = string | PptxRun;

export interface PptxShape {
  type?: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  text?: string;
  runs?: PptxRunInput[];
  fill?: string;
  color?: string;
  line?: string;
  lineColor?: string;
  lineWidth?: number;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  fontFace?: string;
  align?: string;
  valign?: string;
  /** Rotation in degrees clockwise. */
  rotation?: number;
  data?: BytesInput;
  image?: BytesInput;
  format?: string;
  [key: string]: unknown;
}

export interface PptxTableInput {
  rows: unknown[][];
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  widths?: number[];
  colW?: number[];
  header?: boolean;
  [key: string]: unknown;
}

export interface PptxSlideInput {
  title?: string | PptxRunInput[];
  subtitle?: string;
  text?: string | string[];
  bullets?: unknown[];
  shapes?: PptxShape[];
  table?: PptxTableInput;
  background?: string;
  layout?: string;
  /** Speaker notes text (newline-split paragraphs). */
  notes?: string;
  [key: string]: unknown;
}

export type PptxLayoutName = "16x9" | "16x10" | "4x3" | "wide";

export interface PptxWriteOptions {
  layout?: PptxLayoutName | { cx: number; cy: number };
  width?: number;
  height?: number;
  title?: string;
  author?: string;
  creator?: string;
  compression?: string;
  parts?: Record<string, string | Uint8Array | null>;
  onBeforeWrite?: (parts: Record<string, string | Uint8Array | null>) => void;
  modified?: Date;
  [key: string]: unknown;
}

export interface PptxReadShape {
  name?: string;
  /** Preset geometry name from `prst`, e.g. "roundRect", "ellipse". */
  type?: string;
  text: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  /** Solid fill colour (srgb hex), when the shape has one. */
  fill?: string;
  /** Outline colour, when the shape has a solid line. */
  line?: string;
  /** Outline width in points, when set. */
  lineWidth?: number;
  /** Rotation in degrees, when set. */
  rotation?: number;
}

export interface PptxReadImage {
  name: string;
  /** Part name inside the package, e.g. "ppt/media/image1.png". */
  target: string;
  /** Raw image bytes; omitted when includeImages is false. */
  data?: Uint8Array;
}

export interface PptxReadSlide {
  texts: string[];
  shapes: PptxReadShape[];
  tables: string[][][];
  images: PptxReadImage[];
  /** Speaker-notes text when the slide has a notes part. */
  notes?: string;
}

export interface PptxPresentation {
  slides: PptxReadSlide[];
  slideSize: { cx: number; cy: number };
  slideCount: number;
}

const EMU_PER_INCH = 914400;
const GROUP_PROPS =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

function emu(inches: number): number {
  return Math.round(inches * EMU_PER_INCH);
}

function pptxColor(color: unknown): string | null {
  if (color == null) return null;
  let c = String(color).trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{8}$/.test(c)) c = c.slice(2);
  if (/^[0-9a-fA-F]{3}$/.test(c)) c = c.split("").map((ch) => ch + ch).join("");
  return c.toUpperCase();
}

function slideSizeInches(options: PptxWriteOptions): { w: number; h: number } {
  if (typeof options.width === "number" && typeof options.height === "number") {
    return { w: options.width, h: options.height };
  }
  if (isPlainObject(options.layout) && typeof (options.layout as { cx: number }).cx === "number") {
    const l = options.layout as { cx: number; cy: number };
    return { w: l.cx / EMU_PER_INCH, h: l.cy / EMU_PER_INCH };
  }
  switch (options.layout) {
    case "16x10":
      return { w: 10, h: 6.25 };
    case "4x3":
      return { w: 10, h: 7.5 };
    case "wide":
      return { w: 13.333, h: 7.5 };
    case "16x9":
    default:
      return { w: 10, h: 5.625 };
  }
}

function themeXml(): string {
  return (
    XML_DECL +
    `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>` +
    `<a:clrScheme name="Office">` +
    `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>` +
    `<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>` +
    `<a:dk2><a:srgbClr val="44546A"/></a:dk2>` +
    `<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>` +
    `<a:accent1><a:srgbClr val="4472C4"/></a:accent1>` +
    `<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>` +
    `<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>` +
    `<a:accent4><a:srgbClr val="FFC000"/></a:accent4>` +
    `<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>` +
    `<a:accent6><a:srgbClr val="70AD47"/></a:accent6>` +
    `<a:hlink><a:srgbClr val="0563C1"/></a:hlink>` +
    `<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>` +
    `</a:clrScheme>` +
    `<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="Office">` +
    `<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
    `<a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
    `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
    `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>` +
    `</a:fmtScheme>` +
    `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`
  );
}

function slideMasterXml(): string {
  return (
    XML_DECL +
    `<p:sldMaster ${NS}><p:cSld><p:spTree>${GROUP_PROPS}</p:spTree></p:cSld>` +
    `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
    `<p:sldLayoutIdLst><p:sldLayoutId id="2147483648" r:id="rId2"/><p:sldLayoutId id="2147483649" r:id="rId3"/></p:sldLayoutIdLst>` +
    `<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="2800"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="1400"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1400"/></a:lvl1pPr></p:otherStyle></p:txStyles>` +
    `</p:sldMaster>`
  );
}

function slideLayoutXml(kind: "blank" | "title"): string {
  const titleShape =
    kind === "title"
      ? `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title" idx="0"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="365760"/><a:ext cx="8229600" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`
      : "";
  return (
    XML_DECL +
    `<p:sldLayout ${NS} type="${kind}" preserve="1"><p:cSld name="${kind === "title" ? "Title" : "Blank"}"><p:spTree>${GROUP_PROPS}${titleShape}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
  );
}

function normalizeRun(run: PptxRunInput | unknown): PptxRun {
  if (typeof run === "string") return { text: run };
  if (run != null && typeof run === "object") {
    const r = run as PptxRun;
    return { ...r, text: r.text != null ? String(r.text) : "" };
  }
  return { text: run == null ? "" : String(run) };
}

function runsOf(item: unknown): PptxRun[] {
  if (typeof item === "string") return [{ text: item }];
  if (Array.isArray(item)) return item.map(normalizeRun);
  if (isPlainObject(item)) {
    if (Array.isArray(item.runs)) return (item.runs as PptxRunInput[]).map(normalizeRun);
    return [normalizeRun(item as PptxRun)];
  }
  return [{ text: item == null ? "" : String(item) }];
}

interface ParagraphSpec {
  runs: PptxRun[];
  align?: string;
  bullet?: boolean;
  ordered?: boolean;
  level?: number;
}

function runPrXml(run: PptxRun, defaultSize?: number): string {
  const size = run.fontSize ?? run.size ?? defaultSize;
  const attrs: Record<string, string | number> = { lang: "en-US", dirty: "0" };
  if (size != null) attrs.sz = Math.round(size * 100);
  if (run.bold ?? run.b) attrs.b = "1";
  if (run.italic ?? run.i) attrs.i = "1";
  if (run.underline) attrs.u = "single";
  const parts: string[] = [];
  const color = pptxColor(run.color);
  if (color) {
    parts.push(elem("a:solidFill", null, raw(elem("a:srgbClr", { val: color }))));
  }
  parts.push(elem("a:latin", { typeface: run.fontFace || run.font || "Calibri" }));
  return elem("a:rPr", attrs, raw(parts.join("")));
}

function paragraphXml(spec: ParagraphSpec, defaultSize?: number): string {
  const pPrParts: string[] = [];
  if (spec.level) pPrParts.push(elem("a:buClr", null, raw(elem("a:srgbClr", { val: "404040" }))));
  if (spec.bullet) {
    pPrParts.push(
      elem("a:buSzPct", { val: "100000" }) +
        elem("a:buFont", { typeface: "Arial" }) +
        (spec.ordered
          ? elem("a:buAutoNum", { type: "arabicPeriod" })
          : elem("a:buChar", { char: "•" }))
    );
  }
  const pPrAttrs: Record<string, string | number> = {};
  if (spec.align) pPrAttrs.algn = spec.align;
  if (spec.level) pPrAttrs.lvl = spec.level;
  const pPr = spec.bullet || spec.align || spec.level
    ? elem("a:pPr", pPrAttrs, raw(pPrParts.join("")))
    : "";
  const runsXml = spec.runs
    .map(
      (run) =>
        elem(
          "a:r",
          null,
          raw(runPrXml(run, defaultSize) + elem("a:t", null, raw(escapeXml(run.text))))
        )
    )
    .join("");
  return elem("a:p", null, raw(pPr + runsXml));
}

function txBodyXml(
  paragraphs: ParagraphSpec[],
  opts: { anchor?: string; defaultSize?: number; wrap?: string } = {}
): string {
  const bodyPr = elem("a:bodyPr", {
    wrap: opts.wrap ?? "square",
    anchor: opts.anchor || "t",
  });
  const body =
    paragraphs.length === 0
      ? elem("a:p", null)
      : paragraphs.map((p) => paragraphXml(p, opts.defaultSize)).join("");
  return elem("p:txBody", null, raw(bodyPr + body));
}

function solidFillXml(color: string | undefined): string {
  const c = pptxColor(color);
  return c ? elem("a:solidFill", null, raw(elem("a:srgbClr", { val: c }))) : "";
}

function spPrXml(
  shape: PptxShape,
  geom: string
): string {
  const xfrm = elem(
    "a:xfrm",
    shape.rotation != null ? { rot: Math.round(shape.rotation * 60000) } : null,
    raw(
      elem("a:off", { x: emu(shape.x || 0), y: emu(shape.y || 0) }) +
        elem("a:ext", { cx: emu(shape.w || 1), cy: emu(shape.h || 1) })
    )
  );
  const geomXml = elem("a:prstGeom", { prst: geom }, raw(elem("a:avLst", null)));
  const fill = solidFillXml(shape.fill);
  let lineXml = "";
  const lineColor = shape.line || shape.lineColor;
  if (lineColor) {
    lineXml = elem(
      "a:ln",
      shape.lineWidth ? { w: emu(shape.lineWidth / 72) } : null,
      raw(solidFillXml(lineColor))
    );
  }
  return elem("p:spPr", null, raw(xfrm + geomXml + fill + lineXml));
}

const GEOM_MAP: Record<string, string> = {
  rect: "rect",
  rectangle: "rect",
  roundrect: "roundRect",
  roundedrect: "roundRect",
  ellipse: "ellipse",
  oval: "ellipse",
  circle: "ellipse",
  diamond: "diamond",
  triangle: "triangle",
  rightarrow: "rightArrow",
  arrow: "rightArrow",
  star: "star5",
  star5: "star5",
  hexagon: "hexagon",
  pentagon: "pentagon",
  chevron: "chevron",
  parallelogram: "parallelogram",
  trapezoid: "trapezoid",
  donut: "donut",
};

function shapeGeom(type: string | undefined): string {
  if (!type) return "rect";
  return GEOM_MAP[type.toLowerCase().replace(/[\s_-]/g, "")] || "rect";
}

function shapeTextParagraphs(shape: PptxShape): ParagraphSpec[] {
  if (Array.isArray(shape.runs)) {
    return [{ runs: shape.runs.map(normalizeRun), align: shape.align }];
  }
  if (typeof shape.text === "string") {
    return shape.text.split("\n").map((line) => ({
      runs: runsOf(line).map((r) => ({
        ...r,
        fontSize: r.fontSize ?? r.size ?? shape.fontSize,
        bold: r.bold ?? shape.bold,
        italic: r.italic ?? shape.italic,
        color: r.color ?? shape.color,
        fontFace: r.fontFace ?? r.font ?? shape.fontFace,
      })),
      align: shape.align,
    }));
  }
  return [];
}

function shapeXml(id: number, shape: PptxShape): string {
  const geom = shapeGeom(shape.type);
  const name = shape.type ? `${shape.type} ${id}` : `Shape ${id}`;
  const nvSpPr = elem(
    "p:nvSpPr",
    null,
    raw(
      elem("p:cNvPr", { id: String(id), name }) +
        elem("p:cNvSpPr", null, raw(elem("a:spLocks", { noGrp: "1" }))) +
        elem("p:nvPr", null)
    )
  );
  const txBody = shapeTextParagraphs(shape).length || shape.text
    ? txBodyXml(shapeTextParagraphs(shape), {
        anchor:
          shape.valign === "middle" || shape.valign === "center"
            ? "ctr"
            : shape.valign === "bottom"
              ? "b"
              : shape.valign,
        defaultSize: shape.fontSize,
      })
    : "";
  return elem("p:sp", null, raw(nvSpPr + spPrXml(shape, geom) + txBody));
}
function tableXml(
  id: number,
  table: PptxTableInput,
  slideW: number,
  defaultY: number
): string {
  const rows = table.rows || [];
  const colCount = Math.max(1, ...rows.map((r) => (Array.isArray(r) ? r.length : 1)));
  const totalW = table.w ?? slideW - 1;
  const widthsInches =
    table.widths && table.widths.length === colCount
      ? table.widths
      : table.colW && table.colW.length === colCount
        ? table.colW
        : new Array<number>(colCount).fill(totalW / colCount);
  const cellH = table.h ? table.h / Math.max(1, rows.length) : 0.4;
  const grid = widthsInches.map((w) => elem("a:gridCol", { w: String(emu(w)) })).join("");
  const rowsXml = rows
    .map((row, rIdx) => {
      const cells = (Array.isArray(row) ? row : [row]).map((cell) => {
        const isHeader = table.header !== false && rIdx === 0;
        const cellText = Array.isArray(cell) || isPlainObject(cell)
          ? runsOf(cell)
          : [{ text: cell == null ? "" : String(cell) }];
        const runs = cellText.map((r) => ({
          ...r,
          bold: r.bold ?? (isHeader ? true : undefined),
        }));
        const txBody = txBodyXml([{ runs }], { defaultSize: 14 });
        const tcPr = elem(
          "a:tcPr",
          null,
          raw(isHeader ? elem("a:solidFill", null, raw(elem("a:srgbClr", { val: "D9E1F2" }))) : "")
        );
        return elem("a:tc", null, raw(txBody + tcPr));
      });
      while (cells.length < colCount) cells.push(elem("a:tc", null, raw(txBodyXml([]) + elem("a:tcPr", null))));
      return elem("a:tr", { h: String(emu(cellH)) }, raw(cells.join("")));
    })
    .join("");
  const graphicData = elem(
    "a:graphicData",
    { uri: "http://schemas.openxmlformats.org/drawingml/2006/table" },
    raw(
      elem(
        "a:tbl",
        null,
        raw(
          elem(
            "a:tblPr",
            { firstRow: table.header === false ? "0" : "1", bandRow: "1" },
            raw(elem("a:tableStyleId", null, raw("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")))
          ) + elem("a:tblGrid", null, raw(grid)) + rowsXml
        )
      )
    )
  );
  const xfrm = elem(
    "p:xfrm",
    null,
    raw(
      elem("a:off", { x: emu(table.x ?? 0.5), y: emu(table.y ?? defaultY) }) +
        elem("a:ext", { cx: emu(totalW), cy: emu(table.h ?? cellH * rows.length) })
    )
  );
  return elem(
    "p:graphicFrame",
    null,
    raw(
      elem(
        "p:nvGraphicFramePr",
        null,
        raw(
          elem("p:cNvPr", { id: String(id), name: "Table" }) +
            elem("p:cNvGraphicFramePr", null, raw(elem("a:graphicFrameLocks", { noGrp: "1" }))) +
            elem("p:nvPr", null)
        )
      ) +
        xfrm +
        elem("a:graphic", null, raw(graphicData))
    )
  );
}

function sniffImageFormat(data: Uint8Array, hint?: string): { ext: string; mime: string } {
  if (data.length >= 8 && data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47) {
    return { ext: "png", mime: "image/png" };
  }
  if (data.length >= 3 && data[0] === 0xff && data[1] === 0xd8 && data[2] === 0xff) {
    return { ext: "jpg", mime: "image/jpeg" };
  }
  if (hint === "jpg" || hint === "jpeg") return { ext: "jpg", mime: "image/jpeg" };
  if (hint === "gif") return { ext: "gif", mime: "image/gif" };
  return { ext: "png", mime: "image/png" };
}

interface SlideBuildContext {
  media: Array<{ name: string; ext: string; data: Uint8Array }>;
  mediaCounter: number;
}

function imageShapeXml(
  id: number,
  shape: PptxShape,
  ctx: SlideBuildContext,
  relIds: string[]
): string {
  const rawData = shape.data ?? shape.image;
  if (rawData == null) return shapeXml(id, shape);
  const data = toBytes(rawData);
  const { ext } = sniffImageFormat(data, shape.format);
  ctx.mediaCounter++;
  const mediaName = `image${ctx.mediaCounter}.${ext}`;
  ctx.media.push({ name: mediaName, ext, data });
  const relId = `rId${relIds.length + 2}`;
  relIds.push(relId);
  const nvPicPr = elem(
    "p:nvPicPr",
    null,
    raw(
      elem("p:cNvPr", { id: String(id), name: mediaName }) +
        elem("p:cNvPicPr", null, raw(elem("a:picLocks", { noChangeAspect: "1" }))) +
        elem("p:nvPr", null)
    )
  );
  const blipFill = elem(
    "p:blipFill",
    null,
    raw(
      elem("a:blip", { "r:embed": relId }) +
        elem("a:stretch", null, raw(elem("a:fillRect", null)))
    )
  );
  return elem("p:pic", null, raw(nvPicPr + blipFill + spPrXml(shape, "rect")));
}

function normalizeSlides(input: unknown): PptxSlideInput[] {
  if (Array.isArray(input)) return input as PptxSlideInput[];
  if (isPlainObject(input) && Array.isArray(input.slides)) {
    return input.slides as PptxSlideInput[];
  }
  if (isPlainObject(input)) return [input as PptxSlideInput];
  return [];
}

function slideXml(
  slide: PptxSlideInput,
  slideW: number,
  ctx: SlideBuildContext,
  imageRelIds: string[]
): string {
  let nextId = 2;
  const parts: string[] = [];
  let cursorY = 0.3;

  const addTitle = slide.title != null && slide.title !== "";
  if (addTitle) {
    const runs: PptxRun[] = Array.isArray(slide.title)
      ? (slide.title as PptxRunInput[]).map(normalizeRun).map((r) => ({
          ...r,
          fontSize: r.fontSize ?? r.size ?? 32,
          bold: r.bold ?? true,
        }))
      : [{ text: String(slide.title), fontSize: 32, bold: true }];
    parts.push(
      shapeXml(nextId++, {
        type: "text",
        x: 0.5,
        y: cursorY,
        w: slideW - 1,
        h: 0.9,
        runs,
        valign: "ctr",
      })
    );
    cursorY += 1.05;
  }

  if (slide.subtitle) {
    parts.push(
      shapeXml(nextId++, {
        type: "text",
        x: 0.5,
        y: cursorY,
        w: slideW - 1,
        h: 0.5,
        text: String(slide.subtitle),
        fontSize: 18,
        color: "595959",
        valign: "ctr",
      })
    );
    cursorY += 0.65;
  }

  const bulletSpecs: ParagraphSpec[] = [];
  if (Array.isArray(slide.bullets)) {
    for (const item of slide.bullets) {
      bulletSpecs.push({
        runs: runsOf(item),
        bullet: true,
        ordered: isPlainObject(item) && (item as { ordered?: boolean }).ordered === true,
        level:
          isPlainObject(item) && typeof (item as { level?: number }).level === "number"
            ? (item as { level: number }).level
            : 0,
      });
    }
  }
  const textLines: string[] = [];
  if (typeof slide.text === "string") textLines.push(...slide.text.split("\n"));
  else if (Array.isArray(slide.text)) textLines.push(...slide.text.map((t) => String(t)));
  for (const line of textLines) bulletSpecs.push({ runs: runsOf(line) });

  if (bulletSpecs.length > 0) {
    const height = Math.max(0.6, bulletSpecs.length * 0.38);
    const shape: PptxShape = {
      type: "text",
      x: 0.5,
      y: cursorY,
      w: slideW - 1,
      h: height,
      valign: "t",
    };
    const nvId = nextId++;
    const nvSpPr = elem(
      "p:nvSpPr",
      null,
      raw(elem("p:cNvPr", { id: String(nvId), name: "Text" }) + elem("p:cNvSpPr", null, raw(elem("a:spLocks", { noGrp: "1" }))) + elem("p:nvPr", null))
    );
    parts.push(
      elem(
        "p:sp",
        null,
        raw(nvSpPr + spPrXml(shape, "rect") + txBodyXml(bulletSpecs, { defaultSize: 18 }))
      )
    );
    cursorY += height + 0.15;
  }

  if (Array.isArray(slide.shapes)) {
    for (const shape of slide.shapes) {
      const isImage =
        shape.type === "image" || (shape.type == null && (shape.data != null || shape.image != null));
      if (isImage) parts.push(imageShapeXml(nextId++, shape, ctx, imageRelIds));
      else parts.push(shapeXml(nextId++, shape));
    }
  }

  if (slide.table && Array.isArray(slide.table.rows)) {
    parts.push(tableXml(nextId++, slide.table, slideW, cursorY));
  }

  const bgXml = slide.background
    ? elem(
        "p:bg",
        null,
        raw(
          elem(
            "p:bgPr",
            null,
            raw(solidFillXml(slide.background) + elem("a:effectLst", null))
          )
        )
      )
    : "";

  return (
    XML_DECL +
    `<p:sld ${NS}>` +
    elem(
      "p:cSld",
      null,
      raw(bgXml + elem("p:spTree", null, raw(GROUP_PROPS + parts.join(""))))
    ) +
    elem("p:clrMapOvr", null, raw(elem("a:masterClrMapping", null))) +
    "</p:sld>"
  );
}

function corePropsXml(options: PptxWriteOptions): string {
  const now = (options.modified instanceof Date ? options.modified : new Date()).toISOString();
  const creator = options.creator || options.author || "officelite";
  const title = options.title || "";
  return (
    XML_DECL +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    (title ? elem("dc:title", null, raw(escapeXml(title))) : "<dc:title/>") +
    elem("dc:creator", null, raw(escapeXml(creator))) +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${escapeXml(now)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${escapeXml(now)}</dcterms:modified>` +
    `</cp:coreProperties>`
  );
}

function relationshipsXml(rels: Array<{ id: string; type: string; target: string }>): string {
  return (
    XML_DECL +
    elem(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      raw(
        rels
          .map((r) => elem("Relationship", { Id: r.id, Type: r.type, Target: r.target }))
          .join("")
      )
    )
  );
}

const REL_TYPES = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  coreProperties: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
  slideMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
  slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
  slideLayout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
  theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  notesSlide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
};

function notesSlideXml(notes: string): string {
  const paragraphs = String(notes)
    .split("\n")
    .map((line) =>
      elem(
        "a:p",
        null,
        raw(elem("a:r", null, raw(elem("a:t", null, raw(escapeXml(line))))))
      )
    )
    .join("");
  const shape = elem(
    "p:sp",
    null,
    raw(
      elem(
        "p:nvSpPr",
        null,
        raw(
          elem("p:cNvPr", { id: 2, name: "Notes Placeholder" }) +
            elem("p:cNvSpPr", null, raw(elem("a:spLocks", { noGrp: 1 }))) +
            elem("p:nvPr", null, raw(elem("p:ph", { type: "body", idx: 1 })))
        )
      ) +
        elem("p:spPr", null) +
        elem(
          "p:txBody",
          null,
          raw(elem("a:bodyPr", null) + elem("a:lstStyle", null) + paragraphs)
        )
    )
  );
  return (
    XML_DECL +
    elem(
      "p:notes",
      {
        "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      },
      raw(
        elem("p:cSld", null, raw(elem("p:spTree", null, raw(GROUP_PROPS + shape)))) +
          elem("p:clrMapOvr", null, raw(elem("a:masterClrMapping", null)))
      )
    )
  );
}

/**
 * Write a PPTX presentation.
 * @returns {Uint8Array}
 */
export function writePptx(input: unknown, options: PptxWriteOptions = {}): Uint8Array {
  if (input == null) throw new TypeError("pptx.write: input is required");
  const slides = normalizeSlides(input);
  if (slides.length === 0) throw new Error("pptx.write: presentation has no slides");
  const { w: slideW, h: slideH } = slideSizeInches(options);

  const ctx: SlideBuildContext = { media: [], mediaCounter: 0 };
  const slideXmls: string[] = [];
  const slideRelIdsPerSlide: string[][] = [];
  slides.forEach((slide) => {
    const imageRelIds: string[] = [];
    slideRelIdsPerSlide.push(imageRelIds);
    slideXmls.push(slideXml(slide, slideW, ctx, imageRelIds));
  });
  // Media order must match the relIds assigned during slide builds; media
  // parts are collected in encounter order, slides reference them by relId
  // allocated sequentially per slide starting after the layout rel (rId1).

  const presentationXml =
    XML_DECL +
    `<p:presentation ${NS}>` +
    `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    `<p:sldIdLst>` +
    slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join("") +
    `</p:sldIdLst>` +
    `<p:sldSz cx="${emu(slideW)}" cy="${emu(slideH)}"/>` +
    `<p:notesSz cx="6858000" cy="9144000"/>` +
    `</p:presentation>`;

  const presentationRels = relationshipsXml([
    { id: "rId1", type: REL_TYPES.slideMaster, target: "slideMasters/slideMaster1.xml" },
    ...slides.map((_, i) => ({
      id: `rId${i + 2}`,
      type: REL_TYPES.slide,
      target: `slides/slide${i + 1}.xml`,
    })),
  ]);

  const masterRels = relationshipsXml([
    { id: "rId1", type: REL_TYPES.theme, target: "../theme/theme1.xml" },
    { id: "rId2", type: REL_TYPES.slideLayout, target: "../slideLayouts/slideLayout1.xml" },
    { id: "rId3", type: REL_TYPES.slideLayout, target: "../slideLayouts/slideLayout2.xml" },
  ]);

  const rootRels = relationshipsXml([
    { id: "rId1", type: REL_TYPES.officeDocument, target: "ppt/presentation.xml" },
    { id: "rId2", type: REL_TYPES.coreProperties, target: "docProps/core.xml" },
  ]);

  const mediaBySlide: Array<Array<{ name: string; ext: string }>> = slides.map(() => []);
  // Re-derive per-slide media from relIds: imageShapeXml pushed media in
  // order and allocated relIds sequentially; align media slices by rel count
  // is ambiguous, so instead record media names on the relIds list order:
  // relIds[i] were allocated in encounter order within each slide.
  let mediaCursor = 0;
  slideRelIdsPerSlide.forEach((relIds, slideIdx) => {
    for (let k = 0; k < relIds.length; k++) {
      mediaBySlide[slideIdx].push(ctx.media[mediaCursor++]);
    }
  });

  const notesEntries: Array<{ slideIndex: number; noteNumber: number }> = [];
  slides.forEach((slide, i) => {
    if (typeof slide.notes === "string" && slide.notes !== "") {
      notesEntries.push({ slideIndex: i, noteNumber: notesEntries.length + 1 });
    }
  });
  const notesBySlide = new Map(notesEntries.map((e) => [e.slideIndex, e.noteNumber]));

  const contentTypes =
    XML_DECL +
    elem(
      "Types",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/content-types" },
      raw(
        elem("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" }) +
          elem("Default", { Extension: "xml", ContentType: "application/xml" }) +
          elem("Default", { Extension: "png", ContentType: "image/png" }) +
          elem("Default", { Extension: "jpg", ContentType: "image/jpeg" }) +
          elem("Default", { Extension: "jpeg", ContentType: "image/jpeg" }) +
          elem("Default", { Extension: "gif", ContentType: "image/gif" }) +
          elem("Override", { PartName: "/ppt/presentation.xml", ContentType: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml" }) +
          elem("Override", { PartName: "/ppt/slideMasters/slideMaster1.xml", ContentType: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml" }) +
          elem("Override", { PartName: "/ppt/slideLayouts/slideLayout1.xml", ContentType: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml" }) +
          elem("Override", { PartName: "/ppt/slideLayouts/slideLayout2.xml", ContentType: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml" }) +
          elem("Override", { PartName: "/ppt/theme/theme1.xml", ContentType: "application/vnd.openxmlformats-officedocument.theme+xml" }) +
          slides.map((_, i) =>
            elem("Override", {
              PartName: `/ppt/slides/slide${i + 1}.xml`,
              ContentType: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
            })
          ).join("") +
          notesEntries
            .map((entry) =>
              elem("Override", {
                PartName: `/ppt/notesSlides/notesSlide${entry.noteNumber}.xml`,
                ContentType: "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
              })
            )
            .join("") +
          elem("Override", { PartName: "/docProps/core.xml", ContentType: "application/vnd.openxmlformats-package.core-properties+xml" })
      )
    );

  const parts: Record<string, string | Uint8Array | null> = {
    "[Content_Types].xml": contentTypes,
    "_rels/.rels": rootRels,
    "docProps/core.xml": corePropsXml(options),
    "ppt/presentation.xml": presentationXml,
    "ppt/_rels/presentation.xml.rels": presentationRels,
    "ppt/slideMasters/slideMaster1.xml": slideMasterXml(),
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": masterRels,
    "ppt/slideLayouts/slideLayout1.xml": slideLayoutXml("blank"),
    "ppt/slideLayouts/slideLayout2.xml": slideLayoutXml("title"),
    "ppt/theme/theme1.xml": themeXml(),
  };
  slides.forEach((slide, i) => {
    parts[`ppt/slides/slide${i + 1}.xml`] = slideXmls[i];
    const layoutTarget = slide.layout === "title" ? "../slideLayouts/slideLayout2.xml" : "../slideLayouts/slideLayout1.xml";
    const rels: Array<{ id: string; type: string; target: string }> = [
      { id: "rId1", type: REL_TYPES.slideLayout, target: layoutTarget },
    ];
    slideRelIdsPerSlide[i].forEach((relId, k) => {
      rels.push({ id: relId, type: REL_TYPES.image, target: `../media/${mediaBySlide[i][k].name}` });
    });
    const noteNumber = notesBySlide.get(i);
    if (noteNumber !== undefined) {
      rels.push({
        id: `rId${slideRelIdsPerSlide[i].length + 2}`,
        type: REL_TYPES.notesSlide,
        target: `../notesSlides/notesSlide${noteNumber}.xml`,
      });
      parts[`ppt/notesSlides/notesSlide${noteNumber}.xml`] = notesSlideXml(slide.notes as string);
      parts[`ppt/notesSlides/_rels/notesSlide${noteNumber}.xml.rels`] = relationshipsXml([
        { id: "rId1", type: REL_TYPES.slide, target: `../slides/slide${i + 1}.xml` },
      ]);
    }
    parts[`ppt/slides/_rels/slide${i + 1}.xml.rels`] = relationshipsXml(rels);
  });
  for (const medium of ctx.media) {
    parts[`ppt/media/${medium.name}`] = medium.data;
  }

  if (options.parts) {
    for (const [name, content] of Object.entries(options.parts)) parts[name] = content;
  }
  if (typeof options.onBeforeWrite === "function") options.onBeforeWrite(parts);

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

function normalizePptxTarget(target: string): string {
  let t = String(target || "").replace(/\\/g, "/");
  if (t.startsWith("/")) t = t.slice(1);
  if (!t.startsWith("ppt/")) t = "ppt/" + t;
  return t;
}

function parseRels(files: Map<string, Uint8Array>, path: string): Map<string, string> {
  const map = new Map<string, string>();
  const text = zipGetText(files, path);
  if (!text) return map;
  const root = parseXml(text);
  for (const rel of findAll(root, "Relationship")) {
    if (rel.attrs.Id) map.set(rel.attrs.Id, rel.attrs.Target || "");
  }
  return map;
}

function parseRelsFull(
  files: Map<string, Uint8Array>,
  path: string
): Map<string, { target: string; type: string }> {
  const map = new Map<string, { target: string; type: string }>();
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

function notesTextFromPart(files: Map<string, Uint8Array>, part: string): string | undefined {
  const text = zipGetText(files, part);
  if (!text) return undefined;
  const root = parseXml(text);
  const lines: string[] = [];
  for (const sp of findAll(root, "sp")) {
    const t = shapeText(sp);
    if (t !== "") lines.push(t);
  }
  const joined = lines.join("\n");
  return joined === "" ? undefined : joined;
}

function shapeText(spNode: XmlNode): string {
  const txBody = child(spNode, "txBody");
  if (!txBody) return "";
  const paragraphs: string[] = [];
  for (const p of childrenOf(txBody, "p")) {
    const text = findAll(p, "t").map((t) => textContent(t)).join("");
    paragraphs.push(text);
  }
  return paragraphs.join("\n");
}

function emuToInches(v: string | undefined): number | undefined {
  if (v == null) return undefined;
  const n = parseInt(v, 10);
  return Number.isFinite(n) ? Math.round((n / EMU_PER_INCH) * 1000) / 1000 : undefined;
}

function solidFillColor(parent: XmlNode | null | undefined): string | undefined {
  if (!parent) return undefined;
  const fill = child(parent, "solidFill");
  if (!fill) return undefined;
  const srgb = child(fill, "srgbClr");
  if (srgb?.attrs.val) return srgb.attrs.val;
  const sys = child(fill, "sysClr");
  if (sys?.attrs.lastClr) return sys.attrs.lastClr;
  const scheme = child(fill, "schemeClr");
  if (scheme?.attrs.val) return `scheme:${scheme.attrs.val}`;
  return undefined;
}

function parseSlide(
  slideXmlText: string
): { shapes: PptxReadShape[]; tables: string[][][] } {
  const root = parseXml(slideXmlText);
  const shapes: PptxReadShape[] = [];
  const tables: string[][][] = [];

  for (const sp of findAll(root, "sp")) {
    const cNvPr = find(sp, "cNvPr");
    const xfrm = find(sp, "xfrm");
    const off = child(xfrm, "off");
    const ext = child(xfrm, "ext");
    const spPr = child(sp, "spPr");
    const shape: PptxReadShape = {
      name: cNvPr?.attrs.name,
      text: shapeText(sp),
      x: emuToInches(off?.attrs.x),
      y: emuToInches(off?.attrs.y),
      w: emuToInches(ext?.attrs.cx),
      h: emuToInches(ext?.attrs.cy),
    };
    const prst = spPr ? child(spPr, "prstGeom")?.attrs.prst : undefined;
    if (prst) shape.type = prst;
    const fill = solidFillColor(spPr);
    if (fill) shape.fill = fill;
    const ln = spPr ? child(spPr, "ln") : null;
    const line = solidFillColor(ln);
    if (line) shape.line = line;
    if (ln?.attrs.w) {
      const pts = parseInt(ln.attrs.w, 10) / 12700;
      if (Number.isFinite(pts)) shape.lineWidth = Math.round(pts * 100) / 100;
    }
    if (xfrm?.attrs.rot) {
      const deg = parseInt(xfrm.attrs.rot, 10) / 60000;
      if (Number.isFinite(deg) && deg !== 0) shape.rotation = deg;
    }
    shapes.push(shape);
  }
  for (const frame of findAll(root, "graphicFrame")) {
    const tbl = find(frame, "tbl");
    if (!tbl) continue;
    const rows: string[][] = [];
    for (const tr of childrenOf(tbl, "tr")) {
      const row: string[] = [];
      for (const tc of childrenOf(tr, "tc")) {
        row.push(shapeText(tc));
      }
      rows.push(row);
    }
    tables.push(rows);
  }
  return { shapes, tables };
}

/**
 * Read a PPTX file into slide texts/shapes/tables.
 */
export interface PptxReadOptions {
  /** Attach embedded image bytes per slide (default true). */
  includeImages?: boolean;
  /** ZIP safety limits (defaults: 512 MB total uncompressed, 100000 entries). */
  maxUncompressedBytes?: number;
  maxEntries?: number;
  [key: string]: unknown;
}

export async function readPptx(
  input: BytesInput | Blob,
  options: PptxReadOptions = {}
): Promise<PptxPresentation> {
  const bytes = await toBytesAsync(input);
  let files: Map<string, Uint8Array>;
  try {
    files = zipReadFiltered(bytes, {
      maxUncompressedBytes: options.maxUncompressedBytes,
      maxEntries: options.maxEntries,
      accept: (name) => {
        if (name.startsWith("ppt/embeddings/")) return false;
        if (options.includeImages === false && name.startsWith("ppt/media/")) return false;
        return true;
      },
    }).files;
  } catch (err) {
    throw new Error(`pptx.read: ${(err as Error).message}`);
  }
  const presText = zipGetText(files, "ppt/presentation.xml");
  if (!presText) throw new Error("pptx.read: not a PPTX file (ppt/presentation.xml missing)");
  const pres = parseXml(presText);
  const rels = parseRels(files, "ppt/_rels/presentation.xml.rels");
  const szNode = find(pres, "sldSz");
  const slideSize = {
    cx: parseInt(szNode?.attrs.cx || String(10 * EMU_PER_INCH), 10),
    cy: parseInt(szNode?.attrs.cy || String(5.625 * EMU_PER_INCH), 10),
  };
  const idOx = find(pres, "sldIdLst");
  const slideNodes = childrenOf(idOx, "sldId");
  const slides: PptxReadSlide[] = slideNodes.map((node, idx) => {
    const relId = node.attrs["r:id"] || node.attrs.id;
    const target = normalizePptxTarget(rels.get(relId) || `slides/slide${idx + 1}.xml`);
    const xmlText = zipGetText(files, target);
    if (!xmlText) throw new Error(`pptx.read: missing slide part "${target}"`);
    const parsed = parseSlide(xmlText);
    const texts = parsed.shapes.map((s) => s.text).filter((t) => t !== "");
    const slideRels = parseRelsFull(files, relsPathFor(target));
    const images: PptxReadImage[] = [];
    let notes: string | undefined;
    for (const rel of slideRels.values()) {
      if (rel.type.endsWith("/image")) {
        const imageTarget = resolvePartPath(target, rel.target);
        const image: PptxReadImage = {
          name: imageTarget.slice(imageTarget.lastIndexOf("/") + 1),
          target: imageTarget,
        };
        if (options.includeImages !== false) {
          const data = files.get(imageTarget);
          if (data) image.data = data;
        }
        images.push(image);
      } else if (rel.type.endsWith("/notesSlide")) {
        notes = notesTextFromPart(files, resolvePartPath(target, rel.target));
      }
    }
    const slide: PptxReadSlide = { texts, shapes: parsed.shapes, tables: parsed.tables, images };
    if (notes !== undefined) slide.notes = notes;
    return slide;
  });
  return { slides, slideSize, slideCount: slides.length };
}

/** Extract plain text from a PPTX file. */
export async function pptxToText(input: BytesInput | Blob): Promise<string> {
  const pres = await readPptx(input);
  const sections: string[] = [];
  pres.slides.forEach((slide, idx) => {
    const lines: string[] = [`--- Slide ${idx + 1} ---`];
    lines.push(...slide.texts);
    for (const table of slide.tables) {
      for (const row of table) lines.push(row.join(" | "));
    }
    sections.push(lines.join("\n"));
  });
  return sections.join("\n\n");
}

export const pptx = {
  write: writePptx,
  read: readPptx,
  toText: pptxToText,
};

export default pptx;

