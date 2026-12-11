# officelite API reference

All functions are exported from the package root. Binary formats return and
accept `Uint8Array` (also `ArrayBuffer`/views/`Blob` inputs). Text formats
use strings. Readers are async (they accept `Blob`); writers are sync except
where noted (image JPEG/SVG conversions). Everything is also reachable via
the namespaces: `xlsx`, `csv`, `docx`, `pptx`, `pdf`, `ods`, `excelXml`,
`png`, `gif`, `svg`, `xml`, `image`, `zip`, `compress`.

## Package entry points

- **ESM:** `import { xlsx } from "@officelite/officelite"` resolves to `dist/index.js`
  with types in `dist/index.d.ts`; deep imports such as
  `@officelite/officelite/dist/csv.js` resolve to the matching file in `dist/`.
  ESM files carry source maps (`dist/*.js.map`).
- **CommonJS:** `require("@officelite/officelite")` resolves to `dist/cjs/index.js`
  with types in `dist/cjs/index.d.ts`; deep modules live in
  `dist/cjs/*.js`. The CJS twin has no source maps of its own — the ESM
  maps cover the same code.
- **Browser IIFE:** `dist/officelite.iife.js` defines the global
  `officelite` for classic script tags (full API, source map included).
  The Node-only `saveFile` and `readFileBytes` helpers throw a descriptive
  error there; use `download` in browsers.
- **UMD:** `dist/officelite.umd.cjs` works through CommonJS, AMD, or as a
  browser global, with the real Node `fs` helpers intact under Node.

## Unified API

### `parse(input, options?) → Promise<model>`
`options.format` forces a format; otherwise the format is sniffed
(magic bytes / content). `{ meta: true }` returns `{ format, data }`.
Options are forwarded to the format reader (e.g. `{ asObjects: true }`
for XLSX, `{ header: true }` for CSV).

### `stringify(data, options) → Promise<Uint8Array|string>`
`options.format` is required (`"xlsx"`, `"csv"`, `"docx"`, `"pptx"`,
`"pdf"`, `"ods"`, `"excel-xml"`, `"xml"`, `"json"`, `"png"`, `"jpg"`,
`"svg"`, `"gzip"`, `"deflate"`, `"zlib"`, `"zip"`, `"html"`, `"md"`,
`"txt"`). `html`/`md`/`txt` serialise a DOCX model/bytes.

### `convert(input, options) → Promise<Uint8Array|string>`
`options.to` required; `options.from` optional (auto-detected).
Common paths: csv/tsv/json/xml ↔ xlsx/ods/excel-xml, docx → md/html/txt/pdf/xlsx,
pptx → json/txt/xlsx/docx, pdf → txt/lines, image ↔ png/svg/jpg.
Relevant options (`sheet`, `asObjects`, `header`, `mode`, `title`, …) are
forwarded. Unsupported pairs throw a descriptive error.

### `detectFormat(input) → Promise<string>`
Sniffs PDF, gzip, OLE legacy-office, ZIP-based Office formats
(xlsx/docx/pptx/ods/zip), PNG/JPEG/GIF/WebP/BMP/SVG, Excel-XML, JSON, XML, CSV.

### `configure(defaults) / getConfig()`
Global defaults merged under per-call options, e.g.
`configure({ xlsx: { creator: "Me" }, csv: { delimiter: ";" } })`.

### `registerFormat(name, handler) / unregisterFormat(name) / listFormats() / getFormat(name)`
`handler = { parse(input, options), stringify(data, options), extensions?, sniff? }`.
Registering an existing name overrides it (used by the test suite).

### `save(filename, data, options?)`, `download(filename, data, mime?)`, `readFile(path, options?)`
Browser download vs Node `fs` write/read, chosen automatically.
`readFile` parses using the file extension (or sniffing).

### `compressData(data, { format, name? })` / `decompressData(data, { format, maxBytes? })`
`format`: `"gzip"` (default) | `"deflate"` | `"zlib"` | `"zip"`.

## XLSX — `xlsx.write(data, options?) → Uint8Array`, `xlsx.read(input, options?) → Promise<Workbook>`

`data`: array-of-arrays | array-of-objects | `{ name, rows }` |
`{ sheets: [...] }`. Cells: plain values or `{ v, f, s, t }`.

Write options: `sheetName`, `header` (default true for objects),
`headerStyle` (default `"header"`, `false` disables), `styles`
(named-style overrides), `cellStyle(row, col, value, sheet)`,
`columnWidths` (array or `{A: 20}`), `freeze` (`"B2"`, `{row,col}`, count),
`autoFilter` (bool/range), `merges` (ranges), `rowHeights`, `hiddenRows`,
`tabColor`, `dateFormat` (default `yyyy-mm-dd`), `creator`, `title`,
`pageMargins`, `pageSetup`, `compression` (`"deflate"` default | `"store"`),
`parts`, `onBeforeWrite(parts)`, `hooks.transformCell(ctx)`, `modified`.

Per-sheet `comments: [{ ref, author?, text }]`,
`images: [{ data, anchor? | col?/row?, width?, height?, name? }]`
(PNG/JPEG/GIF/BMP bytes; size sniffed from the header when width/height
are omitted), and
`dataValidations: [{ type?, operator?, sqref? | ref? | cells?, formula1?,
formula2?, allowBlank?, showDropDown?, errorTitle?, error?, promptTitle?,
prompt? }]` are written natively. Read sheets include `dataValidations`
with expanded `cells` (omitted past 10,000 cells); `showDropDown` uses UI
meaning (Excel stores the inverse). The same fields on write options
apply to the first sheet. Rows may be a sync generator
or any sync iterable; `xlsx.writeAsync(data, options)` additionally
accepts async-iterable rows (e.g. database cursors). The workbook is
still returned as one `Uint8Array`.

Built-in named styles: `header`, `title`, `bold`, `italic`, `underline`,
`center`, `wrap`, `currency`, `currency0`, `percent`, `percent0`,
`integer`, `number`, `number2`, `scientific`, `date`, `datetime`, `time`,
`text`. Style objects: `{ font: {name,size,bold,italic,underline,strike,color},
fill: {fg,bg,pattern} | "#rrggbb", alignment: {horizontal,vertical,wrapText,indent},
border: "thin" | {top,right,bottom,left}, numFmt }`.

Read options: `sheet` (index/name/list, default all), `asObjects`
(+ `headerRow`), `formulas` (return `{v,f}`), `dates` (default true),
`keepEmptyCells`, `includeComments`/`includeImages`/`includeCharts`/
`includeHyperlinks` (default true; `includeImages: false` lists images
without bytes). Result: `{ sheetNames, sheets: [{ name, rows, data?,
merges, freeze, dimension, columns, comments, images, charts,
hyperlinks }], charts: [...all charts], props: { title?, creator? } }`.
`comments`: `{ ref, author?, text }`. `images`: `{ name, target, data?,
col?, row? }` (raw bytes, 1-based anchor cell when known). `charts`:
`{ target, type, title?, series: [{ name?, values?, categories? }] }`
with cell-range references. `hyperlinks`: `{ ref, target?, location?,
display? }`.
Helpers: `xlsx.toObjects(input, options)`, `xlsx.rowsToObjects(rows, headerIndex)`.

## ODS / Excel-XML — `ods.write/read`, `excelXml.write/read`

Same workbook model and write inputs as XLSX. ODS sensibly writes the
`mimetype` entry first and stored, per the ODF spec. Excel-XML writes
SpreadsheetML (`<?mso-application …?>`). Both readers accept the XLSX read
options (`sheet`, `asObjects`, `formulas`, `dates`).

## CSV — `csv.parse(text, options?)`, `csv.stringify(rows, options?)`

Parse options: `delimiter` (`"auto"` default: , ; tab |), `header`,
`dynamicTyping`, `skipEmptyLines`, `quoteChar`.
Stringify options: `delimiter`, `fields`, `header`, `quoteAll`, `quoteChar`,
`eol` (default `"\r\n"`), `escapeQuotes`, `sanitizeFormulas`. Rows may be
any sync iterable (generator); iterable object rows take header fields
from the first row only.
`csv.parseObjects(text, options)` = parse with headers.

## DOCX — `docx.write(input, options?)`, `docx.read(input, options?)`

Write input: string | block array | `{ blocks }`. Blocks:
`"text"`, `{ heading: 1|"Title", text|runs }`, `{ text|p, runs, style?, align? }`,
`{ list: [...], ordered? }`, `{ table: { rows, header?, widths?, headerFill? } }`,
`{ pageBreak: true }`, `{ spacer: n }`. Runs: strings or
`{ text, bold/b, italic/i, underline/u, strike, color, size (pt), font }`.
Options: `title`, `creator`, `pageSize` (`"Letter"|"A4"|{width,height}` inches),
`margins` (inches), `styles` (per-style overrides keyed by style id),
`headers`/`footers` (string = one part, newline-split; string array = one
part per entry; block array or `{blocks}` = one formatted part; array of
`{blocks}` = multiple parts), `footnotes`/`endnotes`
(`[{ id?, text? | blocks? }]`; ids auto-assigned from 2, separators
emitted; reference from a run with `{ text: "", footnote: id }`),
`compression`, `parts`, `onBeforeWrite`, `modified`.

Read returns `{ blocks, text, headers, footers, footnotes, endnotes }`
(paragraphs with runs + style + list flags, tables as string grids) —
feeds straight back into `write`. `headers`/`footers` are part texts in
part order; `footnotes`/`endnotes` are `{ id, text }` (separator notes
skipped). Body `text` remains body-only.

Conversions (all accept bytes/Blob/read-model):
`docx.toText(input)` · `docx.toHtml(input, { styleMap?, fullPage?, title?, tableHeader? })` ·
`docx.toMarkdown(input)`.

## PPTX — `pptx.write(input, options?)`, `pptx.read(input) → Promise<{ slides, slideSize, slideCount }>`

Write input: slide array | `{ slides }` | single slide.
Slide: `{ title, subtitle, text, bullets, shapes, table, background, layout, notes? }`
(`notes` is speaker-notes text, newline-split into paragraphs).
Bullets: string | `{ text|runs, level?, ordered? }`.
Shapes (inches): `{ type, x, y, w, h, text|runs, fill, color, line, lineWidth,
fontSize, bold, italic, align, valign }`; image shapes:
`{ type: "image", data: pngOrJpegBytes, format? }`.
Options: `layout` (`"16x9"` default | `"16x10" | "4x3" | "wide" | {cx,cy}` EMU),
`width`/`height` (inches), `title`, `author`/`creator`, `compression`,
`parts`, `onBeforeWrite`, `modified`.
Read slides expose `texts[]`, `shapes[]` (name/text/x/y/w/h in inches),
`tables[][][]`, `images[]` (`{ name, target, data? }`; `includeImages:
false` omits bytes), and `notes?` (speaker-notes text when a notes part
exists). `pptx.toText(input)` renders a text dump.

## PDF — `pdf.write(input, options?)`, `pdf.read(input, options?)`

Write input: string | string[] | `{ pages: [...] }` | line objects
`{ text, x?, y?, fontSize?, bold?, italic?, color? }`.
Options: `fontSize` (12), `lineHeight` (1.35), `margin` (40pt), `pageSize`
(`"Letter"|"A4"|{width,height}` pt), `wrap` (default true), `compress`,
`title`, `author`, `creator`.
Read returns `{ text, pages, images, annotations }`; `options.maxBytes`
caps inflated streams. Text decoding covers literal and hex strings,
`TJ` arrays (including hex items), UTF-16BE hex strings, and CID text
through per-font ToUnicode CMaps (`bfchar`/`bfrange`, selected by `Tf`;
a single CMap in the file is used as fallback). `images`
lists image XObjects (`{ object, width?, height?, colorSpace?,
bitsPerComponent?, filter? }`); `annotations` lists annotation objects
(`{ object, type, contents?, title? }`).
`pdf.toText(input)` returns text only.

## XML — `xml.parse(text) → XmlNode`, `xml.stringify(data, options?)`

`XmlNode = { tag, local, attrs, children, text }` (attrs keyed by both
qualified and local names). Helpers: `xml.escape`, `xml.escapeAttr`,
`xml.fromData(data, {rootTag, rowTag})` (rows/objects → XML),
`xml.toObject(node)` (node → plain object). Low level in `zip` namespace
exports: `parseXml`, `textContent`, `elem`, `raw` building blocks are
available from `@officelite/officelite/dist/xml.js`.

## Images — `png.decode/encode`, `gif.decode`, `svg.parse/write/table`, `image.*`

- `png.decode(bytes) → { width, height, data: RGBA, bitDepth, colorType }`
  (gray/RGB/palette/gray+alpha/RGBA at 1–16 bit, incl. Adam7 interlaced).
- `png.encode({width,height,data}) → Uint8Array` with `{ filter: "auto"|0..4 }`.
- `gif.decode(bytes) → { width, height, data }` — first frame, pure JS LZW.
- `svg.write({width,height,shapes,title?,background?}) → string`;
  shapes: rect/circle/ellipse/line/path/polyline/polygon/text.
- `svg.table(rows, options?) → string` — header row shaded.
- `svg.parse(input) → { width?, height?, viewBox?, title?, texts[], shapes }`.
- `image.info(bytes) → { format, mime, width?, height? }` (PNG/JPEG/GIF/BMP/SVG sniffing).
- `image.decode(input) → Promise<{width,height,data,format}>` (PNG/GIF in
  Node; JPEG/WebP/BMP/SVG via browser canvas).
- `image.encode(img, {format, quality?})`, `image.convert(input, {to, quality, maxWidth, maxHeight})`,
  `image.compress(input, opts)` (decode → downscale → re-encode),
  `image.resize(img, maxW?, maxH?)`, `image.sniff(bytes)`.

## ZIP & compression — `zip.*`, `compress.*`

`zip.read(bytes, {maxUncompressedBytes?, maxEntries?}) → { files: Map, names }` ·
`zip.write(parts, {compression?, modified?})` ·
`zip.inflate(data, {maxBytes?})`, `zip.deflate(data)`, `zip.zlib(data)`,
`zip.gzip(data)`, `zip.gunzip(data, {maxBytes?})`, `zip.crc32`, `zip.adler32`.
Parts: `{ name, data, compression? }`. Readers support stored/deflated
entries and ZIP64; writers verify CRCs on read.

## Direct exports

`writeXlsx/readXlsx`, `parseCsv/stringifyCsv`, `writeDocx/readDocx`,
`writePptx/readPptx`, `writePdf/readPdf`, `decodePng/encodePng`, `parseXml`,
`textContent`, `zipRead/zipWrite`, `inflate/deflateCompress/zlibCompress/
gzipCompress/gunzipDecompress`, `downloadFile/saveFile/readFileBytes`,
plus types `XlsxWorkbook`, `XlsxWriteOptions`, `CsvParseOptions`,
`DocxDocument`, `PptxPresentation`, `PdfDocument`, `XmlNode`, `BytesInput`, …
