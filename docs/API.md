# officelite API reference

All functions are exported from the package root. Binary formats return and
accept `Uint8Array` (also `ArrayBuffer`/views/`Blob` inputs). Text formats
use strings. Readers are async (they accept `Blob`); writers are sync except
where noted (image JPEG/SVG conversions). Everything is also reachable via
the namespaces: `xlsx`, `csv`, `docx`, `pptx`, `pdf`, `ods`, `excelXml`,
`png`, `gif`, `jpeg`, `bmp`, `svg`, `xml`, `image`, `zip`, `compress`.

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
(magic bytes / content). Format names are case-insensitive and aliases
are normalised (`jpeg`→`jpg`, `txt`→`text`, `md`→`markdown`,
`htm`→`html`). Text inputs are decoded as UTF-8 or UTF-16 (BOM or
BOM-less heuristic). `{ meta: true }` returns `{ format, data }`.
Options are forwarded to the format reader (e.g. `{ asObjects: true }`
for XLSX, `{ header: true }` for CSV).

### `stringify(data, options) → Promise<Uint8Array|string>`
`options.format` is required (`"xlsx"`, `"csv"`, `"docx"`, `"pptx"`,
`"pdf"`, `"ods"`, `"excel-xml"`, `"xml"`, `"json"`, `"png"`, `"jpg"`,
`"svg"`, `"gzip"`, `"deflate"`, `"zlib"`, `"zip"`, `"html"`, `"md"`,
`"txt"`). `html`/`md`/`txt` accept a DOCX model/bytes, a plain string
(passthrough), row arrays (table/lines), or other models/bytes (source
format from `options.from` or sniffing).

### `convert(input, options) → Promise<Uint8Array|string>`
`options.to` required; `options.from` optional (auto-detected).
Common paths: csv/tsv/json/xml ↔ xlsx/ods/excel-xml, docx → md/html/txt/pdf/xlsx,
pptx → json/txt/xlsx/docx, pdf → txt/lines, image ↔ png/svg/jpg.
Relevant options (`sheet`, `asObjects`, `header`, `mode`, `title`, …) are
forwarded. `sheet` (index or name) selects from the full workbook model.
Unsupported pairs throw a descriptive error.

### `detectFormat(input) → Promise<string>`
Sniffs PDF, gzip, OLE legacy-office, ZIP-based Office formats
(xlsx/docx/pptx/ods/zip), PNG/JPEG/GIF/WebP/BMP/SVG, Excel-XML, JSON, XML, CSV.

### `configure(defaults) / getConfig()`
Global defaults merged under per-call options, e.g.
`configure({ xlsx: { creator: "Me" }, csv: { delimiter: ";" } })`.
Merging is deep per format bucket (later calls add to earlier settings),
and `getConfig()` returns a deep copy that cannot mutate the globals.

### `registerFormat(name, handler) / unregisterFormat(name) / resetFormats() / listFormats() / getFormat(name)`
`handler = { parse(input, options), stringify(data, options), extensions?, sniff? }`
(extensions are matched case-insensitively). Registering an existing name
overrides it (used by the test suite); `resetFormats()` restores all
built-in handlers.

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
prompt? }]`,
`hyperlinks: [{ ref, target? | location?, display? }]`, and
`conditionalFormatting: [{ ref, type, operator?, formula?, text?, rank?,
bottom?, percent?, priority?, stopIfTrue?, fill?, font? }]` are written
natively. Conditional-formatting write supports `cellIs`, `expression`,
`containsText`/`notContainsText`/`beginsWith`/`endsWith`, `top10`,
`duplicateValues`, `uniqueValues`, and `timePeriod` rules (with dxf
`fill`/`font`); `colorScale`/`dataBar`/`iconSet` rules are read as
summaries (`colors`, `cfvos`, `iconSet`) and rejected on write. Read sheets include `dataValidations`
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
(+ `headerRow`), `formulas` (return `{v,f,t?}` with the cached result type
for string/error/boolean results; shared formulas are expanded per cell
with relative references translated, so secondaries carry their own
formula text), `dates` (default true),
`keepEmptyCells`, `includeComments`/`includeImages`/`includeCharts`/
`includeHyperlinks` (default true; `includeImages: false` lists images
without bytes and skips decompressing media), `includeStyles` (default
false; when true, styled cells read back as `{ v, s }` with the resolved
style — `font`, `fill`, `numFmt`, `alignment`, `border` — so a
read-modify-write cycle keeps formatting; colors come back as ARGB hex.
`asObjects` unwraps `{v, s}` to the bare value), and ZIP safety limits
`maxUncompressedBytes`/`maxEntries` (defaults 512 MB / 100,000).
Result: `{ sheetNames, sheets: [{ name, rows, data?,
merges, freeze, dimension, columns, comments, images, charts,
hyperlinks, dataValidations, conditionalFormatting }], charts: [...all charts], props: { title?, creator? } }`.
`comments`: `{ ref, author?, text }`. `images`: `{ name, target, data?,
col?, row? }` (raw bytes, 1-based anchor cell when known). `charts`:
`{ target, type, title?, series: [{ name?, values?, categories? }] }`
with cell-range references. `hyperlinks`: `{ ref, target?, location?,
display? }`.
Helpers: `xlsx.toObjects(input, options)`, `xlsx.rowsToObjects(rows, headerIndex)`.

## ODS / Excel-XML — `ods.write/read`, `excelXml.write/read`

Same workbook model and write inputs as XLSX, including per-sheet
`merges` and `freeze` (`"B2"` or `{row, col}`) on write and
`merges` (range strings) + `freeze: { col, row, ref }` on read, so
merges/freeze survive xlsx ↔ ods/excel-xml conversions. ODS sensibly
writes the `mimetype` entry first and stored, per the ODF spec; its
freeze pane lives in `settings.xml` (a tolerant reader also accepts
LibreOffice's own split representation on read when present).
Excel-XML writes SpreadsheetML (`<?mso-application …?>`); cells covered
by a merge are emitted as empty `<Cell/>`. Both readers accept the XLSX
read options (`sheet`, `asObjects`, `formulas`, `dates`).

## CSV — `csv.parse(text, options?)`, `csv.stringify(rows, options?)`

Parse options: `delimiter` (`"auto"` default: , ; tab |), `header`,
`dynamicTyping` (leading-zero identifiers such as `0123` stay strings),
`skipEmptyLines`, `quoteChar`. Duplicate headers are renamed
(`a, a` → `a, a_2`) instead of overwriting values.
Stringify options: `delimiter`, `fields`, `header`, `quoteAll`, `quoteChar`,
`eol` (default `"\r\n"`), `escapeQuotes`, `sanitizeFormulas`. Dates
serialise as ISO strings and nested objects/arrays as JSON. Rows may be
any sync iterable (generator); iterable object rows take header fields
from the first row only.
`csv.parseObjects(text, options)` = parse with headers.
`csv.parseStream(source, options)` is an async generator yielding one
row at a time (objects with `header: true`) from a sync or async
iterable of string/Uint8Array chunks; `csv.parseAsync(source, options)`
drains it into an array. Streaming matches `parseCsv` for every
chunking — splits inside `""` escapes, CRLF pairs, and multi-byte UTF-8
sequences (byte chunks are decoded with a streaming TextDecoder) all
behave identically; with `delimiter: "auto"` detection buffers until
the first non-empty line is complete.

## DOCX — `docx.write(input, options?)`, `docx.read(input, options?)`

Write input: string | block array | `{ blocks }`. Blocks:
`"text"`, `{ heading: 1|"Title", text|runs }`, `{ text|p, runs, style?, align? }`,
`{ list: [...], ordered? }`, `{ table: { rows, header?, widths?, headerFill? } }`,
`{ pageBreak: true }`, `{ spacer: n }`,
`{ image: { data, width?, height?, alt? } }` (or `{ type: "image", data, … }`).
Runs: strings or
`{ text, bold/b, italic/i, underline/u, strike, color, size (pt), font,
hyperlink, footnote?, endnote?, image? }` (`hyperlink` is a URL or `#anchor`;
`image` is the same `{ data, width?, height?, alt? }` shape, rendered inline).
Image `data` is PNG/JPEG/GIF/BMP/WebP bytes; `width`/`height` are display
inches and default to native size at 96 dpi (size sniffed from the header).
Unrecognised image data throws instead of being dropped. Images can also
sit inside table-cell runs.
Options: `title`, `creator`, `pageSize` (`"Letter"|"A4"|{width,height}` inches),
`margins` (inches), `styles` (per-style overrides keyed by style id),
`headers`/`footers` (string = one part, newline-split; string array = one
part per entry; block array or `{blocks}` = one formatted part; array of
`{blocks}` = multiple parts), `footnotes`/`endnotes`
(`[{ id?, text? | blocks? }]`; ids auto-assigned from 2, separators
emitted; reference from a run with `{ text: "", footnote: id }`),
`compression`, `parts`, `onBeforeWrite`, `modified`.

Read returns `{ blocks, text, headers, footers, footnotes, endnotes }`
(paragraphs with runs + style + list flags, tables as string grids with
`header: true` when the first row repeats) — feeds straight back into
`write`. Read runs carry `hyperlink`, `footnote`, and `endnote` when the
source uses them, and `image: { data?, target?, width?, height?, alt? }`
for inline pictures (decoded bytes when the media part is present,
display size in inches, alt text from the drawing). `toHtml` renders
images as data-URI `<img>` and `toMarkdown` as `![alt](data:…)`; tables
read as plain-text `rows`, except that a table containing a cell image
also carries `cells` (run-cells mirroring `rows`) so the image survives
a read → write round-trip and renders in `toHtml`/`toMarkdown` tables.
Tables nested inside cells are flattened into the cell text
(tab/newline-joined) instead of being dropped. `headers`/`footers` are part texts
in part order; `footnotes`/`endnotes` are `{ id, text }` (separator
notes skipped). Body `text` remains body-only.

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
Read slides expose `texts[]`, `shapes[]` (name/text/x/y/w/h in inches,
plus `type` geometry preset, `fill`, `line`, `lineWidth` and `rotation`
in degrees when the source shape carries them — all of these round-trip
through `pptx.write`),
`tables[][][]`, `images[]` (`{ name, target, data? }`; `includeImages:
false` omits bytes), and `notes?` (speaker-notes text when a notes part
exists). `pptx.toText(input)` renders a text dump.

## PDF — `pdf.write(input, options?)`, `pdf.read(input, options?)`

Write input: string | string[] | `{ pages: [...] }` | line objects
`{ text, x?, y?, fontSize?, bold?, italic?, color? }`.
Options: `fontSize` (12), `lineHeight` (1.35), `margin` (40pt), `pageSize`
(`"Letter"|"A4"|{width,height}` pt), `wrap` (default true), `compress`,
`title`, `author`, `creator`. Text is Latin-1 (standard-14 fonts): common
punctuation (dashes, quotes, ellipsis, arrows) is transliterated to ASCII,
and any other non-Latin-1 character throws instead of being replaced
silently.
Read returns `{ text, pages, images, annotations, fields }` (`fields`
are AcroForm fields: `{ object, name (/T), type (/FT), value? (/V) }`
for string/number/name/boolean/array values); `options.maxBytes`
caps inflated streams. Objects stored in compressed object streams
(`/Type /ObjStm`, as produced by modern writers) are inflated and
scanned like plain objects, so pages, fonts (including their ToUnicode
CMaps) and annotations inside object streams are found. Encrypted PDFs
(a `/Encrypt` entry in the trailer or xref-stream dictionary) are
rejected with a clear error instead of returning scrambled text. Text
decoding covers literal and hex strings,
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
`xml.fromData(data, {rootTag, rowTag})` (rows/objects → XML; nested
objects recurse and arrays repeat the field element),
`xml.toObject(node)` (node → plain object; same-local-name elements from
different namespaces keep qualified keys, e.g. `a:item` vs `b:item`).
The five XML entities plus common HTML entities (`&nbsp;`, `&copy;`, …)
are decoded; unknown entities are left untouched and never expanded. Low level in `zip` namespace
exports: `parseXml`, `textContent`, `elem`, `raw` building blocks are
available from `@officelite/officelite/dist/xml.js`.

## Images — `png.decode/encode`, `gif.decode`, `jpeg.decode/encode`, `bmp.decode`, `svg.parse/write/table`, `image.*`

- `png.decode(bytes) → { width, height, data: RGBA, bitDepth, colorType }`
  (gray/RGB/palette/gray+alpha/RGBA at 1–16 bit, incl. Adam7 interlaced).
- `png.encode({width,height,data}) → Uint8Array` with `{ filter: "auto"|0..4 }`.
- `gif.decode(bytes) → { width, height, data }` — first frame, pure JS LZW.
- `jpeg.decode(bytes) → { width, height, data: RGBA }` — pure-JS Huffman
  JPEG, sequential and progressive (spectral selection + successive
  approximation): grayscale, YCbCr 4:4:4/4:2:2/4:2:0 (and other sampling
  ratios), CMYK/YCCK, restart markers. Verified against libjpeg/Pillow
  (exact at 4:4:4 sequential; ±few units at 4:2:0 from rounding order;
  progressive within 0.3 mean absolute difference).
  Arithmetic-coded files throw a clear error in Node; in browsers
  `image.decode` uses Canvas for JPEG when available.
- `jpeg.encode({width,height,data}, { quality?, subsampling? }) → Uint8Array`
  — baseline JPEG with standard Huffman tables, pure JS. `quality` is
  1–100 (values ≤1 treated as fractions ×100; default 85);
  `subsampling` is `"4:2:0"` (default) or `"4:4:4"`. Alpha is ignored.
- `bmp.decode(bytes) → { width, height, data: RGBA }` — uncompressed BMP
  (BI_RGB/BI_BITFIELDS, 1/4/8/24/32 bpp; 32bpp BI_RGB alpha byte treated
  as reserved/opaque, matching PIL/GDI). RLE throws in Node (Canvas
  fallback in browsers via `image.decode`).
  PNG/GIF/JPEG/BMP decoders reject declared dimensions over 100 megapixels.
- `svg.write({width,height,shapes,title?,background?}) → string`;
  shapes: rect/circle/ellipse/line/path/polyline/polygon/text.
- `svg.table(rows, options?) → string` — header row shaded.
- `svg.parse(input) → { width?, height?, viewBox?, title?, texts[], shapes }`.
- `image.info(bytes) → { format, mime, width?, height? }` (PNG/JPEG/GIF/BMP/SVG sniffing).
- `image.decode(input) → Promise<{width,height,data,format}>` (PNG/GIF/
  JPEG/BMP pure JS in Node; WebP/SVG via browser canvas when available,
  which also covers arithmetic-coded JPEG and RLE BMP fallbacks).
- `image.encode(img, {format, quality?})`, `image.convert(input, {to, quality, maxWidth, maxHeight})`,
  `image.compress(input, opts)` (decode → downscale → re-encode),
  `image.resize(img, maxW?, maxH?)`, `image.sniff(bytes)`.

## ZIP & compression — `zip.*`, `compress.*`

`zip.read(bytes, {maxUncompressedBytes?, maxEntries?}) → { files: Map, names }`
(defaults: 512 MB total uncompressed, 100,000 entries; pass `Infinity`
to disable) ·
`zip.readFiltered(bytes, {..., accept?})` (decompress only entries whose
names pass `accept`) ·
`zip.listNames(bytes)` (names only, no decompression — used by format
sniffing) ·
`zip.readEntryText(bytes, name)` (decoded text of one entry) ·
`zip.write(parts, {compression?, modified?})` (duplicate entry names are
rejected) ·
`zip.inflate(data, {maxBytes?})` (default cap 512 MB), `zip.deflate(data)`,
`zip.zlib(data)`, `zip.gzip(data)`, `zip.gunzip(data, {maxBytes?})`,
`zip.crc32`, `zip.adler32`.
Parts: `{ name, data, compression? }`. Readers support stored/deflated
entries and ZIP64; writers verify CRCs on read.

## Direct exports

`writeXlsx/readXlsx`, `parseCsv/parseCsvStream/parseCsvAsync/stringifyCsv`, `writeDocx/readDocx`,
`writePptx/readPptx`, `writePdf/readPdf`, `decodePng/encodePng/decodeJpeg/encodeJpeg/decodeBmp`, `parseXml`,
`textContent`, `zipRead/zipReadFiltered/zipListNames/zipReadEntryText/zipWrite`,
`inflate/deflateCompress/zlibCompress/gzipCompress/gunzipDecompress`,
`configure/getConfig`, `registerFormat/unregisterFormat/resetFormats/listFormats/getFormat`,
`downloadFile/saveFile/readFileBytes`,
plus types `XlsxWorkbook`, `XlsxWriteOptions`, `XlsxConditionalFormatting`, `CsvParseOptions`,
`DocxDocument`, `PptxPresentation`, `PdfDocument`, `XmlNode`, `BytesInput`, …
