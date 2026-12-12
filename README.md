# officelite

**One lightweight, zero-dependency package for office files — read, write, convert, compress.**

Replaces the usual pile of libraries in one install:

| You needed… | officelite equivalent |
|---|---|
| `xlsx` (SheetJS) | `xlsx.read / xlsx.write`, plus ODS + Excel-XML |
| `exceljs` | styled workbooks: fonts, fills, borders, number formats, freeze panes, filters, merges |
| `papaparse` | `csv.parse / csv.stringify` with delimiter auto-detect + dynamic typing |
| `mammoth` | `docx.toHtml / toMarkdown / toText` with a customisable `styleMap` |
| `pptxgenjs` | `pptx.write` slides, shapes, tables, images (inches, like pptxgenjs) |
| `jszip` + manual XML | `zip.read / zip.write`, `xml.parse / xml.stringify` built in |
| `file-saver` | `download()` in browsers, `save()` on disk in Node |
| ad-hoc gzip/png helpers | `compressData`, `png.encode/decode`, `image.convert` |

- **Zero runtime dependencies.** TypeScript and Node types are dev-only.
- **Node, browsers, Deno, Bun.** No Node built-ins in the core paths.
- **Typed.** Full `.d.ts` generated from strict TypeScript sources.
- **Tree-shakeable.** Every format is its own ES module (`@officelite/officelite/dist/csv.js` is ≈ 18 KB); the root entry is side-effect free.
- **Customisable everywhere:** per-call options, global `configure()`, named-style overrides, cell hooks, raw ZIP-part overrides, format plugins.

## Screenshots

Captured from the files generated in `examples/output/` by
[`examples/node-demo.mjs`](examples/node-demo.mjs). Recapture any time with
`npm run example` followed by `node scripts/make-screenshots.mjs`.

![Spreadsheet written by officelite: people.xlsx, Team sheet](docs/screenshots/people-xlsx.png)
*`people.xlsx` — written with `xlsx.write` (header row, column widths, freeze pane, auto-filter), read back for display.*

![Document written by officelite, rendered to HTML: report.docx](docs/screenshots/report-docx.png)
*`report.docx` — the same data converted with `convert`, shown via `docx.toHtml`.*

![Presentation written by officelite: first slide of deck.pptx](docs/screenshots/deck-pptx.png)
*`deck.pptx` — title slide written with `pptx.write`, rendered from the slide's shapes.*

![PDF written by officelite: notes.pdf page](docs/screenshots/notes-pdf.png)
*`notes.pdf` — page written with `pdf.write`; text extracted with `pdf.toText`.*

## Install

```bash
npm install @officelite/officelite
```

Requires Node ≥ 18 or any evergreen browser; CI covers Node 18, 20, 22, and 24.

## Quick start

```js
import { parse, stringify, convert, xlsx, csv, docx } from "@officelite/officelite";

// Auto-detecting unified API
const workbook = await parse(arrayBuffer);                    // xlsx | docx | pptx | pdf | csv | …
const csvText  = await convert(xlsxBytes, { to: "csv", sheet: 0 });
const markdown = await convert(docxBytes, { to: "md" });

// Format-specific APIs
const buf  = xlsx.write([{ Name: "Ada", Score: 98 }]);
const wb   = await xlsx.read(buf, { asObjects: true });
```

### XLSX / ODS / Excel-XML (spreadsheets)

```js
import { xlsx, ods } from "@officelite/officelite";

const buf = xlsx.write(
  { sheets: [
      { name: "Team", rows: [
          ["Name", "Score"],
          ["Ada", { v: 98, s: "currency" }],
          ["Total", { v: 98, f: "SUM(B2:B2)" }],
        ],
        freeze: "A2", autoFilter: true, columnWidths: [20, 12],
        merges: ["A1:B1"] },
  ]},
  { creator: "Reports Ltd", styles: { /* override named styles */ } }
);

const wb = await xlsx.read(buf, { sheet: "Team", formulas: true, asObjects: true });
wb.sheets[0].rows;      // arrays of values (Dates become JS Dates)
wb.sheets[0].data;      // objects when asObjects:true
wb.sheets[0].merges; wb.sheets[0].freeze;
// ODS: same workbook model
const odsBuf = ods.write([{ a: 1 }]);
```

Write accepts array-of-arrays, array-of-objects (header row added), a single
sheet `{ name, rows }`, or `{ sheets: [...] }`. Cells may be plain values or
`{ v, f, s, t }` objects (value, formula, style, type). Built-in named styles:
`header`, `title`, `bold`, `italic`, `currency`, `percent`, `integer`,
`number`, `date`, `datetime`, `center`, `wrap`, `text` — override any of them
via `options.styles`, or pass per-cell style objects, `cellStyle(row, col,
value, sheet)` callbacks, and `hooks.transformCell`.

### CSV / TSV

```js
import { csv } from "@officelite/officelite";
csv.parse("a;b\n1;2\n");                                  // delimiter auto-detected
csv.parse(text, { header: true, dynamicTyping: true });   // objects + numbers/booleans
csv.stringify([{ a: 1, b: 2 }]);                          // "a,b\r\n1,2"
csv.stringify(rows, { delimiter: "\t", sanitizeFormulas: true });
```

### DOCX (Word)

```js
import { docx } from "@officelite/officelite";
const buf = docx.write([
  { heading: 1, text: "Quarterly Report" },
  "Revenue grew 12%.",
  { list: ["one", "two"], ordered: true },
  { table: { rows: [["Item", "Qty"], ["Widgets", 42]], header: true } },
  { pageBreak: true },
]);
await docx.read(buf);        // { blocks, text } — blocks can be re-written
await docx.toHtml(buf, { styleMap: { Heading1: "h2" }, fullPage: true });
await docx.toMarkdown(buf);
await docx.toText(buf);
```

### PPTX (PowerPoint)

```js
import { pptx } from "@officelite/officelite";
const buf = pptx.write(
  [
    { title: "Launch", subtitle: "Q4", bullets: ["Fast", "Tiny"] },
    { shapes: [
        { type: "roundRect", x: 1, y: 1, w: 4, h: 2, text: "Box", fill: "4472C4" },
        { type: "image", x: 5, y: 1, w: 2, h: 2, data: pngBytes },
      ],
      table: { rows: [["A", "B"], ["1", "2"]] } },
  ],
  { layout: "16x9" } // also 16x10 | 4x3 | wide
);
const pres = await pptx.read(buf); // slides[].texts / shapes / tables
```

Coordinates are inches; shapes: rect, roundRect, ellipse, diamond, triangle,
arrows, stars, and more.

### PDF

```js
import { pdf } from "@officelite/officelite";
const buf = pdf.write(["Hello", "World"], { title: "Notes", compress: true });
const { text, pages } = await pdf.read(buf); // best-effort text extraction
```

### XML, JSON, images, compression

```js
import { xml, image, png, compressData, decompressData } from "@officelite/officelite";

xml.stringify([{ name: "Ada" }], { rootTag: "people", rowTag: "person" });
await convert(xmlText, { from: "xml", to: "json" });

const pngBytes = png.encode({ width: 2, height: 2, data: rgbaPixels });
const decoded  = png.decode(pngBytes);            // also: gif.decode (pure JS)
const asSvg    = await image.convert(pngBytes, { to: "svg" });
const smaller  = await image.compress(jpegBlob, { maxWidth: 800, quality: 0.8 }); // browser

const gz  = await compressData(text, { format: "gzip" });
const raw = await decompressData(gz, { format: "gzip" });
```

### Unified conversion

```js
await convert(input, { from: "docx", to: "pdf" });        // common pairs all work
await convert(csvText, { to: "xlsx" });                    // from auto-detected
await convert(xlsxBuf, { to: "json", asObjects: true });
await convert(docxBuf, { to: "md" });
```

Supported conversion paths include csv/tsv/json/xml ↔ xlsx/ods, docx →
html/md/txt/pdf/xlsx, pptx → text/json/xlsx/docx, pdf → text/lines, and
image → png/svg/jpg (pure JS in Node and browsers; SVG rasterisation needs a browser canvas).

## Customisation & overrides

Four levels, from gentle to total:

1. **Per-call options** — styles, column widths, freeze panes, filters,
   merges, page setup, `cellStyle` callbacks, `hooks.transformCell`.
2. **Global defaults** — `configure({ xlsx: { creator: "Me" }, csv: { delimiter: ";" } })`.
3. **Raw part overrides** — any writer accepts `parts` (name → content, or
   `null` to delete) and `onBeforeWrite(parts)` to rewrite ZIP parts before
   packing. This is the escape hatch for templates and exotic OOXML.
4. **Format plugins** — register or replace formats entirely:

```js
import { registerFormat, unregisterFormat, listFormats } from "@officelite/officelite";
registerFormat("upper", {
  parse: async (input) => String(input).toUpperCase(),
  stringify: (data) => String(data).toUpperCase(),
  extensions: ["upper"],
});
```

## CLI

```bash
npx --package=@officelite/officelite officelite convert data.csv data.xlsx
npx --package=@officelite/officelite officelite convert report.docx report.md
npx --package=@officelite/officelite officelite convert sheet.xlsx data.csv --sheet 0
npx --package=@officelite/officelite officelite info deck.pptx
```

Flags accept both `--sheet 1` and `--sheet=1` forms (sheet index or name).
`info` prints an `error` field and exits non-zero for unreadable files.

## Browser usage

Serve the package and import the ESM build, or bundle normally:

```html
<script type="module">
  import { xlsx, download } from "@officelite/officelite/dist/index.js";
  download("people.xlsx", xlsx.write([{ Name: "Ada" }]));
</script>
```

`download()` / `save()` pick the right behaviour per environment; file
inputs (`Blob`) are accepted by every reader. See
[`examples/browser.html`](examples/browser.html) and
[`examples/node-demo.mjs`](examples/node-demo.mjs).

### CommonJS

Node and bundlers that resolve `require` get the CommonJS build in
`dist/cjs/` automatically through the package exports; types follow the
same split (`dist/cjs/index.d.ts`).

```js
const { xlsx, csv } = require("@officelite/officelite");
const buf = xlsx.write([{ Name: "Ada" }]);
// Deep CJS modules are available too: require("@officelite/officelite/dist/cjs/csv.js")
```

### Script-tag bundles (no modules)

Single-file bundles carry the full API for classic `<script>` tags and AMD
loaders. The IIFE bundle defines the global `officelite`; the UMD bundle
(`dist/officelite.umd.cjs`) also works through CommonJS. Both include
source maps. In the IIFE bundle the Node-only `saveFile` and
`readFileBytes` helpers throw a descriptive error (use `download` in
browsers); the UMD bundle keeps the real Node `fs` behaviour under Node.

```html
<script src="../dist/officelite.iife.js"></script>
<script>
  officelite.download("people.xlsx", officelite.xlsx.write([{ Name: "Ada" }]));
</script>
```

See [`examples/browser-iife.html`](examples/browser-iife.html).

## Formats & versions

| Format | Read | Write | Notes |
|---|---|---|---|
| XLSX (.xlsx/.xlsm) | ✓ | ✓ | styles, formulas, dates, merges, freeze, filters, comments + images + data-validations + hyperlinks + conditional formatting (read/write), charts (read) |
| ODS (.ods) | ✓ | ✓ | LibreOffice/OpenOffice/Excel; merges + freeze panes (read/write) |
| Excel XML (.xml, 2003) | ✓ | ✓ | SpreadsheetML; merges + freeze panes (read/write) |
| CSV / TSV | ✓ | ✓ | auto-delimiter, BOM, dynamic typing, duplicate headers renamed, generator/iterable rows, streaming parse of chunked input |
| DOCX | ✓ | ✓ | headings, lists, tables, styles, page setup, headers/footers + footnotes/endnotes + hyperlinks + images (read/write) |
| PPTX | ✓ | ✓ | layouts, shapes (geometry/fill/line/rotation read back), tables, images, speaker notes + media (read/write) |
| PDF | ✓ (text) | ✓ (text) | 1.4 writer; reader handles FlateDecode streams, compressed object streams (ObjStm), hex strings, ToUnicode CMaps, image/annotation/form-field listing |
| XML / JSON | ✓ | ✓ | generic + row/object mapping |
| PNG | ✓ | ✓ | gray/RGB/palette/RGBA, 1–16-bit, incl. Adam7 interlaced |
| GIF | ✓ (1st frame) | — | pure-JS LZW decode in Node |
| SVG | ✓ (info/text) | ✓ | shapes + tables; rasterising SVG needs a browser |
| JPEG | ✓ | ✓ | pure-JS decode (sequential + progressive) and baseline encode in Node and browsers |
| BMP | ✓ | — (decode only) | pure-JS uncompressed decode (1/4/8/24/32 bpp) |
| WebP | sniff + browser decode | browser | see limitations |
| ZIP / gzip / DEFLATE / zlib | ✓ | ✓ | stored or deflated entries, ZIP64 read |

**Legacy binary formats** (.doc/.xls/.ppt, Office 97–2003) are detected and
reported with a clear error naming the conversion path (Word/Excel/
PowerPoint/LibreOffice → DOCX/XLSX/PPTX), rather than failing obscurely.
Their OLE/BIFF internals are out of scope for a lightweight package;
everything since Office 2007 (and the text/XML formats above) is covered.

**Other limitations (honest list):**

- XLSX: charts are read (summaries) but not written; no pivots. Macros
  (.xlsm) read but VBA parts are not preserved on write.
- Embedded OLE objects are not surfaced by any reader.
- PDF writer uses the standard-14 Helvetica family (Latin-1); common
  punctuation outside Latin-1 is transliterated, anything else is rejected
  with an error rather than silently corrupted. The reader decodes CID
  text through ToUnicode CMaps when present and is otherwise best-effort
  for subset-encoded documents. Encrypted PDFs are rejected with a clear
  error.
- JPEG decode (sequential and progressive Huffman) and baseline JPEG
  encode are pure JS everywhere. Arithmetic-coded JPEGs decode only via
  browser Canvas. SVG rasterisation also requires browser Canvas.

## Security

Zero runtime dependencies (`npm audit` clean), CRC-verified ZIP reading,
and zip-bomb limits with safe defaults: `zipRead` caps total uncompressed
size at 512 MB and 100,000 entries, and `inflate`/`gunzip` cap output at
512 MB (pass `Infinity` to disable; `maxBytes`, `maxUncompressedBytes`,
and `maxEntries` override). Format readers only decompress parts they
surface — XLSX skips macros/embeddings, DOCX reads `word/media/` for
images but skips embedded OLE objects, ODS skips embedded media.
No XXE (the XML parser never expands custom entities or fetches
externals), prototype-pollution-safe header handling, and optional CSV
formula-injection sanitising (`sanitizeFormulas`). See
[SECURITY.md](SECURITY.md). ZIP entry names are never used as filesystem
paths, and `zip.write` rejects duplicate entry names.

## Size & performance

Unminified ESM in `dist/*.js` totals ≈ 468 KB across all formats, with a
≈ 421 KB CommonJS twin in `dist/cjs/`; import only what you need
(`@officelite/officelite/dist/csv.js` ≈ 18 KB, `dist/zip.js` ≈ 32 KB). The single-file
browser bundles are ≈ 402 KB (IIFE) and ≈ 380 KB (UMD) unminified, and the
packed tarball (dist + bin + README) is ≈ 606 KB. Size budgets for each
artefact are enforced by `scripts/check-size.mjs` during every build, so
growth is always a deliberate change. DEFLATE compression is a
hash-chain LZ77 + fixed-Huffman encoder and inflate uses canonical
Huffman decoding over a buffered bit reader (both pure JS, tuned for
speed: ≈ 50 ms to deflate and ≈ 15 ms to inflate 2 MB in local
micro-benchmarks; a 50,000-row XLSX writes in under a second locally). PNG encoding
picks the best filter per row with early-exit scoring. Readers validate
CRCs and honour default size caps so hostile files fail fast instead of
exhausting memory, and format sniffing lists ZIP entries without
decompressing them.

## Development

```bash
npm install
npm run build   # tsc → dist/ (+ .d.ts)
npm test        # build + node:test (zip, formats, API, security suites)
npm run example # writes demo files to examples/output/
npm run check:size    # enforce dist and tarball size budgets
npm run check:package # publint + arethetypeswrong checks (needs a build)
```

GitHub Actions (`.github/workflows/ci.yml`) runs the full suite on Node
18/20/22/24 and the package-shape checks on Node 22. The types checker
verifies the root entry for every resolver; it excludes the UMD bundle
subpath, whose dynamically assigned CommonJS exports are covered by the
runtime packaging tests instead (see the workflow for details).

Node ≥ 18 for development (the published package runs anywhere modern).

## API reference

See [docs/API.md](docs/API.md).

## License

MIT — see [LICENSE](LICENSE).
