/**
 * Node demo: creates one file per format in examples/output/,
 * then reads them back and prints summaries.
 * Run: npm run example   (builds first)
 */
import { mkdir, writeFile } from "node:fs/promises";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import * as ol from "../dist/index.js";

const outDir = join(dirname(fileURLToPath(import.meta.url)), "output");
await mkdir(outDir, { recursive: true });

const people = [
  { Name: "Ada Lovelace", Role: "Engineer", Score: 98 },
  { Name: "Alan Turing", Role: "Mathematician", Score: 95 },
  { Name: "Grace Hopper", Role: "Admiral", Score: 99 },
];

// XLSX with styled header, widths, freeze pane and filter
const xlsxBuf = ol.xlsx.write(people, {
  sheetName: "Team",
  columnWidths: [22, 18, 10],
  freeze: "A2",
  autoFilter: true,
});
await writeFile(join(outDir, "people.xlsx"), xlsxBuf);

// ODS (LibreOffice/OpenDocument) version of the same workbook
await writeFile(join(outDir, "people.ods"), ol.ods.write(people));

// CSV + JSON versions of the same data
await writeFile(join(outDir, "people.csv"), ol.csv.stringify(people));
await writeFile(join(outDir, "people.json"), JSON.stringify(people, null, 2));

// DOCX report (the XLSX data becomes a table via convert)
const docxBuf = await ol.convert(Buffer.from(JSON.stringify(people)), {
  from: "json",
  to: "docx",
  title: "Team Report",
});
await writeFile(join(outDir, "report.docx"), docxBuf);

// PPTX deck with an image shape (generated PNG slide art)
const px = new Uint8Array(8 * 8 * 4);
for (let i = 0; i < px.length; i += 4) {
  px[i] = 68;
  px[i + 1] = 114;
  px[i + 2] = 196;
  px[i + 3] = 255;
}
const artPng = ol.png.encode({ width: 8, height: 8, data: px });
const pptxBuf = ol.pptx.write([
  { title: "Team Update", subtitle: "Q4", bullets: ["Shipped officelite 0.1", "Zero runtime deps", "Tested on Node 18-24"] },
  { title: "Artwork", shapes: [{ type: "image", x: 2, y: 1.5, w: 3, h: 3, data: artPng }] },
]);
await writeFile(join(outDir, "deck.pptx"), pptxBuf);

// PDF notes + SVG table + PNG pixels
await writeFile(join(outDir, "notes.pdf"), ol.pdf.write(["officelite demo notes", "", "Zero dependencies. Works in Node and browsers."]));
await writeFile(join(outDir, "table.svg"), ol.svg.table([["Name", "Score"], ...people.map((p) => [p.Name, p.Score])]));
await writeFile(join(outDir, "art.png"), artPng);

// Conversions: DOCX -> Markdown, XLSX -> JSON
const md = await ol.convert(docxBuf, { from: "docx", to: "md" });
await writeFile(join(outDir, "report.md"), md);
const json = await ol.convert(xlsxBuf, { to: "json", asObjects: true });
await writeFile(join(outDir, "from-xlsx.json"), json);

// Read everything back and summarise
const wb = await ol.xlsx.read(xlsxBuf, { asObjects: true });
console.log("xlsx sheets:", wb.sheetNames, "| first row:", wb.sheets[0].data[0]);
const doc = await ol.docx.read(docxBuf);
console.log("docx blocks:", doc.blocks.length, "| chars:", doc.text.length);
const pres = await ol.pptx.read(pptxBuf);
console.log("pptx slides:", pres.slideCount, "| slide 1 texts:", pres.slides[0].texts);
const pdfText = await ol.pdf.toText(await import("node:fs/promises").then((fs) => fs.readFile(join(outDir, "notes.pdf"))));
console.log("pdf text:", JSON.stringify(pdfText.slice(0, 80)));
console.log("output dir:", outDir);
console.log("Done. Files:", "people.xlsx people.ods people.csv people.json report.docx deck.pptx notes.pdf table.svg art.png report.md from-xlsx.json");
