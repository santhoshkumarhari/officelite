import { describe, it } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import * as ol from "../dist/index.js";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const { parse, stringify, convert, detectFormat, xlsx, docx, pdf, csv } = ol;

function utf16le(text, bom = false) {
  const out = [];
  if (bom) out.push(0xff, 0xfe);
  for (let i = 0; i < text.length; i++) out.push(text.charCodeAt(i) & 0xff, text.charCodeAt(i) >> 8);
  return new Uint8Array(out);
}

describe("excel 1900 date serials", () => {
  it("writes Jan/Feb 1900 dates with Excel serials", () => {
    const cases = [
      [new Date(Date.UTC(1900, 0, 1)), 1],
      [new Date(Date.UTC(1900, 0, 15)), 15],
      [new Date(Date.UTC(1900, 1, 28)), 59],
      [new Date(Date.UTC(1900, 2, 1)), 61],
    ];
    for (const [date, serial] of cases) {
      const bytes = xlsx.write([[date]]);
      const sheet = new TextDecoder().decode(ol.zip.read(bytes).files.get("xl/worksheets/sheet1.xml"));
      assert.match(sheet, new RegExp(`<v>${serial}</v>`), `${date.toISOString()} should be serial ${serial}`);
    }
  });

  it("reads Excel serials 59/60/61 to the right dates", async () => {
    const bytes = xlsx.write([[{ v: 59, s: "date" }, { v: 60, s: "date" }, { v: 61, s: "date" }]]);
    const wb = await xlsx.read(bytes);
    const [a, b, c] = wb.sheets[0].rows[0];
    assert.equal(a.toISOString(), "1900-02-28T00:00:00.000Z");
    assert.equal(b.toISOString(), "1900-02-28T00:00:00.000Z");
    assert.equal(c.toISOString(), "1900-03-01T00:00:00.000Z");
  });

  it("round-trips modern and pre-1900 dates", async () => {
    for (const date of [new Date(Date.UTC(2024, 0, 15, 10, 30)), new Date(Date.UTC(1899, 5, 15))]) {
      const wb = await xlsx.read(xlsx.write([[date]]));
      assert.equal(wb.sheets[0].rows[0][0].getTime(), date.getTime());
    }
  });
});

describe("convert sheet selection", () => {
  const book = () =>
    xlsx.write({
      sheets: [
        { name: "First", rows: [["first"]] },
        { name: "Second", rows: [["second"]] },
      ],
    });

  it("selects by numeric index (csv and json)", async () => {
    assert.equal(await convert(book(), { from: "xlsx", to: "csv", sheet: 1 }), "second");
    assert.deepEqual(JSON.parse(await convert(book(), { from: "xlsx", to: "json", sheet: 1 })), [["second"]]);
    assert.deepEqual(JSON.parse(await convert(book(), { from: "xlsx", to: "json", sheet: 0 })), [["first"]]);
  });

  it("selects by name and rejects missing sheets", async () => {
    assert.deepEqual(JSON.parse(await convert(book(), { from: "xlsx", to: "json", sheet: "Second" })), [["second"]]);
    await assert.rejects(() => convert(book(), { from: "xlsx", to: "csv", sheet: 9 }), /sheet not found/);
  });
});

describe("csv cell formatting and parsing", () => {
  it("formats Dates as ISO and nested values as JSON", () => {
    assert.equal(csv.stringify([[new Date(Date.UTC(2024, 0, 15, 10, 30))]]), "2024-01-15T10:30:00.000Z");
    assert.equal(csv.stringify([[{ x: 1 }]]), '"{""x"":1}"');
  });

  it("parses a quoted field preceded by a space", () => {
    assert.deepEqual(csv.parse('a, "b,c"\n1, 2\n')[0], ["a", "b,c"]);
  });

  it("converts xlsx date cells to ISO in csv output", async () => {
    const out = await convert(xlsx.write([[new Date(Date.UTC(2024, 0, 15))]]), { from: "xlsx", to: "csv" });
    assert.equal(out, "2024-01-15T00:00:00.000Z");
  });
});

describe("format detection and text decoding", () => {
  it("detects large JSON documents as json", async () => {
    const big = JSON.stringify(Array.from({ length: 20000 }, (_, i) => i));
    assert.equal(await detectFormat(big), "json");
    assert.equal((await parse(big)).length, 20000);
  });

  it("parses UTF-16LE csv with and without BOM", async () => {
    assert.deepEqual(await parse(utf16le("a,b\n1,2\n")), [["a", "b"], ["1", "2"]]);
    assert.deepEqual(await parse(utf16le("a,b\n1,2\n", true)), [["a", "b"], ["1", "2"]]);
  });
});

describe("text format handlers", () => {
  it("parses txt/md explicitly and by alias", async () => {
    assert.equal(await parse("hello", { format: "txt" }), "hello");
    assert.equal(await parse("# Title", { format: "md" }), "# Title");
    assert.equal(await parse("hello", { format: "text" }), "hello");
  });

  it("stringifies md/html/txt from strings, rows, models and bytes", async () => {
    assert.equal(await stringify("plain\ntext", { format: "md" }), "plain\ntext");
    assert.match(await stringify([[1, 2]], { format: "html" }), /<table>/);
    const model = await docx.read(docx.write(["Hi"]));
    assert.equal(await stringify(model, { format: "txt" }), "Hi");
    assert.equal(await stringify(docx.write(["Hi"]), { format: "txt" }), "Hi");
    assert.match(await stringify(model, { format: "md" }), /Hi/);
  });

  it("converts from txt input", async () => {
    assert.equal(await convert("line one\nline two\n", { from: "txt", to: "csv" }), "line one\r\nline two");
  });

  it("decodes a minimal 1x1 bmp in pure JS (was: browser-Canvas error)", async () => {
    const bmp = new Uint8Array(58);
    bmp.set([0x42, 0x4d], 0);
    bmp[2] = 58; // file size
    bmp[10] = 54; // pixel data offset
    bmp[14] = 40; // BITMAPINFOHEADER size
    bmp[18] = 1; // width
    bmp[22] = 1; // height
    bmp[26] = 1; // planes
    bmp[28] = 24; // bpp
    bmp[34] = 4; // image size (stride-padded)
    bmp[54] = 0; // B
    bmp[55] = 0; // G
    bmp[56] = 255; // R
    const img = await parse(bmp);
    assert.equal(img.format, "bmp");
    assert.equal(img.width, 1);
    assert.equal(img.height, 1);
    assert.deepEqual([...img.data], [255, 0, 0, 255]);
  });
});

describe("xlsx.write with async iterables", () => {
  it("throws a clear error pointing at writeAsync", () => {
    async function* gen() {
      yield [1];
    }
    assert.throws(() => xlsx.write(gen()), /writeAsync/);
    assert.throws(() => xlsx.write({ sheets: [{ name: "S", rows: gen() }] }), /writeAsync/);
  });
});

describe("configure and format registry", () => {
  it("deep-merges nested format options across calls", () => {
    ol.configure({ probeFmt: { a: 1 } });
    ol.configure({ probeFmt: { b: 2 } });
    assert.deepEqual(ol.getConfig().probeFmt, { a: 1, b: 2 });
  });

  it("isolates getConfig() results from the global config", () => {
    const leaked = ol.getConfig();
    leaked.probeFmt.a = 999;
    assert.equal(ol.getConfig().probeFmt.a, 1);
  });

  it("matches registered extensions case-insensitively", () => {
    ol.registerFormat("upper1", {
      parse: async () => "x",
      stringify: () => "y",
      extensions: ["UP1"],
    });
    assert.equal(ol.formatFromFilename("data.UP1"), "upper1");
    ol.unregisterFormat("upper1");
  });

  it("restores built-ins after unregister via resetFormats", async () => {
    ol.unregisterFormat("csv");
    await assert.rejects(() => parse("a,b", { format: "csv" }), /unknown format/);
    ol.resetFormats();
    assert.deepEqual(await parse("a,b\n1,2", { format: "csv" }), [["a", "b"], ["1", "2"]]);
  });
});

describe("docx hyperlinks, footnotes and table headers", () => {
  it("round-trips hyperlink runs to HTML and Markdown", async () => {
    const bytes = docx.write([{ runs: [{ text: "go " }, { text: "site", hyperlink: "https://example.com" }] }]);
    const doc = await docx.read(bytes);
    assert.equal(doc.blocks[0].runs[1].hyperlink, "https://example.com");
    assert.match(await docx.toHtml(bytes), /<a href="https:\/\/example\.com">site<\/a>/);
    assert.match(await docx.toMarkdown(bytes), /\[site\]\(https:\/\/example\.com\)/);
  });

  it("surfaces footnote and endnote references on read runs", async () => {
    const bytes = docx.write(
      [{ runs: [{ text: "note", footnote: 2 }, { text: "end", endnote: 3 }] }],
      { footnotes: [{ id: 2, text: "fn" }], endnotes: [{ id: 3, text: "en" }] }
    );
    const doc = await docx.read(bytes);
    assert.equal(doc.blocks[0].runs[0].footnote, 2);
    assert.equal(doc.blocks[0].runs[1].endnote, 3);
    // Read model writes back with the references intact.
    const doc2 = await docx.read(docx.write(doc));
    assert.equal(doc2.blocks[0].runs[0].footnote, 2);
  });

  it("marks repeating table header rows on read and write", async () => {
    const bytes = docx.write([{ table: { rows: [["H"], ["v"]], header: true } }]);
    const doc = await docx.read(bytes);
    assert.equal(doc.blocks[0].header, true);
    assert.match(await docx.toHtml(bytes), /<th>H<\/th>/);
  });

  it("round-trips image blocks and inline run images", async () => {
    const png = Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
      "base64"
    );
    const bytes = await docx.write([
      { text: "before" },
      { image: { data: png, width: 1.5, height: 0.75, alt: "A red square" } },
      { runs: [{ text: "x" }, { text: "", image: { data: png, alt: "dot" } }] },
    ]);
    const files = ol.zip.read(bytes).files;
    assert.ok(files.has("word/media/image1.png"), "first image part written");
    assert.ok(files.has("word/media/image2.png"), "second image part written");
    const [contentTypes] = [new TextDecoder().decode(files.get("[Content_Types].xml"))];
    assert.match(contentTypes, /Extension="png" ContentType="image\/png"/);
    const back = await docx.read(bytes);
    const blockRun = back.blocks[1].runs.find((r) => r.image);
    assert.equal(blockRun.image.alt, "A red square");
    assert.equal(blockRun.image.width, 1.5);
    assert.equal(blockRun.image.height, 0.75);
    assert.equal(blockRun.image.data.length, png.length);
    const inlineRun = back.blocks[2].runs.find((r) => r.image);
    assert.equal(inlineRun.image.alt, "dot");
    assert.match(await docx.toMarkdown(back), /!\[A red square\]\(data:image\/png;base64,/);
    assert.match(await docx.toHtml(back), /<img src="data:image\/png;base64,/);
  });

  it("rejects unidentifiable image data instead of dropping it", () => {
    assert.throws(
      () => docx.write([{ image: { data: new Uint8Array([1, 2, 3]) } }]),
      /unsupported image format|image size/
    );
  });
});

describe("pdf unicode handling", () => {
  it("transliterates common punctuation instead of emitting ?", async () => {
    const { text } = await pdf.read(pdf.write(["café — naïve “quote”"]));
    assert.equal(text, "café - naïve \"quote\"");
  });

  it("throws on characters the standard fonts cannot represent", () => {
    assert.throws(() => pdf.write(["emoji \u{1F600}"]), /not representable/);
  });
});

describe("xml helpers", () => {
  it("serialises nested objects and arrays without [object Object]", () => {
    const out = ol.xmlFromData([{ name: "Ada", addr: { city: "X" }, tags: [1, 2] }]);
    assert.match(out, /<addr><city>X<\/city><\/addr>/);
    assert.match(out, /<tags>1<\/tags><tags>2<\/tags>/);
    assert.doesNotMatch(out, /\[object Object\]/);
  });

  it("keeps same-local-name elements from different namespaces separate", async () => {
    const node = ol.xml.parse(`<r xmlns:a="urn:1" xmlns:b="urn:2"><a:item>1</a:item><b:item>2</b:item></r>`);
    const obj = ol.xml.toObject(node);
    assert.equal(obj["a:item"], "1");
    assert.equal(obj["b:item"], "2");
  });

  it("handles deeply nested documents without stack overflow", () => {
    const deep = "<a>".repeat(5000) + "x" + "</a>".repeat(5000);
    const node = ol.xml.parse(deep);
    assert.equal(ol.xml.stringify(node).length, deep.length);
    assert.equal(typeof ol.xml.toObject(node), "object");
  });
});

describe("cli", () => {
  const runCli = (args) =>
    spawnSync(process.execPath, [join(root, "bin", "officelite.mjs"), ...args], { encoding: "utf8" });

  it("accepts --sheet value and --sheet=value forms", async () => {
    const dir = await mkdtemp(join(tmpdir(), "officelite-cli-"));
    try {
      const bookPath = join(dir, "two.xlsx");
      await writeFile(bookPath, xlsx.write({
        sheets: [
          { name: "First", rows: [["first"]] },
          { name: "Second", rows: [["second"]] },
        ],
      }));
      for (const flag of [["--sheet", "1"], ["--sheet=1"], ["--sheet=Second"]]) {
        const outPath = join(dir, `out-${flag[1]}.csv`);
        const res = runCli(["convert", bookPath, outPath, ...flag]);
        assert.equal(res.status, 0, res.stderr);
        assert.equal((await readFile(outPath, "utf8")).trim(), "second");
      }
      const txtPath = join(dir, "plain.txt");
      const jsonPath = join(dir, "plain.json");
      await writeFile(txtPath, "hello world\n");
      const txtRes = runCli(["convert", txtPath, jsonPath]);
      assert.equal(txtRes.status, 0, txtRes.stderr);
      assert.equal(JSON.parse(await readFile(jsonPath, "utf8")), "hello world\n");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("info on a corrupt file reports the error and exits non-zero", async () => {
    const dir = await mkdtemp(join(tmpdir(), "officelite-cli-"));
    try {
      const badPath = join(dir, "bad.xlsx");
      await writeFile(badPath, "not a zip");
      const res = runCli(["info", badPath]);
      assert.equal(res.status, 1);
      assert.match(res.stdout, /"error"/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("csv duplicate headers and leading zeros", () => {
  it("renames duplicate headers instead of overwriting values", () => {
    const [row] = csv.parse("a,a,a_2,b\n1,2,3,4\n", { header: true });
    assert.deepEqual(row, { a: "1", a_2: "2", a_2_2: "3", b: "4" });
  });

  it("keeps leading-zero identifiers as strings under dynamicTyping", () => {
    const [row] = csv.parse("code,n,frac\n0123,42,0.5\n", { header: true, dynamicTyping: true });
    assert.equal(row.code, "0123");
    assert.equal(row.n, 42);
    assert.equal(row.frac, 0.5);
  });
});

describe("xlsx formula result types", () => {
  it("preserves t (str/e/b) when formulas are requested", async () => {
    const bytes = xlsx.write([[
      { v: "#DIV/0!", f: "1/0", t: "e" },
      { v: "hi", f: '"hi"', t: "str" },
      { v: true, f: "TRUE()", t: "b" },
    ]]);
    const wb = await xlsx.read(bytes, { formulas: true });
    assert.deepEqual(wb.sheets[0].rows[0].map((c) => c.t), ["e", "str", "b"]);
    const plain = await xlsx.read(bytes);
    assert.equal(plain.sheets[0].rows[0][0], "#DIV/0!");
  });
});

describe("xml quoted angle brackets", () => {
  it("keeps > inside quoted attribute values (both quote styles)", () => {
    const node = ol.xml.parse(`<r a="x>y" b='p>q'>text</r>`);
    assert.equal(node.text, "text");
    assert.equal(node.attrs.a, "x>y");
    assert.equal(node.attrs.b, "p>q");
  });
});

describe("xml entities", () => {
  it("decodes common HTML entities and leaves unknown ones untouched", () => {
    assert.equal(ol.xml.parse("<r>a&nbsp;b &copy; c</r>").text, "a\u00a0b \u00a9 c");
    assert.equal(ol.xml.parse("<r>&nosuchentity;</r>").text, "&nosuchentity;");
  });
});

describe("zip safety limits and filtered reads", () => {
  it("rejects duplicate entry names on write", () => {
    assert.throws(
      () => ol.zip.write([{ name: "a.txt", data: "1" }, { name: "a.txt", data: "2" }]),
      /duplicate entry name/
    );
  });

  it("enforces maxUncompressedBytes and maxEntries with opt-out", () => {
    const bytes = ol.zip.write(
      [{ name: "big", data: new Uint8Array(1024 * 1024) }, { name: "s", data: "x" }],
      { compression: "deflate" }
    );
    assert.throws(() => ol.zip.read(bytes, { maxUncompressedBytes: 1024 }), /exceeds limit/);
    assert.throws(() => ol.zip.read(bytes, { maxEntries: 1 }), /entry count/);
    assert.equal(ol.zip.read(bytes, { maxUncompressedBytes: Infinity }).files.get("big").length, 1024 * 1024);
  });

  it("enforces inflate maxBytes through gunzip", () => {
    const gz = ol.zip.gzip(new Uint8Array(100000));
    assert.throws(() => ol.zip.gunzip(gz, { maxBytes: 1000 }), /exceeds maximum size/);
    assert.equal(ol.zip.gunzip(gz).length, 100000);
  });

  it("lists names and reads filtered entries without inflating the rest", () => {
    const bytes = ol.zip.write([
      { name: "keep.txt", data: "hello" },
      { name: "skip.bin", data: new Uint8Array(5000) },
    ]);
    assert.deepEqual(ol.zip.listNames(bytes), ["keep.txt", "skip.bin"]);
    const filtered = ol.zip.readFiltered(bytes, { accept: (n) => n.endsWith(".txt") });
    assert.deepEqual([...filtered.files.keys()], ["keep.txt"]);
  });
});

describe("xlsx hyperlink writing", () => {
  it("round-trips external and internal hyperlinks", async () => {
    const bytes = xlsx.write([["site", "doc"]], {
      hyperlinks: [
        { ref: "A1", target: "https://example.com" },
        { ref: "B1", location: "Sheet1!A1", display: "doc" },
      ],
    });
    let wb = await xlsx.read(bytes);
    assert.deepEqual(wb.sheets[0].hyperlinks, [
      { ref: "A1", target: "https://example.com" },
      { ref: "B1", location: "Sheet1!A1", display: "doc" },
    ]);
    const bytes2 = xlsx.write(wb);
    wb = await xlsx.read(bytes2);
    assert.equal(wb.sheets[0].hyperlinks.length, 2);
    assert.equal(wb.sheets[0].hyperlinks[0].target, "https://example.com");
  });

  it("rejects invalid hyperlink refs", () => {
    assert.throws(
      () => xlsx.write([["x"]], { hyperlinks: [{ ref: "ZZ", target: "https://e.com" }] }),
      /invalid hyperlink ref/
    );
  });
});

describe("xlsx conditional formatting", () => {
  it("round-trips cellIs and expression rules with dxf fill/font", async () => {
    const bytes = xlsx.write([[5], [50], [200]], {
      conditionalFormatting: [
        { ref: "A1:A3", type: "cellIs", operator: "greaterThan", formula: ["100"], fill: "FF0000", font: { bold: true, color: "FFFFFF" } },
        { ref: "A1:A3", type: "expression", formula: ["A1>10"], fill: "FFFF00" },
      ],
    });
    const wb = await xlsx.read(bytes);
    const cf = wb.sheets[0].conditionalFormatting;
    assert.equal(cf.length, 2);
    assert.equal(cf[0].type, "cellIs");
    assert.equal(cf[0].operator, "greaterThan");
    assert.deepEqual(cf[0].formula, ["100"]);
    assert.equal(cf[0].fill, "FFFF0000");
    assert.equal(cf[0].font.bold, true);
    assert.equal(cf[0].font.color, "FFFFFFFF");
    assert.equal(cf[0].priority, 1);
    assert.equal(cf[1].priority, 2);
    const wb2 = await xlsx.read(xlsx.write(wb));
    assert.deepEqual(
      wb2.sheets[0].conditionalFormatting.map((r) => r.type),
      ["cellIs", "expression"]
    );
  });

  it("rejects unsupported rule types and bad refs on write", () => {
    assert.throws(
      () => xlsx.write([[1]], { conditionalFormatting: [{ ref: "A1", type: "colorScale" }] }),
      /not supported for writing/
    );
    assert.throws(
      () => xlsx.write([[1]], { conditionalFormatting: [{ ref: "nope", type: "cellIs" }] }),
      /invalid conditional formatting ref/
    );
  });

  it("reads back a colour-scale rule as a summary", async () => {
    const base = xlsx.write([[1], [2]]);
    const { files } = ol.zip.read(base);
    const sheetName = "xl/worksheets/sheet1.xml";
    const sheet = new TextDecoder().decode(files.get(sheetName));
    const injected = sheet.replace(
      "</worksheet>",
      '<conditionalFormatting sqref="A1:A2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting></worksheet>'
    );
    assert.notEqual(injected, sheet);
    files.set(sheetName, new TextEncoder().encode(injected));
    const bytes = ol.zip.write([...files.entries()].map(([name, data]) => ({ name, data })));
    const wb = await xlsx.read(bytes);
    const cf = wb.sheets[0].conditionalFormatting;
    assert.equal(cf[0].type, "colorScale");
    assert.deepEqual(cf[0].colors, ["FFFF0000", "FF00FF00"]);
    assert.deepEqual(cf[0].cfvos.map((c) => c.type), ["min", "max"]);
  });
});

describe("ods and excel-xml merges/freeze", () => {
  const input = {
    sheets: [
      {
        name: "Data",
        rows: [["merged", null, "x"], [null, null, "y"], ["a", "b", "c"]],
        merges: ["A1:B2"],
        freeze: "B2",
      },
    ],
  };

  it("round-trips merges and freeze through ODS", async () => {
    const wb = await ol.ods.read(ol.ods.write(input));
    assert.deepEqual(wb.sheets[0].merges, ["A1:B2"]);
    assert.deepEqual(wb.sheets[0].freeze, { col: 2, row: 2, ref: "B2" });
    assert.deepEqual(wb.sheets[0].rows[1], [null, null, "y"]);
  });

  it("round-trips merges and freeze through ExcelXML", async () => {
    const wb = await ol.excelXml.read(ol.excelXml.write(input));
    assert.deepEqual(wb.sheets[0].merges, ["A1:B2"]);
    assert.deepEqual(wb.sheets[0].freeze, { col: 2, row: 2, ref: "B2" });
  });

  it("preserves merges and freeze through xlsx conversions", async () => {
    const book = xlsx.write(input);
    const asOds = await ol.ods.read(await convert(book, { from: "xlsx", to: "ods" }));
    assert.deepEqual(asOds.sheets[0].merges, ["A1:B2"]);
    assert.equal(asOds.sheets[0].freeze.ref, "B2");
    const asXml = await ol.excelXml.read(await convert(book, { from: "xlsx", to: "excel-xml" }));
    assert.deepEqual(asXml.sheets[0].merges, ["A1:B2"]);
    assert.equal(asXml.sheets[0].freeze.ref, "B2");
  });
});

describe("xlsx includeStyles round-trip", () => {
  it("surfaces resolved styles and writes them back", async () => {
    const bytes = xlsx.write([[
      { v: "plain" },
      { v: "styled", s: { font: { bold: true, color: "FF0000" }, fill: "FFFF00", numFmt: '"$"#,##0.00', alignment: { horizontal: "center" } } },
    ]]);
    const wb = await xlsx.read(bytes, { includeStyles: true });
    assert.equal(wb.sheets[0].rows[0][0], "plain");
    const cell = wb.sheets[0].rows[0][1];
    assert.equal(cell.v, "styled");
    assert.equal(cell.s.font.bold, true);
    assert.equal(cell.s.font.color, "FFFF0000");
    assert.equal(cell.s.fill, "FFFFFF00");
    assert.equal(cell.s.numFmt, '"$"#,##0.00');
    assert.equal(cell.s.alignment.horizontal, "center");
    const wb2 = await xlsx.read(xlsx.write(wb), { includeStyles: true });
    assert.deepEqual(wb2.sheets[0].rows[0][1], cell);
    const plain = await xlsx.read(bytes);
    assert.equal(plain.sheets[0].rows[0][1], "styled");
  });
});

describe("pptx shape readback", () => {
  it("surfaces geometry, fill, line, and rotation", async () => {
    const bytes = ol.pptx.write([
      {
        shapes: [
          { type: "roundRect", x: 1, y: 1, w: 2, h: 1, text: "Box", fill: "FF0000", line: "00FF00", lineWidth: 2.25, rotation: 30 },
        ],
      },
    ]);
    const pres = await ol.pptx.read(bytes);
    const shape = pres.slides[0].shapes.find((s) => s.text === "Box");
    assert.equal(shape.type, "roundRect");
    assert.equal(shape.fill, "FF0000");
    assert.equal(shape.line, "00FF00");
    assert.equal(shape.lineWidth, 2.25);
    assert.equal(shape.rotation, 30);
    assert.equal(shape.x, 1);
    assert.equal(shape.w, 2);
  });
});

describe("compression correctness (optimized paths)", () => {
  it("matches known crc32/adler32 vectors", () => {
    assert.equal(ol.zip.crc32(new TextEncoder().encode("123456789")), 0xcbf43926);
    assert.equal(ol.zip.crc32(new TextEncoder().encode("The quick brown fox jumps over the lazy dog")), 0x414fa339);
    assert.equal(ol.zip.adler32(new TextEncoder().encode("Wikipedia")), 0x11e60398);
    assert.equal(ol.zip.adler32(new TextEncoder().encode("")), 1);
  });

  it("round-trips deflate/inflate through node zlib both ways", async () => {
    const zlib = await import("node:zlib");
    let seed = 7;
    const rnd = () => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff;
      return (seed >> 8) & 0xff;
    };
    for (const size of [0, 1, 100, 70000, 300000]) {
      const data = new Uint8Array(size);
      for (let i = 0; i < size; i++) data[i] = size < 1000 ? 65 : rnd();
      const ours = ol.zip.deflate(data);
      assert.deepEqual(new Uint8Array(zlib.inflateRawSync(ours)), data, `node inflated ours size=${size}`);
      const theirs = zlib.deflateRawSync(data);
      assert.deepEqual(ol.zip.inflate(theirs), data, `ours inflated node size=${size}`);
      assert.deepEqual(ol.zip.gunzip(ol.zip.gzip(data)), data);
    }
  });

  it("png auto-filter encoding round-trips pixels", () => {
    const width = 64;
    const height = 64;
    const data = new Uint8Array(width * height * 4);
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const o = (y * width + x) * 4;
        data[o] = x * 4;
        data[o + 1] = y * 4;
        data[o + 2] = (x + y) * 2;
        data[o + 3] = 255;
      }
    }
    const decoded = ol.png.decode(ol.png.encode({ width, height, data }));
    assert.deepEqual(decoded.data, data);
  });

  it("package version is stamped from package.json", async () => {
    const pkg = JSON.parse(await readFile(join(root, "package.json"), "utf8"));
    assert.equal(ol.version, pkg.version);
  });
});

describe("pdf compressed object streams", () => {
  // Hand-built PDF 1.5 fixture: Page (3), Font (5) and Annot (7) live
  // inside a FlateDecode ObjStm (8); the CMap (6) maps <0001>->U+03A9
  // and <0002>->"!" so decoded text proves the font was found too.
  const OBJSTM_PDF_B64 = "JVBERi0xLjUKMSAwIG9iago8PCAvVHlwZSAvQ2F0YWxvZyAvUGFnZXMgMiAwIFIgPj4KZW5kb2JqCjIgMCBvYmoKPDwgL1R5cGUgL1BhZ2VzIC9LaWRzIFszIDAgUl0gL0NvdW50IDEgPj4KZW5kb2JqCjkgMCBvYmoKPDwgL1R5cGUgL0ZvbnQgL1N1YnR5cGUgL0NJREZvbnRUeXBlMiAvQmFzZUZvbnQgL0Zha2UgL0NJRFN5c3RlbUluZm8gPDwgL1JlZ2lzdHJ5IChBZG9iZSkgL09yZGVyaW5nIChJZGVudGl0eSkgL1N1cHBsZW1lbnQgMCA+PiAvRFcgMTAwMCA+PgplbmRvYmoKNCAwIG9iago8PCAvTGVuZ3RoIDI5ID4+CnN0cmVhbQpCVCAvRjEgMjQgVGYgPDAwMDEwMDAyPiBUaiBFVAplbmRzdHJlYW0KZW5kb2JqCjYgMCBvYmoKPDwgL0xlbmd0aCAzNTIgPj4Kc3RyZWFtCi9DSURJbml0IC9Qcm9jU2V0IGZpbmRyZXNvdXJjZSBiZWdpbgoxMiBkaWN0IGJlZ2luCmJlZ2luY21hcAovQ0lEU3lzdGVtSW5mbyA8PCAvUmVnaXN0cnkgKEFkb2JlKSAvT3JkZXJpbmcgKFVDUykgL1N1cHBsZW1lbnQgMCA+PiBkZWYKL0NNYXBOYW1lIC9BZG9iZS1JZGVudGl0eS1VQ1MgZGVmCi9DTWFwVHlwZSAyIGRlZgoxIGJlZ2luY29kZXNwYWNlcmFuZ2UKPDAwMDA+IDxGRkZGPgplbmRjb2Rlc3BhY2VyYW5nZQoyIGJlZ2luYmZjaGFyCjwwMDAxPiA8MDNBOT4KPDAwMDI+IDwwMDIxPgplbmRiZmNoYXIKZW5kY21hcApDTWFwTmFtZSBjdXJyZW50ZGljdCAvQ01hcCBkZWZpbmVyZXNvdXJjZSBwb3AKZW5kCmVuZAoKZW5kc3RyZWFtCmVuZG9iago4IDAgb2JqCjw8IC9UeXBlIC9PYmpTdG0gL04gMyAvRmlyc3QgMTYgL0ZpbHRlciAvRmxhdGVEZWNvZGUgL0xlbmd0aCAyMjcgPj4Kc3RyZWFtCnicVY9LS0MxEIX3/oqzbBcljz4uQinYF7oQpNbVxUVMhhKkSUlSbf+9k3sFK4RkcuacfJMxJKZQSqGB1lPM5xD764kgXsyh2xOFAs22HcQzOW+W8YJWsjBTGs29fodYxVDYljHpfTvK8Zws5e69LXf7QjGrGhaLft394TqTeD1/lO5aRQmxNJn6ztZ8srwJNjofDhBPjoG+XEePEGvKloIzoVRvRttUCs+1j2/Bc4Iw++XeEB9CiP+QdCl1dFvQKolGSoz50PL2gwMbj6dEOZMDx2nIOQwSfXn6pjSshB/iV2KzCmVuZHN0cmVhbQplbmRvYmoKeHJlZgowIDEwCjAwMDAwMDAwMDAgNjU1MzUgZiAKMDAwMDAwMDAwOSAwMDAwMCBuIAowMDAwMDAwMDU4IDAwMDAwIG4gCjAwMDAwMDAwMDAgNjU1MzUgZiAKMDAwMDAwMDI3MCAwMDAwMCBuIAowMDAwMDAwMDAwIDY1NTM1IGYgCjAwMDAwMDAzNDkgMDAwMDAgbiAKMDAwMDAwMDAwMCA2NTUzNSBmIAowMDAwMDAwNzUyIDAwMDAwIG4gCjAwMDAwMDAxMTUgMDAwMDAgbiAKdHJhaWxlcgo8PCAvU2l6ZSAxMCAvUm9vdCAxIDAgUiA+PgpzdGFydHhyZWYKMTA4MAolJUVPRgo=";

  it("reads pages, fonts and annotations stored in an ObjStm", async () => {
    const bytes = Buffer.from(OBJSTM_PDF_B64, "base64");
    const doc = await pdf.read(bytes);
    assert.equal(doc.text, "\u03A9!");
    assert.deepEqual(doc.pages, ["\u03A9!"]);
    assert.equal(doc.annotations.length, 1);
    assert.equal(doc.annotations[0].type, "Text");
    assert.equal(doc.annotations[0].contents, "compressed note");
  });

  it("still reads plain PDFs through the same path", async () => {
    const doc = await pdf.read(pdf.write(["plain text"]));
    assert.equal(doc.text, "plain text");
  });
});

describe("csv streaming parse", () => {
  const tricky =
    'name,note\r\nAda,"said ""hi"""\r\nBob,"line1\nline2"\r\n';

  it("matches parseCsv for 1-char chunks, splits inside escapes and CRLF", async () => {
    const expected = ol.parseCsv(tricky);
    assert.deepEqual(await ol.parseCsvAsync([...tricky]), expected);
    for (let i = 0; i <= tricky.length; i++) {
      const parts = [tricky.slice(0, i), tricky.slice(i)];
      assert.deepEqual(
        await ol.parseCsvAsync(parts),
        expected,
        `split at ${i}`
      );
    }
  });

  it("handles byte chunks splitting multi-byte UTF-8 and BOM bytes", async () => {
    const text = "\ufeffé,ß\n☃,2\n";
    const bytes = new TextEncoder().encode(text);
    const parts = [...bytes].map((b) => new Uint8Array([b]));
    assert.deepEqual(await ol.parseCsvAsync(parts), ol.parseCsv(text));
  });

  it("yields header objects incrementally and auto-detects the delimiter", async () => {
    const rows = [];
    for await (const row of ol.parseCsvStream(["\n", "a;", "b\n1;", "2"], { header: true })) {
      rows.push(row);
    }
    assert.deepEqual(rows, [{ a: "1", b: "2" }]);
    const withHeader = [];
    for await (const row of ol.csv.parseStream(
      ['x,y\n"a,', 'b",2'],
      { header: true }
    )) {
      withHeader.push(row);
    }
    assert.deepEqual(withHeader, [{ x: "a,b", y: "2" }]);
  });
});

describe("docx table-cell images and encrypted pdf", () => {
  const PNG_B64 =
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

  it("surfaces table-cell images via cells and rewrites them", async () => {
    const png = Buffer.from(PNG_B64, "base64");
    const bytes = await docx.write([
      {
        table: {
          rows: [
            ["H1", "H2"],
            [{ runs: [{ text: "", image: { data: png, width: 0.5, height: 0.5 } }] }, "text"],
          ],
          header: true,
        },
      },
    ]);
    const doc = await docx.read(bytes);
    const table = doc.blocks[0];
    assert.deepEqual(table.rows, [["H1", "H2"], ["", "text"]]);
    const imgRun = table.cells[1][0].find((r) => r.image);
    assert.equal(imgRun.image.width, 0.5);
    assert.equal(imgRun.image.data.length, png.length);
    assert.match(await docx.toHtml(doc), /<td><img src="data:image\/png;base64,/);
    const back = await docx.read(await docx.write(doc));
    assert.ok(back.blocks[0].cells[1][0].some((r) => r.image), "cell image survives rewrite");
  });

  it("omits cells for tables without cell images", async () => {
    const doc = await docx.read(await docx.write([{ table: { rows: [["a", "b"]] } }]));
    assert.equal("cells" in doc.blocks[0], false);
  });

  it("rejects encrypted PDFs with a clear error", async () => {
    const fake =
      "%PDF-1.4\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Size 2 /Root 1 0 R /Encrypt 5 0 R >>\nstartxref\n0\n%%EOF\n";
    await assert.rejects(() => pdf.read(Buffer.from(fake, "latin1")), /encrypted PDFs are not supported/);
    // The literal option name inside page content must not trip the check.
    const plain = await pdf.read(pdf.write(["see /Encrypt 5 0 R in text"]));
    assert.match(plain.text, /Encrypt/);
  });
});

describe("jpeg decoding (pure JS)", () => {
  // PIL-generated fixtures. The gray image has steps INSIDE blocks
  // (rows 0-3 black, 4-11 mid, 12-15 white), which exercises AC
  // coefficient reconstruction; PIL decodes it to the exact column.
  const GRAY_B64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAIBAQEBAQIBAQECAgICAgQDAgICAgUEBAMEBgUGBgYFBgYGBwkIBgcJBwYGCAsICQoKCgoKBggLDAsKDAkKCgr/wAALCAAQABABAREA/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/9oACAEBAAA/APz/AP8Ahxf/ANXR/wDlk/8A3bR/w4v/AOro/wDyyf8A7tr9/v8Ahxn/ANXRf+WT/wDdtH/DjP8A6ui/8sn/AO7a/9k";
  const RGB420_B64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAIBAQEBAQIBAQECAgICAgQDAgICAgUEBAMEBgUGBgYFBgYGBwkIBgcJBwYGCAsICQoKCgoKBggLDAsKDAkKCgr/2wBDAQICAgICAgUDAwUKBwYHCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgr/wAARCAAQABADASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD5Dor7Eor+Vf8AXH/px/5N/wDanuf8VG/+qX/8vf8A70P/2Q";
  const PROG_B64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wgARCAAYACADASIAAhEBAxEB/8QAGAAAAwEBAAAAAAAAAAAAAAAAAAYHBAL/xAAXAQEBAQEAAAAAAAAAAAAAAAAFBAEH/9oADAMBAAIQAxAAAAHDD6u+7bL1pr5cXX6GB0+Z0DnIf//EABQQAQAAAAAAAAAAAAAAAAAAADD/2gAIAQEAAQUCT//EACcRAAABCAsAAAAAAAAAAAAAAAACBhESE0NRghUWMUJhY3GBkcHC/9oACAEDAQE/ATrLohheWWwsRrEM605bOZK3EAaL+X0Dgdb9D//EACIRAAAEBAcAAAAAAAAAAAAAAAAFERMjQWFxBAYUQ1GBwf/aAAgBAgEBPwE7ONO3DVVnagIjxhyHxO9BmPa78GLkP//EABQQAQAAAAAAAAAAAAAAAAAAADD/2gAIAQEABj8CT//EABQQAQAAAAAAAAAAAAAAAAAAADD/2gAIAQEAAT8hT//aAAwDAQACAAMAAAAQ+09C/8QAHhEAAQIHAQAAAAAAAAAAAAAAEUFxAAEQIVFhofD/2gAIAQMBAT8QTOZ1FgESyexqHkoL0C//xAAbEQABBAMAAAAAAAAAAAAAAABRADFxwRARYf/aAAgBAgEBPxCgE0hRXvm0hx9tL//EABQQAQAAAAAAAAAAAAAAAAAAADD/2gAIAQEAAT8QT//Z";

  it("decodes grayscale steps inside blocks exactly", () => {
    const img = ol.jpeg.decode(Buffer.from(GRAY_B64, "base64"));
    assert.equal(img.width, 16);
    assert.equal(img.height, 16);
    const col = Array.from({ length: 16 }, (_, y) => img.data[(y * 16 + 8) * 4]);
    assert.deepEqual(col, [0, 0, 0, 0, 128, 128, 128, 128, 128, 128, 128, 128, 255, 255, 255, 255]);
    assert.equal(img.data[3], 255, "alpha is opaque");
  });

  it("decodes 4:2:0 color stripes matching libjpeg output", () => {
    const img = ol.image.decodeJpeg(Buffer.from(RGB420_B64, "base64"));
    const px = (x, y) => [img.data[(y * 16 + x) * 4], img.data[(y * 16 + x) * 4 + 1], img.data[(y * 16 + x) * 4 + 2]];
    assert.deepEqual(px(8, 2), [200, 30, 31]);
    assert.deepEqual(px(8, 13), [30, 200, 29]);
  });

  it("decodes progressive JPEGs (spectral + successive approximation)", () => {
    const img = ol.jpeg.decode(Buffer.from(PROG_B64, "base64"));
    assert.equal(img.width, 32);
    assert.equal(img.height, 24);
    const px = (x, y) => {
      const o = (y * 32 + x) * 4;
      return [img.data[o], img.data[o + 1], img.data[o + 2]];
    };
    // Values cross-checked against Pillow/libjpeg output for this fixture.
    assert.deepEqual(px(0, 0), [166, 77, 205]);
    assert.deepEqual(px(16, 12), [47, 125, 15]);
    assert.deepEqual(px(31, 23), [96, 191, 47]);
    assert.deepEqual(px(5, 20), [25, 68, 147]);
  });

  it("routes JPEG through image.decode and convert in Node", async () => {
    const decoded = await ol.image.decode(Buffer.from(RGB420_B64, "base64"));
    assert.equal(decoded.format, "jpg");
    const pngOut = await ol.image.convert(Buffer.from(RGB420_B64, "base64"), { to: "png" });
    assert.equal(pngOut[0], 0x89);
    assert.equal(ol.image.info(Buffer.from(RGB420_B64, "base64")).width, 16);
  });
});

describe("docx nested tables", () => {
  it("surfaces nested table text inside cells instead of dropping it", async () => {
    // Fixture built with python-docx: outer 1x2 table, right cell holds
    // a nested 1x2 table ("inner-A" / "inner-B") between empty paragraphs.
    const bytes = Buffer.from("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", "base64");
    const doc = await docx.read(bytes);
    assert.deepEqual(doc.blocks[0].rows, [["left", "\ninner-A\tinner-B\n"]]);
    assert.match(doc.text, /inner-A/);
  });
});

describe("xlsx shared formulas", () => {
  it("expands secondary shared-formula cells by translating references", async () => {
    // Hand-built fixture: master C1 (shared over C1:D2) is
    // SUM($A1:A$1)+$B$2+"A9"&LOG10(A1). Secondaries must shift relative
    // refs only, keep $ anchors, and leave literals/function names alone.
    const bytes = Buffer.from("UEsDBBQAAAAIAFOzjF1WOU9HIgEAABoDAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbK2STU8CMRCG7/6KpleyLXgwxrBw8OOoHPAHjN1ZtqFf6RSEf+/sgpoYxJhwmrTzvu8zmcx0vvNObDGTjaGWEzWWAoOJjQ2rWr4un6pbKahAaMDFgLXcI8n57Gq63CckweZAtexKSXdak+nQA6mYMHCnjdlD4Wde6QRmDSvU1+PxjTYxFAylKn2GnE0fsIWNK+Jxx9+HQTI6kuL+IOxZtYSUnDVQuK+3oflBqY4Exc5BQ51NNGKB1CcJfed3wNH3wpvJtkGxgFyewbNK75x+j3n9FuNanQ85MWVsW2uwiWbj2aIoZYSGOsTinRqq8mDD6G/+ICY9lMmFB/nK/2MOKnuHdOktDKHnyGxc5JiIDynj/+mfl9K7q8RBmIv9JurhtGcfUEsDBBQAAAAIAFOzjF0Rd5ph2AAAALkBAAALAAAAX3JlbHMvLnJlbHONkMFOwzAMhu88ReT76m4HhNDSXRDSbgiNBzCJ20Zt48gJsL09ERKIoSHtaPv/P//2dndcZvPOmoNEC+umBcPRiQ9xsPByeFzdgcmFoqdZIls4cYZdd7N95plK9eQxpGwqJGYLYynpHjG7kRfKjSSOddKLLlRqqQMmchMNjJu2vUX9zYDujGn23oLu/RrM4ZT4Grb0fXD8IO5t4VgurPijqGTSgYuF44wfotOryNRUKODlLJvrs/x/Jy5cyFMhdKK8SlrdWkJ9608cL+6ptvOX4jsQnn28+wRQSwMEFAAAAAgAU7OMXYvmPvcxAQAASQIAABEAAABkb2NQcm9wcy9jb3JlLnhtbJWRwU/DIBjF7/4VDfeWtls307RdomYnl5g4o/FG4GtHbIHAp93+e2ndui16MeEAvMePx6NY7bs2+ALrpFYlSaKYBKC4FlI1JXnZrsNbEjhkSrBWKyjJARxZVTcFNznXFp6sNmBRggs8SLmcm5LsEE1OqeM76JiLvEN5sda2Y+iXtqGG8Q/WAE3jeEE7QCYYMjoAQzMRyREp+IQ0n7YdAYJTaKEDhY4mUULPXgTbuT8PjMrk3Ds5ufq+j/rZ6POJEvq2eXwew4dSDY/nQKpC8BwltkDHKbfAUNtK17Xk0EqEgl5sD/20zOHGN1lLEHeHK+dvtTgm/yGACHy+HA/GV35SXmf3D9s1qdI4XYRJ6sc2WeRZls+zaLnM3ocAV4wztDte9G/q/IJ6glRj/uvfr74BUEsDBBQAAAAIAFOzjF3p3rsPuwAAABcBAAAPAAAAeGwvd29ya2Jvb2sueG1sjY/BbsJADETv/YqV77ChhwpFSbigSpwLH7BkHbJK1o7spZS/ZyHk3pM9smY8r9r9xdH8omhgqmGzLsAgtewDXWo4Hb9XWzCaHHk3MmENd1TYNR/VjWU4Mw8m+0lr6FOaSmu17TE6XfOElC8dS3QpS7lYnQSd1x4xxdF+FsWXjS4QzAml/CeDuy60uOf2GpHSHCI4upTbax8mhaZ6fdD3NORibv2TIZ7y4DMjGClDXuTgN2Cbyi4Ou0A1D1BLAwQUAAAACABTs4xd4EKWiscAAACoAQAAGgAAAHhsL19yZWxzL3dvcmtib29rLnhtbC5yZWxzrZDNqsIwEIX3PkWYvZ3WhcjFtJvLBbeiDxDS6Q+2SciMP317g6IouLgLV8OZYb5zOOvqMg7qRJF77zQUWQ6KnPV171oN+93ffAWKxbjaDN6RhokYqnK23tJgJP1w1wdWCeJYQycSfhDZdjQaznwgly6Nj6ORJGOLwdiDaQkXeb7E+MqA8o2pNrWGuKkLULsp0H/Yvml6S7/eHkdy8sECzz4euCOSBDWxJdHwXDHeRpElKuDnMItvhmGZhlTmM8ldP+zxreDyClBLAwQUAAAACABTs4xd1u3WTEUBAAC2AgAADQAAAHhsL3N0eWxlcy54bWylkk1rwzAMhu/7Fcb31U1hY4zEPQwKu+zSDnZ1Eycx2HKw1dLs10+O0y8Y7LCTpNfSI8l2uT45y446ROOh4sViyZmG2jcGuop/7jaPL5xFVNAo60FXfNSRr+VDGXG0ettrjYwIECveIw6vQsS6107FhR800Enrg1NIYehEHIJWTUxFzorVcvksnDLAZdl6wMhqfwCkIWZBlvGbHZUlpeBClqCczvGbsmYfTBJFzpxMpDpj7QW04lmQ5aAQdYANBWz2d+NA6wAtlTFT3h/ZXVBjsXq6KZgM9d370NAl3q6QJVla3SIVBNP1yaIfRDpE9I6cxqjOg7IJea6YHcLW2tptuumv9o59ahkc3Mbhe1NxerK0/dmlgWY3Y3KQ+Le0zP43lp3ae/4FPTW6o19Ull6y4h/pa9grgu0PxqKBXwYmprj+OPkDUEsDBBQAAAAIAFOzjF1p65FhiwEAACADAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDEueG1sjVLZTsMwEHznK6xVhUCIOgelUJKglIpDogJxvbvJ5hCJHdmmhb/HTiDqwQNvO+Pd2RnbweVnXZElSlUKHoI7dIAgT0Ra8jyE15fr4zMgSjOeskpwDOELFVxGe8FKyHdVIGpiBLgKodC6mVCqkgJrpoaiQW5OMiFrpg2UOVWNRJa2Q3VFPcc5pTUrOURBWtbIrQMiMQshdidTH2gUtL1vJa7UWk3s6oUQ7xbcpSEYy5otnrHCRKPBrh2lO7PXrZVHSVLM2Eeln8TqFsu80GZi1G+bMc2iQIoVkVYpChJbxLZaRm5Al0Y6+WGnHettsleWzYiRVQWTmEIX6sqdzDxzl2UIY4ieX+cHA5MzHriHR4PpwDuC+Bz2Wd1c3D/cuM5B7B4GNLPy/qb8bEe+k6SbvdRE6HN4fQ4P/pCcduzJVg7vX4s6U//r3TDl96b8dv1oy1THnm4N07VXaliOcybzkitSYWa2O8Oxue7uUdtai6atRkAWQmtR/6LCfEWUFvlAMiH0L7B/p//c0TdQSwECFAAUAAAACABTs4xdVjlPRyIBAAAaAwAAEwAAAAAAAAAAAAAAgAEAAAAAW0NvbnRlbnRfVHlwZXNdLnhtbFBLAQIUABQAAAAIAFOzjF0Rd5ph2AAAALkBAAALAAAAAAAAAAAAAACAAVMBAABfcmVscy8ucmVsc1BLAQIUABQAAAAIAFOzjF2L5j73MQEAAEkCAAARAAAAAAAAAAAAAACAAVQCAABkb2NQcm9wcy9jb3JlLnhtbFBLAQIUABQAAAAIAFOzjF3p3rsPuwAAABcBAAAPAAAAAAAAAAAAAACAAbQDAAB4bC93b3JrYm9vay54bWxQSwECFAAUAAAACABTs4xd4EKWiscAAACoAQAAGgAAAAAAAAAAAAAAgAGcBAAAeGwvX3JlbHMvd29ya2Jvb2sueG1sLnJlbHNQSwECFAAUAAAACABTs4xd1u3WTEUBAAC2AgAADQAAAAAAAAAAAAAAgAGbBQAAeGwvc3R5bGVzLnhtbFBLAQIUABQAAAAIAFOzjF1p65FhiwEAACADAAAYAAAAAAAAAAAAAACAAQsHAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWxQSwUGAAAAAAcABwC/AQAAzAgAAAAA", "base64");
    const wb = await xlsx.read(bytes, { formulas: true });
    const rows = wb.sheets[0].rows;
    assert.equal(rows[0][2].f, 'SUM($A1:A$1)+$B$2+"A9"&LOG10(A1)');
    assert.equal(rows[0][3].f, 'SUM($A1:B$1)+$B$2+"A9"&LOG10(B1)');
    assert.equal(rows[1][2].f, 'SUM($A2:A$1)+$B$2+"A9"&LOG10(A2)');
    assert.equal(rows[1][3].f, 'SUM($A2:B$1)+$B$2+"A9"&LOG10(B2)');
  });
});

describe("image dimension guards", () => {
  it("rejects dimension claims beyond the pixel cap in PNG/GIF/JPEG", () => {
    const chunk = (type, data) => {
      const body = Buffer.concat([Buffer.from(type), data]);
      const len = Buffer.alloc(4);
      len.writeUInt32BE(data.length);
      const c = Buffer.alloc(4);
      c.writeUInt32BE(ol.zip.crc32(body) >>> 0);
      return Buffer.concat([len, body, c]);
    };
    const ihdr = Buffer.alloc(13);
    ihdr.writeUInt32BE(70000, 0);
    ihdr.writeUInt32BE(70000, 4);
    ihdr[8] = 8;
    ihdr[9] = 6;
    const png = Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", ihdr),
      chunk("IEND", Buffer.alloc(0)),
    ]);
    assert.throws(() => ol.png.decode(png), /image too large/);

    const gif = Buffer.alloc(13);
    Buffer.from("GIF89a").copy(gif, 0);
    gif.writeUInt16LE(65535, 6);
    gif.writeUInt16LE(65535, 8);
    assert.throws(() => ol.gif.decode(gif), /image too large/);

    const small = Buffer.from(
      "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAIBAQEBAQIBAQECAgICAgQDAgICAgUEBAMEBgUGBgYFBgYGBwkIBgcJBwYGCAsICQoKCgoKBggLDAsKDAkKCgr/wAALCAAQABAREA/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIBAwMCBAMDFQEAAgEDAwIEAAURBgaBiMRCXxBxQqJRkaGx0fAnMzJUMXGRo9KS4vMhcWGRv9ZGRDaGRkMUhYYmRjYShkZTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/9oACAEBAAA/APz/AP8Ahxf/ANXR/wDlk/8A3bR/w4v/AOro/wDyyf8A7tr9/v8Ahxn/ANXRf+WT/wDdtH/DjP8A6ui/8sn/AO7a/9k=",
      "base64"
    );
    const sof = small.indexOf(Buffer.from([0xff, 0xc0]));
    small.writeUInt16BE(60000, sof + 5);
    small.writeUInt16BE(60000, sof + 7);
    assert.throws(() => ol.jpeg.decode(small), /image too large/);
  });
});

describe("bmp decoding (pure JS)", () => {
  // PIL-generated fixtures: 24bpp gradient 37x23 (odd width exercises
  // row padding) and 32bpp 20x13 whose alpha bytes must read as opaque.
  const BMP24_B64 = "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";
  const BMP32_B64 = "Qk1GBAAAAAAAADYAAAAoAAAAFAAAAA0AAAABACAAAAAAABAEAADEDgAAxA4AAAAAAAAAAAAAJIQAyCeEB8cqhA7GLYQVxTCEHMQzhCPDNoQqwjmEMcE8hDjAP4Q/v0KERr5FhE29SIRUvEuEW7tOhGK6UYRpuVSEcLhXhHe3WoR+tl2EhbUheQDIJHkHxyd5DsYqeRXFLXkcxDB5I8MzeSrCNnkxwTl5OMA8eT+/P3lGvkJ5Tb1FeVS8SHlbu0t5YrpOeWm5UXlwuFR5d7dXeX62WnmFtR5uAMghbgfHJG4OxiduFcUqbhzELW4jwzBuKsIzbjHBNm44wDluP788bka+P25NvUJuVLxFblu7SG5iuktuablObnC4UW53t1RufrZXboW1G2MAyB5jB8chYw7GJGMVxSdjHMQqYyPDLWMqwjBjMcEzYzjANmM/vzljRr48Y029P2NUvEJjW7tFY2K6SGNpuUtjcLhOY3e3UWN+tlRjhbUYWADIG1gHxx5YDsYhWBXFJFgcxCdYI8MqWCrCLVgxwTBYOMAzWD+/NlhGvjlYTb08WFS8P1hbu0JYYrpFWGm5SFhwuEtYd7dOWH62UViFtRVNAMgYTQfHG00Oxh5NFcUhTRzEJE0jwydNKsIqTTHBLU04wDBNP78zTUa+Nk1NvTlNVLw8TVu7P01iukJNablFTXC4SE13t0tNfrZOTYW1EkIAyBVCB8cYQg7GG0IVxR5CHMQhQiPDJEIqwidCMcEqQjjALUI/vzBCRr4zQk29NkJUvDlCW7s8QmK6P0JpuUJCcLhFQne3SEJ+tktChbUPNwDIEjcHxxU3DsYYNxXFGzccxB43I8MhNyrCJDcxwSc3OMAqNz+/LTdGvjA3Tb0zN1S8Njdbuzk3Yro8N2m5PzdwuEI3d7dFN362SDeFtQwsAMgPLAfHEiwOxhUsFcUYLBzEGywjwx4sKsIhLDHBJCw4wCcsP78qLEa+LSxNvTAsVLwzLFu7Nixiujksabk8LHC4Pyx3t0IsfrZFLIW1CSEAyAwhB8cPIQ7GEiEVxRUhHMQYISPDGyEqwh4hMcEhITjAJCE/vychRr4qIU29LSFUvDAhW7szIWK6NiFpuTkhcLg8IXe3PyF+tkIhhbUGFgDICRYHxwwWDsYPFhXFEhYcxBUWI8MYFirCGxYxwR4WOMAhFj+/JBZGvicWTb0qFlS8LRZbuzAWYrozFmm5NhZwuDkWd7c8Fn62PxaFtQMLAMgGCwfHCQsOxgwLFcUPCxzEEgsjwxULKsIYCzHBGws4wB4LP78hC0a+JAtNvScLVLwqC1u7LQtiujALabkzC3C4Ngt3tzkLfrY8C4W1AAAAyAMAB8cGAA7GCQAVxQwAHMQPACPDEgAqwhUAMcEYADjAGwA/vx4ARr4hAE29JABUvCcAW7sqAGK6LQBpuTAAcLgzAHe3NgB+tjkAhbU=";

  it("decodes 24bpp and 32bpp BMPs exactly like PIL", async () => {
    const img24 = ol.bmp.decode(Buffer.from(BMP24_B64, "base64"));
    assert.equal(img24.width, 37);
    const px24 = (x, y) => {
      const o = (y * 37 + x) * 4;
      return [img24.data[o], img24.data[o + 1], img24.data[o + 2], img24.data[o + 3]];
    };
    assert.deepEqual(px24(0, 0), [0, 0, 0, 255]);
    assert.deepEqual(px24(36, 22), [(36 * 7) % 256, (22 * 11) % 256, ((36 + 22) * 3) % 256, 255]);

    const img32 = ol.bmp.decode(Buffer.from(BMP32_B64, "base64"));
    const o = (3 * 20 + 5) * 4;
    assert.deepEqual(
      [img32.data[o], img32.data[o + 1], img32.data[o + 2], img32.data[o + 3]],
      [(5 * 7) % 256, (3 * 11) % 256, ((5 + 3) * 3) % 256, 255]
    );

    const viaDecode = await ol.image.decode(Buffer.from(BMP24_B64, "base64"));
    assert.equal(viaDecode.format, "bmp");
    assert.throws(() => ol.bmp.decode(Buffer.from(BMP24_B64, "base64").subarray(0, 60)), /bmp\.decode:/);
  });
});

describe("jpeg encoding (pure JS)", () => {
  function gradientImage(w, h) {
    const data = new Uint8Array(w * h * 4);
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const o = (y * w + x) * 4;
        data[o] = (x * 7) % 256;
        data[o + 1] = (y * 11) % 256;
        data[o + 2] = ((x + y) * 3) % 256;
        data[o + 3] = 255;
      }
    }
    return { width: w, height: h, data };
  }

  function meanAbsDiff(a, b) {
    let s = 0;
    for (let i = 0; i < a.length; i += 4) {
      for (let c = 0; c < 3; c++) s += Math.abs(a[i + c] - b[i + c]);
    }
    return s / (a.length / 4) / 3;
  }

  it("round-trips through the pure-JS decoder at high quality", () => {
    const src = gradientImage(63, 41); // odd sizes exercise edge replication
    for (const opts of [{ quality: 95, subsampling: "4:4:4" }, { quality: 92 }]) {
      const jpg = ol.jpeg.encode(src, opts);
      assert.equal(jpg[0], 0xff);
      assert.equal(jpg[1], 0xd8);
      const back = ol.jpeg.decode(jpg);
      assert.equal(back.width, 63);
      assert.equal(back.height, 41);
      assert.ok(meanAbsDiff(src.data, back.data) < (opts.subsampling ? 2 : 8), JSON.stringify(opts));
    }
  });

  it("routes through image.encode/image.convert in Node", async () => {
    const src = gradientImage(20, 12);
    const jpg = await ol.image.encode(src, { format: "jpg", quality: 0.9 });
    assert.equal(jpg[0], 0xff);
    assert.equal(jpg[1], 0xd8);
    const back = await ol.image.decode(jpg);
    assert.equal(back.format, "jpg");
    const png = await ol.image.convert(jpg, { to: "png" });
    assert.equal(png[0], 0x89);
  });

  it("rejects mismatched pixel buffer lengths", () => {
    assert.throws(
      () => ol.jpeg.encode({ width: 4, height: 4, data: new Uint8Array(8) }),
      /expected 64 RGBA bytes/
    );
  });
});

describe("ods namespace URIs", () => {
  it("writes standardized ODF namespace URIs (namespace-aware readers require them)", async () => {
    const bytes = await ol.ods.write({ sheets: [{ name: "S", rows: [["a", "b"]] }] });
    const files = ol.zip.read(bytes).files;
    const content = new TextDecoder().decode(files.get("content.xml"));
    assert.match(content, /xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1\.0"/);
    assert.match(content, /xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1\.0"/);
    assert.doesNotMatch(content, /urn:oasis\.opendocument:ns:/);
    const manifest = new TextDecoder().decode(files.get("META-INF/manifest.xml"));
    assert.match(manifest, /urn:oasis:names:tc:opendocument:xmlns:manifest:1\.0/);
  });
});

describe("pdf form fields", () => {
  it("extracts AcroForm field names, types and values", async () => {
    const pdfText =
      "%PDF-1.4\n" +
      "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 6 0 R 7 0 R 8 0 R] >> >>\nendobj\n" +
      "2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
      "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n" +
      "5 0 obj\n<< /FT /Tx /T (fullName) /V (Ada Lovelace) >>\nendobj\n" +
      "6 0 obj\n<< /FT /Btn /T (agree) /V /Yes >>\nendobj\n" +
      "7 0 obj\n<< /FT /Tx /T (age) /V 36 >>\nendobj\n" +
      "8 0 obj\n<< /FT /Ch /T (tags) /V [(one) (two)] >>\nendobj\n" +
      "trailer\n<< /Size 9 /Root 1 0 R >>\nstartxref\n0\n%%EOF\n";
    const doc = await pdf.read(Buffer.from(pdfText, "latin1"));
    assert.deepEqual(doc.fields, [
      { object: 5, name: "fullName", type: "Tx", value: "Ada Lovelace" },
      { object: 6, name: "agree", type: "Btn", value: "Yes" },
      { object: 7, name: "age", type: "Tx", value: 36 },
      { object: 8, name: "tags", type: "Ch", value: ["one", "two"] },
    ]);
    const plain = await pdf.read(pdf.write(["no forms"]));
    assert.deepEqual(plain.fields, []);
  });
});
