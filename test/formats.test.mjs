import { describe, it } from "node:test";
import assert from "node:assert/strict";
import {
  csv,
  xlsx,
  docx,
  pptx,
  pdf,
  png,
  svg,
  image,
  xml,
} from "../dist/index.js";

describe("csv", () => {
  it("parses quoted fields, embedded newlines, and delimiters", () => {
    assert.deepEqual(csv.parse('a,b,c\n1,"x,y",3\n'), [
      ["a", "b", "c"],
      ["1", "x,y", "3"],
    ]);
    assert.deepEqual(csv.parse('a;b\n"multi\nline";2\n'), [
      ["a", "b"],
      ["multi\nline", "2"],
    ]);
    assert.deepEqual(csv.parse("a\tb\n1\t2"), [
      ["a", "b"],
      ["1", "2"],
    ]);
  });

  it("handles BOM, headers, and dynamic typing", () => {
    assert.deepEqual(csv.parse("\ufeffname,age\nAda,36\n", { header: true }), [
      { name: "Ada", age: "36" },
    ]);
    assert.deepEqual(csv.parse('"é",true,1.5\n', { dynamicTyping: true }), [["é", true, 1.5]]);
  });

  it("stringifies objects with union headers and quotes safely", () => {
    assert.equal(csv.stringify([{ a: 1 }, { a: 2, b: 9 }]), "a,b\r\n1,\r\n2,9");
    assert.deepEqual(csv.parse(csv.stringify([["x", "y z"], ['"q"', "line\nbreak"]])), [
      ["x", "y z"],
      ['"q"', "line\nbreak"],
    ]);
  });
});

describe("xlsx", () => {
  it("round-trips arrays of arrays", async () => {
    const buf = xlsx.write(
      [
        ["Name", "Score", "Pass"],
        ["Ada <Lovelace> & Co", 36.5, true],
        ["Bob", 42, false],
      ],
      { sheetName: "People" }
    );
    const wb = await xlsx.read(buf);
    assert.deepEqual(wb.sheetNames, ["People"]);
    assert.deepEqual(wb.sheets[0].rows, [
      ["Name", "Score", "Pass"],
      ["Ada <Lovelace> & Co", 36.5, true],
      ["Bob", 42, false],
    ]);
  });

  it("round-trips objects with headers", async () => {
    const buf = xlsx.write([
      { Name: "Ada", Age: 36 },
      { Name: "Bob", Age: 41 },
    ]);
    const wb = await xlsx.read(buf, { asObjects: true });
    assert.deepEqual(wb.sheets[0].data, [
      { Name: "Ada", Age: 36 },
      { Name: "Bob", Age: 41 },
    ]);
  });

  it("supports multiple sheets, freeze panes, merges, widths, filters", async () => {
    const buf = xlsx.write(
      {
        sheets: [
          {
            name: "Data",
            rows: [
              ["a", "b", "c"],
              [1, 2, 3],
            ],
            freeze: "B2",
            merges: ["A1:C1"],
            autoFilter: true,
            columnWidths: [20, 10],
          },
          { name: "Other", rows: [["x"]], state: "hidden" },
        ],
      },
      { creator: "Tests", title: "T" }
    );
    const wb = await xlsx.read(buf);
    assert.deepEqual(wb.sheetNames, ["Data", "Other"]);
    assert.deepEqual(wb.sheets[0].merges, ["A1:C1"]);
    assert.equal(wb.sheets[0].freeze.row, 2);
    assert.equal(wb.sheets[0].freeze.col, 2);
    assert.equal(wb.props.creator, "Tests");
    assert.equal(wb.sheets[0].columns[0].width, 20);
  });

  it("handles dates, formulas, and named/custom styles", async () => {
    const buf = xlsx.write([
      ["When", "Total", "Price"],
      [new Date(Date.UTC(2024, 0, 15)), { v: 3, f: "SUM(A2:A2)" }, { v: 12.5, s: "currency" }],
    ]);
    const wb = await xlsx.read(buf, { formulas: true });
    const row = wb.sheets[0].rows[1];
    assert.ok(row[0] instanceof Date && row[0].toISOString().startsWith("2024-01-15"));
    assert.equal(row[1].f, "SUM(A2:A2)");
    assert.equal(row[1].v, 3);
    assert.equal(row[2], 12.5);

    const custom = xlsx.write([{ A: 1 }], {
      styles: { header: { font: { bold: true, color: "FF0000" }, fill: { fg: "FFFF00" } } },
    });
    const wb2 = await xlsx.read(custom);
    assert.deepEqual(wb2.sheets[0].rows, [["A"], [1]]);
  });

  it("selects sheets by name and rejects unknown sheets", async () => {
    const buf = xlsx.write({
      sheets: [
        { name: "One", rows: [[1]] },
        { name: "Two", rows: [[2]] },
      ],
    });
    const wb = await xlsx.read(buf, { sheet: "Two" });
    assert.equal(wb.sheets[0].name, "Two");
    await assert.rejects(() => xlsx.read(buf, { sheet: "Missing" }), /not found/);
  });

  it("allows raw part overrides via onBeforeWrite", async () => {
    const buf = xlsx.write([["x"]], {
      onBeforeWrite(parts) {
        parts["docProps/custom.xml"] = "<custom/>";
      },
    });
    const { zipRead } = await import("../dist/index.js");
    const { names } = zipRead(buf);
    assert.ok(names.includes("docProps/custom.xml"));
  });
});

describe("docx", () => {
  const source = [
    { heading: 1, text: "Quarterly Report" },
    "Revenue grew this quarter.",
    { list: ["Fast", "Reliable"] },
    { table: { rows: [["Item", "Qty"], ["Widgets", 42]], header: true } },
  ];

  it("round-trips blocks, lists, and tables", async () => {
    const buf = docx.write(source);
    const doc = await docx.read(buf);
    assert.ok(doc.text.includes("Quarterly Report"));
    assert.ok(doc.text.includes("Revenue grew"));
    assert.ok(doc.blocks.some((b) => b.type === "table"));
    assert.ok(doc.blocks.some((b) => b.type === "paragraph" && b.list));
  });

  it("converts to HTML, Markdown, and text", async () => {
    const buf = docx.write(source);
    const html = await docx.toHtml(buf);
    assert.ok(html.includes("<h1>") && html.includes("Quarterly Report"));
    assert.ok(html.includes("<ul>"));
    const md = await docx.toMarkdown(buf);
    assert.ok(md.includes("# Quarterly Report"));
    assert.ok(md.includes("| Item | Qty |"));
    assert.ok(md.includes("- Fast"));
    const text = await docx.toText(buf);
    assert.ok(text.includes("Widgets\t42"));
  });

  it("honours styleMap overrides in HTML output", async () => {
    const buf = docx.write(source);
    const html = await docx.toHtml(buf, { styleMap: { Heading1: "h2" } });
    assert.ok(html.includes("<h2>Quarterly Report</h2>"));
  });
});

describe("pptx", () => {
  it("round-trips titles, bullets, shapes, and tables", async () => {
    const buf = pptx.write([
      { title: "Hello Deck", bullets: ["one", "two"] },
      {
        shapes: [{ type: "rect", x: 1, y: 1, w: 3, h: 1.5, text: "Box", fill: "4472C4" }],
        table: { rows: [["A", "B"], ["1", "2"]] },
      },
    ]);
    const pres = await pptx.read(buf);
    assert.equal(pres.slideCount, 2);
    assert.ok(pres.slides[0].texts.join(" ").includes("Hello Deck"));
    assert.ok(pres.slides[0].texts.join(" ").includes("one"));
    assert.ok(pres.slides[1].texts.join(" ").includes("Box"));
    assert.deepEqual(pres.slides[1].tables[0], [["A", "B"], ["1", "2"]]);
    assert.ok((await pptx.toText(buf)).includes("Slide 1"));
  });

  it("embeds image shapes as media parts", async () => {
    const pixelData = new Uint8Array(2 * 2 * 4).fill(255);
    const pngBytes = png.encode({ width: 2, height: 2, data: pixelData });
    const buf = pptx.write([
      { title: "Images", shapes: [{ type: "image", x: 1, y: 1, w: 1, h: 1, data: pngBytes }] },
    ]);
    const { zipRead } = await import("../dist/index.js");
    const { names } = zipRead(buf);
    assert.ok(names.some((n) => n.startsWith("ppt/media/image")));
    const pres = await pptx.read(buf);
    assert.equal(pres.slideCount, 1);
  });
});

describe("pdf", () => {
  it("writes and extracts text (plain and compressed)", async () => {
    const plain = pdf.write(["Hello PDF", "Line two"], { title: "Smoke" });
    assert.ok(new TextDecoder().decode(plain.subarray(0, 5)).includes("%PDF"));
    const doc = await pdf.read(plain);
    assert.ok(doc.text.includes("Hello PDF"));
    assert.ok(doc.text.includes("Line two"));

    const compressed = pdf.write("Compressed page text here", { compress: true });
    const doc2 = await pdf.read(compressed);
    assert.ok(doc2.text.includes("Compressed page"));
  });

  it("wraps long lines and paginates", async () => {
    const longLine = "word ".repeat(80).trim();
    const buf = pdf.write([longLine]);
    const doc = await pdf.read(buf);
    assert.ok(doc.text.includes("word word"));
  });
});

describe("image", () => {
  it("round-trips PNG pixels exactly", () => {
    const w = 16;
    const h = 8;
    const data = new Uint8Array(w * h * 4);
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const i = (y * w + x) * 4;
        data[i] = x * 16;
        data[i + 1] = y * 32;
        data[i + 2] = 128;
        data[i + 3] = 255;
      }
    }
    const encoded = png.encode({ width: w, height: h, data });
    const decoded = png.decode(encoded);
    assert.equal(decoded.width, w);
    assert.equal(decoded.height, h);
    assert.deepEqual(decoded.data, data);
  });

  it("sniffs dimensions and converts PNG to SVG", async () => {
    const encoded = png.encode({
      width: 4,
      height: 2,
      data: new Uint8Array(4 * 2 * 4).fill(200),
    });
    const info = image.info(encoded);
    assert.equal(info.format, "png");
    assert.equal(info.width, 4);
    const asSvg = await image.convert(encoded, { to: "svg" });
    assert.ok(typeof asSvg === "string" && asSvg.includes("data:image/png"));
  });

  it("builds and parses SVG tables", () => {
    const text = svg.table([
      ["A", "B"],
      [1, 2],
    ]);
    assert.ok(text.includes("<svg"));
    const info = svg.parse(text);
    assert.ok(info.width > 0);
    assert.deepEqual(info.texts, ["A", "B", "1", "2"]);
  });

  it("resizes down preserving aspect ratio", () => {
    const resized = image.resize(
      { width: 100, height: 50, data: new Uint8Array(100 * 50 * 4) },
      10,
      undefined
    );
    assert.equal(resized.width, 10);
    assert.equal(resized.height, 5);
  });
});

describe("xml", () => {
  it("serialises rows and parses them back to a tree", () => {
    const text = xml.stringify([{ name: "Ada", age: 36 }], {
      rootTag: "people",
      rowTag: "person",
    });
    assert.ok(text.includes("<person>"));
    assert.ok(text.includes("<name>Ada</name>"));
    const node = xml.parse(text);
    assert.equal(node.local, "people");
    assert.equal(node.children[0].local, "person");
  });
});
