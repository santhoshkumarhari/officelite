import { describe, it } from "node:test";
import assert from "node:assert/strict";
import * as ol from "../dist/index.js";

function fakePng(width = 4, height = 2) {
  const bytes = new Uint8Array(33);
  bytes.set([137, 80, 78, 71, 13, 10, 26, 10], 0);
  bytes.set([0, 0, 0, 13], 8);
  bytes.set([73, 72, 68, 82], 12); // IHDR
  bytes.set([(width >>> 24) & 255, (width >>> 16) & 255, (width >>> 8) & 255, width & 255], 16);
  bytes.set([(height >>> 24) & 255, (height >>> 16) & 255, (height >>> 8) & 255, height & 255], 20);
  return bytes;
}

describe("xlsx write parity (comments/images)", () => {
  it("round-trips comments", async () => {
    const buf = ol.xlsx.write({
      sheets: [
        {
          name: "S",
          rows: [
            ["a", "b"],
            [1, 2],
          ],
          comments: [{ ref: "B2", author: "Ada", text: "Check\nthis" }],
        },
      ],
    });
    const { names, files } = ol.zipRead(buf);
    assert.ok(names.includes("xl/comments1.xml"));
    assert.ok(names.includes("xl/drawings/vmlDrawing1.vml"));
    assert.ok(files.get("xl/drawings/vmlDrawing1.vml"));
    const wb = await ol.xlsx.read(buf);
    assert.deepEqual(wb.sheets[0].comments, [{ ref: "B2", author: "Ada", text: "Check\nthis" }]);
  });

  it("round-trips images with anchor and intrinsic size", async () => {
    const png = fakePng(4, 2);
    const buf = ol.xlsx.write({
      sheets: [
        {
          name: "S",
          rows: [["a"]],
          images: [{ data: png, anchor: "C3" }],
        },
      ],
    });
    const drawing = ol.zipRead(buf).files.get("xl/drawings/drawing1.xml");
    const drawingText = new TextDecoder().decode(drawing);
    assert.ok(drawingText.includes('cx="38100"'), drawingText); // 4px * 9525 EMU
    assert.ok(drawingText.includes('cy="19050"'), drawingText); // 2px * 9525 EMU
    const wb = await ol.xlsx.read(buf);
    const [img] = wb.sheets[0].images;
    assert.equal(img.name, "image1.png");
    assert.equal(img.col, 3);
    assert.equal(img.row, 3);
    assert.deepEqual([...img.data], [...png]);
  });

  it("rejects unsupported image bytes and bad anchors", () => {
    assert.throws(
      () =>
        ol.xlsx.write({
          sheets: [{ rows: [], images: [{ data: new Uint8Array([1, 2, 3]) }] }],
        }),
      /unsupported image/
    );
    assert.throws(
      () =>
        ol.xlsx.write({
          sheets: [{ rows: [], images: [{ data: fakePng(), anchor: "not-a-cell" }] }],
        }),
      /invalid image anchor/
    );
  });
});

describe("docx write parity (headers/footers)", () => {
  it("round-trips string header and blocks footer", async () => {
    const buf = ol.docx.write(
      { blocks: ["Body"] },
      {
        headers: "Confidential\nDraft",
        footers: [{ blocks: [{ text: "Page footer", bold: true }] }],
      }
    );
    const docXml = new TextDecoder().decode(ol.zipRead(buf).files.get("word/document.xml"));
    assert.ok(docXml.indexOf("headerReference") < docXml.indexOf("pgSz"), docXml);
    assert.ok(docXml.indexOf("footerReference") < docXml.indexOf("pgSz"), docXml);
    const doc = await ol.docx.read(buf);
    assert.deepEqual(doc.headers, ["Confidential\nDraft"]);
    assert.deepEqual(doc.footers, ["Page footer"]);
    assert.equal(doc.text, "Body");
  });

  it("writes one header part per string-array entry", async () => {
    const buf = ol.docx.write({ blocks: ["Body"] }, { headers: ["One", "Two"] });
    const doc = await ol.docx.read(buf);
    assert.deepEqual(doc.headers, ["One", "Two"]);
  });
});

describe("lazy iterable rows", () => {
  it("csv.stringify consumes a generator of objects", () => {
    function* gen() {
      yield { a: 1, b: 2 };
      yield { a: 3, b: 4 };
    }
    assert.equal(ol.csv.stringify(gen()), "a,b\r\n1,2\r\n3,4");
  });

  it("csv.stringify consumes a generator of arrays", () => {
    function* gen() {
      yield ["x", "y"];
      yield [1, 2];
    }
    assert.equal(ol.csv.stringify(gen()), "x,y\r\n1,2");
  });

  it("xlsx.write accepts a sync generator of rows", async () => {
    function* gen() {
      yield ["Name", "Score"];
      yield ["Ada", 98];
      yield ["Bob", 41];
    }
    const wb = await ol.xlsx.read(ol.xlsx.write(gen()));
    assert.deepEqual(wb.sheets[0].rows, [
      ["Name", "Score"],
      ["Ada", 98],
      ["Bob", 41],
    ]);
  });

  it("xlsx.write accepts a generator of objects", async () => {
    function* gen() {
      yield { Name: "Ada", Score: 98 };
    }
    const wb = await ol.xlsx.read(ol.xlsx.write({ rows: gen() }), { asObjects: true });
    assert.deepEqual(wb.sheets[0].data, [{ Name: "Ada", Score: 98 }]);
  });

  it("xlsx.writeAsync consumes an async generator in a sheet", async () => {
    async function* gen() {
      yield ["a", "b"];
      yield [1, 2];
    }
    const buf = await ol.xlsx.writeAsync({ sheets: [{ name: "S", rows: gen() }] });
    const wb = await ol.xlsx.read(buf);
    assert.deepEqual(wb.sheets[0].rows, [
      ["a", "b"],
      [1, 2],
    ]);
  });

  it("xlsx.writeAsync accepts a top-level async iterable", async () => {
    async function* gen() {
      yield { Name: "Ada" };
    }
    const buf = await ol.xlsx.writeAsync(gen());
    const wb = await ol.xlsx.read(buf, { asObjects: true });
    assert.deepEqual(wb.sheets[0].data, [{ Name: "Ada" }]);
  });
});
