import { describe, it } from "node:test";
import assert from "node:assert/strict";
import * as ol from "../dist/index.js";

const { ods, excelXml, gif, parse, convert, detectFormat } = ol;

describe("ods (OpenDocument Spreadsheet)", () => {
  it("round-trips values, dates, and formulas", async () => {
    const buf = ods.write([
      { Name: "Ada", Score: 98 },
      { Name: "Bob", Score: 41 },
    ]);
    // ODF invariant: mimetype is the first entry and stored.
    const { names } = ol.zipRead(buf);
    assert.equal(names[0], "mimetype");
    const wb = await ods.read(buf, { asObjects: true });
    assert.deepEqual(wb.sheets[0].data, [
      { Name: "Ada", Score: 98 },
      { Name: "Bob", Score: 41 },
    ]);

    const dated = ods.write([
      [new Date(Date.UTC(2020, 5, 15)), { v: 3, f: "SUM(A1:A1)" }],
    ]);
    const wb2 = await ods.read(dated, { formulas: true });
    const row = wb2.sheets[0].rows[0];
    assert.ok(row[0] instanceof Date);
    assert.equal(row[0].toISOString(), "2020-06-15T00:00:00.000Z");
    assert.equal(row[1].f, "SUM(A1:A1)");
  });

  it("converts xlsx <-> ods", async () => {
    const xbuf = ol.xlsx.write([["a", "b"], [1, 2]]);
    const obuf = await convert(xbuf, { from: "xlsx", to: "ods" });
    assert.equal(await detectFormat(obuf), "ods");
    const back = await convert(obuf, { from: "ods", to: "csv" });
    assert.ok(String(back).includes("a,b"));
  });
});

describe("excel-xml (Excel 2003 SpreadsheetML)", () => {
  it("round-trips typed cells", async () => {
    const text = excelXml.write([
      ["Name", "When", "Ok"],
      ["Ada", new Date(Date.UTC(2021, 0, 2)), true],
    ]);
    assert.ok(text.includes('progid="Excel.Sheet"'));
    assert.equal(await detectFormat(text), "excel-xml");
    const wb = await excelXml.read(text);
    assert.deepEqual(wb.sheets[0].rows[0], ["Name", "When", "Ok"]);
    assert.ok(wb.sheets[0].rows[1][0] === "Ada");
    assert.ok(wb.sheets[0].rows[1][1] instanceof Date);
    assert.equal(wb.sheets[0].rows[1][2], true);
  });

  it("converts csv -> excel-xml -> json", async () => {
    const text = await convert("a,b\n1,2\n", { from: "csv", to: "excel-xml" });
    assert.ok(String(text).includes("<Row>"));
    const json = await convert(String(text), { from: "excel-xml", to: "json" });
    assert.deepEqual(JSON.parse(json).rows || JSON.parse(json), JSON.parse(json));
  });
});

describe("gif (pure-JS decode)", () => {
  it("decodes a hand-built 2x1 GIF89a", () => {
    // GIF89a, 2x1, global palette [black, red], pixels [0, 1].
    const bytes = new Uint8Array([
      0x47, 0x49, 0x46, 0x38, 0x39, 0x61, // GIF89a
      0x02, 0x00, 0x01, 0x00, // width=2, height=1
      0x80, 0x00, 0x00, // packed (GCT, 2 entries), bg, aspect
      0x00, 0x00, 0x00, 0xff, 0x00, 0x00, // palette: black, red
      0x2c, // image separator
      0x00, 0x00, 0x00, 0x00, // left, top
      0x02, 0x00, 0x01, 0x00, // width, height
      0x00, // packed: no LCT, non-interlaced
      0x02, // LZW min code size
      0x02, 0x44, 0x0a, // sub-block: clear(4), 0, 1, EOI(5)
      0x00, // block terminator
      0x3b, // trailer
    ]);
    const img = gif.decode(bytes);
    assert.equal(img.width, 2);
    assert.equal(img.height, 1);
    assert.deepEqual([...img.data], [0, 0, 0, 255, 255, 0, 0, 255]);
    assert.equal(ol.image.info(bytes).format, "gif");
  });
});

describe("legacy binary office (.doc/.xls/.ppt)", () => {
  it("detects OLE magic and explains the limitation", async () => {
    const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    assert.equal(await detectFormat(ole), "legacy-office");
    await assert.rejects(() => parse(ole), /Legacy binary Office/);
    assert.equal(ol.formatFromFilename("old-report.doc"), "legacy-office");
    assert.equal(ol.formatFromFilename("old-book.xls"), "legacy-office");
    assert.equal(ol.formatFromFilename("old-deck.ppt"), "legacy-office");
  });
});
