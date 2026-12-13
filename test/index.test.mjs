import { describe, it } from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { join } from "node:path";
import * as ol from "../dist/index.js";

const { parse, stringify, convert, detectFormat, xlsx, docx, pdf, png } = ol;

describe("detectFormat", () => {
  it("sniffs every format by magic/content", async () => {
    assert.equal(await detectFormat(xlsx.write([["a"]])), "xlsx");
    assert.equal(await detectFormat(docx.write(["hello"])), "docx");
    assert.equal(await detectFormat(ol.pptx.write([{ title: "t" }])), "pptx");
    assert.equal(await detectFormat(pdf.write("hi")), "pdf");
    assert.equal(
      await detectFormat(png.encode({ width: 1, height: 1, data: new Uint8Array([0, 0, 0, 255]) })),
      "png"
    );
    assert.equal(await detectFormat("a,b\n1,2"), "csv");
    assert.equal(await detectFormat('{"a":1}'), "json");
    assert.equal(await detectFormat("<root><a>1</a></root>"), "xml");
    assert.equal(await detectFormat(ol.compress.gzip(new Uint8Array([1, 2, 3]))), "gzip");
  });
});

describe("parse/stringify", () => {
  it("round-trips through the unified API with meta", async () => {
    const buf = await stringify([{ a: 1 }], { format: "xlsx" });
    const { format, data } = await parse(buf, { meta: true, asObjects: true });
    assert.equal(format, "xlsx");
    assert.deepEqual(data.sheets[0].data, [{ a: 1 }]);
  });

  it("throws clear errors for unknown formats", async () => {
    await assert.rejects(() => stringify([["x"]], { format: "nope" }), /unknown format/);
    await assert.rejects(() => parse("x", { format: "nope" }), /unknown format/);
  });
});

describe("convert", () => {
  it("csv <-> xlsx", async () => {
    const xbuf = await convert("name,age\nAda,36\nBob,41\n", { from: "csv", to: "xlsx" });
    const back = await convert(xbuf, { from: "xlsx", to: "csv", sheet: 0 });
    assert.ok(String(back).includes("name,age"));
    assert.ok(String(back).includes("Ada,36"));
  });

  it("xlsx -> json with objects", async () => {
    const xbuf = xlsx.write([
      { Name: "Ada", Age: 36 },
      { Name: "Bob", Age: 41 },
    ]);
    const json = await convert(xbuf, { to: "json", asObjects: true });
    assert.deepEqual(JSON.parse(json), [
      { Name: "Ada", Age: 36 },
      { Name: "Bob", Age: 41 },
    ]);
  });

  it("docx -> markdown/html/text/pdf", async () => {
    const dbuf = docx.write([
      { heading: 1, text: "Report" },
      { table: { rows: [["A", "B"], ["1", "2"]] } },
    ]);
    assert.ok(String(await convert(dbuf, { to: "md" })).includes("# Report"));
    assert.ok(String(await convert(dbuf, { to: "html" })).includes("<h1>Report</h1>"));
    assert.ok(String(await convert(dbuf, { to: "txt" })).includes("Report"));
    const pdfBuf = await convert(dbuf, { to: "pdf" });
    assert.ok(new TextDecoder().decode(pdfBuf.subarray(0, 5)).includes("%PDF"));
  });

  it("json -> docx table and csv -> pdf", async () => {
    const dbuf = await convert([{ a: 1, b: 2 }], { from: "json", to: "docx" }).catch(() => null);
    // convert() takes bytes/text input; use stringified JSON instead:
    const dbuf2 = await convert(JSON.stringify([{ a: 1, b: 2 }]), { from: "json", to: "docx" });
    const doc = await docx.read(dbuf2);
    assert.ok(doc.text.includes("a\tb") || doc.text.includes("1\t2"));
    void dbuf;

    const pdfBuf = await convert("hello,world\nfoo,bar\n", { from: "csv", to: "pdf" });
    const extracted = await pdf.read(pdfBuf);
    assert.ok(extracted.text.includes("hello"));
  });

  it("json -> xml -> json", async () => {
    const xmlText = await convert(JSON.stringify([{ name: "Ada" }]), { from: "json", to: "xml" });
    assert.ok(String(xmlText).includes("<name>Ada</name>"));
    const back = await convert(String(xmlText), { from: "xml", to: "json" });
    assert.ok(String(back).includes("Ada"));
  });

  it("png -> svg, and svg -> png requires a browser canvas in Node", async () => {
    const pngBytes = png.encode({
      width: 2,
      height: 2,
      data: new Uint8Array(16).fill(128),
    });
    const svgText = await convert(pngBytes, { from: "png", to: "svg" });
    assert.ok(String(svgText).includes("data:image/png"));
    await assert.rejects(
      () => convert(String(svgText), { from: "svg", to: "png" }),
      /browser|Canvas/
    );
  });
});

describe("configuration and plugins", () => {
  it("configure() supplies defaults (csv delimiter, xlsx creator)", async () => {
    ol.configure({ csv: { delimiter: ";" } });
    try {
      const rows = await parse("a;b\n1;2\n", { format: "csv" });
      assert.deepEqual(rows, [
        ["a", "b"],
        ["1", "2"],
      ]);
    } finally {
      ol.resetConfig();
    }
    ol.configure({ xlsx: { creator: "Configured" } });
    const buf = await stringify([["x"]], { format: "xlsx" });
    const wb = await xlsx.read(buf);
    assert.equal(wb.props.creator, "Configured");
  });

  it("resetConfig() clears configured defaults", async () => {
    ol.configure({ csv: { delimiter: ";" } });
    try {
      assert.equal(ol.getConfig().csv.delimiter, ";");
      assert.deepEqual(ol.resetConfig(), {});
      assert.deepEqual(ol.getConfig(), {});
      const rows = await parse("a,b\n1,2\n", { format: "csv" });
      assert.deepEqual(rows, [
        ["a", "b"],
        ["1", "2"],
      ]);
    } finally {
      ol.resetConfig();
    }
  });

  it("registers, uses, and unregisters a custom format", async () => {
    ol.registerFormat("upper", {
      parse: async (input) => String(input).toUpperCase(),
      stringify: (data) => String(data).toUpperCase(),
      extensions: ["upper"],
    });
    assert.ok(ol.listFormats().includes("upper"));
    assert.equal(await stringify("abc", { format: "upper" }), "ABC");
    ol.unregisterFormat("upper");
    assert.ok(!ol.listFormats().includes("upper"));
  });

  it("overrides a built-in format handler", async () => {
    const original = ol.getFormat("csv");
    ol.registerFormat("csv", {
      parse: async () => [["overridden"]],
      stringify: () => "overridden",
    });
    assert.deepEqual(await parse("a,b", { format: "csv" }), [["overridden"]]);
    ol.registerFormat("csv", original);
  });
});

describe("file save/read (Node)", () => {
  it("saves and re-reads an XLSX file from disk", async () => {
    const dir = await mkdtemp(join(process.cwd(), ".tmp-officelite-"));
    try {
      const path = join(dir, "data.xlsx");
      const buf = xlsx.write([{ a: 1 }]);
      await ol.save(path, buf);
      const onDisk = await readFile(path);
      assert.equal(onDisk[0], 0x50);
      const wb = await ol.readFile(path, { asObjects: true });
      assert.deepEqual(wb.sheets[0].data, [{ a: 1 }]);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
