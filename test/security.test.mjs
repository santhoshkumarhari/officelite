import { describe, it } from "node:test";
import assert from "node:assert/strict";
import {
  inflate,
  deflateCompress,
  gzipCompress,
  gunzipDecompress,
  zipWrite,
  zipRead,
  csv,
  xlsx,
  pdf,
  png,
  xml,
  parseXml,
  textContent,
} from "../dist/index.js";

describe("zip bombs and resource limits", () => {
  it("inflate aborts beyond maxBytes", () => {
    const compressed = deflateCompress(new Uint8Array(100000).fill(65));
    assert.throws(() => inflate(compressed, { maxBytes: 1000 }), /exceeds maximum/);
  });

  it("zipRead enforces maxUncompressedBytes and maxEntries", () => {
    const zip = zipWrite([
      { name: "big.txt", data: "A".repeat(100000) },
      { name: "b.txt", data: "x" },
    ]);
    assert.throws(
      () => zipRead(zip, { maxUncompressedBytes: 1000 }),
      /exceeds limit/
    );
    assert.throws(() => zipRead(zip, { maxEntries: 1 }), /exceeds limit/);
  });

  it("gunzip rejects tampered CRC", () => {
    const gz = gzipCompress(new Uint8Array([104, 105])); // "hi"
    const tampered = gz.slice();
    tampered[tampered.length - 8] ^= 0xff; // corrupt stored CRC
    assert.throws(() => gunzipDecompress(tampered), /CRC/);
    assert.deepEqual([...gunzipDecompress(gz)], [104, 105]);
  });
});

describe("XML size caps", () => {
  it("enforces maxLength, maxDepth and maxNodes", () => {
    assert.throws(() => parseXml("<r>hello</r>", { maxLength: 5 }), /exceeds maximum length/);
    assert.throws(() => parseXml("<a><b><c></c></b></a>", { maxDepth: 2 }), /exceeds maximum depth/);
    assert.throws(() => parseXml("<r><a/><b/><c/></r>", { maxNodes: 2 }), /exceeds maximum element count/);
    assert.throws(() => parseXml("<r/>", { maxDepth: 0 }), /limits must be positive/);
  });

  it("parses normally under the caps", () => {
    const node = parseXml("<r><a>1</a></r>", { maxDepth: 5, maxNodes: 10, maxLength: 100 });
    assert.equal(node.local, "r");
    assert.equal(textContent(node), "1");
  });
});

describe("prototype pollution resistance", () => {
  it("CSV __proto__ header does not pollute Object.prototype", () => {
    const rows = csv.parse("__proto__,a\npolluted,1\n", { header: true });
    assert.equal({}.polluted, undefined);
    assert.equal(Object.prototype.polluted, undefined);
    assert.equal(rows[0].a, "1");
    assert.equal(Object.prototype.hasOwnProperty.call(rows[0], "__proto__"), true);
  });

  it("XLSX object headers with __proto__ are safe", async () => {
    const record = JSON.parse('{"__proto__":"polluted","a":1}');
    const buf = xlsx.write([record]);
    const wb = await xlsx.read(buf, { asObjects: true });
    assert.equal({}.polluted, undefined);
    assert.equal(wb.sheets[0].data[0].a, 1);
  });
});

describe("spreadsheet formula injection", () => {
  it("sanitizeFormulas prefixes dangerous string fields, not numbers", () => {
    const out = csv.stringify([["=cmd|'/C calc'!A0", -5, "plain"]], {
      sanitizeFormulas: true,
    });
    assert.ok(out.startsWith("'="), out);
    assert.ok(out.includes(",-5,"));
    // Without the option, output is unchanged (documented behaviour).
    const raw = csv.stringify([["=1+1"]]);
    assert.ok(!raw.startsWith("'"));
  });

  it("plain strings starting with = are stored as text in XLSX, not formulas", async () => {
    const buf = xlsx.write([["=SUM(A1:A2)"]]);
    const wb = await xlsx.read(buf, { formulas: true });
    const cell = wb.sheets[0].rows[0][0];
    assert.equal(typeof cell, "string");
    assert.equal(cell, "=SUM(A1:A2)");
  });
});

describe("XML external entities", () => {
  it("does not expand custom entities (no XXE / billion laughs)", () => {
    const node = parseXml(
      '<!DOCTYPE r [<!ENTITY x "boom"><!ENTITY y "&x;&x;">]><r>&y;</r>'
    );
    const text = textContent(node);
    assert.ok(!text.includes("boom"), text);
    assert.ok(text.includes("&y;"));
  });
});

describe("path traversal inertness", () => {
  it("zip entry names stay opaque keys", () => {
    const zip = zipWrite([{ name: "../evil.txt", data: "x" }]);
    const { names, files } = zipRead(zip);
    assert.deepEqual(names, ["../evil.txt"]);
    assert.equal(new TextDecoder().decode(files.get("../evil.txt")), "x");
  });
});

describe("malformed inputs fail with clear errors", () => {
  it("pdf.read rejects non-PDF input", async () => {
    await assert.rejects(() => pdf.read(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10])), /not a PDF/);
  });

  it("png.decode rejects truncated data", () => {
    const good = png.encode({ width: 2, height: 2, data: new Uint8Array(16).fill(9) });
    const truncated = good.subarray(0, good.length - 10);
    assert.throws(() => png.decode(truncated));
  });

  it("xml.parse handles mismatched tags leniently without hanging", () => {
    const node = xml.parse("<root><a>1</root>");
    assert.equal(node.local, "root");
  });
});
