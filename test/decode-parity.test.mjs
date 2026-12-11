import { describe, it } from "node:test";
import assert from "node:assert/strict";
import * as ol from "../dist/index.js";

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let c = 0xffffffff;
  for (const b of bytes) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const typeBytes = new TextEncoder().encode(type);
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  out.set(typeBytes, 4);
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}

function concat(parts) {
  const total = parts.reduce((s, p) => s + p.length, 0);
  const out = new Uint8Array(total);
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

function adam7Png(width, height, rgba) {
  const passes = [
    [0, 0, 8, 8],
    [4, 0, 8, 8],
    [0, 4, 4, 8],
    [2, 0, 4, 4],
    [0, 2, 2, 4],
    [1, 0, 2, 2],
    [0, 1, 1, 2],
  ];
  const rawParts = [];
  for (const [xStart, yStart, xStep, yStep] of passes) {
    const pw = width > xStart ? Math.ceil((width - xStart) / xStep) : 0;
    const ph = height > yStart ? Math.ceil((height - yStart) / yStep) : 0;
    if (pw === 0 || ph === 0) continue;
    for (let py = 0; py < ph; py++) {
      rawParts.push(new Uint8Array([0]));
      const row = new Uint8Array(pw * 4);
      for (let px = 0; px < pw; px++) {
        const x = xStart + px * xStep;
        const y = yStart + py * yStep;
        row.set(rgba.subarray((y * width + x) * 4, (y * width + x) * 4 + 4), px * 4);
      }
      rawParts.push(row);
    }
  }
  const ihdr = new Uint8Array(13);
  const view = new DataView(ihdr.buffer);
  view.setUint32(0, width);
  view.setUint32(4, height);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[12] = 1; // Adam7
  return concat([
    new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", ol.zlibCompress(concat(rawParts))),
    chunk("IEND", new Uint8Array(0)),
  ]);
}

describe("png Adam7 interlaced decode", () => {
  it("decodes an 8x8 RGBA Adam7 image exactly", () => {
    const width = 8;
    const height = 8;
    const rgba = new Uint8Array(width * height * 4);
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const i = (y * width + x) * 4;
        rgba[i] = x * 30;
        rgba[i + 1] = y * 30;
        rgba[i + 2] = (x + y) * 15;
        rgba[i + 3] = 255;
      }
    }
    const decoded = ol.png.decode(adam7Png(width, height, rgba));
    assert.equal(decoded.width, width);
    assert.equal(decoded.height, height);
    assert.deepEqual([...decoded.data], [...rgba]);
  });

  it("decodes a 1x1 Adam7 image", () => {
    const rgba = new Uint8Array([9, 8, 7, 255]);
    const decoded = ol.png.decode(adam7Png(1, 1, rgba));
    assert.deepEqual([...decoded.data], [9, 8, 7, 255]);
  });

  it("decodes an odd-size 5x3 Adam7 image", () => {
    const width = 5;
    const height = 3;
    const rgba = new Uint8Array(width * height * 4);
    for (let i = 0; i < rgba.length; i++) rgba[i] = (i * 37) & 255;
    for (let p = 3; p < rgba.length; p += 4) rgba[p] = 255;
    const decoded = ol.png.decode(adam7Png(width, height, rgba));
    assert.deepEqual([...decoded.data], [...rgba]);
  });
});

describe("pdf ToUnicode CMap decoding", () => {
  function cmapPdf(contentStream, withResources = true) {
    const cmap = [
      "/CIDInit /ProcSet findresource begin",
      "12 dict begin",
      "begincmap",
      "1 begincodespacerange",
      "<0000> <FFFF>",
      "endcodespacerange",
      "2 beginbfchar",
      "<0001> <0041>",
      "<0002> <20AC>",
      "endbfchar",
      "1 beginbfrange",
      "<0003> <0004> <0042>",
      "endbfrange",
      "endcmap",
    ].join("\n");
    const resources = withResources ? " /Resources << /Font << /F1 7 0 R >> >>" : "";
    const pdf = [
      "%PDF-1.4",
      "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
      "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj",
      `3 0 obj << /Type /Page /Parent 2 0 R /Contents 4 0 R${resources} >> endobj`,
      `4 0 obj << /Length ${contentStream.length} >> stream`,
      contentStream,
      "endstream endobj",
      `6 0 obj << /Length ${cmap.length} >> stream`,
      cmap,
      "endstream endobj",
      "7 0 obj << /Type /Font /Subtype /Type0 /BaseFont /X /Encoding /Identity-H /ToUnicode 6 0 R >> endobj",
      "trailer << /Root 1 0 R >>",
      "%%EOF",
    ].join("\n");
    return new TextEncoder().encode(pdf);
  }

  it("decodes hex codes through bfchar and bfrange", async () => {
    const doc = await ol.pdf.read(
      cmapPdf("BT /F1 12 Tf <0001> Tj <0002> Tj [<0003> 20 <0004>] TJ ET")
    );
    assert.ok(doc.text.includes("A€BC"), doc.text);
  });

  it("decodes literal-string CID bytes", async () => {
    const doc = await ol.pdf.read(cmapPdf("BT /F1 12 Tf (\u0000\u0002) Tj ET"));
    assert.ok(doc.text.includes("€"), doc.text);
  });

  it("applies a single CMap as fallback without resources", async () => {
    const doc = await ol.pdf.read(cmapPdf("BT <0001> Tj ET", false));
    assert.ok(doc.text.includes("A€BC") || doc.text.includes("A"), doc.text);
  });
});
