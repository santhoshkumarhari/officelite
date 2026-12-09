import { describe, it } from "node:test";
import assert from "node:assert/strict";
import zlib from "node:zlib";
import {
  inflate,
  deflateCompress,
  zlibCompress,
  gzipCompress,
  gunzipDecompress,
  zipWrite,
  zipRead,
} from "../dist/index.js";

function pseudoRandomBytes(n) {
  const out = new Uint8Array(n);
  for (let i = 0; i < n; i++) out[i] = (i * 1103515245 >>> 16) & 0xff;
  return out;
}

const payloads = [
  Buffer.from(""),
  Buffer.from("a"),
  Buffer.from("hello world ".repeat(500)),
  Buffer.from("The quick brown fox jumps over the lazy dog. ".repeat(3000)),
  Buffer.from(JSON.stringify(Array.from({ length: 2000 }, (_, i) => ({ i, s: "x".repeat(i % 37) })))),
  Buffer.from(pseudoRandomBytes(5000)),
];

describe("inflate (pure JS)", () => {
  it("decompresses zlib streams at all levels", () => {
    for (const [idx, raw] of payloads.entries()) {
      for (const level of [0, 1, 6, 9]) {
        const compressed = zlib.deflateRawSync(raw, { level });
        const out = inflate(new Uint8Array(compressed));
        assert.deepEqual(Buffer.from(out), raw, `payload ${idx} level ${level}`);
      }
    }
  });
});

describe("deflate compression", () => {
  it("produces streams node zlib can inflate", () => {
    for (const [idx, raw] of payloads.entries()) {
      const compressed = deflateCompress(new Uint8Array(raw));
      assert.deepEqual(zlib.inflateRawSync(Buffer.from(compressed)), raw, `payload ${idx}`);
    }
  });

  it("zlib wrapper round-trips through node zlib", () => {
    for (const raw of payloads) {
      const compressed = zlibCompress(new Uint8Array(raw));
      assert.deepEqual(zlib.inflateSync(Buffer.from(compressed)), raw);
    }
  });

  it("gzip round-trips both ways with node zlib", () => {
    for (const raw of payloads) {
      const gz = gzipCompress(new Uint8Array(raw));
      assert.deepEqual(zlib.gunzipSync(Buffer.from(gz)), raw);
      const nodeGz = zlib.gzipSync(raw);
      assert.deepEqual(Buffer.from(gunzipDecompress(new Uint8Array(nodeGz))), raw);
    }
  });

  it("actually compresses repetitive data", () => {
    const raw = Buffer.from("compressible ".repeat(5000));
    const compressed = deflateCompress(new Uint8Array(raw));
    assert.ok(compressed.length < raw.length / 20);
  });
});

describe("zip", () => {
  it("stored round-trip", () => {
    const zip = zipWrite([
      { name: "a.txt", data: "hello" },
      { name: "dir/b.xml", data: "<x>üñïçødé</x>" },
    ]);
    const { files, names } = zipRead(zip);
    assert.deepEqual(names, ["a.txt", "dir/b.xml"]);
    assert.equal(new TextDecoder().decode(files.get("a.txt")), "hello");
  });

  it("deflated round-trip", () => {
    const zip = zipWrite(
      [{ name: "big.txt", data: "compressible ".repeat(5000) }],
      { compression: "deflate" }
    );
    const { files } = zipRead(zip);
    assert.equal(
      new TextDecoder().decode(files.get("big.txt")),
      "compressible ".repeat(5000)
    );
    assert.ok(zip.length < 5000);
  });

  it("rejects corrupt CRC", () => {
    const zip = zipWrite([{ name: "a.txt", data: "hello world hello world" }]);
    const corrupted = zip.slice();
    // Flip a payload byte inside the stored entry data.
    const idx = corrupted.indexOf(0x68); // 'h'
    corrupted[idx] ^= 0xff;
    assert.throws(() => zipRead(corrupted), /CRC|corrupt/i);
  });
});
