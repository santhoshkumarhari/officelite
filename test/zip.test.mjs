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

/** LSB-first DEFLATE bit writer for hand-building malformed streams. */
function bitWriter() {
  const bytes = [];
  let acc = 0;
  let nbits = 0;
  return {
    write(value, count) {
      acc |= value << nbits;
      nbits += count;
      while (nbits >= 8) {
        bytes.push(acc & 0xff);
        acc >>= 8;
        nbits -= 8;
      }
    },
    code(codeValue, len) {
      for (let i = len - 1; i >= 0; i--) this.write((codeValue >> i) & 1, 1);
    },
    finish() {
      if (nbits) bytes.push(acc & 0xff);
      return new Uint8Array(bytes);
    },
  };
}

/** A dynamic-block header with the given code-length-code lengths (in CLEN order). */
function dynamicHeader(clenLengths) {
  const w = bitWriter();
  w.write(1, 1); // BFINAL
  w.write(2, 2); // BTYPE: dynamic
  w.write(0, 5); // HLIT: 257 literal lengths
  w.write(0, 5); // HDIST: 1 distance length
  w.write(clenLengths.length - 4, 4); // HCLEN
  for (const len of clenLengths) w.write(len, 3);
  return w;
}

describe("malformed Huffman streams", () => {
  it("rejects over-subscribed code-length codes (Kraft sum > 1)", () => {
    // Symbols 16, 17, 18 each with a 1-bit code: three codes where two fit.
    const w = dynamicHeader([1, 1, 1, 0]);
    assert.throws(() => inflate(w.finish()), /Over-subscribed DEFLATE code lengths/);
  });

  it("rejects incomplete code-length codes with more than one symbol", () => {
    // Symbols 17, 18 with 2-bit codes: Kraft sum 1/2, and two symbols.
    const w = dynamicHeader([0, 2, 2, 0, 0, 0]);
    assert.throws(() => inflate(w.finish()), /Incomplete DEFLATE code lengths/);
  });

  it("rejects a length repeat that overruns the declared lengths", () => {
    // Complete 2-bit code over symbols {0, 16, 17, 18} (codes 00, 01, 10, 11).
    const w = dynamicHeader([2, 2, 2, 2]);
    w.code(3, 2); // symbol 18: repeat zeros
    w.write(127, 7); // 138 zeros
    w.code(3, 2);
    w.write(127, 7); // another 138: 276 > 257 + 1 lengths
    assert.throws(() => inflate(w.finish()), /code length repeat/);
  });

  it("still inflates valid single-symbol distance codes from zlib", () => {
    for (const raw of payloads) {
      const out = inflate(new Uint8Array(zlib.deflateRawSync(raw, { level: 9 })));
      assert.deepEqual(Buffer.from(out), raw);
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
