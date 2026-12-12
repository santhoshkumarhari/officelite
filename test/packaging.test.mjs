import { describe, it } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { existsSync, readFileSync } from "node:fs";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import vm from "node:vm";

const require = createRequire(import.meta.url);
const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const fromRoot = (...parts) => join(root, ...parts);

function assertUsableApi(ol) {
  const pkg = JSON.parse(readFileSync(fromRoot("package.json"), "utf8"));
  assert.equal(ol.version, pkg.version);
  // JSON round-trip normalises objects created in a vm realm (whose
  // Object.prototype differs) back into this realm for deepStrictEqual.
  const rows = JSON.parse(JSON.stringify(ol.csv.parse("a;b\n1;2\n", { header: true })));
  assert.deepEqual(rows, [{ a: "1", b: "2" }]);
  const buf = ol.xlsx.write([{ Name: "Ada", Score: 98 }]);
  assert.ok(buf.length > 100);
  assert.equal(buf[0], 0x50); // "P" of the ZIP signature inside XLSX
  assert.equal(buf[1], 0x4b); // "K"
}

function runInSandbox(code, sandbox) {
  // A fresh vm context has no web globals; browsers provide these natively.
  Object.assign(sandbox, { TextEncoder, TextDecoder, URL });
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, { filename: "bundle.js" });
  return sandbox;
}

describe("CommonJS build", () => {
  it("loads dist/cjs/index.js with require and works", () => {
    assertUsableApi(require("../dist/cjs/index.js"));
  });

  it("loads deep CJS modules", () => {
    const csv = require("../dist/cjs/csv.js");
    assert.deepEqual(csv.parseCsv("a,b\n1,2\n", { header: true }), [{ a: "1", b: "2" }]);
  });

  it("resolves the package by name through the require export condition", () => {
    assertUsableApi(require("@officelite/officelite"));
  });

  it("resolves the package by name through the import export condition", async () => {
    const ol = await import("@officelite/officelite");
    assertUsableApi(ol);
  });

  it("ships no CJS source maps (the ESM maps cover the same code)", () => {
    assert.equal(existsSync(fromRoot("dist/cjs/index.js.map")), false);
  });
});

describe("browser bundles", () => {
  const iifeCode = readFileSync(fromRoot("dist/officelite.iife.js"), "utf8");
  const umdCode = readFileSync(fromRoot("dist/officelite.umd.cjs"), "utf8");

  it("IIFE bundle exposes a working global officelite", () => {
    const sandbox = runInSandbox(iifeCode, {});
    assertUsableApi(sandbox.officelite);
  });

  it("IIFE bundle rejects Node-only file helpers with a clear error", async () => {
    const sandbox = runInSandbox(iifeCode, {});
    await assert.rejects(
      sandbox.officelite.saveFile("x.bin", new Uint8Array([1])),
      /needs Node/,
    );
    await assert.rejects(sandbox.officelite.readFileBytes("x.bin"), /need Node/);
  });

  it("UMD bundle works through the CommonJS branch", () => {
    const moduleShim = { exports: {} };
    const sandbox = runInSandbox(umdCode, { module: moduleShim, exports: moduleShim.exports });
    assertUsableApi(moduleShim.exports);
  });

  it("UMD bundle works through the AMD branch", () => {
    let captured;
    const define = (factory) => {
      captured = factory();
    };
    define.amd = {};
    runInSandbox(umdCode, { define });
    assertUsableApi(captured);
  });

  it("UMD bundle keeps real Node fs access when required from Node", async () => {
    const ol = require("../dist/officelite.umd.cjs");
    const dir = await mkdtemp(join(tmpdir(), "officelite-test-"));
    try {
      const path = join(dir, "probe.bin");
      await ol.saveFile(path, new Uint8Array([9, 8, 7]));
      assert.deepEqual([...(await ol.readFileBytes(path))], [9, 8, 7]);
      assert.deepEqual([...new Uint8Array(await readFile(path))], [9, 8, 7]);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("source maps", () => {
  for (const rel of [
    "dist/index.js.map",
    "dist/officelite.iife.js.map",
    "dist/officelite.umd.cjs.map",
  ]) {
    it(`${rel} parses and has sources and mappings`, () => {
      const map = JSON.parse(readFileSync(fromRoot(rel), "utf8"));
      assert.ok(Array.isArray(map.sources) && map.sources.length > 0);
      assert.equal(typeof map.mappings, "string");
      assert.ok(map.mappings.length > 0);
      assert.equal(map.sourcesContent, undefined);
    });
  }

  it("ESM entry references its map", () => {
    const js = readFileSync(fromRoot("dist/index.js"), "utf8");
    assert.match(js, /\/\/# sourceMappingURL=index\.js\.map/);
  });
});

describe("package entry points", () => {
  const pkg = JSON.parse(readFileSync(fromRoot("package.json"), "utf8"));

  function exportTargets(node, acc = []) {
    if (typeof node === "string") acc.push(node);
    else if (node && typeof node === "object") {
      for (const value of Object.values(node)) exportTargets(value, acc);
    }
    return acc;
  }

  it("every non-pattern export target exists on disk", () => {
    const targets = exportTargets(pkg.exports).filter((t) => !t.includes("*"));
    assert.ok(targets.length > 0);
    for (const target of targets) {
      assert.equal(existsSync(fromRoot(target.replace("./", ""))), true, target);
    }
  });

  it("main, module and types fields point at built files", () => {
    for (const field of ["main", "module", "types"]) {
      assert.equal(existsSync(fromRoot(pkg[field].replace("./", ""))), true, field);
    }
    assert.match(pkg.main, /cjs/);
    assert.doesNotMatch(pkg.module, /cjs/);
  });

  it("deep ESM and CJS entry files exist", () => {
    for (const rel of [
      "dist/csv.js",
      "dist/cjs/csv.js",
      "dist/cjs/csv.d.ts",
      "dist/officelite.iife.js",
      "dist/officelite.umd.cjs",
    ]) {
      assert.equal(existsSync(fromRoot(rel)), true, rel);
    }
  });
});
