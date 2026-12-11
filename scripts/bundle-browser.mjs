#!/usr/bin/env node
/**
 * Build single-file browser bundles from the ESM entry (dist/index.js):
 *   dist/officelite.iife.js  classic <script> tag, global `officelite`
 *   dist/officelite.umd.cjs  UMD (CommonJS / AMD / browser global); the .cjs
 *                            extension keeps Node's CommonJS branch working
 *                            inside this type=module package
 * Both carry source maps. The bundles are dev-built with esbuild and add no
 * runtime dependencies; tree-shaking is not applicable to a single file, so
 * the full API is included, mirroring the root ESM entry point.
 */
import { build } from "esbuild";
import { existsSync } from "node:fs";
import { readFile, rm, writeFile } from "node:fs/promises";

// Drop embedded sourcesContent from the bundle maps: the map sources are the
// shipped ESM files in dist/, so embedding a second copy of their text only
// inflates the tarball (twice, once per bundle). The mappings are kept.
async function stripSourcesContent(mapPath) {
  const map = JSON.parse(await readFile(mapPath, "utf8"));
  delete map.sourcesContent;
  await writeFile(mapPath, JSON.stringify(map), "utf8");
}
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const entry = join(root, "dist", "index.js");
if (!existsSync(entry)) {
  throw new Error("bundle-browser: dist/index.js not found — run the tsc build first");
}

const common = {
  absWorkingDir: root,
  entryPoints: [entry],
  bundle: true,
  platform: "browser",
  target: "es2022",
  sourcemap: true,
  logLevel: "warning",
};

// dist/utils.js lazily imports "node:fs/promises" for the Node-only
// saveFile/readFileBytes helpers (guarded by a runtime check in browsers).
// The browser IIFE bundle replaces it with a stub that throws the same
// descriptive error; the UMD bundle keeps it external so Node CJS and AMD
// loaders still resolve the real built-in module.
const fsStubPlugin = {
  name: "officelite-node-fs-stub",
  setup(b) {
    b.onResolve({ filter: /^node:fs\/promises$/ }, () => ({
      path: "node:fs/promises",
      namespace: "officelite-stub",
    }));
    b.onLoad({ filter: /.*/, namespace: "officelite-stub" }, () => ({
      contents: [
        'const unavailable = () => { throw new Error("saveFile/readFileBytes need Node. In browsers, use downloadFile() instead."); };',
        "export const writeFile = unavailable;",
        "export const readFile = unavailable;",
        "export default { writeFile, readFile };",
      ].join("\n"),
      loader: "js",
    }));
  },
};

await build({
  ...common,
  format: "iife",
  globalName: "officelite",
  outfile: join(root, "dist", "officelite.iife.js"),
  plugins: [fsStubPlugin],
});
// esbuild has no UMD format, so the UMD bundle wraps its CJS output in a
// small UMD prelude/postlude: an inner module/exports pair is declared inside
// the factory, and the factory returns module.exports. The externals stay
// external so Node and AMD loaders resolve the real built-in module.
const umdBanner = [
  "(function (global, factory) {",
  '  typeof exports === "object" && typeof module !== "undefined"',
  "    ? (module.exports = factory())",
  '    : typeof define === "function" && define.amd',
  "      ? define(factory)",
  "      : (global.officelite = factory());",
  '})(typeof globalThis !== "undefined" ? globalThis : this, function () {',
  "var module = { exports: {} };",
  "var exports = module.exports;",
  "",
].join("\n");
const umdFooter = ["", "return module.exports;", "});", ""].join("\n");

await build({
  ...common,
  format: "cjs",
  outfile: join(root, "dist", "officelite.umd.cjs"),
  external: ["node:fs/promises"],
  banner: { js: umdBanner },
  footer: { js: umdFooter },
});
// Remove stale artefacts from builds before the .cjs rename so they can
// never leak into the published tarball.
for (const stale of ["officelite.umd.js", "officelite.umd.js.map"]) {
  await rm(join(root, "dist", stale), { force: true });
}
await stripSourcesContent(join(root, "dist", "officelite.iife.js.map"));
await stripSourcesContent(join(root, "dist", "officelite.umd.cjs.map"));
console.log("bundle-browser: wrote dist/officelite.iife.js and dist/officelite.umd.cjs");
