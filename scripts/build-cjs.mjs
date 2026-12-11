#!/usr/bin/env node
/**
 * Build the CommonJS twin of the ESM output in dist/.
 *
 * TypeScript 7 no longer accepts a Node10/CommonJS emit combination, so the
 * CJS files are transpiled from the already-built ESM files with esbuild
 * (dev-only). Layout produced:
 *   dist/cjs/*.js      CommonJS code, same relative specifiers ("./zip.js")
 *   dist/cjs/*.d.ts    copies of the ESM declarations (identical API shape)
 * No CJS source maps are generated: the ESM maps in dist/ already cover the
 * same code, and a second map set would only grow the published tarball.
 *   dist/cjs/package.json  { "type": "commonjs" } marker for Node resolution
 * The ESM files stay at dist/*.js, so documented deep imports such as
 * "@officelite/officelite/dist/csv.js" keep working unchanged.
 */
import { build } from "esbuild";
import { copyFile, mkdir, readdir, rm, writeFile } from "node:fs/promises";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const esmDir = join(root, "dist");
const cjsDir = join(esmDir, "cjs");

const entries = (await readdir(esmDir))
  .filter((name) => name.endsWith(".js") && !name.startsWith("officelite."))
  .map((name) => join(esmDir, name))
  .sort();

if (entries.length === 0) {
  throw new Error("build-cjs: no ESM files found in dist/ — run the tsc build first");
}

// Clean first so stale artefacts from earlier builds (for example maps from
// a previous configuration) can never leak into the published tarball.
await rm(cjsDir, { recursive: true, force: true });
await mkdir(cjsDir, { recursive: true });
await build({
  absWorkingDir: root,
  entryPoints: entries,
  bundle: false,
  format: "cjs",
  platform: "node",
  target: "es2022",
  outdir: cjsDir,
  logLevel: "warning",
});

for (const entry of entries) {
  const name = entry.slice(esmDir.length + 1);
  if (name.endsWith(".d.ts")) continue;
  const dts = join(esmDir, name.replace(/\.js$/, ".d.ts"));
  try {
    await copyFile(dts, join(cjsDir, name.replace(/\.js$/, ".d.ts")));
  } catch (err) {
    if (err.code !== "ENOENT") throw err;
  }
}

await writeFile(join(cjsDir, "package.json"), '{\n  "type": "commonjs"\n}\n', "utf8");
console.log(`build-cjs: wrote ${entries.length} CommonJS modules to dist/cjs/`);
