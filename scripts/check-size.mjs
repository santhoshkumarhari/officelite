#!/usr/bin/env node
/**
 * Size budgets for the published package. Fails the build when any measured
 * artefact grows past its budget, so size regressions are deliberate.
 *
 * Budgets are set a little above the measured 0.1.0 sizes. Raise a budget
 * only together with the change that needs the extra bytes, and update the
 * Size section in README.md in the same change.
 *
 * Run standalone with `npm run check:size` (expects a prior `npm run build`;
 * during a build it runs automatically as the last step).
 */
import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { readdir, stat } from "node:fs/promises";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const distDir = join(root, "dist");

// Measured after shape/style/merges/DOCX-image/ObjStm/streaming/JPEG/BMP additions, plus headroom.
const BUDGETS = {
  esmJsTotal: 472_000, // dist/*.js excluding the two browser bundles
  cjsJsTotal: 426_000, // dist/cjs/*.js
  iifeBundle: 407_000, // dist/officelite.iife.js
  umdBundle: 385_000, // dist/officelite.umd.cjs
  packedTarball: 612_000, // npm pack tarball size (gzipped stream)
};

async function dirJsTotal(dir, exclude = new Set()) {
  let total = 0;
  for (const name of await readdir(dir)) {
    if (name.endsWith(".js") && !exclude.has(name)) {
      total += (await stat(join(dir, name))).size;
    }
  }
  return total;
}

async function fileSize(path) {
  return (await stat(path)).size;
}

function packedSize() {
  // Invoke npm through its JS entry point so this also works on Windows,
  // where `npm` is a .cmd shim that child_process cannot spawn directly.
  // The entry point location depends on the install layout: Windows installs
  // put node_modules beside node.exe, while POSIX installs (including
  // GitHub setup-node) put it under lib/ next to bin/. Probe both layouts
  // and fall back to the npm shim on PATH (via a shell on Windows).
  const binDir = dirname(process.execPath);
  const npmCli = [
    join(binDir, "node_modules", "npm", "bin", "npm-cli.js"),
    join(binDir, "..", "lib", "node_modules", "npm", "bin", "npm-cli.js"),
  ].find((candidate) => existsSync(candidate));
  const packArgs = ["pack", "--dry-run", "--json", "--ignore-scripts"];
  const options = {
    cwd: root,
    encoding: "utf8",
    env: { ...process.env, npm_config_cache: join(root, ".npm-cache") },
  };
  const out = npmCli
    ? execFileSync(process.execPath, [npmCli, ...packArgs], options)
    : execFileSync(
        process.platform === "win32" ? "npm.cmd" : "npm",
        packArgs,
        { ...options, shell: process.platform === "win32" },
      );
  const parsed = JSON.parse(out.slice(out.indexOf("[")));
  return parsed[0].size;
}

const bundleNames = new Set(["officelite.iife.js", "officelite.umd.cjs"]);
const measured = {
  esmJsTotal: await dirJsTotal(distDir, bundleNames),
  cjsJsTotal: await dirJsTotal(join(distDir, "cjs")),
  iifeBundle: await fileSize(join(distDir, "officelite.iife.js")),
  umdBundle: await fileSize(join(distDir, "officelite.umd.cjs")),
  packedTarball: packedSize(),
};

let failed = false;
for (const [key, budget] of Object.entries(BUDGETS)) {
  const value = measured[key];
  const status = value <= budget ? "ok" : "OVER BUDGET";
  if (value > budget) failed = true;
  console.log(`check-size: ${key}: ${value.toLocaleString()} bytes (budget ${budget.toLocaleString()}) ${status}`);
}
if (failed) {
  console.error("check-size: size budget exceeded — see scripts/check-size.mjs");
  process.exit(1);
}
