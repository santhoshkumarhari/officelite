import { describe, it } from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdtemp, readFile, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const BIN = fileURLToPath(new URL("../bin/officelite.mjs", import.meta.url));

// spawn + manual stdin end instead of execFile's `input` option, which
// hangs on some Windows/Node combinations.
function run(args, input) {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [BIN, ...args], { stdio: ["pipe", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.setEncoding("utf8");
    child.stdout.on("data", (c) => (stdout += c));
    child.stderr.setEncoding("utf8");
    child.stderr.on("data", (c) => (stderr += c));
    child.on("error", (err) => resolve({ code: 1, stdout, stderr: stderr + String(err) }));
    child.on("close", (code) => resolve({ code: code ?? 1, stdout, stderr }));
    child.stdin.end(input ?? "");
  });
}

describe("CLI", () => {
  it("--version and -v print the version", async () => {
    for (const flag of ["--version", "-v"]) {
      const r = await run([flag]);
      assert.equal(r.code, 0, r.stderr);
      assert.match(r.stdout.trim(), /^\d+\.\d+\.\d+/);
    }
  });

  it("converts from stdin and to stdout with -", async () => {
    const dir = await mkdtemp(join(tmpdir(), "officelite-cli-"));
    try {
      const out = join(dir, "out.json");
      const fromStdin = await run(["convert", "-", out, "--from", "csv", "--to", "json"], "a,b\n1,2\n");
      assert.equal(fromStdin.code, 0, fromStdin.stderr);
      const jsonText = await readFile(out, "utf8");
      assert.doesNotThrow(() => JSON.parse(jsonText));

      const input = join(dir, "in.csv");
      await writeFile(input, "a,b\n1,2\n");
      const toStdout = await run(["convert", input, "-", "--from", "csv", "--to", "json"]);
      assert.equal(toStdout.code, 0, toStdout.stderr);
      assert.doesNotThrow(() => JSON.parse(toStdout.stdout));
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("converts a batch into an output directory", async () => {
    const dir = await mkdtemp(join(tmpdir(), "officelite-cli-"));
    try {
      const a = join(dir, "a.csv");
      const b = join(dir, "b.csv");
      const outDir = join(dir, "out");
      await writeFile(a, "a,b\n1,2\n");
      await writeFile(b, "a,b\n3,4\n");
      const r = await run(["convert", "--batch", a, b, "--out-dir", outDir, "--to", "xlsx"]);
      assert.equal(r.code, 0, r.stderr);
      for (const name of ["a.xlsx", "b.xlsx"]) {
        const bytes = await readFile(join(outDir, name));
        assert.ok(bytes.length > 0, name);
      }
      const missingTo = await run(["convert", "--batch", a, "--out-dir", outDir]);
      assert.equal(missingTo.code, 1);
      assert.match(missingTo.stderr, /--to/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
