#!/usr/bin/env node
/**
 * officelite CLI
 *   officelite convert <input> <output> [--from <format>] [--to <format>]
 *                      [--sheet <name|index>] [--header|--no-header]
 *   officelite info <input> [--format <format>]
 *   officelite --help
 */
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { basename, join } from "node:path";
import {
  convert,
  parse,
  detectFormat,
  formatFromFilename,
  image,
  version,
} from "../dist/index.js";

const USAGE = `officelite v${version} — convert and inspect office files

Usage:
  officelite convert <input> <output> [options]
  officelite convert --batch <inputs...> --out-dir <dir> --to <format>
  officelite info <input> [options]
  officelite --version

Use "-" for stdin/stdout where a file path is expected, e.g.
  officelite convert - out.json --from csv
  officelite convert in.csv - --to json

Convert options:
  --from <format>   Input format (default: from extension / sniffing)
  --to <format>     Output format (default: from output extension)
  --sheet <value>   Sheet name or 0-based index (xlsx)
  --header          Treat first row as headers (default for objects)
  --no-header       Do not treat first row as headers
  --batch           Convert every input into --out-dir (requires --to and --out-dir)
  --out-dir <dir>   Output directory for --batch
  --help, -h        Show this help
  --version, -v     Show version

Examples:
  officelite convert data.csv data.xlsx
  officelite convert report.docx report.md
  officelite convert sheet.xlsx data.csv --sheet 0
  officelite info deck.pptx
`;

const VALUE_FLAGS = new Set(["from", "to", "sheet", "format", "out-dir"]);

function parseArgs(argv) {
  const args = { _: [], flags: {} };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === "--help" || arg === "-h") args.flags.help = true;
    else if (arg === "--version" || arg === "-v") args.flags.version = true;
    else if (arg === "--header") args.flags.header = true;
    else if (arg === "--no-header") args.flags.header = false;
    else if (arg.startsWith("--")) {
      const eq = arg.indexOf("=");
      const key = eq === -1 ? arg.slice(2) : arg.slice(2, eq);
      if (eq !== -1) {
        args.flags[key] = arg.slice(eq + 1);
      } else if (VALUE_FLAGS.has(key)) {
        if (i + 1 >= argv.length) throw new Error(`--${key} requires a value`);
        args.flags[key] = argv[++i];
      } else {
        args.flags[key] = true;
      }
    } else {
      args._.push(arg);
    }
  }
  return args;
}

function sheetValue(raw) {
  if (raw == null || raw === true) return undefined;
  const n = Number(raw);
  return Number.isInteger(n) && String(raw).trim() !== "" ? n : raw;
}

async function cmdConvert(args) {
  if (args.flags.batch) return cmdConvertBatch(args);
  const [inputPath, outputPath] = args._;
  if (!inputPath || !outputPath) {
    console.error("Usage: officelite convert <input> <output>");
    process.exit(1);
  }
  const bytes = await readInput(inputPath);
  const from = args.flags.from || formatFromFilename(inputPath) || (await detectFormat(bytes));
  const to = args.flags.to || formatFromFilename(outputPath);
  if (!to) {
    console.error(`Cannot determine output format for "${outputPath}". Pass --to <format>.`);
    process.exit(1);
  }
  const result = await convert(bytes, {
    from,
    to,
    sheet: sheetValue(args.flags.sheet),
    header: args.flags.header,
  });
  if (outputPath === "-") {
    process.stdout.write(typeof result === "string" ? result : Buffer.from(result));
    return;
  }
  if (typeof result === "string") {
    await writeFile(outputPath, result, "utf8");
  } else {
    await writeFile(outputPath, result);
  }
  console.log(`${inputPath} (${from}) -> ${outputPath} (${to})`);
}

async function cmdConvertBatch(args) {
  const inputs = args._;
  const outDir = args.flags["out-dir"];
  const to = args.flags.to;
  if (!inputs.length) {
    console.error("Usage: officelite convert --batch <inputs...> --out-dir <dir> --to <format>");
    process.exit(1);
  }
  if (!outDir) {
    console.error("--batch requires --out-dir <dir>");
    process.exit(1);
  }
  if (!to) {
    console.error("--batch requires --to <format>");
    process.exit(1);
  }
  await mkdir(outDir, { recursive: true });
  let failed = 0;
  for (const inputPath of inputs) {
    try {
      const bytes = await readInput(inputPath);
      const from = args.flags.from || formatFromFilename(inputPath) || (await detectFormat(bytes));
      const outputPath = join(outDir, `${basename(inputPath).replace(/\.[^.]*$/, "")}.${to}`);
      const result = await convert(bytes, {
        from,
        to,
        sheet: sheetValue(args.flags.sheet),
        header: args.flags.header,
      });
      if (typeof result === "string") {
        await writeFile(outputPath, result, "utf8");
      } else {
        await writeFile(outputPath, result);
      }
      console.log(`${inputPath} (${from}) -> ${outputPath} (${to})`);
    } catch (err) {
      failed++;
      console.error(`officelite: ${inputPath}: ${err?.message || err}`);
    }
  }
  if (failed) process.exit(1);
}

function summarize(format, model, bytes) {
  const summary = { format, bytes: bytes.length };
  if (model?.error) summary.error = model.error;
  if (format === "xlsx" && model?.sheets) {
    summary.sheets = model.sheets.map((s) => ({
      name: s.name,
      rows: s.rows.length,
      columns: s.rows[0]?.length || 0,
      merges: s.merges,
      freeze: s.freeze,
    }));
  } else if (format === "csv" || format === "tsv") {
    summary.rows = Array.isArray(model) ? model.length : 0;
    summary.firstRow = Array.isArray(model) ? model[0] : undefined;
  } else if (format === "docx" && model?.blocks) {
    summary.blocks = model.blocks.length;
    summary.paragraphs = model.blocks.filter((b) => b.type === "paragraph").length;
    summary.tables = model.blocks.filter((b) => b.type === "table").length;
    summary.characters = model.text?.length || 0;
    summary.headings = model.blocks
      .filter((b) => b.type === "paragraph" && /^Heading|^Title/.test(b.style || ""))
      .slice(0, 10)
      .map((b) => b.text);
  } else if (format === "pptx" && model?.slides) {
    summary.slides = model.slides.length;
    summary.slideTexts = model.slides.map((s) => s.texts);
  } else if (format === "pdf") {
    summary.pages = model?.pages?.length;
    summary.characters = model?.text?.length;
  } else if (format === "xml" && model?.tag) {
    summary.root = model.local;
    summary.children = model.children?.length;
  } else if (format === "json") {
    summary.type = Array.isArray(model) ? "array" : typeof model;
    if (Array.isArray(model)) summary.length = model.length;
    else if (model && typeof model === "object") summary.keys = Object.keys(model);
  } else if (format === "zip" && model?.names) {
    summary.entries = model.names;
  } else if (["png", "jpg", "gif", "webp", "svg", "bmp"].includes(format)) {
    Object.assign(summary, image.info(bytes));
  } else if (format === "gzip" || format === "deflate" || format === "zlib") {
    summary.decompressedBytes = model?.length;
  }
  return summary;
}

async function cmdInfo(args) {
  const [inputPath] = args._;
  if (!inputPath) {
    console.error("Usage: officelite info <input>");
    process.exit(1);
  }
  const bytes = await readInput(inputPath);
  const format =
    args.flags.format || formatFromFilename(inputPath) || (await detectFormat(bytes));
  let model;
  let failed = false;
  try {
    model = await parse(bytes, { format });
  } catch (err) {
    model = { error: err.message };
    failed = true;
  }
  console.log(JSON.stringify(summarize(format, model, bytes), null, 2));
  if (failed) process.exit(1);
}

async function main() {
  const args = parseArgs(process.argv.slice(2));
  if (args.flags.version) {
    console.log(version);
    return;
  }
  if (args.flags.help || args._.length === 0) {
    console.log(USAGE);
    return;
  }
  const [command, ...rest] = args._;
  args._ = rest;
  if (command === "convert") await cmdConvert(args);
  else if (command === "info") await cmdInfo(args);
  else {
    console.error(`Unknown command "${command}"\n\n${USAGE}`);
    process.exit(1);
  }
}

async function readInput(path) {
  if (path === "-") {
    const chunks = [];
    for await (const chunk of process.stdin) chunks.push(chunk);
    return new Uint8Array(Buffer.concat(chunks));
  }
  try {
    return new Uint8Array(await readFile(path));
  } catch (err) {
    const reason =
      err?.code === "ENOENT"
        ? "no such file"
        : err?.code === "EISDIR"
          ? "is a directory"
          : err?.message || String(err);
    throw new Error(`cannot read "${path}" (${reason})`);
  }
}

main().catch((err) => {
  console.error(`officelite: ${err?.message || err}`);
  process.exit(1);
});
