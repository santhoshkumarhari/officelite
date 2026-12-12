// Stamp the package version into built output. The source carries the
// "__VERSION__" placeholder so package.json stays the single source.
import { existsSync, readFileSync, writeFileSync } from "node:fs";

const pkg = JSON.parse(readFileSync("package.json", "utf8"));
const replacement = JSON.stringify(pkg.version);
for (const file of ["dist/index.js", "dist/cjs/index.js"]) {
  if (!existsSync(file)) continue;
  const source = readFileSync(file, "utf8");
  if (source.includes('"__VERSION__"')) {
    writeFileSync(file, source.split('"__VERSION__"').join(replacement));
  }
}
