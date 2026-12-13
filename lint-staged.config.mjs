export default {
  "*.{js,mjs,cjs,ts,tsx,css,md,yml,yaml}": "prettier --write",
  "*.json": (files) => {
    const keep = files.filter((f) => !f.endsWith("package-lock.json"));
    return keep.length ? ["prettier --write " + keep.map((f) => '"' + f + '"').join(" ")] : [];
  },
};
