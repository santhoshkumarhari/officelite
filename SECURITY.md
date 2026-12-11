# Security Policy

## Reporting a vulnerability

Please report suspected vulnerabilities privately to the maintainers
(via GitHub private vulnerability reporting on [this
repository](https://github.com/santhoshkumarhari/officelite/security), or
by emailing the maintainer listed on npm) rather than opening a public issue.
Include a minimal reproduction (file format, input, expected vs actual
behaviour). You should receive an acknowledgement within a few days.

## Supported versions

Only the latest published `0.x` release receives security fixes.

## Hardening built into officelite

- **Zero runtime dependencies** — nothing to audit at runtime; dev-only
  tools (TypeScript, esbuild, and the package checkers) install from the
  lockfile in CI and are audited there with `npm audit`.
- **Zip-bomb limits** — `inflate`/`gunzipDecompress` accept `maxBytes`;
  `zipRead` accepts `maxUncompressedBytes` and `maxEntries`, and caps
  each entry's decompression at its declared size. CRC32 is verified.
- **No XXE** — the XML parser never fetches external resources and does
  not expand custom entities; DTDs are skipped.
- **Prototype-pollution safe** — header/`__proto__` keys from CSV/XLSX
  input are defined as own properties, never assigned through setters.
- **Formula injection** — enable `sanitizeFormulas` in CSV output for
  untrusted data opened in spreadsheets. XLSX plain strings are always
  stored as text, never as formulas.
- **Path traversal inert** — ZIP entry names are opaque map keys and are
  never used as filesystem paths by the library. `save()`/`download()`
  only write where the caller explicitly asks.
