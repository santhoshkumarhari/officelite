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
- **Zip-bomb limits** — `inflate`/`gunzipDecompress` cap output at
  512 MB by default (`maxBytes` overrides; `Infinity` disables);
  `zipRead` caps total uncompressed size at 512 MB and entry count at
  100,000 by default (`maxUncompressedBytes`/`maxEntries` override), and
  caps each entry's decompression at its declared size. CRC32 (and Adler32
  for zlib) is verified. Format readers decompress only the parts they
  surface, so unused media, macros, and embeddings are never expanded
  (DOCX does read `word/media/` parts to surface inline images, but
  `word/embeddings/` OLE parts are always skipped). PDF object streams
  are inflated under the same `maxBytes` cap as other streams.
- **Image dimension caps** — PNG/GIF/JPEG/BMP decoders reject declared
  dimensions over 100 megapixels before allocating pixel buffers, so a
  tiny crafted header cannot force a multi-gigabyte allocation.
- **Encrypted PDFs rejected** — `pdf.read` throws a clear error on
  encrypted files instead of returning scrambled text.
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
