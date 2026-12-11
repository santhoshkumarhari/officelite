/**
 * CSV/TSV parser and serialiser with automatic delimiter detection.
 * Zero dependencies. Handles quoted fields, embedded newlines,
 * escaped quotes (""), BOM, CRLF/LF, and dynamic typing.
 */

export interface CsvParseOptions {
  /** Single character, or "auto" to detect among comma, semicolon, tab and pipe. */
  delimiter?: string;
  /** Treat first row as headers; returns objects. */
  header?: boolean;
  /** Convert numbers/booleans. */
  dynamicTyping?: boolean;
  skipEmptyLines?: boolean;
  quoteChar?: string;
  [key: string]: unknown;
}

export interface CsvStringifyOptions {
  delimiter?: string;
  /** Header fields when rows are objects. */
  fields?: string[];
  /** Include header row for object rows (default true). */
  header?: boolean;
  quoteAll?: boolean;
  /** Set to "" to never quote. */
  quoteChar?: string;
  eol?: string;
  escapeQuotes?: boolean;
  /**
   * Prefix string fields starting with =, +, -, @ (or tab/CR) with a
   * single quote to neutralise spreadsheet formula injection when the
   * CSV is opened in Excel/Sheets. Numbers are unaffected.
   */
  sanitizeFormulas?: boolean;
  [key: string]: unknown;
}

export type CsvRow = unknown[];
export type CsvObject = Record<string, unknown>;

const CANDIDATE_DELIMITERS = [",", ";", "\t", "|"];

function stripBom(text: string): string {
  return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}

function detectDelimiter(text: string): string {
  // Count candidates on the first non-empty line, ignoring quoted sections.
  const firstLine =
    text.split(/\r\n|\n|\r/).find((line: string) => line.trim() !== "") || "";
  let best = ",";
  let bestCount = -1;
  for (const delim of CANDIDATE_DELIMITERS) {
    let count = 0;
    let inQuotes = false;
    for (let i = 0; i < firstLine.length; i++) {
      const ch = firstLine[i];
      if (ch === '"') {
        if (inQuotes && firstLine[i + 1] === '"') i++;
        else inQuotes = !inQuotes;
      } else if (ch === delim && !inQuotes) {
        count++;
      }
    }
    if (count > bestCount) {
      bestCount = count;
      best = delim;
    }
  }
  return best;
}

const NUMERIC_RE = /^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;

export function dynamicType(value: string): unknown {
  if (value === "" || value === "null") return value === "" ? "" : null;
  if (value === "true") return true;
  if (value === "false") return false;
  if (NUMERIC_RE.test(value.trim()) && value.trim() !== "") {
    const num = Number(value);
    if (Number.isFinite(num)) return num;
  }
  return value;
}

/**
 * Parse CSV text.
 * With `header: true` returns an array of objects; otherwise rows of fields.
 */
export function parseCsv(
  text: string,
  options: CsvParseOptions = {}
): CsvRow[] | CsvObject[] {
  const source = stripBom(String(text ?? ""));
  const quoteChar = options.quoteChar ?? '"';
  const delimiter =
    !options.delimiter || options.delimiter === "auto"
      ? detectDelimiter(source)
      : options.delimiter;
  const skipEmptyLines = options.skipEmptyLines !== false;

  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;
  let fieldQuoted = false;
  let i = 0;

  const pushField = (): void => {
    row.push(field);
    field = "";
    fieldQuoted = false;
  };
  const pushRow = (): void => {
    pushField();
    const isEmpty = row.length === 1 && row[0] === "";
    if (!(skipEmptyLines && isEmpty)) rows.push(row);
    row = [];
  };

  while (i < source.length) {
    const ch = source[i];
    if (inQuotes) {
      if (ch === quoteChar) {
        if (source[i + 1] === quoteChar) {
          field += quoteChar;
          i += 2;
        } else {
          inQuotes = false;
          i++;
        }
      } else {
        field += ch;
        i++;
      }
    } else if (ch === quoteChar && field === "") {
      inQuotes = true;
      fieldQuoted = true;
      i++;
    } else if (ch === delimiter) {
      pushField();
      i++;
    } else if (ch === "\r") {
      pushRow();
      i += source[i + 1] === "\n" ? 2 : 1;
    } else if (ch === "\n") {
      pushRow();
      i++;
    } else {
      field += ch;
      i++;
    }
  }
  void fieldQuoted;
  // Trailing field/row (text not ending with a newline).
  if (field.length > 0 || row.length > 0 || fieldQuoted) pushRow();
  else if (source.length > 0 && !/\r|\n/.test(source.slice(-1))) pushRow();

  const convert = (value: string): unknown =>
    options.dynamicTyping ? dynamicType(value) : value;

  if (!options.header) {
    return rows.map((r: string[]) => r.map(convert));
  }
  if (rows.length === 0) return [];
  const headers = rows[0].map((h: string) => String(h));
  const objects: CsvObject[] = rows.slice(1).map((r: string[]) => {
    const obj: CsvObject = {};
    headers.forEach((h: string, idx: number) => {
      const headerValue = convert(r[idx] ?? "");
      if (h === "__proto__") {
        Object.defineProperty(obj, h, {
          value: headerValue,
          enumerable: true,
          writable: true,
          configurable: true,
        });
      } else {
        obj[h] = headerValue;
      }
    });
    // Extra columns beyond the header get generated keys.
    for (let idx = headers.length; idx < r.length; idx++) {
      obj[`column_${idx + 1}`] = convert(r[idx]);
    }
    return obj;
  });
  return objects;
}

function escapeField(value: unknown, options: CsvStringifyOptions): string {
  const delimiter = options.delimiter ?? ",";
  const quoteChar = options.quoteChar ?? '"';
  let text = value == null ? "" : String(value);
  if (
    options.sanitizeFormulas &&
    typeof value === "string" &&
    /^\s*[=+\-@\t\r]/.test(text)
  ) {
    text = "'" + text;
  }
  if (options.escapeQuotes === false) {
    // Strip quote characters instead of escaping them.
    if (quoteChar) text = text.split(quoteChar).join("");
  } else if (quoteChar) {
    text = text.split(quoteChar).join(quoteChar + quoteChar);
  }
  const needsQuote =
    options.quoteAll === true ||
    text.includes(delimiter) ||
    text.includes("\n") ||
    text.includes("\r") ||
    (!!quoteChar && text.includes(quoteChar));
  return needsQuote && quoteChar ? `${quoteChar}${text}${quoteChar}` : text;
}

function objectsToRows(
  rows: unknown[],
  options: CsvStringifyOptions
): unknown[][] {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  const first = rows[0] as Record<string, unknown> | unknown[] | null;
  const firstIsObject =
    first != null && typeof first === "object" && !Array.isArray(first);
  if (!firstIsObject) return rows as unknown[][];
  const objects = rows as Array<Record<string, unknown>>;
  if (options.header === false) {
    // Values only, in first-object key order.
    const keys = Object.keys(objects[0] || {});
    return objects.map((obj) =>
      keys.map((k: string) => obj?.[k])
    );
  }
  const fields: string[] = options.fields
    ? [...options.fields]
    : Object.keys(objects[0] || {});
  // Include any extra keys appearing in later rows.
  if (!options.fields) {
    for (const obj of objects) {
      for (const key of Object.keys(obj || {})) {
        if (!fields.includes(key)) fields.push(key);
      }
    }
  }
  return [
    [...fields],
    ...objects.map((obj) => fields.map((f: string) => obj?.[f])),
  ];
}

/**
 * Serialise rows (array-of-arrays or array-of-objects) to CSV text.
 *
 * `rows` may also be any sync iterable (e.g. a generator paging a database).
 * Iterable input is consumed lazily row by row; for object rows without
 * explicit `fields`, the header comes from the first row's keys only
 * (array input keeps the full extra-key scan).
 */
export function stringifyCsv(
  rows: unknown[] | Iterable<unknown>,
  options: CsvStringifyOptions = {}
): string {
  const opts: CsvStringifyOptions = { delimiter: ",", ...options };
  const eol = opts.eol ?? "\r\n";
  const delimiter = opts.delimiter ?? ",";
  const line = (row: unknown[]): string =>
    row.map((value: unknown) => escapeField(value, opts)).join(delimiter);

  if (Array.isArray(rows)) {
    return objectsToRows(rows || [], opts).map(line).join(eol);
  }

  const lines: string[] = [];
  let fields: string[] | null = null;
  let first = true;
  for (const item of rows || []) {
    if (first) {
      first = false;
      const isObjectRow = item != null && typeof item === "object" && !Array.isArray(item);
      if (isObjectRow) {
        const obj = item as Record<string, unknown>;
        fields = options.fields ? [...options.fields] : Object.keys(obj || {});
        if (options.header !== false) lines.push(line(fields));
        lines.push(line(fields.map((f) => obj?.[f])));
        continue;
      }
    }
    if (fields) {
      const obj = item as Record<string, unknown> | null;
      lines.push(line(fields.map((f) => obj?.[f])));
    } else {
      lines.push(line(Array.isArray(item) ? item : [item]));
    }
  }
  return lines.join(eol);
}

/** Convenience: parse with headers as objects. */
export function parseCsvObjects(
  text: string,
  options: CsvParseOptions = {}
): CsvObject[] {
  return parseCsv(text, { ...options, header: true }) as CsvObject[];
}

export const csv = {
  parse: parseCsv,
  stringify: stringifyCsv,
  parseObjects: parseCsvObjects,
};
