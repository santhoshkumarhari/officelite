/**
 * Tiny XML builder and parser (no dependencies).
 * The parser produces plain node objects:
 *   { tag: "w:p", local: "p", attrs: { "w:val": "x", val: "x" }, children: [...], text: "..." }
 * `text` is the concatenation of direct text chunks (entity-decoded).
 * `children` contains only element nodes.
 */

export interface XmlNode {
  tag: string;
  local: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
}

export interface XmlRaw {
  __rawXml: string;
}

const XML_ESCAPES: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;" };
const ATTR_ESCAPES: Record<string, string> = { ...XML_ESCAPES, '"': "&quot;" };

export function escapeXml(value: unknown): string {
  const text = String(value ?? "");
  return text.includes("&") || text.includes("<") || text.includes(">")
    ? text.replace(/[&<>]/g, (ch) => XML_ESCAPES[ch])
    : text;
}

export function escapeAttr(value: unknown): string {
  const text = String(value ?? "");
  return text.includes("&") || text.includes("<") || text.includes(">") || text.includes('"')
    ? text.replace(/[&<>"]/g, (ch) => ATTR_ESCAPES[ch])
    : text;
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
  // Common HTML entities found in SVG/HTML-flavoured XML. Unknown
  // entities are still left untouched (no XXE expansion).
  nbsp: "\u00a0",
  copy: "©",
  reg: "®",
  trade: "™",
  hellip: "…",
  mdash: "—",
  ndash: "–",
  lsquo: "‘",
  rsquo: "’",
  ldquo: "“",
  rdquo: "”",
  bull: "•",
  middot: "·",
  laquo: "«",
  raquo: "»",
  deg: "°",
  plusmn: "±",
  times: "×",
  divide: "÷",
  euro: "€",
  pound: "£",
  yen: "¥",
  cent: "¢",
};

export function decodeEntities(text: string): string {
  if (!text || !text.includes("&")) return text || "";
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (match, body: string) => {
    if (body[0] === "#") {
      const code =
        body[1] === "x" || body[1] === "X"
          ? parseInt(body.slice(2), 16)
          : parseInt(body.slice(1), 10);
      if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) {
        return String.fromCodePoint(code);
      }
      return match;
    }
    return NAMED_ENTITIES[body] ?? match;
  });
}

export function localName(tag: string): string {
  const i = String(tag).lastIndexOf(":");
  return i >= 0 ? String(tag).slice(i + 1) : String(tag);
}

/** Marker for trusted markup that should not be escaped. */
export function raw(markup: string): XmlRaw {
  return { __rawXml: String(markup) };
}

function isRaw(child: unknown): child is XmlRaw {
  return (
    typeof child === "object" &&
    child !== null &&
    "__rawXml" in child &&
    typeof (child as XmlRaw).__rawXml === "string"
  );
}

function renderChild(child: unknown): string {
  if (child == null || child === false) return "";
  if (isRaw(child)) return child.__rawXml;
  return escapeXml(child);
}

/**
 * Build an XML element string.
 * Children are escaped text unless wrapped with raw().
 * Attributes with null/undefined/false values are omitted; true renders as "true".
 */
export function elem(
  name: string,
  attrs: Record<string, unknown> | null,
  ...children: unknown[]
): string {
  let attrString = "";
  if (attrs) {
    for (const key of Object.keys(attrs)) {
      const value = attrs[key];
      if (value == null || value === false) continue;
      attrString += ` ${key}="${escapeAttr(value === true ? "true" : value)}"`;
    }
  }
  let inner: string;
  if (children.length === 1 && isRaw(children[0])) {
    inner = (children[0] as XmlRaw).__rawXml;
  } else if (children.length === 0) {
    inner = "";
  } else {
    let hasNestedArray = false;
    for (const child of children) {
      if (Array.isArray(child)) {
        hasNestedArray = true;
        break;
      }
    }
    const flat = hasNestedArray ? (children.flat(Infinity) as unknown[]) : children;
    inner = flat.map(renderChild).join("");
  }
  if (!inner) return `<${name}${attrString}/>`;
  return `<${name}${attrString}>${inner}</${name}>`;
}

export const XML_DECL =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/* ------------------------------------------------------------------ */
/* Parser                                                              */
/* ------------------------------------------------------------------ */

function isXmlSpace(ch: string): boolean {
  return ch === " " || ch === "\t" || ch === "\n" || ch === "\r" || ch === "\f" || ch === "\v";
}

function parseAttrs(source: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const n = source.length;
  let i = 0;
  while (i < n) {
    while (i < n && isXmlSpace(source[i])) i++;
    if (i >= n) break;
    const nameStart = i;
    while (i < n && source[i] !== "=" && source[i] !== ">" && source[i] !== "/" && !isXmlSpace(source[i])) i++;
    const name = source.slice(nameStart, i);
    if (!name) {
      i++;
      continue;
    }
    while (i < n && isXmlSpace(source[i])) i++;
    let value = "";
    if (source[i] === "=") {
      i++;
      while (i < n && isXmlSpace(source[i])) i++;
      const quote = source[i];
      if (quote === '"' || quote === "'") {
        const close = source.indexOf(quote, i + 1);
        value = close === -1 ? source.slice(i + 1) : source.slice(i + 1, close);
        i = close === -1 ? n : close + 1;
      } else {
        const valueStart = i;
        while (i < n && !isXmlSpace(source[i]) && source[i] !== ">") i++;
        value = source.slice(valueStart, i);
      }
    }
    const decoded = decodeEntities(value);
    attrs[name] = decoded;
    const ci = name.lastIndexOf(":");
    if (ci >= 0) {
      const local = name.slice(ci + 1);
      if (!(local in attrs)) attrs[local] = decoded;
    }
  }
  return attrs;
}

/**
 * Parse XML text into a node tree. Returns the root element node
 * (or a synthetic `#document` node when there is no single root).
 * Lenient: mismatched closing tags auto-close open elements.
 */
function decodeXmlBytes(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder("utf-16le").decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder("utf-16be").decode(bytes.subarray(2));
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder().decode(bytes.subarray(3));
  }
  // BOM-less UTF-16 heuristic, mirroring decodeTextBytes in zip.ts.
  const sampleLen = Math.min(bytes.length, 1024);
  if (sampleLen >= 8) {
    let evenZeros = 0;
    let oddZeros = 0;
    let pairs = 0;
    for (let i = 0; i + 1 < sampleLen; i += 2) {
      pairs++;
      if (bytes[i] === 0) evenZeros++;
      if (bytes[i + 1] === 0) oddZeros++;
    }
    if (pairs > 0 && oddZeros / pairs > 0.5 && evenZeros / pairs < 0.1) {
      return new TextDecoder("utf-16le").decode(bytes);
    }
    if (pairs > 0 && evenZeros / pairs > 0.5 && oddZeros / pairs < 0.1) {
      return new TextDecoder("utf-16be").decode(bytes);
    }
  }
  return new TextDecoder().decode(bytes);
}

export interface XmlParseOptions {
  /** Maximum input length (bytes for Uint8Array, characters for string). Default: 512 MB. */
  maxLength?: number;
  /** Maximum element nesting depth. Default: 10000 (the parser is iterative; the cap bounds tree walks downstream). */
  maxDepth?: number;
  /** Maximum number of elements. Default: 2,000,000. */
  maxNodes?: number;
}

export function parseXml(input: string | Uint8Array, options: XmlParseOptions = {}): XmlNode {
  const maxLength = options.maxLength ?? 512 * 1024 * 1024;
  const maxDepth = options.maxDepth ?? 10_000;
  const maxNodes = options.maxNodes ?? 2_000_000;
  if (!(maxLength > 0) || !(maxDepth >= 1) || !(maxNodes >= 1)) {
    throw new Error("officelite: XML limits must be positive");
  }
  const inputLength = typeof input === "string" ? input.length : input.byteLength;
  if (inputLength > maxLength) {
    throw new Error(`XML input (${inputLength}) exceeds maximum length (${maxLength})`);
  }
  let nodeCount = 0;
  const text = typeof input === "string" ? input : decodeXmlBytes(input);
  const root: XmlNode = {
    tag: "#document",
    local: "#document",
    attrs: {},
    children: [],
    text: "",
  };
  const stack: XmlNode[] = [root];
  const top = (): XmlNode => stack[stack.length - 1];
  let i = 0;
  const len = text.length;

  while (i < len) {
    const lt = text.indexOf("<", i);
    if (lt === -1) {
      top().text += decodeEntities(text.slice(i));
      break;
    }
    if (lt > i) top().text += decodeEntities(text.slice(i, lt));

    if (text.startsWith("<!--", lt)) {
      const end = text.indexOf("-->", lt + 4);
      i = end === -1 ? len : end + 3;
    } else if (text.startsWith("<![CDATA[", lt)) {
      const end = text.indexOf("]]>", lt + 9);
      top().text += end === -1 ? text.slice(lt + 9) : text.slice(lt + 9, end);
      i = end === -1 ? len : end + 3;
    } else if (text.startsWith("<?", lt)) {
      const end = text.indexOf("?>", lt + 2);
      i = end === -1 ? len : end + 2;
    } else if (text.startsWith("<!", lt)) {
      const end = text.indexOf(">", lt + 2);
      i = end === -1 ? len : end + 1;
    } else if (text.startsWith("</", lt)) {
      const end = text.indexOf(">", lt + 2);
      const closing = text.slice(lt + 2, end === -1 ? len : end).trim();
      // Pop until the matching open tag (auto-closing anything above it).
      for (let s = stack.length - 1; s >= 1; s--) {
        if (stack[s].tag === closing || stack[s].local === localName(closing)) {
          stack.length = s;
          break;
        }
      }
      i = end === -1 ? len : end + 1;
    } else {
      // Opening or self-closing tag: find '>' respecting quotes. Fast path
      // when no quote precedes the first '>'.
      let j = text.indexOf(">", lt + 1);
      if (j === -1) {
        j = len;
      } else {
        // Bounded scan for any quote inside this tag only; an unbounded
        // indexOf for '"' or "'" could scan to end-of-input per tag on
        // quote-free stretches (e.g. shared-string tables), which is
        // quadratic. Attr-bearing tags hit a quote within a few chars.
        let quoteBeforeClose = false;
        for (let k = lt + 1; k < j; k++) {
          const qc = text[k];
          if (qc === '"' || qc === "'") {
            quoteBeforeClose = true;
            break;
          }
        }
        if (quoteBeforeClose) {
          let quote: string | null = null;
          j = lt + 1;
          while (j < len) {
            const ch = text[j];
            if (quote) {
              if (ch === quote) quote = null;
            } else if (ch === '"' || ch === "'") {
              quote = ch;
            } else if (ch === ">") {
              break;
            }
            j++;
          }
        }
      }
      let bodyStart = lt + 1;
      while (bodyStart < j && isXmlSpace(text[bodyStart])) bodyStart++;
      let bodyEnd = j;
      while (bodyEnd > bodyStart && isXmlSpace(text[bodyEnd - 1])) bodyEnd--;
      const selfClosing = bodyEnd > bodyStart && text[bodyEnd - 1] === "/";
      if (selfClosing) {
        bodyEnd--;
        while (bodyEnd > bodyStart && isXmlSpace(text[bodyEnd - 1])) bodyEnd--;
      }
      let tagEnd = bodyStart;
      while (tagEnd < bodyEnd && !isXmlSpace(text[tagEnd])) tagEnd++;
      const tag = text.slice(bodyStart, tagEnd);
      const ci = tag.lastIndexOf(":");
      const node: XmlNode = {
        tag,
        local: ci >= 0 ? tag.slice(ci + 1) : tag,
        attrs: parseAttrs(text.slice(tagEnd, bodyEnd)),
        children: [],
        text: "",
      };
      if (++nodeCount > maxNodes) throw new Error(`XML document exceeds maximum element count (${maxNodes})`);
      top().children.push(node);
      if (!selfClosing) {
        stack.push(node);
        if (stack.length - 1 > maxDepth) throw new Error(`XML document exceeds maximum depth (${maxDepth})`);
      }
      i = j + 1;
    }
  }

  if (root.children.length === 1 && root.text.trim() === "") return root.children[0];
  return root;
}

/** All descendant text (including children's), like DOM textContent. */
export function textContent(node: XmlNode | null | undefined): string {
  if (!node) return "";
  // Iterative preorder walk so deeply nested input cannot overflow the stack.
  let out = "";
  const stack: XmlNode[] = [node];
  while (stack.length > 0) {
    const current = stack.pop() as XmlNode;
    out += current.text || "";
    for (let i = current.children.length - 1; i >= 0; i--) stack.push(current.children[i]);
  }
  return out;
}

export function find(
  node: XmlNode | null | undefined,
  local: string
): XmlNode | null {
  if (!node) return null;
  const stack: XmlNode[] = [node];
  while (stack.length > 0) {
    const current = stack.pop() as XmlNode;
    if (current.local === local) return current;
    for (let i = current.children.length - 1; i >= 0; i--) stack.push(current.children[i]);
  }
  return null;
}

export function findAll(
  node: XmlNode | null | undefined,
  local: string,
  out: XmlNode[] = []
): XmlNode[] {
  if (!node) return out;
  const stack: XmlNode[] = [node];
  while (stack.length > 0) {
    const current = stack.pop() as XmlNode;
    if (current !== node && current.local === local) out.push(current);
    for (let i = current.children.length - 1; i >= 0; i--) stack.push(current.children[i]);
  }
  return out;
}

export function child(
  node: XmlNode | null | undefined,
  local: string
): XmlNode | null {
  if (!node) return null;
  return node.children.find((c) => c.local === local) || null;
}

export function childrenOf(
  node: XmlNode | null | undefined,
  local?: string
): XmlNode[] {
  if (!node) return [];
  return node.children.filter((c) => !local || c.local === local);
}

/** Serialise a parsed node back to XML (lossy: formatting/comments dropped). */
export function nodeToString(node: XmlNode): string {
  // Explicit stack so deeply nested trees cannot overflow the call stack.
  type Frame =
    | { kind: "raw"; text: string }
    | { kind: "close"; tag: string }
    | { kind: "node"; value: XmlNode };
  const parts: string[] = [];
  const stack: Frame[] = [{ kind: "node", value: node }];
  while (stack.length > 0) {
    const frame = stack.pop() as Frame;
    if (frame.kind === "raw") {
      parts.push(frame.text);
      continue;
    }
    if (frame.kind === "close") {
      parts.push(`</${frame.tag}>`);
      continue;
    }
    const current = frame.value;
    if (!current || current.tag === "#document") {
      stack.push({ kind: "raw", text: escapeXml(current?.text || "") });
      const children = current?.children || [];
      for (let i = children.length - 1; i >= 0; i--) stack.push({ kind: "node", value: children[i] });
      continue;
    }
    const attrs = Object.entries(current.attrs)
      .filter(([key]) => !key.includes(":") || current.tag.includes(":"))
      .map(([key, value]) => ` ${key}="${escapeAttr(value)}"`)
      .join("");
    if (!current.text && current.children.length === 0) {
      parts.push(`<${current.tag}${attrs}/>`);
      continue;
    }
    parts.push(`<${current.tag}${attrs}>`);
    stack.push({ kind: "close", tag: current.tag });
    for (let i = current.children.length - 1; i >= 0; i--) {
      stack.push({ kind: "node", value: current.children[i] });
    }
    if (current.text) stack.push({ kind: "raw", text: escapeXml(current.text) });
  }
  return parts.join("");
}
