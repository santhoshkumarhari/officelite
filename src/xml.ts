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

export function escapeXml(value: unknown): string {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function escapeAttr(value: unknown): string {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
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
    for (const [key, value] of Object.entries(attrs)) {
      if (value == null || value === false) continue;
      attrString += ` ${key}="${escapeAttr(value === true ? "true" : value)}"`;
    }
  }
  const flat = children.flat(Infinity) as unknown[];
  const inner = flat.map(renderChild).join("");
  if (!inner) return `<${name}${attrString}/>`;
  return `<${name}${attrString}>${inner}</${name}>`;
}

export const XML_DECL =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/* ------------------------------------------------------------------ */
/* Parser                                                              */
/* ------------------------------------------------------------------ */

function parseAttrs(source: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const re = /([^\s=/>]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]*)))?/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(source))) {
    const name = m[1];
    const value = decodeEntities(m[2] ?? m[3] ?? m[4] ?? "");
    attrs[name] = value;
    const local = localName(name);
    if (!(local in attrs)) attrs[local] = value;
  }
  return attrs;
}

/**
 * Parse XML text into a node tree. Returns the root element node
 * (or a synthetic `#document` node when there is no single root).
 * Lenient: mismatched closing tags auto-close open elements.
 */
export function parseXml(input: string | Uint8Array): XmlNode {
  const text =
    typeof input === "string" ? input : new TextDecoder().decode(input);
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
      // Opening or self-closing tag: find '>' respecting quotes.
      let j = lt + 1;
      let quote: string | null = null;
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
      const inside = text.slice(lt + 1, j);
      const selfClosing = /\/\s*$/.test(inside);
      const body = (selfClosing ? inside.replace(/\/\s*$/, "") : inside).trim();
      const spaceIdx = body.search(/\s/);
      const tag = spaceIdx === -1 ? body : body.slice(0, spaceIdx);
      const attrSource = spaceIdx === -1 ? "" : body.slice(spaceIdx + 1);
      const node: XmlNode = {
        tag,
        local: localName(tag),
        attrs: parseAttrs(attrSource),
        children: [],
        text: "",
      };
      top().children.push(node);
      if (!selfClosing) stack.push(node);
      i = j + 1;
    }
  }

  if (root.children.length === 1 && root.text.trim() === "") return root.children[0];
  return root;
}

/** All descendant text (including children's), like DOM textContent. */
export function textContent(node: XmlNode | null | undefined): string {
  if (!node) return "";
  let out = node.text || "";
  for (const childNode of node.children) out += textContent(childNode);
  return out;
}

export function find(
  node: XmlNode | null | undefined,
  local: string
): XmlNode | null {
  if (!node) return null;
  if (node.local === local) return node;
  for (const childNode of node.children) {
    const hit = find(childNode, local);
    if (hit) return hit;
  }
  return null;
}

export function findAll(
  node: XmlNode | null | undefined,
  local: string,
  out: XmlNode[] = []
): XmlNode[] {
  if (!node) return out;
  for (const childNode of node.children) {
    if (childNode.local === local) out.push(childNode);
    findAll(childNode, local, out);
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
  if (!node || node.tag === "#document") {
    return (node?.children || []).map(nodeToString).join("") + escapeXml(node?.text || "");
  }
  const attrs = Object.entries(node.attrs)
    .filter(([key]) => !key.includes(":") || node.tag.includes(":"))
    .map(([key, value]) => ` ${key}="${escapeAttr(value)}"`)
    .join("");
  const inner = escapeXml(node.text) + node.children.map(nodeToString).join("");
  if (!inner) return `<${node.tag}${attrs}/>`;
  return `<${node.tag}${attrs}>${inner}</${node.tag}>`;
}
