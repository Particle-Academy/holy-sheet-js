/**
 * Tiny isomorphic XML parser — enough to read OOXML and OpenDocument parts
 * (replacing PHP's SimpleXML). Namespace prefixes are stripped so nodes and
 * attributes are queried by local name, matching how the PHP reader accesses
 * SimpleXML.
 *
 * `parseXml(src, { namespaces: true })` additionally resolves namespaces and
 * keeps mixed content in order, which OpenDocument needs and OOXML does not:
 *
 *   - `ns` on every element, the namespace URI its prefix is bound to;
 *   - `nsAttrs`, attributes keyed `{uri}local` (plain `local` when unprefixed),
 *     because ODS puts `office:value-type` and `calcext:value-type` on the same
 *     cell and local names alone collide;
 *   - `content`, text runs and child elements in document order, because a
 *     paragraph's meaning depends on where its `text:s` falls between the text.
 *
 * Attribute values in that mode get XML attribute-value normalisation (a
 * literal tab, CR or LF is a space), as libxml and expat apply it. Without the
 * option nothing changes, so the xlsx path parses exactly as it always has.
 *
 * This is the one gate for a part of an uploaded file. A part carrying a DOCTYPE
 * is refused, because no real part has one and an internal subset is the entry
 * point for entity expansion. This parser has no entity machinery, so the point
 * here is that it refuses what the other engines refuse and takes no content
 * from inside a subset. Decode through `decodePart`, so the check sees what the
 * part actually says whatever encoding it uses. A test fails if `src/` decodes a
 * part or looks for a DOCTYPE anywhere else. `parseXml` THROWS
 * `UnsupportedFormatException` for a DOCTYPE before the root, as PHP and Python
 * do; malformed XML still reads as null.
 */

import { ArchiveRefused, UnsupportedFormatException } from "../exceptions";

/** Read only: an element without attributes or children shares one empty object with every other. */
export interface XmlNode {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
  /** Namespace URI. Only with `{ namespaces: true }`. */
  ns?: string;
  /** Attributes keyed `{uri}local`, or `local` when unprefixed. Only with `{ namespaces: true }`. */
  nsAttrs?: Record<string, string>;
  /** Text runs and child elements in document order. Only with `{ namespaces: true }`. */
  content?: Array<XmlNode | string>;
}

export interface ParseXmlOptions {
  namespaces?: boolean;
}

const XML_NS = "http://www.w3.org/XML/1998/namespace";

function localName(name: string): string {
  const idx = name.indexOf(":");
  return idx >= 0 ? name.slice(idx + 1) : name;
}

/** The local name of the tag whose inside is `src` from `start` to `end`, as `parseTag` reads it. */
function tagName(src: string, start: number, end: number): string {
  while (start < end && isSpace(src.charCodeAt(start))) start++;
  let i = start;
  let local = -1;
  for (; i < end; i++) {
    const code = src.charCodeAt(i);
    if (code === 58 && local < 0) local = i + 1;
    else if (isSpace(code)) break;
  }
  return src.slice(local < 0 ? start : local, i);
}

function unescapeXml(s: string): string {
  if (s.indexOf("&") < 0) return s;
  return s.replace(/&(#x?[0-9a-fA-F]+|\w+);/g, (m, ent: string) => {
    switch (ent) {
      case "amp":
        return "&";
      case "lt":
        return "<";
      case "gt":
        return ">";
      case "quot":
        return '"';
      case "apos":
        return "'";
      default:
        if (ent[0] === "#") {
          const code = ent[1] === "x" || ent[1] === "X" ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10);
          return Number.isFinite(code) ? String.fromCodePoint(code) : m;
        }
        return m;
    }
  });
}

function findTagEnd(src: string, from: number): number {
  let quote = "";
  for (let i = from; i < src.length; i++) {
    const ch = src[i]!;
    if (quote) {
      if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ">") {
      return i;
    }
  }
  return src.length;
}

const NO_ATTRS: Record<string, string> = Object.freeze({});
const NO_RAW: Array<[string, string]> = Object.freeze([]) as unknown as Array<[string, string]>;
const NO_CHILDREN: XmlNode[] = Object.freeze([]) as unknown as XmlNode[];
const NO_CONTENT: Array<XmlNode | string> = Object.freeze([]) as unknown as Array<XmlNode | string>;

/**
 * Elements inside each other, root included, before a part is malformed. It is
 * libxml's own bound, so all three ports call the same part malformed, and what
 * walks a tree by recursion cannot run out of stack.
 */
const MAX_DEPTH = 257;

/** The white space a pattern's `\s` matches. */
function isSpace(code: number): boolean {
  if (code < 128) return code === 32 || (code >= 9 && code <= 13);
  return code === 0xa0 || code === 0x1680 || (code >= 0x2000 && code <= 0x200a) || code === 0x2028 || code === 0x2029
    || code === 0x202f || code === 0x205f || code === 0x3000 || code === 0xfeff;
}

/**
 * Each `name = "value"` in `src` from `at`, in order: a name is anything but
 * white space, `=` and `/`, and what is not such a pair is stepped over. One
 * pass: the pattern this replaced started again at every character of a long
 * run without an `=`, so 100 KB of one held a read for over a minute.
 */
function eachAttribute(src: string, at: number, visit: (name: string, value: string) => void): void {
  const n = src.length;
  let noDouble = false;
  let noSingle = false;
  while (at < n) {
    let code = src.charCodeAt(at);
    if (code === 61 || code === 47 || isSpace(code)) {
      at++;
      continue;
    }
    const start = at;
    do code = src.charCodeAt(++at); while (at < n && code !== 61 && code !== 47 && !isSpace(code));
    const nameEnd = at;
    let i = at;
    while (i < n && isSpace(src.charCodeAt(i))) i++;
    at = i;
    if (src.charCodeAt(i) !== 61) continue;
    i++;
    while (i < n && isSpace(src.charCodeAt(i))) i++;
    at = i;
    const quote = src.charCodeAt(i);
    if (quote !== 34 && quote !== 39) continue;
    if (quote === 34 ? noDouble : noSingle) continue;
    const close = src.indexOf(quote === 34 ? '"' : "'", i + 1);
    if (close < 0) {
      // None after this one either, so it is never searched for twice.
      if (quote === 34) noDouble = true;
      else noSingle = true;
      continue;
    }
    visit(src.slice(start, nameEnd), src.slice(i + 1, close));
    at = close + 1;
  }
}

interface RawTag {
  name: string;
  attrs: Record<string, string>;
  raw: Array<[string, string]>;
}

function parseTag(inner: string): RawTag {
  const trimmed = inner.trim();
  let i = 0;
  while (i < trimmed.length && !isSpace(trimmed.charCodeAt(i))) i++;
  const name = trimmed.slice(0, i);
  if (i === trimmed.length) return { name, attrs: NO_ATTRS, raw: NO_RAW };
  const attrs: Record<string, string> = {};
  const raw: Array<[string, string]> = [];
  eachAttribute(trimmed, i, (key, value) => {
    // A line break or tab as it stands in an attribute is a space, as every XML
    // parser reads it. One written as a character reference is kept.
    if (/[\t\n\r]/.test(value)) value = value.replace(/\r\n|[\t\n\r]/g, " ");
    attrs[localName(key)] = unescapeXml(value);
    raw.push([key, value]);
  });
  return { name, attrs, raw };
}

const UTF8 = new TextDecoder();

/**
 * The encoding a part is written in, or null when this port cannot decode it.
 * Reads the byte order first, as an XML parser does, then the declaration.
 */
function partEncoding(b: Uint8Array): string | null {
  if (b[0] === 0xff && b[1] === 0xfe) return b[2] === 0 && b[3] === 0 ? null : "utf-16le";
  if (b[0] === 0xfe && b[1] === 0xff) return "utf-16be";
  if (b[0] === 0 && b[1] === 0) return null;
  if (b[0] === 0x3c && b[1] === 0) return b[2] === 0 ? null : "utf-16le";
  if (b[0] === 0 && b[1] === 0x3c) return "utf-16be";
  const start = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf ? 3 : 0;
  const head = String.fromCharCode(...b.subarray(start, start + 200));
  const label = /^<\?xml\s[^>]*?encoding\s*=\s*["']([A-Za-z0-9._-]+)["']/.exec(head)?.[1]?.toLowerCase();
  // Bytes that got this far are not UTF-16, whatever the declaration claims.
  if (label === undefined || label === "utf-8" || label.startsWith("utf-16") || label === "utf16") return "utf-8";
  try {
    new TextDecoder(label);
    return label;
  } catch {
    return null;
  }
}

/** V8's longest string, in UTF-16 code units (0x1fffffe8). */
export const MAX_STRING_LENGTH = 536870888;

function decodeOrNull(bytes: Uint8Array): string | null {
  const encoding = partEncoding(bytes);
  if (encoding === null) return null;
  try {
    return encoding === "utf-8" ? UTF8.decode(bytes) : new TextDecoder(encoding).decode(bytes);
  } catch (e) {
    // A part decoding to more characters than one string can hold cannot be
    // read by this port at any limit. Refused as the archive limit it is, before
    // any parse, rather than escaping as V8's bare Error: measured, the
    // 1,000,000 x 10 workbook's 553,315,173-byte sheet part did exactly that.
    if (e instanceof Error && /string longer than/i.test(e.message)) {
      throw new ArchiveRefused("archive_limit", "maxPartBytes", MAX_STRING_LENGTH, bytes.length,
        `a ${bytes.length.toLocaleString("en-US")}-byte part decodes to longer than this JavaScript runtime can hold in one string (${MAX_STRING_LENGTH.toLocaleString("en-US")} characters); read it with the PHP or Python package`);
    }
    throw e;
  }
}

/** A part's text, or "" when this port cannot decode it, which parses as nothing. */
export function decodePart(bytes: Uint8Array): string {
  return decodeOrNull(bytes) ?? "";
}

/** Whether a part is refused, as opposed to merely malformed or fine. */
export function partIsRefused(bytes: Uint8Array): boolean {
  const text = decodeOrNull(bytes);
  return text === null || walk(text).refused;
}

/**
 * The part's root, or null when it is empty or malformed.
 *
 * @throws UnsupportedFormatException when a DOCTYPE comes before the root. Read
 *   as an absent part, a worksheet carrying one came back as an EMPTY sheet
 *   (PHP 2.11.5 raises too). Any other declaration is still refused, and still
 *   reads as absent, because PHP's libxml and Python's expat call it malformed.
 */
export function parseXml(src: string, options: ParseXmlOptions = {}): XmlNode | null {
  const walked = walk(src, options);
  if (walked.doctype) throw UnsupportedFormatException.refusedPart();
  return walked.root;
}

/**
 * A worksheet's metadata with each cell delivered and released as it closes.
 * Uses the same walk twice: first to preserve all refusal/malformed behaviour
 * before a caller charges repeated strings, then to collect cells. Neither
 * pass retains a whole row. No browser-specific or Node-specific parser.
 * @internal
 */
export function parseWorksheet(src: string, cell: (node: XmlNode) => void): XmlNode | null {
  const checked = walk(src, {}, (_node, parents) => parents.length === 1);
  if (checked.doctype) throw UnsupportedFormatException.refusedPart();
  if (!checked.root) return null;
  let firstData: XmlNode | undefined;
  const streamed = walk(src, {}, (node, parents) => {
    if (parents[0]?.children[0] !== parents[1]) return true;
    const data = parents[2];
    if (!firstData) {
      if (data?.name === "sheetData") firstData = el(parents[1], "sheetData");
      else if (parents.length === 2 && node.name === "sheetData") firstData = node;
    }
    const ownData = data !== undefined && data === firstData;
    if (parents.length === 4 && ownData && parents[3]!.name === "row" && node.name === "c") {
      cell(node);
      return false;
    }
    if (parents.length === 3 && ownData && node.name === "row") {
      node.children = NO_CHILDREN;
      node.text = "";
      return node.attrs["ht"] !== undefined || node.attrs["hidden"] !== undefined;
    }
    return true;
  });
  if (streamed.doctype) throw UnsupportedFormatException.refusedPart();
  return streamed.root;
}

/**
 * Stream a part's elements without building nodes: `visit(depth, name, attrs)`
 * for every element of the root (depth 0) down to `maxDepth`, by local name,
 * with attributes parsed only for those. Deeper tags are only stepped over.
 * Tokenises exactly as `parseXml` does, so it sees the elements the parse would
 * build; it is how a read counts a part BEFORE the parse that holds all of it
 * (a 275 MB worksheet parses into about 6 GB of nodes). A DOCTYPE before the
 * root throws, as `parseXml` does; any other declaration ends the scan.
 * `every(depth, name)` is called first, for each element however deep.
 */
export function scanXml(
  src: string,
  maxDepth: number,
  visit: (depth: number, name: string, attrs: Record<string, string>) => void,
  every?: (depth: number, name: string) => void,
): void {
  scanTags(src, (depth, start, end) => {
    every?.(depth, tagName(src, start, end));
    if (depth > maxDepth) return;
    const { name, attrs } = parseTag(src.slice(start, end));
    visit(depth, localName(name), attrs);
  });
}

/**
 * Refuse a part that would parse into too much, BEFORE it is parsed: `elements`
 * is called with the running count of its elements, and throws.
 */
export function countXml(src: string, elements: (count: number) => void): void {
  let count = 0;
  // Past the end of the root too: the parse goes through whatever follows it.
  scanTags(src, () => elements(++count), true);
}

/** Every element of the root (or of the whole part) with its depth and where the text inside its `<` and `>` starts and ends. */
function scanTags(src: string, tag: (depth: number, start: number, end: number) => void, all = false): void {
  let i = 0;
  const n = src.length;
  let depth = -1; // -1: before the root; 0: inside the root
  let seenRoot = false;
  while (i < n) {
    const lt = src.indexOf("<", i);
    if (lt < 0) return;
    i = lt;
    if (src.startsWith("<!--", i)) {
      const end = src.indexOf("-->", i + 4); // `<!-->` only begins one
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (src.startsWith("<![CDATA[", i)) {
      const end = src.indexOf("]]>", i);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (src.startsWith("<?", i)) {
      const end = src.indexOf("?>", i);
      i = end < 0 ? n : end + 2;
      continue;
    }
    if (src.startsWith("<!", i)) {
      if (!seenRoot && src.slice(i, i + 9).toLowerCase() === "<!doctype") throw UnsupportedFormatException.refusedPart();
      return;
    }
    if (src[i + 1] === "/") {
      const end = src.indexOf(">", i);
      if (depth >= 0) depth--;
      // parseXml keeps only the first top-level element; so does this.
      if (depth < 0 && seenRoot && !all) return;
      i = end < 0 ? n : end + 1;
      continue;
    }
    const end = findTagEnd(src, i + 1);
    const selfClosing = src[end - 1] === "/";
    depth++;
    if (depth === 0 && seenRoot && !all) return;
    seenRoot = true;
    tag(depth, i + 1, selfClosing ? end - 1 : end);
    if (selfClosing) {
      depth--;
      if (depth < 0 && !all) return;
    }
    i = end + 1;
  }
}

function walk(
  src: string,
  options: ParseXmlOptions = {},
  onClosed?: (node: XmlNode, parents: readonly XmlNode[]) => boolean,
): { root: XmlNode | null; refused: boolean; doctype?: boolean } {
  const namespaces = options.namespaces === true;
  let i = 0;
  const n = src.length;
  const root: XmlNode = { name: "#root", attrs: {}, children: [], text: "" };
  if (namespaces) root.content = [];
  const stack: XmlNode[] = [root];
  const scope = new NamespaceScope();

  const closed = onClosed ? (node: XmlNode): void => {
    const parent = stack[stack.length - 1]!;
    if (!onClosed(node, stack) && parent.children[parent.children.length - 1] === node) parent.children.pop();
  } : null;

  const appendText = (text: string): void => {
    const top = stack[stack.length - 1]!;
    if (top === root) return;
    top.text += text;
    if (namespaces && text !== "") addContent(top, text);
  };

  while (i < n) {
    if (src[i] === "<") {
      if (src.startsWith("<!--", i)) {
        const end = src.indexOf("-->", i + 4); // `<!-->` only begins one
        i = end < 0 ? n : end + 3;
        continue;
      }
      if (src.startsWith("<![CDATA[", i)) {
        const end = src.indexOf("]]>", i);
        appendText(src.slice(i + 9, end < 0 ? n : end));
        i = end < 0 ? n : end + 3;
        continue;
      }
      if (src.startsWith("<?", i)) {
        const end = src.indexOf("?>", i);
        i = end < 0 ? n : end + 2;
        continue;
      }
      // A declaration: a DOCTYPE, or nothing a part may hold. Refused here rather
      // than skipped, because its end cannot be found without parsing its subset.
      // `doctype` marks the case the other engines raise on: a DOCTYPE in the
      // prolog, before any element.
      if (src.startsWith("<!", i)) {
        const doctype = root.children.length === 0 && src.slice(i, i + 9).toLowerCase() === "<!doctype";
        return { root: null, refused: true, doctype };
      }
      if (src[i + 1] === "/") {
        const end = src.indexOf(">", i);
        if (stack.length > 1) {
          const node = stack.pop()!;
          if (namespaces) scope.close();
          closed?.(node);
        }
        i = end < 0 ? n : end + 1;
        continue;
      }
      const end = findTagEnd(src, i + 1);
      const tagContent = src.slice(i + 1, end);
      const selfClosing = tagContent.endsWith("/");
      const { name, attrs, raw } = parseTag(selfClosing ? tagContent.slice(0, -1) : tagContent);
      const node: XmlNode = { name: localName(name), attrs, children: NO_CHILDREN, text: "" };
      const parent = stack[stack.length - 1]!;
      if (stack.length > MAX_DEPTH) return { root: null, refused: false };
      // Only the first top-level element is the document; another is not kept.
      const kept = parent !== root || root.children.length === 0;
      if (kept) {
        if (parent.children === NO_CHILDREN) parent.children = [node];
        else parent.children.push(node);
      }

      if (namespaces) {
        resolveNamespaces(node, name, raw, scope);
        if (kept) addContent(parent, node);
      }
      if (!selfClosing) {
        stack.push(node);
      } else {
        if (namespaces) scope.close();
        closed?.(node);
      }
      i = end + 1;
    } else {
      const next = src.indexOf("<", i);
      const stop = next < 0 ? n : next;
      appendText(unescapeXml(src.slice(i, stop)));
      i = stop;
    }
  }

  // The existing reader also keeps an unclosed tree. Finish callbacks in the
  // same inside-out order without making that input stricter than before.
  if (closed) while (stack.length > 1) closed(stack.pop()!);
  return { root: root.children[0] ?? null, refused: false };
}

function addContent(node: XmlNode, item: XmlNode | string): void {
  if (node.content === NO_CONTENT) node.content = [item];
  else node.content!.push(item);
}

/**
 * The namespace each prefix is bound to at one point of the walk. An element
 * adds what it declares and takes it back when it closes. The table is never
 * copied: a copy for every element that declares one made a 1 MB part of nested
 * declarations take gigabytes.
 */
class NamespaceScope {
  private readonly bound = new Map<string, string>([["xml", XML_NS]]);
  /** For each open element, what its declarations replaced; null for the usual one that has none. */
  private readonly replaced: Array<Array<[string, string | undefined]> | null> = [];

  open(raw: Array<[string, string]>): void {
    let before: Array<[string, string | undefined]> | null = null;
    for (const [key, value] of raw) {
      if (key !== "xmlns" && !key.startsWith("xmlns:")) continue;
      const prefix = key === "xmlns" ? "" : key.slice(6);
      (before ??= []).push([prefix, this.bound.get(prefix)]);
      this.bound.set(prefix, unescapeXml(value));
    }
    this.replaced.push(before);
  }

  close(): void {
    const before = this.replaced.pop() ?? null;
    if (before === null) return;
    for (let i = before.length - 1; i >= 0; i--) {
      const [prefix, uri] = before[i]!;
      if (uri === undefined) this.bound.delete(prefix);
      else this.bound.set(prefix, uri);
    }
  }

  uri(prefix: string): string {
    return this.bound.get(prefix) ?? "";
  }
}

function resolveNamespaces(
  node: XmlNode,
  qname: string,
  raw: Array<[string, string]>,
  scope: NamespaceScope,
): void {
  scope.open(raw);

  const colon = qname.indexOf(":");
  node.ns = scope.uri(colon >= 0 ? qname.slice(0, colon) : "");
  node.content = NO_CONTENT;
  node.nsAttrs = NO_ATTRS;
  if (raw.length === 0) return;

  const nsAttrs: Record<string, string> = {};
  for (const [key, value] of raw) {
    if (key === "xmlns" || key.startsWith("xmlns:")) continue;
    const idx = key.indexOf(":");
    const normalised = unescapeXml(value.replace(/[\t\n\r]/g, " "));
    if (idx < 0) {
      nsAttrs[key] = normalised;
    } else {
      nsAttrs[`{${scope.uri(key.slice(0, idx))}}${key.slice(idx + 1)}`] = normalised;
    }
  }
  node.nsAttrs = nsAttrs;
}

/** First child element with the given local name. */
export function el(node: XmlNode | null | undefined, name: string): XmlNode | undefined {
  return node?.children.find((c) => c.name === name);
}

/** All child elements with the given local name. */
export function els(node: XmlNode | null | undefined, name: string): XmlNode[] {
  return node ? node.children.filter((c) => c.name === name) : [];
}

/** Attribute by local name, or undefined. */
export function at(node: XmlNode | null | undefined, name: string): string | undefined {
  return node?.attrs[name];
}
