import type { Diagnostic } from "./types";

export const KNOWN_NAMESPACES: Record<string, string> = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  wp14: "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  w15: "http://schemas.microsoft.com/office/word/2012/wordml",
  w16: "http://schemas.microsoft.com/office/word/2018/wordml",
  w16cid: "http://schemas.microsoft.com/office/word/2016/wordml/cid",
  w16se: "http://schemas.microsoft.com/office/word/2015/wordml/symex",
  w16cex: "http://schemas.microsoft.com/office/word/2018/wordml/cex",
  w16sdtdh: "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
  w10: "urn:schemas-microsoft-com:office:word",
  wpc: "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
  wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  wpi: "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
  wne: "http://schemas.microsoft.com/office/word/2006/wordml",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  dgm: "http://schemas.openxmlformats.org/drawingml/2006/diagram",
  cx: "http://schemas.microsoft.com/office/drawing/2014/chartex",
  dc: "http://purl.org/dc/elements/1.1/",
  dcterms: "http://purl.org/dc/terms/",
  dcmitype: "http://purl.org/dc/dcmitype/",
  xsi: "http://www.w3.org/2001/XMLSchema-instance",
  cp: "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  vt: "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
  xml: "http://www.w3.org/XML/1998/namespace",
};

const HTML_ENTITIES: Record<string, string> = {
  nbsp: "&#160;",
  mdash: "&#8212;",
  ndash: "&#8211;",
  hellip: "&#8230;",
  copy: "&#169;",
  reg: "&#174;",
  trade: "&#8482;",
  lsquo: "&#8216;",
  rsquo: "&#8217;",
  ldquo: "&#8220;",
  rdquo: "&#8221;",
  bull: "&#8226;",
  middot: "&#183;",
  times: "&#215;",
  divide: "&#247;",
  plusmn: "&#177;",
  deg: "&#176;",
  para: "&#182;",
  sect: "&#167;",
  euro: "&#8364;",
  pound: "&#163;",
  yen: "&#165;",
  cent: "&#162;",
  laquo: "&#171;",
  raquo: "&#187;",
};

// 128-byte ASCII lookup tables for branchless, allocation-free XML tokenizing
// Bit 1 = whitespace, Bit 2 = nameStartChar, Bit 4 = nameChar
const ASCII_LUT = new Uint8Array(128);
ASCII_LUT[9] = 1;  // \t
ASCII_LUT[10] = 1; // \n
ASCII_LUT[13] = 1; // \r
ASCII_LUT[32] = 1; // space
for (let c = 65; c <= 90; c++) ASCII_LUT[c] = 6;  // A-Z
for (let c = 97; c <= 122; c++) ASCII_LUT[c] = 6; // a-z
ASCII_LUT[95] = 6; // _
ASCII_LUT[58] = 6; // :
for (let c = 48; c <= 57; c++) ASCII_LUT[c] = 4;  // 0-9
ASCII_LUT[45] = 4; // -
ASCII_LUT[46] = 4; // .

function isWsCode(c: number): boolean {
  return c < 128 ? (ASCII_LUT[c] & 1) !== 0 : false;
}
function isNameStartCode(c: number): boolean {
  return c < 128 ? (ASCII_LUT[c] & 2) !== 0 : c >= 0xc0;
}
function isNameCode(c: number): boolean {
  return c < 128 ? (ASCII_LUT[c] & 4) !== 0 : c >= 0xc0;
}

const ILLEGAL_XML_RE = /[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/;
const CHAR_REF_RE = /&#(x[0-9a-fA-F]+|[0-9]+);/g;
const NAMED_ENTITY_RE = /&([a-zA-Z]+);/g;
const BARE_AMP_RE = /&(?!amp;|lt;|gt;|quot;|apos;|#[0-9]+;|#x[0-9a-fA-F]+;)/g;
const XML_ENTITY_UNESC_RE = /&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z_][\w.-]*);/g;
const ESC_TEXT_TEST = /[&<>]/;
const ESC_ATTR_TEST = /[&<>"\r\n\t]/;

export interface XmlTextNode {
  kind: "text";
  value: string;
}

export interface XmlElement {
  kind: "element";
  name: string;
  ln: string; // cached localName for O(1) comparison without string slicing
  attrs: Map<string, string>;
  children: XmlNode[];
}

export type XmlNode = XmlElement | XmlTextNode;

export function localName(qname: string): string {
  const idx = qname.indexOf(":");
  return idx >= 0 ? qname.slice(idx + 1) : qname;
}

export function prefixOf(qname: string): string {
  const idx = qname.indexOf(":");
  return idx >= 0 ? qname.slice(0, idx) : "";
}

export function makeElement(name: string, attrs?: Record<string, string>, children?: XmlNode[]): XmlElement {
  const map = new Map<string, string>();
  if (attrs) {
    for (const k in attrs) {
      map.set(k, attrs[k]);
    }
  }
  const colon = name.indexOf(":");
  return {
    kind: "element",
    name,
    ln: colon >= 0 ? name.slice(colon + 1) : name,
    attrs: map,
    children: children ? [...children] : [],
  };
}

export function makeText(value: string): XmlTextNode {
  return { kind: "text", value };
}

export function childElements(el: XmlElement, matchName?: string): XmlElement[] {
  const out: XmlElement[] = [];
  const chs = el.children;
  for (let i = 0; i < chs.length; i++) {
    const ch = chs[i];
    if (ch.kind === "element") {
      if (!matchName || ch.ln === matchName || ch.name === matchName) {
        out.push(ch);
      }
    }
  }
  return out;
}

export function firstChild(el: XmlElement, matchName: string): XmlElement | undefined {
  const chs = el.children;
  for (let i = 0; i < chs.length; i++) {
    const ch = chs[i];
    if (ch.kind === "element" && (ch.ln === matchName || ch.name === matchName)) {
      return ch;
    }
  }
  return undefined;
}

export function findAll(root: XmlElement, matchName: string): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (node: XmlElement) => {
    const chs = node.children;
    for (let i = 0; i < chs.length; i++) {
      const ch = chs[i];
      if (ch.kind === "element") {
        if (ch.ln === matchName || ch.name === matchName) {
          out.push(ch);
        }
        if (ch.children.length > 0) walk(ch);
      }
    }
  };
  walk(root);
  return out;
}

export function getAttr(el: XmlElement, name: string): string | undefined {
  const attrs = el.attrs;
  if (attrs.size === 0) return undefined;
  const direct = attrs.get(name);
  if (direct !== undefined) return direct;
  const colon = name.indexOf(":");
  const ln = colon >= 0 ? name.slice(colon + 1) : name;
  for (const [k, v] of attrs) {
    const kc = k.indexOf(":");
    if ((kc >= 0 ? k.slice(kc + 1) : k) === ln) return v;
  }
  return undefined;
}

export function getTextContent(el: XmlElement): string {
  const chs = el.children;
  if (chs.length === 0) return "";
  if (chs.length === 1 && chs[0].kind === "text") return chs[0].value;
  let out = "";
  const walk = (n: XmlElement) => {
    const list = n.children;
    for (let i = 0; i < list.length; i++) {
      const ch = list[i];
      if (ch.kind === "text") out += ch.value;
      else if (ch.children.length > 0) walk(ch);
    }
  };
  walk(el);
  return out;
}

export function cloneElement(el: XmlElement): XmlElement {
  return {
    kind: "element",
    name: el.name,
    ln: el.ln,
    attrs: new Map(el.attrs),
    children: el.children.map((ch) => (ch.kind === "text" ? { kind: "text", value: ch.value } : cloneElement(ch))),
  };
}

export function decodeXmlBytes(bytes: Uint8Array): { text: string; encodingNote?: string } {
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return { text: new TextDecoder("utf-8", { fatal: false }).decode(bytes.subarray(3)), encodingNote: "UTF-8 BOM stripped" };
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return { text: new TextDecoder("utf-16le", { fatal: false }).decode(bytes.subarray(2)), encodingNote: "UTF-16 LE converted to UTF-8" };
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return { text: new TextDecoder("utf-16be", { fatal: false }).decode(bytes.subarray(2)), encodingNote: "UTF-16 BE converted to UTF-8" };
  }
  return { text: new TextDecoder("utf-8", { fatal: false }).decode(bytes) };
}

function isIllegalXmlChar(cp: number): boolean {
  if (cp >= 0x20 && cp <= 0xd7ff) return false;
  if (cp === 0x09 || cp === 0x0a || cp === 0x0d) return false;
  if (cp >= 0xe000 && cp <= 0xfffd) return false;
  if (cp >= 0x10000 && cp <= 0x10ffff) return false;
  return true;
}

function unescapeXmlEntities(raw: string): string {
  if (raw.indexOf("&") < 0) return raw; // O(1) fast path: skip regex on 99% of text/attrs!
  return raw.replace(XML_ENTITY_UNESC_RE, (full, body: string) => {
    if (body === "amp") return "&";
    if (body === "lt") return "<";
    if (body === "gt") return ">";
    if (body === "quot") return '"';
    if (body === "apos") return "'";
    const c0 = body.charCodeAt(0);
    if (c0 === 35) { // '#'
      const c1 = body.charCodeAt(1);
      const cp = (c1 === 120 || c1 === 88) ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      if (!Number.isNaN(cp) && !isIllegalXmlChar(cp)) return String.fromCodePoint(cp);
      return "";
    }
    const htmlEnt = HTML_ENTITIES[body];
    if (htmlEnt) {
      const cp = parseInt(htmlEnt.slice(2, -1), 10);
      return String.fromCodePoint(cp);
    }
    return full;
  });
}

export function escapeXmlText(s: string): string {
  if (!ESC_TEXT_TEST.test(s)) return s;
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

export function escapeXmlAttr(s: string): string {
  if (!ESC_ATTR_TEST.test(s)) return s;
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\r/g, "&#xD;")
    .replace(/\n/g, "&#xA;")
    .replace(/\t/g, "&#x9;");
}

export function serializeXml(root: XmlElement, includeDecl = true): string {
  const parts: string[] = includeDecl ? ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'] : [];
  const emit = (el: XmlElement) => {
    parts.push("<", el.name);
    if (el.attrs.size > 0) {
      for (const [k, v] of el.attrs) {
        parts.push(" ", k, '="', escapeXmlAttr(v), '"');
      }
    }
    const chs = el.children;
    if (chs.length === 0) {
      parts.push("/>");
      return;
    }
    parts.push(">");
    for (let i = 0; i < chs.length; i++) {
      const ch = chs[i];
      if (ch.kind === "text") {
        parts.push(escapeXmlText(ch.value));
      } else {
        emit(ch);
      }
    }
    parts.push("</", el.name, ">");
  };
  emit(root);
  return parts.join("");
}

export function parseAndRepairXml(
  input: Uint8Array | string,
  partName: string,
  diagnostics: Diagnostic[],
): { root: XmlElement | null; repairedText: string; hadIssues: boolean } {
  let diagIdx = 0;
  for (let i = 0; i < diagnostics.length; i++) {
    if (diagnostics[i].layer === "xml") diagIdx++;
  }
  let hadIssues = false;

  const pushDiag = (
    severity: Diagnostic["severity"],
    rule: string,
    message: string,
    fixApplied: string,
    beforeSnippet?: string,
    afterSnippet?: string,
    contextText?: string,
    searchPhrase?: string,
  ) => {
    hadIssues = true;
    diagnostics.push({
      id: `XML-${String(++diagIdx).padStart(3, "0")}`,
      severity,
      layer: "xml",
      rule,
      part: partName,
      contextText,
      searchPhrase,
      wordFixHint: searchPhrase
        ? `In Word, search (Ctrl/Cmd+F) for "${searchPhrase.slice(0, 60)}" to inspect this paragraph.`
        : undefined,
      message,
      fixApplied,
      repaired: true,
      beforeSnippet,
      afterSnippet,
    });
  };

  const snippetAroundOffset = (src: string, idx: number): { ctx: string; phrase?: string } => {
    const start = Math.max(0, idx - 180);
    const end = Math.min(src.length, idx + 180);
    const win = src
      .slice(start, end)
      .replace(/^[^<]*>/, " ")
      .replace(/<[^>]*$/, " ");
    const stripped = win.replace(/<[^>]+>/g, " ").replace(/&#?\w+;/g, " ").replace(/\s+/g, " ").trim();
    const ctx = stripped ? stripped.slice(0, 140) : win.slice(0, 120);
    const phrase = stripped.length >= 4 ? stripped.slice(0, 48).trim() : undefined;
    return { ctx, phrase };
  };

  let raw: string;
  if (typeof input === "string") {
    raw = input;
  } else {
    const dec = decodeXmlBytes(input);
    raw = dec.text;
    if (dec.encodingNote) {
      pushDiag("info", "XML 1.0 §4.3.3", `Non-canonical XML byte encoding detected (${dec.encodingNote}).`, "Normalized part encoding to UTF-8 without BOM.");
    }
  }

  // 1. Strip illegal XML 1.0 control characters and lone surrogates (ZERO-ALLOC fast path when clean!)
  if (ILLEGAL_XML_RE.test(raw)) {
    let illegalCount = 0;
    let firstIllegalIdx = -1;
    const chunks: string[] = [];
    let segStart = 0;
    const n = raw.length;
    for (let i = 0; i < n; i++) {
      const code = raw.charCodeAt(i);
      if (code >= 0xd800 && code <= 0xdbff) {
        const next = i + 1 < n ? raw.charCodeAt(i + 1) : 0;
        if (next >= 0xdc00 && next <= 0xdfff) {
          i++;
          continue;
        }
        if (firstIllegalIdx < 0) firstIllegalIdx = i;
        if (i > segStart) chunks.push(raw.slice(segStart, i));
        segStart = i + 1;
        illegalCount++;
        continue;
      }
      if ((code >= 0xdc00 && code <= 0xdfff) || isIllegalXmlChar(code)) {
        if (firstIllegalIdx < 0) firstIllegalIdx = i;
        if (i > segStart) chunks.push(raw.slice(segStart, i));
        segStart = i + 1;
        illegalCount++;
      }
    }
    if (illegalCount > 0) {
      const sn = firstIllegalIdx >= 0 ? snippetAroundOffset(raw, firstIllegalIdx) : { ctx: "" };
      if (segStart < n) chunks.push(raw.slice(segStart));
      raw = chunks.join("");
      pushDiag(
        "critical",
        "XML 1.0 §2.2",
        `Found ${illegalCount} illegal XML 1.0 control character(s) or lone surrogate(s) (forbidden by Word/MSXML).`,
        `Stripped all ${illegalCount} forbidden character(s).`,
        undefined,
        undefined,
        sn.ctx ? `Near text: "${sn.ctx}"` : undefined,
        sn.phrase,
      );
    }
  }

  // 2–4. Entity sanitization (skip all regexes if there is no '&' anywhere in the XML part!)
  if (raw.indexOf("&") >= 0) {
    let badCharRefCount = 0;
    if (raw.indexOf("&#") >= 0) {
      raw = raw.replace(CHAR_REF_RE, (full, num: string) => {
        const c0 = num.charCodeAt(0);
        const cp = (c0 === 120 || c0 === 88) ? parseInt(num.slice(1), 16) : parseInt(num, 10);
        if (Number.isNaN(cp) || isIllegalXmlChar(cp)) {
          badCharRefCount++;
          return "";
        }
        return full;
      });
      if (badCharRefCount > 0) {
        pushDiag(
          "critical",
          "XML 1.0 §2.2 / §4.1",
          `Found ${badCharRefCount} illegal numeric character reference(s) (e.g. &#0;, &#x0B;).`,
          "Removed illegal numeric character references.",
        );
      }
    }

    let htmlEntityCount = 0;
    raw = raw.replace(NAMED_ENTITY_RE, (full, name: string) => {
      if (name === "amp" || name === "lt" || name === "gt" || name === "quot" || name === "apos") return full;
      const rep = HTML_ENTITIES[name];
      if (rep) {
        htmlEntityCount++;
        return rep;
      }
      return full;
    });
    if (htmlEntityCount > 0) {
      pushDiag(
        "error",
        "XML 1.0 §4.1",
        `Found ${htmlEntityCount} undefined HTML named entity reference(s) (e.g. &nbsp;, &mdash;).`,
        "Replaced HTML named entities with valid XML numeric character references.",
      );
    }

    let bareAmpCount = 0;
    let firstAmpOffset = -1;
    const rawBeforeAmp = raw;
    raw = raw.replace(BARE_AMP_RE, (_m, off: number) => {
      if (firstAmpOffset < 0) firstAmpOffset = off;
      bareAmpCount++;
      return "&amp;";
    });
    if (bareAmpCount > 0) {
      const sn = firstAmpOffset >= 0 ? snippetAroundOffset(rawBeforeAmp, firstAmpOffset) : { ctx: "" };
      pushDiag(
        "critical",
        "XML 1.0 §2.4",
        `Found ${bareAmpCount} unescaped ampersand(s) ('&') in XML content or attributes.`,
        "Escaped bare '&' as '&amp;'.",
        undefined,
        undefined,
        sn.ctx ? `Near text: "${sn.ctx}"` : undefined,
        sn.phrase,
      );
    }
  }

  // 5. Strip stray leading garbage before first '<'
  const firstLt = raw.indexOf("<");
  if (firstLt > 0) {
    const prefix = raw.slice(0, firstLt);
    if (prefix.trim().length > 0) {
      pushDiag(
        "error",
        "XML 1.0 §2.1",
        `Found ${prefix.trim().length} stray character(s) before root XML markup.`,
        "Stripped leading garbage before XML declaration/root.",
        prefix.slice(0, 60),
        "",
      );
      raw = raw.slice(firstLt);
    }
  }

  // 6. Allocation-minimized, charCode-driven Stack-Balancing XML Tokenizer & Parser
  const stack: XmlElement[] = [];
  let root: XmlElement | null = null;
  let pos = 0;
  const len = raw.length;
  let dupAttrCount = 0;
  let unquotedAttrCount = 0;
  let truncatedTags = 0;

  while (pos < len) {
    const c0 = raw.charCodeAt(pos);
    if (c0 !== 60) { // '<'
      const nextLt = raw.indexOf("<", pos);
      const textEnd = nextLt < 0 ? len : nextLt;
      if (stack.length > 0 && textEnd > pos) {
        const textRaw = raw.slice(pos, textEnd);
        stack[stack.length - 1].children.push({
          kind: "text",
          value: textRaw.indexOf("&") >= 0 ? unescapeXmlEntities(textRaw) : textRaw,
        });
      }
      pos = textEnd;
      continue;
    }

    if (pos + 1 >= len) {
      truncatedTags++;
      break;
    }
    const c1 = raw.charCodeAt(pos + 1);

    // Fast path #1: Opening tag <name ...> (most common token in XML!)
    if (isNameStartCode(c1)) {
      pos++; // skip '<'
      const nameStart = pos;
      pos++;
      while (pos < len && isNameCode(raw.charCodeAt(pos))) pos++;
      const tagName = raw.slice(nameStart, pos);
      const colon = tagName.indexOf(":");
      const ln = colon >= 0 ? tagName.slice(colon + 1) : tagName;
      const attrs = new Map<string, string>();
      let selfClosing = false;

      while (pos < len) {
        while (pos < len && isWsCode(raw.charCodeAt(pos))) pos++;
        if (pos >= len) {
          truncatedTags++;
          break;
        }
        const ac = raw.charCodeAt(pos);
        if (ac === 62) { // '>'
          pos++;
          break;
        }
        if (ac === 47 && pos + 1 < len && raw.charCodeAt(pos + 1) === 62) { // '/>'
          selfClosing = true;
          pos += 2;
          break;
        }
        if (ac === 60) { // '<' missing '>' on open tag
          truncatedTags++;
          break;
        }
        if (!isNameStartCode(ac)) {
          pos++;
          continue;
        }
        const attrStart = pos;
        pos++;
        while (pos < len && isNameCode(raw.charCodeAt(pos))) pos++;
        const attrName = raw.slice(attrStart, pos);
        while (pos < len && isWsCode(raw.charCodeAt(pos))) pos++;

        let attrVal = "";
        if (pos < len && raw.charCodeAt(pos) === 61) { // '='
          pos++;
          while (pos < len && isWsCode(raw.charCodeAt(pos))) pos++;
          if (pos < len) {
            const q = raw.charCodeAt(pos);
            if (q === 34 || q === 39) { // '"' or '\''
              pos++;
              const valEnd = raw.indexOf(q === 34 ? '"' : "'", pos);
              if (valEnd >= 0) {
                const rawVal = raw.slice(pos, valEnd);
                attrVal = rawVal.indexOf("&") >= 0 ? unescapeXmlEntities(rawVal) : rawVal;
                pos = valEnd + 1;
              } else {
                const rawVal = raw.slice(pos);
                attrVal = rawVal.indexOf("&") >= 0 ? unescapeXmlEntities(rawVal) : rawVal;
                pos = len;
              }
            } else {
              unquotedAttrCount++;
              const valStart = pos;
              while (pos < len) {
                const vc = raw.charCodeAt(pos);
                if (isWsCode(vc) || vc === 62 || vc === 47) break;
                pos++;
              }
              const rawVal = raw.slice(valStart, pos);
              attrVal = rawVal.indexOf("&") >= 0 ? unescapeXmlEntities(rawVal) : rawVal;
            }
          }
        }
        if (attrs.has(attrName)) {
          dupAttrCount++;
        } else {
          attrs.set(attrName, attrVal);
        }
      }

      const el: XmlElement = { kind: "element", name: tagName, ln, attrs, children: [] };
      if (stack.length > 0) {
        stack[stack.length - 1].children.push(el);
      } else if (!root) {
        root = el;
      }
      if (!selfClosing) {
        stack.push(el);
      }
      continue;
    }

    // Fast path #2: Closing tag </name>
    if (c1 === 47) { // '/'
      pos += 2;
      while (pos < len && isWsCode(raw.charCodeAt(pos))) pos++;
      const nameStart = pos;
      while (pos < len && isNameCode(raw.charCodeAt(pos))) pos++;
      const tagName = raw.slice(nameStart, pos);
      const gt = raw.indexOf(">", pos);
      pos = gt < 0 ? len : gt + 1;

      if (!tagName) continue;

      const topIdx = stack.length - 1;
      if (topIdx >= 0 && stack[topIdx].name === tagName) {
        stack.length = topIdx;
        continue;
      }

      let matchIdx = -1;
      for (let i = topIdx - 1; i >= 0; i--) {
        if (stack[i].name === tagName) {
          matchIdx = i;
          break;
        }
      }

      if (matchIdx >= 0) {
        const missed = stack.slice(matchIdx + 1).map((e) => e.name);
        pushDiag(
          "critical",
          "XML 1.0 §3.1",
          `Mismatched closing tag </${tagName}> encountered with unclosed inner element(s): ${missed.map((m) => `<${m}>`).join(", ")}.`,
          `Auto-closed ${missed.length} unclosed inner element(s) before </${tagName}>.`,
        );
        stack.length = matchIdx;
      } else {
        pushDiag(
          "error",
          "XML 1.0 §3.1",
          `Stray closing tag </${tagName}> has no matching open element.`,
          `Discarded orphan </${tagName}> tag.`,
        );
      }
      continue;
    }

    // XML Declaration / Processing Instruction <? ... ?>
    if (c1 === 63) { // '?'
      const end = raw.indexOf("?>", pos + 2);
      if (end < 0) {
        truncatedTags++;
        break;
      }
      pos = end + 2;
      continue;
    }

    // Comment / CDATA / DOCTYPE <! ... >
    if (c1 === 33) { // '!'
      if (raw.startsWith("<!--", pos)) {
        const end = raw.indexOf("-->", pos + 4);
        if (end < 0) {
          truncatedTags++;
          break;
        }
        pos = end + 3;
        continue;
      }
      if (raw.startsWith("<![CDATA[", pos)) {
        const end = raw.indexOf("]]>", pos + 9);
        const cdataText = end < 0 ? raw.slice(pos + 9) : raw.slice(pos + 9, end);
        if (stack.length > 0 && cdataText.length > 0) {
          stack[stack.length - 1].children.push({ kind: "text", value: cdataText });
        }
        pos = end < 0 ? len : end + 3;
        continue;
      }
      const end = raw.indexOf(">", pos + 2);
      pushDiag(
        "warning",
        "OPC / XML Security",
        "Removed DOCTYPE/entity declaration (forbidden in OOXML parts per ECMA-376 Part 2 §9.1.4).",
        "Stripped DOCTYPE declaration.",
      );
      pos = end < 0 ? len : end + 1;
      continue;
    }

    // Bare '<' inside text content
    if (stack.length > 0) {
      stack[stack.length - 1].children.push({ kind: "text", value: "<" });
      pushDiag("critical", "XML 1.0 §2.4", "Unescaped '<' character found inside text content.", "Escaped literal '<' as '&lt;'.");
    }
    pos++;
  }

  if (dupAttrCount > 0) {
    pushDiag("critical", "XML 1.0 §3.1 (Unique Att Spec)", `Removed ${dupAttrCount} duplicate attribute(s) on XML elements.`, "Kept first occurrence of each duplicate attribute.");
  }
  if (unquotedAttrCount > 0) {
    pushDiag("error", "XML 1.0 §2.3", `Repaired ${unquotedAttrCount} unquoted XML attribute value(s).`, "Quoted all attribute values with double quotes.");
  }
  if (truncatedTags > 0) {
    pushDiag("critical", "XML 1.0 §3.1", `Encountered ${truncatedTags} truncated or unclosed tag token(s).`, "Completed truncated tag syntax cleanly.");
  }
  if (stack.length > 0) {
    const remaining = stack.map((e) => e.name).reverse();
    pushDiag(
      "critical",
      "XML 1.0 §2.1",
      `XML stream ended prematurely with ${stack.length} unclosed element(s): ${remaining.map((n) => `<${n}>`).join(", ")}.`,
      `Auto-closed all ${stack.length} unclosed element(s) to restore well-formed XML.`,
    );
    stack.length = 0;
  }

  if (!root) {
    return { root: null, repairedText: "", hadIssues: true };
  }
  const docRoot: XmlElement = root;

  // 7. Namespace prefix audit (allocation-free unless inner elements declare nested xmlns!)
  const undeclared = new Set<string>();
  const rootDeclared = new Set<string>();
  for (const [k] of docRoot.attrs) {
    if (k.startsWith("xmlns:")) rootDeclared.add(k.slice(6));
  }
  const checkNs = (el: XmlElement, declared: Set<string>) => {
    let curDeclared = declared;
    if (el !== docRoot && el.attrs.size > 0) {
      for (const [k] of el.attrs) {
        if (k.startsWith("xmlns:")) {
          if (curDeclared === declared) curDeclared = new Set(declared);
          curDeclared.add(k.slice(6));
        }
      }
    }
    const colon = el.name.indexOf(":");
    if (colon > 0) {
      const elPref = el.name.slice(0, colon);
      if (elPref !== "xml" && elPref !== "xmlns" && !curDeclared.has(elPref)) {
        undeclared.add(elPref);
      }
    }
    if (el.attrs.size > 0) {
      for (const [k] of el.attrs) {
        const ac = k.indexOf(":");
        if (ac > 0) {
          const aPref = k.slice(0, ac);
          if (aPref !== "xml" && aPref !== "xmlns" && !curDeclared.has(aPref)) {
            undeclared.add(aPref);
          }
        }
      }
    }
    const chs = el.children;
    for (let i = 0; i < chs.length; i++) {
      const ch = chs[i];
      if (ch.kind === "element") checkNs(ch, curDeclared);
    }
  };
  checkNs(docRoot, rootDeclared);

  if (undeclared.size > 0) {
    const injected: string[] = [];
    for (const pref of undeclared) {
      const uri = KNOWN_NAMESPACES[pref] ?? `urn:ooxml-recovered-ns:${pref}`;
      docRoot.attrs.set(`xmlns:${pref}`, uri);
      injected.push(`xmlns:${pref}="${uri}"`);
    }
    pushDiag(
      "critical",
      "Namespaces in XML 1.0 §3",
      `Found undeclared XML namespace prefix(es): ${Array.from(undeclared).join(", ")}.`,
      `Declared missing namespace(s) on <${docRoot.name}>: ${injected.join(", ")}.`,
    );
  }

  const ignorable = docRoot.attrs.get("mc:Ignorable");
  if (ignorable) {
    const prefs = ignorable.trim().split(/\s+/).filter(Boolean);
    const missingIgn = prefs.filter((p: string) => !docRoot.attrs.has(`xmlns:${p}`));
    if (missingIgn.length > 0) {
      for (const p of missingIgn) {
        if (KNOWN_NAMESPACES[p]) docRoot.attrs.set(`xmlns:${p}`, KNOWN_NAMESPACES[p]);
      }
      const stillMissing = prefs.filter((p: string) => !docRoot.attrs.has(`xmlns:${p}`));
      if (stillMissing.length > 0) {
        const kept = prefs.filter((p: string) => docRoot.attrs.has(`xmlns:${p}`));
        if (kept.length > 0) docRoot.attrs.set("mc:Ignorable", kept.join(" "));
        else docRoot.attrs.delete("mc:Ignorable");
      }
      pushDiag(
        "warning",
        "ECMA-376 Part 3 §10.1.1 (mc:Ignorable)",
        `mc:Ignorable listed undeclared prefix(es): ${missingIgn.join(", ")}.`,
        "Declared known prefixes and pruned unknown undeclared ignorable prefixes.",
      );
    }
  }

  return { root: docRoot, repairedText: "", hadIssues };
}
