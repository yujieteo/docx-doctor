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

export interface XmlTextNode {
  kind: "text";
  value: string;
}

export interface XmlElement {
  kind: "element";
  name: string;
  attrs: Map<string, string>;
  children: XmlNode[];
}

export type XmlNode = XmlElement | XmlTextNode;

export function makeElement(name: string, attrs?: Record<string, string>, children?: XmlNode[]): XmlElement {
  const map = new Map<string, string>();
  if (attrs) {
    for (const [k, v] of Object.entries(attrs)) {
      map.set(k, v);
    }
  }
  return { kind: "element", name, attrs: map, children: children ? [...children] : [] };
}

export function makeText(value: string): XmlTextNode {
  return { kind: "text", value };
}

export function localName(qname: string): string {
  const idx = qname.indexOf(":");
  return idx >= 0 ? qname.slice(idx + 1) : qname;
}

export function prefixOf(qname: string): string {
  const idx = qname.indexOf(":");
  return idx >= 0 ? qname.slice(0, idx) : "";
}

export function childElements(el: XmlElement, matchName?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const ch of el.children) {
    if (ch.kind === "element") {
      if (!matchName || ch.name === matchName || localName(ch.name) === matchName) {
        out.push(ch);
      }
    }
  }
  return out;
}

export function firstChild(el: XmlElement, matchName: string): XmlElement | undefined {
  for (const ch of el.children) {
    if (ch.kind === "element" && (ch.name === matchName || localName(ch.name) === matchName)) {
      return ch;
    }
  }
  return undefined;
}

export function findAll(root: XmlElement, matchName: string): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (node: XmlElement) => {
    for (const ch of node.children) {
      if (ch.kind === "element") {
        if (ch.name === matchName || localName(ch.name) === matchName) {
          out.push(ch);
        }
        walk(ch);
      }
    }
  };
  walk(root);
  return out;
}

export function getAttr(el: XmlElement, name: string): string | undefined {
  if (el.attrs.has(name)) return el.attrs.get(name);
  const ln = localName(name);
  for (const [k, v] of el.attrs) {
    if (localName(k) === ln) return v;
  }
  return undefined;
}

export function getTextContent(el: XmlElement): string {
  let out = "";
  const walk = (n: XmlElement) => {
    for (const ch of n.children) {
      if (ch.kind === "text") out += ch.value;
      else walk(ch);
    }
  };
  walk(el);
  return out;
}

export function cloneElement(el: XmlElement): XmlElement {
  return {
    kind: "element",
    name: el.name,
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
  if (cp === 0x09 || cp === 0x0a || cp === 0x0d) return false;
  if (cp >= 0x20 && cp <= 0xd7ff) return false;
  if (cp >= 0xe000 && cp <= 0xfffd) return false;
  if (cp >= 0x10000 && cp <= 0x10ffff) return false;
  return true;
}

function unescapeXmlEntities(raw: string): string {
  return raw.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z_][\w.-]*);/g, (full, body: string) => {
    if (body === "amp") return "&";
    if (body === "lt") return "<";
    if (body === "gt") return ">";
    if (body === "quot") return '"';
    if (body === "apos") return "'";
    if (body.startsWith("#x") || body.startsWith("#X")) {
      const cp = parseInt(body.slice(2), 16);
      if (!Number.isNaN(cp) && !isIllegalXmlChar(cp)) return String.fromCodePoint(cp);
      return "";
    }
    if (body.startsWith("#")) {
      const cp = parseInt(body.slice(1), 10);
      if (!Number.isNaN(cp) && !isIllegalXmlChar(cp)) return String.fromCodePoint(cp);
      return "";
    }
    if (HTML_ENTITIES[body]) {
      const cp = parseInt(HTML_ENTITIES[body].slice(2, -1), 10);
      return String.fromCodePoint(cp);
    }
    return full;
  });
}

export function escapeXmlText(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function escapeXmlAttr(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function serializeXml(root: XmlElement, includeDecl = true): string {
  const parts: string[] = [];
  if (includeDecl) {
    parts.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n');
  }
  const emit = (el: XmlElement) => {
    parts.push("<", el.name);
    for (const [k, v] of el.attrs) {
      parts.push(" ", k, '="', escapeXmlAttr(v), '"');
    }
    if (el.children.length === 0) {
      parts.push("/>");
      return;
    }
    parts.push(">");
    for (const ch of el.children) {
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

function isNameStartChar(ch: string): boolean {
  const c = ch.charCodeAt(0);
  return (
    (c >= 65 && c <= 90) ||
    (c >= 97 && c <= 122) ||
    c === 95 || // _
    c === 58 || // :
    c >= 0xc0
  );
}

function isNameChar(ch: string): boolean {
  const c = ch.charCodeAt(0);
  return (
    isNameStartChar(ch) ||
    (c >= 48 && c <= 57) ||
    c === 45 || // -
    c === 46 // .
  );
}

export function parseAndRepairXml(
  input: Uint8Array | string,
  partName: string,
  diagnostics: Diagnostic[],
): { root: XmlElement | null; repairedText: string; hadIssues: boolean } {
  let diagIdx = diagnostics.filter((d) => d.layer === "xml").length;
  let hadIssues = false;

  const pushDiag = (
    severity: Diagnostic["severity"],
    rule: string,
    message: string,
    fixApplied: string,
    beforeSnippet?: string,
    afterSnippet?: string,
  ) => {
    hadIssues = true;
    diagnostics.push({
      id: `XML-${String(++diagIdx).padStart(3, "0")}`,
      severity,
      layer: "xml",
      rule,
      part: partName,
      message,
      fixApplied,
      repaired: true,
      beforeSnippet,
      afterSnippet,
    });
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

  // 1. Strip illegal XML 1.0 control characters and lone surrogates
  let illegalCount = 0;
  let cleanedChars = "";
  for (let i = 0; i < raw.length; i++) {
    const code = raw.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = i + 1 < raw.length ? raw.charCodeAt(i + 1) : 0;
      if (next >= 0xdc00 && next <= 0xdfff) {
        cleanedChars += raw[i] + raw[i + 1];
        i++;
      } else {
        illegalCount++;
      }
      continue;
    }
    if (code >= 0xdc00 && code <= 0xdfff) {
      illegalCount++;
      continue;
    }
    if (isIllegalXmlChar(code)) {
      illegalCount++;
      continue;
    }
    cleanedChars += raw[i];
  }
  if (illegalCount > 0) {
    pushDiag(
      "critical",
      "XML 1.0 §2.2",
      `Found ${illegalCount} illegal XML 1.0 control character(s) or lone surrogate(s) (forbidden by Word/MSXML).`,
      `Stripped all ${illegalCount} forbidden character(s).`,
    );
  }
  raw = cleanedChars;

  // 2. Strip illegal numeric character references like &#0; &#x0B; &#1;..&#8;
  let badCharRefCount = 0;
  raw = raw.replace(/&#(x[0-9a-fA-F]+|[0-9]+);/g, (full, num: string) => {
    const cp = num.startsWith("x") || num.startsWith("X") ? parseInt(num.slice(1), 16) : parseInt(num, 10);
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

  // 3. Replace non-XML HTML named entities (&nbsp;, &mdash;, etc.)
  let htmlEntityCount = 0;
  raw = raw.replace(/&([a-zA-Z]+);/g, (full, name: string) => {
    if (name === "amp" || name === "lt" || name === "gt" || name === "quot" || name === "apos") return full;
    if (HTML_ENTITIES[name]) {
      htmlEntityCount++;
      return HTML_ENTITIES[name];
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

  // 4. Escape bare ampersands (& not starting a valid XML entity)
  let bareAmpCount = 0;
  raw = raw.replace(/&(?!amp;|lt;|gt;|quot;|apos;|#[0-9]+;|#x[0-9a-fA-F]+;)/g, () => {
    bareAmpCount++;
    return "&amp;";
  });
  if (bareAmpCount > 0) {
    pushDiag(
      "critical",
      "XML 1.0 §2.4",
      `Found ${bareAmpCount} unescaped ampersand(s) ('&') in XML content or attributes.`,
      "Escaped bare '&' as '&amp;'.",
    );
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

  // 6. Fault-tolerant Stack-Balancing XML Tokenizer & Parser
  const stack: XmlElement[] = [];
  let root: XmlElement | null = null;
  let pos = 0;
  const len = raw.length;
  let dupAttrCount = 0;
  let unquotedAttrCount = 0;
  let unclosedTagsCount = 0;
  let orphanCloseCount = 0;
  let truncatedTags = 0;

  const appendNode = (node: XmlNode) => {
    if (stack.length > 0) {
      stack[stack.length - 1].children.push(node);
    } else if (node.kind === "element" && !root) {
      root = node;
    }
  };

  while (pos < len) {
    const ch = raw[pos];
    if (ch !== "<") {
      const nextLt = raw.indexOf("<", pos);
      const textEnd = nextLt < 0 ? len : nextLt;
      const textRaw = raw.slice(pos, textEnd);
      if (stack.length > 0 && textRaw.length > 0) {
        appendNode(makeText(unescapeXmlEntities(textRaw)));
      }
      pos = textEnd;
      continue;
    }

    // XML Declaration / Processing Instruction <? ... ?>
    if (raw.startsWith("<?", pos)) {
      const end = raw.indexOf("?>", pos + 2);
      if (end < 0) {
        truncatedTags++;
        break;
      }
      pos = end + 2;
      continue;
    }

    // Comment <!-- ... -->
    if (raw.startsWith("<!--", pos)) {
      const end = raw.indexOf("-->", pos + 4);
      if (end < 0) {
        truncatedTags++;
        break;
      }
      pos = end + 3;
      continue;
    }

    // CDATA <![CDATA[ ... ]]>
    if (raw.startsWith("<![CDATA[", pos)) {
      const end = raw.indexOf("]]>", pos + 9);
      const cdataText = end < 0 ? raw.slice(pos + 9) : raw.slice(pos + 9, end);
      if (stack.length > 0 && cdataText.length > 0) {
        appendNode(makeText(cdataText));
      }
      pos = end < 0 ? len : end + 3;
      continue;
    }

    // DOCTYPE <!DOCTYPE ...> (Security: strip DTD/XXE)
    if (raw.startsWith("<!", pos)) {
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

    // Closing tag </name>
    if (raw[pos + 1] === "/") {
      pos += 2;
      while (pos < len && /\s/.test(raw[pos])) pos++;
      const nameStart = pos;
      while (pos < len && isNameChar(raw[pos])) pos++;
      const tagName = raw.slice(nameStart, pos);
      const gt = raw.indexOf(">", pos);
      pos = gt < 0 ? len : gt + 1;

      if (!tagName) continue;

      // Find matching tag on stack
      let matchIdx = -1;
      for (let i = stack.length - 1; i >= 0; i--) {
        if (stack[i].name === tagName) {
          matchIdx = i;
          break;
        }
      }

      if (matchIdx >= 0) {
        if (matchIdx < stack.length - 1) {
          const missed = stack.slice(matchIdx + 1).map((e) => e.name);
          unclosedTagsCount += missed.length;
          pushDiag(
            "critical",
            "XML 1.0 §3.1",
            `Mismatched closing tag </${tagName}> encountered with unclosed inner element(s): ${missed.map((m) => `<${m}>`).join(", ")}.`,
            `Auto-closed ${missed.length} unclosed inner element(s) before </${tagName}>.`,
          );
        }
        stack.length = matchIdx;
      } else {
        orphanCloseCount++;
        pushDiag(
          "error",
          "XML 1.0 §3.1",
          `Stray closing tag </${tagName}> has no matching open element.`,
          `Discarded orphan </${tagName}> tag.`,
        );
      }
      continue;
    }

    // Opening or self-closing tag <name ...>
    if (pos + 1 < len && isNameStartChar(raw[pos + 1])) {
      pos++; // skip '<'
      const nameStart = pos;
      while (pos < len && isNameChar(raw[pos])) pos++;
      const tagName = raw.slice(nameStart, pos);
      const attrs = new Map<string, string>();
      let selfClosing = false;

      // Parse attributes
      while (pos < len) {
        while (pos < len && /\s/.test(raw[pos])) pos++;
        if (pos >= len) {
          truncatedTags++;
          break;
        }
        if (raw[pos] === ">") {
          pos++;
          break;
        }
        if (raw[pos] === "/" && raw[pos + 1] === ">") {
          selfClosing = true;
          pos += 2;
          break;
        }
        if (raw[pos] === "<") {
          // Missing '>' on opening tag before next tag
          truncatedTags++;
          break;
        }
        if (!isNameStartChar(raw[pos])) {
          // Skip stray junk char inside tag
          pos++;
          continue;
        }
        const attrStart = pos;
        while (pos < len && isNameChar(raw[pos])) pos++;
        const attrName = raw.slice(attrStart, pos);
        while (pos < len && /\s/.test(raw[pos])) pos++;

        let attrVal = "";
        if (raw[pos] === "=") {
          pos++;
          while (pos < len && /\s/.test(raw[pos])) pos++;
          const q = raw[pos];
          if (q === '"' || q === "'") {
            pos++;
            const valStart = pos;
            while (pos < len && raw[pos] !== q) pos++;
            attrVal = unescapeXmlEntities(raw.slice(valStart, pos));
            if (pos < len && raw[pos] === q) pos++;
          } else {
            unquotedAttrCount++;
            const valStart = pos;
            while (pos < len && !/[\s>\/]/.test(raw[pos])) pos++;
            attrVal = unescapeXmlEntities(raw.slice(valStart, pos));
          }
        }
        if (attrs.has(attrName)) {
          dupAttrCount++;
        } else {
          attrs.set(attrName, attrVal);
        }
      }

      const el = makeElement(tagName);
      el.attrs = attrs;
      appendNode(el);
      if (!selfClosing) {
        stack.push(el);
      }
      continue;
    }

    // Bare '<' in text content!
    if (stack.length > 0) {
      appendNode(makeText("<"));
      pushDiag(
        "critical",
        "XML 1.0 §2.4",
        "Unescaped '<' character found inside text content.",
        "Escaped literal '<' as '&lt;'.",
      );
    }
    pos++;
  }

  if (dupAttrCount > 0) {
    pushDiag(
      "critical",
      "XML 1.0 §3.1 (Unique Att Spec)",
      `Removed ${dupAttrCount} duplicate attribute(s) on XML elements.`,
      "Kept first occurrence of each duplicate attribute.",
    );
  }
  if (unquotedAttrCount > 0) {
    pushDiag(
      "error",
      "XML 1.0 §2.3",
      `Repaired ${unquotedAttrCount} unquoted XML attribute value(s).`,
      "Quoted all attribute values with double quotes.",
    );
  }
  if (truncatedTags > 0) {
    pushDiag(
      "critical",
      "XML 1.0 §3.1",
      `Encountered ${truncatedTags} truncated or unclosed tag token(s).`,
      "Completed truncated tag syntax cleanly.",
    );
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

  // 7. Namespace prefix audit & auto-declaration on root
  const undeclared = new Set<string>();
  const checkNs = (el: XmlElement, declared: Set<string>) => {
    const localDeclared = new Set(declared);
    for (const [k] of el.attrs) {
      if (k.startsWith("xmlns:")) {
        localDeclared.add(k.slice(6));
      }
    }
    const elPref = prefixOf(el.name);
    if (elPref && elPref !== "xml" && elPref !== "xmlns" && !localDeclared.has(elPref)) {
      undeclared.add(elPref);
    }
    for (const [k] of el.attrs) {
      if (k === "xmlns" || k.startsWith("xmlns:")) continue;
      const aPref = prefixOf(k);
      if (aPref && aPref !== "xml" && aPref !== "xmlns" && !localDeclared.has(aPref)) {
        undeclared.add(aPref);
      }
    }
    for (const ch of el.children) {
      if (ch.kind === "element") checkNs(ch, localDeclared);
    }
  };
  checkNs(docRoot, new Set());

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

  // Check if mc:Ignorable references prefixes not declared on root
  const ignorable = docRoot.attrs.get("mc:Ignorable");
  if (ignorable) {
    const prefs = ignorable.trim().split(/\s+/).filter(Boolean);
    const missingIgn = prefs.filter((p: string) => !docRoot.attrs.has(`xmlns:${p}`));
    if (missingIgn.length > 0) {
      for (const p of missingIgn) {
        if (KNOWN_NAMESPACES[p]) {
          docRoot.attrs.set(`xmlns:${p}`, KNOWN_NAMESPACES[p]);
        }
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

  const repairedText = serializeXml(docRoot, true);

  // 8. Browser native DOMParser sanity verification (when running in browser)
  if (typeof DOMParser !== "undefined") {
    try {
      const dom = new DOMParser().parseFromString(repairedText, "application/xml");
      const err = dom.querySelector("parsererror");
      if (err) {
        pushDiag(
          "warning",
          "XML 1.0 Verification",
          `Browser XML parser flagged residual warning: ${(err.textContent ?? "").slice(0, 120)}`,
          "Retained sanitized XML AST serialization.",
        );
      }
    } catch {
      // ignore if DOMParser unavailable
    }
  }

  // Silence unused tracking vars
  void unclosedTagsCount;
  void orphanCloseCount;

  return { root, repairedText, hadIssues };
}
