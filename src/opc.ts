import type { ContentTypes, Diagnostic, Relationship, RepairMode, Severity } from "./types";

export interface RepairFilter {
  mode: RepairMode;
  enabledIds?: ReadonlySet<string>;
}

export function isRepairEnabled(filter: RepairFilter, diagId: string, severity: Severity): boolean {
  if (filter.enabledIds) return filter.enabledIds.has(diagId);
  if (filter.mode === "critical") return severity === "critical";
  return true;
}
import {
  childElements,
  firstChild,
  getAttr,
  getTextContent,
  KNOWN_NAMESPACES,
  makeElement,
  parseAndRepairXml,
  serializeXml,
  type XmlElement,
} from "./xml";
import { decodeUtf8, encodeUtf8 } from "./zip";

export const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
export const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

export const REL_TYPES = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  officeDocumentStrict: "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
  styles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  numbering: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
  settings: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
  webSettings: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings",
  fontTable: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
  footnotes: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
  endnotes: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
  comments: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
  header: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
  footer: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
  hyperlink: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  coreProps: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
  appProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
};

export const PART_CONTENT_TYPES: Array<{ pattern: RegExp; contentType: string }> = [
  { pattern: /^word\/document\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" },
  { pattern: /^word\/styles\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml" },
  { pattern: /^word\/numbering\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml" },
  { pattern: /^word\/settings\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml" },
  { pattern: /^word\/webSettings\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml" },
  { pattern: /^word\/fontTable\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml" },
  { pattern: /^word\/footnotes\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml" },
  { pattern: /^word\/endnotes\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml" },
  { pattern: /^word\/comments\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml" },
  { pattern: /^word\/header\d*\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml" },
  { pattern: /^word\/footer\d*\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml" },
  { pattern: /^word\/theme\/theme\d*\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.theme+xml" },
  { pattern: /^docProps\/core\.xml$/i, contentType: "application/vnd.openxmlformats-package.core-properties+xml" },
  { pattern: /^docProps\/app\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.extended-properties+xml" },
  { pattern: /^docProps\/custom\.xml$/i, contentType: "application/vnd.openxmlformats-officedocument.custom-properties+xml" },
];

export const DEFAULT_EXT_MIME: Record<string, string> = {
  rels: "application/vnd.openxmlformats-package.relationships+xml",
  xml: "application/xml",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  svg: "image/svg+xml",
  webp: "image/webp",
  tif: "image/tiff",
  tiff: "image/tiff",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
  bin: "application/vnd.openxmlformats-officedocument.oleObject",
};

export function relsPathForPart(partPath: string): string {
  if (!partPath || partPath === "/") return "_rels/.rels";
  const clean = partPath.replace(/^\/+/, "");
  const slash = clean.lastIndexOf("/");
  if (slash < 0) return `_rels/${clean}.rels`;
  const dir = clean.slice(0, slash);
  const base = clean.slice(slash + 1);
  return `${dir}/_rels/${base}.rels`;
}

export function owningDirFromRelsPath(relsPath: string): string {
  if (relsPath === "_rels/.rels") return "";
  const idx = relsPath.lastIndexOf("/_rels/");
  if (idx >= 0) return relsPath.slice(0, idx);
  return "";
}

export function resolveOpcTarget(relsPath: string, target: string): string {
  const clean = target.replace(/\\/g, "/");
  if (clean.startsWith("/")) {
    return clean.replace(/^\/+/, "");
  }
  const baseDir = owningDirFromRelsPath(relsPath);
  const joined = baseDir ? `${baseDir}/${clean}` : clean;
  const parts = joined.split("/");
  const stack: string[] = [];
  for (const p of parts) {
    if (!p || p === ".") continue;
    if (p === "..") {
      if (stack.length > 0) stack.pop();
    } else {
      stack.push(p);
    }
  }
  return stack.join("/");
}

export function safeDecodeOpcPath(path: string): string {
  if (path.indexOf("%") < 0) return path;
  try {
    return decodeURIComponent(path);
  } catch {
    return path;
  }
}

export function findOpcEntryPath(
  entries: Map<string, Uint8Array>,
  targetPath: string,
  lowerToActual?: Map<string, string>,
): string | undefined {
  if (entries.has(targetPath)) return targetPath;
  const decoded = safeDecodeOpcPath(targetPath);
  if (decoded !== targetPath && entries.has(decoded)) return decoded;
  if (lowerToActual) {
    const ci1 = lowerToActual.get(targetPath.toLowerCase());
    if (ci1) return ci1;
    if (decoded !== targetPath) {
      const ci2 = lowerToActual.get(decoded.toLowerCase());
      if (ci2) return ci2;
    }
  }
  return undefined;
}

export function isLikelyExternalUri(target: string): boolean {
  const t = target.trim();
  if (!t) return false;
  if (/^(https?:\/\/|htps?:\/\/|https?:\/(?!\/)|mailto:|ftp:\/\/|ftps:\/\/|tel:|file:\/\/|www\.|\/\/[a-z0-9])/i.test(t)) {
    return true;
  }
  // Bare email address like user@example.com (must not already have a scheme like mailto:)
  if (/^[^\s@:]+@[^\s@:]+\.[a-z]{2,}$/i.test(t)) return true;
  // Bare domain with TLD & optional path like doi.org/10.1000/xyz or github.com/foo
  if (/^[a-z0-9-]+(\.[a-z0-9-]+)*\.(com|org|net|edu|gov|io|ai|dev|co|uk|de|jp|sg|ch|fr|ca|au|info|app|pdf|html?)(\/|\?|#|$)/i.test(t) && !/\.xml$/i.test(t)) {
    return true;
  }
  // Windows drive path (external file link)
  if (/^[A-Za-z]:\\/.test(t)) return true;
  return false;
}

export function sanitizeExternalUri(raw: string): { uri: string; changed: boolean } {
  // Strip embedded newlines/tabs/leading-trailing whitespace
  let uri = raw.replace(/[\r\n\t]+/g, "").trim();
  // Repair common scheme typos
  if (/^htps:\/\//i.test(uri)) uri = "https://" + uri.slice(7);
  else if (/^htp:\/\//i.test(uri)) uri = "http://" + uri.slice(6);
  else if (/^https:\/(?!\/)/i.test(uri)) uri = "https://" + uri.slice(7);
  else if (/^http:\/(?!\/)/i.test(uri)) uri = "http://" + uri.slice(6);
  else if (/^https:\/\/\/+/i.test(uri)) uri = "https://" + uri.replace(/^https:\/\/\/+/i, "");
  else if (/^http:\/\/\/+/i.test(uri)) uri = "http://" + uri.replace(/^http:\/\/\/+/i, "");
  else if (/^\/\/[a-z0-9]/i.test(uri)) uri = "https:" + uri;
  else if (/^www\./i.test(uri)) uri = "https://" + uri;
  else if (/^[^\s@:]+@[^\s@:]+\.[a-z]{2,}$/i.test(uri)) uri = "mailto:" + uri;
  else if (
    !/^[a-z][a-z0-9+.-]*:/i.test(uri) &&
    /^[a-z0-9-]+(\.[a-z0-9-]+)*\.(com|org|net|edu|gov|io|ai|dev|co|uk|de|jp|sg|ch|fr|ca|au|info|app)(\/|\?|#|$)/i.test(uri)
  ) {
    uri = "https://" + uri;
  }

  // Convert backslashes inside http(s) URLs to forward slashes
  if (/^https?:\/\//i.test(uri) && uri.includes("\\")) {
    uri = uri.replace(/\\/g, "/");
  }

  // Percent-encode characters illegal in RFC 3986 URIs / Word OOXML relationships
  // without double-encoding existing %XX escapes.
  let out = "";
  for (let i = 0; i < uri.length; i++) {
    const ch = uri[i];
    const code = uri.charCodeAt(i);
    if (ch === "%" && i + 2 < uri.length && /^[0-9A-Fa-f]{2}$/.test(uri.slice(i + 1, i + 3))) {
      out += uri.slice(i, i + 3);
      i += 2;
      continue;
    }
    if (
      code <= 0x20 ||
      code >= 0x7f ||
      ch === "<" ||
      ch === ">" ||
      ch === '"' ||
      ch === "{" ||
      ch === "}" ||
      ch === "|" ||
      ch === "\\" ||
      ch === "^" ||
      ch === "`" ||
      ch === "[" ||
      ch === "]"
    ) {
      if ((ch === "[" || ch === "]") && /^https?:\/\/\[[0-9a-fA-F:]+\]/.test(uri)) {
        out += ch;
      } else {
        out += encodeURIComponent(ch);
      }
    } else {
      out += ch;
    }
  }
  return { uri: out, changed: out !== raw };
}

export function serializeRels(rels: Relationship[]): string {
  const root = makeElement("Relationships", { xmlns: REL_NS });
  for (const r of rels) {
    const attrs: Record<string, string> = {
      Id: r.id,
      Type: r.type,
      Target: r.target,
    };
    if (r.targetMode === "External") {
      attrs.TargetMode = "External";
    }
    root.children.push(makeElement("Relationship", attrs));
  }
  return serializeXml(root, true);
}

export function serializeContentTypes(ct: ContentTypes): string {
  const root = makeElement("Types", { xmlns: CT_NS });
  const sortedDefaults = Array.from(ct.defaults.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  for (const [ext, mime] of sortedDefaults) {
    root.children.push(makeElement("Default", { Extension: ext, ContentType: mime }));
  }
  const sortedOverrides = Array.from(ct.overrides.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  for (const [partName, mime] of sortedOverrides) {
    root.children.push(makeElement("Override", { PartName: partName, ContentType: mime }));
  }
  return serializeXml(root, true);
}

export function nextRelId(rels: Relationship[]): string {
  let max = 0;
  for (const r of rels) {
    const m = /^rId(\d+)$/i.exec(r.id);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > max) max = n;
    }
  }
  return `rId${max + 1}`;
}

export interface OpcRepairOutput {
  xmlDocs: Map<string, XmlElement>;
  originalXml: Map<string, string>;
  rels: Map<string, Relationship[]>;
  contentTypes: ContentTypes;
  removedRelIds: Map<string, Set<string>>; // relsPath -> Set<rId>
  renamedRelIds: Map<string, Map<string, string>>; // relsPath -> Map<old, new>
  mainDocumentPath: string;
  dirtyParts: Set<string>; // XML/.rels parts actually mutated and needing re-serialization
}

export function isXmlPart(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith(".xml") || lower.endsWith(".rels");
}

export function ownerPartFromRelsPath(relsPath: string): string | null {
  if (relsPath === "_rels/.rels") return null;
  const idx = relsPath.lastIndexOf("/_rels/");
  if (idx >= 0 && relsPath.endsWith(".rels")) {
    const dir = relsPath.slice(0, idx);
    const file = relsPath.slice(idx + 7, -5);
    return dir ? `${dir}/${file}` : file;
  }
  if (relsPath.startsWith("_rels/") && relsPath.endsWith(".rels")) {
    return relsPath.slice(6, -5);
  }
  return null;
}

interface RelUsageContext {
  location: string;
  linkText: string;
  paraSnippet: string;
  searchPhrase?: string;
}

function extractVisibleNodeText(el: XmlElement): string {
  let out = "";
  const walk = (n: XmlElement) => {
    for (const ch of n.children) {
      if (ch.kind !== "element") continue;
      if (ch.ln === "t" || ch.ln === "delText") out += getTextContent(ch);
      else if (ch.ln === "tab" || ch.ln === "br" || ch.ln === "cr") out += " ";
      else if (ch.ln !== "instrText" && ch.ln !== "pPr" && ch.ln !== "rPr") walk(ch);
    }
  };
  walk(el);
  return out.replace(/\s+/g, " ").trim();
}

function buildRelUsageIndex(ownerDoc: XmlElement, ownerPart: string): Map<string, RelUsageContext> {
  const map = new Map<string, RelUsageContext>();
  let paraIdx = 0;
  let tableIdx = 0;
  let lastHeading = "";

  const scanParaForRels = (p: XmlElement, loc: string) => {
    const pText = extractVisibleNodeText(p);
    // Track nearest heading for human-readable Word location
    const pPr = firstChild(p, "pPr");
    const pStyle = pPr ? firstChild(pPr, "pStyle") : undefined;
    const sid = pStyle ? (getAttr(pStyle, "w:val") ?? "") : "";
    if (/^heading\s*[1-9]/i.test(sid) || (pPr && firstChild(pPr, "outlineLvl"))) {
      if (pText) lastHeading = pText.slice(0, 60);
    }
    const fullLoc = lastHeading && !loc.includes("under ") ? `${loc} (under "${lastHeading}")` : loc;

    const walk = (node: XmlElement, curHyperlinkText?: string) => {
      for (const ch of node.children) {
        if (ch.kind !== "element") continue;
        if (ch.ln === "hyperlink") {
          const rid = getAttr(ch, "r:id");
          const hlText = extractVisibleNodeText(ch);
          if (rid && !map.has(rid)) {
            const phrase = hlText || pText.slice(0, 50);
            map.set(rid, {
              location: fullLoc,
              linkText: hlText,
              paraSnippet: pText.slice(0, 140),
              searchPhrase: phrase.length >= 2 ? phrase.slice(0, 60) : undefined,
            });
          }
          walk(ch, hlText);
        } else if (ch.ln === "hlinkClick" || ch.ln === "blip" || ch.ln === "imagedata" || ch.ln === "headerReference" || ch.ln === "footerReference") {
          const rid = getAttr(ch, "r:id") ?? getAttr(ch, "r:embed") ?? getAttr(ch, "r:link");
          if (rid && !map.has(rid)) {
            const label = curHyperlinkText || pText.slice(0, 60);
            map.set(rid, {
              location: fullLoc,
              linkText: curHyperlinkText ?? "",
              paraSnippet: pText.slice(0, 140),
              searchPhrase: label.length >= 2 ? label.slice(0, 60) : undefined,
            });
          }
        } else if (ch.children.length > 0 && ch.ln !== "pPr" && ch.ln !== "rPr") {
          walk(ch, curHyperlinkText);
        }
      }
    };
    walk(p);
  };

  const partLabel = /^word\/header/i.test(ownerPart)
    ? "Header"
    : /^word\/footer/i.test(ownerPart)
      ? "Footer"
      : /footnotes\.xml$/i.test(ownerPart)
        ? "Footnotes"
        : /endnotes\.xml$/i.test(ownerPart)
          ? "Endnotes"
          : /comments\.xml$/i.test(ownerPart)
            ? "Comments"
            : "";

  const walkBlocks = (container: XmlElement, inTable?: { t: number; r: number; c: number }) => {
    for (const ch of container.children) {
      if (ch.kind !== "element") continue;
      if (ch.ln === "p") {
        paraIdx++;
        const baseLoc = inTable
          ? `Table ${inTable.t}, Row ${inTable.r}, Col ${inTable.c}`
          : partLabel
            ? `${partLabel}, Paragraph ${paraIdx}`
            : `Paragraph ${paraIdx}`;
        scanParaForRels(ch, baseLoc);
      } else if (ch.ln === "tbl") {
        const tNum = ++tableIdx;
        let rNum = 0;
        for (const tr of childElements(ch, "tr")) {
          rNum++;
          let cNum = 0;
          for (const tc of childElements(tr, "tc")) {
            cNum++;
            walkBlocks(tc, { t: tNum, r: rNum, c: cNum });
          }
        }
      } else if (ch.ln === "body" || ch.ln === "sdt" || ch.ln === "sdtContent" || ch.ln === "footnote" || ch.ln === "endnote" || ch.ln === "comment") {
        walkBlocks(ch, inTable);
      }
    }
  };
  walkBlocks(ownerDoc);
  return map;
}

export function repairOpcPackage(
  entries: Map<string, Uint8Array>,
  diagnostics: Diagnostic[],
  modeOrFilter: RepairMode | RepairFilter = "critical",
): OpcRepairOutput {
  const filter: RepairFilter =
    typeof modeOrFilter === "string" ? { mode: modeOrFilter } : modeOrFilter;
  let diagIdx = diagnostics.filter((d) => d.layer === "opc").length;
  const peekId = () => `OPC-${String(diagIdx + 1).padStart(3, "0")}`;
  const canApply = (severity: Severity): boolean => isRepairEnabled(filter, peekId(), severity);

  const pushDiag = (
    severity: Diagnostic["severity"],
    rule: string,
    part: string,
    message: string,
    fixApplied: string,
    beforeSnippet?: string,
    afterSnippet?: string,
    extra?: { location?: string; contextText?: string; searchPhrase?: string; wordFixHint?: string; repaired?: boolean; selectable?: boolean },
  ) => {
    const repaired = extra?.repaired ?? true;
    diagnostics.push({
      id: `OPC-${String(++diagIdx).padStart(3, "0")}`,
      severity,
      layer: "opc",
      rule,
      part,
      location: extra?.location,
      contextText: extra?.contextText,
      searchPhrase: extra?.searchPhrase,
      wordFixHint: extra?.wordFixHint,
      message,
      fixApplied: repaired ? fixApplied : `Skipped (unchecked) — would apply: ${fixApplied}`,
      repaired,
      selectable: extra?.selectable ?? true,
      beforeSnippet,
      afterSnippet,
    });
  };

  const xmlDocs = new Map<string, XmlElement>();
  const originalXml = new Map<string, string>();
  const rels = new Map<string, Relationship[]>();
  const removedRelIds = new Map<string, Set<string>>();
  const renamedRelIds = new Map<string, Map<string, string>>();
  const dirtyParts = new Set<string>();

  // Case-insensitive lookup map of all ZIP entries
  const lowerToActual = new Map<string, string>();
  for (const key of entries.keys()) {
    lowerToActual.set(key.toLowerCase(), key);
  }

  // 1. Parse and lexically repair every XML & .rels part in the archive
  for (const [partName, bytes] of entries.entries()) {
    if (!isXmlPart(partName)) continue;
    originalXml.set(partName, decodeUtf8(bytes));
    const beforeDiagLen = diagnostics.length;
    const parsed = parseAndRepairXml(bytes, partName, diagnostics);
    if (parsed.hadIssues) {
      let anyXmlApplied = false;
      for (let di = beforeDiagLen; di < diagnostics.length; di++) {
        const d = diagnostics[di];
        if (d.layer === "xml" && d.part === partName) {
          d.selectable = d.severity !== "info";
          const applyXml = d.severity !== "info" && isRepairEnabled(filter, d.id, d.severity);
          d.repaired = applyXml;
          if (!applyXml && d.selectable) {
            d.fixApplied = `Skipped (unchecked) — would apply: ${d.fixApplied}`;
          } else if (applyXml) {
            anyXmlApplied = true;
          }
        }
      }
      if (anyXmlApplied) {
        dirtyParts.add(partName);
      }
    }
    if (parsed.root) {
      xmlDocs.set(partName, parsed.root);
    } else {
      const apply = canApply("critical");
      if (apply) dirtyParts.add(partName);
      pushDiag(
        "critical",
        "ECMA-376 Part 2 §9.1",
        partName,
        `XML part '${partName}' contained no recoverable root element.`,
        "Part will be regenerated if core or removed if non-essential.",
        undefined,
        undefined,
        { repaired: apply },
      );
    }
  }

  // 2. Ensure main document exists (find via _rels/.rels or default word/document.xml)
  let mainDocumentPath = "word/document.xml";
  if (!entries.has("word/document.xml")) {
    const foundDoc = lowerToActual.get("word/document.xml");
    if (foundDoc) {
      mainDocumentPath = foundDoc;
    } else {
      // Check if any document*.xml exists under word/
      const alt = Array.from(entries.keys()).find((k) => /^word\/document.*\.xml$/i.test(k));
      if (alt) {
        mainDocumentPath = alt;
      } else {
        const apply = canApply("critical");
        pushDiag(
          "critical",
          "ECMA-376 Part 1 §11.3.10",
          "word/document.xml",
          "Main document part 'word/document.xml' is missing from package.",
          "Synthesized minimal valid word/document.xml skeleton.",
          undefined,
          undefined,
          { repaired: apply },
        );
        const docRoot = makeElement(
          "w:document",
          {
            "xmlns:w": KNOWN_NAMESPACES.w,
            "xmlns:r": KNOWN_NAMESPACES.r,
          },
          [makeElement("w:body", {}, [makeElement("w:p", {}, [makeElement("w:r", {}, [makeElement("w:t", {}, [])])])])],
        );
        xmlDocs.set("word/document.xml", docRoot);
        if (apply) {
          dirtyParts.add("word/document.xml");
          entries.set("word/document.xml", encodeUtf8(serializeXml(docRoot)));
          lowerToActual.set("word/document.xml", "word/document.xml");
        }
      }
    }
  }

  // 3. Parse and validate all existing .rels files
  const allRelsPaths = Array.from(entries.keys()).filter((k) => k.toLowerCase().endsWith(".rels"));
  if (!allRelsPaths.includes("_rels/.rels")) {
    const apply = canApply("critical");
    allRelsPaths.unshift("_rels/.rels");
    if (apply) dirtyParts.add("_rels/.rels");
    pushDiag(
      "critical",
      "ECMA-376 Part 2 §9.3",
      "_rels/.rels",
      "Package root relationships part '_rels/.rels' is missing.",
      "Synthesized '_rels/.rels' pointing to main document part.",
      undefined,
      undefined,
      { repaired: apply },
    );
  }
  const docRelsPath = relsPathForPart(mainDocumentPath);
  if (!allRelsPaths.includes(docRelsPath)) {
    allRelsPaths.push(docRelsPath);
  }

  const relUsageByRelsPath = new Map<string, Map<string, RelUsageContext>>();
  const getRelUsage = (rPath: string, rid: string): RelUsageContext | undefined => {
    let idx = relUsageByRelsPath.get(rPath);
    if (!idx) {
      const ownerPart = ownerPartFromRelsPath(rPath);
      const ownerDoc = ownerPart ? xmlDocs.get(ownerPart) : undefined;
      idx = ownerDoc && ownerPart ? buildRelUsageIndex(ownerDoc, ownerPart) : new Map();
      relUsageByRelsPath.set(rPath, idx);
    }
    return idx.get(rid);
  };

  for (const rPath of allRelsPaths) {
    const doc = xmlDocs.get(rPath);
    const list: Relationship[] = [];
    const seenIds = new Set<string>();
    const removedSet = new Set<string>();
    const renamedMap = new Map<string, string>();
    removedRelIds.set(rPath, removedSet);
    renamedRelIds.set(rPath, renamedMap);
    let relsMutated = false;

    if (doc) {
      const relEls = childElements(doc, "Relationship");
      for (const el of relEls) {
        let id = (el.attrs.get("Id") ?? "").trim();
        const type = (el.attrs.get("Type") ?? "").trim();
        let target = (el.attrs.get("Target") ?? "").trim();
        let targetMode = el.attrs.get("TargetMode")?.trim() as "External" | "Internal" | undefined;

        if (!id) {
          const apply = canApply("error");
          const genId = nextRelId(list);
          if (apply) {
            id = genId;
            relsMutated = true;
          }
          pushDiag("error", "ECMA-376 Part 2 §9.3", rPath, "Relationship missing Id attribute.", `Assigned generated Id '${genId}'.`, undefined, undefined, { repaired: apply });
        }
        if (seenIds.has(id)) {
          const apply = canApply("critical");
          const newId = nextRelId(list);
          if (apply) {
            renamedMap.set(id, newId);
            relsMutated = true;
            id = newId;
          }
          pushDiag(
            "critical",
            "ECMA-376 Part 2 §9.3",
            rPath,
            `Duplicate Relationship Id '${id}' detected.`,
            `Reassigned duplicate to '${newId}'.`,
            undefined,
            undefined,
            { repaired: apply },
          );
        }
        seenIds.add(id);

        if (!type) {
          const apply = canApply("error");
          pushDiag("error", "ECMA-376 Part 2 §9.3", rPath, `Relationship '${id}' is missing required Type URI.`, "Removed malformed relationship.", undefined, undefined, { repaired: apply });
          if (apply) {
            relsMutated = true;
            removedSet.add(id);
            continue;
          }
        }

        const isHyperlinkRel = type === REL_TYPES.hyperlink || /\/hyperlink$/i.test(type);
        const looksExternal = isLikelyExternalUri(target);
        const resolvedProbe = resolveOpcTarget(rPath, target);
        const probeExists = entries.has(resolvedProbe) || entries.has(safeDecodeOpcPath(resolvedProbe));

        if (targetMode === "External" || looksExternal || (isHyperlinkRel && !target.startsWith("#") && !probeExists)) {
          const usage = getRelUsage(rPath, id);
          const ctxLine = usage
            ? usage.linkText
              ? `Link text: "${usage.linkText}"${usage.paraSnippet && usage.paraSnippet !== usage.linkText ? ` — in: "${usage.paraSnippet}"` : ""}`
              : usage.paraSnippet
                ? `Paragraph text: "${usage.paraSnippet}"`
                : undefined
            : undefined;
          const hint = usage?.searchPhrase
            ? `In Word, press Ctrl/Cmd+F for "${usage.searchPhrase}" → right-click the link → Edit Hyperlink → fix the URL.`
            : `Check external hyperlink "${target}" in Word (right-click → Edit Hyperlink).`;

          if (targetMode !== "External") {
            const apply = canApply("critical");
            pushDiag(
              "critical",
              "ECMA-376 Part 2 §9.3.2.2",
              rPath,
              `External relationship '${id}' (Target='${target}') is missing TargetMode="External" (causes Word "unreadable content" error).`,
              `Added TargetMode="External" to relationship '${id}'.`,
              `<Relationship Id="${id}" Target="${target}"/>`,
              `<Relationship Id="${id}" Target="${target}" TargetMode="External"/>`,
              { location: usage?.location, contextText: ctxLine, searchPhrase: usage?.searchPhrase, wordFixHint: hint, repaired: apply },
            );
            if (apply) {
              relsMutated = true;
              targetMode = "External";
            }
          }
          if (!target) {
            const apply = canApply("error");
            pushDiag(
              "error",
              "ECMA-376 Part 2 §9.3",
              rPath,
              `External relationship '${id}' has empty Target.`,
              "Removed broken relationship.",
              undefined,
              undefined,
              { location: usage?.location, contextText: ctxLine, searchPhrase: usage?.searchPhrase, wordFixHint: hint, repaired: apply },
            );
            if (apply) {
              relsMutated = true;
              removedSet.add(id);
              continue;
            }
          }
          const sanitized = sanitizeExternalUri(target);
          if (sanitized.changed) {
            const apply = canApply("critical");
            pushDiag(
              "critical",
              "ECMA-376 Part 2 §9.3 / RFC 3986",
              rPath,
              `External relationship '${id}' contains invalid unescaped URI characters ('${target}').`,
              `Percent-encoded Target to '${sanitized.uri}'.`,
              target,
              sanitized.uri,
              { location: usage?.location, contextText: ctxLine, searchPhrase: usage?.searchPhrase, wordFixHint: hint, repaired: apply },
            );
            if (apply) {
              relsMutated = true;
              target = sanitized.uri;
            }
          }
          list.push({ id, type, target, targetMode });
        } else {
          // Internal relationship (handle percent-encoded OPC targets like media/Figure%201.png!)
          if (target.includes("\\")) {
            const apply = canApply("error");
            const fixed = target.replace(/\\/g, "/");
            pushDiag("error", "ECMA-376 Part 2 §9.3", rPath, `Internal relationship '${id}' uses Windows backslashes ('${target}').`, `Normalized Target to '${fixed}'.`, undefined, undefined, { repaired: apply });
            if (apply) {
              relsMutated = true;
              target = fixed;
            }
          }
          const resolved = resolveOpcTarget(rPath, target);
          const decodedResolved = safeDecodeOpcPath(resolved);
          if (!entries.has(resolved) && !entries.has(decodedResolved)) {
            const caseHit = lowerToActual.get(resolved.toLowerCase()) ?? lowerToActual.get(decodedResolved.toLowerCase());
            if (caseHit) {
              const apply = canApply("warning");
              const baseDir = owningDirFromRelsPath(rPath);
              const fixedRel = baseDir && caseHit.startsWith(baseDir + "/") ? caseHit.slice(baseDir.length + 1) : `/${caseHit}`;
              if (apply) {
                relsMutated = true;
                target = fixedRel;
              }
              pushDiag(
                "warning",
                "ECMA-376 Part 2 §9.1.1",
                rPath,
                `Relationship '${id}' target '${target}' had case mismatch against package part '${caseHit}'.`,
                `Updated Target to '${fixedRel}'.`,
                undefined,
                undefined,
                { repaired: apply },
              );
            } else {
              const apply = canApply("critical");
              const usage = getRelUsage(rPath, id);
              pushDiag(
                "critical",
                "ECMA-376 Part 2 §9.3",
                rPath,
                `Dangling internal relationship '${id}' points to missing part '${resolved}' (Target='${target}').`,
                `Removed dangling relationship '${id}' and scheduled reference cleanup.`,
                undefined,
                undefined,
                {
                  location: usage?.location,
                  contextText: usage?.paraSnippet ? `Paragraph text: "${usage.paraSnippet}"` : undefined,
                  searchPhrase: usage?.searchPhrase,
                  repaired: apply,
                },
              );
              if (apply) {
                relsMutated = true;
                removedSet.add(id);
                continue;
              }
            }
          }
          list.push({ id, type, target });
        }
      }
    }
    if (relsMutated) dirtyParts.add(rPath);
    rels.set(rPath, list);
  }

  // 4. Verify root _rels/.rels has officeDocument (Transitional OR Strict OOXML), coreProps, appProps
  const rootRels = rels.get("_rels/.rels")!;
  let officeRel = rootRels.find((r) => r.type === REL_TYPES.officeDocument || r.type === REL_TYPES.officeDocumentStrict || /\/relationships\/officeDocument$/i.test(r.type));
  if (!officeRel) {
    const apply = canApply("critical");
    const id = nextRelId(rootRels);
    if (apply) {
      officeRel = { id, type: REL_TYPES.officeDocument, target: mainDocumentPath };
      rootRels.push(officeRel);
      dirtyParts.add("_rels/.rels");
    }
    pushDiag(
      "critical",
      "ECMA-376 Part 1 §11.3.10",
      "_rels/.rels",
      "Root relationships missing 'officeDocument' relationship to main document part.",
      `Added Relationship ${id} -> '${mainDocumentPath}'.`,
      undefined,
      undefined,
      { repaired: apply },
    );
  } else {
    mainDocumentPath = safeDecodeOpcPath(resolveOpcTarget("_rels/.rels", officeRel.target));
  }

  const optionalRootParts: Array<{ path: string; type: string }> = [
    { path: "docProps/core.xml", type: REL_TYPES.coreProps },
    { path: "docProps/app.xml", type: REL_TYPES.appProps },
  ];
  for (const op of optionalRootParts) {
    if (entries.has(op.path) && !rootRels.some((r) => safeDecodeOpcPath(resolveOpcTarget("_rels/.rels", r.target)).toLowerCase() === op.path.toLowerCase())) {
      const apply = canApply("warning");
      const id = nextRelId(rootRels);
      if (apply) {
        rootRels.push({ id, type: op.type, target: op.path });
        dirtyParts.add("_rels/.rels");
      }
      pushDiag("warning", "ECMA-376 Part 2 §9.3", "_rels/.rels", `Orphaned metadata part '${op.path}' is not linked from '_rels/.rels'.`, `Linked '${op.path}' as ${id}.`, undefined, undefined, { repaired: apply });
    }
  }

  // 5. Auto-link orphaned core WordprocessingML parts in word/_rels/document.xml.rels
  const docRels = rels.get(docRelsPath) ?? [];
  rels.set(docRelsPath, docRels);
  const orphanCandidates: Array<{ path: string; relTarget: string; type: string }> = [
    { path: "word/styles.xml", relTarget: "styles.xml", type: REL_TYPES.styles },
    { path: "word/numbering.xml", relTarget: "numbering.xml", type: REL_TYPES.numbering },
    { path: "word/settings.xml", relTarget: "settings.xml", type: REL_TYPES.settings },
    { path: "word/webSettings.xml", relTarget: "webSettings.xml", type: REL_TYPES.webSettings },
    { path: "word/fontTable.xml", relTarget: "fontTable.xml", type: REL_TYPES.fontTable },
    { path: "word/footnotes.xml", relTarget: "footnotes.xml", type: REL_TYPES.footnotes },
    { path: "word/endnotes.xml", relTarget: "endnotes.xml", type: REL_TYPES.endnotes },
    { path: "word/comments.xml", relTarget: "comments.xml", type: REL_TYPES.comments },
    { path: "word/theme/theme1.xml", relTarget: "theme/theme1.xml", type: REL_TYPES.theme },
  ];

  for (const cand of orphanCandidates) {
    if (entries.has(cand.path)) {
      const alreadyLinked = docRels.some((r) => !r.targetMode && safeDecodeOpcPath(resolveOpcTarget(docRelsPath, r.target)).toLowerCase() === cand.path.toLowerCase());
      if (!alreadyLinked) {
        const apply = canApply("warning");
        const id = nextRelId(docRels);
        if (apply) {
          docRels.push({ id, type: cand.type, target: cand.relTarget });
          dirtyParts.add(docRelsPath);
        }
        pushDiag(
          "warning",
          "ECMA-376 Part 2 §9.3",
          docRelsPath,
          `Part '${cand.path}' exists in archive but is unlinked from '${docRelsPath}'.`,
          `Added relationship ${id} -> '${cand.relTarget}'.`,
          undefined,
          undefined,
          { repaired: apply },
        );
      }
    }
  }

  // 6. Audit & rebuild [Content_Types].xml (only mark dirty when mutated!)
  const ct: ContentTypes = {
    defaults: new Map<string, string>(),
    overrides: new Map<string, string>(),
  };
  const ctDoc = xmlDocs.get("[Content_Types].xml");
  let ctMutated = false;
  if (!ctDoc) {
    const apply = canApply("critical");
    if (apply) ctMutated = true;
    pushDiag(
      "critical",
      "ECMA-376 Part 2 §10.1.2",
      "[Content_Types].xml",
      "Required '[Content_Types].xml' part is missing or unrecoverable.",
      "Synthesized complete '[Content_Types].xml' from package contents.",
      undefined,
      undefined,
      { repaired: apply },
    );
  } else {
    for (const el of childElements(ctDoc, "Default")) {
      const ext = (el.attrs.get("Extension") ?? "").trim().toLowerCase();
      const mime = (el.attrs.get("ContentType") ?? "").trim();
      if (ext && mime) ct.defaults.set(ext, mime);
    }
    for (const el of childElements(ctDoc, "Override")) {
      let pn = (el.attrs.get("PartName") ?? "").trim();
      const mime = (el.attrs.get("ContentType") ?? "").trim();
      if (pn && mime) {
        if (!pn.startsWith("/")) {
          const applyLead = canApply("warning");
          const fixedPn = "/" + pn;
          pushDiag(
            "warning",
            "ECMA-376 Part 2 §10.1.2.3",
            "[Content_Types].xml",
            `Override PartName "${pn}" is missing leading '/'.`,
            `Normalized PartName to "${fixedPn}".`,
            undefined,
            undefined,
            { repaired: applyLead },
          );
          if (applyLead) {
            pn = fixedPn;
            ctMutated = true;
          }
        }
        const relPath = pn.startsWith("/") ? pn.slice(1) : pn;
        const decodedRelPath = safeDecodeOpcPath(relPath);
        if (
          !entries.has(relPath) &&
          !entries.has(decodedRelPath) &&
          !lowerToActual.has(relPath.toLowerCase()) &&
          !lowerToActual.has(decodedRelPath.toLowerCase())
        ) {
          const apply = canApply("warning");
          pushDiag(
            "warning",
            "ECMA-376 Part 2 §10.1.2.3",
            "[Content_Types].xml",
            `Stale <Override PartName="${pn}"> references a part not present in the archive.`,
            `Removed stale Override for '${pn}'.`,
            undefined,
            undefined,
            { repaired: apply },
          );
          if (apply) {
            ctMutated = true;
            continue;
          }
        }
        ct.overrides.set(pn, mime);
      }
    }
  }

  // Ensure essential Default extensions
  const requiredExts = new Set<string>(["rels", "xml"]);
  for (const name of entries.keys()) {
    if (name === "[Content_Types].xml") continue;
    const dot = name.lastIndexOf(".");
    if (dot >= 0) {
      const ext = name.slice(dot + 1).toLowerCase();
      if (ext && DEFAULT_EXT_MIME[ext]) requiredExts.add(ext);
    }
  }
  for (const ext of requiredExts) {
    if (!ct.defaults.has(ext)) {
      const apply = (!ctDoc && ctMutated) || canApply("critical");
      const mime = DEFAULT_EXT_MIME[ext] ?? "application/octet-stream";
      if (apply) {
        ct.defaults.set(ext, mime);
        ctMutated = true;
      }
      pushDiag(
        "critical",
        "ECMA-376 Part 2 §10.1.2.2",
        "[Content_Types].xml",
        `Missing <Default Extension="${ext}"> content type mapping (causes Word open failure).`,
        `Added Default mapping '${ext}' -> '${mime}'.`,
        undefined,
        undefined,
        { repaired: apply },
      );
    }
  }

  // Ensure exact Overrides for all known OOXML XML parts present in archive
  // (preserve valid WordprocessingML macro-enabled/template MIME types!)
  const VALID_DOC_MAIN_MIMES = new Set([
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "application/vnd.ms-word.document.macroEnabled.main+xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
  ]);
  for (const name of entries.keys()) {
    if (name === "[Content_Types].xml" || name.endsWith(".rels")) continue;
    for (const spec of PART_CONTENT_TYPES) {
      if (spec.pattern.test(name)) {
        const pn = "/" + name;
        const existing = ct.overrides.get(pn);
        const isAllowedDocVariant =
          /^word\/document\.xml$/i.test(name) && existing !== undefined && VALID_DOC_MAIN_MIMES.has(existing);
        if (existing !== spec.contentType && !isAllowedDocVariant) {
          const sev: Severity = existing ? "warning" : "critical";
          const apply = (!ctDoc && ctMutated) || canApply(sev);
          if (apply) {
            ctMutated = true;
            ct.overrides.set(pn, spec.contentType);
          }
          pushDiag(
            sev,
            "ECMA-376 Part 2 §10.1.2.3",
            "[Content_Types].xml",
            existing
              ? `Override ContentType for '${pn}' was '${existing}', expected '${spec.contentType}'.`
              : `Missing required <Override> ContentType entry for '${pn}'.`,
            `Set Override '${pn}' -> '${spec.contentType}'.`,
            undefined,
            undefined,
            { repaired: apply },
          );
        }
        break;
      }
    }
  }
  if (ctMutated) dirtyParts.add("[Content_Types].xml");

  return {
    xmlDocs,
    originalXml,
    rels,
    contentTypes: ct,
    removedRelIds,
    renamedRelIds,
    mainDocumentPath,
    dirtyParts,
  };
}
