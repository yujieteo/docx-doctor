import type { BookmarkInfo, CrossRefAudit, Diagnostic, HyperlinkAudit, Relationship } from "./types";
import {
  isLikelyExternalUri,
  nextRelId,
  REL_TYPES,
  relsPathForPart,
  resolveOpcTarget,
  sanitizeExternalUri,
  type OpcRepairOutput,
} from "./opc";
import {
  childElements,
  findAll,
  firstChild,
  getAttr,
  getTextContent,
  KNOWN_NAMESPACES,
  localName,
  makeElement,
  makeText,
  type XmlElement,
  type XmlNode,
} from "./xml";

// ============================================================================
// ECMA-376 Part 1 XSD <xsd:sequence> Canonical Child Orders
// ============================================================================

const ORDER_PPR = [
  "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
  "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
  "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
  "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
  "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
  "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
];

const ORDER_RPR = [
  "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
  "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
  "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
  "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
  "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
];

const ORDER_TBLPR = [
  "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
  "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
  "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
  "tblPrChange",
];

const ORDER_TCPR = [
  "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
  "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "tcPrChange",
];

const ORDER_SECTPR = [
  "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz",
  "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt",
  "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
  "printerSettings", "sectPrChange",
];

const CSS_COLOR_MAP: Record<string, string> = {
  black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF",
  yellow: "FFFF00", cyan: "00FFFF", magenta: "FF00FF", gray: "808080", grey: "808080",
  navy: "000080", teal: "008080", purple: "800080", orange: "FFA500", maroon: "800000",
  silver: "C0C0C0", darkblue: "00008B", darkred: "8B0000", darkgreen: "006400",
};

// ============================================================================
// Binary Image Header Dimension Inspector (PNG / JPEG / GIF / BMP / WebP)
// ============================================================================

export function inspectImageDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 16) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // PNG: 89 50 4E 47 0D 0A 1A 0A, IHDR width@16, height@20
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47
  ) {
    const w = view.getUint32(16, false);
    const h = view.getUint32(20, false);
    if (w > 0 && h > 0 && w < 50000 && h < 50000) return { width: w, height: h };
  }

  // GIF: GIF87a or GIF89a, width@6 LE, height@8 LE
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    const w = view.getUint16(6, true);
    const h = view.getUint16(8, true);
    if (w > 0 && h > 0) return { width: w, height: h };
  }

  // BMP: BM, width@18 LE, height@22 LE
  if (bytes.length >= 26 && bytes[0] === 0x42 && bytes[1] === 0x4d) {
    const w = Math.abs(view.getInt32(18, true));
    const h = Math.abs(view.getInt32(22, true));
    if (w > 0 && h > 0 && w < 50000 && h < 50000) return { width: w, height: h };
  }

  // JPEG: FF D8 ... SOFn (C0..C3, C5..C7, C9..CB, CD..CF)
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let off = 2;
    while (off + 4 < bytes.length) {
      if (bytes[off] !== 0xff) break;
      while (off < bytes.length && bytes[off] === 0xff) off++;
      if (off >= bytes.length) break;
      const marker = bytes[off++];
      if (marker === 0xd8 || marker === 0xd9 || (marker >= 0xd0 && marker <= 0xd7)) continue;
      if (off + 2 > bytes.length) break;
      const segLen = view.getUint16(off, false);
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        if (off + 7 <= bytes.length) {
          const h = view.getUint16(off + 3, false);
          const w = view.getUint16(off + 5, false);
          if (w > 0 && h > 0) return { width: w, height: h };
        }
        break;
      }
      if (segLen < 2) break;
      off += segLen;
    }
  }

  return null;
}

function normalizeBookmarkKey(s: string): string {
  return s.toLowerCase().replace(/[^a-z0-9]+/g, "");
}

function sanitizeColorHex(raw: string): string | null {
  const t = raw.trim();
  if (!t) return null;
  if (t.toLowerCase() === "auto" || t.toLowerCase() === "none") return t.toLowerCase();
  let hex = t.startsWith("#") ? t.slice(1) : t;
  if (/^[0-9a-fA-F]{3}$/.test(hex)) {
    hex = hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
  }
  if (/^[0-9a-fA-F]{6}$/.test(hex)) {
    return hex.toUpperCase();
  }
  if (CSS_COLOR_MAP[t.toLowerCase()]) {
    return CSS_COLOR_MAP[t.toLowerCase()];
  }
  return null;
}

export interface WmlRepairResult {
  bookmarks: BookmarkInfo[];
  hyperlinks: HyperlinkAudit[];
  crossRefs: CrossRefAudit[];
  headingAnchors: Map<XmlElement, string>; // paragraph element -> bookmark name
}

export function repairWordprocessingML(
  opc: OpcRepairOutput,
  entries: Map<string, Uint8Array>,
  diagnostics: Diagnostic[],
): WmlRepairResult {
  let wmlCounter = diagnostics.filter((d) => d.layer === "wml").length;
  let xrefCounter = diagnostics.filter((d) => d.layer === "crossref").length;
  let mediaCounter = diagnostics.filter((d) => d.layer === "media").length;

  const pushDiag = (
    severity: Diagnostic["severity"],
    layer: "wml" | "crossref" | "media",
    rule: string,
    part: string,
    message: string,
    fixApplied: string,
    beforeSnippet?: string,
    afterSnippet?: string,
    repaired = true,
  ) => {
    const prefix = layer === "wml" ? "WML" : layer === "crossref" ? "XREF" : "MED";
    const num = layer === "wml" ? ++wmlCounter : layer === "crossref" ? ++xrefCounter : ++mediaCounter;
    diagnostics.push({
      id: `${prefix}-${String(num).padStart(3, "0")}`,
      severity,
      layer,
      rule,
      part,
      message,
      fixApplied,
      repaired,
      beforeSnippet,
      afterSnippet,
    });
  };

  // Helper: enforce XSD child order inside a property container (pPr, rPr, tblPr, tcPr, sectPr)
  const enforceOrder = (el: XmlElement, order: string[], part: string, rule: string): boolean => {
    const elems = el.children.filter((c): c is XmlElement => c.kind === "element");
    if (elems.length <= 1) return false;
    const rank = (e: XmlElement): number => {
      const idx = order.indexOf(localName(e.name));
      return idx >= 0 ? idx : order.length + 100;
    };
    let outOfOrder = false;
    let prev = -1;
    for (const e of elems) {
      const r = rank(e);
      if (r < prev) {
        outOfOrder = true;
        break;
      }
      prev = r;
    }
    if (!outOfOrder) return false;

    const before = elems.map((e) => e.name).join(", ");
    // Stable sort by XSD sequence rank
    const indexed = elems.map((e, i) => ({ e, i, r: rank(e) }));
    indexed.sort((a, b) => (a.r !== b.r ? a.r - b.r : a.i - b.i));
    el.children = indexed.map((x) => x.e);
    const after = indexed.map((x) => x.e.name).join(", ");
    pushDiag(
      "error",
      "wml",
      rule,
      part,
      `<${el.name}> children violated ECMA-376 XSD <xsd:sequence> order.`,
      `Reordered <${el.name}> children to match canonical XSD sequence.`,
      before,
      after,
    );
    return true;
  };

  // Helper: ensure *Pr child is first and merge duplicates
  const normalizePrPosition = (parent: XmlElement, prName: string, part: string) => {
    const prs: XmlElement[] = [];
    const rest: XmlNode[] = [];
    let firstIdx = -1;
    parent.children.forEach((ch, idx) => {
      if (ch.kind === "element" && localName(ch.name) === prName) {
        if (firstIdx < 0) firstIdx = idx;
        prs.push(ch);
      } else {
        rest.push(ch);
      }
    });
    if (prs.length === 0) return;
    if (prs.length > 1) {
      const merged = prs[0];
      for (let i = 1; i < prs.length; i++) {
        for (const c of prs[i].children) merged.children.push(c);
      }
      parent.children = [merged, ...rest];
      pushDiag(
        "error",
        "wml",
        `ECMA-376 Part 1 (${parent.name}/${prName})`,
        part,
        `Found ${prs.length} duplicate <w:${prName}> elements inside <${parent.name}>.`,
        `Merged duplicate <w:${prName}> elements into a single first-child container.`,
      );
    } else if (firstIdx > 0) {
      parent.children = [prs[0], ...rest];
      pushDiag(
        "error",
        "wml",
        `ECMA-376 Part 1 (${parent.name}/${prName})`,
        part,
        `<w:${prName}> was not the first child of <${parent.name}> (violates XSD sequence).`,
        `Moved <w:${prName}> to first child position of <${parent.name}>.`,
      );
    }
  };

  // --------------------------------------------------------------------------
  // 1. Repair word/styles.xml (inheritance cycles, dangling refs, XSD order)
  // --------------------------------------------------------------------------
  const validStyleIds = new Map<string, string>(); // lower -> actual styleId
  const styleHeadingLevel = new Map<string, number>(); // styleId -> 1..9
  const stylesDoc = opc.xmlDocs.get("word/styles.xml");

  if (stylesDoc) {
    const styles = childElements(stylesDoc, "style");
    const styleById = new Map<string, XmlElement>();
    for (const st of styles) {
      const sid = getAttr(st, "w:styleId");
      if (sid) {
        validStyleIds.set(sid.toLowerCase(), sid);
        styleById.set(sid, st);
        const nameEl = firstChild(st, "name");
        const sName = nameEl ? (getAttr(nameEl, "w:val") ?? "") : "";
        const hm = /^heading\s*([1-9])$/i.exec(sName) ?? /^heading([1-9])$/i.exec(sid);
        if (hm) {
          styleHeadingLevel.set(sid, parseInt(hm[1], 10));
        } else {
          const pPr = firstChild(st, "pPr");
          const ol = pPr ? firstChild(pPr, "outlineLvl") : undefined;
          const olVal = ol ? parseInt(getAttr(ol, "w:val") ?? "", 10) : NaN;
          if (!Number.isNaN(olVal) && olVal >= 0 && olVal <= 8) {
            styleHeadingLevel.set(sid, olVal + 1);
          }
        }
      }
    }

    // Check basedOn cycles and dangling basedOn / next / link
    for (const st of styles) {
      const sid = getAttr(st, "w:styleId") ?? "<unnamed>";
      const basedOn = firstChild(st, "basedOn");
      if (basedOn) {
        const target = getAttr(basedOn, "w:val") ?? "";
        if (!styleById.has(target)) {
          const ci = validStyleIds.get(target.toLowerCase());
          if (ci) {
            basedOn.attrs.set("w:val", ci);
            pushDiag("warning", "wml", "ECMA-376 §17.7.4.3", "word/styles.xml", `Style '${sid}' basedOn '${target}' had case mismatch.`, `Updated basedOn to '${ci}'.`);
          } else {
            st.children = st.children.filter((c) => c !== basedOn);
            pushDiag("error", "wml", "ECMA-376 §17.7.4.3", "word/styles.xml", `Style '${sid}' references nonexistent basedOn style '${target}'.`, `Removed dangling <w:basedOn w:val="${target}"/>.`);
          }
        }
      }

      // Cycle detection
      const visited = new Set<string>([sid]);
      let cur: XmlElement | undefined = st;
      while (cur) {
        const bo = firstChild(cur, "basedOn");
        const nextId = bo ? getAttr(bo, "w:val") : undefined;
        if (!nextId) break;
        if (visited.has(nextId)) {
          cur.children = cur.children.filter((c) => c !== bo);
          pushDiag(
            "critical",
            "wml",
            "ECMA-376 §17.7.4.3",
            "word/styles.xml",
            `Circular style inheritance detected: '${Array.from(visited).join(" -> ")} -> ${nextId}'.`,
            `Broke cycle by removing <w:basedOn w:val="${nextId}"/> from style '${getAttr(cur, "w:styleId")}'.`,
          );
          break;
        }
        visited.add(nextId);
        cur = styleById.get(nextId);
      }

      for (const refTag of ["next", "link"]) {
        const refEl = firstChild(st, refTag);
        if (refEl) {
          const val = getAttr(refEl, "w:val") ?? "";
          if (val && !styleById.has(val)) {
            st.children = st.children.filter((c) => c !== refEl);
            pushDiag("warning", "wml", "ECMA-376 §17.7.4", "word/styles.xml", `Style '${sid}' <w:${refTag}> references nonexistent style '${val}'.`, `Removed dangling <w:${refTag} w:val="${val}"/>.`);
          }
        }
      }

      const pPr = firstChild(st, "pPr");
      if (pPr) enforceOrder(pPr, ORDER_PPR, "word/styles.xml", "ECMA-376 CT_PPr");
      const rPr = firstChild(st, "rPr");
      if (rPr) enforceOrder(rPr, ORDER_RPR, "word/styles.xml", "ECMA-376 CT_RPr");
      const tblPr = firstChild(st, "tblPr");
      if (tblPr) enforceOrder(tblPr, ORDER_TBLPR, "word/styles.xml", "ECMA-376 CT_TblPr");
      const tcPr = firstChild(st, "tcPr");
      if (tcPr) enforceOrder(tcPr, ORDER_TCPR, "word/styles.xml", "ECMA-376 CT_TcPr");
    }
  }

  // --------------------------------------------------------------------------
  // 2. Repair word/numbering.xml (abstractNum before num, valid references)
  // --------------------------------------------------------------------------
  const validNumIds = new Set<string>();
  const numDoc = opc.xmlDocs.get("word/numbering.xml");
  if (numDoc) {
    const abstractNums: XmlElement[] = [];
    const nums: XmlElement[] = [];
    const others: XmlNode[] = [];
    let seenNumBeforeAbstract = false;

    for (const ch of numDoc.children) {
      if (ch.kind === "element") {
        const ln = localName(ch.name);
        if (ln === "abstractNum") {
          if (nums.length > 0) seenNumBeforeAbstract = true;
          abstractNums.push(ch);
        } else if (ln === "num") {
          nums.push(ch);
        } else {
          others.push(ch);
        }
      }
    }

    if (seenNumBeforeAbstract) {
      pushDiag(
        "critical",
        "wml",
        "ECMA-376 §17.9.17 (CT_Numbering)",
        "word/numbering.xml",
        "<w:abstractNum> element appeared after <w:num> (Word requires all abstractNum definitions before num definitions).",
        "Reordered numbering.xml so all <w:abstractNum> elements precede all <w:num> elements.",
      );
    }

    const validAbstractIds = new Set<string>();
    const dedupAbstract: XmlElement[] = [];
    for (const an of abstractNums) {
      const aid = getAttr(an, "w:abstractNumId");
      if (!aid || validAbstractIds.has(aid)) {
        pushDiag(
          "error",
          "wml",
          "ECMA-376 §17.9.1",
          "word/numbering.xml",
          `Duplicate or missing abstractNumId '${aid ?? ""}'.`,
          "Dropped duplicate/invalid abstractNum entry.",
        );
        continue;
      }
      validAbstractIds.add(aid);
      for (const lvl of childElements(an, "lvl")) {
        const ilvl = parseInt(getAttr(lvl, "w:ilvl") ?? "0", 10);
        if (Number.isNaN(ilvl) || ilvl < 0 || ilvl > 8) {
          lvl.attrs.set("w:ilvl", String(Math.max(0, Math.min(8, Number.isNaN(ilvl) ? 0 : ilvl))));
          pushDiag("error", "wml", "ECMA-376 §17.9.6", "word/numbering.xml", `Invalid numbering level ilvl='${getAttr(lvl, "w:ilvl")}' in abstractNum ${aid}.`, "Clamped ilvl to valid range 0..8.");
        }
        const pPr = firstChild(lvl, "pPr");
        if (pPr) enforceOrder(pPr, ORDER_PPR, "word/numbering.xml", "ECMA-376 CT_PPr");
        const rPr = firstChild(lvl, "rPr");
        if (rPr) enforceOrder(rPr, ORDER_RPR, "word/numbering.xml", "ECMA-376 CT_RPr");
      }
      dedupAbstract.push(an);
    }

    const dedupNums: XmlElement[] = [];
    for (const nm of nums) {
      const nid = getAttr(nm, "w:numId");
      if (!nid || validNumIds.has(nid)) {
        pushDiag("error", "wml", "ECMA-376 §17.9.15", "word/numbering.xml", `Duplicate or missing numId '${nid ?? ""}'.`, "Dropped duplicate/invalid <w:num>.");
        continue;
      }
      let refEl = firstChild(nm, "abstractNumId");
      const targetAid = refEl ? getAttr(refEl, "w:val") : undefined;
      if (!targetAid || !validAbstractIds.has(targetAid)) {
        // Synthesize a valid decimal abstractNum so the list keeps working!
        const synthAid = targetAid && /^\d+$/.test(targetAid) ? targetAid : String(dedupAbstract.length + 100);
        const synth = makeElement("w:abstractNum", { "w:abstractNumId": synthAid }, [
          makeElement("w:multiLevelType", { "w:val": "hybridMultilevel" }),
          makeElement("w:lvl", { "w:ilvl": "0" }, [
            makeElement("w:start", { "w:val": "1" }),
            makeElement("w:numFmt", { "w:val": "decimal" }),
            makeElement("w:lvlText", { "w:val": "%1." }),
            makeElement("w:lvlJc", { "w:val": "left" }),
            makeElement("w:pPr", {}, [makeElement("w:ind", { "w:left": "720", "w:hanging": "360" })]),
          ]),
        ]);
        dedupAbstract.push(synth);
        validAbstractIds.add(synthAid);
        if (!refEl) {
          refEl = makeElement("w:abstractNumId", { "w:val": synthAid });
          nm.children.unshift(refEl);
        } else {
          refEl.attrs.set("w:val", synthAid);
        }
        pushDiag(
          "critical",
          "wml",
          "ECMA-376 §17.9.15",
          "word/numbering.xml",
          `<w:num w:numId="${nid}"> referenced missing abstractNumId='${targetAid ?? "<none>"}'.`,
          `Synthesized valid <w:abstractNum w:abstractNumId="${synthAid}"> and linked numId ${nid} to it.`,
        );
      }
      validNumIds.add(nid);
      dedupNums.push(nm);
    }

    numDoc.children = [...others, ...dedupAbstract, ...dedupNums];
  }

  // --------------------------------------------------------------------------
  // 3. Repair docProps/core.xml timestamps & xsi:type
  // --------------------------------------------------------------------------
  const coreDoc = opc.xmlDocs.get("docProps/core.xml");
  if (coreDoc) {
    for (const tag of ["created", "modified"]) {
      const el = firstChild(coreDoc, tag);
      if (el) {
        const val = getTextContent(el).trim();
        const isoRe = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?(Z|[+-]\d{2}:\d{2})$/;
        if (val && !isoRe.test(val)) {
          const parsed = new Date(val);
          const fixed = Number.isNaN(parsed.getTime()) ? new Date().toISOString().replace(/\.\d{3}Z$/, "Z") : parsed.toISOString().replace(/\.\d{3}Z$/, "Z");
          el.children = [makeText(fixed)];
          pushDiag("warning", "wml", "ECMA-376 Part 2 §11.1 (W3CDTF)", "docProps/core.xml", `Malformed <dcterms:${tag}> timestamp '${val}'.`, `Normalized timestamp to valid W3CDTF '${fixed}'.`);
        }
        if (el.attrs.get("xsi:type") !== "dcterms:W3CDTF") {
          el.attrs.set("xsi:type", "dcterms:W3CDTF");
          if (!coreDoc.attrs.has("xmlns:xsi")) {
            coreDoc.attrs.set("xmlns:xsi", KNOWN_NAMESPACES.xsi);
          }
          pushDiag("warning", "wml", "ECMA-376 Part 2 §11.1", "docProps/core.xml", `<dcterms:${tag}> missing xsi:type="dcterms:W3CDTF".`, `Added xsi:type="dcterms:W3CDTF".`);
        }
      }
    }
  }

  // --------------------------------------------------------------------------
  // 4. Repair footnotes.xml, endnotes.xml, comments.xml
  // --------------------------------------------------------------------------
  const validFootnoteIds = new Set<string>();
  const validEndnoteIds = new Set<string>();
  const validCommentIds = new Set<string>();

  const repairNotePart = (partPath: string, itemTag: string, idSet: Set<string>, needsSeparators: boolean) => {
    const doc = opc.xmlDocs.get(partPath);
    if (!doc) return;
    const items = childElements(doc, itemTag);
    const seenIds = new Set<string>();
    const keptItems: XmlNode[] = [];
    for (const ch of doc.children) {
      if (ch.kind === "element" && localName(ch.name) === itemTag) {
        const id = getAttr(ch, "w:id");
        if (id !== undefined && seenIds.has(id)) {
          pushDiag("error", "wml", "ECMA-376 §17.11", partPath, `Duplicate <w:${itemTag} w:id="${id}"> entry.`, `Removed duplicate ${itemTag} id="${id}".`);
          continue;
        }
        if (id !== undefined) {
          seenIds.add(id);
          idSet.add(id);
        }
        const blocks = ch.children.filter((c) => c.kind === "element");
        if (blocks.length === 0 || localName((blocks[blocks.length - 1] as XmlElement).name) !== "p") {
          ch.children.push(makeElement("w:p"));
          pushDiag("error", "wml", "ECMA-376 §17.11", partPath, `<w:${itemTag} w:id="${id ?? "?"}"> did not end with a <w:p>.`, "Appended empty trailing <w:p/>.");
        }
        keptItems.push(ch);
      } else {
        keptItems.push(ch);
      }
    }
    doc.children = keptItems;
    void items;
    if (needsSeparators) {
      if (!idSet.has("-1")) {
        doc.children.unshift(
          makeElement(`w:${itemTag}`, { "w:type": "separator", "w:id": "-1" }, [
            makeElement("w:p", {}, [makeElement("w:r", {}, [makeElement("w:separator")])]),
          ]),
        );
        idSet.add("-1");
        pushDiag("warning", "wml", "ECMA-376 §17.11.10", partPath, `Missing required separator ${itemTag} (id="-1").`, `Inserted standard separator ${itemTag}.`);
      }
      if (!idSet.has("0")) {
        doc.children.splice(
          1,
          0,
          makeElement(`w:${itemTag}`, { "w:type": "continuationSeparator", "w:id": "0" }, [
            makeElement("w:p", {}, [makeElement("w:r", {}, [makeElement("w:continuationSeparator")])]),
          ]),
        );
        idSet.add("0");
        pushDiag("warning", "wml", "ECMA-376 §17.11.10", partPath, `Missing required continuationSeparator ${itemTag} (id="0").`, `Inserted standard continuationSeparator ${itemTag}.`);
      }
    }
  };

  repairNotePart("word/footnotes.xml", "footnote", validFootnoteIds, true);
  repairNotePart("word/endnotes.xml", "endnote", validEndnoteIds, true);
  repairNotePart("word/comments.xml", "comment", validCommentIds, false);

  // 4b. Repair word/settings.xml dangling r:id references (e.g. broken attachedTemplate)
  const settingsDoc = opc.xmlDocs.get("word/settings.xml");
  if (settingsDoc) {
    const settingsRels = opc.rels.get(relsPathForPart("word/settings.xml")) ?? [];
    const settingsRelIds = new Set(settingsRels.map((r) => r.id));
    settingsDoc.children = settingsDoc.children.filter((ch) => {
      if (ch.kind === "element" && localName(ch.name) === "attachedTemplate") {
        const rid = getAttr(ch, "r:id");
        if (rid && !settingsRelIds.has(rid)) {
          pushDiag(
            "error",
            "wml",
            "ECMA-376 §17.15.1.6 (w:attachedTemplate)",
            "word/settings.xml",
            `<w:attachedTemplate r:id="${rid}"/> references a missing relationship in settings.xml.rels.`,
            "Removed dangling attachedTemplate reference.",
          );
          return false;
        }
      }
      return true;
    });
  }

  // --------------------------------------------------------------------------
  // 5. Story-level structural repair (document, headers, footers, notes, comments)
  // --------------------------------------------------------------------------
  const storyParts: string[] = [opc.mainDocumentPath];
  for (const partName of opc.xmlDocs.keys()) {
    if (
      partName !== opc.mainDocumentPath &&
      /^word\/(header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/i.test(partName)
    ) {
      storyParts.push(partName);
    }
  }

  const bookmarks: BookmarkInfo[] = [];
  const hyperlinks: HyperlinkAudit[] = [];
  const crossRefs: CrossRefAudit[] = [];
  const headingAnchors = new Map<XmlElement, string>();

  const getRelsForPart = (partPath: string): Relationship[] => {
    const rp = relsPathForPart(partPath);
    let list = opc.rels.get(rp);
    if (!list) {
      list = [];
      opc.rels.set(rp, list);
    }
    return list;
  };

  const repairContainerBlocks = (container: XmlElement, part: string, isMainBody: boolean) => {
    // 5a. Ensure body has trailing sectPr and no misplaced middle sectPr
    if (isMainBody) {
      const sectPrIndices: number[] = [];
      container.children.forEach((ch, idx) => {
        if (ch.kind === "element" && localName(ch.name) === "sectPr") {
          sectPrIndices.push(idx);
        }
      });
      if (sectPrIndices.length > 0) {
        const lastIdx = sectPrIndices[sectPrIndices.length - 1];
        // Move any non-final sectPr into preceding paragraph's pPr
        if (sectPrIndices.length > 1) {
          for (let k = sectPrIndices.length - 2; k >= 0; k--) {
            const idx = sectPrIndices[k];
            const straySect = container.children[idx] as XmlElement;
            container.children.splice(idx, 1);
            // Attach to previous paragraph or wrap in a new paragraph
            let prevP: XmlElement | undefined;
            for (let j = idx - 1; j >= 0; j--) {
              const c = container.children[j];
              if (c.kind === "element" && localName(c.name) === "p") {
                prevP = c;
                break;
              }
            }
            if (prevP) {
              let pPr = firstChild(prevP, "pPr");
              if (!pPr) {
                pPr = makeElement("w:pPr");
                prevP.children.unshift(pPr);
              }
              if (!firstChild(pPr, "sectPr")) {
                pPr.children.push(straySect);
              }
            } else {
              const p = makeElement("w:p", {}, [makeElement("w:pPr", {}, [straySect])]);
              container.children.splice(idx, 0, p);
            }
            pushDiag(
              "critical",
              "wml",
              "ECMA-376 §17.6.17 (w:sectPr)",
              part,
              "Found mid-body direct child <w:sectPr> (only one direct-child <w:sectPr> is allowed, and it must be the last element of <w:body>).",
              "Moved mid-body section break into preceding paragraph's <w:pPr>.",
            );
          }
        }
        // Check if remaining direct sectPr is actually last element
        const finalSectIdx = container.children.findIndex((c) => c.kind === "element" && localName(c.name) === "sectPr");
        const lastElemIdx = (() => {
          for (let i = container.children.length - 1; i >= 0; i--) {
            if (container.children[i].kind === "element") return i;
          }
          return -1;
        })();
        if (finalSectIdx >= 0 && finalSectIdx < lastElemIdx) {
          const [sect] = container.children.splice(finalSectIdx, 1);
          container.children.push(sect);
          pushDiag(
            "critical",
            "wml",
            "ECMA-376 §17.6.17 (w:sectPr)",
            part,
            "Body-level <w:sectPr> appeared before trailing content elements.",
            "Moved <w:sectPr> to the final child position of <w:body>.",
          );
        }
        void lastIdx;
      }
      // Ensure body has at least one paragraph
      const hasBlock = container.children.some((c) => c.kind === "element" && (localName(c.name) === "p" || localName(c.name) === "tbl"));
      if (!hasBlock) {
        container.children.unshift(makeElement("w:p"));
        pushDiag("warning", "wml", "ECMA-376 §17.2.2", part, "<w:body> contained no paragraphs or tables.", "Inserted empty <w:p/>.");
      }
    }

    // 5b. Validate every table recursively
    const repairTable = (tbl: XmlElement) => {
      normalizePrPosition(tbl, "tblPr", part);
      const tblPr = firstChild(tbl, "tblPr");
      if (tblPr) {
        enforceOrder(tblPr, ORDER_TBLPR, part, "ECMA-376 CT_TblPr");
        const tblW = firstChild(tblPr, "tblW");
        if (tblW) {
          const wVal = parseInt(getAttr(tblW, "w:w") ?? "0", 10);
          if (Number.isNaN(wVal) || wVal < 0) {
            tblW.attrs.set("w:w", "0");
            tblW.attrs.set("w:type", "auto");
            pushDiag("error", "wml", "ECMA-376 §17.4.64", part, "Negative or invalid <w:tblW> width.", "Reset <w:tblW> to auto.");
          }
          if (!getAttr(tblW, "w:type")) {
            tblW.attrs.set("w:type", wVal === 0 ? "auto" : "dxa");
          }
        }
      }

      const rows = childElements(tbl, "tr");
      let maxCols = 0;
      rows.forEach((tr, rowIdx) => {
        const cells = childElements(tr, "tc");
        if (cells.length === 0) {
          const emptyTc = makeElement("w:tc", {}, [makeElement("w:p")]);
          tr.children.push(emptyTc);
          cells.push(emptyTc);
          pushDiag("critical", "wml", "ECMA-376 §17.4.79", part, `Table row ${rowIdx + 1} contained zero <w:tc> cells (invalid OOXML).`, "Inserted valid empty <w:tc><w:p/></w:tc>.");
        }

        let rowCols = 0;
        for (const tc of cells) {
          normalizePrPosition(tc, "tcPr", part);
          const tcPr = firstChild(tc, "tcPr");
          let span = 1;
          if (tcPr) {
            enforceOrder(tcPr, ORDER_TCPR, part, "ECMA-376 CT_TcPr");
            const gs = firstChild(tcPr, "gridSpan");
            if (gs) {
              const sv = parseInt(getAttr(gs, "w:val") ?? "1", 10);
              if (Number.isNaN(sv) || sv < 1 || sv > 63) {
                const fixed = Math.max(1, Math.min(63, Number.isNaN(sv) ? 1 : sv));
                gs.attrs.set("w:val", String(fixed));
                span = fixed;
                pushDiag("error", "wml", "ECMA-376 §17.4.17", part, `Invalid cell <w:gridSpan w:val="${getAttr(gs, "w:val")}"/>.`, `Clamped gridSpan to ${fixed}.`);
              } else {
                span = sv;
              }
            }
            const vm = firstChild(tcPr, "vMerge");
            if (vm && rowIdx === 0) {
              const vVal = getAttr(vm, "w:val");
              if (!vVal || vVal === "continue") {
                vm.attrs.set("w:val", "restart");
                pushDiag("warning", "wml", "ECMA-376 §17.4.84", part, "First row of table had a <w:vMerge/> continuation cell without a preceding restart.", 'Upgraded first-row <w:vMerge> to w:val="restart".');
              }
            }
            const tcW = firstChild(tcPr, "tcW");
            if (tcW) {
              const wv = parseInt(getAttr(tcW, "w:w") ?? "0", 10);
              if (Number.isNaN(wv) || wv < 0) {
                tcW.attrs.set("w:w", "2400");
                tcW.attrs.set("w:type", "dxa");
                pushDiag("error", "wml", "ECMA-376 §17.4.72", part, "Negative or invalid <w:tcW> cell width.", "Reset cell width to 2400 dxa.");
              }
            }
          }
          rowCols += span;

          // Recurse into nested tables
          for (const nested of childElements(tc, "tbl")) {
            repairTable(nested);
          }

          // CRITICAL WORD CRASH FIX: every <w:tc> MUST end with a <w:p>
          const tcElems = tc.children.filter((c): c is XmlElement => c.kind === "element");
          const lastElem = tcElems[tcElems.length - 1];
          if (!lastElem || localName(lastElem.name) !== "p") {
            tc.children.push(makeElement("w:p"));
            pushDiag(
              "critical",
              "wml",
              "ECMA-376 §17.4.66 (CT_Tc)",
              part,
              `Table cell in row ${rowIdx + 1} did not end with a <w:p> element (causes fatal Word "unreadable content" error).`,
              "Appended mandatory trailing <w:p/> inside <w:tc>.",
              `<w:tc>...${lastElem ? `<${lastElem.name}/>` : "(empty)"}</w:tc>`,
              `<w:tc>...<w:p/></w:tc>`,
            );
          }
        }
        if (rowCols > maxCols) maxCols = rowCols;
      });

      // Ensure valid <w:tblGrid> with maxCols <w:gridCol>
      let grid = firstChild(tbl, "tblGrid");
      if (!grid && maxCols > 0) {
        grid = makeElement("w:tblGrid");
        const colW = Math.max(720, Math.floor(9360 / maxCols));
        for (let c = 0; c < maxCols; c++) {
          grid.children.push(makeElement("w:gridCol", { "w:w": String(colW) }));
        }
        const insertAt = tblPr ? tbl.children.indexOf(tblPr) + 1 : 0;
        tbl.children.splice(insertAt, 0, grid);
        pushDiag(
          "error",
          "wml",
          "ECMA-376 §17.4.49 (w:tblGrid)",
          part,
          `Table with ${maxCols} column(s) was missing required <w:tblGrid>.`,
          `Synthesized <w:tblGrid> with ${maxCols} evenly distributed <w:gridCol> definitions.`,
        );
      } else if (grid) {
        const cols = childElements(grid, "gridCol");
        if (cols.length < maxCols) {
          const deficit = maxCols - cols.length;
          const fallbackW = Math.max(720, Math.floor(9360 / maxCols));
          for (let i = 0; i < deficit; i++) {
            grid.children.push(makeElement("w:gridCol", { "w:w": String(fallbackW) }));
          }
          pushDiag(
            "error",
            "wml",
            "ECMA-376 §17.4.49 (w:tblGrid)",
            part,
            `<w:tblGrid> defined ${cols.length} column(s), but table rows span ${maxCols} column(s).`,
            `Added ${deficit} missing <w:gridCol> element(s) to <w:tblGrid>.`,
          );
        }
        for (const gc of childElements(grid, "gridCol")) {
          const gw = parseInt(getAttr(gc, "w:w") ?? "0", 10);
          if (Number.isNaN(gw) || gw <= 0) {
            gc.attrs.set("w:w", "1800");
            pushDiag("warning", "wml", "ECMA-376 §17.4.16", part, "Invalid or zero <w:gridCol w:w> width.", "Set gridCol width to 1800 dxa.");
          }
        }
      }
    };

    for (const tbl of childElements(container, "tbl")) {
      repairTable(tbl);
    }
    // Recurse into sdtContent and txbxContent
    for (const sdt of findAll(container, "sdtContent")) {
      for (const tbl of childElements(sdt, "tbl")) {
        repairTable(tbl);
      }
    }
    for (const txbx of findAll(container, "txbxContent")) {
      for (const tbl of childElements(txbx, "tbl")) {
        repairTable(tbl);
      }
      const elems = txbx.children.filter((c): c is XmlElement => c.kind === "element");
      const lastEl = elems[elems.length - 1];
      if (!lastEl || localName(lastEl.name) !== "p") {
        txbx.children.push(makeElement("w:p"));
        pushDiag(
          "error",
          "wml",
          "ECMA-376 §17.3.1 (w:txbxContent)",
          part,
          "<w:txbxContent> text box container did not end with a <w:p>.",
          "Appended mandatory trailing <w:p/> inside <w:txbxContent>.",
        );
      }
    }
  };

  // Run per-story structural, DrawingML, bookmark, comment/footnote, and field/hyperlink repairs
  for (const part of storyParts) {
    const doc = opc.xmlDocs.get(part);
    if (!doc) continue;

    const partRels = getRelsForPart(part);
    const relById = new Map<string, Relationship>();
    for (const r of partRels) relById.set(r.id, r);

    const body = part === opc.mainDocumentPath ? firstChild(doc, "body") : doc;
    if (part === opc.mainDocumentPath && !body) {
      const newBody = makeElement("w:body", {}, [makeElement("w:p")]);
      doc.children.push(newBody);
      pushDiag("critical", "wml", "ECMA-376 §17.2.3", part, "<w:document> was missing <w:body>.", "Created <w:body> with initial paragraph.");
    }
    const targetContainer = part === opc.mainDocumentPath ? firstChild(doc, "body")! : doc;

    // 5a-5b: Body & Tables
    repairContainerBlocks(targetContainer, part, part === opc.mainDocumentPath);

    // 5c. Repair all sectPr (body-level and paragraph-level)
    for (const sp of findAll(doc, "sectPr")) {
      enforceOrder(sp, ORDER_SECTPR, part, "ECMA-376 CT_SectPr");
      // Check headerReference / footerReference dangling r:id
      sp.children = sp.children.filter((ch) => {
        if (ch.kind === "element" && (localName(ch.name) === "headerReference" || localName(ch.name) === "footerReference")) {
          const rid = getAttr(ch, "r:id");
          if (!rid || !relById.has(rid)) {
            pushDiag(
              "critical",
              "wml",
              "ECMA-376 §17.10.5",
              part,
              `<${ch.name} r:id="${rid ?? ""}"/> references a missing header/footer relationship.`,
              `Removed dangling <${ch.name}> to prevent Word crash.`,
            );
            return false;
          }
        }
        return true;
      });
      const pgSz = firstChild(sp, "pgSz");
      if (pgSz) {
        const pw = parseInt(getAttr(pgSz, "w:w") ?? "12240", 10);
        const ph = parseInt(getAttr(pgSz, "w:h") ?? "15840", 10);
        if (Number.isNaN(pw) || pw < 1440) {
          pgSz.attrs.set("w:w", "12240");
          pushDiag("error", "wml", "ECMA-376 §17.6.13", part, "Invalid <w:pgSz> page width.", "Restored default page width (12240 twips / 8.5 in).");
        }
        if (Number.isNaN(ph) || ph < 1440) {
          pgSz.attrs.set("w:h", "15840");
          pushDiag("error", "wml", "ECMA-376 §17.6.13", part, "Invalid <w:pgSz> page height.", "Restored default page height (15840 twips / 11 in).");
        }
      }
    }

    // 5d. Repair DrawingML: unique wp:docPr & pic:cNvPr IDs, missing blip images, zero wp:extent
    const usedDocPrIds = new Set<number>();
    let nextDocPrId = 1;
    const allocDocPrId = (): number => {
      while (usedDocPrIds.has(nextDocPrId)) nextDocPrId++;
      usedDocPrIds.add(nextDocPrId);
      return nextDocPrId++;
    };

    const sanitizeDrawingsInNode = (parent: XmlElement) => {
      const nextChildren: XmlNode[] = [];
      for (const ch of parent.children) {
        if (ch.kind !== "element") {
          nextChildren.push(ch);
          continue;
        }
        if (localName(ch.name) === "drawing") {
          // Check blip embed targets
          const blips = findAll(ch, "blip");
          let brokenBlipRid: string | null = null;
          let resolvedMediaBytes: Uint8Array | null = null;
          for (const blip of blips) {
            const embed = getAttr(blip, "r:embed");
            if (embed) {
              const rel = relById.get(embed);
              if (!rel) {
                brokenBlipRid = embed;
              } else if (!rel.targetMode) {
                const targetPath = resolveOpcTarget(relsPathForPart(part), rel.target);
                const bytes = entries.get(targetPath);
                if (!bytes) {
                  brokenBlipRid = embed;
                } else {
                  resolvedMediaBytes = bytes;
                }
              }
            }
          }

          if (brokenBlipRid) {
            pushDiag(
              "critical",
              "media",
              "ECMA-376 §20.1.8.13 (a:blip)",
              part,
              `<w:drawing> embeds missing image relationship '${brokenBlipRid}'.`,
              "Removed broken <w:drawing> and inserted descriptive placeholder text run to prevent Word crash.",
            );
            nextChildren.push(makeElement("w:t", { "xml:space": "preserve" }, [makeText(`[Image unavailable: ${brokenBlipRid}]`)]));
            continue;
          }

          // Check wp:docPr unique positive IDs
          for (const docPr of findAll(ch, "docPr")) {
            const rawId = getAttr(docPr, "id") ?? "";
            const numId = parseInt(rawId, 10);
            if (!/^\d+$/.test(rawId) || numId <= 0 || usedDocPrIds.has(numId)) {
              const assigned = allocDocPrId();
              docPr.attrs.set("id", String(assigned));
              pushDiag(
                "critical",
                "media",
                "ECMA-376 §20.4.2.5 (wp:docPr)",
                part,
                `Duplicate or invalid DrawingML <wp:docPr id="${rawId}"/> (triggers Word "unreadable content" error).`,
                `Reassigned unique positive integer id="${assigned}".`,
                `<wp:docPr id="${rawId}"/>`,
                `<wp:docPr id="${assigned}"/>`,
              );
            } else {
              usedDocPrIds.add(numId);
            }
          }

          // Check wp:extent cx/cy dimensions
          for (const ext of findAll(ch, "extent")) {
            const cx = parseInt(getAttr(ext, "cx") ?? "0", 10);
            const cy = parseInt(getAttr(ext, "cy") ?? "0", 10);
            if (Number.isNaN(cx) || cx <= 0 || Number.isNaN(cy) || cy <= 0) {
              const dims = resolvedMediaBytes ? inspectImageDimensions(resolvedMediaBytes) : null;
              let newCx = dims ? dims.width * 9525 : 2857500; // default 3 in
              let newCy = dims ? dims.height * 9525 : 1905000;
              const maxCx = 5486400; // 6 in
              if (newCx > maxCx) {
                const scale = maxCx / newCx;
                newCx = Math.round(newCx * scale);
                newCy = Math.round(newCy * scale);
              }
              ext.attrs.set("cx", String(newCx));
              ext.attrs.set("cy", String(newCy));
              pushDiag(
                "error",
                "media",
                "ECMA-376 §20.4.2.7 (wp:extent)",
                part,
                `Drawing <wp:extent> had invalid dimensions (cx=${cx}, cy=${cy}).`,
                dims
                  ? `Repaired extent from binary image header (${dims.width}×${dims.height}px -> cx=${newCx}, cy=${newCy} EMU).`
                  : `Repaired extent to safe default (${newCx}×${newCy} EMU).`,
              );
            }
          }
          nextChildren.push(ch);
        } else {
          sanitizeDrawingsInNode(ch);
          nextChildren.push(ch);
        }
      }
      parent.children = nextChildren;
    };
    sanitizeDrawingsInNode(doc);

    // 5d-2. Audit legacy VML <v:imagedata r:id="..."/> dangling references & tracked change w:id
    for (const vImg of findAll(doc, "imagedata")) {
      const rid = getAttr(vImg, "r:id");
      if (rid && !relById.has(rid)) {
        vImg.attrs.delete("r:id");
        pushDiag(
          "error",
          "media",
          "ECMA-376 Part 4 (v:imagedata)",
          part,
          `Legacy VML <v:imagedata r:id="${rid}"/> references a missing image relationship.`,
          "Stripped dangling r:id from VML imagedata.",
        );
      }
    }
    let nextRevId = 1000;
    for (const revTag of ["ins", "del"]) {
      for (const rev of findAll(doc, revTag)) {
        if (!getAttr(rev, "w:id")) {
          rev.attrs.set("w:id", String(nextRevId++));
          pushDiag(
            "warning",
            "wml",
            "ECMA-376 §17.13.5",
            part,
            `Tracked change <w:${revTag}> was missing required w:id attribute.`,
            `Assigned w:id="${rev.attrs.get("w:id")}".`,
          );
        }
      }
    }

    // 5e. Repair Paragraphs, Runs, Text, Colors, Styles, Numbering, Comments/Footnotes refs
    const allParagraphs = findAll(doc, "p");

    for (const p of allParagraphs) {
      // Wrap stray direct text nodes in <w:r><w:t>
      p.children = p.children.flatMap((ch): XmlNode[] => {
        if (ch.kind === "text") {
          if (ch.value.trim().length === 0) return [];
          pushDiag("error", "wml", "ECMA-376 §17.3.1.22", part, `Bare text node found directly inside <w:p>: "${ch.value.slice(0, 40)}".`, "Wrapped bare text inside <w:r><w:t>.");
          return [makeElement("w:r", {}, [makeElement("w:t", { "xml:space": "preserve" }, [makeText(ch.value)])])];
        }
        return [ch];
      });

      normalizePrPosition(p, "pPr", part);
      const pPr = firstChild(p, "pPr");
      if (pPr) {
        enforceOrder(pPr, ORDER_PPR, part, "ECMA-376 CT_PPr");

        // Validate pStyle
        const pStyle = firstChild(pPr, "pStyle");
        if (pStyle && validStyleIds.size > 0) {
          const val = getAttr(pStyle, "w:val") ?? "";
          if (val && !Array.from(validStyleIds.values()).includes(val)) {
            const ci = validStyleIds.get(val.toLowerCase());
            if (ci) {
              pStyle.attrs.set("w:val", ci);
              pushDiag("warning", "wml", "ECMA-376 §17.3.1.27", part, `Paragraph style '${val}' had case mismatch.`, `Normalized pStyle to '${ci}'.`);
            }
          }
        }

        // Validate numPr against numbering.xml
        const numPr = firstChild(pPr, "numPr");
        if (numPr) {
          const numIdEl = firstChild(numPr, "numId");
          const ilvlEl = firstChild(numPr, "ilvl");
          if (ilvlEl) {
            const iv = parseInt(getAttr(ilvlEl, "w:val") ?? "0", 10);
            if (Number.isNaN(iv) || iv < 0 || iv > 8) {
              ilvlEl.attrs.set("w:val", String(Math.max(0, Math.min(8, Number.isNaN(iv) ? 0 : iv))));
              pushDiag("error", "wml", "ECMA-376 §17.3.1.12", part, `Invalid paragraph numbering level ilvl='${iv}'.`, "Clamped ilvl to 0..8.");
            }
          }
          if (numIdEl && numDoc) {
            const nid = getAttr(numIdEl, "w:val") ?? "";
            if (nid && nid !== "0" && !validNumIds.has(nid)) {
              pPr.children = pPr.children.filter((c) => c !== numPr);
              pushDiag("error", "wml", "ECMA-376 §17.3.1.19", part, `Paragraph references nonexistent numbering numId='${nid}'.`, "Removed dangling <w:numPr>.");
            }
          }
        }

        // Validate pPr/shd fill
        const shd = firstChild(pPr, "shd");
        if (shd) {
          const fill = getAttr(shd, "w:fill");
          if (fill) {
            const norm = sanitizeColorHex(fill);
            if (!norm) {
              shd.attrs.set("w:fill", "auto");
              pushDiag("warning", "wml", "ECMA-376 §17.3.1.31", part, `Invalid paragraph shading color '${fill}'.`, 'Normalized w:fill to "auto".');
            } else if (norm !== fill) {
              shd.attrs.set("w:fill", norm);
              pushDiag("warning", "wml", "ECMA-376 §17.3.1.31", part, `Non-canonical shading color '${fill}'.`, `Normalized w:fill to '${norm}'.`);
            }
          }
        }

        const pRpr = firstChild(pPr, "rPr");
        if (pRpr) enforceOrder(pRpr, ORDER_RPR, part, "ECMA-376 CT_RPr");
      }

      // Flatten illegal nested <w:hyperlink> inside <w:hyperlink>
      const flattenNestedHyperlinks = (node: XmlElement, insideLink: boolean) => {
        const out: XmlNode[] = [];
        for (const ch of node.children) {
          if (ch.kind === "element" && localName(ch.name) === "hyperlink") {
            if (insideLink) {
              pushDiag("error", "crossref", "ECMA-376 §17.16.22", part, "Illegal nested <w:hyperlink> inside another <w:hyperlink>.", "Flattened inner hyperlink while preserving its formatted runs.");
              flattenNestedHyperlinks(ch, true);
              out.push(...ch.children);
            } else {
              flattenNestedHyperlinks(ch, true);
              out.push(ch);
            }
          } else if (ch.kind === "element") {
            flattenNestedHyperlinks(ch, insideLink);
            out.push(ch);
          } else {
            out.push(ch);
          }
        }
        node.children = out;
      };
      flattenNestedHyperlinks(p, false);
    }

    // Repair all runs <w:r>
    for (const r of findAll(doc, "r")) {
      // Wrap bare text directly inside <w:r>
      r.children = r.children.flatMap((ch): XmlNode[] => {
        if (ch.kind === "text") {
          if (ch.value.trim().length === 0) return [];
          pushDiag("error", "wml", "ECMA-376 §17.3.2.25", part, `Bare text directly inside <w:r>: "${ch.value.slice(0, 40)}".`, "Wrapped bare text inside <w:t>.");
          return [makeElement("w:t", { "xml:space": "preserve" }, [makeText(ch.value)])];
        }
        return [ch];
      });

      normalizePrPosition(r, "rPr", part);
      const rPr = firstChild(r, "rPr");
      if (rPr) {
        enforceOrder(rPr, ORDER_RPR, part, "ECMA-376 CT_RPr");
        const color = firstChild(rPr, "color");
        if (color) {
          const val = getAttr(color, "w:val");
          if (val) {
            const norm = sanitizeColorHex(val);
            if (!norm) {
              color.attrs.set("w:val", "auto");
              pushDiag("warning", "wml", "ECMA-376 §17.3.2.6", part, `Invalid run color value '${val}'.`, 'Normalized w:color to "auto".');
            } else if (norm !== val) {
              color.attrs.set("w:val", norm);
              pushDiag("warning", "wml", "ECMA-376 §17.3.2.6", part, `Non-canonical run color '${val}' (e.g. '#' prefix or CSS name).`, `Normalized w:color to '${norm}'.`);
            }
          }
        }
        for (const szTag of ["sz", "szCs"]) {
          const sz = firstChild(rPr, szTag);
          if (sz) {
            const sv = parseInt(getAttr(sz, "w:val") ?? "", 10);
            if (Number.isNaN(sv) || sv <= 0 || sv > 3276) {
              sz.attrs.set("w:val", "22");
              pushDiag("warning", "wml", "ECMA-376 §17.3.2.38", part, `Invalid font size <w:${szTag} w:val="${getAttr(sz, "w:val")}"/>.`, "Reset font size to 22 half-points (11 pt).");
            }
          }
        }
      }

      // Check xml:space="preserve" on <w:t> and <w:instrText>
      for (const ch of r.children) {
        if (ch.kind === "element" && (localName(ch.name) === "t" || localName(ch.name) === "instrText")) {
          const txt = getTextContent(ch);
          if (txt.length > 0 && (/^\s|\s$|\s{2,}/.test(txt)) && ch.attrs.get("xml:space") !== "preserve") {
            ch.attrs.set("xml:space", "preserve");
          }
        }
      }

      // Remove dangling footnoteReference / endnoteReference / commentReference
      r.children = r.children.filter((ch) => {
        if (ch.kind !== "element") return true;
        const ln = localName(ch.name);
        if (ln === "footnoteReference") {
          const fid = getAttr(ch, "w:id") ?? "";
          if (opc.xmlDocs.has("word/footnotes.xml") && !validFootnoteIds.has(fid)) {
            pushDiag("error", "wml", "ECMA-376 §17.11.14", part, `Dangling <w:footnoteReference w:id="${fid}"/> not found in word/footnotes.xml.`, "Removed dangling footnote reference.");
            return false;
          }
        }
        if (ln === "endnoteReference") {
          const eid = getAttr(ch, "w:id") ?? "";
          if (opc.xmlDocs.has("word/endnotes.xml") && !validEndnoteIds.has(eid)) {
            pushDiag("error", "wml", "ECMA-376 §17.11.7", part, `Dangling <w:endnoteReference w:id="${eid}"/> not found in word/endnotes.xml.`, "Removed dangling endnote reference.");
            return false;
          }
        }
        if (ln === "commentReference") {
          const cid = getAttr(ch, "w:id") ?? "";
          if (opc.xmlDocs.has("word/comments.xml") && !validCommentIds.has(cid)) {
            pushDiag("error", "wml", "ECMA-376 §17.13.4.5", part, `Dangling <w:commentReference w:id="${cid}"/> not found in word/comments.xml.`, "Removed dangling comment reference.");
            return false;
          }
        }
        return true;
      });
    }

    // 5f. Repair Comment Range Start / End balance
    const openComments = new Map<string, XmlElement>();
    const repairCommentRanges = (node: XmlElement) => {
      const next: XmlNode[] = [];
      for (const ch of node.children) {
        if (ch.kind === "element") {
          const ln = localName(ch.name);
          if (ln === "commentRangeStart") {
            const cid = getAttr(ch, "w:id") ?? "";
            if (opc.xmlDocs.has("word/comments.xml") && !validCommentIds.has(cid)) {
              pushDiag("error", "wml", "ECMA-376 §17.13.4.4", part, `Orphan <w:commentRangeStart w:id="${cid}"/> points to nonexistent comment.`, "Removed dangling commentRangeStart.");
              continue;
            }
            openComments.set(cid, node);
            next.push(ch);
          } else if (ln === "commentRangeEnd") {
            const cid = getAttr(ch, "w:id") ?? "";
            if (!openComments.has(cid)) {
              pushDiag("error", "wml", "ECMA-376 §17.13.4.3", part, `Orphan <w:commentRangeEnd w:id="${cid}"/> has no matching commentRangeStart.`, "Removed orphaned commentRangeEnd.");
              continue;
            }
            openComments.delete(cid);
            next.push(ch);
          } else {
            repairCommentRanges(ch);
            next.push(ch);
          }
        } else {
          next.push(ch);
        }
      }
      node.children = next;
    };
    repairCommentRanges(targetContainer);
    for (const [cid, parentNode] of openComments.entries()) {
      parentNode.children.push(makeElement("w:commentRangeEnd", { "w:id": cid }));
      pushDiag("error", "wml", "ECMA-376 §17.13.4.4", part, `Unclosed <w:commentRangeStart w:id="${cid}"/>.`, `Inserted matching <w:commentRangeEnd w:id="${cid}"/>.`);
    }

    // 5g. Bookmarks Lifecycle Repair (duplicate IDs, duplicate names, orphan starts/ends)
    const usedBmIds = new Set<string>();
    const usedBmNames = new Map<string, number>();
    const renamedBmNames = new Map<string, string>(); // old -> new
    const openBookmarks = new Map<string, { newId: string; name: string; parent: XmlElement; startEl: XmlElement }>();
    let nextBmIdNum = 0;
    const allocBmId = (): string => {
      while (usedBmIds.has(String(nextBmIdNum))) nextBmIdNum++;
      const s = String(nextBmIdNum++);
      usedBmIds.add(s);
      return s;
    };

    const repairBookmarksWalk = (node: XmlElement) => {
      const next: XmlNode[] = [];
      for (const ch of node.children) {
        if (ch.kind === "element") {
          const ln = localName(ch.name);
          if (ln === "bookmarkStart") {
            const rawId = getAttr(ch, "w:id") ?? "";
            let bmName = (getAttr(ch, "w:name") ?? "").trim();
            if (!bmName) {
              pushDiag("error", "crossref", "ECMA-376 §17.13.6.2", part, `<w:bookmarkStart w:id="${rawId}"/> has empty w:name.`, "Removed nameless bookmarkStart.");
              continue;
            }
            // Sanitize illegal bookmark characters / >40 char limit
            const cleanName = bmName.replace(/[^\w.-]/g, "_").slice(0, 40);
            if (cleanName !== bmName) {
              renamedBmNames.set(bmName, cleanName);
              pushDiag("warning", "crossref", "ECMA-376 §17.13.6.2", part, `Bookmark name '${bmName}' contained invalid characters or exceeded 40 chars.`, `Normalized bookmark name to '${cleanName}'.`);
              bmName = cleanName;
            }
            const lowerName = bmName.toLowerCase();
            if (usedBmNames.has(lowerName) && bmName !== "_GoBack") {
              const count = usedBmNames.get(lowerName)! + 1;
              usedBmNames.set(lowerName, count);
              const dedupName = `${bmName.slice(0, 36)}_${count}`;
              pushDiag("error", "crossref", "ECMA-376 §17.13.6.2", part, `Duplicate bookmark name '${bmName}'.`, `Renamed duplicate bookmark to '${dedupName}'.`);
              bmName = dedupName;
            } else {
              usedBmNames.set(lowerName, 1);
            }
            ch.attrs.set("w:name", bmName);

            let newId = rawId;
            if (!/^\d+$/.test(rawId) || usedBmIds.has(rawId)) {
              newId = allocBmId();
              pushDiag("error", "crossref", "ECMA-376 §17.13.6.2", part, `Duplicate or invalid bookmark w:id="${rawId}" on '${bmName}'.`, `Reassigned unique bookmark w:id="${newId}".`);
              ch.attrs.set("w:id", newId);
            } else {
              usedBmIds.add(newId);
            }

            // Key open map by original rawId so matching original bookmarkEnd gets updated too!
            openBookmarks.set(rawId || newId, { newId, name: bmName, parent: node, startEl: ch });
            next.push(ch);
          } else if (ln === "bookmarkEnd") {
            const rawId = getAttr(ch, "w:id") ?? "";
            const match = openBookmarks.get(rawId);
            if (!match) {
              pushDiag("error", "crossref", "ECMA-376 §17.13.6.1", part, `Orphaned <w:bookmarkEnd w:id="${rawId}"/> has no matching <w:bookmarkStart>.`, "Removed orphaned bookmarkEnd.");
              continue;
            }
            ch.attrs.set("w:id", match.newId);
            openBookmarks.delete(rawId);
            next.push(ch);
          } else {
            repairBookmarksWalk(ch);
            next.push(ch);
          }
        } else {
          next.push(ch);
        }
      }
      node.children = next;
    };
    repairBookmarksWalk(targetContainer);

    // Close any unclosed bookmarkStarts
    for (const [, info] of openBookmarks.entries()) {
      info.parent.children.push(makeElement("w:bookmarkEnd", { "w:id": info.newId }));
      pushDiag(
        "error",
        "crossref",
        "ECMA-376 §17.13.6.2",
        part,
        `Unclosed <w:bookmarkStart w:id="${info.newId}" w:name="${info.name}"/> missing matching <w:bookmarkEnd>.`,
        `Inserted closing <w:bookmarkEnd w:id="${info.newId}"/>.`,
      );
    }

    // Collect all bookmarks with their text and heading status (for cross-ref resolution!)
    const bmByName = new Map<string, BookmarkInfo>();
    const bmByNorm = new Map<string, BookmarkInfo>();
    const headingsByNorm = new Map<string, { p: XmlElement; text: string; level: number; bmName?: string }>();

    const allPsNow = findAll(doc, "p");
    allPsNow.forEach((p, pIdx) => {
      const pPr = firstChild(p, "pPr");
      const pStyleId = pPr ? getAttr(firstChild(pPr, "pStyle") ?? makeElement("x"), "w:val") : undefined;
      let hLevel = pStyleId ? styleHeadingLevel.get(pStyleId) : undefined;
      if (!hLevel && pStyleId) {
        const m = /^heading\s*([1-9])$/i.exec(pStyleId);
        if (m) hLevel = parseInt(m[1], 10);
      }
      if (!hLevel && pPr) {
        const ol = firstChild(pPr, "outlineLvl");
        const ov = ol ? parseInt(getAttr(ol, "w:val") ?? "", 10) : NaN;
        if (!Number.isNaN(ov) && ov >= 0 && ov <= 8) hLevel = ov + 1;
      }

      const fullParaText = getParagraphVisibleText(p).trim();
      const bmStarts = findAll(p, "bookmarkStart");
      let firstBmName: string | undefined;

      for (const bs of bmStarts) {
        const id = getAttr(bs, "w:id") ?? "";
        const name = getAttr(bs, "w:name") ?? "";
        if (!name || name === "_GoBack") continue;
        if (!firstBmName) firstBmName = name;
        const spanned = extractBookmarkTextInParagraph(p, id) || fullParaText;
        const info: BookmarkInfo = {
          id,
          name,
          part,
          paragraphIndex: pIdx,
          text: spanned,
          isHeading: !!hLevel,
          headingLevel: hLevel,
        };
        bookmarks.push(info);
        bmByName.set(name, info);
        bmByName.set(name.toLowerCase(), info);
        bmByNorm.set(normalizeBookmarkKey(name), info);
      }

      if (hLevel && fullParaText) {
        if (firstBmName) {
          headingAnchors.set(p, firstBmName);
        }
        headingsByNorm.set(normalizeBookmarkKey(fullParaText), {
          p,
          text: fullParaText,
          level: hLevel,
          bmName: firstBmName,
        });
      }
    });

    // Helper: resolve or auto-heal a bookmark target name
    const resolveBookmarkTarget = (rawTarget: string): { info: BookmarkInfo | null; repairedName?: string; createdOnHeading?: boolean } => {
      const t = renamedBmNames.get(rawTarget) ?? rawTarget;
      const exact = bmByName.get(t);
      if (exact) return { info: exact, repairedName: t !== rawTarget ? t : undefined };

      const ci = bmByName.get(t.toLowerCase());
      if (ci) return { info: ci, repairedName: ci.name };

      const norm = normalizeBookmarkKey(t);
      const normHit = bmByNorm.get(norm);
      if (normHit) return { info: normHit, repairedName: normHit.name };

      // Check if it matches a heading text (even with common prefixes like sec_, ch_, _Ref, fig_)
      const stripped = norm.replace(/^(sec|section|ch|chapter|ref|heading|h|bm|toc)/, "");
      for (const [hNorm, hObj] of headingsByNorm.entries()) {
        if (hNorm === norm || (stripped.length >= 3 && (hNorm.includes(stripped) || stripped.includes(hNorm)))) {
          if (hObj.bmName && bmByName.has(hObj.bmName)) {
            return { info: bmByName.get(hObj.bmName)!, repairedName: hObj.bmName };
          }
          // Auto-create bookmark on the target heading!
          const newId = allocBmId();
          const newName = t.replace(/[^\w.-]/g, "_").slice(0, 40) || `bm_${newId}`;
          const startEl = makeElement("w:bookmarkStart", { "w:id": newId, "w:name": newName });
          const endEl = makeElement("w:bookmarkEnd", { "w:id": newId });
          const insertPos = hObj.p.children.length > 0 && hObj.p.children[0].kind === "element" && localName(hObj.p.children[0].name) === "pPr" ? 1 : 0;
          hObj.p.children.splice(insertPos, 0, startEl);
          hObj.p.children.push(endEl);
          hObj.bmName = newName;
          headingAnchors.set(hObj.p, newName);
          const created: BookmarkInfo = {
            id: newId,
            name: newName,
            part,
            paragraphIndex: -1,
            text: hObj.text,
            isHeading: true,
            headingLevel: hObj.level,
          };
          bookmarks.push(created);
          bmByName.set(newName, created);
          bmByName.set(newName.toLowerCase(), created);
          bmByNorm.set(normalizeBookmarkKey(newName), created);
          return { info: created, repairedName: newName, createdOnHeading: true };
        }
      }

      // Substring match against existing bookmarks
      if (norm.length >= 3) {
        for (const [k, info] of bmByNorm.entries()) {
          if (k.includes(norm) || norm.includes(k)) {
            return { info, repairedName: info.name };
          }
        }
      }

      return { info: null };
    };

    // 5h. Repair Hyperlinks (<w:hyperlink>)
    const repairHyperlinksWalk = (node: XmlElement) => {
      const next: XmlNode[] = [];
      for (const ch of node.children) {
        if (ch.kind !== "element") {
          next.push(ch);
          continue;
        }
        if (localName(ch.name) === "hyperlink") {
          const rid = getAttr(ch, "r:id");
          const anchor = getAttr(ch, "w:anchor");
          const displayText = getParagraphVisibleText(ch).trim();

          if (rid) {
            const rel = relById.get(rid);
            if (rel) {
              hyperlinks.push({
                part,
                kind: "external",
                rId: rid,
                anchor,
                target: rel.target + (anchor ? `#${anchor}` : ""),
                displayText,
                status: "valid",
              });
              next.push(ch);
              continue;
            }

            // Dangling r:id! Can we recover URL from display text or fall back to anchor?
            if (anchor) {
              ch.attrs.delete("r:id");
              const res = resolveBookmarkTarget(anchor);
              if (res.info) {
                if (res.repairedName) ch.attrs.set("w:anchor", res.repairedName);
                pushDiag("error", "crossref", "ECMA-376 §17.16.22", part, `<w:hyperlink> had dangling r:id="${rid}", kept valid internal w:anchor="${res.info.name}".`, "Removed dangling r:id and preserved internal anchor.");
                hyperlinks.push({ part, kind: "internal", anchor: res.info.name, target: `#${res.info.name}`, displayText, status: "repaired", note: "Removed dangling r:id" });
                next.push(ch);
                continue;
              }
            }

            if (isLikelyExternalUri(displayText)) {
              const sanitized = sanitizeExternalUri(displayText);
              const newId = nextRelId(partRels);
              const newRel: Relationship = { id: newId, type: REL_TYPES.hyperlink, target: sanitized.uri, targetMode: "External" };
              partRels.push(newRel);
              relById.set(newId, newRel);
              ch.attrs.set("r:id", newId);
              pushDiag(
                "critical",
                "crossref",
                "ECMA-376 §17.16.22",
                part,
                `<w:hyperlink r:id="${rid}"> pointed to a missing relationship, but its display text is URL '${displayText}'.`,
                `Synthesized External relationship ${newId} -> '${sanitized.uri}' and rebound hyperlink.`,
              );
              hyperlinks.push({ part, kind: "external", rId: newId, target: sanitized.uri, displayText, status: "repaired", note: "Recovered URL from display text" });
              next.push(ch);
              continue;
            }

            // Unrecoverable dangling r:id: unwrap hyperlink preserving all formatted runs
            pushDiag(
              "critical",
              "crossref",
              "ECMA-376 §17.16.22",
              part,
              `<w:hyperlink r:id="${rid}"> ('${displayText.slice(0, 40)}') references nonexistent relationship '${rid}' (causes Word corruption error).`,
              "Unwrapped dead <w:hyperlink> element while preserving all formatted runs.",
            );
            hyperlinks.push({ part, kind: "external", rId: rid, target: `<missing:${rid}>`, displayText, status: "unwrapped", note: "Dangling r:id removed" });
            next.push(...ch.children);
            continue;
          }

          if (anchor) {
            const res = resolveBookmarkTarget(anchor);
            if (res.info) {
              if (res.repairedName && res.repairedName !== anchor) {
                ch.attrs.set("w:anchor", res.repairedName);
                pushDiag(
                  "error",
                  "crossref",
                  "ECMA-376 §17.16.22",
                  part,
                  `Internal hyperlink w:anchor="${anchor}" did not match any bookmark.`,
                  res.createdOnHeading
                    ? `Matched heading '${res.info.text}' and inserted bookmark '${res.repairedName}'.`
                    : `Rebound w:anchor from '${anchor}' to matching bookmark '${res.repairedName}'.`,
                );
                hyperlinks.push({ part, kind: "internal", anchor: res.repairedName, target: `#${res.repairedName}`, displayText, status: "repaired", note: `Matched '${anchor}' -> '${res.repairedName}'` });
              } else if (res.createdOnHeading) {
                pushDiag(
                  "error",
                  "crossref",
                  "ECMA-376 §17.16.22",
                  part,
                  `Internal hyperlink w:anchor="${anchor}" targeted heading '${res.info.text}' which had no bookmark.`,
                  `Inserted bookmark '${res.info.name}' on target heading so cross-reference resolves live.`,
                );
                hyperlinks.push({ part, kind: "internal", anchor: res.info.name, target: `#${res.info.name}`, displayText, status: "repaired", note: "Created missing bookmark on target heading" });
              } else {
                hyperlinks.push({ part, kind: "internal", anchor: res.info.name, target: `#${res.info.name}`, displayText, status: "valid" });
              }
              next.push(ch);
              continue;
            } else {
              pushDiag(
                "warning",
                "crossref",
                "ECMA-376 §17.16.22",
                part,
                `Internal hyperlink w:anchor="${anchor}" ('${displayText.slice(0, 40)}') points to an undefined bookmark.`,
                "Unwrapped broken internal anchor while preserving formatted text.",
              );
              hyperlinks.push({ part, kind: "internal", anchor, target: `#${anchor}`, displayText, status: "unwrapped", note: "Target bookmark not found" });
              next.push(...ch.children);
              continue;
            }
          }

          // Neither r:id nor w:anchor!
          if (isLikelyExternalUri(displayText)) {
            const sanitized = sanitizeExternalUri(displayText);
            const newId = nextRelId(partRels);
            const newRel: Relationship = { id: newId, type: REL_TYPES.hyperlink, target: sanitized.uri, targetMode: "External" };
            partRels.push(newRel);
            relById.set(newId, newRel);
            ch.attrs.set("r:id", newId);
            pushDiag("error", "crossref", "ECMA-376 §17.16.22", part, `<w:hyperlink> had neither r:id nor w:anchor, recovered URL '${sanitized.uri}' from text.`, `Created External rel ${newId}.`);
            hyperlinks.push({ part, kind: "external", rId: newId, target: sanitized.uri, displayText, status: "repaired" });
            next.push(ch);
          } else {
            pushDiag("warning", "crossref", "ECMA-376 §17.16.22", part, "<w:hyperlink> had neither r:id nor w:anchor.", "Unwrapped empty hyperlink wrapper.");
            next.push(...ch.children);
          }
          continue;
        }

        repairHyperlinksWalk(ch);
        next.push(ch);
      }
      node.children = next;
    };
    repairHyperlinksWalk(targetContainer);

    // 5i. Complex Field Code (w:fldChar) Balancing + Cross-Reference Evaluation & Repair
    for (const p of allPsNow) {
      // Balance fldChar begin / separate / end inside paragraph
      interface OpenField {
        beginIdx: number;
        separateIdx: number;
        instrRuns: XmlElement[];
        resultRuns: XmlElement[];
      }
      const fieldStack: OpenField[] = [];
      const cleanedChildren: XmlNode[] = [];

      for (let i = 0; i < p.children.length; i++) {
        const ch = p.children[i];
        if (ch.kind === "element" && localName(ch.name) === "r") {
          const fc = firstChild(ch, "fldChar");
          if (fc) {
            const ftype = getAttr(fc, "w:fldCharType");
            if (ftype === "begin") {
              fieldStack.push({ beginIdx: cleanedChildren.length, separateIdx: -1, instrRuns: [], resultRuns: [] });
              cleanedChildren.push(ch);
              continue;
            } else if (ftype === "separate") {
              if (fieldStack.length === 0) {
                pushDiag("error", "crossref", "ECMA-376 §17.16.18", part, "Stray <w:fldChar w:fldCharType=\"separate\"/> without opening begin.", "Removed orphaned separate field marker.");
                continue;
              }
              fieldStack[fieldStack.length - 1].separateIdx = cleanedChildren.length;
              cleanedChildren.push(ch);
              continue;
            } else if (ftype === "end") {
              if (fieldStack.length === 0) {
                pushDiag("error", "crossref", "ECMA-376 §17.16.18", part, "Stray <w:fldChar w:fldCharType=\"end\"/> without opening begin.", "Removed orphaned end field marker.");
                continue;
              }
              const completed = fieldStack.pop()!;
              cleanedChildren.push(ch);
              evaluateAndRepairField(completed, cleanedChildren, part, resolveBookmarkTarget, partRels, relById, hyperlinks, crossRefs, pushDiag);
              continue;
            }
          }
          if (fieldStack.length > 0) {
            const top = fieldStack[fieldStack.length - 1];
            if (top.separateIdx < 0) top.instrRuns.push(ch);
            else top.resultRuns.push(ch);
          }
        }
        cleanedChildren.push(ch);
      }

      // Close any unclosed begin fields at end of paragraph!
      while (fieldStack.length > 0) {
        const unclosed = fieldStack.pop()!;
        if (unclosed.separateIdx < 0) {
          unclosed.separateIdx = cleanedChildren.length;
          cleanedChildren.push(makeElement("w:r", {}, [makeElement("w:fldChar", { "w:fldCharType": "separate" })]));
        }
        cleanedChildren.push(makeElement("w:r", {}, [makeElement("w:fldChar", { "w:fldCharType": "end" })]));
        pushDiag(
          "critical",
          "crossref",
          "ECMA-376 §17.16.18 (w:fldChar)",
          part,
          "Unclosed complex field (<w:fldChar w:fldCharType=\"begin\"/> missing closing end).",
          "Inserted missing field separate/end markers and evaluated field value.",
        );
        evaluateAndRepairField(unclosed, cleanedChildren, part, resolveBookmarkTarget, partRels, relById, hyperlinks, crossRefs, pushDiag);
      }

      p.children = cleanedChildren;

      // Also repair <w:fldSimple w:instr="...">
      for (const fs of childElements(p, "fldSimple")) {
        const instr = (getAttr(fs, "w:instr") ?? "").trim();
        const parsed = parseFieldInstruction(instr);
        const origDisplay = getParagraphVisibleText(fs).trim();
        if (parsed && (parsed.kind === "REF" || parsed.kind === "PAGEREF")) {
          const res = resolveBookmarkTarget(parsed.target);
          if (res.info) {
            let status: CrossRefAudit["status"] = "valid";
            let resolvedText = origDisplay;
            if (res.repairedName && res.repairedName !== parsed.target) {
              const newInstr = instr.replace(parsed.target, res.repairedName);
              fs.attrs.set("w:instr", newInstr);
              status = "repaired";
              pushDiag("error", "crossref", "ECMA-376 §17.16.20", part, `Simple field '${instr}' targeted missing bookmark '${parsed.target}'.`, `Rebound field to bookmark '${res.repairedName}'.`);
            }
            if (parsed.kind === "REF" && (!origDisplay || /Error!/i.test(origDisplay))) {
              resolvedText = res.info.text || res.info.name;
              replaceSimpleFieldText(fs, resolvedText);
              status = "repaired";
              pushDiag("error", "crossref", "ECMA-376 §17.16.20", part, `Simple REF field '${instr}' had broken/stale cached text '${origDisplay}'.`, `Updated cached cross-reference text to '${resolvedText}'.`);
            }
            crossRefs.push({
              part,
              fieldType: parsed.kind,
              instruction: getAttr(fs, "w:instr") ?? instr,
              targetBookmark: res.info.name,
              originalDisplay: origDisplay,
              resolvedDisplay: resolvedText,
              status,
            });
          } else {
            crossRefs.push({
              part,
              fieldType: parsed.kind,
              instruction: instr,
              targetBookmark: parsed.target,
              originalDisplay: origDisplay,
              resolvedDisplay: origDisplay || `[Unresolved: ${parsed.target}]`,
              status: "unresolved",
            });
          }
        }
      }
    }
  }

  return { bookmarks, hyperlinks, crossRefs, headingAnchors };
}

export interface ParsedFieldInstr {
  kind: string;
  target: string;
  flags: string[];
  raw: string;
}

export function parseFieldInstruction(raw: string): ParsedFieldInstr | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  // Tokenize respecting double quotes
  const tokens: string[] = [];
  let i = 0;
  while (i < trimmed.length) {
    while (i < trimmed.length && /\s/.test(trimmed[i])) i++;
    if (i >= trimmed.length) break;
    if (trimmed[i] === '"') {
      i++;
      let tok = "";
      while (i < trimmed.length && trimmed[i] !== '"') {
        if (trimmed[i] === "\\" && i + 1 < trimmed.length) {
          i++;
          tok += trimmed[i++];
        } else {
          tok += trimmed[i++];
        }
      }
      if (i < trimmed.length && trimmed[i] === '"') i++;
      tokens.push(tok);
    } else {
      let tok = "";
      while (i < trimmed.length && !/\s/.test(trimmed[i])) tok += trimmed[i++];
      tokens.push(tok);
    }
  }
  if (tokens.length === 0) return null;
  const kind = tokens[0].toUpperCase();
  const flags: string[] = [];
  let target = "";
  for (let k = 1; k < tokens.length; k++) {
    const t = tokens[k];
    if (t.startsWith("\\")) {
      flags.push(t.toLowerCase());
      if (t.toLowerCase() === "\\l" && k + 1 < tokens.length) {
        target = tokens[++k];
      }
    } else if (!target) {
      target = t;
    }
  }
  return { kind, target, flags, raw: trimmed };
}

function getParagraphVisibleText(el: XmlElement): string {
  let out = "";
  const walk = (n: XmlElement) => {
    for (const ch of n.children) {
      if (ch.kind === "element") {
        const ln = localName(ch.name);
        if (ln === "t" || ln === "delText") out += getTextContent(ch);
        else if (ln === "tab") out += " ";
        else if (ln === "br" || ln === "cr") out += " ";
        else if (ln !== "instrText" && ln !== "pPr" && ln !== "rPr") walk(ch);
      }
    }
  };
  walk(el);
  return out;
}

function extractBookmarkTextInParagraph(p: XmlElement, bmId: string): string {
  let inside = false;
  let text = "";
  const walk = (el: XmlElement) => {
    for (const ch of el.children) {
      if (ch.kind !== "element") continue;
      const ln = localName(ch.name);
      if (ln === "bookmarkStart" && getAttr(ch, "w:id") === bmId) {
        inside = true;
        continue;
      }
      if (ln === "bookmarkEnd" && getAttr(ch, "w:id") === bmId) {
        inside = false;
        continue;
      }
      if (inside) {
        if (ln === "t") text += getTextContent(ch);
        else if (ln !== "instrText" && ln !== "pPr" && ln !== "rPr") walk(ch);
      } else if (ln !== "pPr" && ln !== "rPr") {
        walk(ch);
      }
    }
  };
  walk(p);
  return text.trim();
}

function replaceSimpleFieldText(fs: XmlElement, text: string) {
  const existingRun = firstChild(fs, "r");
  const rPr = existingRun ? firstChild(existingRun, "rPr") : undefined;
  const newRun = makeElement("w:r", {}, [
    ...(rPr ? [rPr] : []),
    makeElement("w:t", { "xml:space": "preserve" }, [makeText(text)]),
  ]);
  fs.children = [newRun];
}

function evaluateAndRepairField(
  field: { beginIdx: number; separateIdx: number; instrRuns: XmlElement[]; resultRuns: XmlElement[] },
  parentChildren: XmlNode[],
  part: string,
  resolveBookmarkTarget: (t: string) => { info: BookmarkInfo | null; repairedName?: string; createdOnHeading?: boolean },
  _partRels: Relationship[],
  _relById: Map<string, Relationship>,
  hyperlinks: HyperlinkAudit[],
  crossRefs: CrossRefAudit[],
  pushDiag: (
    severity: Diagnostic["severity"],
    layer: "wml" | "crossref" | "media",
    rule: string,
    part: string,
    message: string,
    fixApplied: string,
    beforeSnippet?: string,
    afterSnippet?: string,
    repaired?: boolean,
  ) => void,
) {
  let instrRaw = "";
  for (const r of field.instrRuns) {
    for (const it of findAll(r, "instrText")) {
      instrRaw += getTextContent(it);
    }
  }
  const parsed = parseFieldInstruction(instrRaw);
  if (!parsed) return;

  let origDisplay = "";
  for (const r of field.resultRuns) {
    for (const t of findAll(r, "t")) origDisplay += getTextContent(t);
  }
  origDisplay = origDisplay.trim();

  if (parsed.kind === "REF" || parsed.kind === "PAGEREF") {
    const res = resolveBookmarkTarget(parsed.target);
    if (res.info) {
      let status: CrossRefAudit["status"] = "valid";
      let updatedDisplay = origDisplay;
      if (res.repairedName && res.repairedName !== parsed.target) {
        // Rewrite instrText
        const newInstr = instrRaw.replace(parsed.target, res.repairedName);
        if (field.instrRuns.length > 0) {
          const firstIt = findAll(field.instrRuns[0], "instrText")[0];
          if (firstIt) {
            firstIt.children = [makeText(` ${newInstr.trim()} `)];
            firstIt.attrs.set("xml:space", "preserve");
          }
          for (let k = 1; k < field.instrRuns.length; k++) {
            for (const it of findAll(field.instrRuns[k], "instrText")) {
              it.children = [];
            }
          }
        }
        status = "repaired";
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.51 (REF/PAGEREF)",
          part,
          `Complex field '${parsed.raw}' referenced missing bookmark '${parsed.target}'.`,
          res.createdOnHeading
            ? `Created bookmark '${res.repairedName}' on matching heading '${res.info.text}' and updated field.`
            : `Rebound field target from '${parsed.target}' to bookmark '${res.repairedName}'.`,
        );
      }

      if (parsed.kind === "REF" && (!origDisplay || /Error!/i.test(origDisplay))) {
        updatedDisplay = res.info.text || res.info.name;
        status = "repaired";
        // Replace result runs between separateIdx and end
        const sepIdx = field.separateIdx;
        const endIdx = parentChildren.length - 1;
        const sampleRpr = field.resultRuns[0] ? firstChild(field.resultRuns[0], "rPr") : undefined;
        const replacementRun = makeElement("w:r", {}, [
          ...(sampleRpr ? [sampleRpr] : []),
          makeElement("w:t", { "xml:space": "preserve" }, [makeText(updatedDisplay)]),
        ]);
        if (sepIdx >= 0 && endIdx > sepIdx) {
          parentChildren.splice(sepIdx + 1, endIdx - sepIdx - 1, replacementRun);
        }
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.51 (REF)",
          part,
          `Cross-reference field '${parsed.raw}' had stale/error display text '${origDisplay || "<empty>"}'.`,
          `Repaired cached display text to '${updatedDisplay}'.`,
          origDisplay || "<empty>",
          updatedDisplay,
        );
      } else if (parsed.kind === "PAGEREF" && /Error!/i.test(origDisplay)) {
        updatedDisplay = "1";
        status = "repaired";
        const sepIdx = field.separateIdx;
        const endIdx = parentChildren.length - 1;
        const replacementRun = makeElement("w:r", {}, [makeElement("w:t", {}, [makeText("1")])]);
        if (sepIdx >= 0 && endIdx > sepIdx) {
          parentChildren.splice(sepIdx + 1, endIdx - sepIdx - 1, replacementRun);
        }
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.45 (PAGEREF)",
          part,
          `PAGEREF field '${parsed.raw}' had error text '${origDisplay}'.`,
          `Resolved target bookmark '${res.info.name}' and cleared stale error text (live page number computed during layout).`,
        );
      }

      crossRefs.push({
        part,
        fieldType: parsed.kind,
        instruction: parsed.raw,
        targetBookmark: res.info.name,
        originalDisplay: origDisplay,
        resolvedDisplay: updatedDisplay || res.info.text,
        status,
      });
    } else {
      pushDiag(
        "warning",
        "crossref",
        "ECMA-376 §17.16.5.51",
        part,
        `Cross-reference field '${parsed.raw}' targets bookmark '${parsed.target}' which does not exist anywhere in the document.`,
        "Logged unresolved cross-reference and preserved field structure.",
        undefined,
        undefined,
        false,
      );
      crossRefs.push({
        part,
        fieldType: parsed.kind,
        instruction: parsed.raw,
        targetBookmark: parsed.target,
        originalDisplay: origDisplay,
        resolvedDisplay: origDisplay || `[Unresolved: ${parsed.target}]`,
        status: "unresolved",
      });
    }
  } else if (parsed.kind === "HYPERLINK") {
    const isInternal = parsed.flags.includes("\\l");
    if (isInternal) {
      const res = resolveBookmarkTarget(parsed.target);
      hyperlinks.push({
        part,
        kind: "field-internal",
        anchor: res.info?.name ?? parsed.target,
        target: `#${res.info?.name ?? parsed.target}`,
        displayText: origDisplay || parsed.target,
        status: res.info ? (res.repairedName ? "repaired" : "valid") : "unwrapped",
      });
    } else {
      const sanitized = sanitizeExternalUri(parsed.target);
      hyperlinks.push({
        part,
        kind: "field-external",
        target: sanitized.uri,
        displayText: origDisplay || sanitized.uri,
        status: sanitized.changed ? "repaired" : "valid",
      });
    }
  }
}
