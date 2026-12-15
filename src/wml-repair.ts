import type { BookmarkInfo, CrossRefAudit, Diagnostic, HyperlinkAudit, Relationship, RepairMode, Severity } from "./types";
import { extMatchesFormat, inspectAndRepairMedia, type MediaInspection } from "./media";
import {
  isLikelyExternalUri,
  isRepairEnabled,
  nextRelId,
  REL_TYPES,
  relsPathForPart,
  resolveOpcTarget,
  safeDecodeOpcPath,
  sanitizeExternalUri,
  type OpcRepairOutput,
  type RepairFilter,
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

const CHANGE_ELEMENTS = new Set(["pPrChange", "rPrChange", "tblPrChange", "tcPrChange", "sectPrChange"]);

function buildRankMap(order: string[]): Map<string, number> {
  const m = new Map<string, number>();
  for (let i = 0; i < order.length; i++) {
    const name = order[i];
    // Per ECMA-376 / MS-DOCX, *PrChange elements MUST come LAST, AFTER any w14/w15/w16 extension elements!
    if (CHANGE_ELEMENTS.has(name)) {
      m.set(name, 9999);
    } else if (name === "footerReference" && m.has("headerReference")) {
      // EG_HdrFtrReferences is an <xsd:choice> group: headerReference & footerReference may freely interleave!
      m.set(name, m.get("headerReference")!);
    } else {
      m.set(name, i);
    }
  }
  return m;
}

const RANK_PPR = buildRankMap(ORDER_PPR);
const RANK_RPR = buildRankMap(ORDER_RPR);
const RANK_TBLPR = buildRankMap(ORDER_TBLPR);
const RANK_TCPR = buildRankMap(ORDER_TCPR);
const RANK_SECTPR = buildRankMap(ORDER_SECTPR);

const CSS_COLOR_MAP: Record<string, string> = {
  black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF",
  yellow: "FFFF00", cyan: "00FFFF", magenta: "FF00FF", gray: "808080", grey: "808080",
  navy: "000080", teal: "008080", purple: "800080", orange: "FFA500", maroon: "800000",
  silver: "C0C0C0", darkblue: "00008B", darkred: "8B0000", darkgreen: "006400",
};

// Re-export dimension helper for pdf.ts / model.ts compatibility
export function inspectImageDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  const info = inspectAndRepairMedia(bytes);
  if (info.width > 0 && info.height > 0) return { width: info.width, height: info.height };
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
  headingAnchors: Map<XmlElement, string>;
  mediaInfo: Map<string, MediaInspection>;
}

interface CaptionEntry {
  kind: string; // figure, table, equation, chart, listing
  number: string; // "1", "2", "1.1"
  fullText: string;
  labelKey: string; // e.g. "figure1", "table2"
  p: XmlElement;
  part: string;
  bmName?: string;
}

interface HeadingEntry {
  p: XmlElement;
  part: string;
  text: string;
  level: number;
  bmName?: string;
}

export function repairWordprocessingML(
  opc: OpcRepairOutput,
  entries: Map<string, Uint8Array>,
  diagnostics: Diagnostic[],
  modeOrFilter: RepairMode | RepairFilter = "critical",
): WmlRepairResult {
  const filter: RepairFilter =
    typeof modeOrFilter === "string" ? { mode: modeOrFilter } : modeOrFilter;
  const criticalOnly = filter.mode === "critical";
  let wmlCounter = diagnostics.filter((d) => d.layer === "wml").length;
  let xrefCounter = diagnostics.filter((d) => d.layer === "crossref").length;
  let mediaCounter = diagnostics.filter((d) => d.layer === "media").length;

  const peekId = (layer: "wml" | "crossref" | "media") => {
    const prefix = layer === "wml" ? "WML" : layer === "crossref" ? "XREF" : "MED";
    const num = layer === "wml" ? wmlCounter + 1 : layer === "crossref" ? xrefCounter + 1 : mediaCounter + 1;
    return `${prefix}-${String(num).padStart(3, "0")}`;
  };
  const canApply = (layer: "wml" | "crossref" | "media", severity: Severity): boolean =>
    isRepairEnabled(filter, peekId(layer), severity);

  const markDirty = (part: string) => {
    opc.dirtyParts.add(part);
  };

  interface DiagContext {
    location?: string;
    contextText?: string;
    searchPhrase?: string;
    wordFixHint?: string;
    selectable?: boolean;
  }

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
    ctx?: DiagContext,
  ) => {
    if (repaired && severity !== "info" && (part.toLowerCase().endsWith(".xml") || part.toLowerCase().endsWith(".rels"))) {
      opc.dirtyParts.add(part);
    }
    const prefix = layer === "wml" ? "WML" : layer === "crossref" ? "XREF" : "MED";
    const num = layer === "wml" ? ++wmlCounter : layer === "crossref" ? ++xrefCounter : ++mediaCounter;
    diagnostics.push({
      id: `${prefix}-${String(num).padStart(3, "0")}`,
      severity,
      layer,
      rule,
      part,
      location: ctx?.location,
      contextText: ctx?.contextText,
      searchPhrase: ctx?.searchPhrase,
      wordFixHint: ctx?.wordFixHint,
      message,
      fixApplied: repaired ? fixApplied : (fixApplied.startsWith("Skipped") || fixApplied.startsWith("Audit") ? fixApplied : `Skipped (unchecked) — would apply: ${fixApplied}`),
      repaired,
      selectable: ctx?.selectable ?? severity !== "info",
      beforeSnippet,
      afterSnippet,
    });
  };

  const enforceOrder = (el: XmlElement, rankMap: Map<string, number>, part: string, rule: string): boolean => {
    if (criticalOnly) return false;
    const chs = el.children;
    if (chs.length <= 1) return false;
    const fallbackRank = rankMap.size + 100;
    let outOfOrder = false;
    let prev = -1;
    let elemCount = 0;
    for (let i = 0; i < chs.length; i++) {
      const c = chs[i];
      if (c.kind !== "element") continue;
      elemCount++;
      const r = rankMap.get(c.ln) ?? fallbackRank;
      if (r < prev) {
        outOfOrder = true;
        break;
      }
      prev = r;
    }
    if (!outOfOrder || elemCount <= 1) return false;

    const apply = canApply("wml", "error");
    const elems: XmlElement[] = [];
    for (let i = 0; i < chs.length; i++) {
      const c = chs[i];
      if (c.kind === "element") elems.push(c);
    }
    const before = elems.map((e) => e.name).join(", ");
    const indexed = elems.map((e, i) => ({ e, i, r: rankMap.get(e.ln) ?? fallbackRank }));
    indexed.sort((a, b) => (a.r !== b.r ? a.r - b.r : a.i - b.i));
    const after = indexed.map((x) => x.e.name).join(", ");
    if (apply) {
      el.children = indexed.map((x) => x.e);
    }
    pushDiag(
      "error",
      "wml",
      rule,
      part,
      `<${el.name}> children violated ECMA-376 XSD <xsd:sequence> order.`,
      `Reordered <${el.name}> children to match canonical XSD sequence.`,
      before,
      after,
      apply,
    );
    return apply;
  };

  const repairBordersEl = (bdrContainer: XmlElement | undefined, part: string) => {
    if (criticalOnly || !bdrContainer) return;
    for (let i = 0; i < bdrContainer.children.length; i++) {
      const c = bdrContainer.children[i];
      if (c.kind !== "element") continue;
      const v = getAttr(c, "w:val");
      if (v && v.toLowerCase() === "solid") {
        const apply = canApply("wml", "error");
        if (apply) c.attrs.set("w:val", "single");
        pushDiag("error", "wml", "ECMA-376 §17.18.2 (ST_Border)", part, `Border <${c.name} w:val="solid"/> uses invalid CSS enum 'solid'.`, 'Normalized border w:val to "single".', undefined, undefined, apply);
      }
    }
  };

  const repairShdEl = (shd: XmlElement | undefined, part: string) => {
    if (criticalOnly || !shd) return;
    const fill = getAttr(shd, "w:fill");
    if (fill) {
      const norm = sanitizeColorHex(fill);
      if (!norm) {
        const apply = canApply("wml", "warning");
        if (apply) shd.attrs.set("w:fill", "auto");
        pushDiag("warning", "wml", "ECMA-376 §17.3.1.31", part, `Invalid shading color '${fill}'.`, 'Normalized w:fill to "auto".', undefined, undefined, apply);
      } else if (norm !== fill) {
        const apply = canApply("wml", "warning");
        if (apply) shd.attrs.set("w:fill", norm);
        pushDiag("warning", "wml", "ECMA-376 §17.3.1.31", part, `Non-canonical shading color '${fill}'.`, `Normalized w:fill to '${norm}'.`, undefined, undefined, apply);
      }
      if (!getAttr(shd, "w:val")) {
        const apply = canApply("wml", "warning");
        if (apply) shd.attrs.set("w:val", "clear");
        pushDiag("warning", "wml", "ECMA-376 §17.3.1.31 (CT_Shd)", part, `<w:shd w:fill="${shd.attrs.get("w:fill")}"/> was missing required w:val attribute.`, 'Added w:val="clear".', undefined, undefined, apply);
      }
    }
  };

  const normalizePrPosition = (parent: XmlElement, prName: string, part: string) => {
    if (criticalOnly) return;
    const chs = parent.children;
    if (chs.length === 0) return;
    // Fast path: 0 or 1 prName as the FIRST ELEMENT child (ignore pretty-print whitespace text nodes!)
    let count = 0;
    let seenOtherElemBefore = false;
    for (let i = 0; i < chs.length; i++) {
      const ch = chs[i];
      if (ch.kind !== "element") continue;
      if (ch.ln === prName) {
        count++;
      } else if (count === 0) {
        seenOtherElemBefore = true;
      }
    }
    if (count === 0 || (count === 1 && !seenOtherElemBefore)) return;

    const prs: XmlElement[] = [];
    const rest: XmlNode[] = [];
    for (let i = 0; i < chs.length; i++) {
      const ch = chs[i];
      if (ch.kind === "element" && ch.ln === prName) prs.push(ch);
      else rest.push(ch);
    }
    if (prs.length > 1) {
      const apply = canApply("wml", "error");
      if (apply) {
        const merged = prs[0];
        for (let i = 1; i < prs.length; i++) {
          for (const c of prs[i].children) merged.children.push(c);
        }
        parent.children = [merged, ...rest];
      }
      pushDiag(
        "error",
        "wml",
        `ECMA-376 Part 1 (${parent.name}/${prName})`,
        part,
        `Found ${prs.length} duplicate <w:${prName}> elements inside <${parent.name}>.`,
        `Merged duplicate <w:${prName}> elements into a single first-child container.`,
        undefined,
        undefined,
        apply,
      );
    } else if (seenOtherElemBefore) {
      const apply = canApply("wml", "error");
      if (apply) parent.children = [prs[0], ...rest];
      pushDiag(
        "error",
        "wml",
        `ECMA-376 Part 1 (${parent.name}/${prName})`,
        part,
        `<w:${prName}> was not the first child of <${parent.name}> (violates XSD sequence).`,
        `Moved <w:${prName}> to first child position of <${parent.name}>.`,
        undefined,
        undefined,
        apply,
      );
    }
  };

  // --------------------------------------------------------------------------
  // 0. Pass A: Global Binary Media Forensics & Salvage (all word/media/*)
  // --------------------------------------------------------------------------
  const mediaInfo = new Map<string, MediaInspection>();
  const corruptMediaPaths = new Set<string>();

  for (const [partName, bytes] of entries.entries()) {
    if (!/^word\/media\//i.test(partName)) continue;
    const insp = inspectAndRepairMedia(bytes);
    if (insp.repairedBytes) {
      const apply = !criticalOnly && canApply("media", "error");
      if (apply) {
        entries.set(partName, insp.repairedBytes);
      }
      pushDiag(
        "error",
        "media",
        "Binary Image Forensics",
        partName,
        insp.repairNote!,
        `Repaired binary image payload (${bytes.length} -> ${insp.repairedBytes.length} bytes).`,
        undefined,
        undefined,
        apply,
      );
    }
    if (!insp.valid) {
      const apply = canApply("media", "critical");
      if (apply) corruptMediaPaths.add(partName);
      pushDiag(
        "critical",
        "media",
        "Binary Image Forensics",
        partName,
        `Embedded media '${partName}' is corrupted or unreadable: ${insp.errorReason}`,
        "Marked media unreadable; referencing drawings will be safely replaced to prevent Word/PDF crashes.",
        undefined,
        undefined,
        apply,
      );
    } else {
      // Check for extension vs actual magic-byte mismatch (e.g. JPEG saved as .png!)
      if (!criticalOnly && insp.format !== "unknown" && !extMatchesFormat(partName, insp.format)) {
        const pn = "/" + partName;
        if (opc.contentTypes.overrides.get(pn) !== insp.mime) {
          const apply = canApply("media", "warning");
          if (apply) {
            opc.contentTypes.overrides.set(pn, insp.mime);
            opc.dirtyParts.add("[Content_Types].xml");
          }
          pushDiag(
            "warning",
            "media",
            "ECMA-376 Part 2 §10.1.2 / Media MIME",
            partName,
            `File extension of '${partName}' disagrees with actual binary signature (${insp.format.toUpperCase()} / ${insp.mime}).`,
            `Added explicit [Content_Types].xml <Override PartName="${pn}" ContentType="${insp.mime}"/> and used sniffed MIME for rendering & PDF.`,
            undefined,
            undefined,
            apply,
          );
        }
      }
      if (!insp.browserRenderable) {
        pushDiag(
          "info",
          "media",
          "OOXML Legacy Vector Media",
          partName,
          `Media '${partName}' is legacy ${insp.format.toUpperCase()} format (${insp.width}×${insp.height}); preserved losslessly in fixed .docx.`,
          "Rendered informative vector placeholder box in HTML/PDF where no raster fallback is present.",
          undefined,
          undefined,
          false,
          { selectable: false },
        );
      }
    }
    mediaInfo.set(partName, insp);
  }

  // --------------------------------------------------------------------------
  // 1. Repair word/styles.xml (inheritance cycles, dangling refs, XSD order)
  // --------------------------------------------------------------------------
  const validStyleIds = new Map<string, string>(); // lower -> actual styleId
  const validStyleIdSet = new Set<string>();
  const styleHeadingLevel = new Map<string, number>();
  const stylesDoc = opc.xmlDocs.get("word/styles.xml");

  if (stylesDoc) {
    const styles = childElements(stylesDoc, "style");
    const styleById = new Map<string, XmlElement>();
    for (const st of styles) {
      const sid = getAttr(st, "w:styleId");
      if (sid) {
        validStyleIds.set(sid.toLowerCase(), sid);
        validStyleIdSet.add(sid);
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

    for (const st of styles) {
      const sid = getAttr(st, "w:styleId") ?? "<unnamed>";
      const basedOn = firstChild(st, "basedOn");
      if (!criticalOnly && basedOn) {
        const target = getAttr(basedOn, "w:val") ?? "";
        if (!styleById.has(target)) {
          const ci = validStyleIds.get(target.toLowerCase());
          if (ci) {
            const apply = canApply("wml", "warning");
            if (apply) basedOn.attrs.set("w:val", ci);
            pushDiag("warning", "wml", "ECMA-376 §17.7.4.3", "word/styles.xml", `Style '${sid}' basedOn '${target}' had case mismatch.`, `Updated basedOn to '${ci}'.`, undefined, undefined, apply);
          } else {
            const apply = canApply("wml", "error");
            if (apply) st.children = st.children.filter((c) => c !== basedOn);
            pushDiag("error", "wml", "ECMA-376 §17.7.4.3", "word/styles.xml", `Style '${sid}' references nonexistent basedOn style '${target}'.`, `Removed dangling <w:basedOn w:val="${target}"/>.`, undefined, undefined, apply);
          }
        }
      }

      const visited = new Set<string>([sid]);
      let cur: XmlElement | undefined = st;
      while (cur) {
        const bo = firstChild(cur, "basedOn");
        const nextId = bo ? getAttr(bo, "w:val") : undefined;
        if (!nextId) break;
        if (visited.has(nextId)) {
          const apply = canApply("wml", "critical");
          if (apply) cur.children = cur.children.filter((c) => c !== bo);
          pushDiag(
            "critical",
            "wml",
            "ECMA-376 §17.7.4.3",
            "word/styles.xml",
            `Circular style inheritance detected: '${Array.from(visited).join(" -> ")} -> ${nextId}'.`,
            `Broke cycle by removing <w:basedOn w:val="${nextId}"/> from style '${getAttr(cur, "w:styleId")}'.`,
            undefined,
            undefined,
            apply,
          );
          break;
        }
        visited.add(nextId);
        cur = styleById.get(nextId);
      }

      if (!criticalOnly) {
        for (const refTag of ["next", "link"]) {
          const refEl = firstChild(st, refTag);
          if (refEl) {
            const val = getAttr(refEl, "w:val") ?? "";
            if (val && !styleById.has(val)) {
              const apply = canApply("wml", "warning");
              if (apply) st.children = st.children.filter((c) => c !== refEl);
              pushDiag("warning", "wml", "ECMA-376 §17.7.4", "word/styles.xml", `Style '${sid}' <w:${refTag}> references nonexistent style '${val}'.`, `Removed dangling <w:${refTag} w:val="${val}"/>.`, undefined, undefined, apply);
            }
          }
        }
      }

      const pPr = firstChild(st, "pPr");
      if (pPr) enforceOrder(pPr, RANK_PPR, "word/styles.xml", "ECMA-376 CT_PPr");
      const rPr = firstChild(st, "rPr");
      if (rPr) enforceOrder(rPr, RANK_RPR, "word/styles.xml", "ECMA-376 CT_RPr");
      const tblPr = firstChild(st, "tblPr");
      if (tblPr) enforceOrder(tblPr, RANK_TBLPR, "word/styles.xml", "ECMA-376 CT_TblPr");
      const tcPr = firstChild(st, "tcPr");
      if (tcPr) enforceOrder(tcPr, RANK_TCPR, "word/styles.xml", "ECMA-376 CT_TcPr");
    }
  }

  // --------------------------------------------------------------------------
  // 2. Repair word/numbering.xml (CT_Numbering: numPicBullet*, abstractNum*, num*, numIdMacAtCleanup?)
  // --------------------------------------------------------------------------
  const validNumIds = new Set<string>();
  const numDoc = opc.xmlDocs.get("word/numbering.xml");
  if (numDoc) {
    const numPicBullets: XmlElement[] = [];
    const abstractNums: XmlElement[] = [];
    const nums: XmlElement[] = [];
    const trailingOthers: XmlElement[] = [];
    let seenNumBeforeAbstract = false;
    let seenTrailingBeforeCore = false;
    let numMutated = false;

    for (const ch of numDoc.children) {
      if (ch.kind === "element") {
        const ln = ch.ln;
        if (ln === "numPicBullet") {
          if (abstractNums.length > 0 || nums.length > 0) numMutated = true;
          numPicBullets.push(ch);
        } else if (ln === "abstractNum") {
          if (nums.length > 0) seenNumBeforeAbstract = true;
          if (trailingOthers.length > 0) seenTrailingBeforeCore = true;
          abstractNums.push(ch);
        } else if (ln === "num") {
          if (trailingOthers.length > 0) seenTrailingBeforeCore = true;
          nums.push(ch);
        } else {
          // Includes <w:numIdMacAtCleanup> which MUST appear LAST per ECMA-376 CT_Numbering!
          trailingOthers.push(ch);
        }
      }
    }

    if (seenNumBeforeAbstract) {
      const apply = canApply("wml", "critical");
      if (apply) numMutated = true;
      pushDiag(
        "critical",
        "wml",
        "ECMA-376 §17.9.17 (CT_Numbering)",
        "word/numbering.xml",
        "<w:abstractNum> element appeared after <w:num> (Word requires all abstractNum definitions before num definitions).",
        "Reordered numbering.xml so all <w:abstractNum> elements precede all <w:num> elements.",
        undefined,
        undefined,
        apply,
      );
    }
    if (seenTrailingBeforeCore) {
      const apply = canApply("wml", "critical");
      if (apply) numMutated = true;
      pushDiag(
        "critical",
        "wml",
        "ECMA-376 §17.9.17 (CT_Numbering)",
        "word/numbering.xml",
        "Trailing numbering element (e.g. <w:numIdMacAtCleanup>) appeared before <w:abstractNum>/<w:num>.",
        "Moved trailing numbering element(s) to the end of <w:numbering> per CT_Numbering XSD.",
        undefined,
        undefined,
        apply,
      );
    }

    const validAbstractIds = new Set<string>();
    const dedupAbstract: XmlElement[] = [];
    for (const an of abstractNums) {
      const aid = getAttr(an, "w:abstractNumId");
      if (!aid || validAbstractIds.has(aid)) {
        const apply = canApply("wml", "error");
        pushDiag("error", "wml", "ECMA-376 §17.9.1", "word/numbering.xml", `Duplicate or missing abstractNumId '${aid ?? ""}'.`, "Dropped duplicate/invalid abstractNum entry.", undefined, undefined, apply);
        if (apply) {
          numMutated = true;
          continue;
        }
      }
      if (aid) validAbstractIds.add(aid);
      for (const lvl of childElements(an, "lvl")) {
        const rawIlvl = getAttr(lvl, "w:ilvl");
        const ilvl = parseInt(rawIlvl ?? "0", 10);
        if (Number.isNaN(ilvl) || ilvl < 0 || ilvl > 8) {
          const apply = canApply("wml", "error");
          if (apply) {
            numMutated = true;
            lvl.attrs.set("w:ilvl", String(Math.max(0, Math.min(8, Number.isNaN(ilvl) ? 0 : ilvl))));
          }
          pushDiag("error", "wml", "ECMA-376 §17.9.6", "word/numbering.xml", `Invalid numbering level ilvl='${rawIlvl ?? ""}' in abstractNum ${aid ?? ""}.`, "Clamped ilvl to valid range 0..8.", undefined, undefined, apply);
        }
        const pPr = firstChild(lvl, "pPr");
        if (pPr && enforceOrder(pPr, RANK_PPR, "word/numbering.xml", "ECMA-376 CT_PPr")) numMutated = true;
        const rPr = firstChild(lvl, "rPr");
        if (rPr && enforceOrder(rPr, RANK_RPR, "word/numbering.xml", "ECMA-376 CT_RPr")) numMutated = true;
      }
      dedupAbstract.push(an);
    }

    const dedupNums: XmlElement[] = [];
    for (const nm of nums) {
      const nid = getAttr(nm, "w:numId");
      if (!nid || validNumIds.has(nid)) {
        const apply = canApply("wml", "error");
        pushDiag("error", "wml", "ECMA-376 §17.9.15", "word/numbering.xml", `Duplicate or missing numId '${nid ?? ""}'.`, "Dropped duplicate/invalid <w:num>.", undefined, undefined, apply);
        if (apply) {
          numMutated = true;
          continue;
        }
      }
      let refEl = firstChild(nm, "abstractNumId");
      const targetAid = refEl ? getAttr(refEl, "w:val") : undefined;
      if (!targetAid || !validAbstractIds.has(targetAid)) {
        const apply = canApply("wml", "critical");
        const synthAid = targetAid && /^\d+$/.test(targetAid) ? targetAid : String(dedupAbstract.length + 100);
        if (apply) {
          numMutated = true;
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
        }
        pushDiag(
          "critical",
          "wml",
          "ECMA-376 §17.9.15",
          "word/numbering.xml",
          `<w:num w:numId="${nid ?? ""}"> referenced missing abstractNumId='${targetAid ?? "<none>"}'.`,
          `Synthesized valid <w:abstractNum w:abstractNumId="${synthAid}"> and linked numId ${nid ?? ""} to it.`,
          undefined,
          undefined,
          apply,
        );
      }
      if (nid) validNumIds.add(nid);
      dedupNums.push(nm);
    }

    if (numMutated) {
      numDoc.children = [...numPicBullets, ...dedupAbstract, ...dedupNums, ...trailingOthers];
      markDirty("word/numbering.xml");
    }
  }

  // --------------------------------------------------------------------------
  // 3. Repair docProps/core.xml timestamps & capture core metadata for fields
  // --------------------------------------------------------------------------
  const coreMeta = { title: "", author: "", subject: "" };
  const coreDoc = opc.xmlDocs.get("docProps/core.xml");
  if (coreDoc) {
    coreMeta.title = getTextContent(firstChild(coreDoc, "title") ?? makeElement("x")).trim();
    coreMeta.author = getTextContent(firstChild(coreDoc, "creator") ?? makeElement("x")).trim();
    coreMeta.subject = getTextContent(firstChild(coreDoc, "subject") ?? makeElement("x")).trim();

    if (!criticalOnly) {
      for (const tag of ["created", "modified"]) {
        const el = firstChild(coreDoc, tag);
        if (el) {
          const val = getTextContent(el).trim();
          const isoRe = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?(Z|[+-]\d{2}:\d{2})$/;
          if (val && !isoRe.test(val)) {
            const apply = canApply("wml", "warning");
            const parsed = new Date(val);
            const fixed = Number.isNaN(parsed.getTime())
              ? new Date().toISOString().replace(/\.\d{3}Z$/, "Z")
              : parsed.toISOString().replace(/\.\d{3}Z$/, "Z");
            if (apply) el.children = [makeText(fixed)];
            pushDiag("warning", "wml", "ECMA-376 Part 2 §11.1 (W3CDTF)", "docProps/core.xml", `Malformed <dcterms:${tag}> timestamp '${val}'.`, `Normalized timestamp to valid W3CDTF '${fixed}'.`, undefined, undefined, apply);
          }
          if (el.attrs.get("xsi:type") !== "dcterms:W3CDTF") {
            const apply = canApply("wml", "warning");
            if (apply) {
              el.attrs.set("xsi:type", "dcterms:W3CDTF");
              if (!coreDoc.attrs.has("xmlns:xsi")) {
                coreDoc.attrs.set("xmlns:xsi", KNOWN_NAMESPACES.xsi);
              }
            }
            pushDiag("warning", "wml", "ECMA-376 Part 2 §11.1", "docProps/core.xml", `<dcterms:${tag}> missing xsi:type="dcterms:W3CDTF".`, `Added xsi:type="dcterms:W3CDTF".`, undefined, undefined, apply);
          }
        }
      }
    }
  }

  // --------------------------------------------------------------------------
  // 4. Repair footnotes.xml, endnotes.xml, comments.xml, settings.xml
  // --------------------------------------------------------------------------
  const validFootnoteIds = new Set<string>();
  const validEndnoteIds = new Set<string>();
  const validCommentIds = new Set<string>();

  const repairNotePart = (partPath: string, itemTag: string, idSet: Set<string>, needsSeparators: boolean) => {
    const doc = opc.xmlDocs.get(partPath);
    if (!doc) return;
    const seenIds = new Set<string>();
    const keptItems: XmlNode[] = [];
    let mutated = false;
    for (const ch of doc.children) {
      if (ch.kind === "element" && localName(ch.name) === itemTag) {
        const id = getAttr(ch, "w:id");
        if (id !== undefined && seenIds.has(id)) {
          if (!criticalOnly) {
            const apply = canApply("wml", "error");
            pushDiag("error", "wml", "ECMA-376 §17.11", partPath, `Duplicate <w:${itemTag} w:id="${id}"> entry.`, `Removed duplicate ${itemTag} id="${id}".`, undefined, undefined, apply);
            if (apply) {
              mutated = true;
              continue;
            }
          } else {
            pushDiag("error", "wml", "ECMA-376 §17.11", partPath, `Duplicate <w:${itemTag} w:id="${id}"> entry.`, "Audit only in Critical-Only mode.", undefined, undefined, false);
          }
        }
        if (id !== undefined) {
          seenIds.add(id);
          idSet.add(id);
        }
        const blocks = ch.children.filter((c) => c.kind === "element");
        if (!criticalOnly && (blocks.length === 0 || localName((blocks[blocks.length - 1] as XmlElement).name) !== "p")) {
          const apply = canApply("wml", "error");
          if (apply) {
            ch.children.push(makeElement("w:p"));
            mutated = true;
          }
          pushDiag("error", "wml", "ECMA-376 §17.11", partPath, `<w:${itemTag} w:id="${id ?? "?"}"> did not end with a <w:p>.`, "Appended empty trailing <w:p/>.", undefined, undefined, apply);
        }
        keptItems.push(ch);
      } else {
        keptItems.push(ch);
      }
    }
    if (mutated) doc.children = keptItems;

    if (!criticalOnly && needsSeparators) {
      if (!idSet.has("-1")) {
        const apply = canApply("wml", "warning");
        if (apply) {
          doc.children.unshift(
            makeElement(`w:${itemTag}`, { "w:type": "separator", "w:id": "-1" }, [
              makeElement("w:p", {}, [makeElement("w:r", {}, [makeElement("w:separator")])]),
            ]),
          );
          idSet.add("-1");
        }
        pushDiag("warning", "wml", "ECMA-376 §17.11.10", partPath, `Missing required separator ${itemTag} (id="-1").`, `Inserted standard separator ${itemTag}.`, undefined, undefined, apply);
      }
      if (!idSet.has("0")) {
        const apply = canApply("wml", "warning");
        if (apply) {
          doc.children.splice(
            1,
            0,
            makeElement(`w:${itemTag}`, { "w:type": "continuationSeparator", "w:id": "0" }, [
              makeElement("w:p", {}, [makeElement("w:r", {}, [makeElement("w:continuationSeparator")])]),
            ]),
          );
          idSet.add("0");
        }
        pushDiag("warning", "wml", "ECMA-376 §17.11.10", partPath, `Missing required continuationSeparator ${itemTag} (id="0").`, `Inserted standard continuationSeparator ${itemTag}.`, undefined, undefined, apply);
      }
    }
  };

  repairNotePart("word/footnotes.xml", "footnote", validFootnoteIds, true);
  repairNotePart("word/endnotes.xml", "endnote", validEndnoteIds, true);
  repairNotePart("word/comments.xml", "comment", validCommentIds, false);

  const settingsDoc = opc.xmlDocs.get("word/settings.xml");
  if (!criticalOnly && settingsDoc) {
    const settingsRels = opc.rels.get(relsPathForPart("word/settings.xml")) ?? [];
    const settingsRelIds = new Set(settingsRels.map((r) => r.id));
    settingsDoc.children = settingsDoc.children.filter((ch) => {
      if (ch.kind === "element" && localName(ch.name) === "attachedTemplate") {
        const rid = getAttr(ch, "r:id");
        if (rid && !settingsRelIds.has(rid)) {
          const apply = canApply("wml", "error");
          pushDiag(
            "error",
            "wml",
            "ECMA-376 §17.15.1.6 (w:attachedTemplate)",
            "word/settings.xml",
            `<w:attachedTemplate r:id="${rid}"/> references a missing relationship in settings.xml.rels.`,
            "Removed dangling attachedTemplate reference.",
            undefined,
            undefined,
            apply,
          );
          return !apply;
        }
      }
      return true;
    });
  }

  // --------------------------------------------------------------------------
  // 5. Collect all Story Parts & determine printable page bounds (for oversized figure clamping)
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

  // Compute max printable content box in EMUs from main document sectPr (default US Letter 6.5 x 9 in)
  let maxContentCxEmu = 5943600; // 6.5 in
  let maxContentCyEmu = 8229600; // 9.0 in
  const mainDocPre = opc.xmlDocs.get(opc.mainDocumentPath);
  if (mainDocPre) {
    const sp = findAll(mainDocPre, "sectPr").pop();
    if (sp) {
      const pgSz = firstChild(sp, "pgSz");
      const pgMar = firstChild(sp, "pgMar");
      const pw = parseInt(pgSz ? (getAttr(pgSz, "w:w") ?? "12240") : "12240", 10) || 12240;
      const ph = parseInt(pgSz ? (getAttr(pgSz, "w:h") ?? "15840") : "15840", 10) || 15840;
      const ml = parseInt(pgMar ? (getAttr(pgMar, "w:left") ?? "1440") : "1440", 10) || 1440;
      const mr = parseInt(pgMar ? (getAttr(pgMar, "w:right") ?? "1440") : "1440", 10) || 1440;
      const mt = parseInt(pgMar ? (getAttr(pgMar, "w:top") ?? "1440") : "1440", 10) || 1440;
      const mb = parseInt(pgMar ? (getAttr(pgMar, "w:bottom") ?? "1440") : "1440", 10) || 1440;
      // 1 twip = 635 EMU
      const cw = Math.max(2880, pw - ml - mr) * 635;
      const ch = Math.max(2880, ph - mt - mb) * 635;
      maxContentCxEmu = cw;
      maxContentCyEmu = ch;
    }
  }

  const getRelsForPart = (partPath: string): Relationship[] => {
    const rp = relsPathForPart(partPath);
    let list = opc.rels.get(rp);
    if (!list) {
      list = [];
      opc.rels.set(rp, list);
    }
    return list;
  };

  // Global cross-story registries built during Pass B, consumed in Pass C
  const bookmarks: BookmarkInfo[] = [];
  const hyperlinks: HyperlinkAudit[] = [];
  const crossRefs: CrossRefAudit[] = [];
  const headingAnchors = new Map<XmlElement, string>();

  const globalBmByName = new Map<string, BookmarkInfo>();
  const globalBmByNorm = new Map<string, BookmarkInfo>();
  const globalHeadings: HeadingEntry[] = [];
  const globalHeadingsByNorm = new Map<string, HeadingEntry>();
  const globalCaptions: CaptionEntry[] = [];
  const globalRenamedBmNames = new Map<string, string>();
  const globalUsedBmIds = new Set<string>();
  const globalParagraphOrder = new Map<XmlElement, number>();
  let nextGlobalBmId = 0;
  const allocGlobalBmId = (): string => {
    while (globalUsedBmIds.has(String(nextGlobalBmId))) nextGlobalBmId++;
    const s = String(nextGlobalBmId++);
    globalUsedBmIds.add(s);
    return s;
  };

  // Track SEQ counters across main document (Figure, Table, Equation, etc.)
  const seqCounters = new Map<string, number>();

  // --------------------------------------------------------------------------
  // 6. Pass B: Structural, Table, DrawingML, Style/Num, Bookmark & Caption Repair
  // --------------------------------------------------------------------------
  const repairContainerBlocks = (container: XmlElement, part: string, isMainBody: boolean) => {
    if (isMainBody) {
      const sectPrIndices: number[] = [];
      container.children.forEach((ch, idx) => {
        if (ch.kind === "element" && localName(ch.name) === "sectPr") {
          sectPrIndices.push(idx);
        }
      });
      if (sectPrIndices.length > 0) {
        if (sectPrIndices.length > 1) {
          for (let k = sectPrIndices.length - 2; k >= 0; k--) {
            const idx = sectPrIndices[k];
            const apply = canApply("wml", "critical");
            if (apply) {
              const straySect = container.children[idx] as XmlElement;
              container.children.splice(idx, 1);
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
            }
            pushDiag(
              "critical",
              "wml",
              "ECMA-376 §17.6.17 (w:sectPr)",
              part,
              "Found mid-body direct child <w:sectPr> (only one direct-child <w:sectPr> is allowed, and it must be the last element of <w:body>).",
              "Moved mid-body section break into preceding paragraph's <w:pPr>.",
              undefined,
              undefined,
              apply,
            );
          }
        }
        const finalSectIdx = container.children.findIndex((c) => c.kind === "element" && localName(c.name) === "sectPr");
        const lastElemIdx = (() => {
          for (let i = container.children.length - 1; i >= 0; i--) {
            if (container.children[i].kind === "element") return i;
          }
          return -1;
        })();
        if (finalSectIdx >= 0 && finalSectIdx < lastElemIdx) {
          const apply = canApply("wml", "critical");
          if (apply) {
            const [sect] = container.children.splice(finalSectIdx, 1);
            container.children.push(sect);
          }
          pushDiag(
            "critical",
            "wml",
            "ECMA-376 §17.6.17 (w:sectPr)",
            part,
            "Body-level <w:sectPr> appeared before trailing content elements.",
            "Moved <w:sectPr> to the final child position of <w:body>.",
            undefined,
            undefined,
            apply,
          );
        }
      }
      const hasBlock = container.children.some((c) => c.kind === "element" && (localName(c.name) === "p" || localName(c.name) === "tbl"));
      if (!hasBlock) {
        const apply = canApply("wml", "warning");
        if (apply) container.children.unshift(makeElement("w:p"));
        pushDiag("warning", "wml", "ECMA-376 §17.2.2", part, "<w:body> contained no paragraphs or tables.", "Inserted empty <w:p/>.", undefined, undefined, apply);
      }
    }

    const repairTable = (tbl: XmlElement) => {
      normalizePrPosition(tbl, "tblPr", part);
      const tblPr = firstChild(tbl, "tblPr");
      if (!criticalOnly && tblPr) {
        enforceOrder(tblPr, RANK_TBLPR, part, "ECMA-376 CT_TblPr");
        repairBordersEl(firstChild(tblPr, "tblBorders"), part);
        repairShdEl(firstChild(tblPr, "shd"), part);
        const tblW = firstChild(tblPr, "tblW");
        if (tblW) {
          const wVal = parseInt(getAttr(tblW, "w:w") ?? "0", 10);
          const wType = getAttr(tblW, "w:type");
          if (Number.isNaN(wVal) || wVal < 0 || (wType === "pct" && wVal > 5000)) {
            const apply = canApply("wml", "error");
            if (apply) {
              tblW.attrs.set("w:w", wType === "pct" ? "5000" : "0");
              tblW.attrs.set("w:type", wType === "pct" ? "pct" : "auto");
            }
            pushDiag("error", "wml", "ECMA-376 §17.4.64", part, `Invalid <w:tblW w:w="${wVal}" w:type="${wType ?? ""}"/>.`, "Normalized table width.", undefined, undefined, apply);
          } else if (!wType && !filter.enabledIds) {
            tblW.attrs.set("w:type", wVal === 0 ? "auto" : "dxa");
          }
        }
      }

      const rows = childElements(tbl, "tr");
      if (rows.length === 0) {
        const apply = canApply("wml", "critical");
        if (apply) {
          const emptyTr = makeElement("w:tr", {}, [makeElement("w:tc", {}, [makeElement("w:p")])]);
          tbl.children.push(emptyTr);
          rows.push(emptyTr);
        }
        pushDiag("critical", "wml", "ECMA-376 §17.4.38 (CT_Tbl)", part, "Table <w:tbl> contained zero <w:tr> rows (fatal Word corruption).", "Inserted valid empty <w:tr><w:tc><w:p/></w:tc></w:tr>.", undefined, undefined, apply);
      }
      let maxCols = 0;
      rows.forEach((tr, rowIdx) => {
        // Normalize legacy <w:hMerge> horizontal merge sequences into canonical <w:gridSpan> (Full Repair only)
        const rawCells = childElements(tr, "tc");
        if (!criticalOnly && rawCells.length > 0 && rawCells.some((tc) => firstChild(firstChild(tc, "tcPr") ?? makeElement("x"), "hMerge"))) {
          const apply = canApply("wml", "warning");
          let convertedCount = 0;
          if (apply) {
            const mergedCells: XmlElement[] = [];
            for (const tc of rawCells) {
              const tcPr = firstChild(tc, "tcPr");
              const hm = tcPr ? firstChild(tcPr, "hMerge") : undefined;
              if (hm) {
                const hmVal = (getAttr(hm, "w:val") ?? "continue").toLowerCase();
                tcPr!.children = tcPr!.children.filter((c) => c !== hm);
                if (hmVal !== "restart" && mergedCells.length > 0) {
                  const prevTc = mergedCells[mergedCells.length - 1];
                  let prevPr = firstChild(prevTc, "tcPr");
                  if (!prevPr) {
                    prevPr = makeElement("w:tcPr");
                    prevTc.children.unshift(prevPr);
                  }
                  let gs = firstChild(prevPr, "gridSpan");
                  const prevSpan = gs ? parseInt(getAttr(gs, "w:val") ?? "1", 10) || 1 : 1;
                  if (!gs) {
                    gs = makeElement("w:gridSpan", { "w:val": String(prevSpan + 1) });
                    prevPr.children.push(gs);
                  } else {
                    gs.attrs.set("w:val", String(prevSpan + 1));
                  }
                  convertedCount++;
                  continue;
                }
              }
              mergedCells.push(tc);
            }
            if (convertedCount > 0) {
              const nonTc = tr.children.filter((c) => !(c.kind === "element" && localName(c.name) === "tc"));
              tr.children = [...nonTc, ...mergedCells];
            }
          } else {
            // Count how many continuation hMerge cells exist without mutating
            let seenAny = false;
            for (const tc of rawCells) {
              const tcPr = firstChild(tc, "tcPr");
              const hm = tcPr ? firstChild(tcPr, "hMerge") : undefined;
              if (hm) {
                const hmVal = (getAttr(hm, "w:val") ?? "continue").toLowerCase();
                if (hmVal !== "restart" && seenAny) {
                  convertedCount++;
                  continue;
                }
              }
              seenAny = true;
            }
          }
          if (convertedCount > 0) {
            pushDiag(
              "warning",
              "wml",
              "ECMA-376 §17.4.22 (w:hMerge)",
              part,
              `Row ${rowIdx + 1} used deprecated <w:hMerge> horizontal merges (${convertedCount} continuation cell(s)).`,
              "Converted legacy <w:hMerge> sequence to canonical <w:gridSpan>.",
              undefined,
              undefined,
              apply,
            );
          }
        }

        const cells = childElements(tr, "tc");
        if (cells.length === 0) {
          const apply = canApply("wml", "critical");
          if (apply) {
            const emptyTc = makeElement("w:tc", {}, [makeElement("w:p")]);
            tr.children.push(emptyTc);
            cells.push(emptyTc);
          }
          pushDiag("critical", "wml", "ECMA-376 §17.4.79", part, `Table row ${rowIdx + 1} contained zero <w:tc> cells (invalid OOXML).`, "Inserted valid empty <w:tc><w:p/></w:tc>.", undefined, undefined, apply);
        }

        const trPr = firstChild(tr, "trPr");
        const gridBefore = Math.max(0, parseInt(getAttr(firstChild(trPr ?? makeElement("x"), "gridBefore") ?? makeElement("x"), "w:val") ?? "0", 10) || 0);
        const gridAfter = Math.max(0, parseInt(getAttr(firstChild(trPr ?? makeElement("x"), "gridAfter") ?? makeElement("x"), "w:val") ?? "0", 10) || 0);
        let rowCols = gridBefore + gridAfter;

        for (const tc of cells) {
          normalizePrPosition(tc, "tcPr", part);
          const tcPr = firstChild(tc, "tcPr");
          let span = 1;
          if (!criticalOnly && tcPr) {
            enforceOrder(tcPr, RANK_TCPR, part, "ECMA-376 CT_TcPr");
            repairBordersEl(firstChild(tcPr, "tcBorders"), part);
            repairShdEl(firstChild(tcPr, "shd"), part);
            const vAlignEl = firstChild(tcPr, "vAlign");
            if (vAlignEl && getAttr(vAlignEl, "w:val")?.toLowerCase() === "middle") {
              const apply = canApply("wml", "error");
              if (apply) vAlignEl.attrs.set("w:val", "center");
              pushDiag("error", "wml", "ECMA-376 §17.4.83 (ST_VerticalJc)", part, '<w:vAlign w:val="middle"/> is invalid in OOXML (use "center").', 'Normalized vAlign to "center".', undefined, undefined, apply);
            }
            const gs = firstChild(tcPr, "gridSpan");
            if (gs) {
              const sv = parseInt(getAttr(gs, "w:val") ?? "1", 10);
              if (Number.isNaN(sv) || sv < 1 || sv > 63) {
                const apply = canApply("wml", "error");
                const fixed = Math.max(1, Math.min(63, Number.isNaN(sv) ? 1 : sv));
                if (apply) gs.attrs.set("w:val", String(fixed));
                span = fixed;
                pushDiag("error", "wml", "ECMA-376 §17.4.17", part, `Invalid cell <w:gridSpan w:val="${sv}"/>.`, `Clamped gridSpan to ${fixed}.`, undefined, undefined, apply);
              } else {
                span = sv;
              }
            }
            const vm = firstChild(tcPr, "vMerge");
            if (vm && rowIdx === 0) {
              const vVal = getAttr(vm, "w:val");
              if (!vVal || vVal === "continue") {
                const apply = canApply("wml", "warning");
                if (apply) vm.attrs.set("w:val", "restart");
                pushDiag("warning", "wml", "ECMA-376 §17.4.84", part, "First row of table had a <w:vMerge/> continuation cell without a preceding restart.", 'Upgraded first-row <w:vMerge> to w:val="restart".', undefined, undefined, apply);
              }
            }
            const tcW = firstChild(tcPr, "tcW");
            if (tcW) {
              const wv = parseInt(getAttr(tcW, "w:w") ?? "0", 10);
              const wt = getAttr(tcW, "w:type");
              if (Number.isNaN(wv) || wv < 0 || (wt === "pct" && wv > 5000)) {
                const apply = canApply("wml", "error");
                if (apply) {
                  tcW.attrs.set("w:w", wt === "pct" ? "5000" : "2400");
                  tcW.attrs.set("w:type", wt === "pct" ? "pct" : "dxa");
                }
                pushDiag("error", "wml", "ECMA-376 §17.4.72", part, `Invalid <w:tcW w:w="${wv}" w:type="${wt ?? ""}"/> cell width.`, "Normalized cell width.", undefined, undefined, apply);
              }
            }
          }
          rowCols += span;

          for (const nested of childElements(tc, "tbl")) {
            repairTable(nested);
          }

          const tcElems = tc.children.filter((c): c is XmlElement => c.kind === "element");
          const lastElem = tcElems[tcElems.length - 1];
          if (!lastElem || localName(lastElem.name) !== "p") {
            const apply = canApply("wml", "critical");
            if (apply) tc.children.push(makeElement("w:p"));
            pushDiag(
              "critical",
              "wml",
              "ECMA-376 §17.4.66 (CT_Tc)",
              part,
              `Table cell in row ${rowIdx + 1} did not end with a <w:p> element (causes fatal Word "unreadable content" error).`,
              "Appended mandatory trailing <w:p/> inside <w:tc>.",
              `<w:tc>...${lastElem ? `<${lastElem.name}/>` : "(empty)"}</w:tc>`,
              `<w:tc>...<w:p/></w:tc>`,
              apply,
            );
          }
        }
        if (rowCols > maxCols) maxCols = rowCols;
      });

      let grid = firstChild(tbl, "tblGrid");
      if (!criticalOnly && !grid && maxCols > 0) {
        const apply = canApply("wml", "error");
        if (apply) {
          grid = makeElement("w:tblGrid");
          const colW = Math.max(480, Math.floor(9360 / maxCols));
          for (let c = 0; c < maxCols; c++) {
            grid.children.push(makeElement("w:gridCol", { "w:w": String(colW) }));
          }
          const insertAt = tblPr ? tbl.children.indexOf(tblPr) + 1 : 0;
          tbl.children.splice(insertAt, 0, grid);
        }
        pushDiag(
          "error",
          "wml",
          "ECMA-376 §17.4.49 (w:tblGrid)",
          part,
          `Table with ${maxCols} column(s) was missing required <w:tblGrid>.`,
          `Synthesized <w:tblGrid> with ${maxCols} evenly distributed <w:gridCol> definitions.`,
          undefined,
          undefined,
          apply,
        );
      } else if (!criticalOnly && grid) {
        const cols = childElements(grid, "gridCol");
        if (cols.length < maxCols) {
          const apply = canApply("wml", "error");
          const deficit = maxCols - cols.length;
          if (apply) {
            const fallbackW = Math.max(480, Math.floor(9360 / maxCols));
            for (let i = 0; i < deficit; i++) {
              grid.children.push(makeElement("w:gridCol", { "w:w": String(fallbackW) }));
            }
          }
          pushDiag(
            "error",
            "wml",
            "ECMA-376 §17.4.49 (w:tblGrid)",
            part,
            `<w:tblGrid> defined ${cols.length} column(s), but table rows span ${maxCols} column(s).`,
            `Added ${deficit} missing <w:gridCol> element(s) to <w:tblGrid>.`,
            undefined,
            undefined,
            apply,
          );
        }
        for (const gc of childElements(grid, "gridCol")) {
          const gw = parseInt(getAttr(gc, "w:w") ?? "0", 10);
          if (Number.isNaN(gw) || gw <= 0) {
            const apply = canApply("wml", "warning");
            if (apply) gc.attrs.set("w:w", "1800");
            pushDiag("warning", "wml", "ECMA-376 §17.4.16", part, "Invalid or zero <w:gridCol w:w> width.", "Set gridCol width to 1800 dxa.", undefined, undefined, apply);
          }
        }
      }
    };

    for (const tbl of childElements(container, "tbl")) {
      repairTable(tbl);
    }
    for (const sdt of findAll(container, "sdtContent")) {
      for (const tbl of childElements(sdt, "tbl")) {
        repairTable(tbl);
      }
    }
    for (const txbx of findAll(container, "txbxContent")) {
      for (const tbl of childElements(txbx, "tbl")) {
        repairTable(tbl);
      }
      if (!criticalOnly) {
        const elems = txbx.children.filter((c): c is XmlElement => c.kind === "element");
        const lastEl = elems[elems.length - 1];
        if (!lastEl || localName(lastEl.name) !== "p") {
          const apply = canApply("wml", "error");
          if (apply) txbx.children.push(makeElement("w:p"));
          pushDiag(
            "error",
            "wml",
            "ECMA-376 §17.3.1 (w:txbxContent)",
            part,
            "<w:txbxContent> text box container did not end with a <w:p>.",
            "Appended mandatory trailing <w:p/> inside <w:txbxContent>.",
            undefined,
            undefined,
            apply,
          );
        }
      }
    }
  };

  const storyParagraphs = new Map<string, XmlElement[]>();
  const storyHasHyperlinks = new Map<string, boolean>();
  const storyFieldParagraphs = new Map<string, XmlElement[]>();

  let globalParaSeq = 0;

  for (const part of storyParts) {
    const doc = opc.xmlDocs.get(part);
    if (!doc) continue;

    const partRels = getRelsForPart(part);
    const relById = new Map<string, Relationship>();
    for (const r of partRels) relById.set(r.id, r);

    const body = part === opc.mainDocumentPath ? firstChild(doc, "body") : doc;
    if (part === opc.mainDocumentPath && !body) {
      const apply = canApply("wml", "critical");
      const newBody = makeElement("w:body", {}, [makeElement("w:p")]);
      if (apply) doc.children.push(newBody);
      pushDiag("critical", "wml", "ECMA-376 §17.2.3", part, "<w:document> was missing <w:body>.", "Created <w:body> with initial paragraph.", undefined, undefined, apply);
    }
    const targetContainer = part === opc.mainDocumentPath ? (firstChild(doc, "body") ?? doc) : doc;

    repairContainerBlocks(targetContainer, part, part === opc.mainDocumentPath);

    // Single-pass collector for all story elements (replaces 8 separate full-tree DFS walks!)
    const sectPrs: XmlElement[] = [];
    const allParagraphs: XmlElement[] = [];
    const allRuns: XmlElement[] = [];
    const allImageDatas: XmlElement[] = [];
    const allRevs: XmlElement[] = [];
    let hasDrawings = false;
    let hasCommentRanges = false;
    let hasBookmarks = false;
    let hasHyperlinks = false;
    let hasSeqOrFields = false;
    const fieldParagraphs: XmlElement[] = [];

    const collectStoryPass = (node: XmlElement, curPara: XmlElement | null, paraHasField: { v: boolean }) => {
      const chs = node.children;
      for (let i = 0; i < chs.length; i++) {
        const c = chs[i];
        if (c.kind !== "element") continue;
        const ln = c.ln;
        let nextPara = curPara;
        let nextFlag = paraHasField;
        if (ln === "p") {
          allParagraphs.push(c);
          nextPara = c;
          nextFlag = { v: false };
        } else if (ln === "r") {
          allRuns.push(c);
        } else if (ln === "sectPr") {
          sectPrs.push(c);
        } else if (ln === "drawing") {
          hasDrawings = true;
        } else if (ln === "imagedata") {
          allImageDatas.push(c);
        } else if (ln === "ins" || ln === "del") {
          allRevs.push(c);
        } else if (ln === "commentRangeStart" || ln === "commentRangeEnd") {
          hasCommentRanges = true;
        } else if (ln === "bookmarkStart" || ln === "bookmarkEnd") {
          hasBookmarks = true;
        } else if (ln === "hyperlink") {
          hasHyperlinks = true;
        } else if (ln === "fldChar" || ln === "fldSimple") {
          hasSeqOrFields = true;
          if (curPara && !paraHasField.v) {
            paraHasField.v = true;
            fieldParagraphs.push(curPara);
          }
        }
        if (c.children.length > 0) collectStoryPass(c, nextPara, nextFlag);
      }
    };
    collectStoryPass(doc, null, { v: false });
    storyParagraphs.set(part, allParagraphs);
    storyHasHyperlinks.set(part, hasHyperlinks);
    storyFieldParagraphs.set(part, fieldParagraphs);

    // Repair sectPr
    for (const sp of sectPrs) {
      enforceOrder(sp, RANK_SECTPR, part, "ECMA-376 CT_SectPr");
      sp.children = sp.children.filter((ch) => {
        if (ch.kind === "element" && (localName(ch.name) === "headerReference" || localName(ch.name) === "footerReference")) {
          const rid = getAttr(ch, "r:id");
          if (!rid || !relById.has(rid)) {
            const apply = canApply("wml", "critical");
            pushDiag("critical", "wml", "ECMA-376 §17.10.5", part, `<${ch.name} r:id="${rid ?? ""}"/> references a missing header/footer relationship.`, `Removed dangling <${ch.name}> to prevent Word crash.`, undefined, undefined, apply);
            return !apply;
          }
        }
        return true;
      });
      if (!criticalOnly) {
        const pgSz = firstChild(sp, "pgSz");
        if (pgSz) {
          const pw = parseInt(getAttr(pgSz, "w:w") ?? "12240", 10);
          const ph = parseInt(getAttr(pgSz, "w:h") ?? "15840", 10);
          if (Number.isNaN(pw) || pw < 1440) {
            const apply = canApply("wml", "error");
            if (apply) pgSz.attrs.set("w:w", "12240");
            pushDiag("error", "wml", "ECMA-376 §17.6.13", part, "Invalid <w:pgSz> page width.", "Restored default page width (12240 twips / 8.5 in).", undefined, undefined, apply);
          }
          if (Number.isNaN(ph) || ph < 1440) {
            const apply = canApply("wml", "error");
            if (apply) pgSz.attrs.set("w:h", "15840");
            pushDiag("error", "wml", "ECMA-376 §17.6.13", part, "Invalid <w:pgSz> page height.", "Restored default page height (15840 twips / 11 in).", undefined, undefined, apply);
          }
        }
      }
    }

    // Deep DrawingML & Figure Repair (wp:docPr, pic:cNvPr, wp:anchor attrs, wp:extent, a:xfrm, a:srcRect, corrupt/missing blips)
    const usedDocPrIds = new Set<number>();
    const usedPicIds = new Set<number>();
    let nextDocPrId = 1;
    let nextPicId = 1;
    const allocDocPrId = (): number => {
      while (usedDocPrIds.has(nextDocPrId)) nextDocPrId++;
      usedDocPrIds.add(nextDocPrId);
      return nextDocPrId++;
    };
    const allocPicId = (): number => {
      while (usedPicIds.has(nextPicId)) nextPicId++;
      usedPicIds.add(nextPicId);
      return nextPicId++;
    };

    const sanitizeDrawingsInNode = (parent: XmlElement) => {
      let mutated = false;
      const nextChildren: XmlNode[] = [];
      for (const ch of parent.children) {
        if (ch.kind !== "element") {
          nextChildren.push(ch);
          continue;
        }
        // Skip <mc:Fallback> so Choice/Fallback pairs never collide on wp:docPr IDs or get double-edited
        if (ch.ln === "Fallback") {
          nextChildren.push(ch);
          continue;
        }
        if (localName(ch.name) === "drawing") {
          const blips = findAll(ch, "blip");
          let brokenReason: string | null = null;
          let resolvedTargetPath: string | null = null;
          let resolvedMediaBytes: Uint8Array | null = null;

          for (const blip of blips) {
            const embed = getAttr(blip, "r:embed");
            if (embed) {
              const rel = relById.get(embed);
              if (!rel) {
                brokenReason = `missing relationship '${embed}'`;
              } else if (!rel.targetMode) {
                const rawTargetPath = resolveOpcTarget(relsPathForPart(part), rel.target);
                const decodedPath = safeDecodeOpcPath(rawTargetPath);
                const targetPath = entries.has(rawTargetPath) ? rawTargetPath : entries.has(decodedPath) ? decodedPath : rawTargetPath;
                const bytes = entries.get(targetPath);
                if (!bytes) {
                  brokenReason = `missing package file '${targetPath}'`;
                } else if (corruptMediaPaths.has(targetPath)) {
                  brokenReason = `corrupt/unreadable binary image '${targetPath}'`;
                } else {
                  resolvedTargetPath = targetPath;
                  resolvedMediaBytes = bytes;
                }
              }
            }
          }

          if (brokenReason) {
            const apply = canApply("media", "critical");
            pushDiag(
              "critical",
              "media",
              "ECMA-376 §20.1.8.13 (a:blip)",
              part,
              `<w:drawing> references broken figure (${brokenReason}).`,
              "Replaced broken <w:drawing> with descriptive placeholder text to prevent Word/PDF crash.",
              undefined,
              undefined,
              apply,
            );
            if (apply) {
              markDirty(part);
              mutated = true;
              nextChildren.push(makeElement("w:t", { "xml:space": "preserve" }, [makeText(`[Figure unavailable: ${brokenReason}]`)]));
              continue;
            }
            nextChildren.push(ch);
            continue;
          }

          // Repair floating <wp:anchor> missing ONLY genuinely required ECMA-376 CT_Anchor attributes
          // (distT/distB/distL/distR are OPTIONAL in dml-wordprocessingDrawing.xsd — never inject them!)
          for (const anchor of findAll(ch, "anchor")) {
            const requiredAnchorAttrs: Array<[string, string]> = [
              ["simplePos", "0"], ["relativeHeight", "251658240"], ["behindDoc", "0"],
              ["locked", "0"], ["layoutInCell", "1"], ["allowOverlap", "1"],
            ];
            const missingAttrs: string[] = [];
            for (const [k, defVal] of requiredAnchorAttrs) {
              if (!anchor.attrs.has(k)) missingAttrs.push(`${k}="${defVal}"`);
            }
            if (missingAttrs.length > 0) {
              const apply = canApply("media", "critical");
              if (apply) {
                for (const [k, defVal] of requiredAnchorAttrs) {
                  if (!anchor.attrs.has(k)) anchor.attrs.set(k, defVal);
                }
                markDirty(part);
              }
              pushDiag(
                "critical",
                "media",
                "ECMA-376 §20.4.2.3 (wp:anchor)",
                part,
                `Floating figure <wp:anchor> was missing required ECMA-376 attribute(s): ${missingAttrs.join(", ")} (causes Word "unreadable content" error).`,
                "Populated canonical defaults for missing required <wp:anchor> attributes.",
                undefined,
                undefined,
                apply,
              );
            }
            if (!criticalOnly) {
              for (const posOff of findAll(anchor, "posOffset")) {
                const rawOff = parseInt(getTextContent(posOff).trim(), 10);
                if (!Number.isNaN(rawOff) && (rawOff < -914400 || rawOff > maxContentCxEmu * 2)) {
                  const apply = canApply("media", "warning");
                  if (apply) {
                    posOff.children = [makeText("0")];
                    markDirty(part);
                  }
                  pushDiag(
                    "warning",
                    "media",
                    "ECMA-376 §20.4.2.12 (wp:posOffset)",
                    part,
                    `Floating figure <wp:posOffset> was far off-page (${rawOff} EMU).`,
                    "Reset off-page coordinate to 0 EMU so figure is visible.",
                    undefined,
                    undefined,
                    apply,
                  );
                }
              }
            }
          }

          // Deduplicate wp:docPr IDs
          for (const docPr of findAll(ch, "docPr")) {
            const rawId = getAttr(docPr, "id") ?? "";
            const numId = parseInt(rawId, 10);
            if (!/^\d+$/.test(rawId) || numId <= 0 || usedDocPrIds.has(numId)) {
              const apply = canApply("media", "critical");
              const assigned = allocDocPrId();
              if (apply) {
                docPr.attrs.set("id", String(assigned));
                markDirty(part);
              }
              pushDiag(
                "critical",
                "media",
                "ECMA-376 §20.4.2.5 (wp:docPr)",
                part,
                `Duplicate or invalid DrawingML <wp:docPr id="${rawId}"/> (triggers Word "unreadable content" error).`,
                `Reassigned unique positive integer id="${assigned}".`,
                `<wp:docPr id="${rawId}"/>`,
                `<wp:docPr id="${assigned}"/>`,
                apply,
              );
            } else {
              usedDocPrIds.add(numId);
            }
          }

          // Non-critical drawing geometry repairs (Full Repair mode only — never resize/crop user figures in Critical-Only mode!)
          if (!criticalOnly) {
            // Deduplicate pic:cNvPr IDs within the same <w:drawing> (Word/python-docx validly use id="0" per separate drawing)
            const localPicIds = new Set<number>();
            for (const cNvPr of findAll(ch, "cNvPr")) {
              const rawId = getAttr(cNvPr, "id") ?? "";
              const numId = parseInt(rawId, 10);
              if (!/^\d+$/.test(rawId) || numId < 0 || localPicIds.has(numId)) {
                const apply = canApply("media", "warning");
                const assigned = allocPicId();
                localPicIds.add(assigned);
                if (apply) cNvPr.attrs.set("id", String(assigned));
                pushDiag(
                  "warning",
                  "media",
                  "ECMA-376 §20.2.2.3 (pic:cNvPr)",
                  part,
                  `Duplicate or invalid <pic:cNvPr id="${rawId}"/> inside <w:drawing>.`,
                  `Reassigned unique id="${assigned}".`,
                  undefined,
                  undefined,
                  apply,
                );
              } else {
                localPicIds.add(numId);
              }
            }

            // Repair invalid a:srcRect cropping (l+r >= 100000 or t+b >= 100000 hides figure!)
            for (const srcRect of findAll(ch, "srcRect")) {
              const l = parseInt(getAttr(srcRect, "l") ?? "0", 10) || 0;
              const r = parseInt(getAttr(srcRect, "r") ?? "0", 10) || 0;
              const t = parseInt(getAttr(srcRect, "t") ?? "0", 10) || 0;
              const b = parseInt(getAttr(srcRect, "b") ?? "0", 10) || 0;
              if (l < 0 || r < 0 || t < 0 || b < 0 || l + r >= 95000 || t + b >= 95000) {
                const apply = canApply("media", "error");
                if (apply) srcRect.attrs.clear();
                pushDiag(
                  "error",
                  "media",
                  "ECMA-376 §20.1.8.55 (a:srcRect)",
                  part,
                  `Invalid image crop rectangle <a:srcRect l="${l}" r="${r}" t="${t}" b="${b}"/> collapses figure to zero area.`,
                  "Reset invalid crop rectangle to uncropped bounds.",
                  undefined,
                  undefined,
                  apply,
                );
              }
            }

            // Repair zero/negative OR oversized (> page printable area) wp:extent & sync a:xfrm/a:ext
            // Note: 1D line/connector shapes (no <a:blip>) validly have cx=0 or cy=0! Only repair zero extents on raster figures.
            const isPictureDrawing = blips.length > 0;
            for (const ext of findAll(ch, "extent")) {
              let cx = parseInt(getAttr(ext, "cx") ?? "0", 10);
              let cy = parseInt(getAttr(ext, "cy") ?? "0", 10);
              const insp = resolvedTargetPath ? mediaInfo.get(resolvedTargetPath) : undefined;
              const dims = insp && insp.width > 0 && insp.height > 0 ? { width: insp.width, height: insp.height } : resolvedMediaBytes ? inspectImageDimensions(resolvedMediaBytes) : null;
              let extApplied = false;

              if (isPictureDrawing && (Number.isNaN(cx) || cx <= 0 || Number.isNaN(cy) || cy <= 0)) {
                const apply = canApply("media", "error");
                cx = dims ? dims.width * 9525 : 2857500;
                cy = dims ? dims.height * 9525 : 1905000;
                if (cx > maxContentCxEmu) {
                  const sc = maxContentCxEmu / cx;
                  cx = Math.round(cx * sc);
                  cy = Math.round(cy * sc);
                }
                if (apply) {
                  ext.attrs.set("cx", String(cx));
                  ext.attrs.set("cy", String(cy));
                  markDirty(part);
                  extApplied = true;
                }
                pushDiag(
                  "error",
                  "media",
                  "ECMA-376 §20.4.2.7 (wp:extent)",
                  part,
                  `Drawing <wp:extent> had invalid zero/negative dimensions.`,
                  dims
                    ? `Repaired extent from binary image header (${dims.width}×${dims.height}px -> cx=${cx}, cy=${cy} EMU).`
                    : `Repaired extent to safe default (${cx}×${cy} EMU).`,
                  undefined,
                  undefined,
                  apply,
                );
              } else if (cx > maxContentCxEmu * 1.05 || cy > maxContentCyEmu * 1.05) {
                const apply = canApply("media", "warning");
                const origCx = cx;
                const origCy = cy;
                const scale = Math.min(maxContentCxEmu / cx, maxContentCyEmu / cy);
                cx = Math.max(91440, Math.round(cx * scale));
                cy = Math.max(91440, Math.round(cy * scale));
                if (apply) {
                  ext.attrs.set("cx", String(cx));
                  ext.attrs.set("cy", String(cy));
                  markDirty(part);
                  extApplied = true;
                }
                pushDiag(
                  "warning",
                  "media",
                  "ECMA-376 §20.4.2.7 (wp:extent)",
                  part,
                  `Oversized figure <wp:extent cx="${origCx}" cy="${origCy}"/> exceeded printable page area (${maxContentCxEmu}×${maxContentCyEmu} EMU).`,
                  `Scaled figure proportionally to fit page bounds (cx=${cx}, cy=${cy} EMU).`,
                  undefined,
                  undefined,
                  apply,
                );
              }

              // Synchronize inner <a:xfrm><a:ext> if present and broken/mismatched (only when extent was repaired or no custom filter!)
              if (isPictureDrawing && (extApplied || !filter.enabledIds)) {
                for (const xfrm of findAll(ch, "xfrm")) {
                  const aExt = firstChild(xfrm, "ext");
                  if (aExt) {
                    const acx = parseInt(getAttr(aExt, "cx") ?? "0", 10);
                    const acy = parseInt(getAttr(aExt, "cy") ?? "0", 10);
                    if (acx <= 0 || acy <= 0 || acx > maxContentCxEmu * 1.05 || acy > maxContentCyEmu * 1.05) {
                      aExt.attrs.set("cx", String(cx));
                      aExt.attrs.set("cy", String(cy));
                      markDirty(part);
                    }
                  }
                }
              }
            }
          }

          nextChildren.push(ch);
        } else {
          sanitizeDrawingsInNode(ch);
          nextChildren.push(ch);
        }
      }
      if (mutated) parent.children = nextChildren;
    };
    if (hasDrawings) {
      sanitizeDrawingsInNode(doc);
    }

    // Audit legacy VML <v:imagedata r:id="..."/> (Full Repair mode only)
    if (!criticalOnly) {
      for (const vImg of allImageDatas) {
        const rid = getAttr(vImg, "r:id");
        if (rid) {
          const rel = relById.get(rid);
          const targetPath = rel && !rel.targetMode ? resolveOpcTarget(relsPathForPart(part), rel.target) : null;
          if (!rel || (targetPath && (!entries.has(targetPath) || corruptMediaPaths.has(targetPath)))) {
            const apply = canApply("media", "error");
            if (apply) vImg.attrs.delete("r:id");
            pushDiag("error", "media", "ECMA-376 Part 4 (v:imagedata)", part, `Legacy VML <v:imagedata r:id="${rid}"/> references a missing or corrupt image.`, "Stripped broken r:id from VML imagedata.", undefined, undefined, apply);
          }
        }
      }

      // Tracked changes missing or duplicate w:id
      const usedRevIds = new Set<string>();
      let nextRevId = 1000;
      for (const rev of allRevs) {
        const curId = getAttr(rev, "w:id");
        if (!curId || usedRevIds.has(curId)) {
          const apply = canApply("wml", "warning");
          while (usedRevIds.has(String(nextRevId))) nextRevId++;
          const assigned = String(nextRevId++);
          if (apply) rev.attrs.set("w:id", assigned);
          usedRevIds.add(assigned);
          pushDiag(
            "warning",
            "wml",
            "ECMA-376 §17.13.5",
            part,
            curId ? `Duplicate tracked change w:id="${curId}" on <${rev.name}>.` : `Tracked change <${rev.name}> was missing required w:id attribute.`,
            `Assigned unique w:id="${assigned}".`,
            undefined,
            undefined,
            apply,
          );
        } else {
          usedRevIds.add(curId);
        }
      }
    }

    // Repair paragraphs & runs (zero-alloc fast paths on clean paragraphs! Skipped in Critical-Only mode to preserve formatting verbatim.)
    for (let pi = 0; pi < allParagraphs.length; pi++) {
      const p = allParagraphs[pi];
      globalParagraphOrder.set(p, globalParaSeq++);
      if (criticalOnly) continue;

      let hasBareText = false;
      let hasHyperlinkChild = false;
      for (let i = 0; i < p.children.length; i++) {
        const ch = p.children[i];
        if (ch.kind === "text") {
          hasBareText = true;
        } else if (ch.ln === "hyperlink") {
          hasHyperlinkChild = true;
        }
      }
      if (hasBareText) {
        const nextP: XmlNode[] = [];
        let pChanged = false;
        for (let i = 0; i < p.children.length; i++) {
          const ch = p.children[i];
          if (ch.kind === "text") {
            if (ch.value.trim().length === 0) {
              if (!filter.enabledIds) {
                pChanged = true;
                continue;
              }
              nextP.push(ch);
              continue;
            }
            const apply = canApply("wml", "error");
            pushDiag("error", "wml", "ECMA-376 §17.3.1.22", part, `Bare text node found directly inside <w:p>: "${ch.value.slice(0, 40)}".`, "Wrapped bare text inside <w:r><w:t>.", undefined, undefined, apply);
            if (apply) {
              pChanged = true;
              nextP.push(makeElement("w:r", {}, [makeElement("w:t", { "xml:space": "preserve" }, [makeText(ch.value)])]));
            } else {
              nextP.push(ch);
            }
          } else {
            nextP.push(ch);
          }
        }
        if (pChanged) p.children = nextP;
      }

      normalizePrPosition(p, "pPr", part);
      const pPr = firstChild(p, "pPr");
      if (pPr) {
        enforceOrder(pPr, RANK_PPR, part, "ECMA-376 CT_PPr");
        repairBordersEl(firstChild(pPr, "pBdr"), part);
        repairShdEl(firstChild(pPr, "shd"), part);

        const jcEl = firstChild(pPr, "jc");
        if (jcEl) {
          const jv = getAttr(jcEl, "w:val")?.toLowerCase();
          if (jv === "justify") {
            const apply = canApply("wml", "error");
            if (apply) jcEl.attrs.set("w:val", "both");
            pushDiag("error", "wml", "ECMA-376 §17.18.44 (ST_Jc)", part, '<w:jc w:val="justify"/> is invalid in OOXML (use "both").', 'Normalized paragraph alignment to w:val="both".', undefined, undefined, apply);
          } else if (jv === "middle") {
            const apply = canApply("wml", "error");
            if (apply) jcEl.attrs.set("w:val", "center");
            pushDiag("error", "wml", "ECMA-376 §17.18.44 (ST_Jc)", part, '<w:jc w:val="middle"/> is invalid in OOXML (use "center").', 'Normalized paragraph alignment to w:val="center".', undefined, undefined, apply);
          }
        }

        const pStyle = firstChild(pPr, "pStyle");
        if (pStyle && validStyleIdSet.size > 0) {
          const val = getAttr(pStyle, "w:val") ?? "";
          if (val && !validStyleIdSet.has(val)) {
            const ci = validStyleIds.get(val.toLowerCase());
            if (ci) {
              const apply = canApply("wml", "warning");
              if (apply) pStyle.attrs.set("w:val", ci);
              pushDiag("warning", "wml", "ECMA-376 §17.3.1.27", part, `Paragraph style '${val}' had case mismatch.`, `Normalized pStyle to '${ci}'.`, undefined, undefined, apply);
            }
          }
        }

        const numPr = firstChild(pPr, "numPr");
        if (numPr) {
          const numIdEl = firstChild(numPr, "numId");
          const ilvlEl = firstChild(numPr, "ilvl");
          if (ilvlEl) {
            const iv = parseInt(getAttr(ilvlEl, "w:val") ?? "0", 10);
            if (Number.isNaN(iv) || iv < 0 || iv > 8) {
              const apply = canApply("wml", "error");
              if (apply) ilvlEl.attrs.set("w:val", String(Math.max(0, Math.min(8, Number.isNaN(iv) ? 0 : iv))));
              pushDiag("error", "wml", "ECMA-376 §17.3.1.12", part, `Invalid paragraph numbering level ilvl='${iv}'.`, "Clamped ilvl to 0..8.", undefined, undefined, apply);
            }
          }
          if (numIdEl && numDoc) {
            const nid = getAttr(numIdEl, "w:val") ?? "";
            if (nid && nid !== "0" && !validNumIds.has(nid)) {
              const apply = canApply("wml", "error");
              if (apply) pPr.children = pPr.children.filter((c) => c !== numPr);
              pushDiag("error", "wml", "ECMA-376 §17.3.1.19", part, `Paragraph references nonexistent numbering numId='${nid}'.`, "Removed dangling <w:numPr>.", undefined, undefined, apply);
            }
          }
        }

        const pRpr = firstChild(pPr, "rPr");
        if (pRpr) enforceOrder(pRpr, RANK_RPR, part, "ECMA-376 CT_RPr");
      }

      if (hasHyperlinkChild) {
        const flattenNestedHyperlinks = (node: XmlElement, insideLink: boolean) => {
          const out: XmlNode[] = [];
          let mutated = false;
          for (let i = 0; i < node.children.length; i++) {
            const ch = node.children[i];
            if (ch.kind === "element" && ch.ln === "hyperlink") {
              if (insideLink) {
                const apply = canApply("crossref", "error");
                pushDiag("error", "crossref", "ECMA-376 §17.16.22", part, "Illegal nested <w:hyperlink> inside another <w:hyperlink>.", "Flattened inner hyperlink while preserving its formatted runs.", undefined, undefined, apply);
                flattenNestedHyperlinks(ch, true);
                if (apply) {
                  mutated = true;
                  for (const sub of ch.children) out.push(sub);
                } else {
                  out.push(ch);
                }
              } else {
                flattenNestedHyperlinks(ch, true);
                out.push(ch);
              }
            } else if (ch.kind === "element") {
              if (insideLink) flattenNestedHyperlinks(ch, true);
              out.push(ch);
            } else {
              out.push(ch);
            }
          }
          if (mutated) node.children = out;
        };
        flattenNestedHyperlinks(p, false);
      }
    }

    const hasFnPart = opc.xmlDocs.has("word/footnotes.xml");
    const hasEnPart = opc.xmlDocs.has("word/endnotes.xml");
    const hasCmPart = opc.xmlDocs.has("word/comments.xml");

    for (let ri = 0; !criticalOnly && ri < allRuns.length; ri++) {
      const r = allRuns[ri];
      let needsRunRewrite = false;
      for (let i = 0; i < r.children.length; i++) {
        const ch = r.children[i];
        if (ch.kind === "text") {
          needsRunRewrite = true;
          break;
        }
        const ln = ch.ln;
        if (
          (ln === "footnoteReference" && hasFnPart && !validFootnoteIds.has(getAttr(ch, "w:id") ?? "")) ||
          (ln === "endnoteReference" && hasEnPart && !validEndnoteIds.has(getAttr(ch, "w:id") ?? "")) ||
          (ln === "commentReference" && hasCmPart && !validCommentIds.has(getAttr(ch, "w:id") ?? ""))
        ) {
          needsRunRewrite = true;
          break;
        }
      }

      if (needsRunRewrite) {
        const nextR: XmlNode[] = [];
        let runChanged = false;
        for (let i = 0; i < r.children.length; i++) {
          const ch = r.children[i];
          if (ch.kind === "text") {
            if (ch.value.trim().length === 0) {
              if (!filter.enabledIds) {
                runChanged = true;
                continue;
              }
              nextR.push(ch);
              continue;
            }
            const apply = canApply("wml", "error");
            pushDiag("error", "wml", "ECMA-376 §17.3.2.25", part, `Bare text directly inside <w:r>: "${ch.value.slice(0, 40)}".`, "Wrapped bare text inside <w:t>.", undefined, undefined, apply);
            if (apply) {
              runChanged = true;
              nextR.push(makeElement("w:t", { "xml:space": "preserve" }, [makeText(ch.value)]));
            } else {
              nextR.push(ch);
            }
            continue;
          }
          const ln = ch.ln;
          if (ln === "footnoteReference" && hasFnPart) {
            const fid = getAttr(ch, "w:id") ?? "";
            if (!validFootnoteIds.has(fid)) {
              const apply = canApply("wml", "error");
              pushDiag("error", "wml", "ECMA-376 §17.11.14", part, `Dangling <w:footnoteReference w:id="${fid}"/> not found in word/footnotes.xml.`, "Removed dangling footnote reference.", undefined, undefined, apply);
              if (apply) {
                runChanged = true;
                continue;
              }
            }
          } else if (ln === "endnoteReference" && hasEnPart) {
            const eid = getAttr(ch, "w:id") ?? "";
            if (!validEndnoteIds.has(eid)) {
              const apply = canApply("wml", "error");
              pushDiag("error", "wml", "ECMA-376 §17.11.7", part, `Dangling <w:endnoteReference w:id="${eid}"/> not found in word/endnotes.xml.`, "Removed dangling endnote reference.", undefined, undefined, apply);
              if (apply) {
                runChanged = true;
                continue;
              }
            }
          } else if (ln === "commentReference" && hasCmPart) {
            const cid = getAttr(ch, "w:id") ?? "";
            if (!validCommentIds.has(cid)) {
              const apply = canApply("wml", "error");
              pushDiag("error", "wml", "ECMA-376 §17.13.4.5", part, `Dangling <w:commentReference w:id="${cid}"/> not found in word/comments.xml.`, "Removed dangling comment reference.", undefined, undefined, apply);
              if (apply) {
                runChanged = true;
                continue;
              }
            }
          }
          nextR.push(ch);
        }
        if (runChanged) r.children = nextR;
      }

      normalizePrPosition(r, "rPr", part);
      const rPr = firstChild(r, "rPr");
      if (rPr) {
        enforceOrder(rPr, RANK_RPR, part, "ECMA-376 CT_RPr");
        repairShdEl(firstChild(rPr, "shd"), part);
        const color = firstChild(rPr, "color");
        if (color) {
          const val = getAttr(color, "w:val");
          if (val) {
            const norm = sanitizeColorHex(val);
            if (!norm) {
              const apply = canApply("wml", "warning");
              if (apply) color.attrs.set("w:val", "auto");
              pushDiag("warning", "wml", "ECMA-376 §17.3.2.6", part, `Invalid run color value '${val}'.`, 'Normalized w:color to "auto".', undefined, undefined, apply);
            } else if (norm !== val) {
              const apply = canApply("wml", "warning");
              if (apply) color.attrs.set("w:val", norm);
              pushDiag("warning", "wml", "ECMA-376 §17.3.2.6", part, `Non-canonical run color '${val}'.`, `Normalized w:color to '${norm}'.`, undefined, undefined, apply);
            }
          }
        }
        for (let si = 0; si < 2; si++) {
          const szTag = si === 0 ? "sz" : "szCs";
          const sz = firstChild(rPr, szTag);
          if (sz) {
            const rawSzVal = getAttr(sz, "w:val");
            const sv = parseInt(rawSzVal ?? "", 10);
            if (Number.isNaN(sv) || sv <= 0 || sv > 3276) {
              const apply = canApply("wml", "warning");
              if (apply) sz.attrs.set("w:val", "22");
              pushDiag("warning", "wml", "ECMA-376 §17.3.2.38", part, `Invalid font size <w:${szTag} w:val="${rawSzVal ?? ""}"/>.`, "Reset font size to 22 half-points (11 pt).", undefined, undefined, apply);
            }
          }
        }
      }

      if (!filter.enabledIds) {
        for (let i = 0; i < r.children.length; i++) {
          const ch = r.children[i];
          if (ch.kind === "element" && (ch.ln === "t" || ch.ln === "instrText")) {
            if (ch.attrs.get("xml:space") !== "preserve") {
              const txt = getTextContent(ch);
              if (txt.length > 0 && (txt.charCodeAt(0) <= 32 || txt.charCodeAt(txt.length - 1) <= 32 || txt.includes("  "))) {
                ch.attrs.set("xml:space", "preserve");
                markDirty(part);
              }
            }
          }
        }
      }
    }

    // Comment range balancing (Full Repair mode only)
    if (!criticalOnly && hasCommentRanges) {
      const openComments = new Map<string, XmlElement>();
      const repairCommentRanges = (node: XmlElement) => {
        const next: XmlNode[] = [];
        let changed = false;
        for (const ch of node.children) {
          if (ch.kind === "element") {
            const ln = ch.ln;
            if (ln === "commentRangeStart") {
              const cid = getAttr(ch, "w:id") ?? "";
              if (hasCmPart && !validCommentIds.has(cid)) {
                const apply = canApply("wml", "error");
                pushDiag("error", "wml", "ECMA-376 §17.13.4.4", part, `Orphan <w:commentRangeStart w:id="${cid}"/> points to nonexistent comment.`, "Removed dangling commentRangeStart.", undefined, undefined, apply);
                if (apply) {
                  changed = true;
                  continue;
                }
              }
              openComments.set(cid, node);
              next.push(ch);
            } else if (ln === "commentRangeEnd") {
              const cid = getAttr(ch, "w:id") ?? "";
              if (!openComments.has(cid)) {
                const apply = canApply("wml", "error");
                pushDiag("error", "wml", "ECMA-376 §17.13.4.3", part, `Orphan <w:commentRangeEnd w:id="${cid}"/> has no matching commentRangeStart.`, "Removed orphaned commentRangeEnd.", undefined, undefined, apply);
                if (apply) {
                  changed = true;
                  continue;
                }
              }
              openComments.delete(cid);
              next.push(ch);
            } else {
              if (ch.children.length > 0) repairCommentRanges(ch);
              next.push(ch);
            }
          } else {
            next.push(ch);
          }
        }
        if (changed) node.children = next;
      };
      repairCommentRanges(targetContainer);
      for (const [cid, parentNode] of openComments.entries()) {
        const apply = canApply("wml", "error");
        if (apply) parentNode.children.push(makeElement("w:commentRangeEnd", { "w:id": cid }));
        pushDiag("error", "wml", "ECMA-376 §17.13.4.4", part, `Unclosed <w:commentRangeStart w:id="${cid}"/>.`, `Inserted matching <w:commentRangeEnd w:id="${cid}"/>.`, undefined, undefined, apply);
      }
    }

    // Bookmarks lifecycle repair (Full Repair mode only)
    if (!criticalOnly && hasBookmarks) {
      const usedBmNamesLocal = new Map<string, number>();
      const openBookmarks = new Map<string, { newId: string; name: string; parent: XmlElement; startEl: XmlElement }>();

      const repairBookmarksWalk = (node: XmlElement) => {
        const next: XmlNode[] = [];
        let changed = false;
        for (const ch of node.children) {
          if (ch.kind === "element") {
            const ln = ch.ln;
            if (ln === "bookmarkStart") {
              const rawId = getAttr(ch, "w:id") ?? "";
              let bmName = (getAttr(ch, "w:name") ?? "").trim();
              if (!bmName) {
                const apply = canApply("crossref", "error");
                pushDiag("error", "crossref", "ECMA-376 §17.13.6.2", part, `<w:bookmarkStart w:id="${rawId}"/> has empty w:name.`, "Removed nameless bookmarkStart.", undefined, undefined, apply);
                if (apply) {
                  changed = true;
                  continue;
                }
              }
              const cleanName = bmName.replace(/[^\w.-]/g, "_").slice(0, 40);
              if (bmName && cleanName !== bmName) {
                const apply = canApply("crossref", "warning");
                const origName = bmName;
                if (apply) {
                  globalRenamedBmNames.set(bmName, cleanName);
                  bmName = cleanName;
                  ch.attrs.set("w:name", bmName);
                }
                pushDiag("warning", "crossref", "ECMA-376 §17.13.6.2", part, `Bookmark name '${origName}' contained invalid characters or exceeded 40 chars.`, `Normalized bookmark name to '${cleanName}'.`, undefined, undefined, apply);
              }
              const lowerName = bmName.toLowerCase();
              if (bmName && usedBmNamesLocal.has(lowerName) && bmName !== "_GoBack") {
                const apply = canApply("crossref", "error");
                const origName = bmName;
                const count = usedBmNamesLocal.get(lowerName)! + 1;
                usedBmNamesLocal.set(lowerName, count);
                const dedupName = `${bmName.slice(0, 36)}_${count}`;
                if (apply) {
                  bmName = dedupName;
                  ch.attrs.set("w:name", bmName);
                }
                pushDiag("error", "crossref", "ECMA-376 §17.13.6.2", part, `Duplicate bookmark name '${origName}'.`, `Renamed duplicate bookmark to '${dedupName}'.`, undefined, undefined, apply);
              } else if (bmName) {
                usedBmNamesLocal.set(lowerName, 1);
              }

              let newId = rawId;
              if (!/^\d+$/.test(rawId) || globalUsedBmIds.has(rawId)) {
                const apply = canApply("crossref", "error");
                const candId = allocGlobalBmId();
                if (apply) {
                  newId = candId;
                  ch.attrs.set("w:id", newId);
                }
                pushDiag("error", "crossref", "ECMA-376 §17.13.6.2", part, `Duplicate or invalid bookmark w:id="${rawId}" on '${bmName}'.`, `Reassigned unique bookmark w:id="${candId}".`, undefined, undefined, apply);
              } else {
                globalUsedBmIds.add(newId);
              }

              openBookmarks.set(rawId || newId, { newId, name: bmName, parent: node, startEl: ch });
              next.push(ch);
            } else if (ln === "bookmarkEnd") {
              const rawId = getAttr(ch, "w:id") ?? "";
              const match = openBookmarks.get(rawId);
              if (!match) {
                const apply = canApply("crossref", "error");
                pushDiag("error", "crossref", "ECMA-376 §17.13.6.1", part, `Orphaned <w:bookmarkEnd w:id="${rawId}"/> has no matching <w:bookmarkStart>.`, "Removed orphaned bookmarkEnd.", undefined, undefined, apply);
                if (apply) {
                  changed = true;
                  continue;
                }
              } else {
                if (match.newId !== rawId) ch.attrs.set("w:id", match.newId);
                openBookmarks.delete(rawId);
              }
              next.push(ch);
            } else {
              if (ch.children.length > 0) repairBookmarksWalk(ch);
              next.push(ch);
            }
          } else {
            next.push(ch);
          }
        }
        if (changed) node.children = next;
      };
      repairBookmarksWalk(targetContainer);

      for (const [, info] of openBookmarks.entries()) {
        const apply = canApply("crossref", "error");
        if (apply) info.parent.children.push(makeElement("w:bookmarkEnd", { "w:id": info.newId }));
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.13.6.2",
          part,
          `Unclosed <w:bookmarkStart w:id="${info.newId}" w:name="${info.name}"/> missing matching <w:bookmarkEnd>.`,
          `Inserted closing <w:bookmarkEnd w:id="${info.newId}"/>.`,
          undefined,
          undefined,
          apply,
        );
      }
    }

    // Evaluate SEQ fields FIRST (Full Repair mode only)
    if (!criticalOnly && hasSeqOrFields) {
      for (let i = 0; i < fieldParagraphs.length; i++) {
        evaluateSeqFieldsInParagraph(fieldParagraphs[i], seqCounters, part, pushDiag, markDirty, canApply);
      }
    }

    // Index all bookmarks, headings, and Figure/Table/Equation captions into global registries!
    const allPsNow = allParagraphs;
    for (let pIdx = 0; pIdx < allPsNow.length; pIdx++) {
      const p = allPsNow[pIdx];
      const pPr = firstChild(p, "pPr");
      const pStyleEl = pPr ? firstChild(pPr, "pStyle") : undefined;
      const pStyleId = pStyleEl ? getAttr(pStyleEl, "w:val") : undefined;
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

      // Quick scan: does this paragraph have bookmarks?
      let bmStarts: XmlElement[] | null = null;
      if (hasBookmarks) {
        for (let ci = 0; ci < p.children.length; ci++) {
          const ch = p.children[ci];
          if (ch.kind === "element" && ch.ln === "bookmarkStart") {
            if (!bmStarts) bmStarts = [];
            bmStarts.push(ch);
          }
        }
      }

      // Only compute full paragraph text if it's a heading, has bookmarks, or might be a caption (starts with F/T/E/C/L)
      let fullParaText = "";
      if (hLevel || bmStarts) {
        fullParaText = getParagraphVisibleText(p).trim();
      } else {
        // Fast check first text run's initial charCode to skip 99% of non-caption table cells!
        for (let ci = 0; ci < p.children.length; ci++) {
          const ch = p.children[ci];
          if (ch.kind === "element" && ch.ln === "r") {
            const tEl = firstChild(ch, "t");
            if (tEl) {
              const s = getTextContent(tEl);
              if (s.length > 0) {
                const c0 = s.charCodeAt(0) | 32; // lowercase ASCII
                if (c0 === 102 || c0 === 116 || c0 === 101 || c0 === 99 || c0 === 108) { // f,t,e,c,l
                  fullParaText = getParagraphVisibleText(p).trim();
                }
                break;
              }
            }
          }
        }
      }

      let firstBmName: string | undefined;
      if (bmStarts) {
        for (let bi = 0; bi < bmStarts.length; bi++) {
          const bs = bmStarts[bi];
          const id = getAttr(bs, "w:id") ?? "";
          const name = getAttr(bs, "w:name") ?? "";
          if (!name || name === "_GoBack") continue;
          if (!firstBmName) firstBmName = name;
          const spanned = extractBookmarkTextInParagraph(p, id) || fullParaText;
          const info: BookmarkInfo = {
            id,
            name,
            part,
            paragraphIndex: globalParagraphOrder.get(p) ?? pIdx,
            text: spanned,
            isHeading: !!hLevel,
            headingLevel: hLevel,
          };
          bookmarks.push(info);
          globalBmByName.set(name, info);
          globalBmByName.set(name.toLowerCase(), info);
          globalBmByNorm.set(normalizeBookmarkKey(name), info);
        }
      }

      if (hLevel && fullParaText) {
        if (firstBmName) headingAnchors.set(p, firstBmName);
        const hEntry: HeadingEntry = { p, part, text: fullParaText, level: hLevel, bmName: firstBmName };
        globalHeadings.push(hEntry);
        globalHeadingsByNorm.set(normalizeBookmarkKey(fullParaText), hEntry);
      }

      if (fullParaText) {
        const capMatch = /^(Figure|Fig\.?|Table|Tbl\.?|Equation|Eq\.?|Chart|Listing)\s+(\d+(?:\.\d+)*)\b/i.exec(fullParaText);
        if (capMatch) {
          const rawKind = capMatch[1].toLowerCase();
          const kind = rawKind.startsWith("fig")
            ? "figure"
            : rawKind.startsWith("tab") || rawKind.startsWith("tbl")
              ? "table"
              : rawKind.startsWith("eq")
                ? "equation"
                : rawKind;
          const number = capMatch[2];
          globalCaptions.push({
            kind,
            number,
            fullText: fullParaText,
            labelKey: `${kind}${number.replace(/\./g, "")}`,
            p,
            part,
            bmName: firstBmName,
          });
        }
      }
    }
  }

  // --------------------------------------------------------------------------
  // 7. Package-Wide Smart Reference Resolver (Bookmarks + Headings + Captions!)
  // --------------------------------------------------------------------------
  const attachBookmarkToParagraph = (
    p: XmlElement,
    part: string,
    desiredName: string,
    text: string,
    isHeading: boolean,
    headingLevel?: number,
  ): BookmarkInfo => {
    const newId = allocGlobalBmId();
    const newName = desiredName.replace(/[^\w.-]/g, "_").slice(0, 40) || `bm_${newId}`;
    const startEl = makeElement("w:bookmarkStart", { "w:id": newId, "w:name": newName });
    const endEl = makeElement("w:bookmarkEnd", { "w:id": newId });
    const insertPos = p.children.length > 0 && p.children[0].kind === "element" && localName(p.children[0].name) === "pPr" ? 1 : 0;
    p.children.splice(insertPos, 0, startEl);
    p.children.push(endEl);
    markDirty(part);
    if (isHeading) headingAnchors.set(p, newName);
    const created: BookmarkInfo = {
      id: newId,
      name: newName,
      part,
      paragraphIndex: globalParagraphOrder.get(p) ?? -1,
      text,
      isHeading,
      headingLevel,
    };
    bookmarks.push(created);
    globalBmByName.set(newName, created);
    globalBmByName.set(newName.toLowerCase(), created);
    globalBmByNorm.set(normalizeBookmarkKey(newName), created);
    return created;
  };

  const resolveReferenceTarget = (
    rawTarget: string,
    hintText = "",
    allowCreate = true,
  ): { info: BookmarkInfo | null; repairedName?: string; createdOnTarget?: string } => {
    const t = globalRenamedBmNames.get(rawTarget) ?? rawTarget;
    const exact = globalBmByName.get(t);
    if (exact) return { info: exact, repairedName: t !== rawTarget ? t : undefined };

    const ci = globalBmByName.get(t.toLowerCase());
    if (ci) return { info: ci, repairedName: ci.name };

    const norm = normalizeBookmarkKey(t);
    const normHit = globalBmByNorm.get(norm);
    if (normHit) return { info: normHit, repairedName: normHit.name };

    // Clean hint text: strip Error! text, preserve caption numbers ("Figure 1", "Table 2"), and only strip trailing TOC page numbers!
    const hintNoErr = hintText.replace(/Error![^\n.]*\.?/gi, "").trim();
    const isCaptionLabel = /^(Figure|Fig\.?|Table|Tbl\.?|Equation|Eq\.?|Chart|Listing)\s+\d+/i.test(hintNoErr);
    const cleanHint = isCaptionLabel ? hintNoErr : hintNoErr.replace(/(\t|\s{2,})\d+$/, "").trim();
    const hintNorm = normalizeBookmarkKey(cleanHint);

    // 1. Check Caption matches (Figure N / Table N / Equation N) by target name OR hint text!
    const capQueries = [t, cleanHint].filter(Boolean);
    for (const q of capQueries) {
      const m = /(Figure|Fig\.?|Table|Tbl\.?|Equation|Eq\.?|Chart|Listing)[\s_-]*(\d+(?:\.\d+)*)/i.exec(q);
      if (m) {
        const rk = m[1].toLowerCase();
        const kind = rk.startsWith("fig") ? "figure" : rk.startsWith("tab") || rk.startsWith("tbl") ? "table" : rk.startsWith("eq") ? "equation" : rk;
        const num = m[2];
        const hit = globalCaptions.find((c) => c.kind === kind && c.number === num);
        if (hit) {
          if (hit.bmName && globalBmByName.has(hit.bmName)) {
            return { info: globalBmByName.get(hit.bmName)!, repairedName: hit.bmName };
          }
          const bmName = t.startsWith("_Ref") ? t : `${kind}_${num.replace(/\./g, "_")}`;
          if (!allowCreate) {
            return {
              info: { id: "0", name: bmName, part: hit.part, paragraphIndex: globalParagraphOrder.get(hit.p) ?? -1, text: hit.fullText, isHeading: false },
              repairedName: bmName,
              createdOnTarget: `caption '${hit.fullText.slice(0, 50)}'`,
            };
          }
          const created = attachBookmarkToParagraph(hit.p, hit.part, bmName, hit.fullText, false);
          hit.bmName = created.name;
          return { info: created, repairedName: created.name, createdOnTarget: `caption '${hit.fullText.slice(0, 50)}'` };
        }
      }
    }

    // 2. Check Headings by target name OR cleanHint (handles deleted _Toc... & _Ref... heading bookmarks!)
    const stripped = norm.replace(/^(sec|section|ch|chapter|ref|heading|h|bm|toc)/, "");
    for (const hObj of globalHeadings) {
      const hNorm = normalizeBookmarkKey(hObj.text);
      const matchByTarget = hNorm === norm || (stripped.length >= 3 && (hNorm.includes(stripped) || stripped.includes(hNorm)));
      const matchByHint = hintNorm.length >= 3 && (hNorm === hintNorm || hNorm.includes(hintNorm) || hintNorm.includes(hNorm));
      if (matchByTarget || matchByHint) {
        if (hObj.bmName && globalBmByName.has(hObj.bmName)) {
          return { info: globalBmByName.get(hObj.bmName)!, repairedName: hObj.bmName };
        }
        const bmName = t || `h_${hObj.level}_${hNorm.slice(0, 24)}`;
        if (!allowCreate) {
          return {
            info: { id: "0", name: bmName, part: hObj.part, paragraphIndex: globalParagraphOrder.get(hObj.p) ?? -1, text: hObj.text, isHeading: true, headingLevel: hObj.level },
            repairedName: bmName,
            createdOnTarget: `heading '${hObj.text}'`,
          };
        }
        const created = attachBookmarkToParagraph(hObj.p, hObj.part, bmName, hObj.text, true, hObj.level);
        hObj.bmName = created.name;
        return { info: created, repairedName: created.name, createdOnTarget: `heading '${hObj.text}'` };
      }
    }

    // 3. Check Captions by substring of hint text
    if (hintNorm.length >= 4) {
      for (const cap of globalCaptions) {
        const cNorm = normalizeBookmarkKey(cap.fullText);
        if (cNorm.includes(hintNorm) || hintNorm.includes(cNorm)) {
          if (cap.bmName && globalBmByName.has(cap.bmName)) {
            return { info: globalBmByName.get(cap.bmName)!, repairedName: cap.bmName };
          }
          const bmName = t || cap.labelKey;
          if (!allowCreate) {
            return {
              info: { id: "0", name: bmName, part: cap.part, paragraphIndex: globalParagraphOrder.get(cap.p) ?? -1, text: cap.fullText, isHeading: false },
              repairedName: bmName,
              createdOnTarget: `caption '${cap.fullText.slice(0, 50)}'`,
            };
          }
          const created = attachBookmarkToParagraph(cap.p, cap.part, bmName, cap.fullText, false);
          cap.bmName = created.name;
          return { info: created, repairedName: created.name, createdOnTarget: `caption '${cap.fullText.slice(0, 50)}'` };
        }
      }
    }

    // 4. Substring match against existing bookmarks
    if (norm.length >= 3 && !/^_?(ref|toc)\d+$/i.test(t)) {
      for (const [k, info] of globalBmByNorm.entries()) {
        if (k.includes(norm) || norm.includes(k)) {
          return { info, repairedName: info.name };
        }
      }
    }

    return { info: null };
  };

  // --------------------------------------------------------------------------
  // 8. Pass C: Package-Wide Hyperlink & Complex/Simple Field Repair
  // --------------------------------------------------------------------------
  for (const part of storyParts) {
    const doc = opc.xmlDocs.get(part);
    if (!doc) continue;

    const partRels = getRelsForPart(part);
    const relById = new Map<string, Relationship>();
    for (const r of partRels) relById.set(r.id, r);
    const targetContainer = part === opc.mainDocumentPath ? firstChild(doc, "body")! : doc;

    // Build para location map for Pass C (hyperlinks & complex fields)
    const paraMetaByPart = new Map<XmlElement, { location: string; text: string; searchPhrase?: string }>();
    {
      let pSeq = 0;
      let tSeq = 0;
      let curH = "";
      const partLbl = /^word\/header/i.test(part)
        ? "Header"
        : /^word\/footer/i.test(part)
          ? "Footer"
          : /footnotes\.xml$/i.test(part)
            ? "Footnotes"
            : /endnotes\.xml$/i.test(part)
              ? "Endnotes"
              : /comments\.xml$/i.test(part)
                ? "Comments"
                : "";
      const walkLoc = (node: XmlElement, inTbl?: { t: number; r: number; c: number }, inTxbx = false) => {
        for (const ch of node.children) {
          if (ch.kind !== "element") continue;
          const ln = ch.ln;
          if (ln === "p") {
            pSeq++;
            const vis = getParagraphVisibleText(ch).replace(/\s+/g, " ").trim();
            const pPr = firstChild(ch, "pPr");
            const pStyle = pPr ? firstChild(pPr, "pStyle") : undefined;
            const sid = pStyle ? (getAttr(pStyle, "w:val") ?? "") : "";
            const isH = Boolean((sid && (styleHeadingLevel.has(sid) || /^heading\s*[1-9]/i.test(sid))) || (pPr && firstChild(pPr, "outlineLvl")));
            if (isH && vis && !inTbl && !inTxbx) curH = vis.slice(0, 60);
            const base = inTxbx
              ? `Text Box, Paragraph ${pSeq}`
              : inTbl
                ? `Table ${inTbl.t}, Row ${inTbl.r}, Col ${inTbl.c}`
                : partLbl
                  ? `${partLbl}, Paragraph ${pSeq}`
                  : `Paragraph ${pSeq}`;
            const location = curH ? `${base} (under "${curH}")` : base;
            paraMetaByPart.set(ch, { location, text: vis, searchPhrase: vis.length >= 3 ? vis.slice(0, 56).trim() : undefined });
            if (ch.children.length > 0) walkLoc(ch, inTbl, inTxbx);
          } else if (ln === "tbl") {
            const tNum = ++tSeq;
            let rNum = 0;
            for (const tr of childElements(ch, "tr")) {
              rNum++;
              let cNum = 0;
              for (const tc of childElements(tr, "tc")) {
                cNum++;
                walkLoc(tc, { t: tNum, r: rNum, c: cNum }, inTxbx);
              }
            }
          } else if (ln === "txbxContent") {
            walkLoc(ch, inTbl, true);
          } else if (ch.children.length > 0 && ln !== "pPr" && ln !== "rPr" && ln !== "tblPr" && ln !== "tcPr" && ln !== "tblGrid") {
            walkLoc(ch, inTbl, inTxbx);
          }
        }
      };
      walkLoc(targetContainer);
    }

    // 8a. Hyperlinks (<w:hyperlink>) — copy-on-write so non-hyperlink nodes allocate ZERO arrays!
    const repairHyperlinksWalk = (node: XmlElement, curPara?: XmlElement) => {
      const chs = node.children;
      let next: XmlNode[] | null = null;
      const keepIfMutated = (item: XmlNode) => {
        if (next !== null) next.push(item);
      };
      const ensureNext = (upTo: number): XmlNode[] => {
        if (next === null) {
          const arr: XmlNode[] = [];
          for (let k = 0; k < upTo; k++) arr.push(chs[k]);
          next = arr;
        }
        return next;
      };
      for (let i = 0; i < chs.length; i++) {
        const ch = chs[i];
        if (ch.kind !== "element") {
          keepIfMutated(ch);
          continue;
        }
        const activeP = ch.ln === "p" ? ch : curPara;
        if (ch.ln === "hyperlink") {
          const rid = getAttr(ch, "r:id");
          const anchor = getAttr(ch, "w:anchor");
          let displayText = getParagraphVisibleText(ch).trim();
          const pm = activeP ? paraMetaByPart.get(activeP) : undefined;
          const hlSearch = displayText.length >= 2 ? displayText.slice(0, 56) : pm?.searchPhrase;
          const hlCtx: DiagContext = {
            location: pm?.location,
            contextText: displayText
              ? `Link text: "${displayText}"${pm?.text && pm.text !== displayText ? ` — in: "${pm.text.slice(0, 120)}"` : ""}`
              : pm?.text
                ? `Paragraph text: "${pm.text.slice(0, 120)}"`
                : undefined,
            searchPhrase: hlSearch,
            wordFixHint: hlSearch
              ? `In Word, press Ctrl/Cmd+F for "${hlSearch}" → right-click the hyperlink → Edit or Remove Hyperlink.`
              : undefined,
          };

          if (rid) {
            const rel = relById.get(rid);
            if (rel) {
              if (!criticalOnly && rel.type !== REL_TYPES.hyperlink && !/\/hyperlink$/i.test(rel.type)) {
                const apply = canApply("crossref", "error");
                const origType = rel.type;
                if (apply) {
                  rel.type = REL_TYPES.hyperlink;
                  markDirty(relsPathForPart(part));
                }
                pushDiag("error", "crossref", "ECMA-376 §17.16.22", part, `Relationship '${rid}' referenced by <w:hyperlink> had wrong Type '${origType}'.`, "Corrected relationship Type to OOXML hyperlink URI.", undefined, undefined, apply, hlCtx);
              }
              if (!criticalOnly && !displayText && findAll(ch, "drawing").length === 0) {
                const apply = canApply("crossref", "warning");
                const targetText = rel.target;
                if (apply) {
                  displayText = targetText;
                  ch.children.push(makeElement("w:r", {}, [makeElement("w:t", { "xml:space": "preserve" }, [makeText(displayText)])]));
                }
                pushDiag("warning", "crossref", "ECMA-376 §17.16.22", part, `<w:hyperlink r:id="${rid}"> had empty visible text.`, `Populated display text from Target '${targetText}'.`, undefined, undefined, apply, hlCtx);
              }
              hyperlinks.push({
                part,
                kind: "external",
                rId: rid,
                anchor,
                target: rel.target + (anchor ? `#${anchor}` : ""),
                displayText,
                status: "valid",
              });
              keepIfMutated(ch);
              continue;
            }

            if (anchor) {
              const apply = canApply("crossref", "critical");
              const res = criticalOnly ? { info: globalBmByName.get(anchor) ?? null } : resolveReferenceTarget(anchor, displayText, apply);
              if (res.info) {
                if (apply) {
                  ch.attrs.delete("r:id");
                  markDirty(part);
                  if (!criticalOnly && res.repairedName) ch.attrs.set("w:anchor", res.repairedName);
                }
                pushDiag("critical", "crossref", "ECMA-376 §17.16.22", part, `<w:hyperlink> had dangling r:id="${rid}", kept valid internal w:anchor="${res.info.name}".`, "Removed dangling r:id and preserved internal anchor.", undefined, undefined, apply, hlCtx);
                hyperlinks.push({ part, kind: "internal", anchor: res.info.name, target: `#${res.info.name}`, displayText, status: apply ? "repaired" : "unwrapped", note: apply ? "Removed dangling r:id" : "Skipped (unchecked)" });
                keepIfMutated(ch);
                continue;
              }
            }

            if (isLikelyExternalUri(displayText)) {
              const apply = canApply("crossref", "critical");
              const sanitized = sanitizeExternalUri(displayText);
              const newId = nextRelId(partRels);
              if (apply) {
                const newRel: Relationship = { id: newId, type: REL_TYPES.hyperlink, target: sanitized.uri, targetMode: "External" };
                partRels.push(newRel);
                relById.set(newId, newRel);
                markDirty(relsPathForPart(part));
                ch.attrs.set("r:id", newId);
              }
              pushDiag(
                "critical",
                "crossref",
                "ECMA-376 §17.16.22",
                part,
                `<w:hyperlink r:id="${rid}"> pointed to a missing relationship, but its display text is URL '${displayText}'.`,
                `Synthesized External relationship ${newId} -> '${sanitized.uri}' and rebound hyperlink.`,
                undefined,
                undefined,
                apply,
                hlCtx,
              );
              hyperlinks.push({ part, kind: "external", rId: apply ? newId : rid, target: apply ? sanitized.uri : `<missing:${rid}>`, displayText, status: apply ? "repaired" : "unwrapped", note: apply ? "Recovered URL from display text" : "Skipped (unchecked)" });
              keepIfMutated(ch);
              continue;
            }

            const applyUnwrap = canApply("crossref", "critical");
            pushDiag(
              "critical",
              "crossref",
              "ECMA-376 §17.16.22",
              part,
              `<w:hyperlink r:id="${rid}"> ('${displayText.slice(0, 40)}') references nonexistent relationship '${rid}' (causes Word corruption error).`,
              "Unwrapped dead <w:hyperlink> element while preserving all formatted runs.",
              undefined,
              undefined,
              applyUnwrap,
              hlCtx,
            );
            hyperlinks.push({ part, kind: "external", rId: rid, target: `<missing:${rid}>`, displayText, status: "unwrapped", note: applyUnwrap ? "Dangling r:id removed" : "Skipped (unchecked)" });
            if (applyUnwrap) {
              const arr = ensureNext(i);
              for (let k = 0; k < ch.children.length; k++) arr.push(ch.children[k]);
            } else {
              keepIfMutated(ch);
            }
            continue;
          }

          if (anchor) {
            if (criticalOnly) {
              const exact = globalBmByName.get(anchor) ?? globalBmByName.get(anchor.toLowerCase());
              hyperlinks.push({ part, kind: "internal", anchor, target: `#${anchor}`, displayText, status: exact ? "valid" : "unwrapped", note: exact ? undefined : "Bookmark not found (untouched in Critical-Only mode)" });
              keepIfMutated(ch);
              continue;
            }
            const applyResolve = canApply("crossref", "error");
            const res = resolveReferenceTarget(anchor, displayText, applyResolve);
            if (res.info) {
              if (!displayText && findAll(ch, "drawing").length === 0 && !filter.enabledIds) {
                displayText = res.info.text || res.info.name;
                ch.children.push(makeElement("w:r", {}, [makeElement("w:t", { "xml:space": "preserve" }, [makeText(displayText)])]));
                markDirty(part);
              }
              if (res.repairedName && res.repairedName !== anchor) {
                if (applyResolve) ch.attrs.set("w:anchor", res.repairedName);
                pushDiag(
                  "error",
                  "crossref",
                  "ECMA-376 §17.16.22",
                  part,
                  `Internal hyperlink w:anchor="${anchor}" did not match any existing bookmark.`,
                  res.createdOnTarget
                    ? `Matched ${res.createdOnTarget} and inserted bookmark '${res.repairedName}'.`
                    : `Rebound w:anchor from '${anchor}' to matching bookmark '${res.repairedName}'.`,
                  undefined,
                  undefined,
                  applyResolve,
                  hlCtx,
                );
                hyperlinks.push({ part, kind: "internal", anchor: applyResolve ? res.repairedName : anchor, target: `#${applyResolve ? res.repairedName : anchor}`, displayText, status: applyResolve ? "repaired" : "unwrapped", note: applyResolve ? `Matched '${anchor}' -> '${res.repairedName}'` : "Skipped (unchecked)" });
              } else if (res.createdOnTarget) {
                pushDiag(
                  "error",
                  "crossref",
                  "ECMA-376 §17.16.22",
                  part,
                  `Internal hyperlink w:anchor="${anchor}" targeted ${res.createdOnTarget} which had no bookmark.`,
                  `Inserted bookmark '${res.info.name}' on target so cross-reference resolves live.`,
                  undefined,
                  undefined,
                  applyResolve,
                  hlCtx,
                );
                hyperlinks.push({ part, kind: "internal", anchor: res.info.name, target: `#${res.info.name}`, displayText, status: applyResolve ? "repaired" : "unwrapped", note: applyResolve ? `Created bookmark on ${res.createdOnTarget}` : "Skipped (unchecked)" });
              } else {
                hyperlinks.push({ part, kind: "internal", anchor: res.info.name, target: `#${res.info.name}`, displayText, status: "valid" });
              }
              keepIfMutated(ch);
              continue;
            } else {
              const applyUnwrap = canApply("crossref", "warning");
              pushDiag(
                "warning",
                "crossref",
                "ECMA-376 §17.16.22",
                part,
                `Internal hyperlink w:anchor="${anchor}" ('${displayText.slice(0, 40)}') points to an undefined bookmark.`,
                "Unwrapped broken internal anchor while preserving formatted text.",
                undefined,
                undefined,
                applyUnwrap,
                hlCtx,
              );
              hyperlinks.push({ part, kind: "internal", anchor, target: `#${anchor}`, displayText, status: "unwrapped", note: applyUnwrap ? "Target bookmark not found" : "Skipped (unchecked)" });
              if (applyUnwrap) {
                const arr = ensureNext(i);
                for (let k = 0; k < ch.children.length; k++) arr.push(ch.children[k]);
              } else {
                keepIfMutated(ch);
              }
              continue;
            }
          }

          if (!criticalOnly && isLikelyExternalUri(displayText)) {
            const apply = canApply("crossref", "error");
            const sanitized = sanitizeExternalUri(displayText);
            const newId = nextRelId(partRels);
            if (apply) {
              const newRel: Relationship = { id: newId, type: REL_TYPES.hyperlink, target: sanitized.uri, targetMode: "External" };
              partRels.push(newRel);
              relById.set(newId, newRel);
              markDirty(relsPathForPart(part));
              ch.attrs.set("r:id", newId);
            }
            pushDiag("error", "crossref", "ECMA-376 §17.16.22", part, `<w:hyperlink> had neither r:id nor w:anchor, recovered URL '${sanitized.uri}' from text.`, `Created External rel ${newId}.`, undefined, undefined, apply, hlCtx);
            hyperlinks.push({ part, kind: "external", rId: apply ? newId : undefined, target: sanitized.uri, displayText, status: apply ? "repaired" : "unwrapped" });
            keepIfMutated(ch);
          } else if (!criticalOnly) {
            const apply = canApply("crossref", "warning");
            pushDiag("warning", "crossref", "ECMA-376 §17.16.22", part, "<w:hyperlink> had neither r:id nor w:anchor.", "Unwrapped empty hyperlink wrapper.", undefined, undefined, apply, hlCtx);
            if (apply) {
              const arr = ensureNext(i);
              for (let k = 0; k < ch.children.length; k++) arr.push(ch.children[k]);
            } else {
              keepIfMutated(ch);
            }
          } else {
            keepIfMutated(ch);
          }
          continue;
        }

        if (ch.children.length > 0 && ch.ln !== "r" && ch.ln !== "pPr" && ch.ln !== "rPr" && ch.ln !== "tblPr" && ch.ln !== "tcPr" && ch.ln !== "tblGrid") {
          repairHyperlinksWalk(ch, activeP);
        }
        keepIfMutated(ch);
      }
      if (next !== null) node.children = next;
    };
    if (storyHasHyperlinks.get(part)) {
      repairHyperlinksWalk(targetContainer);
    }

    // 8b. Complex & Simple Fields — story-level fieldStack with FULL recursive traversal across
    //     <w:hyperlink>, <w:ins>, <w:sdt>/<w:sdtContent>, <w:smartTag>, <w:customXml>, <w:moveTo>,
    //     and <mc:Choice> (skipping <w:del> & <mc:Fallback>, and isolating <w:txbxContent> sub-stories!).
    interface OpenField {
      beginIdx: number;
      separateIdx: number;
      instrRuns: XmlElement[];
      resultRuns: XmlElement[];
      hasNestedField: boolean;
      multiPara: boolean;
      openContainer: XmlElement;
      openPara: XmlElement;
      openParaOrder: number;
    }
    const FIELD_WRAPPER_TAGS = new Set([
      "hyperlink", "ins", "sdt", "sdtContent", "smartTag", "customXml", "moveTo", "moveFrom", "fldSimple", "dir", "bdo",
    ]);

    const auditAndRepairFieldStory = (storyRoot: XmlElement) => {
      const storyFieldStack: OpenField[] = [];

      const walkStoryForFields = (node: XmlElement, curPara: XmlElement | null) => {
        for (const ch of node.children) {
          if (ch.kind !== "element") continue;
          const ln = ch.ln;
          if (ln === "del" || ln === "pPr" || ln === "rPr" || ln === "tblPr" || ln === "tcPr" || ln === "tblGrid") {
            continue;
          }
          if (ln === "txbxContent") {
            // Text boxes are independent Word sub-stories with their own field stack!
            auditAndRepairFieldStory(ch);
            continue;
          }
          if (ln === "AlternateContent") {
            const choice = firstChild(ch, "Choice");
            const fallback = firstChild(ch, "Fallback");
            if (choice) walkStoryForFields(choice, curPara);
            else if (fallback) walkStoryForFields(fallback, curPara);
            continue;
          }
          if (ln === "p") {
            const p = ch;
            const pOrder = globalParagraphOrder.get(p) ?? 0;

            const repairFieldsInContainer = (container: XmlElement) => {
              const cleanedChildren: XmlNode[] = [];
              let containerMutated = false;

              for (let i = 0; i < container.children.length; i++) {
                const c = container.children[i];
                if (c.kind === "element") {
                  const cln = c.ln;
                  if (cln === "del" || cln === "pPr" || cln === "rPr") {
                    cleanedChildren.push(c);
                    continue;
                  }
                  if (cln === "AlternateContent") {
                    const choice = firstChild(c, "Choice");
                    const fallback = firstChild(c, "Fallback");
                    if (choice) repairFieldsInContainer(choice);
                    else if (fallback) repairFieldsInContainer(fallback);
                    cleanedChildren.push(c);
                    continue;
                  }
                  if (cln === "txbxContent") {
                    auditAndRepairFieldStory(c);
                    cleanedChildren.push(c);
                    continue;
                  }
                  if (FIELD_WRAPPER_TAGS.has(cln)) {
                    repairFieldsInContainer(c);
                    cleanedChildren.push(c);
                    continue;
                  }
                  if (cln === "r") {
                    // Also recurse into any drawing/txbxContent nested inside a run!
                    for (const rc of c.children) {
                      if (rc.kind === "element" && (rc.ln === "drawing" || rc.ln === "pict" || rc.ln === "AlternateContent")) {
                        for (const tb of findAll(rc, "txbxContent")) {
                          auditAndRepairFieldStory(tb);
                        }
                      }
                    }
                    const fc = firstChild(c, "fldChar");
                    if (fc) {
                      const ftype = getAttr(fc, "w:fldCharType");
                      if (ftype === "begin") {
                        if (storyFieldStack.length > 0 && storyFieldStack[storyFieldStack.length - 1].openContainer === container) {
                          storyFieldStack[storyFieldStack.length - 1].hasNestedField = true;
                        }
                        storyFieldStack.push({
                          beginIdx: cleanedChildren.length,
                          separateIdx: -1,
                          instrRuns: [],
                          resultRuns: [],
                          hasNestedField: false,
                          multiPara: false,
                          openContainer: container,
                          openPara: p,
                          openParaOrder: pOrder,
                        });
                        cleanedChildren.push(c);
                        continue;
                      } else if (ftype === "separate") {
                        if (storyFieldStack.length === 0) {
                          if (!criticalOnly) {
                            const apply = canApply("crossref", "error");
                            pushDiag("error", "crossref", "ECMA-376 §17.16.18", part, 'Stray <w:fldChar w:fldCharType="separate"/> without opening begin.', "Removed orphaned separate field marker.", undefined, undefined, apply, paraMetaByPart.get(p));
                            if (apply) {
                              containerMutated = true;
                              continue;
                            }
                          }
                          cleanedChildren.push(c);
                          continue;
                        }
                        storyFieldStack[storyFieldStack.length - 1].separateIdx = cleanedChildren.length;
                        cleanedChildren.push(c);
                        continue;
                      } else if (ftype === "end") {
                        if (storyFieldStack.length === 0) {
                          if (!criticalOnly) {
                            const apply = canApply("crossref", "error");
                            pushDiag("error", "crossref", "ECMA-376 §17.16.18", part, 'Stray <w:fldChar w:fldCharType="end"/> without opening begin.', "Removed orphaned end field marker.", undefined, undefined, apply, paraMetaByPart.get(p));
                            if (apply) {
                              containerMutated = true;
                              continue;
                            }
                          }
                          cleanedChildren.push(c);
                          continue;
                        }
                        const completed = storyFieldStack.pop()!;
                        cleanedChildren.push(c);
                        if (!criticalOnly && !completed.multiPara && completed.openContainer === container) {
                          if (
                            evaluateAndRepairField(
                              completed,
                              cleanedChildren,
                              part,
                              pOrder,
                              coreMeta,
                              resolveReferenceTarget,
                              hyperlinks,
                              crossRefs,
                              pushDiag,
                              markDirty,
                              canApply,
                              Boolean(filter.enabledIds),
                            )
                          ) {
                            containerMutated = true;
                          }
                        }
                        continue;
                      }
                    }
                    if (storyFieldStack.length > 0) {
                      const top = storyFieldStack[storyFieldStack.length - 1];
                      if (top.separateIdx < 0) top.instrRuns.push(c);
                      else top.resultRuns.push(c);
                    }
                  }
                }
                cleanedChildren.push(c);
              }

              if (containerMutated || cleanedChildren.length !== container.children.length) {
                container.children = cleanedChildren;
              }

              // Repair <w:fldSimple> (Full Repair mode only — never mutate cached text in Critical-Only mode!)
              if (!criticalOnly) {
                for (const fs of childElements(container, "fldSimple")) {
                  const instr = (getAttr(fs, "w:instr") ?? "").trim();
                  const parsed = parseFieldInstruction(instr);
                  const origDisplay = getParagraphVisibleText(fs).trim();
                  if (parsed && (parsed.kind === "REF" || parsed.kind === "PAGEREF" || parsed.kind === "NOTEREF")) {
                    const applyTarget = canApply("crossref", "error");
                    const res = resolveReferenceTarget(parsed.target, origDisplay, applyTarget);
                    if (res.info) {
                      let status: CrossRefAudit["status"] = "valid";
                      let resolvedText = origDisplay;
                      if (res.repairedName && res.repairedName !== parsed.target) {
                        if (applyTarget) {
                          const newInstr = instr.replace(parsed.target, res.repairedName);
                          fs.attrs.set("w:instr", newInstr);
                          status = "repaired";
                        }
                        pushDiag("error", "crossref", "ECMA-376 §17.16.20", part, `Simple field '${instr}' targeted missing bookmark '${parsed.target}'.`, `Rebound field to bookmark '${res.repairedName}'.`, undefined, undefined, applyTarget);
                      } else if (res.createdOnTarget) {
                        if (applyTarget) status = "repaired";
                        pushDiag("error", "crossref", "ECMA-376 §17.16.20", part, `Simple field '${instr}' targeted deleted bookmark '${parsed.target}'.`, `Auto-inserted bookmark '${res.info.name}' on matching ${res.createdOnTarget}.`, undefined, undefined, applyTarget);
                      }
                      if (parsed.kind === "REF" && (!origDisplay || /Error!/i.test(origDisplay))) {
                        const applyText = canApply("crossref", "error");
                        const nextText = computeRefDisplayText(parsed, res.info, pOrder);
                        if (applyText) {
                          resolvedText = nextText;
                          replaceSimpleFieldText(fs, resolvedText);
                          status = "repaired";
                        }
                        pushDiag("error", "crossref", "ECMA-376 §17.16.20", part, `Simple REF field '${instr}' had broken/stale cached text '${origDisplay}'.`, `Updated cached cross-reference text to '${nextText}'.`, undefined, undefined, applyText);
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
            };

            repairFieldsInContainer(p);

            // Any fields still open after this paragraph span multiple paragraphs (e.g. Word TOC / INDEX).
            for (let s = 0; s < storyFieldStack.length; s++) {
              storyFieldStack[s].multiPara = true;
            }
          } else if (ch.children.length > 0) {
            walkStoryForFields(ch, curPara);
          }
        }
      };

      walkStoryForFields(storyRoot, null);

      // Only close genuinely unclosed fields that never received a matching <w:fldChar end/> anywhere in the story!
      while (storyFieldStack.length > 0) {
        const unclosed = storyFieldStack.pop()!;
        const targetCont = unclosed.openContainer;
        let instrStr = "";
        for (const ir of unclosed.instrRuns) {
          for (const it of findAll(ir, "instrText")) instrStr += getTextContent(it);
        }
        instrStr = instrStr.replace(/\s+/g, " ").trim();
        let cachedStr = "";
        for (const rr of unclosed.resultRuns) {
          for (const t of findAll(rr, "t")) cachedStr += getTextContent(t);
        }
        cachedStr = cachedStr.replace(/\s+/g, " ").trim();

        const pm = paraMetaByPart.get(unclosed.openPara);
        const searchPhrase = cachedStr.length >= 3 ? cachedStr.slice(0, 56) : pm?.searchPhrase;
        const ctxParts: string[] = [];
        if (instrStr) ctxParts.push(`Field code: { ${instrStr.slice(0, 90)} }`);
        if (cachedStr) ctxParts.push(`Field text: "${cachedStr.slice(0, 80)}"`);
        if (pm?.text) ctxParts.push(`Paragraph text: "${pm.text.slice(0, 140)}"`);
        const fieldCtx: DiagContext = {
          location: pm?.location,
          contextText: ctxParts.join(" · ") || undefined,
          searchPhrase,
          wordFixHint: searchPhrase
            ? `In Word, press Ctrl/Cmd+F for "${searchPhrase}", press Alt+F9 (Option+F9 on Mac) to show field codes, and delete or re-insert the broken { ${instrStr.slice(0, 40) || "field"} }.`
            : `In Word, press Alt+F9 (Option+F9 on Mac) and search for "${instrStr.slice(0, 40)}" to locate and re-insert this broken field.`,
        };

        const applyClose = canApply("crossref", "critical");
        if (applyClose) {
          if (unclosed.separateIdx < 0) {
            unclosed.separateIdx = targetCont.children.length;
            targetCont.children.push(makeElement("w:r", {}, [makeElement("w:fldChar", { "w:fldCharType": "separate" })]));
          }
          targetCont.children.push(makeElement("w:r", {}, [makeElement("w:fldChar", { "w:fldCharType": "end" })]));
        }
        pushDiag(
          "critical",
          "crossref",
          "ECMA-376 §17.16.18 (w:fldChar)",
          part,
          `Unclosed complex field${instrStr ? ` '{ ${instrStr.slice(0, 60)} }'` : ""} (<w:fldChar w:fldCharType="begin"/> missing closing end).`,
          criticalOnly
            ? "Minimally appended closing <w:fldChar end/> without altering surrounding formatting or text."
            : "Inserted missing field separate/end markers and evaluated field value.",
          instrStr ? `{ ${instrStr.slice(0, 80)} ... (unclosed)` : undefined,
          instrStr ? `{ ${instrStr.slice(0, 80)} } (closed)` : undefined,
          applyClose,
          fieldCtx,
        );
        if (applyClose && !criticalOnly) {
          evaluateAndRepairField(
            unclosed,
            targetCont.children,
            part,
            unclosed.openParaOrder,
            coreMeta,
            resolveReferenceTarget,
            hyperlinks,
            crossRefs,
            pushDiag,
            markDirty,
            canApply,
            Boolean(filter.enabledIds),
          );
        }
      }
    };

    if ((storyFieldParagraphs.get(part) ?? []).length > 0) {
      auditAndRepairFieldStory(targetContainer);
    }
  }

  return { bookmarks, hyperlinks, crossRefs, headingAnchors, mediaInfo };
}

export interface ParsedFieldInstr {
  kind: string;
  target: string;
  anchor?: string;
  flags: string[];
  raw: string;
}

export function parseFieldInstruction(raw: string): ParsedFieldInstr | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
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
  let anchor: string | undefined;
  for (let k = 1; k < tokens.length; k++) {
    const t = tokens[k];
    if (t.startsWith("\\")) {
      const fl = t.toLowerCase();
      flags.push(fl);
      if (fl === "\\l" && k + 1 < tokens.length) {
        anchor = tokens[++k];
        if (!target) target = anchor;
      } else if ((fl === "\\t" || fl === "\\o" || fl === "\\*") && k + 1 < tokens.length) {
        k++; // skip switch argument
      }
    } else if (!target) {
      target = t;
    }
  }
  return { kind, target, anchor, flags, raw: trimmed };
}

function computeRefDisplayText(parsed: ParsedFieldInstr, target: BookmarkInfo, callerParaOrder: number): string {
  const base = target.text || target.name;
  if (parsed.flags.includes("\\p")) {
    if (target.paragraphIndex >= 0 && callerParaOrder >= 0 && target.paragraphIndex !== callerParaOrder) {
      return target.paragraphIndex < callerParaOrder ? "above" : "below";
    }
  }
  return base;
}

function evaluateSeqFieldsInParagraph(
  p: XmlElement,
  seqCounters: Map<string, number>,
  part: string,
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
  markDirty: (part: string) => void,
  canApply: (layer: "wml" | "crossref" | "media", severity: Severity) => boolean,
) {
  // Handle <w:fldSimple w:instr="SEQ Figure \* ARABIC">
  for (const fs of childElements(p, "fldSimple")) {
    const instr = (getAttr(fs, "w:instr") ?? "").trim();
    const parsed = parseFieldInstruction(instr);
    if (parsed?.kind === "SEQ" && parsed.target) {
      const key = parsed.target.toLowerCase();
      const nextVal = (seqCounters.get(key) ?? 0) + 1;
      seqCounters.set(key, nextVal);
      const curText = getParagraphVisibleText(fs).trim();
      if (!curText || /Error!/i.test(curText) || curText !== String(nextVal)) {
        const apply = canApply("crossref", "warning");
        if (apply) {
          replaceSimpleFieldText(fs, String(nextVal));
          markDirty(part);
        }
        if (curText && curText !== String(nextVal)) {
          pushDiag("warning", "crossref", "ECMA-376 §17.16.5.56 (SEQ)", part, `SEQ ${parsed.target} counter was out of sync ('${curText}' vs ${nextVal}).`, `Updated SEQ ${parsed.target} to '${nextVal}'.`, undefined, undefined, apply);
        }
      }
    }
  }

  // Handle complex SEQ fields
  let inSeq = false;
  let seqInstr = "";
  let inResult = false;
  let resultRuns: XmlElement[] = [];

  for (const ch of p.children) {
    if (ch.kind !== "element" || localName(ch.name) !== "r") continue;
    const fc = firstChild(ch, "fldChar");
    if (fc) {
      const ft = getAttr(fc, "w:fldCharType");
      if (ft === "begin") {
        inSeq = true;
        seqInstr = "";
        inResult = false;
        resultRuns = [];
      } else if (ft === "separate" && inSeq) {
        inResult = true;
      } else if (ft === "end" && inSeq) {
        const parsed = parseFieldInstruction(seqInstr);
        if (parsed?.kind === "SEQ" && parsed.target) {
          const key = parsed.target.toLowerCase();
          const nextVal = (seqCounters.get(key) ?? 0) + 1;
          seqCounters.set(key, nextVal);
          const curText = resultRuns.map((r) => getParagraphVisibleText(r)).join("").trim();
          if (resultRuns.length > 0 && (!curText || /Error!/i.test(curText) || curText !== String(nextVal))) {
            const apply = canApply("crossref", "warning");
            if (apply) {
              const tEl = findAll(resultRuns[0], "t")[0];
              if (tEl) {
                tEl.children = [makeText(String(nextVal))];
                markDirty(part);
              }
            }
            if (curText && curText !== String(nextVal)) {
              pushDiag("warning", "crossref", "ECMA-376 §17.16.5.56 (SEQ)", part, `SEQ ${parsed.target} counter was out of sync ('${curText}' vs ${nextVal}).`, `Updated SEQ ${parsed.target} to '${nextVal}'.`, undefined, undefined, apply);
            }
          }
        }
        inSeq = false;
        inResult = false;
      }
      continue;
    }
    if (inSeq && !inResult) {
      for (const it of findAll(ch, "instrText")) seqInstr += getTextContent(it);
    } else if (inSeq && inResult) {
      resultRuns.push(ch);
    }
  }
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

function rewriteInstrRuns(instrRuns: XmlElement[], newInstr: string) {
  if (instrRuns.length === 0) return;
  const firstIt = findAll(instrRuns[0], "instrText")[0];
  if (firstIt) {
    firstIt.children = [makeText(` ${newInstr.trim()} `)];
    firstIt.attrs.set("xml:space", "preserve");
  }
  for (let k = 1; k < instrRuns.length; k++) {
    for (const it of findAll(instrRuns[k], "instrText")) {
      it.children = [];
    }
  }
}

function evaluateAndRepairField(
  field: { beginIdx: number; separateIdx: number; instrRuns: XmlElement[]; resultRuns: XmlElement[]; hasNestedField: boolean },
  parentChildren: XmlNode[],
  part: string,
  callerParaOrder: number,
  coreMeta: { title: string; author: string; subject: string },
  resolveReferenceTarget: (t: string, hintText?: string, allowCreate?: boolean) => { info: BookmarkInfo | null; repairedName?: string; createdOnTarget?: string },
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
  markDirty: (part: string) => void,
  canApply: (layer: "wml" | "crossref" | "media", severity: Severity) => boolean,
  hasExplicitFilter: boolean,
): boolean {
  let childrenReplaced = false;
  let instrRaw = "";
  for (const r of field.instrRuns) {
    for (const it of findAll(r, "instrText")) {
      instrRaw += getTextContent(it);
    }
  }
  const parsed = parseFieldInstruction(instrRaw);
  if (!parsed) return false;

  let origDisplay = "";
  for (const r of field.resultRuns) {
    for (const t of findAll(r, "t")) origDisplay += getTextContent(t);
  }
  origDisplay = origDisplay.trim();

  const replaceResultRuns = (newText: string) => {
    if (field.hasNestedField) return; // Don't clobber nested fields inside TOC/IF!
    const sepIdx = field.separateIdx;
    const endIdx = parentChildren.length - 1;
    const sampleRpr = field.resultRuns[0] ? firstChild(field.resultRuns[0], "rPr") : undefined;
    const replacementRun = makeElement("w:r", {}, [
      ...(sampleRpr ? [sampleRpr] : []),
      makeElement("w:t", { "xml:space": "preserve" }, [makeText(newText)]),
    ]);
    if (sepIdx >= 0 && endIdx > sepIdx) {
      parentChildren.splice(sepIdx + 1, endIdx - sepIdx - 1, replacementRun);
      childrenReplaced = true;
    }
  };

  if (parsed.kind === "REF" || parsed.kind === "PAGEREF" || parsed.kind === "NOTEREF") {
    const applyTarget = canApply("crossref", "error");
    const res = resolveReferenceTarget(parsed.target, origDisplay, applyTarget);
    if (res.info) {
      let status: CrossRefAudit["status"] = "valid";
      let updatedDisplay = origDisplay;
      if (res.repairedName && res.repairedName !== parsed.target) {
        if (applyTarget) {
          const newInstr = instrRaw.replace(parsed.target, res.repairedName);
          rewriteInstrRuns(field.instrRuns, newInstr);
          status = "repaired";
        }
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.51 (REF/PAGEREF)",
          part,
          `Complex field '${parsed.raw}' referenced missing bookmark '${parsed.target}'.`,
          res.createdOnTarget
            ? `Created bookmark '${res.repairedName}' on matching ${res.createdOnTarget} and updated field.`
            : `Rebound field target from '${parsed.target}' to bookmark '${res.repairedName}'.`,
          undefined,
          undefined,
          applyTarget,
        );
      } else if (res.createdOnTarget) {
        if (applyTarget) status = "repaired";
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.51 (REF/PAGEREF)",
          part,
          `Complex field '${parsed.raw}' targeted deleted bookmark '${parsed.target}'.`,
          `Auto-inserted bookmark '${res.info.name}' on matching ${res.createdOnTarget} so cross-reference resolves live.`,
          undefined,
          undefined,
          applyTarget,
        );
      }

      if (parsed.kind === "REF") {
        const expected = computeRefDisplayText(parsed, res.info, callerParaOrder);
        const isNumberOnlySwitch = parsed.flags.includes("\\r") || parsed.flags.includes("\\n") || parsed.flags.includes("\\w");
        const isBroken = !origDisplay || /Error!/i.test(origDisplay);
        // Also refresh out-of-sync stale REF text when bookmark text changed!
        const isStale = !isNumberOnlySwitch && !parsed.flags.includes("\\p") && origDisplay && expected && origDisplay !== expected && !expected.startsWith(origDisplay);
        if (isBroken || isStale) {
          const sev: Severity = isBroken ? "error" : "warning";
          const applyRefText = canApply("crossref", sev);
          if (applyRefText) {
            updatedDisplay = expected;
            status = "repaired";
            replaceResultRuns(updatedDisplay);
          }
          pushDiag(
            sev,
            "crossref",
            "ECMA-376 §17.16.5.51 (REF)",
            part,
            isBroken
              ? `Cross-reference field '${parsed.raw}' had broken/error display text '${origDisplay || "<empty>"}'.`
              : `Cross-reference field '${parsed.raw}' had stale out-of-sync cached text '${origDisplay}' (target is now '${expected}').`,
            `Updated cached cross-reference display text to '${expected}'.`,
            origDisplay || "<empty>",
            expected,
            applyRefText,
          );
        }
      } else if (parsed.kind === "PAGEREF" && (!origDisplay || /Error!/i.test(origDisplay))) {
        const applyPage = canApply("crossref", "error");
        if (applyPage) {
          updatedDisplay = "1";
          status = "repaired";
          replaceResultRuns("1");
        }
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.45 (PAGEREF)",
          part,
          `PAGEREF field '${parsed.raw}' had error/empty text '${origDisplay || "<empty>"}'.`,
          `Resolved target bookmark '${res.info.name}' and cleared stale error text (live page number computed during two-pass layout).`,
          undefined,
          undefined,
          applyPage,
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
        `Cross-reference field '${parsed.raw}' targets bookmark '${parsed.target}' which could not be matched to any bookmark, heading, or caption.`,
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
    const isInternalOnly = parsed.flags.includes("\\l") && (!parsed.target || parsed.target === parsed.anchor);
    if (isInternalOnly) {
      const bmTarget = parsed.anchor ?? parsed.target;
      const applyHl = canApply("crossref", "error");
      const res = resolveReferenceTarget(bmTarget, origDisplay, applyHl);
      if (res.info) {
        let status: HyperlinkAudit["status"] = "valid";
        if (res.repairedName && res.repairedName !== bmTarget) {
          if (applyHl) {
            rewriteInstrRuns(field.instrRuns, instrRaw.replace(bmTarget, res.repairedName));
            status = "repaired";
          }
          pushDiag("error", "crossref", "ECMA-376 §17.16.5.25 (HYPERLINK \\l)", part, `HYPERLINK \\l field targeted missing bookmark '${bmTarget}'.`, `Rebound field to bookmark '${res.repairedName}'.`, undefined, undefined, applyHl);
        } else if (res.createdOnTarget) {
          if (applyHl) status = "repaired";
          pushDiag("error", "crossref", "ECMA-376 §17.16.5.25 (HYPERLINK \\l)", part, `HYPERLINK \\l field targeted deleted bookmark '${bmTarget}'.`, `Inserted bookmark '${res.info.name}' on matching ${res.createdOnTarget}.`, undefined, undefined, applyHl);
        }
        hyperlinks.push({
          part,
          kind: "field-internal",
          anchor: res.info.name,
          target: `#${res.info.name}`,
          displayText: origDisplay || res.info.text,
          status,
        });
      } else {
        hyperlinks.push({
          part,
          kind: "field-internal",
          anchor: bmTarget,
          target: `#${bmTarget}`,
          displayText: origDisplay || bmTarget,
          status: "unwrapped",
          note: "Target bookmark not found",
        });
      }
    } else if (parsed.target) {
      const sanitized = sanitizeExternalUri(parsed.target);
      const finalUrl = sanitized.uri + (parsed.anchor && parsed.anchor !== parsed.target ? `#${parsed.anchor}` : "");
      let applyUrl = false;
      if (sanitized.changed) {
        applyUrl = canApply("crossref", "error");
        if (applyUrl) {
          rewriteInstrRuns(field.instrRuns, instrRaw.replace(parsed.target, sanitized.uri));
        }
        pushDiag(
          "error",
          "crossref",
          "ECMA-376 §17.16.5.25 (HYPERLINK)",
          part,
          `HYPERLINK field contained malformed URL '${parsed.target}'.`,
          `Repaired URL in field instruction to '${sanitized.uri}'.`,
          parsed.target,
          sanitized.uri,
          applyUrl,
        );
      }
      hyperlinks.push({
        part,
        kind: "field-external",
        target: finalUrl,
        displayText: origDisplay || finalUrl,
        status: sanitized.changed ? (applyUrl ? "repaired" : "unwrapped") : "valid",
      });
    }
  } else if (!hasExplicitFilter && parsed.kind === "TITLE" && coreMeta.title && (!origDisplay || /Error!/i.test(origDisplay))) {
    replaceResultRuns(coreMeta.title);
    markDirty(part);
  } else if (!hasExplicitFilter && parsed.kind === "AUTHOR" && coreMeta.author && (!origDisplay || /Error!/i.test(origDisplay))) {
    replaceResultRuns(coreMeta.author);
    markDirty(part);
  } else if (!hasExplicitFilter && parsed.kind === "SUBJECT" && coreMeta.subject && (!origDisplay || /Error!/i.test(origDisplay))) {
    replaceResultRuns(coreMeta.subject);
    markDirty(part);
  }
  return childrenReplaced;
}
