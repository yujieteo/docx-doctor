import type { BookmarkInfo, OutlineItem, Relationship } from "./types";
import type { MediaFormat, MediaInspection } from "./media";
import { relsPathForPart, resolveOpcTarget, type OpcRepairOutput } from "./opc";
import { inspectImageDimensions, parseFieldInstruction } from "./wml-repair";
import {
  childElements,
  findAll,
  firstChild,
  getAttr,
  getTextContent,
  localName,
  type XmlElement,
} from "./xml";

export interface BorderSpec {
  style: string; // single, double, dashed, dotted, none
  widthPt: number;
  color: string; // #RRGGBB
}

export interface BoxBorders {
  top?: BorderSpec;
  bottom?: BorderSpec;
  left?: BorderSpec;
  right?: BorderSpec;
  insideH?: BorderSpec;
  insideV?: BorderSpec;
}

export interface ResolvedRunStyle {
  fontFamily: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  underline: string | null; // single, double, dotted, dashed, wave
  strike: boolean;
  dstrike: boolean;
  caps: boolean;
  smallCaps: boolean;
  vertAlign: "baseline" | "superscript" | "subscript";
  color: string; // #RRGGBB
  highlight: string | null; // #RRGGBB
  shading: string | null; // #RRGGBB
  vanish: boolean;
}

export interface TabStopSpec {
  posPt: number;
  val: "left" | "center" | "right" | "decimal";
  leader: "none" | "dot" | "hyphen" | "underscore";
}

export interface ResolvedParaStyle {
  styleId?: string;
  headingLevel?: number;
  align: "left" | "center" | "right" | "justify";
  spaceBeforePt: number;
  spaceAfterPt: number;
  lineHeight: number; // multiplier e.g. 1.15
  indentLeftPt: number;
  indentRightPt: number;
  firstLinePt: number; // negative for hanging
  shading: string | null;
  borders: BoxBorders;
  tabStops: TabStopSpec[];
  pageBreakBefore: boolean;
  keepNext: boolean;
  runDefaults: ResolvedRunStyle;
}

export interface DocLink {
  kind: "external" | "internal";
  url?: string;
  anchor?: string;
  fieldKind?: string;
}

export type DocInline =
  | {
      kind: "text";
      text: string;
      style: ResolvedRunStyle;
      link?: DocLink;
      fieldInstr?: string;
      fieldKind?: string;
      fieldTarget?: string;
      commentIds?: string[];
    }
  | {
      kind: "tab";
      style: ResolvedRunStyle;
      link?: DocLink;
    }
  | {
      kind: "break";
      breakType: "line" | "page" | "column";
    }
  | {
      kind: "bookmark";
      edge: "start" | "end";
      id: string;
      name: string;
    }
  | {
      kind: "image";
      mediaPath: string;
      mime: string;
      format: MediaFormat;
      browserRenderable: boolean;
      jpegComponents?: number;
      bytes: Uint8Array;
      widthPt: number;
      heightPt: number;
      alt: string;
      link?: DocLink;
    }
  | {
      kind: "footnoteRef";
      id: string;
      label: string;
      noteType: "footnote" | "endnote";
    }
  | {
      kind: "commentRef";
      id: string;
    }
  | {
      kind: "math";
      text: string;
    };

export interface ParagraphBlock {
  kind: "paragraph";
  style: ResolvedParaStyle;
  listMarker?: string;
  listMarkerStyle?: ResolvedRunStyle;
  inlines: DocInline[];
  sectionBreakAfter?: string;
  anchorId?: string;
}

export interface TableCellModel {
  colSpan: number;
  rowSpan: number;
  skipped: boolean;
  widthPt: number;
  bgColor: string | null;
  borders: BoxBorders;
  vAlign: "top" | "center" | "bottom";
  padTopPt: number;
  padBottomPt: number;
  padLeftPt: number;
  padRightPt: number;
  blocks: DocBlock[];
}

export interface TableRowModel {
  isHeader: boolean;
  cantSplit: boolean;
  cells: TableCellModel[];
}

export interface TableBlock {
  kind: "table";
  colWidthsPt: number[];
  totalWidthPt: number;
  align: "left" | "center" | "right";
  borders: BoxBorders;
  rows: TableRowModel[];
}

export type DocBlock = ParagraphBlock | TableBlock;

export interface DocSection {
  widthPt: number;
  heightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  headerDistPt: number;
  footerDistPt: number;
  breakType: string;
  headerBlocks: DocBlock[];
  footerBlocks: DocBlock[];
  blocks: DocBlock[];
}

export interface NoteModel {
  id: string;
  label: string;
  noteType: "footnote" | "endnote";
  blocks: DocBlock[];
}

export interface CommentModel {
  id: string;
  author: string;
  date: string;
  text: string;
}

export interface DocMetadata {
  title: string;
  author: string;
  subject: string;
  created: string;
  modified: string;
}

export interface DocModel {
  metadata: DocMetadata;
  sections: DocSection[];
  footnotes: NoteModel[];
  endnotes: NoteModel[];
  comments: CommentModel[];
  outline: OutlineItem[];
  bookmarks: Map<string, BookmarkInfo>;
  paragraphCount: number;
  tableCount: number;
}

const HIGHLIGHT_MAP: Record<string, string> = {
  yellow: "#FFF176", green: "#B9F6CA", cyan: "#84FFFF", magenta: "#FF80AB",
  blue: "#82B1FF", red: "#FF8A80", darkBlue: "#1A237E", darkCyan: "#006064",
  darkGreen: "#1B5E20", darkMagenta: "#4A148C", darkRed: "#B71C1C",
  darkYellow: "#F57F17", darkGray: "#757575", lightGray: "#E0E0E0", black: "#000000",
};

const DEFAULT_RUN_STYLE: ResolvedRunStyle = {
  fontFamily: "Calibri, -apple-system, BlinkMacSystemFont, 'Segoe UI', Helvetica, Arial, sans-serif",
  fontSizePt: 11,
  bold: false,
  italic: false,
  underline: null,
  strike: false,
  dstrike: false,
  caps: false,
  smallCaps: false,
  vertAlign: "baseline",
  color: "#111827",
  highlight: null,
  shading: null,
  vanish: false,
};

const DEFAULT_PARA_STYLE: ResolvedParaStyle = {
  align: "left",
  spaceBeforePt: 0,
  spaceAfterPt: 6,
  lineHeight: 1.25,
  indentLeftPt: 0,
  indentRightPt: 0,
  firstLinePt: 0,
  shading: null,
  borders: {},
  tabStops: [],
  pageBreakBefore: false,
  keepNext: false,
  runDefaults: { ...DEFAULT_RUN_STYLE },
};

function twipsToPt(v: string | undefined, fallback = 0): number {
  if (v === undefined) return fallback;
  const n = parseFloat(v);
  return Number.isFinite(n) ? n / 20 : fallback;
}

function parseBoolToggle(el: XmlElement | undefined): boolean | undefined {
  if (!el) return undefined;
  const v = getAttr(el, "w:val");
  if (v === undefined) return true;
  const low = v.toLowerCase();
  return low !== "0" && low !== "false" && low !== "off" && low !== "none";
}

function parseColorVal(val: string | undefined): string | null {
  if (!val) return null;
  const t = val.trim();
  if (!t || t.toLowerCase() === "auto" || t.toLowerCase() === "none") return null;
  if (/^[0-9a-fA-F]{6}$/.test(t)) return "#" + t.toUpperCase();
  if (/^#[0-9a-fA-F]{6}$/.test(t)) return t.toUpperCase();
  return null;
}

function parseBorderEl(el: XmlElement | undefined): BorderSpec | undefined {
  if (!el) return undefined;
  const val = (getAttr(el, "w:val") ?? "none").toLowerCase();
  if (val === "none" || val === "nil") {
    return { style: "none", widthPt: 0, color: "transparent" };
  }
  const szEighths = parseFloat(getAttr(el, "w:sz") ?? "4");
  const widthPt = Number.isFinite(szEighths) ? Math.max(0.5, szEighths / 8) : 0.5;
  const color = parseColorVal(getAttr(el, "w:color")) ?? "#9CA3AF";
  let style = "single";
  if (val === "double") style = "double";
  else if (val.includes("dash")) style = "dashed";
  else if (val.includes("dot")) style = "dotted";
  return { style, widthPt, color };
}

function parseBordersContainer(el: XmlElement | undefined): BoxBorders {
  if (!el) return {};
  const out: BoxBorders = {};
  const t = parseBorderEl(firstChild(el, "top"));
  const b = parseBorderEl(firstChild(el, "bottom"));
  const l = parseBorderEl(firstChild(el, "left") ?? firstChild(el, "start"));
  const r = parseBorderEl(firstChild(el, "right") ?? firstChild(el, "end"));
  const ih = parseBorderEl(firstChild(el, "insideH"));
  const iv = parseBorderEl(firstChild(el, "insideV"));
  if (t) out.top = t;
  if (b) out.bottom = b;
  if (l) out.left = l;
  if (r) out.right = r;
  if (ih) out.insideH = ih;
  if (iv) out.insideV = iv;
  return out;
}

function applyRunProps(base: ResolvedRunStyle, rPr: XmlElement | undefined): ResolvedRunStyle {
  if (!rPr) return { ...base };
  const out: ResolvedRunStyle = { ...base };

  const rFonts = firstChild(rPr, "rFonts");
  if (rFonts) {
    const f = getAttr(rFonts, "w:ascii") ?? getAttr(rFonts, "w:hAnsi") ?? getAttr(rFonts, "w:cs");
    if (f) out.fontFamily = f;
  }
  const sz = firstChild(rPr, "sz");
  if (sz) {
    const hp = parseFloat(getAttr(sz, "w:val") ?? "");
    if (Number.isFinite(hp) && hp > 0) out.fontSizePt = hp / 2;
  }
  const b = parseBoolToggle(firstChild(rPr, "b"));
  if (b !== undefined) out.bold = b;
  const i = parseBoolToggle(firstChild(rPr, "i"));
  if (i !== undefined) out.italic = i;

  const u = firstChild(rPr, "u");
  if (u) {
    const uv = (getAttr(u, "w:val") ?? "single").toLowerCase();
    out.underline = uv === "none" ? null : uv;
  }
  const strike = parseBoolToggle(firstChild(rPr, "strike"));
  if (strike !== undefined) out.strike = strike;
  const dstrike = parseBoolToggle(firstChild(rPr, "dstrike"));
  if (dstrike !== undefined) out.dstrike = dstrike;
  const caps = parseBoolToggle(firstChild(rPr, "caps"));
  if (caps !== undefined) out.caps = caps;
  const sc = parseBoolToggle(firstChild(rPr, "smallCaps"));
  if (sc !== undefined) out.smallCaps = sc;
  const vanish = parseBoolToggle(firstChild(rPr, "vanish"));
  if (vanish !== undefined) out.vanish = vanish;

  const va = firstChild(rPr, "vertAlign");
  if (va) {
    const v = getAttr(va, "w:val");
    if (v === "superscript" || v === "subscript" || v === "baseline") out.vertAlign = v;
  }
  const col = firstChild(rPr, "color");
  if (col) {
    const c = parseColorVal(getAttr(col, "w:val"));
    if (c) out.color = c;
  }
  const hl = firstChild(rPr, "highlight");
  if (hl) {
    const hv = getAttr(hl, "w:val") ?? "";
    out.highlight = HIGHLIGHT_MAP[hv] ?? null;
  }
  const shd = firstChild(rPr, "shd");
  if (shd) {
    const fill = parseColorVal(getAttr(shd, "w:fill"));
    if (fill) out.shading = fill;
  }
  return out;
}

function applyParaProps(base: ResolvedParaStyle, pPr: XmlElement | undefined): ResolvedParaStyle {
  if (!pPr) return { ...base, borders: { ...base.borders }, tabStops: [...base.tabStops], runDefaults: { ...base.runDefaults } };
  const out: ResolvedParaStyle = {
    ...base,
    borders: { ...base.borders },
    tabStops: [...base.tabStops],
    runDefaults: applyRunProps(base.runDefaults, firstChild(pPr, "rPr")),
  };

  const jc = firstChild(pPr, "jc");
  if (jc) {
    const v = (getAttr(jc, "w:val") ?? "").toLowerCase();
    if (v === "center") out.align = "center";
    else if (v === "right" || v === "end") out.align = "right";
    else if (v === "both" || v === "distribute") out.align = "justify";
    else if (v === "left" || v === "start") out.align = "left";
  }

  const sp = firstChild(pPr, "spacing");
  if (sp) {
    const bef = getAttr(sp, "w:before");
    if (bef !== undefined) out.spaceBeforePt = twipsToPt(bef, out.spaceBeforePt);
    const aft = getAttr(sp, "w:after");
    if (aft !== undefined) out.spaceAfterPt = twipsToPt(aft, out.spaceAfterPt);
    const line = parseFloat(getAttr(sp, "w:line") ?? "");
    const rule = (getAttr(sp, "w:lineRule") ?? "auto").toLowerCase();
    if (Number.isFinite(line) && line > 0) {
      if (rule === "auto") out.lineHeight = Math.max(1.0, Math.min(3.0, line / 240));
      else out.lineHeight = Math.max(1.0, Math.min(3.0, (line / 20) / Math.max(8, out.runDefaults.fontSizePt)));
    }
  }

  const ind = firstChild(pPr, "ind");
  if (ind) {
    const l = getAttr(ind, "w:left") ?? getAttr(ind, "w:start");
    if (l !== undefined) out.indentLeftPt = twipsToPt(l, out.indentLeftPt);
    const r = getAttr(ind, "w:right") ?? getAttr(ind, "w:end");
    if (r !== undefined) out.indentRightPt = twipsToPt(r, out.indentRightPt);
    const fl = getAttr(ind, "w:firstLine");
    const hg = getAttr(ind, "w:hanging");
    if (fl !== undefined) out.firstLinePt = twipsToPt(fl, 0);
    else if (hg !== undefined) out.firstLinePt = -twipsToPt(hg, 0);
  }

  const shd = firstChild(pPr, "shd");
  if (shd) {
    const fill = parseColorVal(getAttr(shd, "w:fill"));
    if (fill) out.shading = fill;
  }

  const pBdr = firstChild(pPr, "pBdr");
  if (pBdr) {
    out.borders = { ...out.borders, ...parseBordersContainer(pBdr) };
  }

  const tabsEl = firstChild(pPr, "tabs");
  if (tabsEl) {
    for (const t of childElements(tabsEl, "tab")) {
      const valRaw = (getAttr(t, "w:val") ?? "left").toLowerCase();
      if (valRaw === "clear") continue;
      const posPt = twipsToPt(getAttr(t, "w:pos"), 0);
      if (posPt > 0) {
        const val = valRaw === "right" ? "right" : valRaw === "center" ? "center" : valRaw === "decimal" ? "decimal" : "left";
        const ldrRaw = (getAttr(t, "w:leader") ?? "none").toLowerCase();
        const leader = ldrRaw === "dot" ? "dot" : ldrRaw === "hyphen" ? "hyphen" : ldrRaw === "underscore" ? "underscore" : "none";
        out.tabStops.push({ posPt, val, leader });
      }
    }
    out.tabStops.sort((a, b) => a.posPt - b.posPt);
  }

  if (firstChild(pPr, "pageBreakBefore")) {
    const v = parseBoolToggle(firstChild(pPr, "pageBreakBefore"));
    if (v !== undefined) out.pageBreakBefore = v;
  }
  if (firstChild(pPr, "keepNext")) {
    const v = parseBoolToggle(firstChild(pPr, "keepNext"));
    if (v !== undefined) out.keepNext = v;
  }

  const ol = firstChild(pPr, "outlineLvl");
  if (ol) {
    const v = parseInt(getAttr(ol, "w:val") ?? "", 10);
    if (!Number.isNaN(v) && v >= 0 && v <= 8) out.headingLevel = v + 1;
  }

  return out;
}

function toRoman(num: number): string {
  const table: Array<[number, string]> = [
    [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"],
    [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
  ];
  let n = Math.max(1, Math.min(3999, num));
  let res = "";
  for (const [val, sym] of table) {
    while (n >= val) {
      res += sym;
      n -= val;
    }
  }
  return res;
}

function toAlpha(num: number): string {
  let n = Math.max(1, num);
  let res = "";
  while (n > 0) {
    n--;
    res = String.fromCharCode(65 + (n % 26)) + res;
    n = Math.floor(n / 26);
  }
  return res;
}

function formatNumValue(n: number, fmt: string): string {
  switch (fmt) {
    case "lowerLetter": return toAlpha(n).toLowerCase();
    case "upperLetter": return toAlpha(n);
    case "lowerRoman": return toRoman(n).toLowerCase();
    case "upperRoman": return toRoman(n);
    case "decimalZero": return n < 10 ? `0${n}` : String(n);
    case "bullet": return "•";
    case "none": return "";
    default: return String(n);
  }
}

interface NumLevelDef {
  start: number;
  numFmt: string;
  lvlText: string;
  indentLeftPt: number;
  hangingPt: number;
}

function mimeFromPath(path: string): string {
  const ext = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
  const map: Record<string, string> = {
    png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif",
    bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp",
  };
  return map[ext] ?? "application/octet-stream";
}

function extractMathPlainText(mathEl: XmlElement): string {
  const parts: string[] = [];
  const walk = (el: XmlElement) => {
    const ln = localName(el.name);
    if (ln === "t") {
      parts.push(getTextContent(el));
      return;
    }
    if (ln === "f") {
      const num = firstChild(el, "num");
      const den = firstChild(el, "den");
      parts.push("(");
      if (num) walk(num);
      parts.push(")/(");
      if (den) walk(den);
      parts.push(")");
      return;
    }
    if (ln === "sSup") {
      const e = firstChild(el, "e");
      const sup = firstChild(el, "sup");
      if (e) walk(e);
      parts.push("^");
      if (sup) walk(sup);
      return;
    }
    if (ln === "sSub") {
      const e = firstChild(el, "e");
      const sub = firstChild(el, "sub");
      if (e) walk(e);
      parts.push("_");
      if (sub) walk(sub);
      return;
    }
    if (ln === "rad") {
      const e = firstChild(el, "e");
      parts.push("√(");
      if (e) walk(e);
      parts.push(")");
      return;
    }
    for (const ch of el.children) {
      if (ch.kind === "element") walk(ch);
    }
  };
  walk(mathEl);
  return parts.join("").trim();
}

export function buildDocModel(
  opc: OpcRepairOutput,
  entries: Map<string, Uint8Array>,
  bookmarksList: BookmarkInfo[],
  headingAnchors: Map<XmlElement, string>,
  mediaInfo: Map<string, MediaInspection> = new Map(),
): DocModel {
  // 1. Metadata from docProps/core.xml
  const metadata: DocMetadata = {
    title: "",
    author: "",
    subject: "",
    created: "",
    modified: "",
  };
  const coreDoc = opc.xmlDocs.get("docProps/core.xml");
  if (coreDoc) {
    metadata.title = getTextContent(firstChild(coreDoc, "title") ?? { kind: "element", name: "", attrs: new Map(), children: [] }).trim();
    metadata.author = getTextContent(firstChild(coreDoc, "creator") ?? { kind: "element", name: "", attrs: new Map(), children: [] }).trim();
    metadata.subject = getTextContent(firstChild(coreDoc, "subject") ?? { kind: "element", name: "", attrs: new Map(), children: [] }).trim();
    metadata.created = getTextContent(firstChild(coreDoc, "created") ?? { kind: "element", name: "", attrs: new Map(), children: [] }).trim();
    metadata.modified = getTextContent(firstChild(coreDoc, "modified") ?? { kind: "element", name: "", attrs: new Map(), children: [] }).trim();
  }

  // 2. Parse styles.xml into style cascade resolver
  const stylesDoc = opc.xmlDocs.get("word/styles.xml");
  let docDefaultRun = { ...DEFAULT_RUN_STYLE };
  let docDefaultPara = { ...DEFAULT_PARA_STYLE, runDefaults: { ...DEFAULT_RUN_STYLE } };
  const rawStyles = new Map<string, XmlElement>();
  let defaultParaStyleId: string | undefined;

  if (stylesDoc) {
    const defs = firstChild(stylesDoc, "docDefaults");
    if (defs) {
      const rDef = firstChild(defs, "rPrDefault");
      if (rDef) docDefaultRun = applyRunProps(docDefaultRun, firstChild(rDef, "rPr"));
      docDefaultPara.runDefaults = { ...docDefaultRun };
      const pDef = firstChild(defs, "pPrDefault");
      if (pDef) docDefaultPara = applyParaProps(docDefaultPara, firstChild(pDef, "pPr"));
    }
    for (const st of childElements(stylesDoc, "style")) {
      const sid = getAttr(st, "w:styleId");
      if (!sid) continue;
      rawStyles.set(sid, st);
      if (getAttr(st, "w:type") === "paragraph" && getAttr(st, "w:default") === "1") {
        defaultParaStyleId = sid;
      }
    }
  }

  const paraStyleCache = new Map<string, ResolvedParaStyle>();
  const runStyleCache = new Map<string, ResolvedRunStyle>();

  const resolveParaStyle = (styleId?: string): ResolvedParaStyle => {
    const id = styleId ?? defaultParaStyleId;
    if (!id) return { ...docDefaultPara, borders: { ...docDefaultPara.borders }, tabStops: [...docDefaultPara.tabStops], runDefaults: { ...docDefaultPara.runDefaults } };
    if (paraStyleCache.has(id)) {
      const c = paraStyleCache.get(id)!;
      return { ...c, borders: { ...c.borders }, tabStops: [...c.tabStops], runDefaults: { ...c.runDefaults } };
    }

    // Build inheritance chain (cycle-guarded)
    const chain: XmlElement[] = [];
    const seen = new Set<string>();
    let curId: string | undefined = id;
    while (curId && !seen.has(curId)) {
      seen.add(curId);
      const st = rawStyles.get(curId);
      if (!st) break;
      chain.unshift(st);
      const bo = firstChild(st, "basedOn");
      curId = bo ? getAttr(bo, "w:val") : undefined;
    }

    let resolved: ResolvedParaStyle = {
      ...docDefaultPara,
      borders: { ...docDefaultPara.borders },
      runDefaults: { ...docDefaultPara.runDefaults },
      styleId: id,
    };

    // Built-in heading defaults if styles.xml doesn't define explicit sizes
    const hm = /^heading\s*([1-6])$/i.exec(id);
    if (hm) {
      const lvl = parseInt(hm[1], 10);
      resolved.headingLevel = lvl;
      const sizes = [20, 16, 13.5, 12, 11.5, 11];
      resolved.runDefaults.fontSizePt = sizes[lvl - 1] ?? 11;
      resolved.runDefaults.bold = true;
      resolved.runDefaults.color = lvl <= 2 ? "#1E3A5F" : "#1F2937";
      resolved.spaceBeforePt = lvl === 1 ? 14 : 10;
      resolved.spaceAfterPt = 4;
    }

    for (const st of chain) {
      const nameEl = firstChild(st, "name");
      const sName = nameEl ? (getAttr(nameEl, "w:val") ?? "") : "";
      const nhm = /^heading\s*([1-9])$/i.exec(sName);
      if (nhm) resolved.headingLevel = parseInt(nhm[1], 10);
      resolved = applyParaProps(resolved, firstChild(st, "pPr"));
      resolved.runDefaults = applyRunProps(resolved.runDefaults, firstChild(st, "rPr"));
    }

    paraStyleCache.set(id, resolved);
    return { ...resolved, borders: { ...resolved.borders }, tabStops: [...resolved.tabStops], runDefaults: { ...resolved.runDefaults } };
  };

  const resolveTableStyleBorders = (tblStyleId?: string): BoxBorders => {
    if (!tblStyleId) return {};
    const chain: XmlElement[] = [];
    const seen = new Set<string>();
    let curId: string | undefined = tblStyleId;
    while (curId && !seen.has(curId)) {
      seen.add(curId);
      const st = rawStyles.get(curId);
      if (!st) break;
      chain.unshift(st);
      const bo = firstChild(st, "basedOn");
      curId = bo ? getAttr(bo, "w:val") : undefined;
    }
    let borders: BoxBorders = {};
    for (const st of chain) {
      const tp = firstChild(st, "tblPr");
      const tb = tp ? firstChild(tp, "tblBorders") : undefined;
      if (tb) borders = { ...borders, ...parseBordersContainer(tb) };
    }
    return borders;
  };

  const resolveCharStyle = (base: ResolvedRunStyle, styleId?: string): ResolvedRunStyle => {
    if (!styleId) return { ...base };
    if (styleId.toLowerCase() === "hyperlink" && !rawStyles.has(styleId)) {
      return { ...base, color: "#1D4ED8", underline: "single" };
    }
    if (runStyleCache.has(styleId)) {
      return { ...base, ...runStyleCache.get(styleId)! };
    }
    const chain: XmlElement[] = [];
    const seen = new Set<string>();
    let curId: string | undefined = styleId;
    while (curId && !seen.has(curId)) {
      seen.add(curId);
      const st = rawStyles.get(curId);
      if (!st) break;
      chain.unshift(st);
      const bo = firstChild(st, "basedOn");
      curId = bo ? getAttr(bo, "w:val") : undefined;
    }
    let out = { ...base };
    for (const st of chain) {
      out = applyRunProps(out, firstChild(st, "rPr"));
    }
    return out;
  };

  // 3. Parse numbering.xml
  const abstractLevels = new Map<string, Map<number, NumLevelDef>>();
  const numToAbstract = new Map<string, string>();
  const numCounters = new Map<string, number[]>(); // numId -> counters[0..8]
  const numDoc = opc.xmlDocs.get("word/numbering.xml");
  if (numDoc) {
    for (const an of childElements(numDoc, "abstractNum")) {
      const aid = getAttr(an, "w:abstractNumId");
      if (!aid) continue;
      const lvlMap = new Map<number, NumLevelDef>();
      for (const lvl of childElements(an, "lvl")) {
        const ilvl = parseInt(getAttr(lvl, "w:ilvl") ?? "0", 10);
        const start = parseInt(getAttr(firstChild(lvl, "start") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "1", 10);
        const numFmt = getAttr(firstChild(lvl, "numFmt") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "decimal";
        const lvlText = getAttr(firstChild(lvl, "lvlText") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "%1.";
        const pPr = firstChild(lvl, "pPr");
        const ind = pPr ? firstChild(pPr, "ind") : undefined;
        const indentLeftPt = ind ? twipsToPt(getAttr(ind, "w:left") ?? getAttr(ind, "w:start"), (ilvl + 1) * 24) : (ilvl + 1) * 24;
        const hangingPt = ind ? twipsToPt(getAttr(ind, "w:hanging"), 18) : 18;
        lvlMap.set(ilvl, {
          start: Number.isNaN(start) ? 1 : start,
          numFmt,
          lvlText,
          indentLeftPt,
          hangingPt,
        });
      }
      abstractLevels.set(aid, lvlMap);
    }
    for (const nm of childElements(numDoc, "num")) {
      const nid = getAttr(nm, "w:numId");
      const aidEl = firstChild(nm, "abstractNumId");
      const aid = aidEl ? getAttr(aidEl, "w:val") : undefined;
      if (nid && aid) numToAbstract.set(nid, aid);
    }
  }

  const nextListMarker = (numId: string, ilvl: number): { marker: string; indentLeftPt: number; hangingPt: number } | null => {
    if (numId === "0") return null;
    const aid = numToAbstract.get(numId);
    const lvlMap = aid ? abstractLevels.get(aid) : undefined;
    const def = lvlMap?.get(ilvl) ?? {
      start: 1,
      numFmt: "bullet",
      lvlText: "•",
      indentLeftPt: (ilvl + 1) * 24,
      hangingPt: 18,
    };
    let counters = numCounters.get(numId);
    if (!counters) {
      counters = new Array<number>(9).fill(0);
      numCounters.set(numId, counters);
    }
    if (counters[ilvl] === 0) counters[ilvl] = def.start;
    else counters[ilvl]++;
    // Reset deeper levels
    for (let k = ilvl + 1; k < 9; k++) counters[k] = 0;

    if (def.numFmt === "bullet") {
      const sym = def.lvlText && !/[\uF000-\uF0FF]/.test(def.lvlText) ? def.lvlText : ilvl % 3 === 0 ? "•" : ilvl % 3 === 1 ? "◦" : "▪";
      return { marker: sym, indentLeftPt: def.indentLeftPt, hangingPt: def.hangingPt };
    }
    const text = def.lvlText.replace(/%([1-9])/g, (_m, d: string) => {
      const lvlIdx = parseInt(d, 10) - 1;
      const lvlDef = lvlMap?.get(lvlIdx);
      const val = Math.max(1, counters![lvlIdx] || lvlDef?.start || 1);
      return formatNumValue(val, lvlDef?.numFmt ?? def.numFmt);
    });
    return { marker: text, indentLeftPt: def.indentLeftPt, hangingPt: def.hangingPt };
  };

  // Bookmark map & counters
  const bookmarksMap = new Map<string, BookmarkInfo>();
  for (const bm of bookmarksList) {
    bookmarksMap.set(bm.name, bm);
  }

  const outline: OutlineItem[] = [];
  let paragraphCount = 0;
  let tableCount = 0;
  const footnoteOrder = new Map<string, number>();
  const endnoteOrder = new Map<string, number>();

  // 4. Story parser (shared across main document, headers, footers, footnotes, endnotes)
  const parseParagraph = (p: XmlElement, partPath: string, collectOutline: boolean): ParagraphBlock => {
    paragraphCount++;
    const partRelsPath = relsPathForPart(partPath);
    const partRels = opc.rels.get(partRelsPath) ?? [];
    const relById = new Map<string, Relationship>();
    for (const r of partRels) relById.set(r.id, r);

    const pPr = firstChild(p, "pPr");
    const pStyleId = pPr ? getAttr(firstChild(pPr, "pStyle") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") : undefined;
    let style = resolveParaStyle(pStyleId);
    style = applyParaProps(style, pPr);

    // List numbering
    let listMarker: string | undefined;
    const numPr = pPr ? firstChild(pPr, "numPr") : undefined;
    if (numPr) {
      const nid = getAttr(firstChild(numPr, "numId") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val");
      const ilvl = parseInt(getAttr(firstChild(numPr, "ilvl") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "0", 10);
      if (nid && nid !== "0") {
        const lm = nextListMarker(nid, Number.isNaN(ilvl) ? 0 : Math.max(0, Math.min(8, ilvl)));
        if (lm) {
          listMarker = lm.marker;
          if (style.indentLeftPt === 0) style.indentLeftPt = lm.indentLeftPt;
          if (style.firstLinePt === 0) style.firstLinePt = -lm.hangingPt;
        }
      }
    }

    const inlines: DocInline[] = [];
    const activeComments = new Set<string>();
    interface ActiveField {
      phase: "instr" | "result";
      instr: string;
      link?: DocLink;
      fieldKind?: string;
      fieldTarget?: string;
    }
    const fieldStack: ActiveField[] = [];
    const currentField = (): ActiveField | undefined => fieldStack[fieldStack.length - 1];
    const activeFieldLink = (): DocLink | undefined => {
      for (let k = fieldStack.length - 1; k >= 0; k--) {
        if (fieldStack[k].link) return fieldStack[k].link;
      }
      return undefined;
    };

    const pushImageFromRel = (
      rid: string,
      widthPtIn: number,
      heightPtIn: number,
      alt: string,
      link?: DocLink,
    ) => {
      const rel = relById.get(rid);
      if (!rel || rel.targetMode) return;
      const targetPath = resolveOpcTarget(partRelsPath, rel.target);
      const bytes = entries.get(targetPath);
      if (!bytes) return;
      const insp = mediaInfo.get(targetPath);
      if (insp && !insp.valid) return;
      let widthPt = widthPtIn;
      let heightPt = heightPtIn;
      if (widthPt <= 0 || heightPt <= 0) {
        const dims = insp && insp.width > 0 && insp.height > 0 ? { width: insp.width, height: insp.height } : inspectImageDimensions(bytes);
        widthPt = dims ? dims.width * 0.75 : 180;
        heightPt = dims ? dims.height * 0.75 : 120;
      }
      inlines.push({
        kind: "image",
        mediaPath: targetPath,
        mime: insp?.mime ?? mimeFromPath(targetPath),
        format: insp?.format ?? "unknown",
        browserRenderable: insp ? insp.browserRenderable : true,
        jpegComponents: insp?.jpegComponents,
        bytes,
        widthPt,
        heightPt,
        alt,
        link,
      });
    };

    const processRun = (r: XmlElement, inheritedLink?: DocLink) => {
      const rPr = firstChild(r, "rPr");
      const rStyleId = rPr ? getAttr(firstChild(rPr, "rStyle") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") : undefined;
      let runStyle = resolveCharStyle(style.runDefaults, rStyleId);
      runStyle = applyRunProps(runStyle, rPr);

      const effectiveLink = inheritedLink ?? activeFieldLink();
      if (effectiveLink && runStyle.color === style.runDefaults.color) {
        runStyle = { ...runStyle, color: "#1D4ED8", underline: runStyle.underline ?? "single" };
      }

      for (const ch of r.children) {
        if (ch.kind !== "element") continue;
        const ln = localName(ch.name);

        if (ln === "fldChar") {
          const ft = getAttr(ch, "w:fldCharType");
          if (ft === "begin") {
            fieldStack.push({ phase: "instr", instr: "" });
          } else if (ft === "separate" && fieldStack.length > 0) {
            const top = fieldStack[fieldStack.length - 1];
            top.phase = "result";
            const parsed = parseFieldInstruction(top.instr);
            if (parsed) {
              top.fieldKind = parsed.kind;
              top.fieldTarget = parsed.target;
              if (parsed.kind === "HYPERLINK") {
                if (parsed.flags.includes("\\l") && (!parsed.target || parsed.target === parsed.anchor)) {
                  top.link = { kind: "internal", anchor: parsed.anchor ?? parsed.target, fieldKind: "HYPERLINK" };
                } else if (parsed.target) {
                  const fullUrl = parsed.target + (parsed.anchor && parsed.anchor !== parsed.target ? `#${parsed.anchor}` : "");
                  top.link = { kind: "external", url: fullUrl, fieldKind: "HYPERLINK" };
                }
              } else if ((parsed.kind === "REF" || parsed.kind === "PAGEREF" || parsed.kind === "NOTEREF") && parsed.target) {
                top.link = { kind: "internal", anchor: parsed.target, fieldKind: parsed.kind };
              }
            }
          } else if (ft === "end" && fieldStack.length > 0) {
            fieldStack.pop();
          }
          continue;
        }

        if (ln === "instrText") {
          const top = currentField();
          if (top && top.phase === "instr") {
            top.instr += getTextContent(ch);
          }
          continue;
        }

        const topField = currentField();
        if (topField && topField.phase === "instr") {
          continue;
        }

        const runLink = inheritedLink ?? activeFieldLink();

        if (ln === "t") {
          let txt = getTextContent(ch);
          if (runStyle.caps) txt = txt.toUpperCase();
          if (txt.length > 0) {
            inlines.push({
              kind: "text",
              text: txt,
              style: runStyle,
              link: runLink,
              fieldInstr: topField ? topField.instr.trim() : undefined,
              fieldKind: topField?.fieldKind,
              fieldTarget: topField?.fieldTarget,
              commentIds: activeComments.size > 0 ? Array.from(activeComments) : undefined,
            });
          }
        } else if (ln === "tab") {
          inlines.push({ kind: "tab", style: runStyle, link: runLink });
        } else if (ln === "br" || ln === "cr") {
          const btype = (getAttr(ch, "w:type") ?? "textWrapping").toLowerCase();
          if (btype === "page") inlines.push({ kind: "break", breakType: "page" });
          else if (btype === "column") inlines.push({ kind: "break", breakType: "column" });
          else inlines.push({ kind: "break", breakType: "line" });
        } else if (ln === "noBreakHyphen") {
          inlines.push({ kind: "text", text: "\u2011", style: runStyle, link: runLink });
        } else if (ln === "softHyphen") {
          inlines.push({ kind: "text", text: "\u00AD", style: runStyle, link: runLink });
        } else if (ln === "footnoteReference") {
          const fid = getAttr(ch, "w:id") ?? "";
          if (fid && fid !== "-1" && fid !== "0") {
            if (!footnoteOrder.has(fid)) footnoteOrder.set(fid, footnoteOrder.size + 1);
            inlines.push({ kind: "footnoteRef", id: fid, label: String(footnoteOrder.get(fid)!), noteType: "footnote" });
          }
        } else if (ln === "endnoteReference") {
          const eid = getAttr(ch, "w:id") ?? "";
          if (eid && eid !== "-1" && eid !== "0") {
            if (!endnoteOrder.has(eid)) endnoteOrder.set(eid, endnoteOrder.size + 1);
            inlines.push({ kind: "footnoteRef", id: eid, label: toRoman(endnoteOrder.get(eid)!).toLowerCase(), noteType: "endnote" });
          }
        } else if (ln === "commentReference") {
          const cid = getAttr(ch, "w:id") ?? "";
          if (cid) inlines.push({ kind: "commentRef", id: cid });
        } else if (ln === "pict") {
          // Legacy VML figure (<w:pict><v:shape style="width:...pt;height:...pt"><v:imagedata r:id="..."/>)
          const imgData = findAll(ch, "imagedata")[0];
          const rid = imgData ? getAttr(imgData, "r:id") : undefined;
          if (rid) {
            const shape = findAll(ch, "shape")[0];
            const cssStyle = shape ? (getAttr(shape, "style") ?? "") : "";
            const wm = /width\s*:\s*([\d.]+)\s*(pt|in|px|cm)/i.exec(cssStyle);
            const hm = /height\s*:\s*([\d.]+)\s*(pt|in|px|cm)/i.exec(cssStyle);
            const toPt = (m: RegExpExecArray | null): number => {
              if (!m) return 0;
              const v = parseFloat(m[1]);
              const u = m[2].toLowerCase();
              return u === "in" ? v * 72 : u === "px" ? v * 0.75 : u === "cm" ? v * 28.346 : v;
            };
            const alt = (imgData ? getAttr(imgData, "o:title") : undefined) ?? "VML Figure";
            pushImageFromRel(rid, toPt(wm), toPt(hm), alt, runLink);
          }
        } else if (ln === "drawing") {
          const blip = findAll(ch, "blip")[0];
          const embed = blip ? getAttr(blip, "r:embed") : undefined;
          if (embed) {
            const ext = findAll(ch, "extent")[0];
            const cx = parseInt(ext ? (getAttr(ext, "cx") ?? "0") : "0", 10);
            const cy = parseInt(ext ? (getAttr(ext, "cy") ?? "0") : "0", 10);
            const docPr = findAll(ch, "docPr")[0];
            const alt = (docPr ? getAttr(docPr, "descr") ?? getAttr(docPr, "name") : undefined) ?? "Figure";
            pushImageFromRel(embed, cx > 0 ? cx / 12700 : 0, cy > 0 ? cy / 12700 : 0, alt, runLink);
          } else {
            const txbx = findAll(ch, "txbxContent")[0];
            if (txbx) {
              const boxText = getTextContent(txbx).trim();
              if (boxText) {
                inlines.push({
                  kind: "text",
                  text: boxText,
                  style: { ...runStyle, shading: runStyle.shading ?? "#F8FAFC" },
                  link: runLink,
                });
              }
            }
          }
        }
      }
    };

    const walkParaChildren = (node: XmlElement, inheritedLink?: DocLink) => {
      for (const ch of node.children) {
        if (ch.kind !== "element") continue;
        const ln = localName(ch.name);
        if (ln === "pPr") continue;
        if (ln === "r") {
          processRun(ch, inheritedLink);
        } else if (ln === "hyperlink") {
          const rid = getAttr(ch, "r:id");
          const anchor = getAttr(ch, "w:anchor");
          let link: DocLink | undefined;
          if (rid && relById.has(rid)) {
            const rel = relById.get(rid)!;
            link = { kind: "external", url: rel.target + (anchor ? `#${anchor}` : "") };
          } else if (anchor) {
            link = { kind: "internal", anchor };
          }
          walkParaChildren(ch, link);
        } else if (ln === "fldSimple") {
          const instr = (getAttr(ch, "w:instr") ?? "").trim();
          const parsed = parseFieldInstruction(instr);
          let link: DocLink | undefined = inheritedLink;
          if (parsed) {
            if (parsed.kind === "HYPERLINK") {
              link = parsed.flags.includes("\\l") && (!parsed.target || parsed.target === parsed.anchor)
                ? { kind: "internal", anchor: parsed.anchor ?? parsed.target, fieldKind: "HYPERLINK" }
                : { kind: "external", url: parsed.target, fieldKind: "HYPERLINK" };
            } else if ((parsed.kind === "REF" || parsed.kind === "PAGEREF" || parsed.kind === "NOTEREF") && parsed.target) {
              link = { kind: "internal", anchor: parsed.target, fieldKind: parsed.kind };
            }
          }
          fieldStack.push({ phase: "result", instr, link, fieldKind: parsed?.kind, fieldTarget: parsed?.target });
          walkParaChildren(ch, link);
          fieldStack.pop();
        } else if (ln === "bookmarkStart") {
          const id = getAttr(ch, "w:id") ?? "";
          const name = getAttr(ch, "w:name") ?? "";
          if (name && name !== "_GoBack") {
            inlines.push({ kind: "bookmark", edge: "start", id, name });
          }
        } else if (ln === "bookmarkEnd") {
          const id = getAttr(ch, "w:id") ?? "";
          inlines.push({ kind: "bookmark", edge: "end", id, name: "" });
        } else if (ln === "commentRangeStart") {
          const cid = getAttr(ch, "w:id");
          if (cid) activeComments.add(cid);
        } else if (ln === "commentRangeEnd") {
          const cid = getAttr(ch, "w:id");
          if (cid) activeComments.delete(cid);
        } else if (ln === "ins" || ln === "smartTag" || ln === "sdtContent") {
          walkParaChildren(ch, inheritedLink);
        } else if (ln === "sdt") {
          const sc = firstChild(ch, "sdtContent");
          if (sc) walkParaChildren(sc, inheritedLink);
        } else if (ln === "oMath" || ln === "oMathPara") {
          const txt = extractMathPlainText(ch);
          if (txt) inlines.push({ kind: "math", text: txt });
        } else if (ln === "AlternateContent") {
          // Prefer modern DrawingML in mc:Choice when it contains usable drawings/runs; fall back to mc:Fallback
          const choice = firstChild(ch, "Choice");
          const fallback = firstChild(ch, "Fallback");
          if (choice && (findAll(choice, "drawing").length > 0 || findAll(choice, "r").length > 0)) {
            walkParaChildren(choice, inheritedLink);
          } else if (fallback) {
            walkParaChildren(fallback, inheritedLink);
          } else if (choice) {
            walkParaChildren(choice, inheritedLink);
          }
        }
      }
    };

    walkParaChildren(p);

    // Register heading in Outline
    let anchorId = headingAnchors.get(p);
    if (collectOutline && style.headingLevel) {
      const headingText = inlines
        .filter((i): i is Extract<DocInline, { kind: "text" }> => i.kind === "text")
        .map((i) => i.text)
        .join("")
        .trim();
      if (headingText) {
        if (!anchorId) {
          anchorId = `heading-${outline.length + 1}`;
        }
        outline.push({ level: style.headingLevel, text: headingText, anchorId });
      }
    }

    return {
      kind: "paragraph",
      style,
      listMarker,
      inlines,
      anchorId,
    };
  };

  const parseTable = (tbl: XmlElement, partPath: string, collectOutline: boolean): TableBlock => {
    tableCount++;
    const tblPr = firstChild(tbl, "tblPr");
    const tblStyleEl = tblPr ? firstChild(tblPr, "tblStyle") : undefined;
    const styleBorders = resolveTableStyleBorders(tblStyleEl ? getAttr(tblStyleEl, "w:val") : undefined);
    const directBorders = parseBordersContainer(tblPr ? firstChild(tblPr, "tblBorders") : undefined);
    const tblBorders: BoxBorders = { ...styleBorders, ...directBorders };
    const tblJc = tblPr ? getAttr(firstChild(tblPr, "jc") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") : undefined;
    const align: "left" | "center" | "right" = tblJc === "center" ? "center" : tblJc === "right" ? "right" : "left";

    // Default table borders if none specified (so borders render cleanly when styled)
    const defaultCellPad = { top: 4, bottom: 4, left: 6, right: 6 };
    const tblCellMar = tblPr ? firstChild(tblPr, "tblCellMar") : undefined;
    if (tblCellMar) {
      const t = firstChild(tblCellMar, "top");
      const b = firstChild(tblCellMar, "bottom");
      const l = firstChild(tblCellMar, "left") ?? firstChild(tblCellMar, "start");
      const r = firstChild(tblCellMar, "right") ?? firstChild(tblCellMar, "end");
      if (t) defaultCellPad.top = twipsToPt(getAttr(t, "w:w"), 4);
      if (b) defaultCellPad.bottom = twipsToPt(getAttr(b, "w:w"), 4);
      if (l) defaultCellPad.left = twipsToPt(getAttr(l, "w:w"), 6);
      if (r) defaultCellPad.right = twipsToPt(getAttr(r, "w:w"), 6);
    }

    const grid = firstChild(tbl, "tblGrid");
    const colWidthsPt: number[] = [];
    if (grid) {
      for (const gc of childElements(grid, "gridCol")) {
        colWidthsPt.push(Math.max(24, twipsToPt(getAttr(gc, "w:w"), 90)));
      }
    }

    const trEls = childElements(tbl, "tr");
    const rows: TableRowModel[] = [];

    // Build grid tracker to resolve vMerge rowSpans accurately!
    const vMergeOrigin = new Map<number, TableCellModel>(); // colIdx -> originating cell

    for (const tr of trEls) {
      const trPr = firstChild(tr, "trPr");
      const isHeader = !!trPr && !!firstChild(trPr, "tblHeader");
      const cantSplit = !!trPr && !!firstChild(trPr, "cantSplit");
      const gridBefore = Math.max(0, parseInt(getAttr(firstChild(trPr ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "gridBefore") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "0", 10) || 0);
      const gridAfter = Math.max(0, parseInt(getAttr(firstChild(trPr ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "gridAfter") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "0", 10) || 0);
      const rowCells: TableCellModel[] = [];
      let colIdx = 0;

      const makeSpacerCell = (span: number, startCol: number): TableCellModel => {
        let w = 0;
        for (let k = 0; k < span; k++) w += colWidthsPt[startCol + k] ?? 60;
        return {
          colSpan: span,
          rowSpan: 1,
          skipped: false,
          widthPt: w,
          bgColor: null,
          borders: {
            top: { style: "none", widthPt: 0, color: "transparent" },
            bottom: { style: "none", widthPt: 0, color: "transparent" },
            left: { style: "none", widthPt: 0, color: "transparent" },
            right: { style: "none", widthPt: 0, color: "transparent" },
          },
          vAlign: "top",
          padTopPt: 0,
          padBottomPt: 0,
          padLeftPt: 0,
          padRightPt: 0,
          blocks: [],
        };
      };

      if (gridBefore > 0) {
        rowCells.push(makeSpacerCell(gridBefore, colIdx));
        colIdx += gridBefore;
      }

      for (const tc of childElements(tr, "tc")) {
        const tcPr = firstChild(tc, "tcPr");
        const gs = tcPr ? firstChild(tcPr, "gridSpan") : undefined;
        const colSpan = Math.max(1, parseInt(gs ? (getAttr(gs, "w:val") ?? "1") : "1", 10) || 1);
        const vm = tcPr ? firstChild(tcPr, "vMerge") : undefined;
        const vmVal = vm ? (getAttr(vm, "w:val") ?? "continue").toLowerCase() : null;

        let widthPt = 0;
        for (let k = 0; k < colSpan; k++) {
          widthPt += colWidthsPt[colIdx + k] ?? 90;
        }
        const tcW = tcPr ? firstChild(tcPr, "tcW") : undefined;
        if (tcW) {
          const tcWType = getAttr(tcW, "w:type");
          if (tcWType === "pct") {
            const pctVal = parseFloat(getAttr(tcW, "w:w") ?? "0");
            if (pctVal > 0 && pctVal <= 5000) {
              const refTotal = colWidthsPt.reduce((a, b) => a + b, 0) || 468;
              widthPt = (pctVal / 5000) * refTotal;
            }
          } else if (tcWType !== "auto") {
            const explicit = twipsToPt(getAttr(tcW, "w:w"), 0);
            if (explicit > 0) widthPt = explicit;
          }
        }

        const shd = tcPr ? firstChild(tcPr, "shd") : undefined;
        const bgColor = shd ? parseColorVal(getAttr(shd, "w:fill")) : null;
        const tcBorders = parseBordersContainer(tcPr ? firstChild(tcPr, "tcBorders") : undefined);
        const vAlignEl = tcPr ? firstChild(tcPr, "vAlign") : undefined;
        const vAlignRaw = vAlignEl ? (getAttr(vAlignEl, "w:val") ?? "top").toLowerCase() : "top";
        const vAlign: "top" | "center" | "bottom" = vAlignRaw === "center" ? "center" : vAlignRaw === "bottom" ? "bottom" : "top";

        const blocks: DocBlock[] = [];
        for (const ch of tc.children) {
          if (ch.kind !== "element") continue;
          const ln = localName(ch.name);
          if (ln === "p") blocks.push(parseParagraph(ch, partPath, collectOutline));
          else if (ln === "tbl") blocks.push(parseTable(ch, partPath, collectOutline));
        }

        const cell: TableCellModel = {
          colSpan,
          rowSpan: 1,
          skipped: false,
          widthPt,
          bgColor,
          borders: tcBorders,
          vAlign,
          padTopPt: defaultCellPad.top,
          padBottomPt: defaultCellPad.bottom,
          padLeftPt: defaultCellPad.left,
          padRightPt: defaultCellPad.right,
          blocks,
        };

        if (vm && vmVal !== "restart") {
          const origin = vMergeOrigin.get(colIdx);
          if (origin) {
            origin.rowSpan++;
            cell.skipped = true;
          }
        } else if (vm && vmVal === "restart") {
          for (let k = 0; k < colSpan; k++) vMergeOrigin.set(colIdx + k, cell);
        } else {
          for (let k = 0; k < colSpan; k++) vMergeOrigin.delete(colIdx + k);
        }

        rowCells.push(cell);
        colIdx += colSpan;
      }

      if (gridAfter > 0) {
        rowCells.push(makeSpacerCell(gridAfter, colIdx));
        colIdx += gridAfter;
      }

      rows.push({ isHeader, cantSplit, cells: rowCells });
    }

    const totalWidthPt = colWidthsPt.reduce((a, b) => a + b, 0) || 468;
    return { kind: "table", colWidthsPt, totalWidthPt, align, borders: tblBorders, rows };
  };

  const parseBlocksFromContainer = (container: XmlElement, partPath: string, collectOutline: boolean): DocBlock[] => {
    const blocks: DocBlock[] = [];
    for (const ch of container.children) {
      if (ch.kind !== "element") continue;
      const ln = localName(ch.name);
      if (ln === "p") blocks.push(parseParagraph(ch, partPath, collectOutline));
      else if (ln === "tbl") blocks.push(parseTable(ch, partPath, collectOutline));
      else if (ln === "sdt") {
        const sc = firstChild(ch, "sdtContent");
        if (sc) blocks.push(...parseBlocksFromContainer(sc, partPath, collectOutline));
      }
    }
    return blocks;
  };

  // 5. Split main body into Sections using <w:sectPr>
  const mainDoc = opc.xmlDocs.get(opc.mainDocumentPath);
  const mainBody = mainDoc ? firstChild(mainDoc, "body") : undefined;
  const mainRelsPath = relsPathForPart(opc.mainDocumentPath);
  const mainRels = opc.rels.get(mainRelsPath) ?? [];
  const mainRelById = new Map<string, Relationship>();
  for (const r of mainRels) mainRelById.set(r.id, r);

  const buildSectionFromSectPr = (sectPr: XmlElement | undefined, blocks: DocBlock[]): DocSection => {
    let widthPt = 612; // 8.5 in US Letter
    let heightPt = 792; // 11 in
    let marginTopPt = 72;
    let marginBottomPt = 72;
    let marginLeftPt = 72;
    let marginRightPt = 72;
    let headerDistPt = 36;
    let footerDistPt = 36;
    let breakType = "nextPage";
    let headerBlocks: DocBlock[] = [];
    let footerBlocks: DocBlock[] = [];

    if (sectPr) {
      const pgSz = firstChild(sectPr, "pgSz");
      if (pgSz) {
        widthPt = twipsToPt(getAttr(pgSz, "w:w"), 612);
        heightPt = twipsToPt(getAttr(pgSz, "w:h"), 792);
      }
      const pgMar = firstChild(sectPr, "pgMar");
      if (pgMar) {
        marginTopPt = twipsToPt(getAttr(pgMar, "w:top"), 72);
        marginBottomPt = twipsToPt(getAttr(pgMar, "w:bottom"), 72);
        marginLeftPt = twipsToPt(getAttr(pgMar, "w:left"), 72);
        marginRightPt = twipsToPt(getAttr(pgMar, "w:right"), 72);
        headerDistPt = twipsToPt(getAttr(pgMar, "w:header"), 36);
        footerDistPt = twipsToPt(getAttr(pgMar, "w:footer"), 36);
      }
      const typeEl = firstChild(sectPr, "type");
      if (typeEl) breakType = getAttr(typeEl, "w:val") ?? "nextPage";

      const hdrRefs = childElements(sectPr, "headerReference");
      const defaultHdr = hdrRefs.find((h) => getAttr(h, "w:type") === "default") ?? hdrRefs[0];
      if (defaultHdr) {
        const rid = getAttr(defaultHdr, "r:id");
        const rel = rid ? mainRelById.get(rid) : undefined;
        if (rel && !rel.targetMode) {
          const hp = resolveOpcTarget(mainRelsPath, rel.target);
          const hDoc = opc.xmlDocs.get(hp);
          if (hDoc) headerBlocks = parseBlocksFromContainer(hDoc, hp, false);
        }
      }

      const ftrRefs = childElements(sectPr, "footerReference");
      const defaultFtr = ftrRefs.find((f) => getAttr(f, "w:type") === "default") ?? ftrRefs[0];
      if (defaultFtr) {
        const rid = getAttr(defaultFtr, "r:id");
        const rel = rid ? mainRelById.get(rid) : undefined;
        if (rel && !rel.targetMode) {
          const fp = resolveOpcTarget(mainRelsPath, rel.target);
          const fDoc = opc.xmlDocs.get(fp);
          if (fDoc) footerBlocks = parseBlocksFromContainer(fDoc, fp, false);
        }
      }
    }

    return {
      widthPt,
      heightPt,
      marginTopPt,
      marginBottomPt,
      marginLeftPt,
      marginRightPt,
      headerDistPt,
      footerDistPt,
      breakType,
      headerBlocks,
      footerBlocks,
      blocks,
    };
  };

  const sections: DocSection[] = [];
  if (mainBody) {
    let curBlocks: DocBlock[] = [];
    let finalSectPr: XmlElement | undefined;

    for (const ch of mainBody.children) {
      if (ch.kind !== "element") continue;
      const ln = localName(ch.name);
      if (ln === "sectPr") {
        finalSectPr = ch;
      } else if (ln === "p") {
        const pb = parseParagraph(ch, opc.mainDocumentPath, true);
        const pPr = firstChild(ch, "pPr");
        const pSect = pPr ? firstChild(pPr, "sectPr") : undefined;
        if (pSect) {
          const bt = getAttr(firstChild(pSect, "type") ?? { kind: "element", name: "", attrs: new Map(), children: [] }, "w:val") ?? "nextPage";
          pb.sectionBreakAfter = bt;
          curBlocks.push(pb);
          sections.push(buildSectionFromSectPr(pSect, curBlocks));
          curBlocks = [];
        } else {
          curBlocks.push(pb);
        }
      } else if (ln === "tbl") {
        curBlocks.push(parseTable(ch, opc.mainDocumentPath, true));
      } else if (ln === "sdt") {
        const sc = firstChild(ch, "sdtContent");
        if (sc) curBlocks.push(...parseBlocksFromContainer(sc, opc.mainDocumentPath, true));
      }
    }

    if (curBlocks.length > 0 || sections.length === 0) {
      sections.push(buildSectionFromSectPr(finalSectPr, curBlocks));
    }
  }

  // 6. Parse Footnotes, Endnotes, Comments
  const footnotes: NoteModel[] = [];
  const fnDoc = opc.xmlDocs.get("word/footnotes.xml");
  if (fnDoc) {
    for (const fn of childElements(fnDoc, "footnote")) {
      const id = getAttr(fn, "w:id") ?? "";
      if (!id || id === "-1" || id === "0") continue;
      const label = String(footnoteOrder.get(id) ?? id);
      footnotes.push({ id, label, noteType: "footnote", blocks: parseBlocksFromContainer(fn, "word/footnotes.xml", false) });
    }
  }

  const endnotes: NoteModel[] = [];
  const enDoc = opc.xmlDocs.get("word/endnotes.xml");
  if (enDoc) {
    for (const en of childElements(enDoc, "endnote")) {
      const id = getAttr(en, "w:id") ?? "";
      if (!id || id === "-1" || id === "0") continue;
      const label = toRoman(endnoteOrder.get(id) ?? (parseInt(id, 10) || 1)).toLowerCase();
      endnotes.push({ id, label, noteType: "endnote", blocks: parseBlocksFromContainer(en, "word/endnotes.xml", false) });
    }
  }

  const comments: CommentModel[] = [];
  const cmDoc = opc.xmlDocs.get("word/comments.xml");
  if (cmDoc) {
    for (const cm of childElements(cmDoc, "comment")) {
      const id = getAttr(cm, "w:id") ?? "";
      const author = getAttr(cm, "w:author") ?? "Unknown";
      const date = getAttr(cm, "w:date") ?? "";
      const text = getTextContent(cm).trim();
      if (id) comments.push({ id, author, date, text });
    }
  }

  return {
    metadata,
    sections,
    footnotes,
    endnotes,
    comments,
    outline,
    bookmarks: bookmarksMap,
    paragraphCount,
    tableCount,
  };
}
