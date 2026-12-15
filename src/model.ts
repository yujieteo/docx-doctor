import type { BookmarkInfo, OutlineItem, Relationship } from "./types";
import type { MediaFormat, MediaInspection } from "./media";
import { REL_TYPES, relsPathForPart, resolveOpcTarget, safeDecodeOpcPath, type OpcRepairOutput } from "./opc";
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
  underlineColor?: string | null;
  strike: boolean;
  dstrike: boolean;
  caps: boolean;
  smallCaps: boolean;
  vertAlign: "baseline" | "superscript" | "subscript";
  color: string; // #RRGGBB
  highlight: string | null; // #RRGGBB
  shading: string | null; // #RRGGBB
  vanish: boolean;
  letterSpacingPt?: number;
  charScalePct?: number;
  positionPt?: number;
}

export interface TabStopSpec {
  posPt: number;
  val: "left" | "center" | "right" | "decimal";
  leader: "none" | "dot" | "hyphen" | "underscore";
}

export interface ResolvedParaStyle {
  styleId?: string;
  headingLevel?: number;
  numId?: string;
  numIlvl?: number;
  align: "left" | "center" | "right" | "justify";
  spaceBeforePt: number;
  spaceAfterPt: number;
  lineHeight: number; // multiplier e.g. 1.15
  lineRule: "auto" | "exact" | "atLeast";
  lineValPt: number; // pt value when lineRule is exact or atLeast
  indentLeftPt: number;
  indentRightPt: number;
  firstLinePt: number; // negative for hanging
  shading: string | null;
  borders: BoxBorders;
  tabStops: TabStopSpec[];
  pageBreakBefore: boolean;
  keepNext: boolean;
  keepLines: boolean;
  widowControl: boolean;
  contextualSpacing: boolean;
  runDefaults: ResolvedRunStyle;
}

export interface ImageCropSpec {
  left: number;   // 0..1 fraction
  top: number;    // 0..1 fraction
  right: number;  // 0..1 fraction
  bottom: number; // 0..1 fraction
}

export interface AnchorSpec {
  behindDoc: boolean;
  wrap: "inline" | "topAndBottom" | "square" | "tight" | "none";
  posHRel: "page" | "margin" | "column";
  posHAlign?: "left" | "center" | "right";
  posHOffsetPt?: number;
  posVRel: "page" | "margin" | "paragraph" | "line";
  posVAlign?: "top" | "center" | "bottom";
  posVOffsetPt?: number;
  distLPt: number;
  distRPt: number;
  distTPt: number;
  distBPt: number;
}

export interface ChartSeriesModel {
  name: string;
  values: number[];
  color: string;
}

export interface ChartModel {
  chartType: "bar" | "column" | "line" | "pie" | "area";
  title: string;
  categories: string[];
  series: ChartSeriesModel[];
  widthPt: number;
  heightPt: number;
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
      crop?: ImageCropSpec;
      anchor?: AnchorSpec;
      rotationDeg?: number;
    }
  | {
      kind: "chart";
      chart: ChartModel;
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
  heightPt?: number;
  heightRule?: "auto" | "exact" | "atLeast";
  cells: TableCellModel[];
}

export interface TableBlock {
  kind: "table";
  colWidthsPt: number[];
  totalWidthPt: number;
  tableWidthPt?: number;
  tableWidthPct?: number; // 0..100
  indentLeftPt: number;
  align: "left" | "center" | "right";
  borders: BoxBorders;
  hasExplicitBorders: boolean;
  isBorderless: boolean;
  isTextBox?: boolean;
  roundedPt?: number;
  rows: TableRowModel[];
}

export type DocBlock = ParagraphBlock | TableBlock;

export interface SectionColumns {
  count: number;
  spacePt: number;
  widthsPt?: number[];
  sep: boolean;
}

export interface PageBordersSpec extends BoxBorders {
  offsetFrom: "page" | "text";
  spacePt: number;
}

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
  columns: SectionColumns;
  titlePg: boolean;
  pgNumStart?: number;
  pgNumFmt?: string;
  pageBorders?: PageBordersSpec;
  headerBlocks: DocBlock[];
  footerBlocks: DocBlock[];
  firstHeaderBlocks: DocBlock[];
  firstFooterBlocks: DocBlock[];
  evenHeaderBlocks: DocBlock[];
  evenFooterBlocks: DocBlock[];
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
  defaultTabStopPt: number;
  evenAndOddHeaders: boolean;
  pageBackgroundColor: string | null;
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
  lineHeight: 1.15,
  lineRule: "auto",
  lineValPt: 0,
  indentLeftPt: 0,
  indentRightPt: 0,
  firstLinePt: 0,
  shading: null,
  borders: {},
  tabStops: [],
  pageBreakBefore: false,
  keepNext: false,
  keepLines: false,
  widowControl: true,
  contextualSpacing: false,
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

interface ThemeContext {
  colors: Map<string, string>; // slot name (lowercase) -> #RRGGBB
  majorFont: string;
  minorFont: string;
}

const DEFAULT_THEME_COLORS: Record<string, string> = {
  dk1: "#000000",
  lt1: "#FFFFFF",
  dk2: "#44546A",
  lt2: "#E7E6E6",
  accent1: "#4472C4",
  accent2: "#ED7D31",
  accent3: "#A5A5A5",
  accent4: "#FFC000",
  accent5: "#5B9BD5",
  accent6: "#70AD47",
  hlink: "#0563C1",
  folhlink: "#954F72",
};

const THEME_COLOR_ALIASES: Record<string, string> = {
  dark1: "dk1",
  text1: "dk1",
  light1: "lt1",
  background1: "lt1",
  dark2: "dk2",
  text2: "dk2",
  light2: "lt2",
  background2: "lt2",
  hyperlink: "hlink",
  followedhyperlink: "folhlink",
};

function parseThemeXml(themeDoc: XmlElement | undefined): ThemeContext {
  const colors = new Map<string, string>(Object.entries(DEFAULT_THEME_COLORS));
  let majorFont = "Calibri Light";
  let minorFont = "Calibri";

  if (themeDoc) {
    const clrScheme = findAll(themeDoc, "clrScheme")[0];
    if (clrScheme) {
      for (const slot of clrScheme.children) {
        if (slot.kind !== "element") continue;
        const slotKey = slot.ln.toLowerCase();
        const srgb = firstChild(slot, "srgbClr");
        const sys = firstChild(slot, "sysClr");
        let hex: string | null = null;
        if (srgb) {
          hex = parseColorVal(getAttr(srgb, "val"));
        } else if (sys) {
          hex = parseColorVal(getAttr(sys, "lastClr"));
          if (!hex) {
            const sv = (getAttr(sys, "val") ?? "").toLowerCase();
            if (sv === "windowtext") hex = "#000000";
            else if (sv === "window") hex = "#FFFFFF";
          }
        }
        if (hex) colors.set(slotKey, hex);
      }
    }
    const fontScheme = findAll(themeDoc, "fontScheme")[0];
    if (fontScheme) {
      const maj = firstChild(fontScheme, "majorFont");
      const min = firstChild(fontScheme, "minorFont");
      const majLat = maj ? firstChild(maj, "latin") : undefined;
      const minLat = min ? firstChild(min, "latin") : undefined;
      const mf = majLat ? getAttr(majLat, "typeface") : undefined;
      const mnf = minLat ? getAttr(minLat, "typeface") : undefined;
      if (mf && mf.trim()) majorFont = mf.trim();
      if (mnf && mnf.trim()) minorFont = mnf.trim();
    }
  }
  return { colors, majorFont, minorFont };
}

function applyThemeTintShade(hex: string, tintHex?: string, shadeHex?: string): string {
  const r0 = parseInt(hex.slice(1, 3), 16);
  const g0 = parseInt(hex.slice(3, 5), 16);
  const b0 = parseInt(hex.slice(5, 7), 16);
  if (Number.isNaN(r0) || Number.isNaN(g0) || Number.isNaN(b0)) return hex;
  let r = r0;
  let g = g0;
  let b = b0;
  if (tintHex && /^[0-9a-fA-F]{1,2}$/.test(tintHex.trim())) {
    const t = parseInt(tintHex.trim(), 16) / 255;
    r = Math.round(r * t + 255 * (1 - t));
    g = Math.round(g * t + 255 * (1 - t));
    b = Math.round(b * t + 255 * (1 - t));
  }
  if (shadeHex && /^[0-9a-fA-F]{1,2}$/.test(shadeHex.trim())) {
    const s = parseInt(shadeHex.trim(), 16) / 255;
    r = Math.round(r * s);
    g = Math.round(g * s);
    b = Math.round(b * s);
  }
  const toHex = (v: number) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, "0").toUpperCase();
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}

function resolveThemeColor(
  theme: ThemeContext,
  themeColorName: string | undefined,
  tintHex?: string,
  shadeHex?: string,
): string | null {
  if (!themeColorName) return null;
  const raw = themeColorName.trim().toLowerCase();
  if (!raw || raw === "none") return null;
  const key = THEME_COLOR_ALIASES[raw] ?? raw;
  const base = theme.colors.get(key);
  if (!base) return null;
  return applyThemeTintShade(base, tintHex, shadeHex);
}

function resolveColorFromEl(el: XmlElement | undefined, theme: ThemeContext): string | null {
  if (!el) return null;
  const explicit = parseColorVal(getAttr(el, "w:val"));
  if (explicit) return explicit;
  return resolveThemeColor(
    theme,
    getAttr(el, "w:themeColor"),
    getAttr(el, "w:themeTint"),
    getAttr(el, "w:themeShade"),
  );
}

function blendHexColors(fgHex: string, bgHex: string, fgWeight: number): string {
  const fr = parseInt(fgHex.slice(1, 3), 16);
  const fg = parseInt(fgHex.slice(3, 5), 16);
  const fb = parseInt(fgHex.slice(5, 7), 16);
  const br = parseInt(bgHex.slice(1, 3), 16);
  const bg = parseInt(bgHex.slice(3, 5), 16);
  const bb = parseInt(bgHex.slice(5, 7), 16);
  const w = Math.max(0, Math.min(1, fgWeight));
  const toHex = (v: number) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, "0").toUpperCase();
  return `#${toHex(fr * w + br * (1 - w))}${toHex(fg * w + bg * (1 - w))}${toHex(fb * w + bb * (1 - w))}`;
}

function resolveShdColor(shd: XmlElement | undefined, theme: ThemeContext): string | null {
  if (!shd) return null;
  const val = (getAttr(shd, "w:val") ?? "clear").toLowerCase();
  if (val === "nil") return null;
  const fill =
    parseColorVal(getAttr(shd, "w:fill")) ??
    resolveThemeColor(theme, getAttr(shd, "w:themeFill"), getAttr(shd, "w:themeFillTint"), getAttr(shd, "w:themeFillShade"));
  const patColor =
    parseColorVal(getAttr(shd, "w:color")) ??
    resolveThemeColor(theme, getAttr(shd, "w:themeColor"), getAttr(shd, "w:themeTint"), getAttr(shd, "w:themeShade"));
  if (val === "solid") return patColor ?? fill;
  const pctMatch = /^pct(\d{1,2})$/.exec(val);
  if (pctMatch && (patColor || fill)) {
    const pct = parseInt(pctMatch[1], 10) / 100;
    return blendHexColors(patColor ?? "#000000", fill ?? "#FFFFFF", pct);
  }
  return fill;
}

function parseColorVal(val: string | undefined): string | null {
  if (!val) return null;
  const t = val.trim();
  if (!t || t.toLowerCase() === "auto" || t.toLowerCase() === "none") return null;
  if (/^[0-9a-fA-F]{6}$/.test(t)) return "#" + t.toUpperCase();
  if (/^#[0-9a-fA-F]{6}$/.test(t)) return t.toUpperCase();
  return null;
}

function parseBorderEl(el: XmlElement | undefined, theme?: ThemeContext): BorderSpec | undefined {
  if (!el) return undefined;
  const val = (getAttr(el, "w:val") ?? "none").toLowerCase();
  if (val === "none" || val === "nil") {
    return { style: "none", widthPt: 0, color: "transparent" };
  }
  const szEighths = parseFloat(getAttr(el, "w:sz") ?? "4");
  const widthPt = Number.isFinite(szEighths) ? Math.max(0.5, szEighths / 8) : 0.5;
  const color =
    parseColorVal(getAttr(el, "w:color")) ??
    (theme ? resolveThemeColor(theme, getAttr(el, "w:themeColor"), getAttr(el, "w:themeTint"), getAttr(el, "w:themeShade")) : null) ??
    "#9CA3AF";
  let style = "single";
  if (val === "double") style = "double";
  else if (val.includes("dash")) style = "dashed";
  else if (val.includes("dot")) style = "dotted";
  return { style, widthPt, color };
}

function parseBordersContainer(el: XmlElement | undefined, theme?: ThemeContext): BoxBorders {
  if (!el) return {};
  const out: BoxBorders = {};
  const t = parseBorderEl(firstChild(el, "top"), theme);
  const b = parseBorderEl(firstChild(el, "bottom"), theme);
  const l = parseBorderEl(firstChild(el, "left") ?? firstChild(el, "start"), theme);
  const r = parseBorderEl(firstChild(el, "right") ?? firstChild(el, "end"), theme);
  const ih = parseBorderEl(firstChild(el, "insideH"), theme);
  const iv = parseBorderEl(firstChild(el, "insideV"), theme);
  if (t) out.top = t;
  if (b) out.bottom = b;
  if (l) out.left = l;
  if (r) out.right = r;
  if (ih) out.insideH = ih;
  if (iv) out.insideV = iv;
  return out;
}

function applyRunProps(base: ResolvedRunStyle, rPr: XmlElement | undefined, theme: ThemeContext): ResolvedRunStyle {
  if (!rPr || rPr.children.length === 0) return base;
  const out: ResolvedRunStyle = { ...base };

  const rFonts = firstChild(rPr, "rFonts");
  if (rFonts) {
    // ECMA-376 §17.3.2.26 exact Latin priority: asciiTheme/hAnsiTheme BEFORE cs fallback!
    // Prevents Word 365 <w:rFonts w:asciiTheme="majorHAnsi" w:cs="Times New Roman"/> from hijacking Aptos/Calibri headings!
    const themeSlot = (getAttr(rFonts, "w:asciiTheme") ?? getAttr(rFonts, "w:hAnsiTheme") ?? "").toLowerCase();
    let f: string | undefined;
    if (themeSlot.startsWith("major")) f = theme.majorFont;
    else if (themeSlot.startsWith("minor")) f = theme.minorFont;
    if (!f) {
      f = getAttr(rFonts, "w:ascii") ?? getAttr(rFonts, "w:hAnsi");
    }
    if (!f) {
      const csTheme = (getAttr(rFonts, "w:cstheme") ?? "").toLowerCase();
      if (csTheme.startsWith("major")) f = theme.majorFont;
      else if (csTheme.startsWith("minor")) f = theme.minorFont;
      else f = getAttr(rFonts, "w:cs");
    }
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
    const uCol = resolveColorFromEl(u, theme);
    if (uCol) out.underlineColor = uCol;
  }
  const spacingEl = firstChild(rPr, "spacing");
  if (spacingEl) {
    const sv = parseFloat(getAttr(spacingEl, "w:val") ?? "");
    if (Number.isFinite(sv)) out.letterSpacingPt = sv / 20;
  }
  const wEl = firstChild(rPr, "w");
  if (wEl) {
    const wv = parseFloat(getAttr(wEl, "w:val") ?? "");
    if (Number.isFinite(wv) && wv >= 20 && wv <= 400) out.charScalePct = wv;
  }
  const posEl = firstChild(rPr, "position");
  if (posEl) {
    const pv = parseFloat(getAttr(posEl, "w:val") ?? "");
    if (Number.isFinite(pv)) out.positionPt = pv / 2; // half-points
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
    const c = resolveColorFromEl(col, theme);
    if (c) out.color = c;
  }
  const hl = firstChild(rPr, "highlight");
  if (hl) {
    const hv = getAttr(hl, "w:val") ?? "";
    out.highlight = HIGHLIGHT_MAP[hv] ?? null;
  }
  const shd = firstChild(rPr, "shd");
  if (shd) {
    const fill = resolveShdColor(shd, theme);
    if (fill) out.shading = fill;
  }
  return out;
}

function applyParaProps(base: ResolvedParaStyle, pPr: XmlElement | undefined, theme: ThemeContext): ResolvedParaStyle {
  if (!pPr || pPr.children.length === 0) return base;
  // Note: Per ECMA-376 §17.3.1.29, <w:p><w:pPr><w:rPr> ONLY styles the paragraph-mark glyph (¶),
  // NEVER the runs inside the paragraph! Style-level run properties are applied separately via <w:style><w:rPr>.
  const out: ResolvedParaStyle = {
    ...base,
    borders: { ...base.borders },
    tabStops: [...base.tabStops],
    runDefaults: { ...base.runDefaults },
  };

  const numPr = firstChild(pPr, "numPr");
  if (numPr) {
    const nidEl = firstChild(numPr, "numId");
    const ilvlEl = firstChild(numPr, "ilvl");
    const nid = nidEl ? getAttr(nidEl, "w:val") : undefined;
    if (nid !== undefined) out.numId = nid;
    if (ilvlEl) {
      const iv = parseInt(getAttr(ilvlEl, "w:val") ?? "0", 10);
      if (!Number.isNaN(iv)) out.numIlvl = Math.max(0, Math.min(8, iv));
    }
  }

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
      if (rule === "exact") {
        out.lineRule = "exact";
        out.lineValPt = Math.max(6, line / 20);
        out.lineHeight = Math.max(0.85, Math.min(3.5, out.lineValPt / Math.max(8, out.runDefaults.fontSizePt)));
      } else if (rule === "atleast") {
        out.lineRule = "atLeast";
        out.lineValPt = Math.max(6, line / 20);
        out.lineHeight = Math.max(1.0, Math.min(3.5, out.lineValPt / Math.max(8, out.runDefaults.fontSizePt)));
      } else {
        out.lineRule = "auto";
        out.lineValPt = 0;
        out.lineHeight = Math.max(0.95, Math.min(3.5, line / 240));
      }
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
    const fill = resolveShdColor(shd, theme);
    if (fill) out.shading = fill;
  }

  const pBdr = firstChild(pPr, "pBdr");
  if (pBdr) {
    out.borders = { ...out.borders, ...parseBordersContainer(pBdr, theme) };
  }

  const tabsEl = firstChild(pPr, "tabs");
  if (tabsEl) {
    for (const t of childElements(tabsEl, "tab")) {
      const valRaw = (getAttr(t, "w:val") ?? "left").toLowerCase();
      const posPt = twipsToPt(getAttr(t, "w:pos"), 0);
      if (valRaw === "clear") {
        out.tabStops = out.tabStops.filter((ts) => Math.abs(ts.posPt - posPt) > 1);
        continue;
      }
      if (posPt > 0) {
        const val = valRaw === "right" ? "right" : valRaw === "center" ? "center" : valRaw === "decimal" ? "decimal" : "left";
        const ldrRaw = (getAttr(t, "w:leader") ?? "none").toLowerCase();
        const leader = ldrRaw === "dot" ? "dot" : ldrRaw === "hyphen" ? "hyphen" : ldrRaw === "underscore" ? "underscore" : "none";
        out.tabStops = out.tabStops.filter((ts) => Math.abs(ts.posPt - posPt) > 1);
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
  if (firstChild(pPr, "keepLines")) {
    const v = parseBoolToggle(firstChild(pPr, "keepLines"));
    if (v !== undefined) out.keepLines = v;
  }
  if (firstChild(pPr, "widowControl")) {
    const v = parseBoolToggle(firstChild(pPr, "widowControl"));
    if (v !== undefined) out.widowControl = v;
  }
  if (firstChild(pPr, "contextualSpacing")) {
    const v = parseBoolToggle(firstChild(pPr, "contextualSpacing"));
    if (v !== undefined) out.contextualSpacing = v;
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

export function formatNumValue(n: number, fmt: string): string {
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

function parseAnchorFromDrawing(drawingEl: XmlElement): AnchorSpec | undefined {
  const anchorEl = firstChild(drawingEl, "anchor");
  if (!anchorEl) return undefined;
  const behindDoc = (getAttr(anchorEl, "behindDoc") ?? "0") === "1";
  const distLPt = (parseFloat(getAttr(anchorEl, "distL") ?? "114300") || 0) / 12700;
  const distRPt = (parseFloat(getAttr(anchorEl, "distR") ?? "114300") || 0) / 12700;
  const distTPt = (parseFloat(getAttr(anchorEl, "distT") ?? "0") || 0) / 12700;
  const distBPt = (parseFloat(getAttr(anchorEl, "distB") ?? "0") || 0) / 12700;

  let wrap: AnchorSpec["wrap"] = "topAndBottom";
  if (firstChild(anchorEl, "wrapNone")) wrap = "none";
  else if (firstChild(anchorEl, "wrapSquare")) wrap = "square";
  else if (firstChild(anchorEl, "wrapTight") || firstChild(anchorEl, "wrapThrough")) wrap = "tight";
  else if (firstChild(anchorEl, "wrapTopAndBottom")) wrap = "topAndBottom";

  const posH = firstChild(anchorEl, "positionH");
  let posHRel: AnchorSpec["posHRel"] = "column";
  let posHAlign: AnchorSpec["posHAlign"];
  let posHOffsetPt: number | undefined;
  if (posH) {
    const rf = (getAttr(posH, "relativeFrom") ?? "column").toLowerCase();
    posHRel = rf === "page" ? "page" : rf === "margin" ? "margin" : "column";
    const al = firstChild(posH, "align");
    const off = firstChild(posH, "posOffset");
    if (al) {
      const av = getTextContent(al).trim().toLowerCase();
      if (av === "left" || av === "center" || av === "right") posHAlign = av;
    } else if (off) {
      const v = parseFloat(getTextContent(off).trim());
      if (Number.isFinite(v)) posHOffsetPt = v / 12700;
    }
  }

  const posV = firstChild(anchorEl, "positionV");
  let posVRel: AnchorSpec["posVRel"] = "paragraph";
  let posVAlign: AnchorSpec["posVAlign"];
  let posVOffsetPt: number | undefined;
  if (posV) {
    const rf = (getAttr(posV, "relativeFrom") ?? "paragraph").toLowerCase();
    posVRel = rf === "page" ? "page" : rf === "margin" ? "margin" : rf === "line" ? "line" : "paragraph";
    const al = firstChild(posV, "align");
    const off = firstChild(posV, "posOffset");
    if (al) {
      const av = getTextContent(al).trim().toLowerCase();
      if (av === "top" || av === "center" || av === "bottom") posVAlign = av;
    } else if (off) {
      const v = parseFloat(getTextContent(off).trim());
      if (Number.isFinite(v)) posVOffsetPt = v / 12700;
    }
  }

  return { behindDoc, wrap, posHRel, posHAlign, posHOffsetPt, posVRel, posVAlign, posVOffsetPt, distLPt, distRPt, distTPt, distBPt };
}

function parseCropFromDrawing(drawingEl: XmlElement): ImageCropSpec | undefined {
  const srcRect = findAll(drawingEl, "srcRect")[0];
  if (!srcRect) return undefined;
  const parsePct = (attr: string) => {
    const v = parseFloat(getAttr(srcRect, attr) ?? "0");
    return Number.isFinite(v) && v > 0 && v < 95000 ? v / 100000 : 0;
  };
  const left = parsePct("l");
  const top = parsePct("t");
  const right = parsePct("r");
  const bottom = parsePct("b");
  if (left === 0 && top === 0 && right === 0 && bottom === 0) return undefined;
  if (left + right >= 0.95 || top + bottom >= 0.95) return undefined;
  return { left, top, right, bottom };
}

function parseChartXml(chartDoc: XmlElement, widthPt: number, heightPt: number, theme: ThemeContext): ChartModel | null {
  const plotArea = findAll(chartDoc, "plotArea")[0];
  if (!plotArea) return null;

  let chartType: ChartModel["chartType"] = "column";
  let chartEl =
    findAll(plotArea, "barChart")[0] ??
    findAll(plotArea, "bar3DChart")[0] ??
    findAll(plotArea, "lineChart")[0] ??
    findAll(plotArea, "line3DChart")[0] ??
    findAll(plotArea, "pieChart")[0] ??
    findAll(plotArea, "pie3DChart")[0] ??
    findAll(plotArea, "doughnutChart")[0] ??
    findAll(plotArea, "areaChart")[0];
  if (!chartEl) return null;

  const cln = localName(chartEl.name).toLowerCase();
  if (cln.includes("bar")) {
    const barDir = firstChild(chartEl, "barDir");
    chartType = (barDir ? getAttr(barDir, "val") : "col") === "bar" ? "bar" : "column";
  } else if (cln.includes("line")) {
    chartType = "line";
  } else if (cln.includes("pie") || cln.includes("doughnut")) {
    chartType = "pie";
  } else if (cln.includes("area")) {
    chartType = "area";
  }

  // Extract chart title
  const titleEl = findAll(chartDoc, "title")[0];
  const title = titleEl ? findAll(titleEl, "t").map((t) => getTextContent(t)).join("").trim() : "";

  const palette = [
    theme.colors.get("accent1") ?? "#4472C4",
    theme.colors.get("accent2") ?? "#ED7D31",
    theme.colors.get("accent3") ?? "#A5A5A5",
    theme.colors.get("accent4") ?? "#FFC000",
    theme.colors.get("accent5") ?? "#5B9BD5",
    theme.colors.get("accent6") ?? "#70AD47",
  ];

  const categories: string[] = [];
  const series: ChartSeriesModel[] = [];

  for (const ser of childElements(chartEl, "ser")) {
    const tx = firstChild(ser, "tx");
    let serName = `Series ${series.length + 1}`;
    if (tx) {
      const vEl = findAll(tx, "v")[0];
      if (vEl && getTextContent(vEl).trim()) serName = getTextContent(vEl).trim();
    }
    // Extract categories from first series that provides them
    if (categories.length === 0) {
      const cat = firstChild(ser, "cat");
      if (cat) {
        for (const pt of findAll(cat, "pt")) {
          const v = firstChild(pt, "v");
          categories.push(v ? getTextContent(v).trim() : "");
        }
      }
    }
    // Extract numeric values
    const valEl = firstChild(ser, "val");
    const values: number[] = [];
    if (valEl) {
      for (const pt of findAll(valEl, "pt")) {
        const v = firstChild(pt, "v");
        const num = parseFloat(v ? getTextContent(v).trim() : "0");
        values.push(Number.isFinite(num) ? num : 0);
      }
    }
    // Optional explicit series color
    const spPr = firstChild(ser, "spPr");
    const sf = spPr ? firstChild(spPr, "solidFill") : undefined;
    const srgb = sf ? firstChild(sf, "srgbClr") : undefined;
    const sch = sf ? firstChild(sf, "schemeClr") : undefined;
    const color =
      (srgb ? parseColorVal(getAttr(srgb, "val")) : null) ??
      (sch ? resolveThemeColor(theme, getAttr(sch, "val")) : null) ??
      palette[series.length % palette.length];

    if (values.length > 0) {
      series.push({ name: serName, values, color });
    }
  }

  if (series.length === 0) return null;
  if (categories.length === 0) {
    const maxLen = Math.max(...series.map((s) => s.values.length));
    for (let i = 0; i < maxLen; i++) categories.push(String(i + 1));
  }

  return {
    chartType,
    title,
    categories,
    series,
    widthPt: widthPt > 0 ? widthPt : 380,
    heightPt: heightPt > 0 ? heightPt : 220,
  };
}

interface NumLevelDef {
  start: number;
  numFmt: string;
  lvlText: string;
  indentLeftPt: number;
  hangingPt: number;
  rPr?: XmlElement;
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
    const tEl = firstChild(coreDoc, "title");
    const cEl = firstChild(coreDoc, "creator");
    const sEl = firstChild(coreDoc, "subject");
    const crEl = firstChild(coreDoc, "created");
    const mEl = firstChild(coreDoc, "modified");
    if (tEl) metadata.title = getTextContent(tEl).trim();
    if (cEl) metadata.author = getTextContent(cEl).trim();
    if (sEl) metadata.subject = getTextContent(sEl).trim();
    if (crEl) metadata.created = getTextContent(crEl).trim();
    if (mEl) metadata.modified = getTextContent(mEl).trim();
  }

  // 1b. Parse word/theme/theme1.xml (theme color palette + major/minor theme fonts)
  const docRelsForTheme = opc.rels.get(relsPathForPart(opc.mainDocumentPath)) ?? [];
  const themeRel = docRelsForTheme.find((r) => !r.targetMode && (r.type === REL_TYPES.theme || /\/theme$/i.test(r.type)));
  const themePath = themeRel
    ? safeDecodeOpcPath(resolveOpcTarget(relsPathForPart(opc.mainDocumentPath), themeRel.target))
    : "word/theme/theme1.xml";
  const theme = parseThemeXml(opc.xmlDocs.get(themePath) ?? opc.xmlDocs.get("word/theme/theme1.xml"));

  // 1c. Parse word/settings.xml (defaultTabStop, evenAndOddHeaders) & <w:background>
  let defaultTabStopPt = 36; // Word default = 0.5 inch = 720 twips = 36 pt
  let evenAndOddHeaders = false;
  const settingsDoc = opc.xmlDocs.get("word/settings.xml");
  if (settingsDoc) {
    const dts = firstChild(settingsDoc, "defaultTabStop");
    if (dts) {
      const pt = twipsToPt(getAttr(dts, "w:val"), 36);
      if (pt >= 6 && pt <= 288) defaultTabStopPt = pt;
    }
    const eoh = firstChild(settingsDoc, "evenAndOddHeaders");
    if (eoh) evenAndOddHeaders = parseBoolToggle(eoh) ?? true;
  }
  const mainDocPre = opc.xmlDocs.get(opc.mainDocumentPath);
  const bgEl = mainDocPre ? firstChild(mainDocPre, "background") : undefined;
  const pageBackgroundColor = bgEl ? resolveColorFromEl(bgEl, theme) : null;

  // 2. Parse styles.xml into style cascade resolver (paragraphs, runs, AND full conditional table styles!)
  const stylesDoc = opc.xmlDocs.get("word/styles.xml");
  let docDefaultRun = { ...DEFAULT_RUN_STYLE, fontFamily: theme.minorFont };
  let docDefaultPara = { ...DEFAULT_PARA_STYLE, runDefaults: { ...docDefaultRun } };
  const rawStyles = new Map<string, XmlElement>();
  let defaultParaStyleId: string | undefined;

  if (stylesDoc) {
    const defs = firstChild(stylesDoc, "docDefaults");
    if (defs) {
      const rDef = firstChild(defs, "rPrDefault");
      if (rDef) docDefaultRun = applyRunProps(docDefaultRun, firstChild(rDef, "rPr"), theme);
      docDefaultPara.runDefaults = { ...docDefaultRun };
      const pDef = firstChild(defs, "pPrDefault");
      if (pDef) docDefaultPara = applyParaProps(docDefaultPara, firstChild(pDef, "pPr"), theme);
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

  const resolveParaStyle = (styleId?: string): ResolvedParaStyle => {
    const id = styleId ?? defaultParaStyleId;
    if (!id) return docDefaultPara;
    const cached = paraStyleCache.get(id);
    if (cached) return cached;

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

    // Built-in heading defaults ONLY when styles.xml does NOT define this style!
    // In latest Microsoft 365 Word (Aptos / Calibri Light themes), Heading1..2 are regular weight (NOT bold) with exact theme colors in styles.xml!
    const hm = /^heading\s*([1-6])$/i.exec(id);
    if (hm) {
      const lvl = parseInt(hm[1], 10);
      resolved.headingLevel = lvl;
      if (!rawStyles.has(id)) {
        const sizes = [20, 16, 13.5, 12, 11.5, 11];
        resolved.runDefaults.fontSizePt = sizes[lvl - 1] ?? 11;
        resolved.runDefaults.bold = true;
        resolved.runDefaults.color = lvl <= 2 ? "#1E3A5F" : "#1F2937";
        resolved.spaceBeforePt = lvl === 1 ? 14 : 10;
        resolved.spaceAfterPt = 4;
      }
    }

    for (const st of chain) {
      const nameEl = firstChild(st, "name");
      const sName = nameEl ? (getAttr(nameEl, "w:val") ?? "") : "";
      const nhm = /^heading\s*([1-9])$/i.exec(sName);
      if (nhm) resolved.headingLevel = parseInt(nhm[1], 10);
      resolved = applyParaProps(resolved, firstChild(st, "pPr"), theme);
      resolved.runDefaults = applyRunProps(resolved.runDefaults, firstChild(st, "rPr"), theme);
    }

    paraStyleCache.set(id, resolved);
    return resolved;
  };

  interface CellPadSpec {
    top?: number;
    bottom?: number;
    left?: number;
    right?: number;
  }

  interface TableStyleCond {
    borders: BoxBorders;
    bgColor?: string | null;
    cellPad?: CellPadSpec;
    vAlign?: "top" | "center" | "bottom";
    pPrs: XmlElement[];
    rPrs: XmlElement[];
  }

  interface ResolvedTableStyle {
    borders: BoxBorders;
    cellPad: CellPadSpec;
    bgColor?: string | null;
    pPrs: XmlElement[];
    rPrs: XmlElement[];
    conds: Map<string, TableStyleCond>;
  }

  const parseCellMarEl = (marEl: XmlElement | undefined): CellPadSpec | undefined => {
    if (!marEl) return undefined;
    const out: CellPadSpec = {};
    const t = firstChild(marEl, "top");
    const b = firstChild(marEl, "bottom");
    const l = firstChild(marEl, "left") ?? firstChild(marEl, "start");
    const r = firstChild(marEl, "right") ?? firstChild(marEl, "end");
    if (t) out.top = twipsToPt(getAttr(t, "w:w"), 4);
    if (b) out.bottom = twipsToPt(getAttr(b, "w:w"), 4);
    if (l) out.left = twipsToPt(getAttr(l, "w:w"), 6);
    if (r) out.right = twipsToPt(getAttr(r, "w:w"), 6);
    return out;
  };

  const tableStyleCache = new Map<string, ResolvedTableStyle>();
  const resolveTableStyle = (tblStyleId?: string): ResolvedTableStyle | null => {
    if (!tblStyleId) return null;
    const cached = tableStyleCache.get(tblStyleId);
    if (cached) return cached;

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
    if (chain.length === 0) return null;

    const resolved: ResolvedTableStyle = {
      borders: {},
      cellPad: {},
      pPrs: [],
      rPrs: [],
      conds: new Map(),
    };

    for (const st of chain) {
      const tp = firstChild(st, "tblPr");
      if (tp) {
        const tb = firstChild(tp, "tblBorders");
        if (tb) resolved.borders = { ...resolved.borders, ...parseBordersContainer(tb, theme) };
        const cm = parseCellMarEl(firstChild(tp, "tblCellMar"));
        if (cm) resolved.cellPad = { ...resolved.cellPad, ...cm };
        const tShd = resolveShdColor(firstChild(tp, "shd"), theme);
        if (tShd) resolved.bgColor = tShd;
      }
      const tcp = firstChild(st, "tcPr");
      if (tcp) {
        const cb = firstChild(tcp, "tcBorders");
        if (cb) resolved.borders = { ...resolved.borders, ...parseBordersContainer(cb, theme) };
        const cShd = resolveShdColor(firstChild(tcp, "shd"), theme);
        if (cShd) resolved.bgColor = cShd;
        const cm = parseCellMarEl(firstChild(tcp, "tcMar"));
        if (cm) resolved.cellPad = { ...resolved.cellPad, ...cm };
      }
      const stPpr = firstChild(st, "pPr");
      if (stPpr) resolved.pPrs.push(stPpr);
      const stRpr = firstChild(st, "rPr");
      if (stRpr) resolved.rPrs.push(stRpr);

      for (const tsp of childElements(st, "tblStylePr")) {
        const cType = (getAttr(tsp, "w:type") ?? "").trim();
        if (!cType) continue;
        let cond = resolved.conds.get(cType);
        if (!cond) {
          cond = { borders: {}, pPrs: [], rPrs: [] };
          resolved.conds.set(cType, cond);
        }
        const cTcp = firstChild(tsp, "tcPr");
        if (cTcp) {
          const cb = firstChild(cTcp, "tcBorders");
          if (cb) cond.borders = { ...cond.borders, ...parseBordersContainer(cb, theme) };
          const shd = resolveShdColor(firstChild(cTcp, "shd"), theme);
          if (shd) cond.bgColor = shd;
          const cm = parseCellMarEl(firstChild(cTcp, "tcMar"));
          if (cm) cond.cellPad = { ...(cond.cellPad ?? {}), ...cm };
          const va = firstChild(cTcp, "vAlign");
          if (va) {
            const v = (getAttr(va, "w:val") ?? "").toLowerCase();
            if (v === "center" || v === "bottom" || v === "top") cond.vAlign = v;
          }
        }
        const cPpr = firstChild(tsp, "pPr");
        if (cPpr) cond.pPrs.push(cPpr);
        const cRpr = firstChild(tsp, "rPr");
        if (cRpr) cond.rPrs.push(cRpr);
      }
    }

    tableStyleCache.set(tblStyleId, resolved);
    return resolved;
  };

  const resolveCharStyle = (base: ResolvedRunStyle, styleId?: string): ResolvedRunStyle => {
    if (!styleId) return { ...base };
    if (styleId.toLowerCase() === "hyperlink" && !rawStyles.has(styleId)) {
      return { ...base, color: theme.colors.get("hlink") ?? "#1D4ED8", underline: "single" };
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
      out = applyRunProps(out, firstChild(st, "rPr"), theme);
    }
    return out;
  };

  // 3. Parse numbering.xml
  const abstractLevels = new Map<string, Map<number, NumLevelDef>>();
  const numToAbstract = new Map<string, string>();
  const numCounters = new Map<string, number[]>(); // numId -> counters[0..8]
  const numStartOverrides = new Map<string, Map<number, number>>();
  const numDoc = opc.xmlDocs.get("word/numbering.xml");
  if (numDoc) {
    for (const an of childElements(numDoc, "abstractNum")) {
      const aid = getAttr(an, "w:abstractNumId");
      if (!aid) continue;
      const lvlMap = new Map<number, NumLevelDef>();
      for (const lvl of childElements(an, "lvl")) {
        const ilvl = parseInt(getAttr(lvl, "w:ilvl") ?? "0", 10);
        const startEl = firstChild(lvl, "start");
        const numFmtEl = firstChild(lvl, "numFmt");
        const lvlTextEl = firstChild(lvl, "lvlText");
        const start = parseInt((startEl ? getAttr(startEl, "w:val") : undefined) ?? "1", 10);
        const numFmt = (numFmtEl ? getAttr(numFmtEl, "w:val") : undefined) ?? "decimal";
        const lvlText = (lvlTextEl ? getAttr(lvlTextEl, "w:val") : undefined) ?? "%1.";
        const pPr = firstChild(lvl, "pPr");
        const rPr = firstChild(lvl, "rPr");
        const ind = pPr ? firstChild(pPr, "ind") : undefined;
        const indentLeftPt = ind ? twipsToPt(getAttr(ind, "w:left") ?? getAttr(ind, "w:start"), (ilvl + 1) * 24) : (ilvl + 1) * 24;
        const hangingPt = ind ? twipsToPt(getAttr(ind, "w:hanging"), 18) : 18;
        lvlMap.set(ilvl, {
          start: Number.isNaN(start) ? 1 : start,
          numFmt,
          lvlText,
          indentLeftPt,
          hangingPt,
          rPr,
        });
      }
      abstractLevels.set(aid, lvlMap);
    }
    for (const nm of childElements(numDoc, "num")) {
      const nid = getAttr(nm, "w:numId");
      const aidEl = firstChild(nm, "abstractNumId");
      const aid = aidEl ? getAttr(aidEl, "w:val") : undefined;
      if (nid && aid) {
        numToAbstract.set(nid, aid);
        for (const lo of childElements(nm, "lvlOverride")) {
          const ilvl = parseInt(getAttr(lo, "w:ilvl") ?? "0", 10);
          const so = firstChild(lo, "startOverride");
          const sv = so ? parseInt(getAttr(so, "w:val") ?? "", 10) : NaN;
          if (!Number.isNaN(ilvl) && !Number.isNaN(sv)) {
            let m = numStartOverrides.get(nid);
            if (!m) {
              m = new Map();
              numStartOverrides.set(nid, m);
            }
            m.set(ilvl, sv);
          }
        }
      }
    }
  }

  const nextListMarker = (
    numId: string,
    ilvl: number,
  ): { marker: string; indentLeftPt: number; hangingPt: number; rPr?: XmlElement } | null => {
    if (numId === "0") return null;
    const aid = numToAbstract.get(numId);
    const lvlMap = aid ? abstractLevels.get(aid) : undefined;
    const def: NumLevelDef = lvlMap?.get(ilvl) ?? {
      start: 1,
      numFmt: "bullet",
      lvlText: "•",
      indentLeftPt: (ilvl + 1) * 24,
      hangingPt: 18,
    };
    const startVal = numStartOverrides.get(numId)?.get(ilvl) ?? def.start;
    let counters = numCounters.get(numId);
    if (!counters) {
      counters = new Array<number>(9).fill(0);
      numCounters.set(numId, counters);
    }
    if (counters[ilvl] === 0) counters[ilvl] = startVal;
    else counters[ilvl]++;
    // Reset deeper levels
    for (let k = ilvl + 1; k < 9; k++) counters[k] = 0;

    if (def.numFmt === "bullet") {
      const sym = def.lvlText && !/[\uF000-\uF0FF]/.test(def.lvlText) ? def.lvlText : ilvl % 3 === 0 ? "•" : ilvl % 3 === 1 ? "◦" : "▪";
      return { marker: sym, indentLeftPt: def.indentLeftPt, hangingPt: def.hangingPt, rPr: def.rPr };
    }
    const text = def.lvlText.replace(/%([1-9])/g, (_m, d: string) => {
      const lvlIdx = parseInt(d, 10) - 1;
      const lvlDef = lvlMap?.get(lvlIdx);
      const val = Math.max(1, counters![lvlIdx] || lvlDef?.start || 1);
      return formatNumValue(val, lvlDef?.numFmt ?? def.numFmt);
    });
    return { marker: text, indentLeftPt: def.indentLeftPt, hangingPt: def.hangingPt, rPr: def.rPr };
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

  // Case-insensitive ZIP entry lookup map so media/Image1.PNG always resolves cleanly
  const entriesLower = new Map<string, string>();
  for (const k of entries.keys()) entriesLower.set(k.toLowerCase(), k);

  // Pre-build per-part relationship lookup maps ONCE (eliminates O(P * R) map rebuilds!)
  const relMapCache = new Map<string, { relsPath: string; byId: Map<string, Relationship> }>();
  const getRelInfoForPart = (partPath: string) => {
    let entry = relMapCache.get(partPath);
    if (!entry) {
      const relsPath = relsPathForPart(partPath);
      const list = opc.rels.get(relsPath) ?? [];
      const byId = new Map<string, Relationship>();
      for (let i = 0; i < list.length; i++) byId.set(list[i].id, list[i]);
      entry = { relsPath, byId };
      relMapCache.set(partPath, entry);
    }
    return entry;
  };

  // 4. Story parser (shared across main document, headers, footers, footnotes, endnotes)
  interface ActiveField {
    phase: "instr" | "result";
    instr: string;
    link?: DocLink;
    fieldKind?: string;
    fieldTarget?: string;
  }

  interface CellStyleContext {
    pPrs: XmlElement[];
    rPrs: XmlElement[];
  }

  const parseParagraph = (
    p: XmlElement,
    partPath: string,
    collectOutline: boolean,
    storyFieldStack: ActiveField[],
    cellStyleCtx?: CellStyleContext,
    extraBlocksOut?: DocBlock[],
  ): ParagraphBlock => {
    paragraphCount++;
    const { relsPath: partRelsPath, byId: relById } = getRelInfoForPart(partPath);

    const pPr = firstChild(p, "pPr");
    const pStyleEl = pPr ? firstChild(pPr, "pStyle") : undefined;
    const pStyleId = pStyleEl ? getAttr(pStyleEl, "w:val") : undefined;
    let style = resolveParaStyle(pStyleId);
    // Apply table-style conditional formatting BEFORE direct paragraph/run overrides!
    if (cellStyleCtx) {
      for (const cp of cellStyleCtx.pPrs) style = applyParaProps(style, cp, theme);
      for (const cr of cellStyleCtx.rPrs) {
        style = { ...style, runDefaults: applyRunProps(style.runDefaults, cr, theme) };
      }
    }
    if (pPr) style = applyParaProps(style, pPr, theme);

    // List numbering: check direct <w:pPr><w:numPr> first, then style-inherited numId/numIlvl!
    let listMarker: string | undefined;
    let listMarkerStyle: ResolvedRunStyle | undefined;
    const effectiveNumId = style.numId;
    const effectiveIlvl = style.numIlvl ?? 0;
    if (effectiveNumId && effectiveNumId !== "0") {
      const lm = nextListMarker(effectiveNumId, effectiveIlvl);
      if (lm) {
        listMarker = lm.marker;
        if (lm.rPr) {
          listMarkerStyle = applyRunProps(style.runDefaults, lm.rPr, theme);
        }
        if (style.indentLeftPt === 0 || style.firstLinePt === 0) {
          style = {
            ...style,
            indentLeftPt: style.indentLeftPt === 0 ? lm.indentLeftPt : style.indentLeftPt,
            firstLinePt: style.firstLinePt === 0 ? -lm.hangingPt : style.firstLinePt,
          };
        }
      }
    }

    const inlines: DocInline[] = [];
    const activeComments = new Set<string>();
    const fieldStack = storyFieldStack;
    const currentField = (): ActiveField | undefined => fieldStack[fieldStack.length - 1];
    const activeFieldLink = (): DocLink | undefined => {
      for (let k = fieldStack.length - 1; k >= 0; k--) {
        if (fieldStack[k].link) return fieldStack[k].link;
      }
      return undefined;
    };

    const resolveMediaFromRel = (rid: string): { targetPath: string; bytes: Uint8Array; insp?: MediaInspection } | null => {
      const rel = relById.get(rid);
      if (!rel || rel.targetMode) return null;
      const rawTargetPath = resolveOpcTarget(partRelsPath, rel.target);
      const decodedTargetPath = safeDecodeOpcPath(rawTargetPath);
      const targetPath = entries.has(rawTargetPath)
        ? rawTargetPath
        : entries.has(decodedTargetPath)
          ? decodedTargetPath
          : entriesLower.get(decodedTargetPath.toLowerCase()) ?? rawTargetPath;
      const bytes = entries.get(targetPath);
      if (!bytes) return null;
      const insp = mediaInfo.get(targetPath);
      if (insp && !insp.valid) return null;
      return { targetPath, bytes, insp };
    };

    const pushImageFromRel = (
      rid: string,
      widthPtIn: number,
      heightPtIn: number,
      alt: string,
      link?: DocLink,
      crop?: ImageCropSpec,
      anchor?: AnchorSpec,
      rotationDeg?: number,
    ): boolean => {
      const resolved = resolveMediaFromRel(rid);
      if (!resolved) return false;
      const { targetPath, bytes, insp } = resolved;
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
        crop,
        anchor,
        rotationDeg,
      });
      return true;
    };

    const processRun = (r: XmlElement, inheritedLink?: DocLink) => {
      const rPr = firstChild(r, "rPr");
      const rStyleEl = rPr ? firstChild(rPr, "rStyle") : undefined;
      const rStyleId = rStyleEl ? getAttr(rStyleEl, "w:val") : undefined;
      let runStyle = rStyleId ? resolveCharStyle(style.runDefaults, rStyleId) : style.runDefaults;
      if (rPr) runStyle = applyRunProps(runStyle, rPr, theme);

      const effectiveLink = inheritedLink ?? activeFieldLink();
      if (effectiveLink && runStyle.color === style.runDefaults.color) {
        runStyle = { ...runStyle, color: theme.colors.get("hlink") ?? "#1D4ED8", underline: runStyle.underline ?? "single" };
      }

      const hasRenderableMediaInNode = (node: XmlElement): boolean => {
        for (const b of findAll(node, "blip")) {
          const rid = getAttr(b, "r:embed") ?? getAttr(b, "r:link");
          const m = rid ? resolveMediaFromRel(rid) : null;
          if (m && (m.insp ? m.insp.browserRenderable : true)) return true;
        }
        for (const im of findAll(node, "imagedata")) {
          const rid = getAttr(im, "r:id") ?? getAttr(im, "o:relid");
          const m = rid ? resolveMediaFromRel(rid) : null;
          if (m && (m.insp ? m.insp.browserRenderable : true)) return true;
        }
        if (findAll(node, "chart").length > 0 || findAll(node, "txbxContent").length > 0) return true;
        return false;
      };

      const processRunChild = (ch: XmlElement) => {
        const ln = localName(ch.name);

        if (ln === "AlternateContent") {
          // Word 365 wraps shapes, grouped figures, SVG/PDF drawings, and charts in <w:r><mc:AlternateContent>!
          // If mc:Choice only points to an unrenderable PDF/EMF while mc:Fallback has a raster PNG/JPEG, prefer the renderable branch!
          const choice = firstChild(ch, "Choice");
          const fallback = firstChild(ch, "Fallback");
          const choiceRenderable = choice ? hasRenderableMediaInNode(choice) : false;
          const fallbackRenderable = fallback ? hasRenderableMediaInNode(fallback) : false;
          const branch =
            choice && (choiceRenderable || !fallbackRenderable)
              ? choice
              : fallback ?? choice;
          if (branch) {
            for (const bc of branch.children) {
              if (bc.kind === "element") processRunChild(bc);
            }
          }
          return;
        }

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
          return;
        }

        if (ln === "instrText") {
          const top = currentField();
          if (top && top.phase === "instr") {
            top.instr += getTextContent(ch);
          }
          return;
        }

        const topField = currentField();
        if (topField && topField.phase === "instr") {
          return;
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
        } else if (ln === "pict" || ln === "object") {
          // Legacy VML figure AND OLE embedded figures (<w:object><v:shape><v:imagedata r:id="..."/></v:shape></w:object>)!
          const imgDatas = findAll(ch, "imagedata");
          for (const imgData of imgDatas) {
            const rid = getAttr(imgData, "r:id") ?? getAttr(imgData, "o:relid");
            if (!rid) continue;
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
            const alt = getAttr(imgData, "o:title") ?? (ln === "object" ? "Embedded Figure" : "VML Figure");
            pushImageFromRel(rid, toPt(wm), toPt(hm), alt, runLink);
          }
          // Also check VML textboxes inside <w:pict>
          if (imgDatas.length === 0) {
            const txbx = findAll(ch, "txbxContent")[0];
            if (txbx && extraBlocksOut) {
              const boxBlocks = parseBlocksFromContainer(txbx, partPath, false, []);
              if (boxBlocks.length > 0) extraBlocksOut.push(...boxBlocks);
            }
          }
        } else if (ln === "drawing") {
          const ext = findAll(ch, "extent")[0];
          const cx = parseInt(ext ? (getAttr(ext, "cx") ?? "0") : "0", 10);
          const cy = parseInt(ext ? (getAttr(ext, "cy") ?? "0") : "0", 10);
          const wPt = cx > 0 ? cx / 12700 : 0;
          const hPt = cy > 0 ? cy / 12700 : 0;
          const anchorSpec = parseAnchorFromDrawing(ch);
          const allBlips = findAll(ch, "blip");
          const chartRef = allBlips.length === 0 ? findAll(ch, "chart")[0] : undefined;
          const chartRid = chartRef ? getAttr(chartRef, "r:id") : undefined;

          if (allBlips.length > 0) {
            const docPr = findAll(ch, "docPr")[0];
            const alt = (docPr ? getAttr(docPr, "descr") ?? getAttr(docPr, "name") : undefined) ?? "Figure";
            const crop = parseCropFromDrawing(ch);
            const xfrm = findAll(ch, "xfrm")[0];
            const rotRaw = xfrm ? parseInt(getAttr(xfrm, "rot") ?? "0", 10) : 0;
            const rotDeg = Number.isFinite(rotRaw) && rotRaw !== 0 ? rotRaw / 60000 : undefined;

            // Emit ALL blips (supports grouped <wpg:wgp> & Drawing Canvas <wpc:wpc> figures!)
            // Prefer browser-renderable svgBlip/PNG when paired with an unrenderable format
            const emittedRids = new Set<string>();
            for (const blip of allBlips) {
              let rid = getAttr(blip, "r:embed") ?? getAttr(blip, "r:link");
              const svgBlip = findAll(blip, "svgBlip")[0];
              const svgRid = svgBlip ? getAttr(svgBlip, "r:embed") : undefined;
              if (rid && svgRid) {
                const primary = resolveMediaFromRel(rid);
                const svgRes = resolveMediaFromRel(svgRid);
                if (primary && primary.insp && !primary.insp.browserRenderable && svgRes) {
                  rid = svgRid;
                }
              } else if (!rid && svgRid) {
                rid = svgRid;
              }
              if (rid && !emittedRids.has(rid)) {
                emittedRids.add(rid);
                const perW = allBlips.length > 1 ? Math.max(96, wPt / Math.min(allBlips.length, 2)) : wPt;
                const perH = allBlips.length > 1 ? Math.max(72, hPt / Math.ceil(allBlips.length / 2)) : hPt;
                pushImageFromRel(rid, perW, perH, alt, runLink, allBlips.length === 1 ? crop : undefined, allBlips.length === 1 ? anchorSpec : undefined, rotDeg);
              }
            }
          } else if (chartRid) {
            const rel = relById.get(chartRid);
            if (rel && !rel.targetMode) {
              const chartPath = safeDecodeOpcPath(resolveOpcTarget(partRelsPath, rel.target));
              const chartDoc = opc.xmlDocs.get(chartPath);
              if (chartDoc) {
                const chartModel = parseChartXml(chartDoc, wPt || 380, hPt || 220, theme);
                if (chartModel) {
                  inlines.push({ kind: "chart", chart: chartModel });
                }
              }
            }
          } else {
            // Check SmartArt diagrams (<dgm:relIds> -> word/diagrams/drawing*.xml)
            const dgmRelIds = findAll(ch, "relIds")[0];
            if (dgmRelIds) {
              const dmRid = getAttr(dgmRelIds, "r:dm");
              const dmRel = dmRid ? relById.get(dmRid) : undefined;
              if (dmRel && !dmRel.targetMode) {
                const dmPath = safeDecodeOpcPath(resolveOpcTarget(partRelsPath, dmRel.target));
                const dmDoc = opc.xmlDocs.get(dmPath);
                if (dmDoc) {
                  const labels = findAll(dmDoc, "t").map((t) => getTextContent(t).trim()).filter(Boolean);
                  if (labels.length > 0 && extraBlocksOut) {
                    const boxW = wPt > 36 ? Math.min(540, wPt) : 440;
                    const boxBorder: BorderSpec = { style: "single", widthPt: 0.75, color: "#CBD5E1" };
                    extraBlocksOut.push({
                      kind: "table",
                      colWidthsPt: [boxW],
                      totalWidthPt: boxW,
                      tableWidthPt: boxW,
                      indentLeftPt: 0,
                      align: "center",
                      borders: { top: boxBorder, bottom: boxBorder, left: boxBorder, right: boxBorder },
                      hasExplicitBorders: true,
                      isBorderless: false,
                      isTextBox: true,
                      roundedPt: 6,
                      rows: [{
                        isHeader: false,
                        cantSplit: false,
                        cells: [{
                          colSpan: 1, rowSpan: 1, skipped: false, widthPt: boxW,
                          bgColor: "#F8FAFC",
                          borders: { top: boxBorder, bottom: boxBorder, left: boxBorder, right: boxBorder },
                          vAlign: "top", padTopPt: 8, padBottomPt: 8, padLeftPt: 10, padRightPt: 10,
                          blocks: [{
                            kind: "paragraph",
                            style: { ...style, spaceBeforePt: 0, spaceAfterPt: 0, align: "center" },
                            inlines: [{ kind: "text", text: labels.join("  →  "), style: runStyle }],
                          }],
                        }],
                      }],
                    });
                  }
                }
              }
            }
            const txbxList = findAll(ch, "txbxContent");
            if (txbxList.length > 0) {
              // Parse ALL <w:txbxContent> (supports grouped callout diagrams!) honoring ACTUAL <wp:extent>, shape geometry, fill, border & insets!
              const boxBlocks: DocBlock[] = [];
              for (const txbx of txbxList) {
                boxBlocks.push(...parseBlocksFromContainer(txbx, partPath, false, []));
              }
              if (boxBlocks.length > 0 && extraBlocksOut) {
                const spPr = findAll(ch, "spPr")[0];
                const noFill = spPr ? firstChild(spPr, "noFill") : undefined;
                const solidFill = spPr ? firstChild(spPr, "solidFill") : undefined;
                const fillSrgb = solidFill ? firstChild(solidFill, "srgbClr") : undefined;
                const fillScheme = solidFill ? firstChild(solidFill, "schemeClr") : undefined;
                let boxBg: string | null = null;
                if (!noFill) {
                  boxBg =
                    (fillSrgb ? parseColorVal(getAttr(fillSrgb, "val")) : null) ??
                    (fillScheme ? resolveThemeColor(theme, getAttr(fillScheme, "val")) : null) ??
                    "#F8FAFC";
                }
                const lnEl = spPr ? firstChild(spPr, "ln") : undefined;
                const lnNoFill = lnEl ? firstChild(lnEl, "noFill") : undefined;
                const lnFill = lnEl ? firstChild(lnEl, "solidFill") : undefined;
                const lnSrgb = lnFill ? firstChild(lnFill, "srgbClr") : undefined;
                const lnScheme = lnFill ? firstChild(lnFill, "schemeClr") : undefined;
                const lnW = lnEl ? parseInt(getAttr(lnEl, "w") ?? "9525", 10) : 9525;
                const borderPt = Number.isFinite(lnW) && lnW > 0 ? Math.max(0.5, lnW / 12700) : 0.75;
                const borderCol =
                  (lnSrgb ? parseColorVal(getAttr(lnSrgb, "val")) : null) ??
                  (lnScheme ? resolveThemeColor(theme, getAttr(lnScheme, "val")) : null) ??
                  "#CBD5E1";
                const boxBorder: BorderSpec = lnNoFill
                  ? { style: "none", widthPt: 0, color: "transparent" }
                  : { style: "single", widthPt: borderPt, color: borderCol };

                const prstGeom = spPr ? firstChild(spPr, "prstGeom") : undefined;
                const isRounded = prstGeom && /round/i.test(getAttr(prstGeom, "prst") ?? "");

                const bodyPr = findAll(ch, "bodyPr")[0];
                const parseIns = (attr: string, defPt: number) => {
                  const v = bodyPr ? parseFloat(getAttr(bodyPr, attr) ?? "") : NaN;
                  return Number.isFinite(v) ? Math.max(2, v / 12700) : defPt;
                };
                const boxW = wPt > 36 ? Math.min(540, wPt) : 468;
                const boxAlign: "left" | "center" | "right" =
                  anchorSpec?.posHAlign === "center" ? "center" : anchorSpec?.posHAlign === "right" ? "right" : "left";

                extraBlocksOut.push({
                  kind: "table",
                  colWidthsPt: [boxW],
                  totalWidthPt: boxW,
                  tableWidthPt: boxW,
                  indentLeftPt: anchorSpec?.posHOffsetPt && anchorSpec.posHOffsetPt > 0 ? Math.min(200, anchorSpec.posHOffsetPt) : 0,
                  align: boxAlign,
                  borders: { top: boxBorder, bottom: boxBorder, left: boxBorder, right: boxBorder },
                  hasExplicitBorders: true,
                  isBorderless: Boolean(lnNoFill),
                  isTextBox: true,
                  roundedPt: isRounded ? 6 : 0,
                  rows: [
                    {
                      isHeader: false,
                      cantSplit: false,
                      cells: [
                        {
                          colSpan: 1,
                          rowSpan: 1,
                          skipped: false,
                          widthPt: boxW,
                          bgColor: boxBg,
                          borders: { top: boxBorder, bottom: boxBorder, left: boxBorder, right: boxBorder },
                          vAlign: "top",
                          padTopPt: parseIns("tIns", 6),
                          padBottomPt: parseIns("bIns", 6),
                          padLeftPt: parseIns("lIns", 10),
                          padRightPt: parseIns("rIns", 10),
                          blocks: boxBlocks,
                        },
                      ],
                    },
                  ],
                });
              } else {
                const boxText = txbxList.map((tx) => getTextContent(tx).trim()).filter(Boolean).join(" ");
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

      for (const ch of r.children) {
        if (ch.kind === "element") processRunChild(ch);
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
      listMarkerStyle,
      inlines,
      anchorId,
    };
  };

  const parseTableLook = (tblPr: XmlElement | undefined) => {
    const look = tblPr ? firstChild(tblPr, "tblLook") : undefined;
    if (!look) {
      return { firstRow: true, lastRow: false, firstColumn: true, lastColumn: false, noHBand: false, noVBand: true };
    }
    const rawHex = parseInt(getAttr(look, "w:val") ?? "0", 16) || 0;
    const readFlag = (attr: string, bit: number, defVal: boolean): boolean => {
      const a = getAttr(look, attr);
      if (a !== undefined) return a === "1" || a.toLowerCase() === "true";
      if (rawHex > 0) return (rawHex & bit) !== 0;
      return defVal;
    };
    return {
      firstRow: readFlag("w:firstRow", 0x0020, true),
      lastRow: readFlag("w:lastRow", 0x0040, false),
      firstColumn: readFlag("w:firstColumn", 0x0080, false),
      lastColumn: readFlag("w:lastColumn", 0x0100, false),
      noHBand: readFlag("w:noHBand", 0x0200, false),
      noVBand: readFlag("w:noVBand", 0x0400, true),
    };
  };

  const parseTable = (
    tbl: XmlElement,
    partPath: string,
    collectOutline: boolean,
    storyFieldStack: ActiveField[],
  ): TableBlock => {
    tableCount++;
    const tblPr = firstChild(tbl, "tblPr");
    const tblStyleEl = tblPr ? firstChild(tblPr, "tblStyle") : undefined;
    const tblStyleId = tblStyleEl ? getAttr(tblStyleEl, "w:val") : undefined;
    const tblStyle = resolveTableStyle(tblStyleId);
    const look = parseTableLook(tblPr);
    const directBorders = parseBordersContainer(tblPr ? firstChild(tblPr, "tblBorders") : undefined, theme);
    let tblBorders: BoxBorders = { ...(tblStyle?.borders ?? {}), ...directBorders };
    // Word built-in TableGrid fallback when styles.xml omits explicit TableGrid borders
    if (
      tblStyleId &&
      /grid/i.test(tblStyleId) &&
      !tblBorders.top && !tblBorders.bottom && !tblBorders.left && !tblBorders.right && !tblBorders.insideH && !tblBorders.insideV
    ) {
      const gb: BorderSpec = { style: "single", widthPt: 0.5, color: "#BFBFBF" };
      tblBorders = { top: gb, bottom: gb, left: gb, right: gb, insideH: gb, insideV: gb };
    }
    const borderEntries = [tblBorders.top, tblBorders.bottom, tblBorders.left, tblBorders.right, tblBorders.insideH, tblBorders.insideV].filter(Boolean) as BorderSpec[];
    const hasExplicitBorders = borderEntries.length > 0;
    const isBorderless = hasExplicitBorders && borderEntries.every((b) => b.style === "none" || b.widthPt <= 0);
    const tblJcEl = tblPr ? firstChild(tblPr, "jc") : undefined;
    const tblJc = tblJcEl ? getAttr(tblJcEl, "w:val") : undefined;
    const align: "left" | "center" | "right" = tblJc === "center" ? "center" : tblJc === "right" ? "right" : "left";

    // Parse <w:tblW> (pct or dxa) and <w:tblInd>
    let tableWidthPt: number | undefined;
    let tableWidthPct: number | undefined;
    const tblWEl = tblPr ? firstChild(tblPr, "tblW") : undefined;
    if (tblWEl) {
      const wt = (getAttr(tblWEl, "w:type") ?? "dxa").toLowerCase();
      const wv = parseFloat(getAttr(tblWEl, "w:w") ?? "0");
      if (wt === "pct" && Number.isFinite(wv) && wv > 0) {
        tableWidthPct = Math.min(100, wv / 50); // 5000 = 100%
      } else if (wt === "dxa" && Number.isFinite(wv) && wv > 0) {
        tableWidthPt = wv / 20;
      }
    }
    const tblIndEl = tblPr ? firstChild(tblPr, "tblInd") : undefined;
    const indentLeftPt = tblIndEl ? Math.max(0, twipsToPt(getAttr(tblIndEl, "w:w"), 0)) : 0;

    // Default table cell padding (inherit from table style, then override from direct tblCellMar)
    const defaultCellPad = {
      top: tblStyle?.cellPad.top ?? 4,
      bottom: tblStyle?.cellPad.bottom ?? 4,
      left: tblStyle?.cellPad.left ?? 6,
      right: tblStyle?.cellPad.right ?? 6,
    };
    const tblCellMar = parseCellMarEl(tblPr ? firstChild(tblPr, "tblCellMar") : undefined);
    if (tblCellMar) {
      if (tblCellMar.top !== undefined) defaultCellPad.top = tblCellMar.top;
      if (tblCellMar.bottom !== undefined) defaultCellPad.bottom = tblCellMar.bottom;
      if (tblCellMar.left !== undefined) defaultCellPad.left = tblCellMar.left;
      if (tblCellMar.right !== undefined) defaultCellPad.right = tblCellMar.right;
    }

    const grid = firstChild(tbl, "tblGrid");
    const colWidthsPt: number[] = [];
    if (grid) {
      for (const gc of childElements(grid, "gridCol")) {
        colWidthsPt.push(Math.max(24, twipsToPt(getAttr(gc, "w:w"), 90)));
      }
    }

    // Collect <w:tr> rows including rows wrapped in <w:sdt><w:sdtContent> (very common in Word templates!)
    const trEls: XmlElement[] = [];
    const collectRows = (node: XmlElement) => {
      for (const ch of node.children) {
        if (ch.kind !== "element") continue;
        const ln = localName(ch.name);
        if (ln === "tr") trEls.push(ch);
        else if (ln === "sdt") {
          const sc = firstChild(ch, "sdtContent");
          if (sc) collectRows(sc);
        }
      }
    };
    collectRows(tbl);
    const totalRows = trEls.length;
    const rows: TableRowModel[] = [];

    // Build grid tracker to resolve vMerge rowSpans accurately!
    const vMergeOrigin = new Map<number, TableCellModel>(); // colIdx -> originating cell

    for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
      const tr = trEls[rIdx];
      const trPr = firstChild(tr, "trPr");
      const isHeader = !!trPr && !!firstChild(trPr, "tblHeader");
      const cantSplit = !!trPr && !!firstChild(trPr, "cantSplit");
      const trH = trPr ? firstChild(trPr, "trHeight") : undefined;
      let heightPt: number | undefined;
      let heightRule: TableRowModel["heightRule"];
      if (trH) {
        const hv = twipsToPt(getAttr(trH, "w:val"), 0);
        if (hv > 0) {
          heightPt = hv;
          const hr = (getAttr(trH, "w:hRule") ?? "atLeast").toLowerCase();
          heightRule = hr === "exact" ? "exact" : hr === "auto" ? "auto" : "atLeast";
        }
      }
      const gbEl = trPr ? firstChild(trPr, "gridBefore") : undefined;
      const gaEl = trPr ? firstChild(trPr, "gridAfter") : undefined;
      const gridBefore = Math.max(0, parseInt((gbEl ? getAttr(gbEl, "w:val") : undefined) ?? "0", 10) || 0);
      const gridAfter = Math.max(0, parseInt((gaEl ? getAttr(gaEl, "w:val") : undefined) ?? "0", 10) || 0);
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

      const tcEls = childElements(tr, "tc");
      const totalColsEst = Math.max(colWidthsPt.length, tcEls.length + gridBefore + gridAfter);

      for (const tc of tcEls) {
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

        // Resolve conditional table style cascade (ECMA-376 §17.7.6.1):
        // base -> vertBand -> horzBand -> firstCol/lastCol -> firstRow/lastRow -> corner cells -> direct tcPr
        let condBg: string | null = tblStyle?.bgColor ?? null;
        let condBorders: BoxBorders = {};
        let condVAlign: "top" | "center" | "bottom" = "top";
        const condPad = { ...defaultCellPad };
        const cellPprs: XmlElement[] = tblStyle ? [...tblStyle.pPrs] : [];
        const cellRprs: XmlElement[] = tblStyle ? [...tblStyle.rPrs] : [];

        if (tblStyle && tblStyle.conds.size > 0) {
          const isFirstRow = look.firstRow && rIdx === 0;
          const isLastRow = look.lastRow && rIdx === totalRows - 1 && totalRows > 1;
          const isFirstCol = look.firstColumn && colIdx === 0;
          const isLastCol = look.lastColumn && colIdx + colSpan >= totalColsEst && totalColsEst > 1;

          const activeConds: string[] = [];
          if (!look.noVBand && !isFirstCol && !isLastCol) {
            const vBandIdx = look.firstColumn ? colIdx - 1 : colIdx;
            activeConds.push(vBandIdx % 2 === 0 ? "band1Vert" : "band2Vert");
          }
          if (!look.noHBand && !isFirstRow && !isLastRow) {
            const hBandIdx = look.firstRow ? rIdx - 1 : rIdx;
            activeConds.push(hBandIdx % 2 === 0 ? "band1Horz" : "band2Horz");
          }
          if (isFirstCol) activeConds.push("firstCol");
          if (isLastCol) activeConds.push("lastCol");
          if (isFirstRow) activeConds.push("firstRow");
          if (isLastRow) activeConds.push("lastRow");
          if (isFirstRow && isFirstCol) activeConds.push("nwCell");
          if (isFirstRow && isLastCol) activeConds.push("neCell");
          if (isLastRow && isFirstCol) activeConds.push("swCell");
          if (isLastRow && isLastCol) activeConds.push("seCell");

          for (const key of activeConds) {
            const cond = tblStyle.conds.get(key);
            if (!cond) continue;
            if (cond.bgColor) condBg = cond.bgColor;
            condBorders = { ...condBorders, ...cond.borders };
            if (cond.vAlign) condVAlign = cond.vAlign;
            if (cond.cellPad) {
              if (cond.cellPad.top !== undefined) condPad.top = cond.cellPad.top;
              if (cond.cellPad.bottom !== undefined) condPad.bottom = cond.cellPad.bottom;
              if (cond.cellPad.left !== undefined) condPad.left = cond.cellPad.left;
              if (cond.cellPad.right !== undefined) condPad.right = cond.cellPad.right;
            }
            for (const cp of cond.pPrs) cellPprs.push(cp);
            for (const cr of cond.rPrs) cellRprs.push(cr);
          }
        }

        const directShd = tcPr ? resolveShdColor(firstChild(tcPr, "shd"), theme) : null;
        const bgColor = directShd ?? condBg;
        const directTcBorders = parseBordersContainer(tcPr ? firstChild(tcPr, "tcBorders") : undefined, theme);
        const tcBorders: BoxBorders = { ...condBorders, ...directTcBorders };
        const directTcMar = parseCellMarEl(tcPr ? firstChild(tcPr, "tcMar") : undefined);
        if (directTcMar) {
          if (directTcMar.top !== undefined) condPad.top = directTcMar.top;
          if (directTcMar.bottom !== undefined) condPad.bottom = directTcMar.bottom;
          if (directTcMar.left !== undefined) condPad.left = directTcMar.left;
          if (directTcMar.right !== undefined) condPad.right = directTcMar.right;
        }
        const vAlignEl = tcPr ? firstChild(tcPr, "vAlign") : undefined;
        const vAlignRaw = vAlignEl ? (getAttr(vAlignEl, "w:val") ?? condVAlign).toLowerCase() : condVAlign;
        const vAlign: "top" | "center" | "bottom" = vAlignRaw === "center" ? "center" : vAlignRaw === "bottom" ? "bottom" : "top";

        const cellStyleCtx: CellStyleContext | undefined =
          cellPprs.length > 0 || cellRprs.length > 0 ? { pPrs: cellPprs, rPrs: cellRprs } : undefined;

        const blocks: DocBlock[] = [];
        const walkCellChildren = (cellContainer: XmlElement) => {
          for (const ch of cellContainer.children) {
            if (ch.kind !== "element") continue;
            const ln = localName(ch.name);
            if (ln === "p") {
              const extra: DocBlock[] = [];
              blocks.push(parseParagraph(ch, partPath, collectOutline, storyFieldStack, cellStyleCtx, extra));
              for (const eb of extra) blocks.push(eb);
            } else if (ln === "tbl") {
              blocks.push(parseTable(ch, partPath, collectOutline, storyFieldStack));
            } else if (ln === "sdt") {
              const sc = firstChild(ch, "sdtContent");
              if (sc) walkCellChildren(sc);
            }
          }
        };
        walkCellChildren(tc);

        const cell: TableCellModel = {
          colSpan,
          rowSpan: 1,
          skipped: false,
          widthPt,
          bgColor,
          borders: tcBorders,
          vAlign,
          padTopPt: condPad.top,
          padBottomPt: condPad.bottom,
          padLeftPt: condPad.left,
          padRightPt: condPad.right,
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

      rows.push({ isHeader, cantSplit, heightPt, heightRule, cells: rowCells });
    }

    // Ensure colWidthsPt covers the widest row across ALL rows (prevents right-side cells from jumping back to tableLeft!)
    const maxColsAcrossRows = rows.reduce(
      (mx, row) => Math.max(mx, row.cells.reduce((s, c) => s + c.colSpan, 0)),
      0,
    );
    if (colWidthsPt.length < maxColsAcrossRows && rows.length > 0) {
      for (const row of rows) {
        let ci = 0;
        for (const c of row.cells) {
          const perCol = Math.max(24, c.widthPt / Math.max(1, c.colSpan));
          for (let k = 0; k < c.colSpan; k++) {
            if (colWidthsPt[ci + k] === undefined) colWidthsPt[ci + k] = perCol;
          }
          ci += c.colSpan;
        }
      }
      while (colWidthsPt.length < maxColsAcrossRows) colWidthsPt.push(60);
    }

    const totalWidthPt = colWidthsPt.reduce((a, b) => a + b, 0) || 468;
    return {
      kind: "table",
      colWidthsPt,
      totalWidthPt,
      tableWidthPt,
      tableWidthPct,
      indentLeftPt,
      align,
      borders: tblBorders,
      hasExplicitBorders,
      isBorderless,
      rows,
    };
  };

  const parseBlocksFromContainer = (
    container: XmlElement,
    partPath: string,
    collectOutline: boolean,
    storyFieldStack: ActiveField[] = [],
  ): DocBlock[] => {
    const blocks: DocBlock[] = [];
    for (const ch of container.children) {
      if (ch.kind !== "element") continue;
      const ln = localName(ch.name);
      if (ln === "p") {
        const extra: DocBlock[] = [];
        blocks.push(parseParagraph(ch, partPath, collectOutline, storyFieldStack, undefined, extra));
        for (const eb of extra) blocks.push(eb);
      } else if (ln === "tbl") {
        blocks.push(parseTable(ch, partPath, collectOutline, storyFieldStack));
      } else if (ln === "sdt") {
        const sc = firstChild(ch, "sdtContent");
        if (sc) blocks.push(...parseBlocksFromContainer(sc, partPath, collectOutline, storyFieldStack));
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
    let columns: SectionColumns = { count: 1, spacePt: 36, sep: false };
    let titlePg = false;
    let pgNumStart: number | undefined;
    let pgNumFmt: string | undefined;
    let pageBorders: PageBordersSpec | undefined;
    let headerBlocks: DocBlock[] = [];
    let footerBlocks: DocBlock[] = [];
    let firstHeaderBlocks: DocBlock[] = [];
    let firstFooterBlocks: DocBlock[] = [];
    let evenHeaderBlocks: DocBlock[] = [];
    let evenFooterBlocks: DocBlock[] = [];

    const loadRefPart = (refEl: XmlElement | undefined): DocBlock[] => {
      if (!refEl) return [];
      const rid = getAttr(refEl, "r:id");
      const rel = rid ? mainRelById.get(rid) : undefined;
      if (!rel || rel.targetMode) return [];
      const hp = safeDecodeOpcPath(resolveOpcTarget(mainRelsPath, rel.target));
      const hDoc = opc.xmlDocs.get(hp);
      return hDoc ? parseBlocksFromContainer(hDoc, hp, false) : [];
    };

    if (sectPr) {
      const pgSz = firstChild(sectPr, "pgSz");
      if (pgSz) {
        widthPt = twipsToPt(getAttr(pgSz, "w:w"), 612);
        heightPt = twipsToPt(getAttr(pgSz, "w:h"), 792);
        const orient = (getAttr(pgSz, "w:orient") ?? "").toLowerCase();
        if (orient === "landscape" && heightPt > widthPt) {
          const tmp = widthPt;
          widthPt = heightPt;
          heightPt = tmp;
        }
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

      const colsEl = firstChild(sectPr, "cols");
      if (colsEl) {
        const num = Math.max(1, Math.min(4, parseInt(getAttr(colsEl, "w:num") ?? "1", 10) || 1));
        const spacePt = Math.max(6, twipsToPt(getAttr(colsEl, "w:space"), 36));
        const sep = parseBoolToggle(colsEl) === false ? false : (getAttr(colsEl, "w:sep") === "1" || getAttr(colsEl, "w:sep") === "true");
        const colChildren = childElements(colsEl, "col");
        const widthsPt =
          colChildren.length === num && getAttr(colsEl, "w:equalWidth") === "0"
            ? colChildren.map((c) => Math.max(48, twipsToPt(getAttr(c, "w:w"), 180)))
            : undefined;
        columns = { count: num, spacePt, widthsPt, sep };
      }

      const tpEl = firstChild(sectPr, "titlePg");
      if (tpEl) titlePg = parseBoolToggle(tpEl) ?? true;

      const pgNumEl = firstChild(sectPr, "pgNumType");
      if (pgNumEl) {
        const st = parseInt(getAttr(pgNumEl, "w:start") ?? "", 10);
        if (Number.isFinite(st) && st >= 0) pgNumStart = st;
        const fmt = getAttr(pgNumEl, "w:fmt");
        if (fmt) pgNumFmt = fmt;
      }

      const pgBdrEl = firstChild(sectPr, "pgBorders");
      if (pgBdrEl) {
        const parsed = parseBordersContainer(pgBdrEl, theme);
        const offsetFrom = (getAttr(pgBdrEl, "w:offsetFrom") ?? "text").toLowerCase() === "page" ? "page" : "text";
        const firstSide = firstChild(pgBdrEl, "top") ?? firstChild(pgBdrEl, "left");
        const spacePt = firstSide ? Math.max(0, parseFloat(getAttr(firstSide, "w:space") ?? "24") || 24) : 24;
        if (parsed.top || parsed.bottom || parsed.left || parsed.right) {
          pageBorders = { ...parsed, offsetFrom, spacePt };
        }
      }

      const hdrRefs = childElements(sectPr, "headerReference");
      headerBlocks = loadRefPart(hdrRefs.find((h) => getAttr(h, "w:type") === "default") ?? hdrRefs[0]);
      firstHeaderBlocks = loadRefPart(hdrRefs.find((h) => getAttr(h, "w:type") === "first"));
      evenHeaderBlocks = loadRefPart(hdrRefs.find((h) => getAttr(h, "w:type") === "even"));

      const ftrRefs = childElements(sectPr, "footerReference");
      footerBlocks = loadRefPart(ftrRefs.find((f) => getAttr(f, "w:type") === "default") ?? ftrRefs[0]);
      firstFooterBlocks = loadRefPart(ftrRefs.find((f) => getAttr(f, "w:type") === "first"));
      evenFooterBlocks = loadRefPart(ftrRefs.find((f) => getAttr(f, "w:type") === "even"));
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
      columns,
      titlePg,
      pgNumStart,
      pgNumFmt,
      pageBorders,
      headerBlocks,
      footerBlocks,
      firstHeaderBlocks,
      firstFooterBlocks,
      evenHeaderBlocks,
      evenFooterBlocks,
      blocks,
    };
  };

  const sections: DocSection[] = [];
  if (mainBody) {
    let curBlocks: DocBlock[] = [];
    let finalSectPr: XmlElement | undefined;
    const mainStoryFields: ActiveField[] = [];

    for (const ch of mainBody.children) {
      if (ch.kind !== "element") continue;
      const ln = localName(ch.name);
      if (ln === "sectPr") {
        finalSectPr = ch;
      } else if (ln === "p") {
        const extra: DocBlock[] = [];
        const pb = parseParagraph(ch, opc.mainDocumentPath, true, mainStoryFields, undefined, extra);
        const pPr = firstChild(ch, "pPr");
        const pSect = pPr ? firstChild(pPr, "sectPr") : undefined;
        if (pSect) {
          const btEl = firstChild(pSect, "type");
          const bt = (btEl ? getAttr(btEl, "w:val") : undefined) ?? "nextPage";
          pb.sectionBreakAfter = bt;
          curBlocks.push(pb);
          for (const eb of extra) curBlocks.push(eb);
          sections.push(buildSectionFromSectPr(pSect, curBlocks));
          curBlocks = [];
        } else {
          curBlocks.push(pb);
          for (const eb of extra) curBlocks.push(eb);
        }
      } else if (ln === "tbl") {
        curBlocks.push(parseTable(ch, opc.mainDocumentPath, true, mainStoryFields));
      } else if (ln === "sdt") {
        const sc = firstChild(ch, "sdtContent");
        if (sc) curBlocks.push(...parseBlocksFromContainer(sc, opc.mainDocumentPath, true, mainStoryFields));
      }
    }

    if (curBlocks.length > 0 || sections.length === 0) {
      sections.push(buildSectionFromSectPr(finalSectPr, curBlocks));
    }
    // ECMA-376 §17.10.5 Header/Footer link-to-previous inheritance across sections
    for (let si = 1; si < sections.length; si++) {
      const prev = sections[si - 1];
      const cur = sections[si];
      if (cur.headerBlocks.length === 0 && prev.headerBlocks.length > 0) cur.headerBlocks = prev.headerBlocks;
      if (cur.footerBlocks.length === 0 && prev.footerBlocks.length > 0) cur.footerBlocks = prev.footerBlocks;
      if (cur.firstHeaderBlocks.length === 0 && prev.firstHeaderBlocks.length > 0) cur.firstHeaderBlocks = prev.firstHeaderBlocks;
      if (cur.firstFooterBlocks.length === 0 && prev.firstFooterBlocks.length > 0) cur.firstFooterBlocks = prev.firstFooterBlocks;
      if (cur.evenHeaderBlocks.length === 0 && prev.evenHeaderBlocks.length > 0) cur.evenHeaderBlocks = prev.evenHeaderBlocks;
      if (cur.evenFooterBlocks.length === 0 && prev.evenFooterBlocks.length > 0) cur.evenFooterBlocks = prev.evenFooterBlocks;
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
    defaultTabStopPt,
    evenAndOddHeaders,
    pageBackgroundColor,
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
