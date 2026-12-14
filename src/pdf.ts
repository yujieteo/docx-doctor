import type {
  BorderSpec,
  DocBlock,
  DocLink,
  DocModel,
  ParagraphBlock,
  ResolvedRunStyle,
  TableBlock,
} from "./model";
import { inspectAndRepairMedia } from "./media";
import { deflateZlib, encodeUtf8 } from "./zip";

export interface PdfBuildResult {
  pdfBytes: Uint8Array;
  pageCount: number;
  bookmarkPages: Map<string, number>; // bookmarkName -> 1-based page number
  externalLinkCount: number;
  internalLinkCount: number;
  outlineCount: number;
}

// ============================================================================
// Standard PDF Type-1 Font Definitions & AFM Width Tables (1000-unit em)
// ============================================================================

type PdfFontKey =
  | "F1" | "F2" | "F3" | "F4"   // Helvetica, Bold, Oblique, BoldOblique
  | "F5" | "F6" | "F7" | "F8"   // Times-Roman, Bold, Italic, BoldItalic
  | "F9" | "F10" | "F11" | "F12"; // Courier, Bold, Oblique, BoldOblique

const PDF_FONTS: Record<PdfFontKey, string> = {
  F1: "Helvetica",
  F2: "Helvetica-Bold",
  F3: "Helvetica-Oblique",
  F4: "Helvetica-BoldOblique",
  F5: "Times-Roman",
  F6: "Times-Bold",
  F7: "Times-Italic",
  F8: "Times-BoldItalic",
  F9: "Courier",
  F10: "Courier-Bold",
  F11: "Courier-Oblique",
  F12: "Courier-BoldOblique",
};

// Standard Helvetica widths for ASCII 32..126
const HELV_WIDTHS = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
  556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];

const TIMES_WIDTHS = [
  250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278,
  500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
  921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
  556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
  333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
  500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
];

function pickFont(style: ResolvedRunStyle): PdfFontKey {
  const ff = style.fontFamily.toLowerCase();
  const isMono = /courier|consolas|menlo|monaco|mono|code/i.test(ff);
  const isSerif = !isMono && /times|georgia|cambria|garamond|palatino|serif/i.test(ff);
  if (isMono) {
    if (style.bold && style.italic) return "F12";
    if (style.bold) return "F10";
    if (style.italic) return "F11";
    return "F9";
  }
  if (isSerif) {
    if (style.bold && style.italic) return "F8";
    if (style.bold) return "F6";
    if (style.italic) return "F7";
    return "F5";
  }
  if (style.bold && style.italic) return "F4";
  if (style.bold) return "F2";
  if (style.italic) return "F3";
  return "F1";
}

// Map Unicode to WinAnsi byte (0x20..0xFF) or safe ASCII transliteration
const UNICODE_TO_WINANSI: Record<number, number> = {
  0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85,
  0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88, 0x2030: 0x89, 0x0160: 0x8a,
  0x2039: 0x8b, 0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92,
  0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97,
  0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a, 0x203a: 0x9b, 0x0153: 0x9c,
  0x017e: 0x9e, 0x0178: 0x9f,
};

const UNICODE_TRANSLIT: Record<string, string> = {
  "\u2011": "-", "\u2010": "-", "\u2212": "-",
  "\u00ad": "",
  "\u2192": "->", "\u2190": "<-", "\u2194": "<->", "\u21d2": "=>",
  "\u21b5": "[CR]", "\u21a9": "^",
  "\u2264": "<=", "\u2265": ">=", "\u2260": "!=", "\u2248": "~=",
  "\u221e": "inf", "\u221a": "sqrt", "\u2211": "Sum", "\u222b": "Int",
  "\u25e6": "-", "\u25aa": "*", "\u25cf": "\u2022", "\u25a0": "*",
  "\u03b1": "alpha", "\u03b2": "beta", "\u03b3": "gamma", "\u03b4": "delta",
  "\u03c0": "pi", "\u03c3": "sigma", "\u03a3": "Sigma", "\u0394": "Delta",
  "\u03bb": "lambda", "\u03bc": "u", "\u03b8": "theta", "\u03c9": "omega",
};

function toWinAnsiBytes(text: string): number[] {
  const bytes: number[] = [];
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const cp = ch.charCodeAt(0);
    if (cp >= 0x20 && cp <= 0x7e) {
      bytes.push(cp);
    } else if (cp === 0xa0) {
      bytes.push(0x20);
    } else if (cp >= 0xa1 && cp <= 0xff) {
      bytes.push(cp);
    } else if (UNICODE_TO_WINANSI[cp] !== undefined) {
      bytes.push(UNICODE_TO_WINANSI[cp]);
    } else if (UNICODE_TRANSLIT[ch] !== undefined) {
      const rep = UNICODE_TRANSLIT[ch];
      for (let k = 0; k < rep.length; k++) {
        const rc = rep.charCodeAt(k);
        if (rc >= 0x20 && rc <= 0x7e) bytes.push(rc);
        else if (UNICODE_TO_WINANSI[rc] !== undefined) bytes.push(UNICODE_TO_WINANSI[rc]);
      }
    } else if (cp === 0x09) {
      bytes.push(0x20, 0x20, 0x20, 0x20);
    } else if (cp >= 0xd800 && cp <= 0xdfff) {
      // Surrogate pair (emoji, etc.) -> skip pair cleanly
      if (cp <= 0xdbff && i + 1 < text.length) i++;
    } else {
      // Fallback: strip diacritics via NFKD if Latin extended
      const nfkd = ch.normalize("NFKD").replace(/[\u0300-\u036f]/g, "");
      if (nfkd.length > 0 && nfkd.charCodeAt(0) >= 0x20 && nfkd.charCodeAt(0) <= 0x7e) {
        bytes.push(nfkd.charCodeAt(0));
      } else {
        bytes.push(0x3f); // '?'
      }
    }
  }
  return bytes;
}

function pdfLiteralString(text: string): string {
  const len = text.length;
  // Fast path: check if pure printable ASCII without '(', ')', '\\'
  let cleanAscii = true;
  let allAscii = true;
  for (let i = 0; i < len; i++) {
    const c = text.charCodeAt(i);
    if (c < 0x20 || c > 0x7e) {
      allAscii = false;
      cleanAscii = false;
      break;
    }
    if (c === 0x28 || c === 0x29 || c === 0x5c) {
      cleanAscii = false;
    }
  }
  if (cleanAscii) return "(" + text + ")";
  if (allAscii) {
    let out = "(";
    let segStart = 0;
    for (let i = 0; i < len; i++) {
      const c = text.charCodeAt(i);
      if (c === 0x28 || c === 0x29 || c === 0x5c) {
        if (i > segStart) out += text.slice(segStart, i);
        out += "\\" + text[i];
        segStart = i + 1;
      }
    }
    if (segStart < len) out += text.slice(segStart);
    return out + ")";
  }
  const bytes = toWinAnsiBytes(text);
  let out = "(";
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i];
    if (b === 0x28) out += "\\(";
    else if (b === 0x29) out += "\\)";
    else if (b === 0x5c) out += "\\\\";
    else if (b >= 0x20 && b <= 0x7e) out += String.fromCharCode(b);
    else out += "\\" + b.toString(8).padStart(3, "0");
  }
  return out + ")";
}

function pdfAsciiString(text: string): string {
  let out = "(";
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c === 0x28) out += "\\(";
    else if (c === 0x29) out += "\\)";
    else if (c === 0x5c) out += "\\\\";
    else if (c >= 0x20 && c <= 0x7e) out += text[i];
    else out += encodeURIComponent(text[i]);
  }
  return out + ")";
}

function measureTextPt(text: string, font: PdfFontKey, fontSizePt: number): number {
  const len = text.length;
  if (len === 0) return 0;
  const isMono = font === "F9" || font === "F10" || font === "F11" || font === "F12";
  const isSerif = font === "F5" || font === "F6" || font === "F7" || font === "F8";
  const isBold = font === "F2" || font === "F4" || font === "F6" || font === "F8";
  const table = isSerif ? TIMES_WIDTHS : HELV_WIDTHS;
  const boldMul = isBold ? 1.055 : 1.0;

  // Zero-allocation ASCII fast path (covers ~99% of words without allocating a byte array!)
  let units = 0;
  for (let i = 0; i < len; i++) {
    const c = text.charCodeAt(i);
    if (c >= 32 && c <= 126) {
      units += isMono ? 600 : table[c - 32];
    } else {
      // Non-ASCII character found: delegate to WinAnsi byte measurement
      const bytes = toWinAnsiBytes(text);
      if (isMono) return bytes.length * 0.6 * fontSizePt;
      let u = 0;
      for (let k = 0; k < bytes.length; k++) {
        const b = bytes[k];
        u += (b >= 32 && b <= 126) ? table[b - 32] : 556;
      }
      return (u / 1000) * fontSizePt * boldMul;
    }
  }
  if (isMono) return len * 0.6 * fontSizePt;
  return (units / 1000) * fontSizePt * boldMul;
}

const RGB_STR_CACHE = new Map<string, string>();
function hexToRgbStr(hex: string): string {
  let cached = RGB_STR_CACHE.get(hex);
  if (cached !== undefined) return cached;
  const [r, g, b] = hexToRgb01(hex);
  cached = `${fmt(r)} ${fmt(g)} ${fmt(b)}`;
  RGB_STR_CACHE.set(hex, cached);
  return cached;
}

function hexToRgb01(hex: string): [number, number, number] {
  const clean = hex.startsWith("#") ? hex.slice(1) : hex;
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return [0.07, 0.09, 0.15];
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  return [r, g, b];
}

function fmt(n: number): string {
  if (!Number.isFinite(n)) return "0";
  return String(Math.round(n * 100) / 100);
}

// ============================================================================
// Image Decoding for PDF XObjects (JPEG direct + Canvas/Flate for PNG/GIF/WebP)
// ============================================================================

interface PdfImageResource {
  name: string; // e.g. Im1
  width: number;
  height: number;
  isJpeg: boolean;
  colorSpace: "/DeviceRGB" | "/DeviceGray" | "/DeviceCMYK";
  data: Uint8Array; // raw JPEG bytes or compressed/raw RGB bytes
  compressed: boolean;
  alphaData?: Uint8Array;
  alphaCompressed?: boolean;
}

async function preparePdfImage(bytes: Uint8Array, mime: string, name: string): Promise<PdfImageResource | null> {
  const insp = inspectAndRepairMedia(bytes);
  if (!insp.valid) return null;
  const effectiveBytes = insp.repairedBytes ?? bytes;

  // 1. Direct lossless JPEG passthrough (/Filter /DCTDecode) with exact ColorSpace!
  if (insp.format === "jpeg" && insp.width > 0 && insp.height > 0) {
    const cs: PdfImageResource["colorSpace"] =
      insp.jpegComponents === 1 ? "/DeviceGray" : insp.jpegComponents === 4 ? "/DeviceCMYK" : "/DeviceRGB";
    return {
      name,
      width: insp.width,
      height: insp.height,
      isJpeg: true,
      colorSpace: cs,
      data: effectiveBytes,
      compressed: false,
    };
  }

  // Non-browser vector formats (EMF/WMF/TIFF) are drawn as clean framed vector placeholder boxes in PDF
  if (!insp.browserRenderable) {
    return null;
  }

  // 2. Browser Canvas decode (handles PNG, GIF, BMP, WebP, SVG cleanly!)
  if (typeof document !== "undefined" && typeof Blob !== "undefined" && typeof URL !== "undefined") {
    try {
      const blob = new Blob([effectiveBytes as unknown as BlobPart], { type: insp.mime || mime });
      const url = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error("Image decode failed"));
          el.src = url;
        });
        const w = img.naturalWidth || img.width;
        const h = img.naturalHeight || img.height;
        if (w > 0 && h > 0) {
          const canvas = document.createElement("canvas");
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext("2d");
          if (ctx) {
            ctx.drawImage(img, 0, 0, w, h);
            const rgba = ctx.getImageData(0, 0, w, h).data;
            const rgb = new Uint8Array(w * h * 3);
            const alpha = new Uint8Array(w * h);
            let hasTransparency = false;
            for (let i = 0, p = 0; i < w * h; i++, p += 4) {
              rgb[i * 3] = rgba[p];
              rgb[i * 3 + 1] = rgba[p + 1];
              rgb[i * 3 + 2] = rgba[p + 2];
              alpha[i] = rgba[p + 3];
              if (rgba[p + 3] < 255) hasTransparency = true;
            }
            const compRgb = await deflateZlib(rgb);
            let compAlpha: Uint8Array | undefined;
            if (hasTransparency) {
              compAlpha = (await deflateZlib(alpha)) ?? alpha;
            }
            return {
              name,
              width: w,
              height: h,
              isJpeg: false,
              colorSpace: "/DeviceRGB",
              data: compRgb ?? rgb,
              compressed: !!compRgb,
              alphaData: hasTransparency ? compAlpha : undefined,
              alphaCompressed: hasTransparency ? compAlpha !== alpha : undefined,
            };
          }
        }
      } finally {
        URL.revokeObjectURL(url);
      }
    } catch {
      // Fall through to fallback
    }
  }

  // 3. Fallback when running headless without canvas (e.g. Bun unit test)
  if (insp.width > 0 && insp.height > 0) {
    const w = Math.min(insp.width, 64);
    const h = Math.min(insp.height, 64);
    const rgb = new Uint8Array(w * h * 3);
    for (let i = 0; i < w * h; i++) {
      rgb[i * 3] = 226;
      rgb[i * 3 + 1] = 232;
      rgb[i * 3 + 2] = 240;
    }
    const comp = await deflateZlib(rgb);
    return {
      name,
      width: w,
      height: h,
      isJpeg: false,
      colorSpace: "/DeviceRGB",
      data: comp ?? rgb,
      compressed: !!comp,
    };
  }
  return null;
}

// ============================================================================
// Two-Pass PDF Layout Engine
// ============================================================================

interface PdfAnnotSpec {
  kind: "uri" | "goto";
  rect: [number, number, number, number]; // [x1, y1, x2, y2] in PDF coords (origin bottom-left)
  uri?: string;
  targetAnchor?: string;
}

interface PdfPageBuffer {
  widthPt: number;
  heightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  headerDistPt: number;
  footerDistPt: number;
  headerBlocks: DocBlock[];
  footerBlocks: DocBlock[];
  ops: string[];
  annots: PdfAnnotSpec[];
  usedImages: Set<string>;
}

interface AnchorDest {
  pageIndex: number; // 0-based
  x: number;
  y: number; // PDF coordinate (from bottom)
}

interface LayoutAtom {
  kind: "word" | "space" | "tab" | "break" | "image" | "placeholder" | "bookmark";
  text?: string;
  font?: PdfFontKey;
  fontSizePt?: number;
  style?: ResolvedRunStyle;
  widthPt: number;
  heightPt: number;
  link?: DocLink;
  fieldKind?: string;
  fieldTarget?: string;
  imgName?: string;
  imgW?: number;
  imgH?: number;
  placeholderLabel?: string;
  anchorName?: string;
  anchorSelfId?: string;
  breakType?: "line" | "page" | "column";
}

function tokenizeParagraphAtoms(
  p: ParagraphBlock,
  imageMap: Map<string, PdfImageResource>,
  resolveDynamicText: (fieldKind?: string, fieldTarget?: string, fallback?: string) => string,
): LayoutAtom[] {
  const atoms: LayoutAtom[] = [];
  for (const inl of p.inlines) {
    if (inl.kind === "bookmark") {
      if (inl.edge === "start" && inl.name) {
        atoms.push({ kind: "bookmark", widthPt: 0, heightPt: 0, anchorName: inl.name });
      }
      continue;
    }
    if (inl.kind === "break") {
      atoms.push({ kind: "break", widthPt: 0, heightPt: p.style.runDefaults.fontSizePt * p.style.lineHeight, breakType: inl.breakType });
      continue;
    }
    if (inl.kind === "tab") {
      const font = pickFont(inl.style);
      atoms.push({ kind: "tab", widthPt: 24, heightPt: inl.style.fontSizePt, font, fontSizePt: inl.style.fontSizePt, style: inl.style, link: inl.link });
      continue;
    }
    if (inl.kind === "image") {
      const res = imageMap.get(inl.mediaPath);
      if (res) {
        atoms.push({
          kind: "image",
          widthPt: inl.widthPt,
          heightPt: inl.heightPt,
          imgName: res.name,
          imgW: inl.widthPt,
          imgH: inl.heightPt,
          link: inl.link,
        });
      } else {
        // Legacy EMF/WMF/TIFF vector figure: render clean framed vector box in PDF!
        const w = Math.min(440, Math.max(120, inl.widthPt));
        const h = Math.min(200, Math.max(40, inl.heightPt));
        atoms.push({
          kind: "placeholder",
          widthPt: w,
          heightPt: h,
          imgW: w,
          imgH: h,
          placeholderLabel: `[${inl.format.toUpperCase()} Figure: ${inl.alt.slice(0, 48)}]`,
          link: inl.link,
        });
      }
      continue;
    }
    if (inl.kind === "footnoteRef") {
      const st: ResolvedRunStyle = {
        ...p.style.runDefaults,
        fontSizePt: Math.max(7, p.style.runDefaults.fontSizePt * 0.72),
        vertAlign: "superscript",
        color: "#1D4ED8",
        bold: true,
      };
      const font = pickFont(st);
      const prefix = inl.noteType === "footnote" ? "fn" : "en";
      atoms.push({
        kind: "word",
        text: inl.label,
        font,
        fontSizePt: st.fontSizePt,
        style: st,
        widthPt: measureTextPt(inl.label, font, st.fontSizePt),
        heightPt: p.style.runDefaults.fontSizePt,
        link: { kind: "internal", anchor: `${prefix}-${inl.id}` },
        anchorSelfId: `${prefix}ref-${inl.id}`,
      });
      continue;
    }
    if (inl.kind === "math") {
      const st: ResolvedRunStyle = { ...p.style.runDefaults, fontFamily: "Times-Italic", italic: true };
      const font = pickFont(st);
      atoms.push({
        kind: "word",
        text: inl.text,
        font,
        fontSizePt: st.fontSizePt,
        style: st,
        widthPt: measureTextPt(inl.text, font, st.fontSizePt),
        heightPt: st.fontSizePt,
      });
      continue;
    }
    if (inl.kind === "text") {
      if (inl.style.vanish) continue;
      const effSize = inl.style.vertAlign === "baseline" ? inl.style.fontSizePt : Math.max(6.5, inl.style.fontSizePt * 0.72);
      const font = pickFont(inl.style);
      const resolved = resolveDynamicText(inl.fieldKind, inl.fieldTarget, inl.text);
      const singleSpaceW = measureTextPt(" ", font, effSize);
      // Zero-RegExp charCode tokenizer splitting whitespace vs non-whitespace runs
      const rLen = resolved.length;
      let idx = 0;
      while (idx < rLen) {
        const start = idx;
        const c0 = resolved.charCodeAt(idx);
        const isSpace = c0 === 32 || c0 === 9 || c0 === 10 || c0 === 13 || c0 === 160;
        idx++;
        while (idx < rLen) {
          const c = resolved.charCodeAt(idx);
          const sp = c === 32 || c === 9 || c === 10 || c === 13 || c === 160;
          if (sp !== isSpace) break;
          idx++;
        }
        const tok = resolved.slice(start, idx);
        const w = isSpace && tok.length === 1 && c0 === 32 ? singleSpaceW : measureTextPt(tok, font, effSize);
        atoms.push({
          kind: isSpace ? "space" : "word",
          text: tok,
          font,
          fontSizePt: effSize,
          style: inl.style,
          widthPt: w,
          heightPt: inl.style.fontSizePt,
          link: inl.link,
          fieldKind: inl.fieldKind,
          fieldTarget: inl.fieldTarget,
        });
      }
    }
  }
  return atoms;
}

interface WrappedLine {
  atoms: LayoutAtom[];
  widthPt: number;
  heightPt: number;
  maxFontPt: number;
  isFirstLine: boolean;
  endsWithHardBreak: boolean;
}

function wrapAtoms(
  atoms: LayoutAtom[],
  firstLineMaxW: number,
  contLineMaxW: number,
  defaultFontPt: number,
  lineHeightMul: number,
): WrappedLine[] {
  const lines: WrappedLine[] = [];
  let cur: LayoutAtom[] = [];
  let curW = 0;
  let maxF = defaultFontPt;
  let maxImgH = 0;
  let isFirst = true;

  const flush = (hardBreak: boolean) => {
    // Trim trailing spaces
    while (cur.length > 0 && cur[cur.length - 1].kind === "space") {
      const sp = cur.pop()!;
      curW -= sp.widthPt;
    }
    const lineH = Math.max(maxF * lineHeightMul, maxImgH > 0 ? maxImgH + 4 : 0);
    lines.push({
      atoms: cur,
      widthPt: Math.max(0, curW),
      heightPt: lineH,
      maxFontPt: maxF,
      isFirstLine: isFirst,
      endsWithHardBreak: hardBreak,
    });
    cur = [];
    curW = 0;
    maxF = defaultFontPt;
    maxImgH = 0;
    isFirst = false;
  };

  for (const atom of atoms) {
    if (atom.kind === "break") {
      if (atom.breakType === "line") {
        flush(true);
      } else {
        // Page/column breaks handled by outer block engine if split; treat as flush
        flush(true);
        lines.push({
          atoms: [atom],
          widthPt: 0,
          heightPt: 0,
          maxFontPt: defaultFontPt,
          isFirstLine: false,
          endsWithHardBreak: true,
        });
      }
      continue;
    }
    if (atom.kind === "bookmark") {
      cur.push(atom);
      continue;
    }

    const availW = Math.max(24, isFirst ? firstLineMaxW : contLineMaxW);

    // Clamp oversized image or placeholder to available width proportionally
    if ((atom.kind === "image" || atom.kind === "placeholder") && atom.imgW && atom.imgH && atom.imgW > availW) {
      const scale = availW / atom.imgW;
      atom.imgW = availW;
      atom.imgH = atom.imgH * scale;
      atom.widthPt = atom.imgW;
      atom.heightPt = atom.imgH;
    }

    // Break very long single word if wider than line
    if (atom.kind === "word" && atom.text && atom.widthPt > availW && cur.length === 0) {
      let rem = atom.text;
      while (rem.length > 0) {
        let cut = rem.length;
        while (cut > 1 && measureTextPt(rem.slice(0, cut), atom.font!, atom.fontSizePt!) > availW) {
          cut--;
        }
        const part = rem.slice(0, cut);
        const pw = measureTextPt(part, atom.font!, atom.fontSizePt!);
        cur.push({ ...atom, text: part, widthPt: pw });
        curW += pw;
        maxF = Math.max(maxF, atom.heightPt);
        rem = rem.slice(cut);
        if (rem.length > 0) flush(false);
      }
      continue;
    }

    if (cur.length > 0 && curW + atom.widthPt > availW && atom.kind !== "space") {
      flush(false);
    }

    // Skip leading space on wrapped line
    if (cur.length === 0 && atom.kind === "space") continue;

    cur.push(atom);
    curW += atom.widthPt;
    if (atom.kind === "image" || atom.kind === "placeholder") {
      maxImgH = Math.max(maxImgH, atom.heightPt);
    } else {
      maxF = Math.max(maxF, atom.heightPt);
    }
  }

  if (cur.length > 0 || lines.length === 0) {
    flush(true);
  }
  return lines;
}

function drawBorderLine(ops: string[], x1: number, y1: number, x2: number, y2: number, b: BorderSpec | undefined) {
  if (!b || b.style === "none" || b.widthPt <= 0) return;
  const rgb = hexToRgbStr(b.color);
  const dash = b.style === "dashed" ? "[4 2] 0 d " : b.style === "dotted" ? "[1 2] 0 d " : "";
  ops.push(`q ${fmt(b.widthPt)} w ${rgb} RG ${dash}${fmt(x1)} ${fmt(y1)} m ${fmt(x2)} ${fmt(y2)} l S Q`);
}

function drawCellBordersBatched(
  ops: string[],
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  topB: BorderSpec | undefined,
  botB: BorderSpec | undefined,
  leftB: BorderSpec | undefined,
  rightB: BorderSpec | undefined,
) {
  // Fast path: all 4 sides share identical solid border -> single `re S` rectangle operator (4x fewer PDF ops!)
  if (
    topB && botB && leftB && rightB &&
    topB.style === "single" && botB.style === "single" && leftB.style === "single" && rightB.style === "single" &&
    topB.widthPt === botB.widthPt && topB.widthPt === leftB.widthPt && topB.widthPt === rightB.widthPt &&
    topB.color === botB.color && topB.color === leftB.color && topB.color === rightB.color
  ) {
    ops.push(`q ${fmt(topB.widthPt)} w ${hexToRgbStr(topB.color)} RG ${fmt(x1)} ${fmt(y2)} ${fmt(x2 - x1)} ${fmt(y1 - y2)} re S Q`);
    return;
  }
  drawBorderLine(ops, x1, y1, x2, y1, topB);
  drawBorderLine(ops, x1, y2, x2, y2, botB);
  drawBorderLine(ops, x1, y1, x1, y2, leftB);
  drawBorderLine(ops, x2, y1, x2, y2, rightB);
}

export async function generateNativePdf(model: DocModel): Promise<PdfBuildResult> {
  // 1. Pre-decode all unique embedded images in the document
  const imageMap = new Map<string, PdfImageResource>();
  let imgCounter = 0;
  const collectImagesFromBlocks = async (blocks: DocBlock[]) => {
    for (const blk of blocks) {
      if (blk.kind === "paragraph") {
        for (const inl of blk.inlines) {
          if (inl.kind === "image" && !imageMap.has(inl.mediaPath)) {
            const name = `Im${++imgCounter}`;
            const res = await preparePdfImage(inl.bytes, inl.mime, name);
            if (res) imageMap.set(inl.mediaPath, res);
          }
        }
      } else {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            await collectImagesFromBlocks(cell.blocks);
          }
        }
      }
    }
  };
  for (const sec of model.sections) {
    await collectImagesFromBlocks(sec.headerBlocks);
    await collectImagesFromBlocks(sec.blocks);
    await collectImagesFromBlocks(sec.footerBlocks);
  }
  for (const fn of model.footnotes) await collectImagesFromBlocks(fn.blocks);
  for (const en of model.endnotes) await collectImagesFromBlocks(en.blocks);

  // 2. Run Two-Pass Layout (Pass 1 discovers exact page count + bookmark/heading/footnote coordinates; Pass 2 emits final streams with exact PAGE/NUMPAGES/PAGEREF values)
  const runLayoutPass = (
    knownTotalPages: number,
    knownBookmarkPages: Map<string, number>,
  ): { pages: PdfPageBuffer[]; anchors: Map<string, AnchorDest>; bookmarkPages: Map<string, number> } => {
    const pages: PdfPageBuffer[] = [];
    const anchors = new Map<string, AnchorDest>();
    const bookmarkPages = new Map<string, number>();

    let curPage!: PdfPageBuffer;
    let cursorY = 0; // distance from TOP of page in pt

    const startPageForSection = (sec: DocModel["sections"][number]) => {
      curPage = {
        widthPt: sec.widthPt,
        heightPt: sec.heightPt,
        marginTopPt: sec.marginTopPt,
        marginBottomPt: sec.marginBottomPt,
        marginLeftPt: sec.marginLeftPt,
        marginRightPt: sec.marginRightPt,
        headerDistPt: sec.headerDistPt,
        footerDistPt: sec.footerDistPt,
        headerBlocks: sec.headerBlocks,
        footerBlocks: sec.footerBlocks,
        ops: [],
        annots: [],
        usedImages: new Set<string>(),
      };
      pages.push(curPage);
      cursorY = sec.marginTopPt;
    };

    const currentPageNum = () => pages.length;

    const resolveDynamicText = (fieldKind?: string, fieldTarget?: string, fallback = ""): string => {
      if (fieldKind === "PAGE") return String(currentPageNum());
      if (fieldKind === "NUMPAGES") return String(Math.max(1, knownTotalPages));
      if (fieldKind === "TITLE" && model.metadata.title) return model.metadata.title;
      if (fieldKind === "AUTHOR" && model.metadata.author) return model.metadata.author;
      if (fieldKind === "SUBJECT" && model.metadata.subject) return model.metadata.subject;
      if (fieldKind === "STYLEREF" && fieldTarget && model.outline.length > 0 && (!fallback || /Error!/i.test(fallback))) {
        const hm = /(\d)/.exec(fieldTarget);
        const lvl = hm ? parseInt(hm[1], 10) : 1;
        const match = model.outline.find((o) => o.level === lvl) ?? model.outline[0];
        if (match) return match.text;
      }
      if (fieldKind === "PAGEREF" && fieldTarget) {
        const pg = knownBookmarkPages.get(fieldTarget);
        if (pg) return String(pg);
      }
      return fallback;
    };

    const recordAnchor = (name: string, xPt: number, topY: number) => {
      const pageIdx = pages.length - 1;
      const pdfY = Math.min(curPage.heightPt - 10, curPage.heightPt - topY + 14);
      if (!anchors.has(name)) {
        anchors.set(name, { pageIndex: pageIdx, x: xPt, y: pdfY });
      }
      if (!bookmarkPages.has(name)) {
        bookmarkPages.set(name, pageIdx + 1);
      }
    };

    const emitWrappedLine = (
      page: PdfPageBuffer,
      line: WrappedLine,
      areaLeft: number,
      areaWidth: number,
      topY: number,
      align: ParagraphBlock["style"]["align"],
      firstLineIndent: number,
      listMarker?: string,
      paraStyle?: ParagraphBlock["style"],
      allowPageBreakRecord = true,
      listMarkerStyle?: ResolvedRunStyle,
    ) => {
      const lineLeftBase = areaLeft + (line.isFirstLine && !listMarker ? firstLineIndent : 0);
      const effectiveAreaW = areaWidth - (line.isFirstLine && !listMarker ? firstLineIndent : 0);
      let startX = lineLeftBase;
      let extraSpace = 0;

      if (align === "center") {
        startX = lineLeftBase + Math.max(0, (effectiveAreaW - line.widthPt) / 2);
      } else if (align === "right") {
        startX = lineLeftBase + Math.max(0, effectiveAreaW - line.widthPt);
      } else if (align === "justify" && !line.endsWithHardBreak) {
        const spaceCount = line.atoms.filter((a) => a.kind === "space").length;
        if (spaceCount > 0 && effectiveAreaW > line.widthPt) {
          extraSpace = Math.min(10, (effectiveAreaW - line.widthPt) / spaceCount);
        }
      }

      const baselineFromTop = topY + Math.max(line.maxFontPt * 0.92, line.heightPt - line.maxFontPt * 0.25);
      const pdfBaselineY = page.heightPt - baselineFromTop;

      // Draw list marker on first line (honor numbering <w:lvl><w:rPr> style when present!)
      if (line.isFirstLine && listMarker && paraStyle) {
        const mStyle = listMarkerStyle ?? paraStyle.runDefaults;
        const mFont = pickFont(mStyle);
        const mSize = mStyle.fontSizePt;
        const [r, g, b] = hexToRgb01(mStyle.color);
        const markerX = areaLeft + Math.min(-14, paraStyle.firstLinePt || -16);
        page.ops.push(`BT /${mFont} ${fmt(mSize)} Tf ${fmt(r)} ${fmt(g)} ${fmt(b)} rg ${fmt(markerX)} ${fmt(pdfBaselineY)} Td ${pdfLiteralString(listMarker)} Tj ET`);
      }

      let x = startX;
      // Coalesce contiguous same-font/size/color/baseline text + spaces into one BT...Tj ET operator!
      let batchText = "";
      let batchX = 0;
      let batchY = 0;
      let batchFont: PdfFontKey | null = null;
      let batchFs = 0;
      let batchColor = "";

      const flushTextBatch = () => {
        if (batchText.length > 0 && batchFont) {
          page.ops.push(`BT /${batchFont} ${fmt(batchFs)} Tf ${hexToRgbStr(batchColor)} rg ${fmt(batchX)} ${fmt(batchY)} Td ${pdfLiteralString(batchText)} Tj ET`);
          batchText = "";
          batchFont = null;
        }
      };

      for (let ai = 0; ai < line.atoms.length; ai++) {
        const atom = line.atoms[ai];
        if (atom.kind === "bookmark" && atom.anchorName && allowPageBreakRecord) {
          recordAnchor(atom.anchorName, x, topY);
          continue;
        }
        if (atom.anchorSelfId && allowPageBreakRecord) {
          recordAnchor(atom.anchorSelfId, x, topY);
        }
        if (atom.kind === "placeholder" && atom.imgW && atom.imgH) {
          flushTextBatch();
          const boxBottomY = page.heightPt - (topY + atom.imgH);
          page.ops.push(`q 0.96 0.97 0.99 rg ${fmt(x)} ${fmt(boxBottomY)} ${fmt(atom.imgW)} ${fmt(atom.imgH)} re f 0.6 0.66 0.75 RG 0.75 w [4 2] 0 d ${fmt(x)} ${fmt(boxBottomY)} ${fmt(atom.imgW)} ${fmt(atom.imgH)} re S Q`);
          const label = atom.placeholderLabel ?? "[Figure]";
          const lfs = 8.5;
          const lw = measureTextPt(label, "F1", lfs);
          const lx = x + Math.max(4, (atom.imgW - lw) / 2);
          const ly = boxBottomY + atom.imgH / 2 - lfs * 0.35;
          page.ops.push(`BT /F1 ${fmt(lfs)} Tf 0.28 0.34 0.42 rg ${fmt(lx)} ${fmt(ly)} Td ${pdfLiteralString(label)} Tj ET`);
          x += atom.widthPt;
          continue;
        }
        if (atom.kind === "image" && atom.imgName && atom.imgW && atom.imgH) {
          flushTextBatch();
          const imgBottomPdfY = page.heightPt - (topY + atom.imgH);
          page.usedImages.add(atom.imgName);
          page.ops.push(`q ${fmt(atom.imgW)} 0 0 ${fmt(atom.imgH)} ${fmt(x)} ${fmt(imgBottomPdfY)} cm /${atom.imgName} Do Q`);
          if (atom.link) {
            const rect: [number, number, number, number] = [x, imgBottomPdfY, x + atom.imgW, imgBottomPdfY + atom.imgH];
            if (atom.link.kind === "external" && atom.link.url) {
              page.annots.push({ kind: "uri", rect, uri: atom.link.url });
            } else if (atom.link.kind === "internal" && atom.link.anchor) {
              page.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
            }
          }
          x += atom.widthPt;
          continue;
        }
        if (atom.kind === "tab") {
          flushTextBatch();
          const relX = x - areaLeft;
          const nextStop = paraStyle?.tabStops.find((ts) => ts.posPt > relX + 2);
          let advance = atom.widthPt;
          if (nextStop) {
            if (nextStop.val === "right") {
              let trailW = 0;
              for (let k = ai + 1; k < line.atoms.length; k++) {
                if (line.atoms[k].kind === "tab") break;
                trailW += line.atoms[k].widthPt;
              }
              const targetX = Math.min(areaLeft + areaWidth, areaLeft + nextStop.posPt) - trailW;
              advance = Math.max(8, targetX - x);
            } else {
              advance = Math.max(8, areaLeft + nextStop.posPt - x);
            }
            if (nextStop.leader !== "none" && advance > 12) {
              const ch = nextStop.leader === "dot" ? "." : nextStop.leader === "hyphen" ? "-" : "_";
              const fs = atom.fontSizePt ?? 10;
              const step = measureTextPt(ch + " ", "F1", fs);
              const count = Math.max(1, Math.floor((advance - 6) / Math.max(3, step)));
              const leaderStr = (ch + " ").repeat(count).trim();
              page.ops.push(`BT /F1 ${fmt(fs)} Tf 0.55 0.58 0.64 rg ${fmt(x + 3)} ${fmt(pdfBaselineY)} Td ${pdfLiteralString(leaderStr)} Tj ET`);
            }
          }
          x += advance;
          continue;
        }
        if (atom.kind === "space") {
          const w = atom.widthPt + extraSpace;
          const hasDecor = !!(atom.style?.highlight || atom.style?.shading || atom.style?.underline);
          if (hasDecor) {
            flushTextBatch();
            if (atom.style?.highlight || atom.style?.shading) {
              const bg = atom.style.highlight ?? atom.style.shading!;
              const fs = atom.fontSizePt ?? 11;
              page.ops.push(`q ${hexToRgbStr(bg)} rg ${fmt(x)} ${fmt(pdfBaselineY - fs * 0.2)} ${fmt(w)} ${fmt(fs * 1.15)} re f Q`);
            }
            if (atom.style?.underline) {
              page.ops.push(`q 0.5 w ${hexToRgbStr(atom.style.color)} RG ${fmt(x)} ${fmt(pdfBaselineY - 1.5)} m ${fmt(x + w)} ${fmt(pdfBaselineY - 1.5)} l S Q`);
            }
          } else if (extraSpace === 0 && batchFont && atom.font === batchFont && atom.fontSizePt === batchFs && atom.text) {
            batchText += atom.text;
          } else {
            flushTextBatch();
          }
          if (atom.link) {
            const fs = atom.fontSizePt ?? 11;
            const rect: [number, number, number, number] = [x, pdfBaselineY - fs * 0.25, x + w, pdfBaselineY + fs * 0.95];
            if (atom.link.kind === "external" && atom.link.url) {
              page.annots.push({ kind: "uri", rect, uri: atom.link.url });
            } else if (atom.link.kind === "internal" && atom.link.anchor) {
              page.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
            }
          }
          x += w;
          continue;
        }
        if (atom.kind === "word" && atom.text && atom.font && atom.fontSizePt && atom.style) {
          const fs = atom.fontSizePt;
          let yDraw = pdfBaselineY;
          if (atom.style.vertAlign === "superscript") yDraw += fs * 0.42;
          else if (atom.style.vertAlign === "subscript") yDraw -= fs * 0.25;

          const hasBg = !!(atom.style.highlight || atom.style.shading);
          if (hasBg) {
            flushTextBatch();
            const bg = atom.style.highlight ?? atom.style.shading!;
            page.ops.push(`q ${hexToRgbStr(bg)} rg ${fmt(x)} ${fmt(yDraw - fs * 0.2)} ${fmt(atom.widthPt)} ${fmt(fs * 1.15)} re f Q`);
          }

          if (
            !hasBg &&
            batchFont === atom.font &&
            batchFs === fs &&
            batchColor === atom.style.color &&
            batchY === yDraw
          ) {
            batchText += atom.text;
          } else {
            flushTextBatch();
            batchFont = atom.font;
            batchFs = fs;
            batchColor = atom.style.color;
            batchX = x;
            batchY = yDraw;
            batchText = atom.text;
          }

          if (atom.style.underline || atom.style.strike || atom.style.dstrike) {
            flushTextBatch();
            const rgb = hexToRgbStr(atom.style.color);
            if (atom.style.underline) {
              page.ops.push(`q 0.55 w ${rgb} RG ${fmt(x)} ${fmt(yDraw - 1.5)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw - 1.5)} l S Q`);
            }
            if (atom.style.strike || atom.style.dstrike) {
              page.ops.push(`q 0.55 w ${rgb} RG ${fmt(x)} ${fmt(yDraw + fs * 0.3)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw + fs * 0.3)} l S Q`);
            }
          }

          if (atom.link) {
            const rect: [number, number, number, number] = [x, yDraw - fs * 0.25, x + atom.widthPt, yDraw + fs * 0.95];
            if (atom.link.kind === "external" && atom.link.url) {
              page.annots.push({ kind: "uri", rect, uri: atom.link.url });
            } else if (atom.link.kind === "internal" && atom.link.anchor) {
              page.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
            }
          }

          x += atom.widthPt;
        }
      }
      flushTextBatch();
    };

    const layoutParagraphInBox = (
      p: ParagraphBlock,
      sec: DocModel["sections"][number],
      boxLeft: number,
      boxWidth: number,
      allowPageBreak: boolean,
      boxCursorY?: number,
    ): number => {
      const st = p.style;
      let localY = boxCursorY ?? cursorY;

      if (allowPageBreak && st.pageBreakBefore && localY > sec.marginTopPt + 2) {
        startPageForSection(sec);
        localY = cursorY;
      }

      if (localY > sec.marginTopPt + 1 || !allowPageBreak) {
        localY += st.spaceBeforePt;
      }

      const hasLeftBdr = !!(st.borders.left && st.borders.left.style !== "none" && st.borders.left.widthPt > 0);
      const hasRightBdr = !!(st.borders.right && st.borders.right.style !== "none" && st.borders.right.widthPt > 0);
      const leftPadExtra = hasLeftBdr ? 8 : 0;
      const rightPadExtra = hasRightBdr ? 6 : 0;

      const atoms = tokenizeParagraphAtoms(p, imageMap, resolveDynamicText);
      const areaLeft = boxLeft + st.indentLeftPt + leftPadExtra;
      const areaWidth = Math.max(36, boxWidth - st.indentLeftPt - st.indentRightPt - leftPadExtra - rightPadExtra);
      const firstLineMaxW = p.listMarker ? areaWidth : Math.max(36, areaWidth - st.firstLinePt);
      const lines = wrapAtoms(atoms, firstLineMaxW, areaWidth, st.runDefaults.fontSizePt, st.lineHeight);

      const pageBottomLimit = sec.heightPt - sec.marginBottomPt;

      // Record paragraph anchor at start of first line
      let anchorRecorded = false;
      const tryRecordParaAnchor = (yPos: number) => {
        if (!anchorRecorded && p.anchorId && allowPageBreak) {
          recordAnchor(p.anchorId, areaLeft, yPos);
          anchorRecorded = true;
        }
      };

      // Optional paragraph shading background (if single-page contiguous)
      const totalParaH = lines.reduce((sum, l) => sum + l.heightPt, 0);
      const bdrLeftX = boxLeft + st.indentLeftPt;
      const bdrRightX = boxLeft + boxWidth - st.indentRightPt;
      const singlePageContiguous = !allowPageBreak || localY + totalParaH <= pageBottomLimit;
      if (st.shading && singlePageContiguous) {
        const [sr, sg, sb] = hexToRgb01(st.shading);
        const bgPdfY = curPage.heightPt - (localY + totalParaH + 2);
        curPage.ops.push(`q ${fmt(sr)} ${fmt(sg)} ${fmt(sb)} rg ${fmt(bdrLeftX - 3)} ${fmt(bgPdfY)} ${fmt(bdrRightX - bdrLeftX + 6)} ${fmt(totalParaH + 4)} re f Q`);
      }

      if (st.borders.top) {
        const py = curPage.heightPt - localY + 1;
        drawBorderLine(curPage.ops, bdrLeftX, py, bdrRightX, py, st.borders.top);
      }

      const paraStartPage = curPage;
      const paraStartY = localY;

      for (const line of lines) {
        if (line.atoms.length === 1 && line.atoms[0].kind === "break" && (line.atoms[0].breakType === "page" || line.atoms[0].breakType === "column")) {
          if (allowPageBreak) {
            startPageForSection(sec);
            localY = cursorY;
          }
          continue;
        }

        if (allowPageBreak && localY + line.heightPt > pageBottomLimit && localY > sec.marginTopPt + 2) {
          startPageForSection(sec);
          localY = cursorY;
        }

        tryRecordParaAnchor(localY);
        emitWrappedLine(curPage, line, areaLeft, areaWidth, localY, st.align, st.firstLinePt, p.listMarker, st, allowPageBreak, p.listMarkerStyle);
        // Draw per-line left/right borders when paragraph spans multiple pages
        if (!singlePageContiguous && (hasLeftBdr || hasRightBdr)) {
          const lyTop = curPage.heightPt - localY;
          const lyBot = lyTop - line.heightPt;
          if (hasLeftBdr) drawBorderLine(curPage.ops, bdrLeftX, lyTop, bdrLeftX, lyBot, st.borders.left);
          if (hasRightBdr) drawBorderLine(curPage.ops, bdrRightX, lyTop, bdrRightX, lyBot, st.borders.right);
        }
        localY += line.heightPt;
      }

      if (singlePageContiguous && curPage === paraStartPage && (hasLeftBdr || hasRightBdr)) {
        const pyTop = curPage.heightPt - paraStartY + 1;
        const pyBot = curPage.heightPt - localY - 1;
        if (hasLeftBdr) drawBorderLine(curPage.ops, bdrLeftX, pyTop, bdrLeftX, pyBot, st.borders.left);
        if (hasRightBdr) drawBorderLine(curPage.ops, bdrRightX, pyTop, bdrRightX, pyBot, st.borders.right);
      }

      if (st.borders.bottom) {
        const py = curPage.heightPt - localY - 1;
        drawBorderLine(curPage.ops, bdrLeftX, py, bdrRightX, py, st.borders.bottom);
      }

      localY += st.spaceAfterPt;
      if (allowPageBreak) cursorY = localY;
      return localY;
    };

    const measureTableHeight = (tbl: TableBlock, availW: number): number => {
      const colWidths = tbl.colWidthsPt.length > 0 ? [...tbl.colWidthsPt] : [availW];
      const totalW = colWidths.reduce((a, b) => a + b, 0);
      if (totalW > availW && totalW > 0) {
        const sc = availW / totalW;
        for (let i = 0; i < colWidths.length; i++) colWidths[i] *= sc;
      }
      let h = 10;
      for (const row of tbl.rows) {
        let maxH = 16;
        let cIdx = 0;
        for (const cell of row.cells) {
          let cw = 0;
          for (let k = 0; k < cell.colSpan; k++) cw += colWidths[cIdx + k] ?? 48;
          if (!cell.skipped && cell.rowSpan === 1) {
            const innerW = Math.max(14, cw - cell.padLeftPt - cell.padRightPt);
            const ch = measureCellHeight(cell.blocks, innerW) + cell.padTopPt + cell.padBottomPt;
            if (ch > maxH) maxH = ch;
          }
          cIdx += cell.colSpan;
        }
        h += maxH;
      }
      return h;
    };

    const measureCellHeight = (blocks: DocBlock[], cellInnerW: number): number => {
      let h = 0;
      for (const blk of blocks) {
        if (blk.kind === "paragraph") {
          const st = blk.style;
          const atoms = tokenizeParagraphAtoms(blk, imageMap, resolveDynamicText);
          const aw = Math.max(20, cellInnerW - st.indentLeftPt - st.indentRightPt);
          const lines = wrapAtoms(atoms, aw, aw, st.runDefaults.fontSizePt, st.lineHeight);
          h += st.spaceBeforePt + lines.reduce((s, l) => s + l.heightPt, 0) + st.spaceAfterPt;
        } else {
          h += measureTableHeight(blk, cellInnerW);
        }
      }
      return Math.max(14, h);
    };

    const layoutTable = (
      tbl: TableBlock,
      sec: DocModel["sections"][number],
      areaLeft: number,
      areaWidth: number,
      allowPageBreak = true,
      boxStartY?: number,
    ): number => {
      const colWidths = tbl.colWidthsPt.length > 0 ? [...tbl.colWidthsPt] : [areaWidth];
      let totalW = colWidths.reduce((a, b) => a + b, 0);
      if (totalW > areaWidth && totalW > 0) {
        const scale = areaWidth / totalW;
        for (let i = 0; i < colWidths.length; i++) colWidths[i] *= scale;
        totalW = areaWidth;
      }
      let tableLeft = areaLeft;
      if (tbl.align === "center") tableLeft = areaLeft + Math.max(0, (areaWidth - totalW) / 2);
      else if (tbl.align === "right") tableLeft = areaLeft + Math.max(0, areaWidth - totalW);

      const colXs: number[] = [tableLeft];
      for (let i = 0; i < colWidths.length; i++) colXs.push(colXs[i] + colWidths[i]);

      const pageBottomLimit = sec.heightPt - sec.marginBottomPt;
      const maxSinglePageH = Math.max(80, pageBottomLimit - sec.marginTopPt);
      const tb = tbl.borders;
      const hasExplicitTblBorders = Boolean(tb.top || tb.bottom || tb.left || tb.right || tb.insideH || tb.insideV);
      const defaultBorder: BorderSpec | undefined = hasExplicitTblBorders ? undefined : { style: "single", widthPt: 0.5, color: "#CBD5E1" };

      // Precompute row heights accurately (including nested tables!)
      const rowHeights: number[] = tbl.rows.map((row) => {
        let maxH = 18;
        let cIdx = 0;
        for (const cell of row.cells) {
          let cw = 0;
          for (let k = 0; k < cell.colSpan; k++) cw += colWidths[cIdx + k] ?? 60;
          if (!cell.skipped && cell.rowSpan === 1) {
            const innerW = Math.max(14, cw - cell.padLeftPt - cell.padRightPt);
            const ch = measureCellHeight(cell.blocks, innerW) + cell.padTopPt + cell.padBottomPt;
            if (ch > maxH) maxH = ch;
          }
          cIdx += cell.colSpan;
        }
        return maxH;
      });

      const headerRows = tbl.rows.map((r, i) => ({ r, i })).filter((x) => x.r.isHeader);
      const headerTotalH = headerRows.reduce((s, h) => s + rowHeights[h.i], 0);
      let localY = allowPageBreak ? cursorY : (boxStartY ?? cursorY);

      const renderRowSlice = (rIdx: number, pageEndRowIdx: number) => {
        const row = tbl.rows[rIdx];
        const rh = rowHeights[rIdx];
        const rowTopY = localY;
        const isFirstRow = rIdx === 0;
        const isLastRow = rIdx === tbl.rows.length - 1;

        let cIdx = 0;
        for (const cell of row.cells) {
          const x1 = colXs[cIdx] ?? tableLeft;
          let cw = 0;
          for (let k = 0; k < cell.colSpan; k++) cw += colWidths[cIdx + k] ?? 60;
          const x2 = x1 + cw;
          const isFirstCol = cIdx === 0;
          const isLastCol = cIdx + cell.colSpan >= colWidths.length;

          const topB = cell.borders.top ?? (isFirstRow ? tb.top : tb.insideH) ?? defaultBorder;
          const botB = cell.borders.bottom ?? (isLastRow ? tb.bottom : tb.insideH) ?? defaultBorder;
          const leftB = cell.borders.left ?? (isFirstCol ? tb.left : tb.insideV) ?? defaultBorder;
          const rightB = cell.borders.right ?? (isLastCol ? tb.right : tb.insideV) ?? defaultBorder;

          if (!cell.skipped) {
            // Clamp vMerge rowSpan cleanly to the rows that actually fit on THIS page!
            let spanH = rh;
            const maxSpanRow = Math.min(tbl.rows.length - 1, Math.min(rIdx + cell.rowSpan - 1, pageEndRowIdx));
            for (let s = rIdx + 1; s <= maxSpanRow; s++) {
              spanH += rowHeights[s];
            }
            const pdfTop = curPage.heightPt - rowTopY;
            const pdfBot = pdfTop - spanH;

            if (cell.bgColor) {
              curPage.ops.push(`q ${hexToRgbStr(cell.bgColor)} rg ${fmt(x1)} ${fmt(pdfBot)} ${fmt(cw)} ${fmt(spanH)} re f Q`);
            }

            drawCellBordersBatched(curPage.ops, x1, pdfTop, x2, pdfBot, topB, botB, leftB, rightB);

            const innerW = Math.max(14, cw - cell.padLeftPt - cell.padRightPt);
            let cellY = rowTopY + cell.padTopPt;
            if (cell.vAlign === "center" || cell.vAlign === "bottom") {
              const contentH = measureCellHeight(cell.blocks, innerW);
              const extraV = Math.max(0, spanH - cell.padTopPt - cell.padBottomPt - contentH);
              if (cell.vAlign === "center") cellY += extraV * 0.5;
              else cellY += extraV;
            }
            for (const blk of cell.blocks) {
              if (blk.kind === "paragraph") {
                cellY = layoutParagraphInBox(blk, sec, x1 + cell.padLeftPt, innerW, false, cellY);
              } else {
                cellY = layoutTable(blk, sec, x1 + cell.padLeftPt, innerW, false, cellY);
              }
            }
          } else {
            // Continuation cell from a vMerge origin: draw side/bottom borders cleanly if on a new page!
            const pdfTop = curPage.heightPt - rowTopY;
            const pdfBot = pdfTop - rh;
            drawBorderLine(curPage.ops, x1, pdfTop, x1, pdfBot, leftB);
            drawBorderLine(curPage.ops, x2, pdfTop, x2, pdfBot, rightB);
            if (rIdx === pageEndRowIdx || isLastRow) {
              drawBorderLine(curPage.ops, x1, pdfBot, x2, pdfBot, botB);
            }
          }
          cIdx += cell.colSpan;
        }
        localY = rowTopY + rh;
        if (allowPageBreak) cursorY = localY;
      };

      // Multi-page splitter for a giant row whose content exceeds a single page!
      const renderGiantRowSplit = (rIdx: number) => {
        const row = tbl.rows[rIdx];
        interface CellLineEntry {
          line: WrappedLine;
          para: ParagraphBlock;
          indentLeft: number;
          areaW: number;
        }
        const cellEntries: Array<{
          x1: number;
          cw: number;
          cell: TableBlock["rows"][number]["cells"][number];
          isFirstCol: boolean;
          isLastCol: boolean;
          lines: CellLineEntry[];
          cursor: number;
        }> = [];

        let cIdx = 0;
        for (const cell of row.cells) {
          const x1 = colXs[cIdx] ?? tableLeft;
          let cw = 0;
          for (let k = 0; k < cell.colSpan; k++) cw += colWidths[cIdx + k] ?? 60;
          const innerW = Math.max(14, cw - cell.padLeftPt - cell.padRightPt);
          const entriesList: CellLineEntry[] = [];
          if (!cell.skipped) {
            for (const blk of cell.blocks) {
              if (blk.kind === "paragraph") {
                const st = blk.style;
                const atoms = tokenizeParagraphAtoms(blk, imageMap, resolveDynamicText);
                const aw = Math.max(14, innerW - st.indentLeftPt - st.indentRightPt);
                const wrapped = wrapAtoms(atoms, aw, aw, st.runDefaults.fontSizePt, st.lineHeight);
                for (const wl of wrapped) {
                  entriesList.push({ line: wl, para: blk, indentLeft: st.indentLeftPt, areaW: aw });
                }
              }
            }
          }
          cellEntries.push({
            x1,
            cw,
            cell,
            isFirstCol: cIdx === 0,
            isLastCol: cIdx + cell.colSpan >= colWidths.length,
            lines: entriesList,
            cursor: 0,
          });
          cIdx += cell.colSpan;
        }

        let firstSlice = true;
        while (cellEntries.some((ce) => ce.cursor < ce.lines.length) || firstSlice) {
          if (!firstSlice) {
            startPageForSection(sec);
            localY = cursorY;
            for (const hr of headerRows) {
              if (hr.i < rIdx) renderRowSlice(hr.i, hr.i);
            }
          }
          const sliceTopY = localY;
          const availH = Math.max(36, pageBottomLimit - sliceTopY);
          let sliceMaxH = 18;

          // Determine how many lines fit in each cell on this page
          const counts: number[] = cellEntries.map((ce) => {
            let h = ce.cell.padTopPt + ce.cell.padBottomPt;
            let n = 0;
            while (ce.cursor + n < ce.lines.length) {
              const lh = ce.lines[ce.cursor + n].line.heightPt;
              if (n > 0 && h + lh > availH) break;
              h += lh;
              n++;
            }
            if (h > sliceMaxH) sliceMaxH = h;
            return n;
          });

          const pdfTop = curPage.heightPt - sliceTopY;
          const pdfBot = pdfTop - sliceMaxH;

          cellEntries.forEach((ce, idx) => {
            const topB = ce.cell.borders.top ?? tb.insideH ?? defaultBorder;
            const botB = ce.cell.borders.bottom ?? tb.insideH ?? defaultBorder;
            const leftB = ce.cell.borders.left ?? (ce.isFirstCol ? tb.left : tb.insideV) ?? defaultBorder;
            const rightB = ce.cell.borders.right ?? (ce.isLastCol ? tb.right : tb.insideV) ?? defaultBorder;

            if (ce.cell.bgColor) {
              const [r, g, b] = hexToRgb01(ce.cell.bgColor);
              curPage.ops.push(`q ${fmt(r)} ${fmt(g)} ${fmt(b)} rg ${fmt(ce.x1)} ${fmt(pdfBot)} ${fmt(ce.cw)} ${fmt(sliceMaxH)} re f Q`);
            }
            drawBorderLine(curPage.ops, ce.x1, pdfTop, ce.x1 + ce.cw, pdfTop, topB);
            drawBorderLine(curPage.ops, ce.x1, pdfBot, ce.x1 + ce.cw, pdfBot, botB);
            drawBorderLine(curPage.ops, ce.x1, pdfTop, ce.x1, pdfBot, leftB);
            drawBorderLine(curPage.ops, ce.x1 + ce.cw, pdfTop, ce.x1 + ce.cw, pdfBot, rightB);

            let cy = sliceTopY + ce.cell.padTopPt;
            const take = counts[idx];
            for (let k = 0; k < take; k++) {
              const item = ce.lines[ce.cursor + k];
              emitWrappedLine(
                curPage,
                item.line,
                ce.x1 + ce.cell.padLeftPt + item.indentLeft,
                item.areaW,
                cy,
                item.para.style.align,
                0,
                undefined,
                item.para.style,
                true,
              );
              cy += item.line.heightPt;
            }
            ce.cursor += take;
          });

          localY = sliceTopY + sliceMaxH;
          cursorY = localY;
          firstSlice = false;
        }
      };

      localY += 4;
      if (allowPageBreak) cursorY = localY;

      let rIdx = 0;
      while (rIdx < tbl.rows.length) {
        const rh = rowHeights[rIdx];
        if (allowPageBreak && rh > maxSinglePageH - headerTotalH && !tbl.rows[rIdx].isHeader) {
          // Giant row taller than a single page: split cleanly across pages!
          if (localY + 60 > pageBottomLimit && localY > sec.marginTopPt + 2) {
            startPageForSection(sec);
            localY = cursorY;
            for (const hr of headerRows) {
              if (hr.i < rIdx) renderRowSlice(hr.i, hr.i);
            }
          }
          renderGiantRowSplit(rIdx);
          rIdx++;
          continue;
        }

        if (allowPageBreak && localY + rh > pageBottomLimit && localY > sec.marginTopPt + 2) {
          startPageForSection(sec);
          localY = cursorY;
          for (const hr of headerRows) {
            if (hr.i < rIdx) renderRowSlice(hr.i, hr.i);
          }
        }

        // Compute last row index that fits on this page so vMerge spans never overflow the bottom margin!
        let pageEndRow = rIdx;
        if (allowPageBreak) {
          let simY = localY + rh;
          while (pageEndRow + 1 < tbl.rows.length && simY + rowHeights[pageEndRow + 1] <= pageBottomLimit) {
            pageEndRow++;
            simY += rowHeights[pageEndRow];
          }
        } else {
          pageEndRow = tbl.rows.length - 1;
        }

        renderRowSlice(rIdx, pageEndRow);
        rIdx++;
      }

      localY += 6;
      if (allowPageBreak) cursorY = localY;
      return localY;
    };

    // Layout all sections
    for (let sIdx = 0; sIdx < model.sections.length; sIdx++) {
      const sec = model.sections[sIdx];
      if (sIdx === 0 || sec.breakType !== "continuous") {
        startPageForSection(sec);
      }
      const areaLeft = sec.marginLeftPt;
      const areaWidth = Math.max(100, sec.widthPt - sec.marginLeftPt - sec.marginRightPt);

      for (const blk of sec.blocks) {
        if (blk.kind === "paragraph") {
          layoutParagraphInBox(blk, sec, areaLeft, areaWidth, true);
        } else {
          layoutTable(blk, sec, areaLeft, areaWidth);
        }
      }
    }

    // Layout Footnotes & Endnotes at bottom of document
    const allNotes = [...model.footnotes, ...model.endnotes];
    if (allNotes.length > 0 && model.sections.length > 0) {
      const lastSec = model.sections[model.sections.length - 1];
      const areaLeft = lastSec.marginLeftPt;
      const areaWidth = Math.max(100, lastSec.widthPt - lastSec.marginLeftPt - lastSec.marginRightPt);
      const pageBottomLimit = lastSec.heightPt - lastSec.marginBottomPt;

      if (cursorY + 48 > pageBottomLimit) {
        startPageForSection(lastSec);
      }
      cursorY += 10;
      const ruleY = curPage.heightPt - cursorY;
      curPage.ops.push(`q 0.6 w 0.6 0.65 0.72 RG ${fmt(areaLeft)} ${fmt(ruleY)} m ${fmt(areaLeft + areaWidth * 0.4)} ${fmt(ruleY)} l S Q`);
      cursorY += 8;

      for (const note of allNotes) {
        const prefix = note.noteType === "footnote" ? "fn" : "en";
        if (cursorY + 18 > pageBottomLimit) {
          startPageForSection(lastSec);
        }
        recordAnchor(`${prefix}-${note.id}`, areaLeft, cursorY);
        const noteText = note.blocks
          .map((b) =>
            b.kind === "paragraph"
              ? b.inlines
                  .filter((i): i is Extract<typeof i, { kind: "text" }> => i.kind === "text")
                  .map((i) => i.text)
                  .join("")
              : "",
          )
          .join(" ")
          .trim();

        const synthPara: ParagraphBlock = {
          kind: "paragraph",
          style: {
            align: "left",
            spaceBeforePt: 0,
            spaceAfterPt: 4,
            lineHeight: 1.2,
            indentLeftPt: 14,
            indentRightPt: 0,
            firstLinePt: -14,
            shading: null,
            borders: {},
            tabStops: [],
            pageBreakBefore: false,
            keepNext: false,
            runDefaults: {
              fontFamily: "Helvetica",
              fontSizePt: 9,
              bold: false,
              italic: false,
              underline: null,
              strike: false,
              dstrike: false,
              caps: false,
              smallCaps: false,
              vertAlign: "baseline",
              color: "#334155",
              highlight: null,
              shading: null,
              vanish: false,
            },
          },
          inlines: [
            {
              kind: "text",
              text: `${note.label}. `,
              style: {
                fontFamily: "Helvetica",
                fontSizePt: 9,
                bold: true,
                italic: false,
                underline: null,
                strike: false,
                dstrike: false,
                caps: false,
                smallCaps: false,
                vertAlign: "baseline",
                color: "#1D4ED8",
                highlight: null,
                shading: null,
                vanish: false,
              },
              link: { kind: "internal", anchor: `${prefix}ref-${note.id}` },
            },
            {
              kind: "text",
              text: noteText,
              style: {
                fontFamily: "Helvetica",
                fontSizePt: 9,
                bold: false,
                italic: false,
                underline: null,
                strike: false,
                dstrike: false,
                caps: false,
                smallCaps: false,
                vertAlign: "baseline",
                color: "#334155",
                highlight: null,
                shading: null,
                vanish: false,
              },
            },
          ],
        };
        layoutParagraphInBox(synthPara, lastSec, areaLeft, areaWidth, true);
      }
    }

    // Stamp Headers & Footers onto every page with exact page numbers!
    const totalPagesNow = Math.max(pages.length, knownTotalPages);
    pages.forEach((pg, idx) => {
      const pNum = idx + 1;
      const areaLeft = pg.marginLeftPt;
      const areaWidth = Math.max(100, pg.widthPt - pg.marginLeftPt - pg.marginRightPt);
      const resolveHF = (fk?: string, ft?: string, fb = ""): string => {
        if (fk === "PAGE") return String(pNum);
        if (fk === "NUMPAGES") return String(totalPagesNow);
        if (fk === "PAGEREF" && ft && knownBookmarkPages.has(ft)) return String(knownBookmarkPages.get(ft)!);
        return fb;
      };

      const renderHFBlocks = (blocks: DocBlock[], startTopY: number) => {
        let y = startTopY;
        for (const blk of blocks) {
          if (blk.kind !== "paragraph") continue;
          const atoms = tokenizeParagraphAtoms(blk, imageMap, resolveHF);
          const lines = wrapAtoms(atoms, areaWidth, areaWidth, Math.min(10, blk.style.runDefaults.fontSizePt), 1.15);
          for (const line of lines) {
            emitWrappedLine(pg, line, areaLeft, areaWidth, y, blk.style.align, 0, undefined, blk.style, false);
            y += line.heightPt;
          }
        }
      };

      if (pg.headerBlocks.length > 0) {
        renderHFBlocks(pg.headerBlocks, Math.max(16, pg.headerDistPt));
      }
      if (pg.footerBlocks.length > 0) {
        renderHFBlocks(pg.footerBlocks, pg.heightPt - Math.max(24, pg.footerDistPt + 12));
      }
    });

    return { pages, anchors, bookmarkPages };
  };

  // Fast check: only run Pass 2 if any dynamic page field (PAGE / NUMPAGES / PAGEREF) exists!
  const hasDynamicPageFields = (() => {
    const scanBlocks = (blocks: DocBlock[]): boolean => {
      for (let i = 0; i < blocks.length; i++) {
        const b = blocks[i];
        if (b.kind === "paragraph") {
          for (let j = 0; j < b.inlines.length; j++) {
            const inl = b.inlines[j];
            if (inl.kind === "text" && (inl.fieldKind === "PAGEREF" || inl.fieldKind === "NUMPAGES" || inl.fieldKind === "PAGE")) {
              return true;
            }
          }
        } else {
          for (const row of b.rows) {
            for (const cell of row.cells) {
              if (!cell.skipped && scanBlocks(cell.blocks)) return true;
            }
          }
        }
      }
      return false;
    };
    for (const sec of model.sections) {
      if (scanBlocks(sec.headerBlocks) || scanBlocks(sec.footerBlocks) || scanBlocks(sec.blocks)) return true;
    }
    return false;
  })();

  // Pass 1: discover exact page count and bookmark/heading/footnote coordinates
  const pass1 = runLayoutPass(1, new Map());
  // Pass 2: only needed when dynamic page-number fields exist (instant 2x speedup on static docs!)
  const pass2 = hasDynamicPageFields ? runLayoutPass(pass1.pages.length, pass1.bookmarkPages) : pass1;

  // Update model.outline pageNumbers
  for (const item of model.outline) {
    const p = pass2.bookmarkPages.get(item.anchorId);
    if (p) item.pageNumber = p;
  }

  // ============================================================================
  // 3. Binary PDF 1.7 Object Serialization with Exact Byte-Offset XRef Table
  // ============================================================================

  const objects: Array<Uint8Array> = []; // 1-indexed via objects[id - 1]
  const allocObj = (): number => {
    objects.push(new Uint8Array(0));
    return objects.length;
  };
  const setObjStr = (id: number, body: string) => {
    objects[id - 1] = encodeUtf8(body);
  };
  const setObjStream = (id: number, dictHeader: string, streamBytes: Uint8Array) => {
    const head = encodeUtf8(`${dictHeader}\nstream\n`);
    const tail = encodeUtf8(`\nendstream`);
    const combined = new Uint8Array(head.length + streamBytes.length + tail.length);
    combined.set(head, 0);
    combined.set(streamBytes, head.length);
    combined.set(tail, head.length + streamBytes.length);
    objects[id - 1] = combined;
  };

  const catalogId = allocObj();
  const pagesId = allocObj();
  const infoId = allocObj();

  // Allocate standard Type 1 fonts (F1..F12)
  const fontObjIds: Record<PdfFontKey, number> = {} as Record<PdfFontKey, number>;
  for (const key of Object.keys(PDF_FONTS) as PdfFontKey[]) {
    const fid = allocObj();
    fontObjIds[key] = fid;
    setObjStr(
      fid,
      `<< /Type /Font /Subtype /Type1 /BaseFont /${PDF_FONTS[key]} /Encoding /WinAnsiEncoding >>`,
    );
  }

  // Allocate Image XObjects
  const imgObjIds = new Map<string, number>();
  for (const res of imageMap.values()) {
    let smaskRef = "";
    if (res.alphaData) {
      const smId = allocObj();
      const filterStr = res.alphaCompressed ? "/Filter /FlateDecode " : "";
      setObjStream(
        smId,
        `<< /Type /XObject /Subtype /Image /Width ${res.width} /Height ${res.height} /ColorSpace /DeviceGray /BitsPerComponent 8 ${filterStr}/Length ${res.alphaData.length} >>`,
        res.alphaData,
      );
      smaskRef = `/SMask ${smId} 0 R `;
    }
    const imId = allocObj();
    imgObjIds.set(res.name, imId);
    const filter = res.isJpeg ? "/Filter /DCTDecode " : res.compressed ? "/Filter /FlateDecode " : "";
    const decodeStr = res.colorSpace === "/DeviceCMYK" ? "/Decode [1 0 1 0 1 0 1 0] " : "";
    setObjStream(
      imId,
      `<< /Type /XObject /Subtype /Image /Width ${res.width} /Height ${res.height} /ColorSpace ${res.colorSpace} /BitsPerComponent 8 ${decodeStr}${filter}${smaskRef}/Length ${res.data.length} >>`,
      res.data,
    );
  }

  // Pre-allocate Page IDs so GoTo links and Outlines can reference any page immediately!
  const pageObjIds: number[] = pass2.pages.map(() => allocObj());

  let externalLinkCount = 0;
  let internalLinkCount = 0;

  // Build each Page, its Content Stream, and its Link Annotations
  const fontDictBody = (Object.keys(PDF_FONTS) as PdfFontKey[])
    .map((k) => `/${k} ${fontObjIds[k]} 0 R`)
    .join(" ");

  // Compress all page content streams in parallel instead of sequential awaits!
  const compressedStreams = await Promise.all(
    pass2.pages.map(async (pg) => {
      const rawStream = encodeUtf8(pg.ops.join("\n"));
      const deflated = await deflateZlib(rawStream);
      return { rawStream, deflated };
    }),
  );

  for (let pIdx = 0; pIdx < pass2.pages.length; pIdx++) {
    const pg = pass2.pages[pIdx];
    const pageId = pageObjIds[pIdx];

    const { rawStream, deflated } = compressedStreams[pIdx];
    const contentId = allocObj();
    if (deflated && deflated.length < rawStream.length) {
      setObjStream(contentId, `<< /Filter /FlateDecode /Length ${deflated.length} >>`, deflated);
    } else {
      setObjStream(contentId, `<< /Length ${rawStream.length} >>`, rawStream);
    }

    // Merge contiguous same-target rects on the same line to keep annotations sleek & crisp!
    const mergedAnnots: PdfAnnotSpec[] = [];
    for (const a of pg.annots) {
      const prev = mergedAnnots[mergedAnnots.length - 1];
      if (
        prev &&
        prev.kind === a.kind &&
        prev.uri === a.uri &&
        prev.targetAnchor === a.targetAnchor &&
        Math.abs(prev.rect[1] - a.rect[1]) < 3 &&
        Math.abs(prev.rect[3] - a.rect[3]) < 3 &&
        a.rect[0] - prev.rect[2] < 8 &&
        a.rect[0] >= prev.rect[0]
      ) {
        prev.rect[2] = Math.max(prev.rect[2], a.rect[2]);
        prev.rect[1] = Math.min(prev.rect[1], a.rect[1]);
        prev.rect[3] = Math.max(prev.rect[3], a.rect[3]);
      } else {
        mergedAnnots.push({ ...a, rect: [...a.rect] as [number, number, number, number] });
      }
    }

    const annotIds: number[] = [];
    for (const a of mergedAnnots) {
      const rStr = `[${fmt(a.rect[0])} ${fmt(a.rect[1])} ${fmt(a.rect[2])} ${fmt(a.rect[3])}]`;
      if (a.kind === "uri" && a.uri) {
        const aid = allocObj();
        setObjStr(
          aid,
          `<< /Type /Annot /Subtype /Link /Rect ${rStr} /Border [0 0 0] /A << /Type /Action /S /URI /URI ${pdfAsciiString(a.uri)} >> >>`,
        );
        annotIds.push(aid);
        externalLinkCount++;
      } else if (a.kind === "goto" && a.targetAnchor) {
        const dest = pass2.anchors.get(a.targetAnchor);
        if (dest && pageObjIds[dest.pageIndex]) {
          const aid = allocObj();
          const targetPageObj = pageObjIds[dest.pageIndex];
          setObjStr(
            aid,
            `<< /Type /Annot /Subtype /Link /Rect ${rStr} /Border [0 0 0] /Dest [${targetPageObj} 0 R /XYZ ${fmt(dest.x)} ${fmt(dest.y)} null] >>`,
          );
          annotIds.push(aid);
          internalLinkCount++;
        }
      }
    }

    const xobjParts: string[] = [];
    for (const imName of pg.usedImages) {
      const oid = imgObjIds.get(imName);
      if (oid) xobjParts.push(`/${imName} ${oid} 0 R`);
    }
    const xobjStr = xobjParts.length > 0 ? ` /XObject << ${xobjParts.join(" ")} >>` : "";
    const annotsStr = annotIds.length > 0 ? ` /Annots [${annotIds.map((id) => `${id} 0 R`).join(" ")}]` : "";

    setObjStr(
      pageId,
      `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${fmt(pg.widthPt)} ${fmt(pg.heightPt)}] /Resources << /Font << ${fontDictBody} >>${xobjStr} >> /Contents ${contentId} 0 R${annotsStr} >>`,
    );
  }

  // Build Hierarchical PDF Outlines (Heading 1 -> nested Heading 2 -> nested Heading 3)
  let outlinesRefStr = "";
  let outlineCount = 0;
  const validOutlines = model.outline.filter((o) => pass2.anchors.has(o.anchorId));
  if (validOutlines.length > 0) {
    interface OutlineNode {
      objId: number;
      title: string;
      level: number;
      anchorId: string;
      parentId: number;
      children: OutlineNode[];
    }
    const outlinesRootId = allocObj();
    const rootChildren: OutlineNode[] = [];
    const stack: OutlineNode[] = [];
    outlineCount = validOutlines.length;

    for (const item of validOutlines) {
      const node: OutlineNode = {
        objId: allocObj(),
        title: item.text,
        level: item.level,
        anchorId: item.anchorId,
        parentId: outlinesRootId,
        children: [],
      };
      while (stack.length > 0 && stack[stack.length - 1].level >= item.level) {
        stack.pop();
      }
      if (stack.length === 0) {
        node.parentId = outlinesRootId;
        rootChildren.push(node);
      } else {
        const parent = stack[stack.length - 1];
        node.parentId = parent.objId;
        parent.children.push(node);
      }
      stack.push(node);
    }

    const countSubtree = (n: OutlineNode): number =>
      n.children.reduce((acc, c) => acc + 1 + countSubtree(c), 0);

    const emitSiblings = (siblings: OutlineNode[]) => {
      for (let i = 0; i < siblings.length; i++) {
        const n = siblings[i];
        const dest = pass2.anchors.get(n.anchorId)!;
        const targetPageObj = pageObjIds[dest.pageIndex];
        const prevStr = i > 0 ? ` /Prev ${siblings[i - 1].objId} 0 R` : "";
        const nextStr = i + 1 < siblings.length ? ` /Next ${siblings[i + 1].objId} 0 R` : "";
        const childStr =
          n.children.length > 0
            ? ` /First ${n.children[0].objId} 0 R /Last ${n.children[n.children.length - 1].objId} 0 R /Count ${countSubtree(n)}`
            : "";
        setObjStr(
          n.objId,
          `<< /Title ${pdfLiteralString(n.title)} /Parent ${n.parentId} 0 R${prevStr}${nextStr}${childStr} /Dest [${targetPageObj} 0 R /XYZ ${fmt(dest.x)} ${fmt(dest.y)} null] >>`,
        );
        emitSiblings(n.children);
      }
    };
    emitSiblings(rootChildren);

    setObjStr(
      outlinesRootId,
      `<< /Type /Outlines /First ${rootChildren[0].objId} 0 R /Last ${rootChildren[rootChildren.length - 1].objId} 0 R /Count ${validOutlines.length} >>`,
    );
    outlinesRefStr = ` /Outlines ${outlinesRootId} 0 R /PageMode /UseOutlines`;
  }

  // Build PDF Named Destinations (/Names << /Dests ... >>) for external #bookmark PDF navigation
  let namesRefStr = "";
  const sortedNamedAnchors = Array.from(pass2.anchors.entries())
    .filter(([k]) => !k.startsWith("fnref-") && !k.startsWith("enref-"))
    .sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
  if (sortedNamedAnchors.length > 0) {
    const destsTreeId = allocObj();
    const namesId = allocObj();
    const pairs = sortedNamedAnchors
      .map(([name, dest]) => {
        const pObj = pageObjIds[dest.pageIndex];
        return `${pdfAsciiString(name)} [${pObj} 0 R /XYZ ${fmt(dest.x)} ${fmt(dest.y)} null]`;
      })
      .join(" ");
    setObjStr(destsTreeId, `<< /Names [${pairs}] >>`);
    setObjStr(namesId, `<< /Dests ${destsTreeId} 0 R >>`);
    namesRefStr = ` /Names ${namesId} 0 R`;
  }

  setObjStr(pagesId, `<< /Type /Pages /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(" ")}] /Count ${pageObjIds.length} >>`);
  setObjStr(catalogId, `<< /Type /Catalog /Pages ${pagesId} 0 R${outlinesRefStr}${namesRefStr} >>`);

  const now = new Date();
  const pdfDate = `D:${now.getUTCFullYear()}${String(now.getUTCMonth() + 1).padStart(2, "0")}${String(now.getUTCDate()).padStart(2, "0")}${String(now.getUTCHours()).padStart(2, "0")}${String(now.getUTCMinutes()).padStart(2, "0")}${String(now.getUTCSeconds()).padStart(2, "0")}Z`;
  setObjStr(
    infoId,
    `<< /Title ${pdfLiteralString(model.metadata.title || "Repaired Document")} /Author ${pdfLiteralString(model.metadata.author || "")} /Subject ${pdfLiteralString(model.metadata.subject || "")} /Creator (docx-doctor) /Producer (docx-doctor Native PDF 1.7 Writer) /CreationDate (${pdfDate}) >>`,
  );

  // Assemble final binary PDF with exact byte-accurate xref offsets
  const chunks: Uint8Array[] = [];
  let offset = 0;
  const pushBytes = (b: Uint8Array) => {
    chunks.push(b);
    offset += b.length;
  };
  const pushStr = (s: string) => pushBytes(encodeUtf8(s));

  // Header + binary comment marker (>0x80 bytes) per PDF 1.7 §7.5.2
  pushBytes(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37, 0x0a, 0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]));

  const offsets: number[] = [0];
  for (let i = 0; i < objects.length; i++) {
    offsets.push(offset);
    pushStr(`${i + 1} 0 obj\n`);
    pushBytes(objects[i]);
    pushStr("\nendobj\n");
  }

  const xrefOffset = offset;
  pushStr(`xref\n0 ${objects.length + 1}\n`);
  pushStr("0000000000 65535 f \n");
  for (let i = 1; i <= objects.length; i++) {
    pushStr(`${String(offsets[i]).padStart(10, "0")} 00000 n \n`);
  }
  pushStr(`trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R /Info ${infoId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`);

  const finalPdf = new Uint8Array(offset);
  let pos = 0;
  for (const c of chunks) {
    finalPdf.set(c, pos);
    pos += c.length;
  }

  return {
    pdfBytes: finalPdf,
    pageCount: pass2.pages.length,
    bookmarkPages: pass2.bookmarkPages,
    externalLinkCount,
    internalLinkCount,
    outlineCount,
  };
}
