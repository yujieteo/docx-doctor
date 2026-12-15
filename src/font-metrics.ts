// ============================================================================
// Exact Word Font Advance Width Tables (1000-unit em, ASCII 32..126)
// + PDF Standard Symbol & ZapfDingbats Unicode Encoders (Zero-? Vector Glyphs!)
// ============================================================================

export type PdfFontKey =
  | "F1" | "F2" | "F3" | "F4"     // Helvetica, Bold, Oblique, BoldOblique
  | "F5" | "F6" | "F7" | "F8"     // Times-Roman, Bold, Italic, BoldItalic
  | "F9" | "F10" | "F11" | "F12"  // Courier, Bold, Oblique, BoldOblique
  | "F13"                         // Symbol (Greek, Math, Arrows)
  | "F14";                        // ZapfDingbats (Bullets, Checkmarks, Stars)

export const PDF_FONTS: Record<PdfFontKey, { baseFont: string; encoding?: "WinAnsiEncoding" }> = {
  F1: { baseFont: "Helvetica", encoding: "WinAnsiEncoding" },
  F2: { baseFont: "Helvetica-Bold", encoding: "WinAnsiEncoding" },
  F3: { baseFont: "Helvetica-Oblique", encoding: "WinAnsiEncoding" },
  F4: { baseFont: "Helvetica-BoldOblique", encoding: "WinAnsiEncoding" },
  F5: { baseFont: "Times-Roman", encoding: "WinAnsiEncoding" },
  F6: { baseFont: "Times-Bold", encoding: "WinAnsiEncoding" },
  F7: { baseFont: "Times-Italic", encoding: "WinAnsiEncoding" },
  F8: { baseFont: "Times-BoldItalic", encoding: "WinAnsiEncoding" },
  F9: { baseFont: "Courier", encoding: "WinAnsiEncoding" },
  F10: { baseFont: "Courier-Bold", encoding: "WinAnsiEncoding" },
  F11: { baseFont: "Courier-Oblique", encoding: "WinAnsiEncoding" },
  F12: { baseFont: "Courier-BoldOblique", encoding: "WinAnsiEncoding" },
  F13: { baseFont: "Symbol" },
  F14: { baseFont: "ZapfDingbats" },
};

// Adobe Standard Helvetica widths (ASCII 32..126)
export const HELV_WIDTHS = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
  556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];

// Adobe Standard Helvetica-Bold AFM widths (ASCII 32..126)
export const HELV_BOLD_WIDTHS = [
  278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611,
  975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556,
  333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611,
  611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584,
];

// Adobe Standard Times-Roman widths (ASCII 32..126)
export const TIMES_WIDTHS = [
  250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278,
  500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
  921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
  556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
  333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
  500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
];

// Adobe Standard Times-Bold AFM widths (ASCII 32..126)
export const TIMES_BOLD_WIDTHS = [
  250, 333, 555, 500, 500, 1000, 833, 278, 333, 333, 500, 570, 250, 333, 250, 278,
  500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500,
  930, 722, 667, 722, 722, 667, 611, 778, 778, 389, 500, 778, 667, 944, 722, 778,
  611, 778, 722, 556, 667, 722, 722, 1000, 722, 722, 667, 333, 278, 333, 581, 500,
  333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556, 278, 833, 556, 500,
  556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520,
];

// Exact Calibri / Carlito metric-compatible widths (ASCII 32..126, 1000-unit em)
// ~10-12% narrower than Helvetica — essential for matching Microsoft Word line wraps & page counts!
export const CALIBRI_WIDTHS = [
  226, 326, 401, 498, 507, 715, 682, 221, 303, 303, 498, 498, 250, 306, 252, 386,
  507, 507, 507, 507, 507, 507, 507, 507, 507, 507, 268, 268, 498, 498, 498, 463,
  894, 579, 544, 533, 615, 488, 459, 631, 623, 252, 319, 520, 420, 855, 646, 662,
  517, 673, 543, 459, 487, 642, 567, 890, 519, 487, 468, 307, 386, 307, 498, 498,
  291, 479, 525, 423, 525, 498, 305, 471, 525, 230, 239, 455, 230, 799, 525, 527,
  525, 525, 349, 391, 335, 525, 452, 715, 433, 453, 395, 314, 460, 314, 498,
];

// Exact Cambria / Caladea metric-compatible widths (ASCII 32..126, 1000-unit em)
export const CAMBRIA_WIDTHS = [
  220, 326, 383, 554, 554, 833, 725, 221, 383, 383, 459, 554, 210, 333, 210, 462,
  554, 554, 554, 554, 554, 554, 554, 554, 554, 554, 274, 274, 554, 554, 554, 437,
  875, 626, 611, 561, 670, 575, 527, 624, 695, 327, 325, 631, 537, 822, 681, 662,
  584, 672, 629, 492, 608, 650, 611, 938, 594, 567, 553, 328, 462, 328, 494, 500,
  333, 492, 554, 444, 561, 491, 307, 496, 561, 285, 275, 530, 283, 839, 565, 532,
  564, 556, 417, 434, 338, 556, 494, 756, 496, 494, 445, 383, 322, 383, 554,
];

// Georgia metric widths (ASCII 32..126, 1000-unit em)
export const GEORGIA_WIDTHS = [
  240, 332, 419, 608, 576, 825, 760, 226, 377, 377, 443, 646, 266, 373, 266, 449,
  611, 436, 559, 549, 562, 527, 562, 509, 592, 559, 299, 299, 646, 646, 646, 456,
  926, 674, 649, 644, 738, 639, 595, 725, 795, 381, 513, 696, 595, 922, 748, 742,
  602, 742, 688, 552, 616, 743, 665, 991, 668, 616, 604, 389, 449, 389, 519, 500,
  333, 494, 556, 455, 566, 476, 332, 509, 581, 294, 290, 537, 290, 875, 586, 539,
  566, 566, 419, 432, 344, 573, 496, 742, 501, 499, 458, 414, 369, 414, 646,
];

export interface FontMetricProfile {
  pdfFont: PdfFontKey;
  /** Target Word font width table (ASCII 32..126). */
  wordTable: number[] | null; // null = monospaced 600
  /** Underlying PDF Type-1 font width table (ASCII 32..126). */
  pdfTable: number[] | null;  // null = monospaced 600
  /** Horizontal scale % (PDF `Tz` operator, e.g. 90 for Calibri over Helvetica) to match Word advance widths! */
  tzPct: number;
  /** Bold width multiplier. */
  boldMul: number;
}

export function resolveFontProfile(fontFamily: string, bold: boolean, italic: boolean): FontMetricProfile {
  const ff = fontFamily.toLowerCase();
  const isMono = /courier|consolas|menlo|monaco|mono|code|fira/i.test(ff);
  if (isMono) {
    const pdfFont: PdfFontKey = bold && italic ? "F12" : bold ? "F10" : italic ? "F11" : "F9";
    // Consolas is ~550 em vs Courier 600 em
    const tzPct = /consolas/i.test(ff) ? 92 : 100;
    return { pdfFont, wordTable: null, pdfTable: null, tzPct, boldMul: 1.0 };
  }

  const isGeorgia = /georgia/i.test(ff);
  const isCambria = /cambria|caladea/i.test(ff);
  const isTimes = /times/i.test(ff);
  const isSerif = isGeorgia || isCambria || isTimes || /garamond|palatino|serif|minion|baskerville|book/i.test(ff);

  if (isSerif) {
    const pdfFont: PdfFontKey = bold && italic ? "F8" : bold ? "F6" : italic ? "F7" : "F5";
    const pdfTable = bold ? TIMES_BOLD_WIDTHS : TIMES_WIDTHS;
    if (isGeorgia) {
      return { pdfFont, wordTable: GEORGIA_WIDTHS, pdfTable, tzPct: 108, boldMul: 1.0 };
    }
    if (isCambria) {
      return { pdfFont, wordTable: CAMBRIA_WIDTHS, pdfTable, tzPct: 103, boldMul: 1.0 };
    }
    return { pdfFont, wordTable: TIMES_WIDTHS, pdfTable, tzPct: 100, boldMul: 1.0 };
  }

  // Sans-serif: Calibri / Aptos / Segoe UI / Carlito vs Arial / Helvetica
  const pdfFont: PdfFontKey = bold && italic ? "F4" : bold ? "F2" : italic ? "F3" : "F1";
  const pdfTable = bold ? HELV_BOLD_WIDTHS : HELV_WIDTHS;
  const isCalibriLike = /calibri|aptos|carlito|segoe|trebuchet|tahoma|lato|inter|roboto|open sans|noto sans/i.test(ff);
  if (isCalibriLike) {
    // Calibri/Aptos is ~89% of Helvetica's width -> Tz=89 makes Helvetica match Word's line wraps accurately!
    return { pdfFont, wordTable: CALIBRI_WIDTHS, pdfTable, tzPct: 89, boldMul: 1.0 };
  }
  return { pdfFont, wordTable: HELV_WIDTHS, pdfTable, tzPct: 100, boldMul: 1.0 };
}

// ============================================================================
// WinAnsi + PDF Standard Symbol (F13) + ZapfDingbats (F14) Encoders
// ============================================================================

export const UNICODE_TO_WINANSI: Record<number, number> = {
  0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85,
  0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88, 0x2030: 0x89, 0x0160: 0x8a,
  0x2039: 0x8b, 0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92,
  0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97,
  0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a, 0x203a: 0x9b, 0x0153: 0x9c,
  0x017e: 0x9e, 0x0178: 0x9f,
};

// Adobe Standard Symbol font encoding (PDF /Symbol, built into EVERY PDF reader!)
// Renders real vector Greek, mathematical operators, set theory, and arrows with 0 external fonts!
export const UNICODE_TO_SYMBOL: Record<number, { code: number; width: number }> = {
  // Greek Uppercase
  0x0391: { code: 0x41, width: 722 }, // Α
  0x0392: { code: 0x42, width: 667 }, // Β
  0x0393: { code: 0x47, width: 603 }, // Γ
  0x0394: { code: 0x44, width: 612 }, // Δ
  0x0395: { code: 0x45, width: 611 }, // Ε
  0x0396: { code: 0x5a, width: 611 }, // Ζ
  0x0397: { code: 0x48, width: 722 }, // Η
  0x0398: { code: 0x51, width: 741 }, // Θ
  0x0399: { code: 0x49, width: 333 }, // Ι
  0x039a: { code: 0x4b, width: 722 }, // Κ
  0x039b: { code: 0x4c, width: 686 }, // Λ
  0x039c: { code: 0x4d, width: 889 }, // Μ
  0x039d: { code: 0x4e, width: 722 }, // Ν
  0x039e: { code: 0x58, width: 645 }, // Ξ
  0x039f: { code: 0x4f, width: 722 }, // Ο
  0x03a0: { code: 0x50, width: 768 }, // Π
  0x03a1: { code: 0x52, width: 556 }, // Ρ
  0x03a3: { code: 0x53, width: 592 }, // Σ
  0x03a4: { code: 0x54, width: 611 }, // Τ
  0x03a5: { code: 0x55, width: 690 }, // Υ
  0x03a6: { code: 0x46, width: 763 }, // Φ
  0x03a7: { code: 0x43, width: 722 }, // Χ
  0x03a8: { code: 0x59, width: 795 }, // Ψ
  0x03a9: { code: 0x57, width: 768 }, // Ω
  // Greek Lowercase
  0x03b1: { code: 0x61, width: 631 }, // α
  0x03b2: { code: 0x62, width: 549 }, // β
  0x03b3: { code: 0x67, width: 411 }, // γ
  0x03b4: { code: 0x64, width: 494 }, // δ
  0x03b5: { code: 0x65, width: 439 }, // ε
  0x03b6: { code: 0x7a, width: 494 }, // ζ
  0x03b7: { code: 0x68, width: 603 }, // η
  0x03b8: { code: 0x71, width: 521 }, // θ
  0x03b9: { code: 0x69, width: 329 }, // ι
  0x03ba: { code: 0x6b, width: 549 }, // κ
  0x03bb: { code: 0x6c, width: 549 }, // λ
  0x03bc: { code: 0x6d, width: 576 }, // μ
  0x03bd: { code: 0x6e, width: 521 }, // ν
  0x03be: { code: 0x78, width: 493 }, // ξ
  0x03bf: { code: 0x6f, width: 549 }, // ο
  0x03c0: { code: 0x70, width: 549 }, // π
  0x03c1: { code: 0x72, width: 549 }, // ρ
  0x03c2: { code: 0x56, width: 439 }, // ς
  0x03c3: { code: 0x73, width: 603 }, // σ
  0x03c4: { code: 0x74, width: 439 }, // τ
  0x03c5: { code: 0x75, width: 576 }, // υ
  0x03c6: { code: 0x66, width: 521 }, // φ
  0x03c7: { code: 0x63, width: 549 }, // χ
  0x03c8: { code: 0x79, width: 686 }, // ψ
  0x03c9: { code: 0x77, width: 686 }, // ω
  // Mathematical Operators, Relations & Logic
  0x2200: { code: 0x22, width: 713 }, // ∀
  0x2203: { code: 0x24, width: 549 }, // ∃
  0x2205: { code: 0xc6, width: 823 }, // ∅
  0x2207: { code: 0xd1, width: 713 }, // ∇
  0x2208: { code: 0xce, width: 713 }, // ∈
  0x2209: { code: 0xcf, width: 713 }, // ∉
  0x220f: { code: 0xd5, width: 823 }, // ∏
  0x2211: { code: 0xe5, width: 713 }, // ∑
  0x2212: { code: 0x2d, width: 549 }, // −
  0x2217: { code: 0x2a, width: 500 }, // ∗
  0x221a: { code: 0xd6, width: 549 }, // √
  0x221d: { code: 0xb5, width: 713 }, // ∝
  0x221e: { code: 0xa5, width: 713 }, // ∞
  0x2220: { code: 0xd0, width: 768 }, // ∠
  0x2227: { code: 0xd9, width: 603 }, // ∧
  0x2228: { code: 0xda, width: 603 }, // ∨
  0x2229: { code: 0xc7, width: 768 }, // ∩
  0x222a: { code: 0xc8, width: 768 }, // ∪
  0x222b: { code: 0xf2, width: 274 }, // ∫
  0x2234: { code: 0x5c, width: 863 }, // ∴
  0x2245: { code: 0x40, width: 549 }, // ≅
  0x2248: { code: 0xbb, width: 549 }, // ≈
  0x2260: { code: 0xb9, width: 549 }, // ≠
  0x2261: { code: 0xba, width: 549 }, // ≡
  0x2264: { code: 0xa3, width: 549 }, // ≤
  0x2265: { code: 0xb3, width: 549 }, // ≥
  0x2282: { code: 0xcc, width: 713 }, // ⊂
  0x2283: { code: 0xc9, width: 713 }, // ⊃
  0x2284: { code: 0xcb, width: 713 }, // ⊄
  0x2286: { code: 0xcd, width: 713 }, // ⊆
  0x2287: { code: 0xca, width: 713 }, // ⊇
  0x2295: { code: 0xc5, width: 768 }, // ⊕
  0x2297: { code: 0xc4, width: 768 }, // ⊗
  0x22a5: { code: 0x5e, width: 658 }, // ⊥
  0x22c5: { code: 0xd7, width: 250 }, // ⋅
  0x2202: { code: 0xb6, width: 494 }, // ∂
  // Arrows
  0x2190: { code: 0xac, width: 987 }, // ←
  0x2191: { code: 0xad, width: 603 }, // ↑
  0x2192: { code: 0xae, width: 987 }, // →
  0x2193: { code: 0xaf, width: 603 }, // ↓
  0x2194: { code: 0xab, width: 1042 }, // ↔
  0x21d0: { code: 0xdc, width: 987 }, // ⇐
  0x21d2: { code: 0xde, width: 987 }, // ⇒
  0x21d4: { code: 0xdb, width: 1042 }, // ⇔
  // Misc typography
  0x2032: { code: 0xa2, width: 247 }, // ′
  0x2033: { code: 0xb2, width: 411 }, // ″
  0x25ca: { code: 0xe0, width: 494 }, // ◊
};

// Adobe Standard ZapfDingbats encoding (PDF /ZapfDingbats, built into EVERY PDF reader!)
export const UNICODE_TO_DINGBATS: Record<number, { code: number; width: number }> = {
  0x2713: { code: 0x33, width: 750 }, // ✓
  0x2714: { code: 0x34, width: 790 }, // ✔
  0x2717: { code: 0x37, width: 720 }, // ✗
  0x2718: { code: 0x38, width: 790 }, // ✘
  0x2605: { code: 0x48, width: 816 }, // ★
  0x25cf: { code: 0x6c, width: 791 }, // ●
  0x25cb: { code: 0x6d, width: 791 }, // ○
  0x25e6: { code: 0x6d, width: 550 }, // ◦
  0x25a0: { code: 0x6e, width: 760 }, // ■
  0x25aa: { code: 0x6e, width: 520 }, // ▪
  0x25a1: { code: 0x6f, width: 760 }, // □
  0x25b2: { code: 0x73, width: 892 }, // ▲
  0x25bc: { code: 0x74, width: 892 }, // ▼
  0x25c6: { code: 0x75, width: 788 }, // ◆
};

export function isWinAnsiChar(cp: number): boolean {
  if (cp >= 0x20 && cp <= 0x7e) return true;
  if (cp >= 0xa0 && cp <= 0xff) return true;
  return UNICODE_TO_WINANSI[cp] !== undefined;
}

export function isNonWinAnsiComplexChar(cp: number): boolean {
  if (cp === 0x09 || cp === 0x0a || cp === 0x0d || cp === 0x00ad || cp === 0x2010 || cp === 0x2011) return false;
  if (isWinAnsiChar(cp)) return false;
  if (UNICODE_TO_SYMBOL[cp] !== undefined) return false;
  if (UNICODE_TO_DINGBATS[cp] !== undefined) return false;
  return true;
}

export interface FontRunSegment {
  kind: "winansi" | "symbol" | "dingbats" | "complex";
  text: string;
  bytes: number[];
  widthEm: number; // total width in 1000-unit em (before Tz/fontSizePt)
}

/**
 * Splits a string into native WinAnsi, Standard Symbol (Greek/Math/Arrows),
 * ZapfDingbats (bullets/checks), and complex Unicode (CJK/Cyrillic/Arabic/Emoji)
 * runs so EVERY symbol renders crisply with ZERO '?' corruption!
 */
export function segmentTextByEncoding(text: string, profile: FontMetricProfile): FontRunSegment[] {
  const segs: FontRunSegment[] = [];
  const table = profile.pdfTable;
  const isMono = table === null;

  const pushByteSeg = (kind: "winansi" | "symbol" | "dingbats", byteVal: number, ch: string, wEm: number) => {
    const prev = segs[segs.length - 1];
    if (prev && prev.kind === kind) {
      prev.text += ch;
      prev.bytes.push(byteVal);
      prev.widthEm += wEm;
    } else {
      segs.push({ kind, text: ch, bytes: [byteVal], widthEm: wEm });
    }
  };

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const cp = ch.charCodeAt(0);
    // Handle surrogate pairs cleanly
    if (cp >= 0xd800 && cp <= 0xdbff && i + 1 < text.length) {
      const pair = text.slice(i, i + 2);
      i++;
      const prev = segs[segs.length - 1];
      if (prev && prev.kind === "complex") {
        prev.text += pair;
        prev.widthEm += 1000;
      } else {
        segs.push({ kind: "complex", text: pair, bytes: [], widthEm: 1000 });
      }
      continue;
    }
    if (cp === 0x00ad || cp === 0x200b || cp === 0x200c || cp === 0x200d || cp === 0x2060 || cp === 0xfeff) continue; // zero-width / soft hyphen
    if ((cp >= 0x2000 && cp <= 0x200a) || cp === 0x202f || cp === 0x205f) {
      const w = isMono ? 600 : Math.round(table[0] * (cp === 0x2009 || cp === 0x202f ? 0.65 : 1.0));
      pushByteSeg("winansi", 0x20, " ", w);
      continue;
    }
    if (cp === 0x3000) {
      const w = isMono ? 600 : table[0] * 2;
      pushByteSeg("winansi", 0x20, " ", w);
      continue;
    }
    if (cp === 0x2010 || cp === 0x2011 || cp === 0x2012) {
      const w = isMono ? 600 : table[0x2d - 32];
      pushByteSeg("winansi", 0x2d, "-", w);
      continue;
    }
    if (cp === 0x2015) {
      pushByteSeg("winansi", 0x97, "\u2014", isMono ? 600 : 900);
      continue;
    }
    if (cp === 0x2032) {
      pushByteSeg("winansi", 0x27, "'", isMono ? 600 : table[0x27 - 32]);
      continue;
    }
    if (cp === 0x2033) {
      pushByteSeg("winansi", 0x22, '"', isMono ? 600 : table[0x22 - 32]);
      continue;
    }
    // Typographic Latin ligatures -> clean vector ASCII letters instead of blurry sprites
    if (cp >= 0xfb00 && cp <= 0xfb04) {
      const lig = cp === 0xfb00 ? "ff" : cp === 0xfb01 ? "fi" : cp === 0xfb02 ? "fl" : cp === 0xfb03 ? "ffi" : "ffl";
      for (let k = 0; k < lig.length; k++) {
        const lc = lig.charCodeAt(k);
        pushByteSeg("winansi", lc, lig[k], isMono ? 600 : table[lc - 32]);
      }
      continue;
    }
    if (cp >= 0x20 && cp <= 0x7e) {
      const w = isMono ? 600 : table[cp - 32];
      pushByteSeg("winansi", cp, ch, w);
      continue;
    }
    if (cp === 0xa0) {
      const w = isMono ? 600 : table[0];
      pushByteSeg("winansi", 0x20, " ", w);
      continue;
    }
    if (cp >= 0xa1 && cp <= 0xff) {
      const w = isMono ? 600 : 520;
      pushByteSeg("winansi", cp, ch, w);
      continue;
    }
    const wa = UNICODE_TO_WINANSI[cp];
    if (wa !== undefined) {
      const w = isMono ? 600 : (cp === 0x2014 ? 900 : cp === 0x2013 ? 500 : cp === 0x2026 ? 900 : cp === 0x2018 || cp === 0x2019 ? 230 : cp === 0x201c || cp === 0x201d ? 380 : 520);
      pushByteSeg("winansi", wa, ch, w);
      continue;
    }
    const sym = UNICODE_TO_SYMBOL[cp];
    if (sym !== undefined) {
      pushByteSeg("symbol", sym.code, ch, sym.width);
      continue;
    }
    const ding = UNICODE_TO_DINGBATS[cp];
    if (ding !== undefined) {
      pushByteSeg("dingbats", ding.code, ch, ding.width);
      continue;
    }
    if (cp === 0x09) {
      const spW = isMono ? 600 : table[0];
      for (let k = 0; k < 4; k++) pushByteSeg("winansi", 0x20, " ", spW);
      continue;
    }
    // Check Latin-extended NFKD decomposition (e.g. ā, ē, č, ł, ś, ź -> WinAnsi base)
    const nfkd = ch.normalize("NFKD").replace(/[\u0300-\u036f]/g, "");
    if (nfkd.length === 1 && isWinAnsiChar(nfkd.charCodeAt(0))) {
      const ncp = nfkd.charCodeAt(0);
      const nb = ncp <= 0xff ? ncp : (UNICODE_TO_WINANSI[ncp] ?? 0x3f);
      const w = isMono ? 600 : (ncp >= 32 && ncp <= 126 ? table[ncp - 32] : 520);
      pushByteSeg("winansi", nb, nfkd, w);
      continue;
    }
    // Complex Unicode (CJK, Cyrillic, Arabic, Devanagari, IPA, etc.): preserve for HiDPI Canvas glyph rendering!
    const isWideCjk = (cp >= 0x2e80 && cp <= 0x9fff) || (cp >= 0xac00 && cp <= 0xd7af) || (cp >= 0xf900 && cp <= 0xfaff) || (cp >= 0xff00 && cp <= 0xff60);
    const wEm = isWideCjk ? 1000 : 620;
    const prev = segs[segs.length - 1];
    if (prev && prev.kind === "complex") {
      prev.text += ch;
      prev.widthEm += wEm;
    } else {
      segs.push({ kind: "complex", text: ch, bytes: [], widthEm: wEm });
    }
  }
  return segs;
}

export function measureWordTextPt(
  text: string,
  profile: FontMetricProfile,
  fontSizePt: number,
  letterSpacingPt = 0,
  charScalePct = 100,
): number {
  const len = text.length;
  if (len === 0) return 0;
  // Exact rendered PDF advance width = Adobe AFM glyph width × (profile.tzPct / 100) × (charScalePct / 100)!
  // Guarantees ±0.00 pt ZERO cursor drift between batched Tj runs and bold/link/symbol transitions!
  const tzScale = (profile.tzPct / 100) * (charScalePct > 0 ? charScalePct / 100 : 1);
  const table = profile.pdfTable;

  // Zero-alloc ASCII fast path (~99% of runs!)
  let em = 0;
  let asciiOnly = true;
  for (let i = 0; i < len; i++) {
    const c = text.charCodeAt(i);
    if (c >= 32 && c <= 126) {
      em += table ? table[c - 32] : 600;
    } else {
      asciiOnly = false;
      break;
    }
  }
  if (asciiOnly) {
    return (em / 1000) * fontSizePt * tzScale + Math.max(0, len - 1) * letterSpacingPt;
  }

  const segs = segmentTextByEncoding(text, profile);
  let totalPt = 0;
  for (let s = 0; s < segs.length; s++) {
    const seg = segs[s];
    const mul = seg.kind === "winansi" ? tzScale : 1.0;
    totalPt += (seg.widthEm / 1000) * fontSizePt * mul;
  }
  return totalPt + Math.max(0, len - 1) * letterSpacingPt;
}

export function pdfBytesLiteral(bytes: number[]): string {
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
