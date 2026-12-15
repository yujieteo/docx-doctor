import {
  measureWordTextPt,
  PDF_FONTS,
  pdfBytesLiteral,
  resolveFontProfile,
  segmentTextByEncoding,
  type FontMetricProfile,
  type PdfFontKey,
} from "./font-metrics";
import { inspectAndRepairMedia } from "./media";
import {
  formatNumValue,
  type AnchorSpec,
  type BorderSpec,
  type ChartModel,
  type DocBlock,
  type DocLink,
  type DocModel,
  type DocSection,
  type ImageCropSpec,
  type NoteModel,
  type ParagraphBlock,
  type ResolvedRunStyle,
  type TableBlock,
  type TabStopSpec,
} from "./model";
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
// PDF Primitive Formatting Helpers
// ============================================================================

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

function pdfWinAnsiOrUnicodeTitle(text: string): string {
  // PDF DocEncoding / UTF-16BE BOM string for Outlines & Info dictionary (full Unicode support in PDF bookmarks!)
  let ascii = true;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c < 0x20 || c > 0x7e) {
      ascii = false;
      break;
    }
  }
  if (ascii) return pdfAsciiString(text);
  let hex = "<FEFF";
  for (let i = 0; i < text.length; i++) {
    hex += text.charCodeAt(i).toString(16).toUpperCase().padStart(4, "0");
  }
  return hex + ">";
}

// ============================================================================
// Image & Complex Unicode Glyph XObject Preparation
// ============================================================================

interface PdfImageResource {
  name: string; // e.g. Im1
  width: number;
  height: number;
  isJpeg: boolean;
  colorSpace: "/DeviceRGB" | "/DeviceGray" | "/DeviceCMYK";
  data: Uint8Array;
  compressed: boolean;
  alphaData?: Uint8Array;
  alphaCompressed?: boolean;
}

function jpegHasExifRotation(bytes: Uint8Array): boolean {
  // Fast APP1 (0xFFE1) EXIF orientation scan: returns true if EXIF Orientation tag (0x0112) is 2..8
  if (bytes.length < 16 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return false;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let off = 2;
  while (off + 4 < bytes.length && off < 65536) {
    if (bytes[off] !== 0xff) break;
    const marker = bytes[off + 1];
    if (marker === 0xda || marker === 0xd9) break;
    const segLen = view.getUint16(off + 2, false);
    if (segLen < 2 || off + 2 + segLen > bytes.length) break;
    if (marker === 0xe1 && segLen > 16) {
      // "Exif\0\0"
      if (bytes[off + 4] === 0x45 && bytes[off + 5] === 0x78 && bytes[off + 6] === 0x69 && bytes[off + 7] === 0x66) {
        const tiff = off + 10;
        const le = bytes[tiff] === 0x49 && bytes[tiff + 1] === 0x49;
        const ifdOff = tiff + view.getUint32(tiff + 4, le);
        if (ifdOff + 2 <= off + 2 + segLen) {
          const entries = view.getUint16(ifdOff, le);
          for (let i = 0; i < entries && ifdOff + 2 + (i + 1) * 12 <= off + 2 + segLen; i++) {
            const eOff = ifdOff + 2 + i * 12;
            if (view.getUint16(eOff, le) === 0x0112) {
              const orient = view.getUint16(eOff + 8, le);
              return orient >= 2 && orient <= 8;
            }
          }
        }
      }
    }
    off += 2 + segLen;
  }
  return false;
}

async function preparePdfImage(
  bytes: Uint8Array,
  mime: string,
  name: string,
  maxDisplayWPt = 500,
  maxDisplayHPt = 650,
): Promise<PdfImageResource | null> {
  const insp = inspectAndRepairMedia(bytes);
  if (!insp.valid) return null;
  const effectiveBytes = insp.repairedBytes ?? bytes;

  // Allow Safari/WebKit native decode attempts for TIFF & macOS Word embedded PDF figures too!
  const tryBrowserCanvas = insp.browserRenderable || insp.format === "tiff" || insp.format === "pdf";
  if (!tryBrowserCanvas) {
    return null;
  }

  // Fast lossless /DCTDecode passthrough for standard non-rotated RGB/Grayscale JPEGs within 200-DPI budget!
  // Route CMYK (4-comp), Progressive, EXIF-rotated, or oversized >2400px JPEGs through Canvas for exact browser parity!
  const maxPxW = Math.max(180, Math.min(2400, Math.ceil((maxDisplayWPt * 200) / 72)));
  const maxPxH = Math.max(180, Math.min(2400, Math.ceil((maxDisplayHPt * 200) / 72)));
  if (
    insp.format === "jpeg" &&
    insp.width > 0 &&
    insp.height > 0 &&
    !insp.jpegProgressive &&
    insp.jpegComponents !== 4 &&
    insp.width <= maxPxW * 1.35 &&
    insp.height <= maxPxH * 1.35 &&
    !jpegHasExifRotation(effectiveBytes)
  ) {
    const cs: PdfImageResource["colorSpace"] = insp.jpegComponents === 1 ? "/DeviceGray" : "/DeviceRGB";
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

  // Browser Canvas decode (PNG, GIF, BMP, WebP, SVG, plus EXIF-rotated / CMYK / Progressive / Oversized JPEGs, plus Safari TIFF/PDF)!
  if (typeof document !== "undefined" && typeof Blob !== "undefined" && typeof URL !== "undefined") {
    try {
      let decodeBytes = effectiveBytes;
      // Ensure SVGs without explicit width/height attributes decode with exact pixel dimensions in Chrome!
      if (insp.format === "svg") {
        const svgText = new TextDecoder("utf-8", { fatal: false }).decode(effectiveBytes);
        if (!/\bwidth\s*=/i.test(svgText.slice(0, 600)) || !/\bheight\s*=/i.test(svgText.slice(0, 600))) {
          const sw = Math.max(300, Math.round(maxDisplayWPt * 2.5));
          const sh = Math.max(200, Math.round(maxDisplayHPt * 2.5));
          const patched = svgText.replace(/<svg\b/i, `<svg width="${sw}" height="${sh}"`);
          decodeBytes = encodeUtf8(patched);
        }
      }
      const blob = new Blob([decodeBytes as unknown as BlobPart], { type: insp.mime || mime });
      const url = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error("Image decode failed"));
          el.src = url;
        });
        const natW = img.naturalWidth || img.width || (insp.format === "svg" ? insp.width : 0);
        const natH = img.naturalHeight || img.height || (insp.format === "svg" ? insp.height : 0);
        if (natW > 0 && natH > 0) {
          const maxPxW = Math.max(180, Math.min(2400, Math.ceil((maxDisplayWPt * 200) / 72)));
          const maxPxH = Math.max(180, Math.min(2400, Math.ceil((maxDisplayHPt * 200) / 72)));
          const scale = Math.min(1, maxPxW / natW, maxPxH / natH);
          const w = Math.max(1, Math.round(natW * scale));
          const h = Math.max(1, Math.round(natH * scale));
          const canvas = document.createElement("canvas");
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext("2d");
          if (ctx) {
            // Composite onto crisp white so transparent PNG logos/diagrams NEVER show black halos or black boxes!
            ctx.fillStyle = "#FFFFFF";
            ctx.fillRect(0, 0, w, h);
            ctx.drawImage(img, 0, 0, w, h);

            // Photos (JPEG/WebP): re-encode as compact sRGB JPEG (/DCTDecode) with EXIF baked in!
            if (insp.format === "jpeg" || insp.format === "webp") {
              const dataUrl = canvas.toDataURL("image/jpeg", 0.88);
              const comma = dataUrl.indexOf(",");
              if (comma > 0 && dataUrl.startsWith("data:image/jpeg;base64,")) {
                const bin = atob(dataUrl.slice(comma + 1));
                const jpegBytes = new Uint8Array(bin.length);
                for (let k = 0; k < bin.length; k++) jpegBytes[k] = bin.charCodeAt(k);
                return {
                  name,
                  width: w,
                  height: h,
                  isJpeg: true,
                  colorSpace: "/DeviceRGB",
                  data: jpegBytes,
                  compressed: false,
                };
              }
            }

            const rgba = ctx.getImageData(0, 0, w, h).data;
            const rgb = new Uint8Array(w * h * 3);
            for (let i = 0, p = 0; i < w * h; i++, p += 4) {
              rgb[i * 3] = rgba[p];
              rgb[i * 3 + 1] = rgba[p + 1];
              rgb[i * 3 + 2] = rgba[p + 2];
            }
            const compRgb = await deflateZlib(rgb);
            return {
              name,
              width: w,
              height: h,
              isJpeg: false,
              colorSpace: "/DeviceRGB",
              data: compRgb ?? rgb,
              compressed: !!compRgb,
            };
          }
        }
      } finally {
        URL.revokeObjectURL(url);
      }
    } catch {
      // Fall through to JPEG passthrough or headless fallback swatch
    }
  }

  // Headless / Node / Bun JPEG passthrough fallback when Canvas is unavailable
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

  // Non-browser formats (TIFF/PDF) that failed Canvas decode in Chrome -> return null for clean placeholder
  if (!insp.browserRenderable) {
    return null;
  }

  // 3. Headless fallback swatch (Bun unit tests without Canvas)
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

/**
 * Renders non-WinAnsi / non-Symbol Unicode runs (CJK, Cyrillic, Arabic, Emoji) at 3x HiDPI
 * using real browser system fonts so they appear crisply in the PDF instead of '?'!
 */
interface ComplexGlyphSprite {
  img: PdfImageResource;
  widthPt: number;
  heightPt: number;
  ascentPt: number;
}

async function renderComplexUnicodeSprite(
  text: string,
  style: ResolvedRunStyle,
  fontSizePt: number,
  imName: string,
): Promise<ComplexGlyphSprite | null> {
  if (typeof document === "undefined") return null;
  try {
    const scale = 3; // 216 DPI crisp glyphs
    const canvas = document.createElement("canvas");
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;
    const cssFont = `${style.italic ? "italic " : ""}${style.bold ? "700 " : "400 "}${fontSizePt * scale}px ${style.fontFamily}, -apple-system, BlinkMacSystemFont, "PingFang SC", "Hiragino Sans", "Segoe UI", sans-serif`;
    ctx.font = cssFont;
    const m = ctx.measureText(text);
    const wPx = Math.max(4, Math.ceil(m.width + 4));
    const ascPx = Math.ceil((m.actualBoundingBoxAscent || fontSizePt * 0.85 * scale) + 2);
    const descPx = Math.ceil((m.actualBoundingBoxDescent || fontSizePt * 0.28 * scale) + 2);
    const hPx = Math.max(4, ascPx + descPx);
    canvas.width = wPx;
    canvas.height = hPx;
    const ctx2 = canvas.getContext("2d");
    if (!ctx2) return null;
    ctx2.font = cssFont;
    ctx2.fillStyle = style.color || "#111827";
    ctx2.textBaseline = "alphabetic";
    ctx2.fillText(text, 1, ascPx);
    const rgba = ctx2.getImageData(0, 0, wPx, hPx).data;
    const rgb = new Uint8Array(wPx * hPx * 3);
    const alpha = new Uint8Array(wPx * hPx);
    for (let i = 0, p = 0; i < wPx * hPx; i++, p += 4) {
      rgb[i * 3] = rgba[p];
      rgb[i * 3 + 1] = rgba[p + 1];
      rgb[i * 3 + 2] = rgba[p + 2];
      alpha[i] = rgba[p + 3];
    }
    const compRgb = await deflateZlib(rgb);
    const compAlpha = await deflateZlib(alpha);
    return {
      img: {
        name: imName,
        width: wPx,
        height: hPx,
        isJpeg: false,
        colorSpace: "/DeviceRGB",
        data: compRgb ?? rgb,
        compressed: !!compRgb,
        alphaData: compAlpha ?? alpha,
        alphaCompressed: !!compAlpha,
      },
      widthPt: wPx / scale,
      heightPt: hPx / scale,
      ascentPt: ascPx / scale,
    };
  } catch {
    return null;
  }
}

// ============================================================================
// Vector Drawing Helpers (Borders, Double Borders, Rounded Rects, Charts)
// ============================================================================

function drawBorderLine(ops: string[], x1: number, y1: number, x2: number, y2: number, b: BorderSpec | undefined) {
  if (!b || b.style === "none" || b.widthPt <= 0) return;
  const rgb = hexToRgbStr(b.color);
  if (b.style === "double") {
    const sw = Math.max(0.45, b.widthPt * 0.45);
    const gap = Math.max(1.2, b.widthPt * 0.9);
    const isHoriz = Math.abs(y2 - y1) < 0.01;
    if (isHoriz) {
      ops.push(
        `q ${fmt(sw)} w ${rgb} RG ${fmt(x1)} ${fmt(y1 + gap * 0.5)} m ${fmt(x2)} ${fmt(y2 + gap * 0.5)} l ${fmt(x1)} ${fmt(y1 - gap * 0.5)} m ${fmt(x2)} ${fmt(y2 - gap * 0.5)} l S Q`,
      );
    } else {
      ops.push(
        `q ${fmt(sw)} w ${rgb} RG ${fmt(x1 - gap * 0.5)} ${fmt(y1)} m ${fmt(x2 - gap * 0.5)} ${fmt(y2)} l ${fmt(x1 + gap * 0.5)} ${fmt(y1)} m ${fmt(x2 + gap * 0.5)} ${fmt(y2)} l S Q`,
      );
    }
    return;
  }
  const dash = b.style === "dashed" ? "[4 2] 0 d " : b.style === "dotted" ? "[1 2] 0 d " : "";
  ops.push(`q ${fmt(b.widthPt)} w ${rgb} RG ${dash}${fmt(x1)} ${fmt(y1)} m ${fmt(x2)} ${fmt(y2)} l S Q`);
}

function drawRoundedRectPath(x: number, y: number, w: number, h: number, rIn: number): string {
  const r = Math.min(rIn, w / 2, h / 2);
  const k = r * 0.55228475;
  return [
    `${fmt(x + r)} ${fmt(y)} m`,
    `${fmt(x + w - r)} ${fmt(y)} l`,
    `${fmt(x + w - r + k)} ${fmt(y)} ${fmt(x + w)} ${fmt(y + r - k)} ${fmt(x + w)} ${fmt(y + r)} c`,
    `${fmt(x + w)} ${fmt(y + h - r)} l`,
    `${fmt(x + w)} ${fmt(y + h - r + k)} ${fmt(x + w - r + k)} ${fmt(y + h)} ${fmt(x + w - r)} ${fmt(y + h)} c`,
    `${fmt(x + r)} ${fmt(y + h)} l`,
    `${fmt(x + r - k)} ${fmt(y + h)} ${fmt(x)} ${fmt(y + h - r + k)} ${fmt(x)} ${fmt(y + h - r)} c`,
    `${fmt(x)} ${fmt(y + r)} l`,
    `${fmt(x)} ${fmt(y + r - k)} ${fmt(x + r - k)} ${fmt(y)} ${fmt(x + r)} ${fmt(y)} c`,
    `h`,
  ].join(" ");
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

/**
 * Pure-vector native PDF renderer for OOXML word/charts/chart*.xml (column, bar, line, area, pie).
 */
function drawVectorChart(ops: string[], chart: ChartModel, x: number, bottomPdfY: number, w: number, h: number) {
  // Outer chart card
  ops.push(`q 1 1 1 rg ${fmt(x)} ${fmt(bottomPdfY)} ${fmt(w)} ${fmt(h)} re f 0.85 0.88 0.92 RG 0.6 w ${fmt(x)} ${fmt(bottomPdfY)} ${fmt(w)} ${fmt(h)} re S Q`);

  const titleH = chart.title ? 20 : 6;
  const legendH = chart.series.length > 0 ? 18 : 6;
  const padL = chart.chartType === "pie" ? 16 : 40;
  const padR = 14;
  const padT = titleH + 8;
  const padB = legendH + (chart.chartType === "pie" ? 8 : 24);

  const plotX = x + padL;
  const plotY = bottomPdfY + padB;
  const plotW = Math.max(40, w - padL - padR);
  const plotH = Math.max(40, h - padT - padB);

  const labelProf = resolveFontProfile("Calibri", false, false);
  const titleProf = resolveFontProfile("Calibri", true, false);

  if (chart.title) {
    const tW = measureWordTextPt(chart.title, titleProf, 10.5);
    const tx = x + Math.max(8, (w - tW) / 2);
    const ty = bottomPdfY + h - 16;
    ops.push(`BT /F2 10.5 Tf 89 Tz 0.12 0.16 0.24 rg ${fmt(tx)} ${fmt(ty)} Td ${pdfAsciiString(chart.title)} Tj 100 Tz ET`);
  }

  if (chart.chartType === "pie") {
    const vals = chart.series[0]?.values ?? [];
    const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    const cx = plotX + plotW / 2;
    const cy = plotY + plotH / 2;
    const rad = Math.min(plotW, plotH) * 0.44;
    const piePalette = ["#4472C4", "#ED7D31", "#70AD47", "#FFC000", "#5B9BD5", "#9E480E", "#636363"];
    let angle = Math.PI / 2;
    for (let i = 0; i < vals.length; i++) {
      const frac = Math.max(0, vals[i]) / total;
      if (frac <= 0) continue;
      const sweep = frac * Math.PI * 2;
      const steps = Math.max(6, Math.ceil(sweep / 0.2));
      const col = piePalette[i % piePalette.length];
      const pathOps: string[] = [`${fmt(cx)} ${fmt(cy)} m`];
      for (let s = 0; s <= steps; s++) {
        const a = angle - (sweep * s) / steps;
        pathOps.push(`${fmt(cx + Math.cos(a) * rad)} ${fmt(cy + Math.sin(a) * rad)} l`);
      }
      pathOps.push("h");
      ops.push(`q ${hexToRgbStr(col)} rg 1 1 1 RG 0.8 w ${pathOps.join(" ")} B Q`);
      angle -= sweep;
    }
    // Pie legend using categories
    let lx = x + 12;
    const ly = bottomPdfY + 6;
    for (let i = 0; i < Math.min(chart.categories.length, 6); i++) {
      const col = piePalette[i % piePalette.length];
      const lbl = chart.categories[i].slice(0, 14);
      ops.push(`q ${hexToRgbStr(col)} rg ${fmt(lx)} ${fmt(ly + 1)} 6 6 re f Q`);
      ops.push(`BT /F1 7.5 Tf 89 Tz 0.25 0.3 0.38 rg ${fmt(lx + 9)} ${fmt(ly + 1.5)} Td ${pdfAsciiString(lbl)} Tj 100 Tz ET`);
      lx += measureWordTextPt(lbl, labelProf, 7.5) + 20;
      if (lx > x + w - 40) break;
    }
    return;
  }

  // Compute max numeric value across all series
  let maxVal = 0;
  for (const s of chart.series) {
    for (const v of s.values) if (v > maxVal) maxVal = v;
  }
  if (maxVal <= 0) maxVal = 10;
  const nicePow = Math.pow(10, Math.floor(Math.log10(maxVal)));
  const niceMax = Math.ceil(maxVal / nicePow) * nicePow;

  // Horizontal gridlines & Y ticks (4 steps)
  const ticks = 4;
  for (let t = 0; t <= ticks; t++) {
    const frac = t / ticks;
    const gy = plotY + frac * plotH;
    ops.push(`q 0.89 0.91 0.94 RG 0.45 w ${fmt(plotX)} ${fmt(gy)} m ${fmt(plotX + plotW)} ${fmt(gy)} l S Q`);
    const tickStr = String(Math.round(niceMax * frac * 10) / 10);
    const tw = measureWordTextPt(tickStr, labelProf, 7.5);
    ops.push(`BT /F1 7.5 Tf 89 Tz 0.4 0.45 0.52 rg ${fmt(plotX - tw - 4)} ${fmt(gy - 2.5)} Td ${pdfAsciiString(tickStr)} Tj 100 Tz ET`);
  }
  // Axes
  ops.push(`q 0.55 0.6 0.68 RG 0.75 w ${fmt(plotX)} ${fmt(plotY)} m ${fmt(plotX + plotW)} ${fmt(plotY)} l ${fmt(plotX)} ${fmt(plotY)} m ${fmt(plotX)} ${fmt(plotY + plotH)} l S Q`);

  const nCats = Math.max(1, chart.categories.length);
  const nSer = chart.series.length;
  const catSlot = plotW / nCats;

  if (chart.chartType === "column" || chart.chartType === "bar") {
    const groupW = catSlot * 0.72;
    const barW = Math.max(3, groupW / nSer - 1.5);
    for (let ci = 0; ci < nCats; ci++) {
      const gx = plotX + ci * catSlot + (catSlot - groupW) / 2;
      for (let si = 0; si < nSer; si++) {
        const val = Math.max(0, chart.series[si].values[ci] ?? 0);
        const bh = (val / niceMax) * plotH;
        const bx = gx + si * (barW + 1.5);
        ops.push(`q ${hexToRgbStr(chart.series[si].color)} rg ${fmt(bx)} ${fmt(plotY)} ${fmt(barW)} ${fmt(bh)} re f Q`);
      }
      const catLbl = (chart.categories[ci] ?? "").slice(0, 12);
      const cw = measureWordTextPt(catLbl, labelProf, 7.5);
      ops.push(`BT /F1 7.5 Tf 89 Tz 0.25 0.3 0.38 rg ${fmt(plotX + ci * catSlot + (catSlot - cw) / 2)} ${fmt(plotY - 11)} Td ${pdfAsciiString(catLbl)} Tj 100 Tz ET`);
    }
  } else {
    // Line / Area chart
    for (let si = 0; si < nSer; si++) {
      const ser = chart.series[si];
      const pts: Array<[number, number]> = [];
      for (let ci = 0; ci < nCats; ci++) {
        const px = plotX + (ci + 0.5) * catSlot;
        const py = plotY + (Math.max(0, ser.values[ci] ?? 0) / niceMax) * plotH;
        pts.push([px, py]);
      }
      if (pts.length >= 2) {
        const path = pts.map(([px, py], i) => `${fmt(px)} ${fmt(py)} ${i === 0 ? "m" : "l"}`).join(" ");
        ops.push(`q ${hexToRgbStr(ser.color)} RG 1.6 w ${path} S Q`);
      }
      for (const [px, py] of pts) {
        ops.push(`q ${hexToRgbStr(ser.color)} rg ${fmt(px - 2.2)} ${fmt(py - 2.2)} 4.4 4.4 re f Q`);
      }
    }
    for (let ci = 0; ci < nCats; ci++) {
      const catLbl = (chart.categories[ci] ?? "").slice(0, 12);
      const cw = measureWordTextPt(catLbl, labelProf, 7.5);
      ops.push(`BT /F1 7.5 Tf 89 Tz 0.25 0.3 0.38 rg ${fmt(plotX + ci * catSlot + (catSlot - cw) / 2)} ${fmt(plotY - 11)} Td ${pdfAsciiString(catLbl)} Tj 100 Tz ET`);
    }
  }

  // Series Legend
  let lx = plotX;
  const ly = bottomPdfY + 6;
  for (let si = 0; si < Math.min(nSer, 6); si++) {
    const ser = chart.series[si];
    const lbl = ser.name.slice(0, 18);
    ops.push(`q ${hexToRgbStr(ser.color)} rg ${fmt(lx)} ${fmt(ly + 1)} 7 6 re f Q`);
    ops.push(`BT /F1 7.5 Tf 89 Tz 0.25 0.3 0.38 rg ${fmt(lx + 10)} ${fmt(ly + 1.5)} Td ${pdfAsciiString(lbl)} Tj 100 Tz ET`);
    lx += measureWordTextPt(lbl, labelProf, 7.5) + 22;
    if (lx > x + w - 40) break;
  }
}

// ============================================================================
// Two-Pass Word-Physics PDF Layout Engine
// ============================================================================

interface PdfAnnotSpec {
  kind: "uri" | "goto";
  rect: [number, number, number, number];
  uri?: string;
  targetAnchor?: string;
}

interface FloatExclusion {
  topY: number;    // from top of page
  bottomY: number; // from top of page
  leftX: number;   // from left of page
  rightX: number;  // from left of page
}

interface PdfPageBuffer {
  sec: DocSection;
  sectionPageIndex: number; // 0-based within section (for titlePg & pgNumStart)
  widthPt: number;
  heightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  headerDistPt: number;
  footerDistPt: number;
  bgOps: string[];   // background fill + behindDoc floating drawings
  ops: string[];     // main page content
  fgOps: string[];   // inFront floating drawings + headers/footers + footnotes + page borders
  annots: PdfAnnotSpec[];
  usedImages: Set<string>;
  exclusions: FloatExclusion[];
  pageFootnotes: NoteModel[];
  pageFootnoteIds: Set<string>;
  footnoteReservedH: number;
}

interface AnchorDest {
  pageIndex: number;
  x: number;
  y: number;
}

interface LayoutAtom {
  kind: "word" | "space" | "tab" | "break" | "image" | "chart" | "placeholder" | "bookmark";
  text?: string;
  profile?: FontMetricProfile;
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
  crop?: ImageCropSpec;
  anchor?: AnchorSpec;
  chart?: ChartModel;
  placeholderLabel?: string;
  anchorName?: string;
  anchorSelfId?: string;
  footnoteId?: string;
  breakType?: "line" | "page" | "column";
}

function resolveTabAdvance(
  curRelX: number,
  areaWidth: number,
  atoms: LayoutAtom[],
  tabAtomIdx: number,
  tabStops: TabStopSpec[],
  defaultTabStopPt: number,
  indentLeftPt = 0,
): { advancePt: number; leader: TabStopSpec["leader"] } {
  const curMarginX = curRelX + indentLeftPt;
  const nextExplicit = tabStops.find((ts) => ts.posPt > curMarginX + 1.5);
  if (nextExplicit) {
    let trailW = 0;
    if (nextExplicit.val === "right" || nextExplicit.val === "center" || nextExplicit.val === "decimal") {
      for (let k = tabAtomIdx + 1; k < atoms.length; k++) {
        const a = atoms[k];
        if (a.kind === "tab" || a.kind === "break") break;
        if (nextExplicit.val === "decimal" && a.kind === "word" && a.text && a.text.includes(".")) {
          const beforeDot = a.text.slice(0, a.text.indexOf("."));
          trailW += a.profile && a.fontSizePt ? measureWordTextPt(beforeDot, a.profile, a.fontSizePt) : a.widthPt * 0.5;
          break;
        }
        trailW += a.widthPt;
      }
    }
    const stopRelX = Math.min(areaWidth, Math.max(0, nextExplicit.posPt - indentLeftPt));
    let targetX = stopRelX;
    if (nextExplicit.val === "right" || nextExplicit.val === "decimal") targetX = stopRelX - trailW - 0.25;
    else if (nextExplicit.val === "center") targetX = stopRelX - trailW / 2;
    return { advancePt: Math.max(6, targetX - curRelX), leader: nextExplicit.leader };
  }
  const step = Math.max(12, defaultTabStopPt);
  const nextDefault = Math.ceil((curMarginX + 1.5) / step) * step - indentLeftPt;
  return { advancePt: Math.max(6, Math.min(areaWidth, nextDefault) - curRelX), leader: "none" };
}

function tokenizeParagraphAtoms(
  p: ParagraphBlock,
  imageMap: Map<string, PdfImageResource>,
  resolveDynamicText: (fieldKind?: string, fieldTarget?: string, fallback?: string) => string,
  allowSideFloat = false,
  availBoxW = 468,
): { inlineAtoms: LayoutAtom[]; floatAtoms: LayoutAtom[] } {
  const atoms: LayoutAtom[] = [];
  const floatAtoms: LayoutAtom[] = [];
  // Check whether this paragraph has visible sibling text (a figure-only paragraph with <wp:anchor> MUST flow in-line so it pushes subsequent paragraphs & tables cleanly below it!)
  const hasVisibleText = p.inlines.some(
    (i) => (i.kind === "text" && !i.style.vanish && i.text.trim().length > 0) || i.kind === "math",
  );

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
      const profile = resolveFontProfile(inl.style.fontFamily, inl.style.bold, inl.style.italic);
      atoms.push({ kind: "tab", widthPt: 18, heightPt: inl.style.fontSizePt, profile, fontSizePt: inl.style.fontSizePt, style: inl.style, link: inl.link });
      continue;
    }
    if (inl.kind === "chart") {
      atoms.push({
        kind: "chart",
        chart: inl.chart,
        widthPt: inl.chart.widthPt,
        heightPt: inl.chart.heightPt,
        imgW: inl.chart.widthPt,
        imgH: inl.chart.heightPt,
      });
      continue;
    }
    if (inl.kind === "image") {
      const res = imageMap.get(inl.mediaPath);
      const atom: LayoutAtom = res
        ? {
            kind: "image",
            widthPt: inl.widthPt,
            heightPt: inl.heightPt,
            imgName: res.name,
            imgW: inl.widthPt,
            imgH: inl.heightPt,
            crop: inl.crop,
            anchor: inl.anchor,
            link: inl.link,
          }
        : {
            kind: "placeholder",
            widthPt: Math.min(440, Math.max(120, inl.widthPt)),
            heightPt: Math.min(200, Math.max(40, inl.heightPt)),
            imgW: Math.min(440, Math.max(120, inl.widthPt)),
            imgH: Math.min(200, Math.max(40, inl.heightPt)),
            anchor: inl.anchor,
            placeholderLabel: `[${inl.format.toUpperCase()} Figure: ${inl.alt.slice(0, 48)}]`,
            link: inl.link,
          };
      // ONLY float <wp:anchor> when:
      // 1) inside main flow (NEVER drop floating images inside table cells!), AND
      // 2) either behindDoc watermark/backdrop, OR a genuine side-by-side square/tight float (<= 62% of box width) with sibling text!
      // Wide figures (>62% width), figure-only paragraphs, wrapTopAndBottom, and wrapNone flow cleanly inline so ZERO text/tables EVER print on top of figures!
      const canSideWrap =
        allowSideFloat &&
        inl.anchor &&
        (inl.anchor.behindDoc ||
          ((inl.anchor.wrap === "square" || inl.anchor.wrap === "tight") &&
            hasVisibleText &&
            atom.widthPt <= availBoxW * 0.62));
      if (canSideWrap) {
        floatAtoms.push(atom);
      } else {
        atoms.push(atom);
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
      const profile = resolveFontProfile(st.fontFamily, st.bold, st.italic);
      const prefix = inl.noteType === "footnote" ? "fn" : "en";
      atoms.push({
        kind: "word",
        text: inl.label,
        profile,
        fontSizePt: st.fontSizePt,
        style: st,
        widthPt: measureWordTextPt(inl.label, profile, st.fontSizePt),
        heightPt: p.style.runDefaults.fontSizePt,
        link: { kind: "internal", anchor: `${prefix}-${inl.id}` },
        anchorSelfId: `${prefix}ref-${inl.id}`,
        footnoteId: inl.noteType === "footnote" ? inl.id : undefined,
      });
      continue;
    }
    if (inl.kind === "math") {
      const st: ResolvedRunStyle = { ...p.style.runDefaults, fontFamily: "Cambria", italic: true };
      const profile = resolveFontProfile(st.fontFamily, st.bold, st.italic);
      atoms.push({
        kind: "word",
        text: inl.text,
        profile,
        fontSizePt: st.fontSizePt,
        style: st,
        widthPt: measureWordTextPt(inl.text, profile, st.fontSizePt),
        heightPt: st.fontSizePt,
      });
      continue;
    }
    if (inl.kind === "text") {
      if (inl.style.vanish) continue;
      const baseEffSize = inl.style.vertAlign === "baseline" ? inl.style.fontSizePt : Math.max(6.5, inl.style.fontSizePt * 0.72);
      const effSize = inl.style.smallCaps ? baseEffSize * 0.8 : baseEffSize;
      const profile = resolveFontProfile(inl.style.fontFamily, inl.style.bold, inl.style.italic);
      let resolved = resolveDynamicText(inl.fieldKind, inl.fieldTarget, inl.text);
      if (inl.style.smallCaps) resolved = resolved.toUpperCase();
      const lSp = inl.style.letterSpacingPt ?? 0;
      const cSc = inl.style.charScalePct ?? 100;
      const singleSpaceW = measureWordTextPt(" ", profile, effSize, lSp, cSc);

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
        const w = isSpace && tok.length === 1 && c0 === 32 ? singleSpaceW : measureWordTextPt(tok, profile, effSize, lSp, cSc);
        atoms.push({
          kind: isSpace ? "space" : "word",
          text: tok,
          profile,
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
  return { inlineAtoms: atoms, floatAtoms };
}

interface WrappedLine {
  atoms: LayoutAtom[];
  widthPt: number;
  heightPt: number;
  maxFontPt: number;
  maxVisualH: number; // height of tallest image/chart/placeholder on this line
  isFirstLine: boolean;
  endsWithHardBreak: boolean;
  leftOffsetPt?: number;
  availWidthPt?: number;
}

function wrapAtoms(
  atoms: LayoutAtom[],
  firstLineMaxW: number,
  contLineMaxW: number,
  defaultFontPt: number,
  lineHeightMul: number,
  lineRule: "auto" | "exact" | "atLeast" = "auto",
  lineValPt = 0,
  tabStops: TabStopSpec[] = [],
  defaultTabStopPt = 36,
  indentLeftPt = 0,
  lineBoxForY?: (relY: number, isFirst: boolean) => { leftOffsetPt: number; availW: number },
  maxVisualHPt = 620,
): WrappedLine[] {
  const lines: WrappedLine[] = [];
  let cur: LayoutAtom[] = [];
  let curW = 0;
  let maxF = defaultFontPt;
  let maxImgH = 0;
  let isFirst = true;
  let relY = 0;

  const getCurLineBox = (): { leftOffsetPt: number; availW: number } => {
    if (lineBoxForY) return lineBoxForY(relY, isFirst);
    return { leftOffsetPt: 0, availW: Math.max(8, isFirst ? firstLineMaxW : contLineMaxW) };
  };

  const computeLineH = (): number => {
    const visualH = maxImgH > 0 ? maxImgH + 6 : 0;
    if (lineRule === "exact" && lineValPt > 0) {
      return Math.max(lineValPt, visualH);
    }
    if (lineRule === "atLeast" && lineValPt > 0) {
      return Math.max(lineValPt, maxF * 1.15, visualH);
    }
    return Math.max(maxF * lineHeightMul, visualH);
  };

  const flush = (hardBreak: boolean) => {
    while (cur.length > 0 && cur[cur.length - 1].kind === "space") {
      const sp = cur.pop()!;
      curW -= sp.widthPt;
    }
    const lh = computeLineH();
    const box = getCurLineBox();
    lines.push({
      atoms: cur,
      widthPt: Math.max(0, curW),
      heightPt: lh,
      maxFontPt: maxF,
      maxVisualH: maxImgH,
      isFirstLine: isFirst,
      endsWithHardBreak: hardBreak,
      leftOffsetPt: box.leftOffsetPt,
      availWidthPt: box.availW,
    });
    relY += lh;
    cur = [];
    curW = 0;
    maxF = defaultFontPt;
    maxImgH = 0;
    isFirst = false;
  };

  for (let ai = 0; ai < atoms.length; ai++) {
    const atom = atoms[ai];
    if (atom.kind === "break") {
      if (atom.breakType === "line") {
        flush(true);
      } else {
        flush(true);
        lines.push({
          atoms: [atom],
          widthPt: 0,
          heightPt: 0,
          maxFontPt: defaultFontPt,
          maxVisualH: 0,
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

    const availW = Math.max(8, getCurLineBox().availW);

    // Real tab-stop advance evaluated DURING line wrapping!
    if (atom.kind === "tab") {
      const { advancePt } = resolveTabAdvance(curW, availW, atoms, ai, tabStops, defaultTabStopPt, indentLeftPt);
      const tabAtom: LayoutAtom = { ...atom, widthPt: advancePt };
      cur.push(tabAtom);
      curW += advancePt;
      maxF = Math.max(maxF, atom.heightPt);
      continue;
    }

    // Clamp oversized image / chart / placeholder proportionally to BOTH available column width AND printable page height!
    if ((atom.kind === "image" || atom.kind === "chart" || atom.kind === "placeholder") && atom.imgW && atom.imgH) {
      const safeMaxH = Math.max(48, maxVisualHPt);
      if (atom.imgW > availW || atom.imgH > safeMaxH) {
        const scale = Math.min(availW / atom.imgW, safeMaxH / atom.imgH);
        atom.imgW = atom.imgW * scale;
        atom.imgH = atom.imgH * scale;
        atom.widthPt = atom.imgW;
        atom.heightPt = atom.imgH;
      }
    }

    // Flush current line FIRST if atom won't fit on current line (so subsequent oversized words STILL get split cleanly!)
    if (cur.length > 0 && curW + atom.widthPt > availW + 0.5 && atom.kind !== "space") {
      flush(false);
    }

    if (cur.length === 0 && atom.kind === "space") continue;

    // Break ANY word/URL/token wider than the current line box (preferring natural breakpoints -, /, _, . before character split!)
    const curAvailW = Math.max(8, getCurLineBox().availW);
    if (atom.kind === "word" && atom.text && atom.widthPt > curAvailW + 0.5 && atom.profile && atom.fontSizePt) {
      let rem = atom.text;
      const lSp = atom.style?.letterSpacingPt ?? 0;
      const cSc = atom.style?.charScalePct ?? 100;
      while (rem.length > 0) {
        const lineW = Math.max(8, getCurLineBox().availW);
        let cut = rem.length;
        while (cut > 1 && measureWordTextPt(rem.slice(0, cut), atom.profile, atom.fontSizePt, lSp, cSc) > lineW) {
          cut--;
        }
        // Prefer natural punctuation break (- / _ .) within the back half of the fit slice
        if (cut < rem.length && cut > 3) {
          for (let b = cut; b >= Math.ceil(cut * 0.45); b--) {
            const ch = rem[b - 1];
            if (ch === "-" || ch === "/" || ch === "_" || ch === ".") {
              cut = b;
              break;
            }
          }
        }
        const part = rem.slice(0, cut);
        const pw = measureWordTextPt(part, atom.profile, atom.fontSizePt, lSp, cSc);
        cur.push({ ...atom, text: part, widthPt: pw });
        curW += pw;
        maxF = Math.max(maxF, atom.heightPt);
        rem = rem.slice(cut);
        if (rem.length > 0) flush(false);
      }
      continue;
    }

    cur.push(atom);
    curW += atom.widthPt;
    if (atom.kind === "image" || atom.kind === "chart" || atom.kind === "placeholder") {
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

export async function generateNativePdf(model: DocModel): Promise<PdfBuildResult> {
  // 1. Scan max display dimensions per unique image (for 200-DPI smart downsampling on 35MB+ docs!)
  //    AND pre-collect complex non-WinAnsi/non-Symbol Unicode strings for crisp Canvas glyph sprites!
  const imgMaxDims = new Map<string, { wPt: number; hPt: number; bytes: Uint8Array; mime: string }>();
  const complexGlyphSpecs = new Map<string, { text: string; style: ResolvedRunStyle; fontSizePt: number }>();

  const scanTextForComplexGlyphs = (text: string, style: ResolvedRunStyle, fontSizePt: number) => {
    // Fast ASCII check
    let hasHigh = false;
    for (let i = 0; i < text.length; i++) {
      if (text.charCodeAt(i) > 0x7e) {
        hasHigh = true;
        break;
      }
    }
    if (!hasHigh) return;
    const prof = resolveFontProfile(style.fontFamily, style.bold, style.italic);
    const segs = segmentTextByEncoding(text, prof);
    for (const seg of segs) {
      if (seg.kind === "complex" && seg.text.trim().length > 0) {
        const key = `${seg.text}|${style.fontFamily}|${Math.round(fontSizePt * 10)}|${style.bold ? 1 : 0}|${style.italic ? 1 : 0}|${style.color}`;
        if (!complexGlyphSpecs.has(key)) {
          complexGlyphSpecs.set(key, { text: seg.text, style, fontSizePt });
        }
      }
    }
  };

  const scanBlocksForResources = (blocks: DocBlock[]) => {
    for (const blk of blocks) {
      if (blk.kind === "paragraph") {
        for (const inl of blk.inlines) {
          if (inl.kind === "image") {
            const cur = imgMaxDims.get(inl.mediaPath);
            if (!cur) {
              imgMaxDims.set(inl.mediaPath, { wPt: inl.widthPt, hPt: inl.heightPt, bytes: inl.bytes, mime: inl.mime });
            } else {
              if (inl.widthPt > cur.wPt) cur.wPt = inl.widthPt;
              if (inl.heightPt > cur.hPt) cur.hPt = inl.heightPt;
            }
          } else if (inl.kind === "text" && !inl.style.vanish) {
            const effSize = inl.style.vertAlign === "baseline" ? inl.style.fontSizePt : Math.max(6.5, inl.style.fontSizePt * 0.72);
            scanTextForComplexGlyphs(inl.text, inl.style, effSize);
          }
        }
      } else {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            if (!cell.skipped) scanBlocksForResources(cell.blocks);
          }
        }
      }
    }
  };

  for (const sec of model.sections) {
    scanBlocksForResources(sec.headerBlocks);
    scanBlocksForResources(sec.firstHeaderBlocks);
    scanBlocksForResources(sec.evenHeaderBlocks);
    scanBlocksForResources(sec.blocks);
    scanBlocksForResources(sec.footerBlocks);
    scanBlocksForResources(sec.firstFooterBlocks);
    scanBlocksForResources(sec.evenFooterBlocks);
  }
  for (const fn of model.footnotes) scanBlocksForResources(fn.blocks);
  for (const en of model.endnotes) scanBlocksForResources(en.blocks);

  const imageMap = new Map<string, PdfImageResource>();
  const complexSpriteMap = new Map<string, ComplexGlyphSprite>();
  let imgCounter = 0;

  for (const [mediaPath, info] of imgMaxDims.entries()) {
    const name = `Im${++imgCounter}`;
    const res = await preparePdfImage(info.bytes, info.mime, name, info.wPt, info.hPt);
    if (res) imageMap.set(mediaPath, res);
  }

  for (const [key, spec] of complexGlyphSpecs.entries()) {
    const name = `Im${++imgCounter}`;
    const sprite = await renderComplexUnicodeSprite(spec.text, spec.style, spec.fontSizePt, name);
    if (sprite) {
      complexSpriteMap.set(key, sprite);
      imageMap.set(`__glyph__:${key}`, sprite.img);
    }
  }

  // Index footnotes by ID for true page-bottom co-location!
  const footnoteById = new Map<string, NoteModel>();
  for (const fn of model.footnotes) footnoteById.set(fn.id, fn);

  const formatPageNumber = (num: number, fmtStr?: string): string => {
    if (!fmtStr || fmtStr === "decimal") return String(num);
    return formatNumValue(num, fmtStr);
  };

  // 2. Two-Pass Word-Physics Layout Engine
  const runLayoutPass = (
    knownTotalPages: number,
    knownBookmarkPages: Map<string, number>,
  ): { pages: PdfPageBuffer[]; anchors: Map<string, AnchorDest>; bookmarkPages: Map<string, number> } => {
    const pages: PdfPageBuffer[] = [];
    const anchors = new Map<string, AnchorDest>();
    const bookmarkPages = new Map<string, number>();

    let curPage!: PdfPageBuffer;
    let curSec!: DocSection;
    let curColBounds: Array<{ left: number; width: number }> = [];
    let curColIdx = 0;
    let cursorY = 0;
    let prevParaSpaceAfter = 0;
    let prevParaStyleId: string | undefined;

    const computeColBounds = (sec: DocSection): Array<{ left: number; width: number }> => {
      const areaLeft = sec.marginLeftPt;
      const areaWidth = Math.max(100, sec.widthPt - sec.marginLeftPt - sec.marginRightPt);
      const cols = sec.columns;
      if (!cols || cols.count <= 1) return [{ left: areaLeft, width: areaWidth }];
      if (cols.widthsPt && cols.widthsPt.length === cols.count) {
        const sumW = cols.widthsPt.reduce((a, b) => a + b, 0) + cols.spacePt * (cols.count - 1);
        const scale = sumW > areaWidth ? areaWidth / sumW : 1;
        const out: Array<{ left: number; width: number }> = [];
        let x = areaLeft;
        for (let i = 0; i < cols.count; i++) {
          const w = cols.widthsPt[i] * scale;
          out.push({ left: x, width: w });
          x += w + cols.spacePt * scale;
        }
        return out;
      }
      const colW = Math.max(48, (areaWidth - cols.spacePt * (cols.count - 1)) / cols.count);
      const out: Array<{ left: number; width: number }> = [];
      for (let i = 0; i < cols.count; i++) {
        out.push({ left: areaLeft + i * (colW + cols.spacePt), width: colW });
      }
      return out;
    };

    const estimateHeaderFooterH = (blocks: DocBlock[], areaW: number): number => {
      let total = 0;
      for (const blk of blocks) {
        if (blk.kind === "paragraph") {
          const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, (_fk, _ft, fb) => fb ?? "1");
          const lines = wrapAtoms(inlineAtoms, areaW, areaW, Math.min(10.5, blk.style.runDefaults.fontSizePt), 1.15, blk.style.lineRule, blk.style.lineValPt, blk.style.tabStops, model.defaultTabStopPt, 0, undefined, 160);
          total += lines.reduce((s, l) => s + l.heightPt, 0);
        } else {
          // Table in header/footer: sum rough row heights
          for (const row of blk.rows) {
            let maxH = Math.max(16, row.heightPt ?? 16);
            for (const cell of row.cells) {
              if (!cell.skipped) {
                let ch = cell.padTopPt + cell.padBottomPt;
                for (const cb of cell.blocks) {
                  if (cb.kind === "paragraph") {
                    const { inlineAtoms } = tokenizeParagraphAtoms(cb, imageMap, (_fk, _ft, fb) => fb ?? "1");
                    const cw = Math.max(40, cell.widthPt - cell.padLeftPt - cell.padRightPt);
                    const lines = wrapAtoms(inlineAtoms, cw, cw, Math.min(10.5, cb.style.runDefaults.fontSizePt), 1.15, cb.style.lineRule, cb.style.lineValPt, cb.style.tabStops, model.defaultTabStopPt, 0, undefined, 140);
                    ch += lines.reduce((s, l) => s + l.heightPt, 0);
                  }
                }
                if (ch > maxH) maxH = ch;
              }
            }
            total += maxH;
          }
        }
      }
      return Math.min(180, total);
    };

    const startPageForSection = (sec: DocSection, sectionPageIndex: number) => {
      curSec = sec;
      curColBounds = computeColBounds(sec);
      curColIdx = 0;
      const bgOps: string[] = [];
      if (model.pageBackgroundColor) {
        bgOps.push(`q ${hexToRgbStr(model.pageBackgroundColor)} rg 0 0 ${fmt(sec.widthPt)} ${fmt(sec.heightPt)} re f Q`);
      }
      const areaW = Math.max(100, sec.widthPt - sec.marginLeftPt - sec.marginRightPt);
      const isFirst = sectionPageIndex === 0;
      const pNumEst = sec.pgNumStart !== undefined ? sec.pgNumStart + sectionPageIndex : pages.length + 1;
      const isEven = pNumEst % 2 === 0;
      const activeHdr =
        sec.titlePg && isFirst
          ? sec.firstHeaderBlocks
          : model.evenAndOddHeaders && isEven && sec.evenHeaderBlocks.length > 0
            ? sec.evenHeaderBlocks
            : sec.headerBlocks;
      const activeFtr =
        sec.titlePg && isFirst
          ? sec.firstFooterBlocks
          : model.evenAndOddHeaders && isEven && sec.evenFooterBlocks.length > 0
            ? sec.evenFooterBlocks
            : sec.footerBlocks;
      // Match Word automatic header/footer expansion so tall banner headers NEVER overlap body text!
      const hdrH = activeHdr.length > 0 ? estimateHeaderFooterH(activeHdr, areaW) : 0;
      const ftrH = activeFtr.length > 0 ? estimateHeaderFooterH(activeFtr, areaW) : 0;
      const effMarginTop = hdrH > 0 ? Math.max(sec.marginTopPt, Math.max(14, sec.headerDistPt) + hdrH + 8) : sec.marginTopPt;
      const effMarginBottom = ftrH > 0 ? Math.max(sec.marginBottomPt, Math.max(18, sec.footerDistPt) + ftrH + 8) : sec.marginBottomPt;

      curPage = {
        sec,
        sectionPageIndex,
        widthPt: sec.widthPt,
        heightPt: sec.heightPt,
        marginTopPt: effMarginTop,
        marginBottomPt: effMarginBottom,
        marginLeftPt: sec.marginLeftPt,
        marginRightPt: sec.marginRightPt,
        headerDistPt: sec.headerDistPt,
        footerDistPt: sec.footerDistPt,
        bgOps,
        ops: [],
        fgOps: [],
        annots: [],
        usedImages: new Set<string>(),
        exclusions: [],
        pageFootnotes: [],
        pageFootnoteIds: new Set<string>(),
        footnoteReservedH: 0,
      };
      pages.push(curPage);
      cursorY = effMarginTop;
      prevParaSpaceAfter = 0;
      prevParaStyleId = undefined;
    };

    const advanceColumnOrPage = () => {
      if (curColIdx + 1 < curColBounds.length) {
        curColIdx++;
        cursorY = curPage.marginTopPt;
        prevParaSpaceAfter = 0;
        prevParaStyleId = undefined;
      } else {
        startPageForSection(curSec, curPage.sectionPageIndex + 1);
      }
    };

    const currentPageNum = () => {
      if (curSec && curSec.pgNumStart !== undefined) {
        return curSec.pgNumStart + curPage.sectionPageIndex;
      }
      return pages.length;
    };

    const resolveDynamicText = (fieldKind?: string, fieldTarget?: string, fallback = ""): string => {
      if (fieldKind === "PAGE") return formatPageNumber(currentPageNum(), curSec?.pgNumFmt);
      if (fieldKind === "NUMPAGES") return formatPageNumber(Math.max(1, knownTotalPages), curSec?.pgNumFmt);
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

    const pageEffectiveBottomY = (pg: PdfPageBuffer): number =>
      Math.max(pg.marginTopPt + 72, pg.heightPt - pg.marginBottomPt - pg.footnoteReservedH);

    // Emit a single image (with optional <a:srcRect> clipping path!)
    const emitImageOps = (
      ops: string[],
      page: PdfPageBuffer,
      imgName: string,
      x: number,
      bottomPdfY: number,
      w: number,
      h: number,
      crop?: ImageCropSpec,
    ) => {
      page.usedImages.add(imgName);
      if (crop && (crop.left > 0 || crop.top > 0 || crop.right > 0 || crop.bottom > 0)) {
        const visW = Math.max(0.05, 1 - crop.left - crop.right);
        const visH = Math.max(0.05, 1 - crop.top - crop.bottom);
        const fullW = w / visW;
        const fullH = h / visH;
        const drawX = x - crop.left * fullW;
        const drawY = bottomPdfY - crop.bottom * fullH;
        ops.push(`q ${fmt(x)} ${fmt(bottomPdfY)} ${fmt(w)} ${fmt(h)} re W n ${fmt(fullW)} 0 0 ${fmt(fullH)} ${fmt(drawX)} ${fmt(drawY)} cm /${imgName} Do Q`);
      } else {
        ops.push(`q ${fmt(w)} 0 0 ${fmt(h)} ${fmt(x)} ${fmt(bottomPdfY)} cm /${imgName} Do Q`);
      }
    };

    // Emit text run with exact FontMetricProfile Tz scaling + native Symbol (F13) + ZapfDingbats (F14) + HiDPI CJK sprites!
    const emitEncodedWord = (
      ops: string[],
      page: PdfPageBuffer,
      text: string,
      profile: FontMetricProfile,
      fs: number,
      style: ResolvedRunStyle,
      x: number,
      yDraw: number,
    ): number => {
      const lSp = style.letterSpacingPt ?? 0;
      const cSc = style.charScalePct ?? 100;
      const effTz = Math.round(profile.tzPct * (cSc / 100) * 10) / 10;
      const segs = segmentTextByEncoding(text, profile);
      const colorStr = hexToRgbStr(style.color);
      let cx = x;

      for (let s = 0; s < segs.length; s++) {
        const seg = segs[s];
        if (seg.kind === "winansi") {
          const tzOp = effTz !== 100 ? `${fmt(effTz)} Tz ` : "";
          const tcOp = lSp !== 0 ? `${fmt(lSp)} Tc ` : "";
          const resetOps = (effTz !== 100 ? " 100 Tz" : "") + (lSp !== 0 ? " 0 Tc" : "");
          ops.push(`BT /${profile.pdfFont} ${fmt(fs)} Tf ${tzOp}${tcOp}${colorStr} rg ${fmt(cx)} ${fmt(yDraw)} Td ${pdfBytesLiteral(seg.bytes)} Tj${resetOps} ET`);
          cx += (seg.widthEm / 1000) * fs * (effTz / 100) + Math.max(0, seg.bytes.length - 1) * lSp;
        } else if (seg.kind === "symbol") {
          ops.push(`BT /F13 ${fmt(fs)} Tf ${colorStr} rg ${fmt(cx)} ${fmt(yDraw)} Td ${pdfBytesLiteral(seg.bytes)} Tj ET`);
          cx += (seg.widthEm / 1000) * fs;
        } else if (seg.kind === "dingbats") {
          ops.push(`BT /F14 ${fmt(fs)} Tf ${colorStr} rg ${fmt(cx)} ${fmt(yDraw)} Td ${pdfBytesLiteral(seg.bytes)} Tj ET`);
          cx += (seg.widthEm / 1000) * fs;
        } else {
          // Complex Unicode (CJK/Cyrillic/Arabic/Emoji): use pre-rendered 3x HiDPI sprite if available!
          const key = `${seg.text}|${style.fontFamily}|${Math.round(fs * 10)}|${style.bold ? 1 : 0}|${style.italic ? 1 : 0}|${style.color}`;
          const sprite = complexSpriteMap.get(key);
          if (sprite) {
            page.usedImages.add(sprite.img.name);
            const imgY = yDraw - (sprite.heightPt - sprite.ascentPt);
            ops.push(`q ${fmt(sprite.widthPt)} 0 0 ${fmt(sprite.heightPt)} ${fmt(cx)} ${fmt(imgY)} cm /${sprite.img.name} Do Q`);
            cx += sprite.widthPt;
          } else {
            const fallbackW = (seg.widthEm / 1000) * fs;
            cx += fallbackW;
          }
        }
      }
      return cx - x;
    };

    // Place floating <wp:anchor> drawing on curPage (behindDoc, wrapNone, wrapSquare/tight)
    const placeFloatingAtom = (atom: LayoutAtom, sec: DocSection, colLeft: number, colWidth: number, paraTopY: number) => {
      const anc = atom.anchor!;
      let w = atom.imgW ?? atom.widthPt;
      let h = atom.imgH ?? atom.heightPt;
      const maxW = sec.widthPt - 16;
      if (w > maxW) {
        const sc = maxW / w;
        w *= sc;
        h *= sc;
      }

      // Compute horizontal X from left of page
      let x = colLeft;
      const hRefLeft = anc.posHRel === "page" ? 0 : anc.posHRel === "margin" ? sec.marginLeftPt : colLeft;
      const hRefW = anc.posHRel === "page" ? sec.widthPt : anc.posHRel === "margin" ? sec.widthPt - sec.marginLeftPt - sec.marginRightPt : colWidth;
      if (anc.posHAlign === "center") x = hRefLeft + Math.max(0, (hRefW - w) / 2);
      else if (anc.posHAlign === "right") x = hRefLeft + Math.max(0, hRefW - w);
      else if (anc.posHAlign === "left") x = hRefLeft;
      else if (anc.posHOffsetPt !== undefined) x = hRefLeft + anc.posHOffsetPt;
      x = Math.max(0, Math.min(sec.widthPt - w, x));

      // Compute vertical Y from top of page
      let topY = paraTopY;
      if (anc.posVRel === "page") {
        if (anc.posVAlign === "center") topY = Math.max(0, (sec.heightPt - h) / 2);
        else if (anc.posVAlign === "bottom") topY = Math.max(0, sec.heightPt - h);
        else if (anc.posVAlign === "top") topY = 0;
        else if (anc.posVOffsetPt !== undefined) topY = anc.posVOffsetPt;
      } else if (anc.posVRel === "margin") {
        const mH = sec.heightPt - sec.marginTopPt - sec.marginBottomPt;
        if (anc.posVAlign === "center") topY = sec.marginTopPt + Math.max(0, (mH - h) / 2);
        else if (anc.posVAlign === "bottom") topY = sec.marginTopPt + Math.max(0, mH - h);
        else if (anc.posVAlign === "top") topY = sec.marginTopPt;
        else if (anc.posVOffsetPt !== undefined) topY = sec.marginTopPt + anc.posVOffsetPt;
      } else if (anc.posVOffsetPt !== undefined) {
        topY = paraTopY + anc.posVOffsetPt;
      }
      topY = Math.max(0, Math.min(sec.heightPt - h, topY));

      const bottomPdfY = curPage.heightPt - (topY + h);
      const targetOps = anc.behindDoc ? curPage.bgOps : anc.wrap === "none" ? curPage.fgOps : curPage.ops;

      if (atom.kind === "image" && atom.imgName) {
        emitImageOps(targetOps, curPage, atom.imgName, x, bottomPdfY, w, h, atom.crop);
      } else if (atom.kind === "placeholder") {
        targetOps.push(`q 0.96 0.97 0.99 rg ${fmt(x)} ${fmt(bottomPdfY)} ${fmt(w)} ${fmt(h)} re f 0.6 0.66 0.75 RG 0.75 w [4 2] 0 d ${fmt(x)} ${fmt(bottomPdfY)} ${fmt(w)} ${fmt(h)} re S Q`);
      }

      if (atom.link) {
        const rect: [number, number, number, number] = [x, bottomPdfY, x + w, bottomPdfY + h];
        if (atom.link.kind === "external" && atom.link.url) curPage.annots.push({ kind: "uri", rect, uri: atom.link.url });
        else if (atom.link.kind === "internal" && atom.link.anchor) curPage.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
      }

      // Register square/tight text wrap exclusion rectangle on curPage!
      if (!anc.behindDoc && (anc.wrap === "square" || anc.wrap === "tight")) {
        curPage.exclusions.push({
          topY: Math.max(0, topY - anc.distTPt),
          bottomY: topY + h + anc.distBPt,
          leftX: Math.max(0, x - anc.distLPt),
          rightX: x + w + anc.distRPt,
        });
      }
    };

    const queuePageFootnote = (fnId: string, page: PdfPageBuffer) => {
      if (page.pageFootnoteIds.has(fnId)) return;
      const fn = footnoteById.get(fnId);
      if (!fn) return;
      page.pageFootnoteIds.add(fnId);
      page.pageFootnotes.push(fn);
      // Estimate exact height of this footnote to reserve at bottom of THIS page
      const areaW = Math.max(100, page.widthPt - page.marginLeftPt - page.marginRightPt - 16);
      let fnH = 4;
      for (const blk of fn.blocks) {
        if (blk.kind === "paragraph") {
          const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, resolveDynamicText);
          const lines = wrapAtoms(inlineAtoms, areaW, areaW, Math.min(9.5, blk.style.runDefaults.fontSizePt), 1.15);
          fnH += lines.reduce((s, l) => s + l.heightPt, 0) + 2;
        }
      }
      if (page.pageFootnotes.length === 1) fnH += 14; // separator rule + top margin
      page.footnoteReservedH += Math.min(180, fnH);
    };

    const emitWrappedLine = (
      page: PdfPageBuffer,
      targetOps: string[],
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
      minMarkerX?: number,
      areaWidthAlreadyAdjustedForFirstLine = false,
    ) => {
      const lineLeftBase = areaLeft + (line.isFirstLine && !listMarker ? firstLineIndent : 0);
      const effectiveAreaW = areaWidthAlreadyAdjustedForFirstLine
        ? areaWidth
        : areaWidth - (line.isFirstLine && !listMarker ? firstLineIndent : 0);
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

      const baselineFromTop = topY + Math.max(line.maxFontPt * 0.88, line.heightPt - line.maxFontPt * 0.24);
      const pdfBaselineY = page.heightPt - baselineFromTop;

      // Draw list marker on first line honoring Word's exact hanging indent (clamped inside cells so bullets NEVER bleed into adjacent columns!)
      if (line.isFirstLine && listMarker && paraStyle) {
        const mStyle = listMarkerStyle ?? paraStyle.runDefaults;
        const mProf = resolveFontProfile(mStyle.fontFamily, mStyle.bold, mStyle.italic);
        const mSize = mStyle.fontSizePt;
        const mW = measureWordTextPt(listMarker, mProf, mSize);
        const hang = paraStyle.firstLinePt < 0 ? paraStyle.firstLinePt : -Math.max(14, mW + 6);
        const clampMinX = minMarkerX !== undefined ? minMarkerX : page.marginLeftPt * 0.4;
        const markerX = Math.max(clampMinX, areaLeft + hang);
        emitEncodedWord(targetOps, page, listMarker, mProf, mSize, mStyle, markerX, pdfBaselineY);
      }

      let x = startX;
      // Fast WinAnsi text batching (only coalesces pure ASCII/WinAnsi runs with identical font/size/Tz/Tc/color/Y!)
      let batchBytes: number[] = [];
      let batchX = 0;
      let batchY = 0;
      let batchFont: PdfFontKey | null = null;
      let batchFs = 0;
      let batchTz = 100;
      let batchTc = 0;
      let batchColor = "";

      const flushTextBatch = () => {
        if (batchBytes.length > 0 && batchFont) {
          const tzOp = batchTz !== 100 ? `${fmt(batchTz)} Tz ` : "";
          const tcOp = batchTc !== 0 ? `${fmt(batchTc)} Tc ` : "";
          const resetOps = (batchTz !== 100 ? " 100 Tz" : "") + (batchTc !== 0 ? " 0 Tc" : "");
          targetOps.push(
            `BT /${batchFont} ${fmt(batchFs)} Tf ${tzOp}${tcOp}${hexToRgbStr(batchColor)} rg ${fmt(batchX)} ${fmt(batchY)} Td ${pdfBytesLiteral(batchBytes)} Tj${resetOps} ET`,
          );
          batchBytes = [];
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
        if (atom.footnoteId && allowPageBreakRecord) {
          queuePageFootnote(atom.footnoteId, page);
        }
        if (atom.kind === "chart" && atom.chart && atom.imgW && atom.imgH) {
          flushTextBatch();
          const boxBottomY = page.heightPt - (topY + atom.imgH + 2);
          drawVectorChart(targetOps, atom.chart, x, boxBottomY, atom.imgW, atom.imgH);
          x += atom.widthPt;
          continue;
        }
        if (atom.kind === "placeholder" && atom.imgW && atom.imgH) {
          flushTextBatch();
          const boxBottomY = page.heightPt - (topY + atom.imgH + 2);
          targetOps.push(`q 0.96 0.97 0.99 rg ${fmt(x)} ${fmt(boxBottomY)} ${fmt(atom.imgW)} ${fmt(atom.imgH)} re f 0.6 0.66 0.75 RG 0.75 w [4 2] 0 d ${fmt(x)} ${fmt(boxBottomY)} ${fmt(atom.imgW)} ${fmt(atom.imgH)} re S Q`);
          const label = atom.placeholderLabel ?? "[Figure]";
          const lfs = 8.5;
          const lp = resolveFontProfile("Calibri", false, false);
          const lw = measureWordTextPt(label, lp, lfs);
          const lx = x + Math.max(4, (atom.imgW - lw) / 2);
          const ly = boxBottomY + atom.imgH / 2 - lfs * 0.35;
          targetOps.push(`BT /F1 ${fmt(lfs)} Tf 89 Tz 0.28 0.34 0.42 rg ${fmt(lx)} ${fmt(ly)} Td ${pdfAsciiString(label)} Tj 100 Tz ET`);
          x += atom.widthPt;
          continue;
        }
        if (atom.kind === "image" && atom.imgName && atom.imgW && atom.imgH) {
          flushTextBatch();
          const imgBottomPdfY = page.heightPt - (topY + atom.imgH + 2);
          emitImageOps(targetOps, page, atom.imgName, x, imgBottomPdfY, atom.imgW, atom.imgH, atom.crop);
          if (atom.link) {
            const rect: [number, number, number, number] = [x, imgBottomPdfY, x + atom.imgW, imgBottomPdfY + atom.imgH];
            if (atom.link.kind === "external" && atom.link.url) page.annots.push({ kind: "uri", rect, uri: atom.link.url });
            else if (atom.link.kind === "internal" && atom.link.anchor) page.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
          }
          x += atom.widthPt;
          continue;
        }
        if (atom.kind === "tab") {
          flushTextBatch();
          const relX = x - areaLeft;
          const { advancePt, leader } = resolveTabAdvance(
            relX,
            areaWidth,
            line.atoms,
            ai,
            paraStyle?.tabStops ?? [],
            model.defaultTabStopPt,
            paraStyle?.indentLeftPt ?? 0,
          );
          if (leader !== "none" && advancePt > 12) {
            const ch = leader === "dot" ? "." : leader === "hyphen" ? "-" : "_";
            const fs = atom.fontSizePt ?? 10;
            const lp = resolveFontProfile("Calibri", false, false);
            const step = measureWordTextPt(ch + " ", lp, fs);
            const count = Math.max(1, Math.floor((advancePt - 6) / Math.max(3, step)));
            const leaderStr = (ch + " ").repeat(count).trim();
            targetOps.push(`BT /F1 ${fmt(fs)} Tf 89 Tz 0.55 0.58 0.64 rg ${fmt(x + 3)} ${fmt(pdfBaselineY)} Td ${pdfAsciiString(leaderStr)} Tj 100 Tz ET`);
          }
          x += advancePt;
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
              targetOps.push(`q ${hexToRgbStr(bg)} rg ${fmt(x)} ${fmt(pdfBaselineY - fs * 0.2)} ${fmt(w)} ${fmt(fs * 1.15)} re f Q`);
            }
            if (atom.style?.underline) {
              const uCol = atom.style.underlineColor ?? atom.style.color;
              targetOps.push(`q 0.5 w ${hexToRgbStr(uCol)} RG ${fmt(x)} ${fmt(pdfBaselineY - 1.5)} m ${fmt(x + w)} ${fmt(pdfBaselineY - 1.5)} l S Q`);
            }
          } else if (extraSpace === 0 && batchFont && atom.profile?.pdfFont === batchFont && atom.fontSizePt === batchFs && atom.text) {
            for (let k = 0; k < atom.text.length; k++) batchBytes.push(0x20);
          } else {
            flushTextBatch();
          }
          if (atom.link) {
            const fs = atom.fontSizePt ?? 11;
            const rect: [number, number, number, number] = [x, pdfBaselineY - fs * 0.25, x + w, pdfBaselineY + fs * 0.95];
            if (atom.link.kind === "external" && atom.link.url) page.annots.push({ kind: "uri", rect, uri: atom.link.url });
            else if (atom.link.kind === "internal" && atom.link.anchor) page.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
          }
          x += w;
          continue;
        }
        if (atom.kind === "word" && atom.text && atom.profile && atom.fontSizePt && atom.style) {
          const fs = atom.fontSizePt;
          let yDraw = pdfBaselineY + (atom.style.positionPt ?? 0);
          if (atom.style.vertAlign === "superscript") yDraw += fs * 0.42;
          else if (atom.style.vertAlign === "subscript") yDraw -= fs * 0.25;

          const hasBg = !!(atom.style.highlight || atom.style.shading);
          if (hasBg) {
            flushTextBatch();
            const bg = atom.style.highlight ?? atom.style.shading!;
            targetOps.push(`q ${hexToRgbStr(bg)} rg ${fmt(x)} ${fmt(yDraw - fs * 0.2)} ${fmt(atom.widthPt)} ${fmt(fs * 1.15)} re f Q`);
          }

          const segs = segmentTextByEncoding(atom.text, atom.profile);
          const lSp = atom.style.letterSpacingPt ?? 0;
          const cSc = atom.style.charScalePct ?? 100;
          const effTz = Math.round(atom.profile.tzPct * (cSc / 100) * 10) / 10;

          if (segs.length === 1 && segs[0].kind === "winansi") {
            if (
              !hasBg &&
              batchFont === atom.profile.pdfFont &&
              batchFs === fs &&
              batchTz === effTz &&
              batchTc === lSp &&
              batchColor === atom.style.color &&
              batchY === yDraw
            ) {
              for (let k = 0; k < segs[0].bytes.length; k++) batchBytes.push(segs[0].bytes[k]);
            } else {
              flushTextBatch();
              batchFont = atom.profile.pdfFont;
              batchFs = fs;
              batchTz = effTz;
              batchTc = lSp;
              batchColor = atom.style.color;
              batchX = x;
              batchY = yDraw;
              batchBytes = [...segs[0].bytes];
            }
          } else {
            // Mixed Greek/Math/Dingbats/CJK word -> emit exact multi-font segments!
            flushTextBatch();
            emitEncodedWord(targetOps, page, atom.text, atom.profile, fs, atom.style, x, yDraw);
          }

          if (atom.style.underline || atom.style.strike || atom.style.dstrike) {
            flushTextBatch();
            const uRgb = hexToRgbStr(atom.style.underlineColor ?? atom.style.color);
            const sRgb = hexToRgbStr(atom.style.color);
            if (atom.style.underline) {
              if (atom.style.underline === "double") {
                targetOps.push(`q 0.45 w ${uRgb} RG ${fmt(x)} ${fmt(yDraw - 1.2)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw - 1.2)} l ${fmt(x)} ${fmt(yDraw - 2.6)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw - 2.6)} l S Q`);
              } else {
                const uDash = atom.style.underline === "dashed" ? "[3 2] 0 d " : atom.style.underline === "dotted" ? "[1 1.5] 0 d " : "";
                targetOps.push(`q 0.55 w ${uRgb} RG ${uDash}${fmt(x)} ${fmt(yDraw - 1.5)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw - 1.5)} l S Q`);
              }
            }
            if (atom.style.dstrike) {
              targetOps.push(`q 0.45 w ${sRgb} RG ${fmt(x)} ${fmt(yDraw + fs * 0.25)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw + fs * 0.25)} l ${fmt(x)} ${fmt(yDraw + fs * 0.4)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw + fs * 0.4)} l S Q`);
            } else if (atom.style.strike) {
              targetOps.push(`q 0.55 w ${sRgb} RG ${fmt(x)} ${fmt(yDraw + fs * 0.3)} m ${fmt(x + atom.widthPt)} ${fmt(yDraw + fs * 0.3)} l S Q`);
            }
          }

          if (atom.link) {
            const rect: [number, number, number, number] = [x, yDraw - fs * 0.25, x + atom.widthPt, yDraw + fs * 0.95];
            if (atom.link.kind === "external" && atom.link.url) page.annots.push({ kind: "uri", rect, uri: atom.link.url });
            else if (atom.link.kind === "internal" && atom.link.anchor) page.annots.push({ kind: "goto", rect, targetAnchor: atom.link.anchor });
          }

          x += atom.widthPt;
        }
      }
      flushTextBatch();
    };

    const estimateNextBlockMinH = (blk: DocBlock | undefined, availW: number): number => {
      if (!blk) return 0;
      if (blk.kind === "paragraph") {
        const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, resolveDynamicText);
        const lines = wrapAtoms(inlineAtoms, availW, availW, blk.style.runDefaults.fontSizePt, blk.style.lineHeight, blk.style.lineRule, blk.style.lineValPt);
        return Math.min(80, blk.style.spaceBeforePt + (lines[0]?.heightPt ?? 14) + (lines[1]?.heightPt ?? 0));
      }
      // Table: at least header + first data row (~36pt)
      return 42;
    };

    const hasSameBoxStyle = (a: ParagraphBlock | undefined, b: ParagraphBlock | undefined): boolean => {
      if (!a || !b) return false;
      if (!a.style.shading && !a.style.borders.left && !a.style.borders.right) return false;
      return (
        a.style.shading === b.style.shading &&
        (a.style.borders.left?.color ?? "") === (b.style.borders.left?.color ?? "") &&
        (a.style.borders.left?.widthPt ?? 0) === (b.style.borders.left?.widthPt ?? 0) &&
        Math.abs(a.style.indentLeftPt - b.style.indentLeftPt) < 1
      );
    };

    const layoutParagraphInBox = (
      p: ParagraphBlock,
      sec: DocSection,
      boxLeft: number,
      boxWidth: number,
      allowPageBreak: boolean,
      boxCursorY?: number,
      targetOpsOverride?: string[],
      nextBlock?: DocBlock,
      prevPara?: ParagraphBlock,
    ): number => {
      const st = p.style;
      let localY = boxCursorY ?? cursorY;

      if (allowPageBreak && st.pageBreakBefore && localY > sec.marginTopPt + 2) {
        advanceColumnOrPage();
        localY = cursorY;
        boxLeft = curColBounds[curColIdx].left;
        boxWidth = curColBounds[curColIdx].width;
      }

      // Word exact paragraph margin collapsing + contextualSpacing!
      const mergedWithPrev = allowPageBreak && hasSameBoxStyle(prevPara, p);
      const mergedWithNext = allowPageBreak && nextBlock?.kind === "paragraph" && hasSameBoxStyle(p, nextBlock);
      if (allowPageBreak) {
        if (localY > sec.marginTopPt + 1) {
          if (st.contextualSpacing && prevParaStyleId && st.styleId && prevParaStyleId === st.styleId) {
            // Contextual spacing collapses space between identical styles
          } else if (!mergedWithPrev) {
            localY += Math.max(prevParaSpaceAfter, st.spaceBeforePt);
          }
        }
      } else {
        localY += st.spaceBeforePt;
      }

      const hasLeftBdr = !!(st.borders.left && st.borders.left.style !== "none" && st.borders.left.widthPt > 0);
      const hasRightBdr = !!(st.borders.right && st.borders.right.style !== "none" && st.borders.right.widthPt > 0);
      const leftPadExtra = hasLeftBdr ? 8 : st.shading ? 4 : 0;
      const rightPadExtra = hasRightBdr ? 6 : st.shading ? 4 : 0;

      const { inlineAtoms, floatAtoms } = tokenizeParagraphAtoms(p, imageMap, resolveDynamicText, allowPageBreak, boxWidth);

      // If a paragraph is a single block-level anchored figure with center/right posHAlign, honor its alignment!
      let effParaAlign = st.align;
      if (
        inlineAtoms.length === 1 &&
        (inlineAtoms[0].kind === "image" || inlineAtoms[0].kind === "placeholder") &&
        inlineAtoms[0].anchor?.posHAlign
      ) {
        effParaAlign = inlineAtoms[0].anchor.posHAlign;
      }

      // Place any genuine side-wrapping / behindDoc floating <wp:anchor> drawings anchored to this paragraph!
      if (allowPageBreak && floatAtoms.length > 0) {
        for (const fa of floatAtoms) {
          placeFloatingAtom(fa, sec, boxLeft, boxWidth, localY);
        }
      }

      // Inside narrow table cells (!allowPageBreak), clamp paragraph indents so text NEVER overflows the right wall of the cell!
      const effIndentL = allowPageBreak ? st.indentLeftPt : Math.min(st.indentLeftPt, Math.max(0, boxWidth * 0.4));
      const effIndentR = allowPageBreak ? st.indentRightPt : Math.min(st.indentRightPt, Math.max(0, boxWidth * 0.2));
      const minWFloor = allowPageBreak ? 36 : 8;
      const areaWidth = Math.max(minWFloor, boxWidth - effIndentL - effIndentR - leftPadExtra - rightPadExtra);
      const effFirstLinePt = allowPageBreak ? st.firstLinePt : Math.max(-effIndentL, Math.min(st.firstLinePt, areaWidth * 0.35));
      const firstLineMaxW = p.listMarker ? areaWidth : Math.max(minWFloor, areaWidth - effFirstLinePt);
      const hasExclusions = allowPageBreak && curPage.exclusions.length > 0;
      const lineBoxForY = hasExclusions
        ? (relY: number, isFirst: boolean): { leftOffsetPt: number; availW: number } => {
            const lineY = localY + relY;
            let effLeft = boxLeft;
            let effW = boxWidth;
            for (const ex of curPage.exclusions) {
              if (lineY + 10 > ex.topY && lineY + 2 < ex.bottomY) {
                const colRight = effLeft + effW;
                if (ex.leftX <= effLeft + effW * 0.45 && ex.rightX > effLeft) {
                  const shift = ex.rightX - effLeft;
                  if (effW - shift >= 72) {
                    effLeft = ex.rightX;
                    effW -= shift;
                  }
                } else if (ex.rightX >= colRight - effW * 0.45 && ex.leftX < colRight) {
                  const cut = colRight - ex.leftX;
                  if (effW - cut >= 72) {
                    effW -= cut;
                  }
                }
              }
            }
            const leftOff = effLeft - boxLeft;
            const aw = Math.max(36, effW - effIndentL - effIndentR - leftPadExtra - rightPadExtra);
            return {
              leftOffsetPt: leftOff,
              availW: isFirst && !p.listMarker ? Math.max(36, aw - effFirstLinePt) : aw,
            };
          }
        : undefined;
      const maxPrintableH = Math.max(96, sec.heightPt - curPage.marginTopPt - curPage.marginBottomPt - 20);
      const lines = wrapAtoms(
        inlineAtoms,
        firstLineMaxW,
        areaWidth,
        st.runDefaults.fontSizePt,
        st.lineHeight,
        st.lineRule,
        st.lineValPt,
        st.tabStops,
        model.defaultTabStopPt,
        effIndentL,
        lineBoxForY,
        maxPrintableH,
      );

      const totalParaH = lines.reduce((sum, l) => sum + l.heightPt, 0);
      const availColH = pageEffectiveBottomY(curPage) - sec.marginTopPt;

      // Word pagination physics: keepLines, keepNext (no orphaned headings!), widow/orphan control!
      if (allowPageBreak && localY > sec.marginTopPt + 2) {
        const limitY = pageEffectiveBottomY(curPage);
        if (st.keepLines && totalParaH <= availColH && localY + totalParaH > limitY) {
          advanceColumnOrPage();
          localY = cursorY;
          boxLeft = curColBounds[curColIdx].left;
          boxWidth = curColBounds[curColIdx].width;
        } else if (st.keepNext) {
          const nextMinH = estimateNextBlockMinH(nextBlock, areaWidth);
          if (totalParaH + nextMinH <= availColH && localY + totalParaH + nextMinH > limitY) {
            advanceColumnOrPage();
            localY = cursorY;
            boxLeft = curColBounds[curColIdx].left;
            boxWidth = curColBounds[curColIdx].width;
          }
        } else if (st.widowControl && lines.length >= 2 && localY + lines[0].heightPt + lines[1].heightPt > limitY) {
          // Prevent single orphan line at bottom of page/column
          advanceColumnOrPage();
          localY = cursorY;
          boxLeft = curColBounds[curColIdx].left;
          boxWidth = curColBounds[curColIdx].width;
        }
      }

      const finalAreaLeft = boxLeft + effIndentL + leftPadExtra;
      const bdrLeftX = boxLeft + effIndentL;
      const bdrRightX = boxLeft + boxWidth - effIndentR;
      const topPadBg = st.shading && !mergedWithPrev ? 3 : 0;
      const botPadBg = st.shading && !mergedWithNext ? 3 : 0;
      const opsTarget = targetOpsOverride ?? curPage.ops;

      const limitYNow = pageEffectiveBottomY(curPage);
      const singlePageContiguous = !allowPageBreak || localY + totalParaH + topPadBg + botPadBg <= limitYNow;

      if (st.shading && singlePageContiguous) {
        const [sr, sg, sb] = hexToRgb01(st.shading);
        const bgPdfY = curPage.heightPt - (localY + totalParaH + topPadBg + botPadBg);
        opsTarget.push(`q ${fmt(sr)} ${fmt(sg)} ${fmt(sb)} rg ${fmt(bdrLeftX)} ${fmt(bgPdfY)} ${fmt(bdrRightX - bdrLeftX)} ${fmt(totalParaH + topPadBg + botPadBg)} re f Q`);
      }

      if (st.borders.top && !mergedWithPrev) {
        const py = curPage.heightPt - localY + 1;
        drawBorderLine(opsTarget, bdrLeftX, py, bdrRightX, py, st.borders.top);
      }

      localY += topPadBg;
      const paraStartPage = curPage;
      const paraStartY = localY - topPadBg;

      let anchorRecorded = false;
      const tryRecordParaAnchor = (yPos: number) => {
        if (!anchorRecorded && p.anchorId && allowPageBreak) {
          recordAnchor(p.anchorId, finalAreaLeft, yPos);
          anchorRecorded = true;
        }
      };

      for (let li = 0; li < lines.length; li++) {
        const line = lines[li];
        if (line.atoms.length === 1 && line.atoms[0].kind === "break" && (line.atoms[0].breakType === "page" || line.atoms[0].breakType === "column")) {
          if (allowPageBreak) {
            if (line.atoms[0].breakType === "page") startPageForSection(sec, curPage.sectionPageIndex + 1);
            else advanceColumnOrPage();
            localY = cursorY;
          }
          continue;
        }

        if (allowPageBreak) {
          const dynLimitY = pageEffectiveBottomY(curPage);
          // Widow control: if this is the 2nd-to-last line and the last line won't fit either, push both!
          const widowPush =
            st.widowControl &&
            lines.length >= 4 &&
            li === lines.length - 2 &&
            localY + line.heightPt + lines[li + 1].heightPt > dynLimitY;
          if ((localY + line.heightPt > dynLimitY || widowPush) && localY > sec.marginTopPt + 2) {
            advanceColumnOrPage();
            localY = cursorY;
          }
        }

        const lineTargetOps = targetOpsOverride ?? curPage.ops;
        const onOrigPage = curPage === paraStartPage;
        const lineLeftOff = onOrigPage ? (line.leftOffsetPt ?? 0) : 0;
        const lineEffAreaW = onOrigPage && line.availWidthPt ? line.availWidthPt : areaWidth;
        const curLineAreaLeft = (allowPageBreak ? curColBounds[curColIdx].left + st.indentLeftPt + leftPadExtra : finalAreaLeft) + lineLeftOff;
        const curLineBdrLeft = allowPageBreak ? curColBounds[curColIdx].left + st.indentLeftPt : bdrLeftX;
        const curLineBdrRight = allowPageBreak ? curColBounds[curColIdx].left + curColBounds[curColIdx].width - st.indentRightPt : bdrRightX;

        if (st.shading && !singlePageContiguous) {
          const [sr, sg, sb] = hexToRgb01(st.shading);
          const bgPdfY = curPage.heightPt - (localY + line.heightPt);
          lineTargetOps.push(`q ${fmt(sr)} ${fmt(sg)} ${fmt(sb)} rg ${fmt(curLineBdrLeft)} ${fmt(bgPdfY)} ${fmt(curLineBdrRight - curLineBdrLeft)} ${fmt(line.heightPt)} re f Q`);
        }

        tryRecordParaAnchor(localY);
        const usingLineAvail = onOrigPage && line.availWidthPt !== undefined;
        emitWrappedLine(
          curPage,
          lineTargetOps,
          line,
          curLineAreaLeft,
          lineEffAreaW,
          localY,
          effParaAlign,
          effFirstLinePt,
          p.listMarker,
          st,
          allowPageBreak,
          p.listMarkerStyle,
          allowPageBreak ? undefined : boxLeft,
          usingLineAvail,
        );
        if (!singlePageContiguous && (hasLeftBdr || hasRightBdr)) {
          const lyTop = curPage.heightPt - localY;
          const lyBot = lyTop - line.heightPt;
          if (hasLeftBdr) drawBorderLine(lineTargetOps, curLineBdrLeft, lyTop, curLineBdrLeft, lyBot, st.borders.left);
          if (hasRightBdr) drawBorderLine(lineTargetOps, curLineBdrRight, lyTop, curLineBdrRight, lyBot, st.borders.right);
        }
        localY += line.heightPt;
      }

      localY += botPadBg;

      if (singlePageContiguous && curPage === paraStartPage && (hasLeftBdr || hasRightBdr)) {
        const pyTop = curPage.heightPt - paraStartY;
        const pyBot = curPage.heightPt - localY;
        if (hasLeftBdr) drawBorderLine(opsTarget, bdrLeftX, pyTop, bdrLeftX, pyBot, st.borders.left);
        if (hasRightBdr) drawBorderLine(opsTarget, bdrRightX, pyTop, bdrRightX, pyBot, st.borders.right);
      }

      if (st.borders.bottom && !mergedWithNext) {
        const py = curPage.heightPt - localY - 1;
        drawBorderLine(opsTarget, bdrLeftX, py, bdrRightX, py, st.borders.bottom);
      }

      if (allowPageBreak) {
        cursorY = localY;
        prevParaSpaceAfter = mergedWithNext ? 0 : st.spaceAfterPt;
        prevParaStyleId = st.styleId;
      } else {
        localY += st.spaceAfterPt;
      }
      return localY;
    };

    const resolveTableColWidths = (tbl: TableBlock, availW: number): number[] => {
      const colWidths = tbl.colWidthsPt.length > 0 ? [...tbl.colWidthsPt] : [availW];
      const sumW = colWidths.reduce((a, b) => a + b, 0) || availW;
      let targetW = sumW;
      if (tbl.tableWidthPct && tbl.tableWidthPct > 0) {
        targetW = Math.min(availW, availW * (tbl.tableWidthPct / 100));
      } else if (tbl.tableWidthPt && tbl.tableWidthPt > 0) {
        targetW = Math.min(availW, tbl.tableWidthPt);
      } else if (sumW > availW) {
        targetW = availW;
      }
      if (Math.abs(targetW - sumW) > 1 && sumW > 0) {
        const sc = targetW / sumW;
        for (let i = 0; i < colWidths.length; i++) colWidths[i] *= sc;
      }
      // Word AutoFit minimum-column-width guard: prevent ultra-narrow tblGrid columns (<34pt) from shredding words vertically!
      if (colWidths.length >= 2 && colWidths.length <= 10) {
        const minColW = Math.min(36, (targetW / colWidths.length) * 0.65);
        let deficit = 0;
        let slackSum = 0;
        for (let i = 0; i < colWidths.length; i++) {
          if (colWidths[i] < minColW) deficit += minColW - colWidths[i];
          else slackSum += colWidths[i] - minColW;
        }
        if (deficit > 1 && slackSum > deficit) {
          for (let i = 0; i < colWidths.length; i++) {
            if (colWidths[i] < minColW) {
              colWidths[i] = minColW;
            } else {
              colWidths[i] -= deficit * ((colWidths[i] - minColW) / slackSum);
            }
          }
        }
      }
      return colWidths;
    };

    const measureCellHeight = (blocks: DocBlock[], cellInnerW: number): number => {
      let h = 0;
      const maxCellImgH = Math.max(96, (curPage?.heightPt ?? 792) - (curPage?.marginTopPt ?? 72) - (curPage?.marginBottomPt ?? 72) - 20);
      for (let bi = 0; bi < blocks.length; bi++) {
        const blk = blocks[bi];
        if (blk.kind === "paragraph") {
          const st = blk.style;
          const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, resolveDynamicText, false, cellInnerW);
          const hasLeftBdr = !!(st.borders.left && st.borders.left.style !== "none" && st.borders.left.widthPt > 0);
          const hasRightBdr = !!(st.borders.right && st.borders.right.style !== "none" && st.borders.right.widthPt > 0);
          const leftPadExtra = hasLeftBdr ? 8 : st.shading ? 4 : 0;
          const rightPadExtra = hasRightBdr ? 6 : st.shading ? 4 : 0;
          const effIndentL = Math.min(st.indentLeftPt, Math.max(0, cellInnerW * 0.4));
          const effIndentR = Math.min(st.indentRightPt, Math.max(0, cellInnerW * 0.2));
          const aw = Math.max(8, cellInnerW - effIndentL - effIndentR - leftPadExtra - rightPadExtra);
          const effFirstLinePt = Math.max(-effIndentL, Math.min(st.firstLinePt, aw * 0.35));
          const firstW = blk.listMarker ? aw : Math.max(8, aw - effFirstLinePt);
          const lines = wrapAtoms(
            inlineAtoms,
            firstW,
            aw,
            st.runDefaults.fontSizePt,
            st.lineHeight,
            st.lineRule,
            st.lineValPt,
            st.tabStops,
            model.defaultTabStopPt,
            effIndentL,
            undefined,
            maxCellImgH,
          );
          const topPadBg = st.shading ? 3 : 0;
          const botPadBg = st.shading ? 3 : 0;
          const spBefore = bi === 0 ? 0 : st.spaceBeforePt;
          const spAfter = bi === blocks.length - 1 ? 0 : st.spaceAfterPt;
          h += spBefore + topPadBg + lines.reduce((s, l) => s + l.heightPt, 0) + botPadBg + spAfter;
        } else {
          h += measureTableHeight(blk, cellInnerW);
        }
      }
      return Math.max(12, h);
    };

    const measureTableHeight = (tbl: TableBlock, availW: number): number => {
      const colWidths = resolveTableColWidths(tbl, availW);
      let h = 8;
      for (const row of tbl.rows) {
        let maxH = row.heightRule === "exact" && row.heightPt ? row.heightPt : Math.max(14, row.heightPt ?? 14);
        if (row.heightRule !== "exact") {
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
        }
        h += maxH;
      }
      return h;
    };

    const layoutTable = (
      tbl: TableBlock,
      sec: DocSection,
      areaLeft: number,
      areaWidth: number,
      allowPageBreak = true,
      boxStartY?: number,
      targetOpsOverride?: string[],
    ): number => {
      const effAreaLeft = areaLeft + (tbl.indentLeftPt ?? 0);
      const effAreaW = Math.max(48, areaWidth - (tbl.indentLeftPt ?? 0));
      const colWidths = resolveTableColWidths(tbl, effAreaW);
      const totalW = colWidths.reduce((a, b) => a + b, 0);

      let tableLeft = effAreaLeft;
      if (tbl.align === "center") tableLeft = effAreaLeft + Math.max(0, (effAreaW - totalW) / 2);
      else if (tbl.align === "right") tableLeft = effAreaLeft + Math.max(0, effAreaW - totalW);

      const colXs: number[] = [tableLeft];
      for (let i = 0; i < colWidths.length; i++) colXs.push(colXs[i] + colWidths[i]);

      const tb = tbl.borders;
      // CRITICAL WORD FIDELITY FIX: NEVER inject fake gray borders onto borderless Word layout tables!
      const defaultBorder: BorderSpec | undefined =
        tbl.isBorderless || tbl.hasExplicitBorders ? undefined : undefined;

      const rowHeights: number[] = tbl.rows.map((row) => {
        let maxH = Math.max(14, row.heightPt ?? 16);
        let cIdx = 0;
        for (const cell of row.cells) {
          let cw = 0;
          for (let k = 0; k < cell.colSpan; k++) cw += colWidths[cIdx + k] ?? 60;
          if (!cell.skipped && cell.rowSpan === 1) {
            const effPadL = Math.min(cell.padLeftPt, cw * 0.25);
            const effPadR = Math.min(cell.padRightPt, cw * 0.25);
            const innerW = Math.max(8, cw - effPadL - effPadR);
            const ch = measureCellHeight(cell.blocks, innerW) + cell.padTopPt + cell.padBottomPt;
            if (ch > maxH) maxH = ch;
          }
          cIdx += cell.colSpan;
        }
        // Only honor exact row height if it's at least as tall as content (prevents text from ever getting clipped!)
        return maxH;
      });

      // Second pass for vertically merged cells (rowSpan > 1): ensure spanned rows are tall enough so text NEVER spills out!
      for (let rIdx2 = 0; rIdx2 < tbl.rows.length; rIdx2++) {
        let cIdx2 = 0;
        for (const cell of tbl.rows[rIdx2].cells) {
          let cw = 0;
          for (let k = 0; k < cell.colSpan; k++) cw += colWidths[cIdx2 + k] ?? 60;
          if (!cell.skipped && cell.rowSpan > 1) {
            const effPadL = Math.min(cell.padLeftPt, cw * 0.25);
            const effPadR = Math.min(cell.padRightPt, cw * 0.25);
            const innerW = Math.max(8, cw - effPadL - effPadR);
            const neededH = measureCellHeight(cell.blocks, innerW) + cell.padTopPt + cell.padBottomPt;
            const endRow = Math.min(tbl.rows.length - 1, rIdx2 + cell.rowSpan - 1);
            let spanSum = 0;
            for (let s = rIdx2; s <= endRow; s++) spanSum += rowHeights[s];
            if (neededH > spanSum) {
              rowHeights[endRow] += neededH - spanSum;
            }
          }
          cIdx2 += cell.colSpan;
        }
      }

      const headerRows = tbl.rows.map((r, i) => ({ r, i })).filter((x) => x.r.isHeader);
      const headerTotalH = headerRows.reduce((s, h) => s + rowHeights[h.i], 0);
      let localY = allowPageBreak ? cursorY + (prevParaSpaceAfter > 0 ? prevParaSpaceAfter : 4) : (boxStartY ?? cursorY);
      // Clear any active floating image exclusions on curPage so tables NEVER draw on top of floating figures!
      if (allowPageBreak && curPage.exclusions.length > 0) {
        for (const ex of curPage.exclusions) {
          if (localY + 12 > ex.topY && localY < ex.bottomY) {
            localY = Math.max(localY, ex.bottomY + 4);
          }
        }
      }
      if (allowPageBreak) {
        prevParaSpaceAfter = 0;
        prevParaStyleId = undefined;
      }

      const renderRowSlice = (rIdx: number, pageEndRowIdx: number) => {
        const opsTarget = targetOpsOverride ?? curPage.ops;
        const row = tbl.rows[rIdx];
        const rh = rowHeights[rIdx];
        const rowTopY = localY;
        const isFirstRow = rIdx === 0;
        const isLastRow = rIdx === tbl.rows.length - 1;

        // Two-pass row paint: Pass 1 draws ALL cell backgrounds & borders; Pass 2 draws ALL cell text/content
        // so an adjacent cell's opaque bgColor NEVER hides text behind a neighboring cell!
        interface PendingCellDraw {
          cell: TableBlock["rows"][number]["cells"][number];
          x1: number;
          cw: number;
          spanH: number;
        }
        const pendingDraws: PendingCellDraw[] = [];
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
            let spanH = rh;
            const maxSpanRow = Math.min(tbl.rows.length - 1, Math.min(rIdx + cell.rowSpan - 1, pageEndRowIdx));
            for (let s = rIdx + 1; s <= maxSpanRow; s++) spanH += rowHeights[s];
            const pdfTop = curPage.heightPt - rowTopY;
            const pdfBot = pdfTop - spanH;

            if (tbl.isTextBox && tbl.roundedPt && tbl.roundedPt > 0) {
              const rPath = drawRoundedRectPath(x1, pdfBot, cw, spanH, tbl.roundedPt);
              if (cell.bgColor) opsTarget.push(`q ${hexToRgbStr(cell.bgColor)} rg ${rPath} f Q`);
              if (topB && topB.style !== "none" && topB.widthPt > 0) {
                opsTarget.push(`q ${fmt(topB.widthPt)} w ${hexToRgbStr(topB.color)} RG ${rPath} S Q`);
              }
            } else {
              if (cell.bgColor) {
                opsTarget.push(`q ${hexToRgbStr(cell.bgColor)} rg ${fmt(x1)} ${fmt(pdfBot)} ${fmt(cw)} ${fmt(spanH)} re f Q`);
              }
              drawCellBordersBatched(opsTarget, x1, pdfTop, x2, pdfBot, topB, botB, leftB, rightB);
            }
            pendingDraws.push({ cell, x1, cw, spanH });
          } else {
            const pdfTop = curPage.heightPt - rowTopY;
            const pdfBot = pdfTop - rh;
            drawBorderLine(opsTarget, x1, pdfTop, x1, pdfBot, leftB);
            drawBorderLine(opsTarget, x2, pdfTop, x2, pdfBot, rightB);
            if (rIdx === pageEndRowIdx || isLastRow) {
              drawBorderLine(opsTarget, x1, pdfBot, x2, pdfBot, botB);
            }
          }
          cIdx += cell.colSpan;
        }

        // Pass 2: draw ALL cell contents cleanly above backgrounds (no aggressive clip that hides text!)
        for (const { cell, x1, cw, spanH } of pendingDraws) {
          const effPadL = Math.min(cell.padLeftPt, cw * 0.25);
          const effPadR = Math.min(cell.padRightPt, cw * 0.25);
          const innerW = Math.max(8, cw - effPadL - effPadR);
          let cellY = rowTopY + cell.padTopPt;
          if (cell.vAlign === "center" || cell.vAlign === "bottom") {
            const contentH = measureCellHeight(cell.blocks, innerW);
            const extraV = Math.max(0, spanH - cell.padTopPt - cell.padBottomPt - contentH);
            if (cell.vAlign === "center") cellY += extraV * 0.5;
            else cellY += extraV;
          }
          for (let bi = 0; bi < cell.blocks.length; bi++) {
            const blk = cell.blocks[bi];
            if (blk.kind === "paragraph") {
              const adjPara: ParagraphBlock =
                bi === 0 || bi === cell.blocks.length - 1
                  ? {
                      ...blk,
                      style: {
                        ...blk.style,
                        spaceBeforePt: bi === 0 ? 0 : blk.style.spaceBeforePt,
                        spaceAfterPt: bi === cell.blocks.length - 1 ? 0 : blk.style.spaceAfterPt,
                      },
                    }
                  : blk;
              cellY = layoutParagraphInBox(adjPara, sec, x1 + effPadL, innerW, false, cellY, opsTarget);
            } else {
              cellY = layoutTable(blk, sec, x1 + effPadL, innerW, false, cellY, opsTarget);
            }
          }
        }
        localY = rowTopY + rh;
        if (allowPageBreak) cursorY = localY;
      };

      // Multi-page splitter for a giant row taller than a single page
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
                const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, resolveDynamicText, false, innerW);
                const effIndentL = Math.min(st.indentLeftPt, Math.max(0, innerW * 0.4));
                const effIndentR = Math.min(st.indentRightPt, Math.max(0, innerW * 0.2));
                const aw = Math.max(8, innerW - effIndentL - effIndentR);
                const wrapped = wrapAtoms(inlineAtoms, aw, aw, st.runDefaults.fontSizePt, st.lineHeight, st.lineRule, st.lineValPt, st.tabStops, model.defaultTabStopPt, effIndentL);
                for (const wl of wrapped) entriesList.push({ line: wl, para: blk, indentLeft: effIndentL, areaW: aw });
              }
            }
          }
          cellEntries.push({ x1, cw, cell, isFirstCol: cIdx === 0, isLastCol: cIdx + cell.colSpan >= colWidths.length, lines: entriesList, cursor: 0 });
          cIdx += cell.colSpan;
        }

        let firstSlice = true;
        while (cellEntries.some((ce) => ce.cursor < ce.lines.length) || firstSlice) {
          if (!firstSlice) {
            startPageForSection(sec, curPage.sectionPageIndex + 1);
            localY = cursorY;
            for (const hr of headerRows) if (hr.i < rIdx) renderRowSlice(hr.i, hr.i);
          }
          const sliceTopY = localY;
          const availH = Math.max(36, pageEffectiveBottomY(curPage) - sliceTopY);
          let sliceMaxH = 18;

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
              curPage.ops.push(`q ${hexToRgbStr(ce.cell.bgColor)} rg ${fmt(ce.x1)} ${fmt(pdfBot)} ${fmt(ce.cw)} ${fmt(sliceMaxH)} re f Q`);
            }
            drawCellBordersBatched(curPage.ops, ce.x1, pdfTop, ce.x1 + ce.cw, pdfBot, topB, botB, leftB, rightB);

            let cy = sliceTopY + ce.cell.padTopPt;
            const take = counts[idx];
            for (let k = 0; k < take; k++) {
              const item = ce.lines[ce.cursor + k];
              emitWrappedLine(curPage, curPage.ops, item.line, ce.x1 + ce.cell.padLeftPt + item.indentLeft, item.areaW, cy, item.para.style.align, 0, undefined, item.para.style, true, undefined, ce.x1 + ce.cell.padLeftPt);
              cy += item.line.heightPt;
            }
            ce.cursor += take;
          });

          localY = sliceTopY + sliceMaxH;
          cursorY = localY;
          firstSlice = false;
        }
      };

      let rIdx = 0;
      while (rIdx < tbl.rows.length) {
        const rh = rowHeights[rIdx];
        const limitY = pageEffectiveBottomY(curPage);
        const maxSinglePageH = Math.max(80, limitY - sec.marginTopPt);
        if (allowPageBreak && rh > maxSinglePageH - headerTotalH && !tbl.rows[rIdx].isHeader && !tbl.rows[rIdx].cantSplit) {
          if (localY + 60 > limitY && localY > sec.marginTopPt + 2) {
            startPageForSection(sec, curPage.sectionPageIndex + 1);
            localY = cursorY;
            for (const hr of headerRows) if (hr.i < rIdx) renderRowSlice(hr.i, hr.i);
          }
          renderGiantRowSplit(rIdx);
          rIdx++;
          continue;
        }

        if (allowPageBreak && localY + rh > limitY && localY > sec.marginTopPt + 2) {
          advanceColumnOrPage();
          localY = cursorY;
          for (const hr of headerRows) if (hr.i < rIdx) renderRowSlice(hr.i, hr.i);
        }

        let pageEndRow = rIdx;
        if (allowPageBreak) {
          const curLim = pageEffectiveBottomY(curPage);
          let simY = localY + rh;
          while (pageEndRow + 1 < tbl.rows.length && simY + rowHeights[pageEndRow + 1] <= curLim) {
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
        startPageForSection(sec, 0);
      } else {
        curSec = sec;
        curColBounds = computeColBounds(sec);
        curColIdx = 0;
      }

      for (let bi = 0; bi < sec.blocks.length; bi++) {
        const blk = sec.blocks[bi];
        const prevBlk = bi > 0 ? sec.blocks[bi - 1] : undefined;
        const nextBlk = bi + 1 < sec.blocks.length ? sec.blocks[bi + 1] : undefined;
        const col = curColBounds[curColIdx] ?? { left: sec.marginLeftPt, width: Math.max(100, sec.widthPt - sec.marginLeftPt - sec.marginRightPt) };
        if (blk.kind === "paragraph") {
          layoutParagraphInBox(blk, sec, col.left, col.width, true, undefined, undefined, nextBlk, prevBlk?.kind === "paragraph" ? prevBlk : undefined);
        } else {
          layoutTable(blk, sec, col.left, col.width, true);
        }
      }
    }

    // Layout Endnotes at end of document (Footnotes are co-located at bottom of their exact referencing page!)
    // Also append any unreferenced footnotes at the end so zero footnote text is ever lost.
    const placedFootnoteIds = new Set<string>();
    for (const pg of pages) for (const fn of pg.pageFootnotes) placedFootnoteIds.add(fn.id);
    const trailingNotes: NoteModel[] = [
      ...model.footnotes.filter((fn) => !placedFootnoteIds.has(fn.id)),
      ...model.endnotes,
    ];
    if (trailingNotes.length > 0 && model.sections.length > 0) {
      const lastSec = model.sections[model.sections.length - 1];
      const areaLeft = lastSec.marginLeftPt;
      const areaWidth = Math.max(100, lastSec.widthPt - lastSec.marginLeftPt - lastSec.marginRightPt);
      if (cursorY + 48 > pageEffectiveBottomY(curPage)) {
        startPageForSection(lastSec, curPage.sectionPageIndex + 1);
      }
      cursorY += 10;
      const ruleY = curPage.heightPt - cursorY;
      curPage.ops.push(`q 0.6 w 0.6 0.65 0.72 RG ${fmt(areaLeft)} ${fmt(ruleY)} m ${fmt(areaLeft + areaWidth * 0.35)} ${fmt(ruleY)} l S Q`);
      cursorY += 8;

      for (const note of trailingNotes) {
        const prefix = note.noteType === "footnote" ? "fn" : "en";
        if (cursorY + 18 > pageEffectiveBottomY(curPage)) {
          startPageForSection(lastSec, curPage.sectionPageIndex + 1);
        }
        recordAnchor(`${prefix}-${note.id}`, areaLeft, cursorY);
        for (let bi = 0; bi < note.blocks.length; bi++) {
          const nb = note.blocks[bi];
          if (nb.kind === "paragraph") {
            const labelInline =
              bi === 0
                ? [{
                    kind: "text" as const,
                    text: `${note.label}. `,
                    style: { ...nb.style.runDefaults, fontSizePt: Math.min(9.5, nb.style.runDefaults.fontSizePt), bold: true, color: "#1D4ED8" },
                    link: { kind: "internal" as const, anchor: `${prefix}ref-${note.id}` },
                  }]
                : [];
            const styledP: ParagraphBlock = {
              ...nb,
              style: { ...nb.style, spaceBeforePt: 0, spaceAfterPt: 3, indentLeftPt: 14, firstLinePt: -14, runDefaults: { ...nb.style.runDefaults, fontSizePt: Math.min(9.5, nb.style.runDefaults.fontSizePt) } },
              inlines: [...labelInline, ...nb.inlines],
            };
            layoutParagraphInBox(styledP, lastSec, areaLeft, areaWidth, true);
          }
        }
      }
    }

    // 3. Finalize EVERY page: co-located page-bottom footnotes, column dividers, page borders, AND full headers/footers (including tables!)
    const totalPagesNow = Math.max(pages.length, knownTotalPages);
    pages.forEach((pg, idx) => {
      curPage = pg;
      curSec = pg.sec;
      const pNum = pg.sec.pgNumStart !== undefined ? pg.sec.pgNumStart + pg.sectionPageIndex : idx + 1;
      const areaLeft = pg.marginLeftPt;
      const areaWidth = Math.max(100, pg.widthPt - pg.marginLeftPt - pg.marginRightPt);

      // Column vertical divider rule (<w:cols w:sep="1"/>)
      if (pg.sec.columns.count > 1 && pg.sec.columns.sep) {
        const bounds = computeColBounds(pg.sec);
        const topPdfY = pg.heightPt - pg.marginTopPt;
        const botPdfY = pg.marginBottomPt + pg.footnoteReservedH;
        for (let c = 0; c < bounds.length - 1; c++) {
          const midX = (bounds[c].left + bounds[c].width + bounds[c + 1].left) / 2;
          pg.fgOps.push(`q 0.5 w 0.72 0.76 0.82 RG ${fmt(midX)} ${fmt(topPdfY)} m ${fmt(midX)} ${fmt(botPdfY)} l S Q`);
        }
      }

      // Page borders (<w:pgBorders>) — frame cleanly outside headers & footers with breathing room!
      if (pg.sec.pageBorders) {
        const pb = pg.sec.pageBorders;
        const topInset = pb.offsetFrom === "page" ? Math.min(20, pb.spacePt) : Math.max(12, Math.min(pg.marginTopPt - 24, pg.headerDistPt - 8));
        const botInset = pb.offsetFrom === "page" ? Math.min(20, pb.spacePt) : Math.max(12, Math.min(pg.marginBottomPt - 24, pg.footerDistPt - 8));
        const sideInsetL = pb.offsetFrom === "page" ? Math.min(20, pb.spacePt) : Math.max(12, pg.marginLeftPt - Math.min(24, pb.spacePt));
        const sideInsetR = pb.offsetFrom === "page" ? Math.min(20, pb.spacePt) : Math.max(12, pg.marginRightPt - Math.min(24, pb.spacePt));
        const bx1 = sideInsetL;
        const bx2 = pg.widthPt - sideInsetR;
        const byTop = pg.heightPt - topInset;
        const byBot = botInset;
        drawCellBordersBatched(pg.fgOps, bx1, byTop, bx2, byBot, pb.top, pb.bottom, pb.left, pb.right);
      }

      // Render co-located page-bottom footnotes right above the bottom margin on THIS page!
      if (pg.pageFootnotes.length > 0) {
        let fnY = Math.max(pg.marginTopPt + 40, pg.heightPt - pg.marginBottomPt - pg.footnoteReservedH + 4);
        const rulePdfY = pg.heightPt - fnY;
        pg.fgOps.push(`q 0.6 w 0.55 0.6 0.68 RG ${fmt(areaLeft)} ${fmt(rulePdfY)} m ${fmt(areaLeft + areaWidth * 0.35)} ${fmt(rulePdfY)} l S Q`);
        fnY += 6;
        for (const fn of pg.pageFootnotes) {
          if (!anchors.has(`fn-${fn.id}`)) {
            anchors.set(`fn-${fn.id}`, { pageIndex: idx, x: areaLeft, y: Math.min(pg.heightPt - 10, pg.heightPt - fnY + 12) });
            bookmarkPages.set(`fn-${fn.id}`, idx + 1);
          }
          for (let bi = 0; bi < fn.blocks.length; bi++) {
            const nb = fn.blocks[bi];
            if (nb.kind !== "paragraph") continue;
            const fnSize = Math.min(9, nb.style.runDefaults.fontSizePt);
            const labelInl =
              bi === 0
                ? [{
                    kind: "text" as const,
                    text: `${fn.label}. `,
                    style: { ...nb.style.runDefaults, fontSizePt: fnSize, bold: true, color: "#1D4ED8" },
                    link: { kind: "internal" as const, anchor: `fnref-${fn.id}` },
                  }]
                : [];
            const fnInlines = nb.inlines.map((i) =>
              i.kind === "text" ? { ...i, style: { ...i.style, fontSizePt: Math.min(fnSize, i.style.fontSizePt) } } : i,
            );
            const synth: ParagraphBlock = {
              ...nb,
              style: { ...nb.style, spaceBeforePt: 0, spaceAfterPt: 2, lineHeight: 1.15, lineRule: "auto", indentLeftPt: 14, firstLinePt: -14, runDefaults: { ...nb.style.runDefaults, fontSizePt: fnSize } },
              inlines: [...labelInl, ...fnInlines],
            };
            fnY = layoutParagraphInBox(synth, pg.sec, areaLeft, areaWidth, false, fnY, pg.fgOps);
          }
        }
      }

      // Select exact Header & Footer variant: titlePg (first page), evenAndOddHeaders (even pages), or default!
      const isFirstOfSec = pg.sectionPageIndex === 0;
      const isEvenPage = pNum % 2 === 0;
      const hdrBlocks =
        pg.sec.titlePg && isFirstOfSec
          ? pg.sec.firstHeaderBlocks
          : model.evenAndOddHeaders && isEvenPage && pg.sec.evenHeaderBlocks.length > 0
            ? pg.sec.evenHeaderBlocks
            : pg.sec.headerBlocks;
      const ftrBlocks =
        pg.sec.titlePg && isFirstOfSec
          ? pg.sec.firstFooterBlocks
          : model.evenAndOddHeaders && isEvenPage && pg.sec.evenFooterBlocks.length > 0
            ? pg.sec.evenFooterBlocks
            : pg.sec.footerBlocks;

      const resolveHF = (fk?: string, ft?: string, fb = ""): string => {
        if (fk === "PAGE") return formatPageNumber(pNum, pg.sec.pgNumFmt);
        if (fk === "NUMPAGES") return formatPageNumber(totalPagesNow, pg.sec.pgNumFmt);
        if (fk === "PAGEREF" && ft && knownBookmarkPages.has(ft)) return String(knownBookmarkPages.get(ft)!);
        return fb;
      };

      // Render BOTH paragraphs AND tables inside Headers & Footers!
      const renderHFBlocks = (blocks: DocBlock[], startTopY: number) => {
        let y = startTopY;
        for (const blk of blocks) {
          if (blk.kind === "paragraph") {
            const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, resolveHF);
            const lines = wrapAtoms(inlineAtoms, areaWidth, areaWidth, blk.style.runDefaults.fontSizePt, blk.style.lineHeight || 1.15, blk.style.lineRule, blk.style.lineValPt, blk.style.tabStops, model.defaultTabStopPt);
            for (const line of lines) {
              emitWrappedLine(pg, pg.fgOps, line, areaLeft, areaWidth, y, blk.style.align, 0, undefined, blk.style, false);
              y += line.heightPt;
            }
            if (blk.style.borders.bottom) {
              drawBorderLine(pg.fgOps, areaLeft, pg.heightPt - y - 1, areaLeft + areaWidth, pg.heightPt - y - 1, blk.style.borders.bottom);
            }
          } else {
            // Table inside header or footer (with PAGE/NUMPAGES resolved!)
            const resolvedTbl: TableBlock = {
              ...blk,
              rows: blk.rows.map((row) => ({
                ...row,
                cells: row.cells.map((cell) => ({
                  ...cell,
                  blocks: cell.blocks.map((cb) =>
                    cb.kind === "paragraph"
                      ? {
                          ...cb,
                          inlines: cb.inlines.map((inl) =>
                            inl.kind === "text" && (inl.fieldKind === "PAGE" || inl.fieldKind === "NUMPAGES" || inl.fieldKind === "PAGEREF")
                              ? { ...inl, text: resolveHF(inl.fieldKind, inl.fieldTarget, inl.text), fieldKind: undefined }
                              : inl,
                          ),
                        }
                      : cb,
                  ),
                })),
              })),
            };
            y = layoutTable(resolvedTbl, pg.sec, areaLeft, areaWidth, false, y, pg.fgOps);
          }
        }
      };

      const measureHFBlocksHeight = (blocks: DocBlock[]): number => {
        let total = 0;
        for (const blk of blocks) {
          if (blk.kind === "paragraph") {
            const { inlineAtoms } = tokenizeParagraphAtoms(blk, imageMap, resolveHF);
            const lines = wrapAtoms(inlineAtoms, areaWidth, areaWidth, blk.style.runDefaults.fontSizePt, blk.style.lineHeight || 1.15, blk.style.lineRule, blk.style.lineValPt, blk.style.tabStops, model.defaultTabStopPt);
            total += lines.reduce((s, l) => s + l.heightPt, 0);
          } else {
            total += measureTableHeight(blk, areaWidth);
          }
        }
        return total;
      };

      if (hdrBlocks.length > 0) {
        renderHFBlocks(hdrBlocks, Math.max(14, pg.headerDistPt));
      }
      if (ftrBlocks.length > 0) {
        const ftrH = Math.min(120, Math.max(12, measureHFBlocksHeight(ftrBlocks)));
        const ftrTopY = Math.max(pg.heightPt - pg.marginBottomPt + 4, pg.heightPt - Math.max(18, pg.footerDistPt) - ftrH);
        renderHFBlocks(ftrBlocks, Math.min(pg.heightPt - ftrH - 8, ftrTopY));
      }
    });

    return { pages, anchors, bookmarkPages };
  };

  // Detect dynamic page-number fields so static docs skip redundant Pass 2
  const hasDynamicPageFields = (() => {
    const scanBlocks = (blocks: DocBlock[]): boolean => {
      for (let i = 0; i < blocks.length; i++) {
        const b = blocks[i];
        if (b.kind === "paragraph") {
          for (let j = 0; j < b.inlines.length; j++) {
            const inl = b.inlines[j];
            if (inl.kind === "text" && (inl.fieldKind === "PAGEREF" || inl.fieldKind === "NUMPAGES" || inl.fieldKind === "PAGE")) return true;
          }
        } else {
          for (const row of b.rows) for (const cell of row.cells) if (!cell.skipped && scanBlocks(cell.blocks)) return true;
        }
      }
      return false;
    };
    for (const sec of model.sections) {
      if (
        scanBlocks(sec.headerBlocks) ||
        scanBlocks(sec.firstHeaderBlocks) ||
        scanBlocks(sec.evenHeaderBlocks) ||
        scanBlocks(sec.footerBlocks) ||
        scanBlocks(sec.firstFooterBlocks) ||
        scanBlocks(sec.evenFooterBlocks) ||
        scanBlocks(sec.blocks)
      ) {
        return true;
      }
    }
    return false;
  })();

  const pass1 = runLayoutPass(1, new Map());
  const pass2 = hasDynamicPageFields ? runLayoutPass(pass1.pages.length, pass1.bookmarkPages) : pass1;

  for (const item of model.outline) {
    const p = pass2.bookmarkPages.get(item.anchorId);
    if (p) item.pageNumber = p;
  }

  // ============================================================================
  // 3. Binary PDF 1.7 Object Serialization with Exact Byte-Offset XRef Table
  // ============================================================================

  const objects: Array<Uint8Array> = [];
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

  // Allocate all 14 Standard Type-1 Fonts (F1..F12 + F13 Symbol + F14 ZapfDingbats)
  const fontObjIds: Record<PdfFontKey, number> = {} as Record<PdfFontKey, number>;
  for (const key of Object.keys(PDF_FONTS) as PdfFontKey[]) {
    const spec = PDF_FONTS[key];
    const fid = allocObj();
    fontObjIds[key] = fid;
    const encPart = spec.encoding ? ` /Encoding /${spec.encoding}` : "";
    setObjStr(fid, `<< /Type /Font /Subtype /Type1 /BaseFont /${spec.baseFont}${encPart} >>`);
  }

  // Allocate Image & Complex Glyph XObjects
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

  const pageObjIds: number[] = pass2.pages.map(() => allocObj());

  let externalLinkCount = 0;
  let internalLinkCount = 0;

  const fontDictBody = (Object.keys(PDF_FONTS) as PdfFontKey[])
    .map((k) => `/${k} ${fontObjIds[k]} 0 R`)
    .join(" ");

  const compressedStreams = await Promise.all(
    pass2.pages.map(async (pg) => {
      const allOps = [...pg.bgOps, ...pg.ops, ...pg.fgOps];
      const rawStream = encodeUtf8(allOps.join("\n"));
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

  // Hierarchical PDF Outlines (with UTF-16BE Unicode titles!)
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
      while (stack.length > 0 && stack[stack.length - 1].level >= item.level) stack.pop();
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

    const countSubtree = (n: OutlineNode): number => n.children.reduce((acc, c) => acc + 1 + countSubtree(c), 0);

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
          `<< /Title ${pdfWinAnsiOrUnicodeTitle(n.title)} /Parent ${n.parentId} 0 R${prevStr}${nextStr}${childStr} /Dest [${targetPageObj} 0 R /XYZ ${fmt(dest.x)} ${fmt(dest.y)} null] >>`,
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

  // Named Destinations (/Names << /Dests ... >>)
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
    `<< /Title ${pdfWinAnsiOrUnicodeTitle(model.metadata.title || "Repaired Document")} /Author ${pdfWinAnsiOrUnicodeTitle(model.metadata.author || "")} /Subject ${pdfWinAnsiOrUnicodeTitle(model.metadata.subject || "")} /Creator (docx-doctor) /Producer (docx-doctor Native PDF 1.7 Engine v2) /CreationDate (${pdfDate}) >>`,
  );

  // Assemble binary PDF with exact byte-accurate XRef table
  const chunks: Uint8Array[] = [];
  let offset = 0;
  const pushBytes = (b: Uint8Array) => {
    chunks.push(b);
    offset += b.length;
  };
  const pushStr = (s: string) => pushBytes(encodeUtf8(s));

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
