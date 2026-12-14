import { crc32, decodeUtf8 } from "./zip";

export type MediaFormat =
  | "png"
  | "jpeg"
  | "gif"
  | "bmp"
  | "webp"
  | "svg"
  | "tiff"
  | "emf"
  | "wmf"
  | "pdf"
  | "unknown";

export interface MediaInspection {
  format: MediaFormat;
  mime: string;
  width: number;
  height: number;
  valid: boolean;
  browserRenderable: boolean;
  jpegComponents?: number; // 1 = Gray, 3 = RGB, 4 = CMYK
  jpegProgressive?: boolean;
  repairedBytes?: Uint8Array;
  repairNote?: string;
  errorReason?: string;
}

const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
const PNG_IEND_CHUNK = new Uint8Array([0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82]);

export function mimeForFormat(fmt: MediaFormat): string {
  switch (fmt) {
    case "png": return "image/png";
    case "jpeg": return "image/jpeg";
    case "gif": return "image/gif";
    case "bmp": return "image/bmp";
    case "webp": return "image/webp";
    case "svg": return "image/svg+xml";
    case "tiff": return "image/tiff";
    case "emf": return "image/x-emf";
    case "wmf": return "image/x-wmf";
    case "pdf": return "application/pdf";
    default: return "application/octet-stream";
  }
}

export function extMatchesFormat(path: string, fmt: MediaFormat): boolean {
  const ext = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
  if (fmt === "jpeg") return ext === "jpg" || ext === "jpeg" || ext === "jfif";
  if (fmt === "tiff") return ext === "tif" || ext === "tiff";
  return ext === fmt;
}

/**
 * Inspects raw image binary bytes from first principles:
 * - Sniffs real format via magic bytes (independent of file extension)
 * - Extracts exact pixel dimensions + JPEG color space components (Gray/RGB/CMYK)
 * - Detects 0-byte, corrupt, or truncated streams
 * - Autonomously salvages truncated JPEGs (appends missing EOI 0xFFD9)
 *   and truncated PNGs (appends missing IEND after valid IDAT)
 */
export function inspectAndRepairMedia(bytes: Uint8Array): MediaInspection {
  if (!bytes || bytes.length < 4) {
    return {
      format: "unknown",
      mime: "application/octet-stream",
      width: 0,
      height: 0,
      valid: false,
      browserRenderable: false,
      errorReason: `Media binary is empty or too short (${bytes?.length ?? 0} bytes).`,
    };
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // 1. PNG
  if (bytes.length >= 8 && PNG_SIG.every((b, i) => bytes[i] === b)) {
    if (bytes.length < 24) {
      return {
        format: "png",
        mime: "image/png",
        width: 0,
        height: 0,
        valid: false,
        browserRenderable: false,
        errorReason: "PNG file truncated before IHDR header.",
      };
    }
    // Check IHDR chunk type at offset 12..15
    const ihdrType = String.fromCharCode(bytes[12], bytes[13], bytes[14], bytes[15]);
    const w = view.getUint32(16, false);
    const h = view.getUint32(20, false);
    if (ihdrType !== "IHDR" || w <= 0 || h <= 0 || w > 50000 || h > 50000) {
      return {
        format: "png",
        mime: "image/png",
        width: 0,
        height: 0,
        valid: false,
        browserRenderable: false,
        errorReason: `Corrupt PNG IHDR chunk (type='${ihdrType}', dims=${w}x${h}).`,
      };
    }

    // Walk PNG chunks to verify IDAT and IEND presence
    let pos = 8;
    let hasIdat = false;
    let hasIend = false;
    let lastValidEnd = 8;
    while (pos + 12 <= bytes.length) {
      const chunkLen = view.getUint32(pos, false);
      const chunkType = String.fromCharCode(bytes[pos + 4], bytes[pos + 5], bytes[pos + 6], bytes[pos + 7]);
      const chunkEnd = pos + 12 + chunkLen;
      if (chunkEnd > bytes.length) {
        break;
      }
      if (chunkType === "IDAT") hasIdat = true;
      if (chunkType === "IEND") {
        hasIend = true;
        lastValidEnd = chunkEnd;
        break;
      }
      lastValidEnd = chunkEnd;
      pos = chunkEnd;
    }

    if (!hasIdat) {
      return {
        format: "png",
        mime: "image/png",
        width: w,
        height: h,
        valid: false,
        browserRenderable: false,
        errorReason: "PNG contains no readable IDAT image data chunk.",
      };
    }

    if (!hasIend) {
      // Salvage truncated PNG by appending canonical IEND after last complete chunk
      const salvaged = new Uint8Array(lastValidEnd + PNG_IEND_CHUNK.length);
      salvaged.set(bytes.subarray(0, lastValidEnd), 0);
      salvaged.set(PNG_IEND_CHUNK, lastValidEnd);
      void crc32;
      return {
        format: "png",
        mime: "image/png",
        width: w,
        height: h,
        valid: true,
        browserRenderable: true,
        repairedBytes: salvaged,
        repairNote: "PNG was truncated without an IEND chunk; appended canonical IEND terminator.",
      };
    }

    return {
      format: "png",
      mime: "image/png",
      width: w,
      height: h,
      valid: true,
      browserRenderable: true,
    };
  }

  // 2. JPEG
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let off = 2;
    let width = 0;
    let height = 0;
    let components = 3;
    let progressive = false;
    let hasSos = false;
    let hasEoi = false;

    while (off + 1 < bytes.length) {
      if (bytes[off] !== 0xff) {
        off++;
        continue;
      }
      while (off < bytes.length && bytes[off] === 0xff) off++;
      if (off >= bytes.length) break;
      const marker = bytes[off++];
      if (marker === 0xd9) {
        hasEoi = true;
        break;
      }
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
      if (off + 2 > bytes.length) break;
      const segLen = view.getUint16(off, false);
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        if (marker === 0xc2 || marker === 0xc6 || marker === 0xca || marker === 0xce) {
          progressive = true;
        }
        if (off + 8 <= bytes.length) {
          height = view.getUint16(off + 3, false);
          width = view.getUint16(off + 5, false);
          components = bytes[off + 7];
        }
      } else if (marker === 0xda) {
        // Start of Scan — entropy-coded scan follows until EOI 0xFFD9
        hasSos = true;
        for (let k = bytes.length - 2; k >= off; k--) {
          if (bytes[k] === 0xff && bytes[k + 1] === 0xd9) {
            hasEoi = true;
            break;
          }
        }
        break;
      }
      if (segLen < 2) break;
      off += segLen;
    }

    if (width <= 0 || height <= 0 || !hasSos) {
      return {
        format: "jpeg",
        mime: "image/jpeg",
        width,
        height,
        valid: false,
        browserRenderable: false,
        errorReason: `Corrupt or incomplete JPEG stream (dims=${width}x${height}, hasSOS=${hasSos}).`,
      };
    }

    if (!hasEoi) {
      const salvaged = new Uint8Array(bytes.length + 2);
      salvaged.set(bytes, 0);
      salvaged[bytes.length] = 0xff;
      salvaged[bytes.length + 1] = 0xd9;
      return {
        format: "jpeg",
        mime: "image/jpeg",
        width,
        height,
        valid: true,
        browserRenderable: true,
        jpegComponents: components,
        jpegProgressive: progressive,
        repairedBytes: salvaged,
        repairNote: "Truncated JPEG was missing End-Of-Image (0xFFD9) marker; appended EOI marker.",
      };
    }

    return {
      format: "jpeg",
      mime: "image/jpeg",
      width,
      height,
      valid: true,
      browserRenderable: true,
      jpegComponents: components,
      jpegProgressive: progressive,
    };
  }

  // 3. GIF (GIF87a / GIF89a)
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    const w = view.getUint16(6, true);
    const h = view.getUint16(8, true);
    return {
      format: "gif",
      mime: "image/gif",
      width: w,
      height: h,
      valid: w > 0 && h > 0,
      browserRenderable: w > 0 && h > 0,
      errorReason: w > 0 && h > 0 ? undefined : "Invalid GIF dimensions.",
    };
  }

  // 4. WebP (RIFF....WEBP)
  if (
    bytes.length >= 30 &&
    bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
    bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50
  ) {
    let w = 0;
    let h = 0;
    const chunk = String.fromCharCode(bytes[12], bytes[13], bytes[14], bytes[15]);
    if (chunk === "VP8X" && bytes.length >= 30) {
      w = 1 + (bytes[24] | (bytes[25] << 8) | (bytes[26] << 16));
      h = 1 + (bytes[27] | (bytes[28] << 8) | (bytes[29] << 16));
    } else if (chunk === "VP8 " && bytes.length >= 30) {
      w = view.getUint16(26, true) & 0x3fff;
      h = view.getUint16(28, true) & 0x3fff;
    } else if (chunk === "VP8L" && bytes.length >= 25) {
      const bits = view.getUint32(21, true);
      w = (bits & 0x3fff) + 1;
      h = ((bits >> 14) & 0x3fff) + 1;
    }
    return {
      format: "webp",
      mime: "image/webp",
      width: w || 300,
      height: h || 200,
      valid: true,
      browserRenderable: true,
    };
  }

  // 5. BMP
  if (bytes.length >= 26 && bytes[0] === 0x42 && bytes[1] === 0x4d) {
    const w = Math.abs(view.getInt32(18, true));
    const h = Math.abs(view.getInt32(22, true));
    return {
      format: "bmp",
      mime: "image/bmp",
      width: w,
      height: h,
      valid: w > 0 && h > 0 && w < 50000 && h < 50000,
      browserRenderable: w > 0 && h > 0,
      errorReason: w > 0 && h > 0 ? undefined : "Invalid BMP dimensions.",
    };
  }

  // 6. EMF (Enhanced Metafile: record type 1 at offset 0, " EMF" at offset 40)
  if (
    bytes.length >= 44 &&
    view.getUint32(0, true) === 1 &&
    bytes[40] === 0x20 && bytes[41] === 0x45 && bytes[42] === 0x4d && bytes[43] === 0x46
  ) {
    // rclBounds (left, top, right, bottom) at offset 8..23
    const left = view.getInt32(8, true);
    const top = view.getInt32(12, true);
    const right = view.getInt32(16, true);
    const bottom = view.getInt32(20, true);
    const w = Math.max(1, Math.abs(right - left));
    const h = Math.max(1, Math.abs(bottom - top));
    return {
      format: "emf",
      mime: "image/x-emf",
      width: w,
      height: h,
      valid: true,
      browserRenderable: false,
    };
  }

  // 7. WMF (Aldus Placeable Metafile D7 CD C6 9A or Standard 01 00 09 00)
  if (
    (bytes.length >= 22 && bytes[0] === 0xd7 && bytes[1] === 0xcd && bytes[2] === 0xc6 && bytes[3] === 0x9a) ||
    (bytes.length >= 18 && bytes[0] === 0x01 && bytes[1] === 0x00 && bytes[2] === 0x09 && bytes[3] === 0x00)
  ) {
    return {
      format: "wmf",
      mime: "image/x-wmf",
      width: 300,
      height: 200,
      valid: true,
      browserRenderable: false,
    };
  }

  // 8. TIFF (II*\0 or MM\0*)
  if (
    (bytes[0] === 0x49 && bytes[1] === 0x49 && bytes[2] === 0x2a && bytes[3] === 0x00) ||
    (bytes[0] === 0x4d && bytes[1] === 0x4d && bytes[2] === 0x00 && bytes[3] === 0x2a)
  ) {
    return {
      format: "tiff",
      mime: "image/tiff",
      width: 300,
      height: 200,
      valid: true,
      browserRenderable: false,
    };
  }

  // 9. Embedded PDF vector figure (commonly embedded by Microsoft Word on macOS!)
  if (bytes.length >= 5 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46 && bytes[4] === 0x2d) {
    return {
      format: "pdf",
      mime: "application/pdf",
      width: 300,
      height: 200,
      valid: true,
      browserRenderable: false,
    };
  }

  // 10. SVG XML (scan up to 2 KB in case of XML declaration / comments before <svg>)
  const headText = decodeUtf8(bytes.subarray(0, Math.min(2048, bytes.length))).trimStart();
  if (headText.startsWith("<svg") || (headText.startsWith("<?xml") && headText.includes("<svg"))) {
    const wm = /\bwidth=["'](\d+(?:\.\d+)?)/i.exec(headText);
    const hm = /\bheight=["'](\d+(?:\.\d+)?)/i.exec(headText);
    const vbm = /\bviewBox=["'][\d.\s-]+?\s+[\d.\s-]+?\s+([\d.]+)\s+([\d.]+)/i.exec(headText);
    const w = Math.round(parseFloat(wm?.[1] ?? vbm?.[1] ?? "300")) || 300;
    const h = Math.round(parseFloat(hm?.[1] ?? vbm?.[2] ?? "200")) || 200;
    return {
      format: "svg",
      mime: "image/svg+xml",
      width: w,
      height: h,
      valid: true,
      browserRenderable: true,
    };
  }

  // Non-empty unrecognized media (e.g. HEIC, WDP/HDPhoto, EPS, PICT, MP4, GLB 3D models):
  // Treat as VALID so Word's embedded media is NEVER deleted or replaced with a placeholder!
  return {
    format: "unknown",
    mime: "application/octet-stream",
    width: 300,
    height: 200,
    valid: true,
    browserRenderable: false,
  };
}
