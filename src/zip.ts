import type { Diagnostic, ZipEntryInfo } from "./types";

const CRC_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) {
    c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  }
  CRC_TABLE[i] = c >>> 0;
}

export function crc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

const textDecoderUtf8 = new TextDecoder("utf-8", { fatal: false });
const textEncoderUtf8 = new TextEncoder();

export function encodeUtf8(s: string): Uint8Array {
  return textEncoderUtf8.encode(s);
}

export function decodeUtf8(b: Uint8Array): string {
  return textDecoderUtf8.decode(b);
}

// ============================================================================
// Pure-JS RFC 1951 Deflate-Raw Inflater with Partial Salvage Support
// ============================================================================

const LEN_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
  35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258,
];
const LEN_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
  3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
  257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145,
  8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
  7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];
const CODE_LEN_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

interface HuffTree {
  counts: Int32Array;
  symbols: Int32Array;
  maxLen: number;
}

function buildHuffman(lengths: number[]): HuffTree {
  let maxLen = 0;
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > maxLen) maxLen = lengths[i];
  }
  const counts = new Int32Array(maxLen + 1);
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > 0) counts[lengths[i]]++;
  }
  const offsets = new Int32Array(maxLen + 1);
  let sum = 0;
  for (let bits = 1; bits <= maxLen; bits++) {
    offsets[bits] = sum;
    sum += counts[bits];
  }
  const symbols = new Int32Array(sum);
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len > 0) {
      symbols[offsets[len]++] = sym;
    }
  }
  return { counts, symbols, maxLen };
}

const FIXED_LIT_LENGTHS = (() => {
  const arr = new Array<number>(288);
  for (let i = 0; i <= 143; i++) arr[i] = 8;
  for (let i = 144; i <= 255; i++) arr[i] = 9;
  for (let i = 256; i <= 279; i++) arr[i] = 7;
  for (let i = 280; i <= 287; i++) arr[i] = 8;
  return buildHuffman(arr);
})();

const FIXED_DIST_LENGTHS = (() => {
  const arr = new Array<number>(32).fill(5);
  return buildHuffman(arr);
})();

export function inflateRawPartial(input: Uint8Array): { data: Uint8Array; truncated: boolean; bytesConsumed: number } {
  let bitPos = 0;
  const totalBits = input.length * 8;
  let truncated = false;

  const outChunks: Uint8Array[] = [];
  let buf = new Uint8Array(65536);
  let outPos = 0;

  const pushByte = (b: number) => {
    buf[outPos++] = b & 0xff;
    if (outPos === buf.length) {
      outChunks.push(buf);
      buf = new Uint8Array(65536);
      outPos = 0;
    }
  };

  const getByteBack = (dist: number): number => {
    if (dist <= outPos) {
      return buf[outPos - dist];
    }
    let rem = dist - outPos;
    for (let i = outChunks.length - 1; i >= 0; i--) {
      const c = outChunks[i];
      if (rem <= c.length) {
        return c[c.length - rem];
      }
      rem -= c.length;
    }
    return 0;
  };

  const readBits = (n: number): number => {
    if (bitPos + n > totalBits) {
      truncated = true;
      return -1;
    }
    let val = 0;
    for (let i = 0; i < n; i++) {
      const byteIdx = bitPos >> 3;
      const bitIdx = bitPos & 7;
      val |= ((input[byteIdx] >> bitIdx) & 1) << i;
      bitPos++;
    }
    return val;
  };

  const decodeSym = (tree: HuffTree): number => {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let len = 1; len <= tree.maxLen; len++) {
      const bit = readBits(1);
      if (bit < 0) return -1;
      code = (code << 1) | bit;
      const count = tree.counts[len];
      if (code - count < first) {
        return tree.symbols[index + (code - first)];
      }
      index += count;
      first = (first + count) << 1;
    }
    truncated = true;
    return -1;
  };

  outer: while (bitPos < totalBits) {
    const bfinal = readBits(1);
    const btype = readBits(2);
    if (bfinal < 0 || btype < 0) break;

    if (btype === 0) {
      // Stored block
      if ((bitPos & 7) !== 0) {
        bitPos += 8 - (bitPos & 7);
      }
      const byteIdx = bitPos >> 3;
      if (byteIdx + 4 > input.length) {
        truncated = true;
        break;
      }
      const len = input[byteIdx] | (input[byteIdx + 1] << 8);
      const nlen = input[byteIdx + 2] | (input[byteIdx + 3] << 8);
      if ((len ^ 0xffff) !== nlen) {
        truncated = true;
        break;
      }
      const start = byteIdx + 4;
      const avail = Math.min(len, input.length - start);
      for (let i = 0; i < avail; i++) {
        pushByte(input[start + i]);
      }
      bitPos = (start + avail) * 8;
      if (avail < len) {
        truncated = true;
        break;
      }
    } else if (btype === 1 || btype === 2) {
      let litTree: HuffTree;
      let distTree: HuffTree;
      if (btype === 1) {
        litTree = FIXED_LIT_LENGTHS;
        distTree = FIXED_DIST_LENGTHS;
      } else {
        const hlit = readBits(5);
        const hdist = readBits(5);
        const hclen = readBits(4);
        if (hlit < 0 || hdist < 0 || hclen < 0) break;
        const numLit = hlit + 257;
        const numDist = hdist + 1;
        const numCodeLen = hclen + 4;
        const clLens = new Array<number>(19).fill(0);
        for (let i = 0; i < numCodeLen; i++) {
          const v = readBits(3);
          if (v < 0) break outer;
          clLens[CODE_LEN_ORDER[i]] = v;
        }
        const clTree = buildHuffman(clLens);
        const total = numLit + numDist;
        const lens = new Array<number>(total).fill(0);
        let idx = 0;
        while (idx < total) {
          const sym = decodeSym(clTree);
          if (sym < 0) break outer;
          if (sym < 16) {
            lens[idx++] = sym;
          } else if (sym === 16) {
            const rep = readBits(2);
            if (rep < 0 || idx === 0) {
              truncated = true;
              break outer;
            }
            const prev = lens[idx - 1];
            const count = rep + 3;
            for (let k = 0; k < count && idx < total; k++) lens[idx++] = prev;
          } else if (sym === 17) {
            const rep = readBits(3);
            if (rep < 0) break outer;
            const count = rep + 3;
            for (let k = 0; k < count && idx < total; k++) lens[idx++] = 0;
          } else if (sym === 18) {
            const rep = readBits(7);
            if (rep < 0) break outer;
            const count = rep + 11;
            for (let k = 0; k < count && idx < total; k++) lens[idx++] = 0;
          }
        }
        litTree = buildHuffman(lens.slice(0, numLit));
        distTree = buildHuffman(lens.slice(numLit, total));
      }

      while (true) {
        const sym = decodeSym(litTree);
        if (sym < 0) break outer;
        if (sym < 256) {
          pushByte(sym);
        } else if (sym === 256) {
          break;
        } else {
          const lenIdx = sym - 257;
          if (lenIdx >= LEN_BASE.length) {
            truncated = true;
            break outer;
          }
          const extraLen = LEN_EXTRA[lenIdx] > 0 ? readBits(LEN_EXTRA[lenIdx]) : 0;
          if (extraLen < 0) break outer;
          const length = LEN_BASE[lenIdx] + extraLen;

          const distSym = decodeSym(distTree);
          if (distSym < 0 || distSym >= DIST_BASE.length) {
            truncated = true;
            break outer;
          }
          const extraDist = DIST_EXTRA[distSym] > 0 ? readBits(DIST_EXTRA[distSym]) : 0;
          if (extraDist < 0) break outer;
          const dist = DIST_BASE[distSym] + extraDist;
          for (let k = 0; k < length; k++) {
            pushByte(getByteBack(dist));
          }
        }
      }
    } else {
      truncated = true;
      break;
    }

    if (bfinal === 1) break;
  }

  let totalLen = outPos;
  for (const c of outChunks) totalLen += c.length;
  const result = new Uint8Array(totalLen);
  let offset = 0;
  for (const c of outChunks) {
    result.set(c, offset);
    offset += c.length;
  }
  result.set(buf.subarray(0, outPos), offset);
  return { data: result, truncated, bytesConsumed: Math.ceil(bitPos / 8) };
}

async function streamTransform(data: Uint8Array, stream: TransformStream<BufferSource, Uint8Array>): Promise<Uint8Array> {
  const writer = stream.writable.getWriter();
  const reader = stream.readable.getReader();

  const writePromise = (async () => {
    try {
      const CHUNK = 262144; // 256 KB chunks avoid browser transform-stream backpressure spikes on multi-MB entries
      if (data.length <= CHUNK) {
        await writer.write(data as unknown as BufferSource);
      } else {
        for (let off = 0; off < data.length; off += CHUNK) {
          await writer.write(data.subarray(off, Math.min(data.length, off + CHUNK)) as unknown as BufferSource);
        }
      }
      await writer.close();
    } catch {
      // Errors surfaced by reader
    }
  })();

  const chunks: Uint8Array[] = [];
  let total = 0;
  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      if (value) {
        chunks.push(value);
        total += value.length;
      }
    }
  } finally {
    await writePromise.catch(() => {});
  }
  const out = new Uint8Array(total);
  let pos = 0;
  for (const c of chunks) {
    out.set(c, pos);
    pos += c.length;
  }
  return out;
}

export async function inflateRaw(compressed: Uint8Array): Promise<{ data: Uint8Array; salvaged: boolean }> {
  if (typeof DecompressionStream !== "undefined") {
    try {
      const data = await streamTransform(compressed, new DecompressionStream("deflate-raw"));
      return { data, salvaged: false };
    } catch {
      // Fall back to salvaging pure-JS inflater
    }
  }
  const res = inflateRawPartial(compressed);
  return { data: res.data, salvaged: res.truncated };
}

export async function deflateRaw(raw: Uint8Array): Promise<Uint8Array | null> {
  if (typeof CompressionStream !== "undefined") {
    try {
      return await streamTransform(raw, new CompressionStream("deflate-raw"));
    } catch {
      return null;
    }
  }
  return null;
}

export async function deflateZlib(raw: Uint8Array): Promise<Uint8Array | null> {
  if (typeof CompressionStream !== "undefined") {
    try {
      return await streamTransform(raw, new CompressionStream("deflate"));
    } catch {
      return null;
    }
  }
  return null;
}

// ============================================================================
// Raw Binary PKZIP Forensics & Salvage Parser
// ============================================================================

const SIG_LFH = 0x04034b50;
const SIG_CDH = 0x02014b50;
const SIG_EOCD = 0x06054b50;
const SIG_ZIP64_LOC = 0x07064b50;
const SIG_ZIP64_EOCD = 0x06064b50;
const SIG_DATA_DESC = 0x08074b50;

function readU16(v: DataView, o: number): number {
  return v.getUint16(o, true);
}
function readU32(v: DataView, o: number): number {
  return v.getUint32(o, true);
}
function readU64AsNumber(v: DataView, o: number): number {
  const lo = v.getUint32(o, true);
  const hi = v.getUint32(o + 4, true);
  return hi * 0x100000000 + lo;
}

export function sanitizeZipPath(rawName: string): { name: string; issues: string[] } {
  const issues: string[] = [];
  let name = rawName;
  if (name.includes("\\")) {
    issues.push("Windows backslash path separators normalized to POSIX '/'");
    name = name.replace(/\\/g, "/");
  }
  if (/^[A-Za-z]:/.test(name)) {
    issues.push("Windows drive prefix stripped");
    name = name.replace(/^[A-Za-z]:/, "");
  }
  if (name.startsWith("/")) {
    issues.push("Leading slash stripped from ZIP entry path");
    name = name.replace(/^\/+/, "");
  }
  if (name.includes("//")) {
    issues.push("Repeated slashes collapsed");
    name = name.replace(/\/+/g, "/");
  }
  const parts = name.split("/");
  const clean: string[] = [];
  let hadTraversal = false;
  for (const p of parts) {
    if (p === "" || p === ".") continue;
    if (p === "..") {
      hadTraversal = true;
      if (clean.length > 0) clean.pop();
      continue;
    }
    clean.push(p);
  }
  if (hadTraversal) {
    issues.push("Path traversal ('..') sanitized");
  }
  const finalName = clean.join("/") + (rawName.endsWith("/") || rawName.endsWith("\\") ? "/" : "");
  return { name: finalName, issues };
}

interface ParsedZipCandidate {
  originalName: string;
  name: string;
  method: number;
  flags: number;
  dosTime: number;
  dosDate: number;
  crc32: number;
  compressedSize: number;
  uncompressedSize: number;
  lfhOffset: number;
  source: "central-directory" | "lfh-carved";
}

function findEocdOffset(bytes: Uint8Array, view: DataView): number {
  const minPos = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (readU32(view, i) === SIG_EOCD) {
      const commentLen = readU16(view, i + 20);
      if (i + 22 + commentLen <= bytes.length) {
        return i;
      }
    }
  }
  // Second pass: relax commentLen check in case of trailing garbage or truncated comment
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (readU32(view, i) === SIG_EOCD) {
      return i;
    }
  }
  return -1;
}

function findFirstLfh(bytes: Uint8Array, view: DataView): number {
  for (let i = 0; i + 30 <= bytes.length; i++) {
    if (readU32(view, i) === SIG_LFH) {
      const method = readU16(view, i + 8);
      const nameLen = readU16(view, i + 26);
      if ((method === 0 || method === 8) && nameLen > 0 && nameLen < 512 && i + 30 + nameLen <= bytes.length) {
        return i;
      }
    }
  }
  return -1;
}

function carveLocalFileHeaders(bytes: Uint8Array, view: DataView): ParsedZipCandidate[] {
  const lfhOffsets: number[] = [];
  for (let i = 0; i + 30 <= bytes.length; i++) {
    if (readU32(view, i) === SIG_LFH) {
      const method = readU16(view, i + 8);
      const nameLen = readU16(view, i + 26);
      const extraLen = readU16(view, i + 28);
      if ((method === 0 || method === 8) && nameLen > 0 && nameLen < 1024 && i + 30 + nameLen + extraLen <= bytes.length) {
        // Basic sanity check on filename bytes (printable ASCII or UTF-8, no NUL)
        let ok = true;
        for (let k = 0; k < nameLen; k++) {
          const ch = bytes[i + 30 + k];
          if (ch === 0 || ch < 0x20) {
            ok = false;
            break;
          }
        }
        if (ok) lfhOffsets.push(i);
      }
    }
  }

  const results: ParsedZipCandidate[] = [];
  for (let idx = 0; idx < lfhOffsets.length; idx++) {
    const off = lfhOffsets[idx];
    const flags = readU16(view, off + 6);
    const method = readU16(view, off + 8);
    const dosTime = readU16(view, off + 10);
    const dosDate = readU16(view, off + 12);
    let crc = readU32(view, off + 14);
    let compSize = readU32(view, off + 18);
    let uncompSize = readU32(view, off + 22);
    const nameLen = readU16(view, off + 26);
    const extraLen = readU16(view, off + 28);
    const rawName = decodeUtf8(bytes.subarray(off + 30, off + 30 + nameLen));
    const dataStart = off + 30 + nameLen + extraLen;

    // Determine boundary if data descriptor flag is set or compSize == 0
    const nextBoundary = idx + 1 < lfhOffsets.length ? lfhOffsets[idx + 1] : bytes.length;
    if ((flags & 0x08) !== 0 || (compSize === 0 && method === 8)) {
      // Search for data descriptor or CD header before nextBoundary
      let end = nextBoundary;
      for (let p = dataStart; p + 4 <= nextBoundary; p++) {
        const sig = readU32(view, p);
        if (sig === SIG_CDH || sig === SIG_EOCD) {
          end = p;
          break;
        }
        if (sig === SIG_DATA_DESC && p + 16 <= nextBoundary) {
          const ddCrc = readU32(view, p + 4);
          const ddComp = readU32(view, p + 8);
          const ddUncomp = readU32(view, p + 12);
          if (ddComp === p - dataStart) {
            crc = ddCrc;
            compSize = ddComp;
            uncompSize = ddUncomp;
            end = p;
            break;
          }
        }
      }
      if (compSize === 0) {
        compSize = Math.max(0, end - dataStart);
      }
    }

    const { name } = sanitizeZipPath(rawName);
    results.push({
      originalName: rawName,
      name,
      method,
      flags,
      dosTime,
      dosDate,
      crc32: crc,
      compressedSize: Math.min(compSize, Math.max(0, bytes.length - dataStart)),
      uncompressedSize: uncompSize,
      lfhOffset: off,
      source: "lfh-carved",
    });
  }
  return results;
}

export async function parseAndSalvageZip(
  rawBytes: Uint8Array,
  diagnostics: Diagnostic[],
): Promise<Map<string, ZipEntryInfo>> {
  let diagCounter = 0;
  const pushDiag = (
    severity: Diagnostic["severity"],
    rule: string,
    part: string,
    message: string,
    fixApplied: string,
    repaired = true,
  ) => {
    diagnostics.push({
      id: `ZIP-${String(++diagCounter).padStart(3, "0")}`,
      severity,
      layer: "zip",
      rule,
      part,
      message,
      fixApplied,
      repaired,
    });
  };

  if (rawBytes.length < 4) {
    pushDiag("critical", "PKZIP §4.3", "<archive>", "File is too small to be a valid ZIP/DOCX container.", "Initialized empty package skeleton.", false);
    return new Map();
  }

  const view = new DataView(rawBytes.buffer, rawBytes.byteOffset, rawBytes.byteLength);

  // Detect OLE2 Compound File Binary Format (encrypted .docx or legacy binary .doc)
  if (
    rawBytes.length >= 8 &&
    rawBytes[0] === 0xd0 && rawBytes[1] === 0xcf && rawBytes[2] === 0x11 && rawBytes[3] === 0xe0 &&
    rawBytes[4] === 0xa1 && rawBytes[5] === 0xb1 && rawBytes[6] === 0x1a && rawBytes[7] === 0xe1
  ) {
    pushDiag(
      "critical",
      "MS-OFFCRYPTO / OLE2 CFBF",
      "<archive>",
      "Input starts with OLE2 Compound Binary magic (0xD0CF11E0) — this is either a password-encrypted .docx (ECMA-376 Agile/Standard Encryption) or a legacy Word 97–2003 binary .doc file, not an unencrypted OOXML ZIP.",
      "Remove password protection or save as unencrypted .docx before running OOXML repair.",
      false,
    );
    return new Map();
  }

  // Check for prepended garbage bytes before first PK\x03\x04
  const firstLfh = findFirstLfh(rawBytes, view);
  let baseOffset = 0;
  if (firstLfh > 0) {
    baseOffset = firstLfh;
    pushDiag(
      "error",
      "PKZIP §4.3.7",
      "<archive>",
      `Found ${firstLfh} prepended junk/wrapper bytes before first ZIP Local File Header.`,
      "Adjusted archive offsets and stripped prepended bytes on re-pack.",
    );
  } else if (firstLfh < 0) {
    pushDiag(
      "critical",
      "PKZIP §4.3.7",
      "<archive>",
      "No PKZIP Local File Header (0x04034b50) signature found in input file.",
      "Cannot salvage ZIP entries from non-ZIP binary.",
      false,
    );
    return new Map();
  }

  const candidates: ParsedZipCandidate[] = [];
  const seenOffsets = new Set<number>();

  // 1. Attempt Central Directory parsing via EOCD
  const eocdOff = findEocdOffset(rawBytes, view);
  let cdValid = false;
  let cdComplete = false;
  const cdRanges: Array<[number, number]> = [];

  if (eocdOff >= 0) {
    const commentLen = readU16(view, eocdOff + 20);
    const trailingBytes = rawBytes.length - (eocdOff + 22 + commentLen);
    if (trailingBytes > 0) {
      pushDiag(
        "warning",
        "PKZIP §4.3.16",
        "<archive>",
        `Found ${trailingBytes} unexpected trailing byte(s) after End of Central Directory record.`,
        "Stripped trailing bytes during canonical ZIP repack.",
      );
    }

    let cdCount = readU16(view, eocdOff + 10);
    let cdSize = readU32(view, eocdOff + 12);
    let cdOffset = readU32(view, eocdOff + 16);

    // Check ZIP64 EOCD Locator immediately preceding EOCD
    if (eocdOff >= 20 && readU32(view, eocdOff - 20) === SIG_ZIP64_LOC) {
      const z64Off = readU64AsNumber(view, eocdOff - 12);
      if (z64Off + 56 <= rawBytes.length && readU32(view, z64Off) === SIG_ZIP64_EOCD) {
        cdCount = readU64AsNumber(view, z64Off + 32);
        cdSize = readU64AsNumber(view, z64Off + 40);
        cdOffset = readU64AsNumber(view, z64Off + 48);
      }
    }

    // Handle prepended-byte offset shift
    let actualCdOffset = cdOffset;
    if (actualCdOffset + 4 <= rawBytes.length && readU32(view, actualCdOffset) !== SIG_CDH) {
      if (cdOffset + baseOffset + 4 <= rawBytes.length && readU32(view, cdOffset + baseOffset) === SIG_CDH) {
        actualCdOffset = cdOffset + baseOffset;
      }
    }

    if (actualCdOffset + 4 <= rawBytes.length && readU32(view, actualCdOffset) === SIG_CDH) {
      let pos = actualCdOffset;
      const cdEnd = Math.min(rawBytes.length, actualCdOffset + cdSize);
      let parsed = 0;

      while (pos + 46 <= cdEnd && readU32(view, pos) === SIG_CDH) {
        const flags = readU16(view, pos + 8);
        const method = readU16(view, pos + 10);
        const dosTime = readU16(view, pos + 12);
        const dosDate = readU16(view, pos + 14);
        const crc = readU32(view, pos + 16);
        let compSize = readU32(view, pos + 20);
        let uncompSize = readU32(view, pos + 24);
        const nameLen = readU16(view, pos + 28);
        const extraLen = readU16(view, pos + 30);
        const entryCommentLen = readU16(view, pos + 32);
        let relOff = readU32(view, pos + 42);

        if (pos + 46 + nameLen + extraLen + entryCommentLen > rawBytes.length) {
          pushDiag("error", "PKZIP §4.3.12", "<archive>", "Central Directory truncated mid-entry.", "Falling back to Local File Header carving for remaining entries.");
          break;
        }

        const rawName = decodeUtf8(rawBytes.subarray(pos + 46, pos + 46 + nameLen));

        // Parse ZIP64 extra field if needed
        if (compSize === 0xffffffff || uncompSize === 0xffffffff || relOff === 0xffffffff) {
          let ex = pos + 46 + nameLen;
          const exEnd = ex + extraLen;
          while (ex + 4 <= exEnd) {
            const headerId = readU16(view, ex);
            const dataSize = readU16(view, ex + 2);
            ex += 4;
            if (headerId === 0x0001) {
              let p64 = ex;
              if (uncompSize === 0xffffffff && p64 + 8 <= ex + dataSize) {
                uncompSize = readU64AsNumber(view, p64);
                p64 += 8;
              }
              if (compSize === 0xffffffff && p64 + 8 <= ex + dataSize) {
                compSize = readU64AsNumber(view, p64);
                p64 += 8;
              }
              if (relOff === 0xffffffff && p64 + 8 <= ex + dataSize) {
                relOff = readU64AsNumber(view, p64);
                p64 += 8;
              }
              break;
            }
            ex += dataSize;
          }
        }

        let actualLfhOff = relOff;
        if (actualLfhOff + 4 > rawBytes.length || readU32(view, actualLfhOff) !== SIG_LFH) {
          if (relOff + baseOffset + 4 <= rawBytes.length && readU32(view, relOff + baseOffset) === SIG_LFH) {
            actualLfhOff = relOff + baseOffset;
          }
        }

        const { name, issues } = sanitizeZipPath(rawName);
        if (issues.length > 0) {
          pushDiag("warning", "OPC §9.1 / PKZIP", rawName, issues.join("; "), `Normalized entry path to '${name}'.`);
        }

        candidates.push({
          originalName: rawName,
          name,
          method,
          flags,
          dosTime,
          dosDate,
          crc32: crc,
          compressedSize: compSize,
          uncompressedSize: uncompSize,
          lfhOffset: actualLfhOff,
          source: "central-directory",
        });
        seenOffsets.add(actualLfhOff);
        // Record the byte span of this valid CD entry so fallback carving never carves
        // embedded ZIP/XLSX payloads (e.g., word/embeddings/*.xlsx) inside it!
        if (actualLfhOff + 30 <= rawBytes.length && readU32(view, actualLfhOff) === SIG_LFH) {
          const lNameLen = readU16(view, actualLfhOff + 26);
          const lExtraLen = readU16(view, actualLfhOff + 28);
          const spanEnd = Math.min(rawBytes.length, actualLfhOff + 30 + lNameLen + lExtraLen + compSize);
          cdRanges.push([actualLfhOff, spanEnd]);
        }
        parsed++;
        pos += 46 + nameLen + extraLen + entryCommentLen;
      }

      if (parsed > 0) {
        cdValid = true;
        cdComplete = parsed >= cdCount;
        if (parsed < cdCount) {
          pushDiag(
            "error",
            "PKZIP §4.3.16",
            "<archive>",
            `EOCD declared ${cdCount} entries, but only ${parsed} valid Central Directory headers were readable.`,
            "Cross-scanning Local File Headers to recover any missing entries.",
          );
        }
      }
    } else {
      pushDiag(
        "critical",
        "PKZIP §4.3.12",
        "<archive>",
        `Central Directory offset (${cdOffset}) does not point to a valid Central Directory signature.`,
        "Activated raw Local File Header carving to salvage archive entries.",
      );
    }
  } else {
    pushDiag(
      "critical",
      "PKZIP §4.3.16",
      "<archive>",
      "End of Central Directory (EOCD) record is missing or truncated.",
      "Activated raw Local File Header carving to salvage all recoverable ZIP entries and rebuild EOCD/CD.",
    );
  }

  // 2. Carve Local File Headers ONLY when Central Directory is missing/corrupted/incomplete,
  //    or when unindexed bytes exist outside already-validated CD entry payload spans
  //    (so embedded .xlsx/.zip parts in word/embeddings/ are NEVER mistaken for outer DOCX entries!).
  let cdCoveredBytes = 0;
  for (let r = 0; r < cdRanges.length; r++) {
    cdCoveredBytes += cdRanges[r][1] - cdRanges[r][0];
  }
  const cdAndEocdOverhead =
    eocdOff >= 0
      ? (rawBytes.length - eocdOff) + readU32(view, eocdOff + 12) + candidates.length * 24
      : 0;
  const unindexedBytes = rawBytes.length - baseOffset - cdCoveredBytes - cdAndEocdOverhead;
  const hasUnindexedGap =
    !cdValid ||
    !cdComplete ||
    (eocdOff >= 0 && cdRanges.length > 0 && unindexedBytes > 65536);

  if (hasUnindexedGap) {
    const carved = carveLocalFileHeaders(rawBytes, view);
    const isInsideCdPayload = (off: number): boolean => {
      for (let r = 0; r < cdRanges.length; r++) {
        if (off > cdRanges[r][0] && off < cdRanges[r][1]) return true;
      }
      return false;
    };
    if (!cdValid) {
      for (const c of carved) {
        const { issues } = sanitizeZipPath(c.originalName);
        if (issues.length > 0) {
          pushDiag("warning", "OPC §9.1 / PKZIP", c.originalName, issues.join("; "), `Normalized carved entry path to '${c.name}'.`);
        }
        candidates.push(c);
      }
    } else {
      for (const c of carved) {
        if (!seenOffsets.has(c.lfhOffset) && !isInsideCdPayload(c.lfhOffset)) {
          pushDiag(
            "warning",
            "PKZIP §4.3.7",
            c.name,
            `Found orphaned Local File Header at offset ${c.lfhOffset} missing from Central Directory.`,
            "Salvaged orphaned entry and re-indexed it in rebuilt Central Directory.",
          );
          candidates.push(c);
        }
      }
    }
  }

  // 3. Extract, inflate, and verify CRC-32 for every candidate
  const entries = new Map<string, ZipEntryInfo>();

  for (const cand of candidates) {
    if (!cand.name || cand.name.endsWith("/")) continue;

    if (cand.lfhOffset + 30 > rawBytes.length || readU32(view, cand.lfhOffset) !== SIG_LFH) {
      pushDiag(
        "error",
        "PKZIP §4.3.7",
        cand.name,
        `Local File Header at offset ${cand.lfhOffset} is missing or corrupted.`,
        "Skipped unreadable entry header.",
        false,
      );
      continue;
    }

    const lfhMethod = readU16(view, cand.lfhOffset + 8);
    const lfhCrc = readU32(view, cand.lfhOffset + 14);
    const lfhCompSize = readU32(view, cand.lfhOffset + 18);
    const lfhNameLen = readU16(view, cand.lfhOffset + 26);
    const lfhExtraLen = readU16(view, cand.lfhOffset + 28);
    const dataStart = cand.lfhOffset + 30 + lfhNameLen + lfhExtraLen;

    const method = cand.source === "central-directory" ? cand.method : lfhMethod;
    let compSize =
      cand.source === "central-directory"
        ? (cand.compressedSize > 0 || cand.uncompressedSize === 0 ? cand.compressedSize : lfhCompSize)
        : (cand.compressedSize || lfhCompSize);

    // Cross-check CD vs LFH filename mismatch
    const lfhName = decodeUtf8(rawBytes.subarray(cand.lfhOffset + 30, cand.lfhOffset + 30 + lfhNameLen));
    const normLfhName = sanitizeZipPath(lfhName).name;
    if (cand.source === "central-directory" && normLfhName && normLfhName !== cand.name) {
      pushDiag(
        "warning",
        "PKZIP §4.3.7",
        cand.name,
        `Central Directory filename ('${cand.name}') disagrees with Local File Header filename ('${normLfhName}').`,
        `Canonicalized both headers to '${cand.name}'.`,
      );
    }

    if (dataStart > rawBytes.length) {
      pushDiag("error", "PKZIP §4.3.7", cand.name, "Entry data offset exceeds archive length.", "Dropped truncated empty entry.", false);
      continue;
    }

    let truncatedSlice = false;
    if (dataStart + compSize > rawBytes.length) {
      truncatedSlice = true;
      compSize = Math.max(0, rawBytes.length - dataStart);
      pushDiag(
        "error",
        "PKZIP §4.3.8",
        cand.name,
        `Compressed payload extends past EOF (expected ${cand.compressedSize} bytes, available ${compSize}).`,
        "Attempting partial stream salvage.",
      );
    }

    const compSlice = rawBytes.subarray(dataStart, dataStart + compSize);
    let data: Uint8Array;
    let corrupted = truncatedSlice;

    if (method === 0) {
      data = new Uint8Array(compSlice);
    } else if (method === 8) {
      const inflated = await inflateRaw(compSlice);
      data = inflated.data;
      if (inflated.salvaged) {
        corrupted = true;
        pushDiag(
          "error",
          "RFC 1951 / PKZIP",
          cand.name,
          `Deflate stream was truncated or malformed; salvaged ${data.length} decompressed bytes.`,
          "Recovered partial decompressed stream for downstream XML tag-balancing repair.",
        );
      }
    } else {
      pushDiag(
        "critical",
        "PKZIP §4.4.5",
        cand.name,
        `Unsupported compression method ${method} (only Store=0 and Deflate=8 are valid in OOXML OPC).`,
        "Could not decompress entry.",
        false,
      );
      continue;
    }

    const expectedCrc = cand.crc32 || lfhCrc;
    const actualCrc = crc32(data);
    if (expectedCrc !== 0 && actualCrc !== expectedCrc) {
      corrupted = true;
      pushDiag(
        "error",
        "PKZIP §4.4.7",
        cand.name,
        `CRC-32 mismatch: header recorded 0x${expectedCrc.toString(16).padStart(8, "0")}, computed 0x${actualCrc.toString(16).padStart(8, "0")}.`,
        "Recomputed canonical CRC-32 from recovered payload.",
      );
    }

    if (cand.uncompressedSize > 0 && data.length !== cand.uncompressedSize) {
      pushDiag(
        "warning",
        "PKZIP §4.4.9",
        cand.name,
        `Uncompressed size mismatch: header declared ${cand.uncompressedSize} bytes, actual ${data.length} bytes.`,
        "Updated header sizes during canonical ZIP repack.",
      );
    }

    const info: ZipEntryInfo = {
      name: cand.name,
      originalName: cand.originalName,
      method,
      crc32: expectedCrc,
      computedCrc32: actualCrc,
      compressedSize: compSize,
      uncompressedSize: data.length,
      data,
      source: cand.source,
      corrupted,
      rawCompressed: !corrupted && (method === 0 || method === 8) ? compSlice : undefined,
      rawFlags: cand.flags & ~0x0008,
      rawDosTime: cand.dosTime,
      rawDosDate: cand.dosDate,
      originalIndex: entries.size,
    };

    if (entries.has(cand.name)) {
      const prev = entries.get(cand.name)!;
      // Prefer non-corrupted, larger/valid entry
      const keepNew = (prev.corrupted && !info.corrupted) || (!info.corrupted && info.data.length >= prev.data.length);
      pushDiag(
        "warning",
        "OPC §9.1 / PKZIP",
        cand.name,
        `Duplicate ZIP entry '${cand.name}' detected in archive.`,
        keepNew ? "Kept later/valid entry and removed duplicate." : "Kept earlier valid entry and discarded duplicate.",
      );
      if (keepNew) {
        entries.set(cand.name, info);
      }
    } else {
      entries.set(cand.name, info);
    }
  }

  return entries;
}

// ============================================================================
// Canonical PKZIP Writer (ECMA-376 Part 2 / APPNOTE Compliant)
// ============================================================================

const ALREADY_COMPRESSED_EXTS = new Set([
  ".jpg", ".jpeg", ".png", ".gif", ".webp", ".heic", ".zip", ".gz", ".pdf", ".docx", ".xlsx", ".pptx", ".mp4", ".mp3", ".woff2",
]);

function isAlreadyCompressed(name: string): boolean {
  const dot = name.lastIndexOf(".");
  if (dot < 0) return false;
  return ALREADY_COMPRESSED_EXTS.has(name.slice(dot).toLowerCase());
}

function dosDateTime(date = new Date()): { dosTime: number; dosDate: number } {
  const year = Math.max(1980, date.getFullYear());
  const dosTime =
    ((date.getHours() & 0x1f) << 11) |
    ((date.getMinutes() & 0x3f) << 5) |
    ((date.getSeconds() >> 1) & 0x1f);
  const dosDate =
    (((year - 1980) & 0x7f) << 9) |
    (((date.getMonth() + 1) & 0x0f) << 5) |
    (date.getDate() & 0x1f);
  return { dosTime, dosDate };
}

export async function buildCanonicalZip(
  entries: Map<string, Uint8Array>,
  preserveMeta?: Map<string, ZipEntryInfo>,
  dirtyNames?: ReadonlySet<string>,
): Promise<Uint8Array> {
  // Preserve original Word ZIP entry order when surgically patching, else deterministic OPC order
  const names = Array.from(entries.keys()).sort((a, b) => {
    if (preserveMeta) {
      const ia = preserveMeta.get(a)?.originalIndex;
      const ib = preserveMeta.get(b)?.originalIndex;
      if (ia !== undefined && ib !== undefined) return ia - ib;
      if (ia !== undefined) return -1;
      if (ib !== undefined) return 1;
    }
    if (a === "[Content_Types].xml") return -1;
    if (b === "[Content_Types].xml") return 1;
    if (a === "_rels/.rels") return -1;
    if (b === "_rels/.rels") return 1;
    return a.localeCompare(b);
  });

  const { dosTime: nowDosTime, dosDate: nowDosDate } = dosDateTime();

  interface PreparedEntry {
    nameBytes: Uint8Array;
    flags: number;
    method: number;
    dosTime: number;
    dosDate: number;
    crc: number;
    comp: Uint8Array;
    uncompSize: number;
    offset: number;
  }

  const prepared: PreparedEntry[] = [];
  let localTotal = 0;
  let cdTotal = 0;

  for (const name of names) {
    const raw = entries.get(name)!;
    const nameBytes = encodeUtf8(name);
    let hasNonAscii = false;
    for (let i = 0; i < nameBytes.length; i++) {
      if (nameBytes[i] >= 0x80) {
        hasNonAscii = true;
        break;
      }
    }

    // Surgical zero-recompression path: if this entry was NOT modified and its original compressed
    // stream is intact, copy its exact original bytes, compression method, flags, CRC, and timestamps!
    const orig = preserveMeta && (!dirtyNames || !dirtyNames.has(name)) ? preserveMeta.get(name) : undefined;
    if (
      orig &&
      !orig.corrupted &&
      orig.rawCompressed &&
      orig.data === raw &&
      (orig.method === 0 || orig.method === 8)
    ) {
      const origFlags = ((orig.rawFlags ?? 0) & ~0x0008) | (hasNonAscii ? 0x0800 : 0);
      prepared.push({
        nameBytes,
        flags: origFlags,
        method: orig.method,
        dosTime: orig.rawDosTime ?? nowDosTime,
        dosDate: orig.rawDosDate ?? nowDosDate,
        crc: orig.computedCrc32,
        comp: orig.rawCompressed,
        uncompSize: raw.length,
        offset: localTotal,
      });
      localTotal += 30 + nameBytes.length + orig.rawCompressed.length;
      cdTotal += 46 + nameBytes.length;
      continue;
    }

    const flags = hasNonAscii ? 0x0800 : 0x0000;
    const crc = crc32(raw);

    let method = 0;
    let comp = raw;
    if (raw.length > 32 && !isAlreadyCompressed(name)) {
      const deflated = await deflateRaw(raw);
      if (deflated && deflated.length < raw.length) {
        method = 8;
        comp = deflated;
      }
    }

    prepared.push({
      nameBytes,
      flags,
      method,
      dosTime: orig?.rawDosTime ?? nowDosTime,
      dosDate: orig?.rawDosDate ?? nowDosDate,
      crc,
      comp,
      uncompSize: raw.length,
      offset: localTotal,
    });

    localTotal += 30 + nameBytes.length + comp.length;
    cdTotal += 46 + nameBytes.length;
  }

  const totalSize = localTotal + cdTotal + 22;
  const out = new Uint8Array(totalSize);
  const view = new DataView(out.buffer);
  let pos = 0;

  // Write Local File Headers + Payloads
  for (const e of prepared) {
    view.setUint32(pos, SIG_LFH, true);
    view.setUint16(pos + 4, 20, true); // version needed 2.0
    view.setUint16(pos + 6, e.flags, true);
    view.setUint16(pos + 8, e.method, true);
    view.setUint16(pos + 10, e.dosTime, true);
    view.setUint16(pos + 12, e.dosDate, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.comp.length, true);
    view.setUint32(pos + 22, e.uncompSize, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true);
    out.set(e.nameBytes, pos + 30);
    out.set(e.comp, pos + 30 + e.nameBytes.length);
    pos += 30 + e.nameBytes.length + e.comp.length;
  }

  // Write Central Directory
  const cdOffset = pos;
  for (const e of prepared) {
    view.setUint32(pos, SIG_CDH, true);
    view.setUint16(pos + 4, 20, true); // version made by
    view.setUint16(pos + 6, 20, true); // version needed
    view.setUint16(pos + 8, e.flags, true);
    view.setUint16(pos + 10, e.method, true);
    view.setUint16(pos + 12, e.dosTime, true);
    view.setUint16(pos + 14, e.dosDate, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.comp.length, true);
    view.setUint32(pos + 24, e.uncompSize, true);
    view.setUint16(pos + 28, e.nameBytes.length, true);
    view.setUint16(pos + 30, 0, true); // extra
    view.setUint16(pos + 32, 0, true); // comment
    view.setUint16(pos + 34, 0, true); // disk start
    view.setUint16(pos + 36, 0, true); // internal attrs
    view.setUint32(pos + 38, 0, true); // external attrs
    view.setUint32(pos + 42, e.offset, true);
    out.set(e.nameBytes, pos + 46);
    pos += 46 + e.nameBytes.length;
  }

  // Write EOCD
  view.setUint32(pos, SIG_EOCD, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, prepared.length, true);
  view.setUint16(pos + 10, prepared.length, true);
  view.setUint32(pos + 12, cdTotal, true);
  view.setUint32(pos + 16, cdOffset, true);
  view.setUint16(pos + 20, 0, true);

  return out;
}
