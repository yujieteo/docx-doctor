import type { Diagnostic, PackageStats, RepairMode, RepairOptions, RepairResult, Severity } from "./types";
import { buildDocModel } from "./model";
import { isRepairEnabled, repairOpcPackage, serializeContentTypes, serializeRels, type RepairFilter } from "./opc";
import { generateNativePdf } from "./pdf";
import { buildStandaloneDocumentHtml, renderDocModelToHtml } from "./renderer";
import { repairWordprocessingML } from "./wml-repair";
import { findAll, getAttr, getTextContent, localName, makeText, serializeXml } from "./xml";
import { buildCanonicalZip, encodeUtf8, parseAndSalvageZip } from "./zip";

function toIdSet(ids?: ReadonlySet<string> | string[]): ReadonlySet<string> | undefined {
  if (!ids) return undefined;
  return ids instanceof Set ? ids : new Set(ids);
}

function sameOptionalSet(a?: ReadonlySet<string>, b?: ReadonlySet<string>): boolean {
  if (a === b) return true;
  if (!a || !b || a.size !== b.size) return false;
  for (const id of a) {
    if (!b.has(id)) return false;
  }
  return true;
}

async function runCoreStages(inputBytes: Uint8Array, filter: RepairFilter) {
  const diagnostics: Diagnostic[] = [];
  const zipEntries = await parseAndSalvageZip(inputBytes, diagnostics);
  // Gate ZIP diagnostics consistently through isRepairEnabled (respects Critical-Only AND custom checkbox selection!)
  for (const d of diagnostics) {
    if (d.layer === "zip") {
      d.selectable = d.repaired && d.severity !== "info";
      if (d.selectable) {
        d.repaired = isRepairEnabled(filter, d.id, d.severity);
        if (!d.repaired && !d.fixApplied.startsWith("Skipped")) {
          d.fixApplied = `Skipped (unchecked) — would apply: ${d.fixApplied}`;
        }
      } else {
        d.repaired = false;
      }
    }
  }
  const entries = new Map<string, Uint8Array>();
  for (const [name, info] of zipEntries.entries()) {
    entries.set(name, info.data);
  }
  const opc = repairOpcPackage(entries, diagnostics, filter);
  const wml = repairWordprocessingML(opc, entries, diagnostics, filter);
  return { diagnostics, entries, zipEntries, opc, wml };
}

export async function diagnoseAndRepairDocx(
  inputBytes: Uint8Array,
  filename = "document.docx",
  options: RepairOptions = {},
): Promise<RepairResult> {
  const mode: RepairMode = options.mode ?? "critical";
  const docxIds = toIdSet(options.docxRepairIds);
  const pdfIds = toIdSet(options.pdfRepairIds) ?? docxIds;
  const docxFilter: RepairFilter = { mode, enabledIds: docxIds };
  const pdfFilter: RepairFilter = { mode, enabledIds: pdfIds };
  const sameFilters = sameOptionalSet(docxIds, pdfIds);

  const t0 = typeof performance !== "undefined" ? performance.now() : Date.now();

  // Pass A: Build .docx package with docxFilter
  const passA = await runCoreStages(inputBytes, docxFilter);
  const { opc, wml, entries, zipEntries, diagnostics } = passA;

  const reusePdf = options.reusePdfFrom;

  // Pass B + Stage 5: Reuse existing PDF & HTML when only .docx checkboxes changed (instant on 35MB+ docs!)
  let passB = passA;
  let pdfBytes: Uint8Array;
  let renderedHtml: string;
  let standaloneHtml: string;
  let outline: RepairResult["outline"];
  let pageCount: number;
  let paragraphCount: number;
  let tableCount: number;
  let footnoteCount: number;
  let commentCount: number;
  let pdfSummaryDiag: Diagnostic;

  if (reusePdf) {
    pdfBytes = reusePdf.fixedPdfBytes;
    renderedHtml = reusePdf.renderedHtml;
    standaloneHtml = reusePdf.standaloneHtml;
    outline = reusePdf.outline;
    pageCount = reusePdf.stats.pageCount;
    paragraphCount = reusePdf.stats.paragraphCount;
    tableCount = reusePdf.stats.tableCount;
    footnoteCount = reusePdf.stats.footnoteCount;
    commentCount = reusePdf.stats.commentCount;
    pdfSummaryDiag =
      reusePdf.diagnostics.find((d) => d.id === "PDF-001") ?? {
        id: "PDF-001",
        severity: "info",
        layer: "pdf",
        rule: "ISO 32000-1 (PDF 1.7)",
        part: filename.replace(/\.docx$/i, "") + ".pdf",
        message: `Generated native vector PDF (${pageCount} page(s)).`,
        fixApplied: "Reused existing PDF build.",
        repaired: true,
        selectable: false,
        appliedToDocx: false,
        appliedToPdf: true,
      };
  } else {
    passB = sameFilters ? passA : await runCoreStages(inputBytes, pdfFilter);
    const model = buildDocModel(passB.opc, passB.entries, passB.wml.bookmarks, passB.wml.headingAnchors, passB.wml.mediaInfo);
    const pdfResult = await generateNativePdf(model);
    pdfBytes = pdfResult.pdfBytes;
    pageCount = pdfResult.pageCount;
    paragraphCount = model.paragraphCount;
    tableCount = model.tableCount;
    footnoteCount = model.footnotes.length + model.endnotes.length;
    commentCount = model.comments.length;
    outline = model.outline;

    // Stamp computed PAGEREF page numbers back into document.xml ONLY in Full Repair mode with no custom restriction
    const mainDoc = opc.xmlDocs.get(opc.mainDocumentPath);
    if (mode === "full" && !docxIds && mainDoc && pdfResult.bookmarkPages.size > 0) {
      for (const fs of findAll(mainDoc, "fldSimple")) {
        const instr = (getAttr(fs, "w:instr") ?? "").trim();
        const m = /^PAGEREF\s+"?([^\s"\\]+)"?/i.exec(instr);
        if (m && pdfResult.bookmarkPages.has(m[1])) {
          const pgStr = String(pdfResult.bookmarkPages.get(m[1])!);
          for (const t of findAll(fs, "t")) {
            if (getTextContent(t).trim() !== pgStr) {
              t.children = [makeText(pgStr)];
              opc.dirtyParts.add(opc.mainDocumentPath);
            }
            break;
          }
        }
      }
      const stampPagerefsInContainer = (container: import("./xml").XmlElement) => {
        let activePagerefTarget: string | null = null;
        let inResult = false;
        for (const ch of container.children) {
          if (ch.kind !== "element") continue;
          const ln = localName(ch.name);
          if (ln === "hyperlink") {
            stampPagerefsInContainer(ch);
            continue;
          }
          if (ln !== "r") continue;
          const fc = findAll(ch, "fldChar")[0];
          if (fc) {
            const ft = getAttr(fc, "w:fldCharType");
            if (ft === "begin") {
              activePagerefTarget = null;
              inResult = false;
            } else if (ft === "separate") {
              inResult = true;
            } else if (ft === "end") {
              activePagerefTarget = null;
              inResult = false;
            }
            continue;
          }
          if (!inResult) {
            for (const it of findAll(ch, "instrText")) {
              const m = /PAGEREF\s+"?([^\s"\\]+)"?/i.exec(getTextContent(it));
              if (m) activePagerefTarget = m[1];
            }
          } else if (activePagerefTarget && pdfResult.bookmarkPages.has(activePagerefTarget)) {
            const tEl = findAll(ch, "t")[0];
            if (tEl) {
              const pgStr = String(pdfResult.bookmarkPages.get(activePagerefTarget)!);
              if (getTextContent(tEl).trim() !== pgStr) {
                tEl.children = [makeText(pgStr)];
                opc.dirtyParts.add(opc.mainDocumentPath);
              }
              activePagerefTarget = null;
            }
          }
        }
      };
      for (const p of findAll(mainDoc, "p")) {
        stampPagerefsInContainer(p);
      }
    }

    renderedHtml = renderDocModelToHtml(model, {
      bookmarkPages: pdfResult.bookmarkPages,
      totalPages: pdfResult.pageCount,
    });
    const firstSec = model.sections[0];
    standaloneHtml = buildStandaloneDocumentHtml(
      model.metadata.title || filename,
      renderedHtml,
      firstSec
        ? {
            widthPt: firstSec.widthPt,
            heightPt: firstSec.heightPt,
            marginTopPt: firstSec.marginTopPt,
            marginRightPt: firstSec.marginRightPt,
            marginBottomPt: firstSec.marginBottomPt,
            marginLeftPt: firstSec.marginLeftPt,
          }
        : undefined,
    );
    pdfSummaryDiag = {
      id: "PDF-001",
      severity: "info",
      layer: "pdf",
      rule: "ISO 32000-1 (PDF 1.7)",
      part: filename.replace(/\.docx$/i, "") + ".pdf",
      message: `Generated native vector PDF (${pdfResult.pageCount} page(s), ${pdfResult.externalLinkCount} external URI link(s), ${pdfResult.internalLinkCount} internal GoTo cross-ref link(s), ${pdfResult.outlineCount} PDF outline bookmark(s)).`,
      fixApplied: "Built selectable text streams, live /Annot /Link dictionaries, and /Outlines tree.",
      repaired: true,
      selectable: false,
      appliedToDocx: false,
      appliedToPdf: true,
    };
  }

  // Stage 6: Lossless assembly — start from EVERY original entry verbatim, and ONLY overwrite parts actually mutated!
  // If user selected 0 .docx repairs (None (0)), UNCONDITIONALLY guarantee 0 modifications and exact original inputBytes!
  const zeroDocxRepairs = docxIds !== undefined && docxIds.size === 0;
  const repairedXml = new Map<string, string>();
  const finalEntries = new Map<string, Uint8Array>(entries);

  if (zeroDocxRepairs) {
    // Preserve every original XML/.rels text verbatim for the XML inspector
    for (const [name, origText] of opc.originalXml.entries()) {
      repairedXml.set(name, origText);
    }
  } else {
    for (const [name, origText] of opc.originalXml.entries()) {
      repairedXml.set(name, origText);
    }

    for (const [name, root] of opc.xmlDocs.entries()) {
      if (name === "[Content_Types].xml" || name.toLowerCase().endsWith(".rels")) continue;
      if (opc.dirtyParts.has(name) || !finalEntries.has(name)) {
        if (opc.dirtyParts.has(name)) {
          const xmlStr = serializeXml(root, true);
          repairedXml.set(name, xmlStr);
          finalEntries.set(name, encodeUtf8(xmlStr));
        }
      }
    }

    for (const [rPath, list] of opc.rels.entries()) {
      if (opc.dirtyParts.has(rPath)) {
        if (list.length > 0 || rPath === "_rels/.rels" || entries.has(rPath)) {
          const xmlStr = serializeRels(list);
          repairedXml.set(rPath, xmlStr);
          finalEntries.set(rPath, encodeUtf8(xmlStr));
        }
      }
    }

    if (opc.dirtyParts.has("[Content_Types].xml")) {
      const ctXml = serializeContentTypes(opc.contentTypes);
      repairedXml.set("[Content_Types].xml", ctXml);
      finalEntries.set("[Content_Types].xml", encodeUtf8(ctXml));
    }
  }

  const modifiedDocxParts = zeroDocxRepairs ? [] : Array.from(opc.dirtyParts).sort();
  const anyZipApplied = zeroDocxRepairs ? false : diagnostics.some((d) => d.layer === "zip" && d.repaired);
  // Zero-modification guarantee: if 0 parts were modified & 0 ZIP fixes applied (or None(0) selected),
  // NEVER re-serialize or repack — return the EXACT original uploaded bytes verbatim!
  // When 1+ parts ARE modified, surgically preserve every untouched entry's raw compressed stream, method, CRC, and order!
  const fixedDocxBytes =
    zeroDocxRepairs || (modifiedDocxParts.length === 0 && !anyZipApplied)
      ? new Uint8Array(inputBytes)
      : await buildCanonicalZip(finalEntries, zipEntries, opc.dirtyParts);

  // Merge appliedToDocx & appliedToPdf flags onto unified diagnostics list
  const pdfDiagById = new Map<string, Diagnostic>();
  const reusedPdfSet = reusePdf ? new Set(reusePdf.appliedPdfIds) : null;
  if (!reusePdf) {
    for (const d of passB.diagnostics) pdfDiagById.set(d.id, d);
  }
  const appliedDocxIds: string[] = [];
  const appliedPdfIds: string[] = [];
  for (const d of diagnostics) {
    const dPdf = pdfDiagById.get(d.id);
    if (d.selectable === undefined) d.selectable = d.severity !== "info";
    if (zeroDocxRepairs) {
      d.repaired = false;
      d.appliedToDocx = false;
      if (d.selectable && !d.fixApplied.startsWith("Skipped") && !d.fixApplied.startsWith("Audit")) {
        d.fixApplied = `Skipped (unchecked) — would apply: ${d.fixApplied}`;
      }
    } else {
      d.appliedToDocx = d.repaired && d.severity !== "info";
    }
    d.appliedToPdf = reusedPdfSet
      ? reusedPdfSet.has(d.id)
      : (dPdf ? dPdf.repaired : d.repaired) && d.severity !== "info";
    if (d.appliedToDocx) appliedDocxIds.push(d.id);
    if (d.appliedToPdf) appliedPdfIds.push(d.id);
  }

  // Record PDF export summary diagnostic (info, not toggleable)
  diagnostics.push(pdfSummaryDiag);

  const bySeverity: Record<Severity, number> = { critical: 0, error: 0, warning: 0, info: 0 };
  let repairedCount = 0;
  let unrepairedCount = 0;
  for (const d of diagnostics) {
    bySeverity[d.severity]++;
    if (d.layer !== "pdf") {
      if (d.repaired) repairedCount++;
      else unrepairedCount++;
    }
  }

  let mediaCount = 0;
  let xmlPartCount = 0;
  for (const k of finalEntries.keys()) {
    if (k.startsWith("word/media/")) mediaCount++;
    if (k.endsWith(".xml") || k.endsWith(".rels")) xmlPartCount++;
  }

  const t1 = typeof performance !== "undefined" ? performance.now() : Date.now();
  const stats: PackageStats = {
    originalBytes: inputBytes.length,
    repairedDocxBytes: fixedDocxBytes.length,
    repairedPdfBytes: pdfBytes.length,
    entryCount: finalEntries.size,
    xmlPartCount,
    mediaCount,
    paragraphCount,
    tableCount,
    bookmarkCount: wml.bookmarks.length,
    hyperlinkCount: wml.hyperlinks.length,
    crossRefCount: wml.crossRefs.length,
    footnoteCount,
    commentCount,
    pageCount,
    diagnosticsBySeverity: bySeverity,
    repairedCount,
    unrepairedCount,
    elapsedMs: Math.max(1, Math.round(t1 - t0)),
  };

  return {
    filename,
    mode,
    diagnostics,
    modifiedDocxParts,
    appliedDocxIds,
    appliedPdfIds,
    bookmarks: wml.bookmarks,
    hyperlinks: wml.hyperlinks,
    crossRefs: wml.crossRefs,
    stats,
    fixedDocxBytes,
    fixedPdfBytes: pdfBytes,
    renderedHtml,
    standaloneHtml,
    packageEntries: finalEntries,
    originalXml: opc.originalXml,
    repairedXml,
    rels: opc.rels,
    outline,
  };
}
