import type { Diagnostic, PackageStats, RepairMode, RepairOptions, RepairResult, Severity } from "./types";
import { buildDocModel } from "./model";
import { repairOpcPackage, serializeContentTypes, serializeRels } from "./opc";
import { generateNativePdf } from "./pdf";
import { buildStandaloneDocumentHtml, renderDocModelToHtml } from "./renderer";
import { repairWordprocessingML } from "./wml-repair";
import { findAll, getAttr, getTextContent, localName, makeText, serializeXml } from "./xml";
import { buildCanonicalZip, encodeUtf8, parseAndSalvageZip } from "./zip";

export async function diagnoseAndRepairDocx(
  inputBytes: Uint8Array,
  filename = "document.docx",
  options: RepairOptions = {},
): Promise<RepairResult> {
  const mode: RepairMode = options.mode ?? "critical";
  const t0 = typeof performance !== "undefined" ? performance.now() : Date.now();
  const diagnostics: Diagnostic[] = [];

  // Stage 1: Binary PKZIP forensics & salvage
  const zipEntries = await parseAndSalvageZip(inputBytes, diagnostics);
  const entries = new Map<string, Uint8Array>();
  for (const [name, info] of zipEntries.entries()) {
    entries.set(name, info.data);
  }

  // Stage 2 & 3: Raw XML lexical sanitization/tag-balancing + OPC graph repair
  const opc = repairOpcPackage(entries, diagnostics, mode);

  // Stage 4: WordprocessingML semantic, schema, table, DrawingML, bookmark, hyperlink & cross-ref repair
  const wml = repairWordprocessingML(opc, entries, diagnostics, mode);

  // Stage 5: Build resolved Document Model & Native Vector PDF (two-pass computes exact page numbers!)
  const model = buildDocModel(opc, entries, wml.bookmarks, wml.headingAnchors, wml.mediaInfo);
  const pdfResult = await generateNativePdf(model);

  // Stamp computed PAGEREF page numbers back into document.xml ONLY in Full Repair mode
  // (in Critical-Only mode, never overwrite Word's cached pagination or dirty word/document.xml!)
  const mainDoc = opc.xmlDocs.get(opc.mainDocumentPath);
  if (mode === "full" && mainDoc && pdfResult.bookmarkPages.size > 0) {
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
    // Also update complex PAGEREF fields (including nested inside <w:hyperlink> in TOCs!)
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

  // Stage 6: Serialize ONLY repaired/mutated XML parts; preserve untouched valid XML/.rels parts BYTE-FOR-BYTE!
  const repairedXml = new Map<string, string>();
  const finalEntries = new Map<string, Uint8Array>();

  // Copy non-XML entries (media, embedded workbooks, fonts, bins, etc.) verbatim
  for (const [name, data] of entries.entries()) {
    if (!name.toLowerCase().endsWith(".xml") && !name.toLowerCase().endsWith(".rels")) {
      finalEntries.set(name, data);
    }
  }

  // XML parts (except [Content_Types].xml & .rels): byte-for-byte preservation when untouched!
  for (const [name, root] of opc.xmlDocs.entries()) {
    if (name === "[Content_Types].xml" || name.toLowerCase().endsWith(".rels")) continue;
    const origBytes = entries.get(name);
    if (!opc.dirtyParts.has(name) && origBytes) {
      finalEntries.set(name, origBytes);
      repairedXml.set(name, opc.originalXml.get(name) ?? "");
    } else {
      const xmlStr = serializeXml(root, true);
      repairedXml.set(name, xmlStr);
      finalEntries.set(name, encodeUtf8(xmlStr));
    }
  }

  // .rels parts: byte-for-byte preservation when untouched!
  for (const [rPath, list] of opc.rels.entries()) {
    const origBytes = entries.get(rPath);
    if (!opc.dirtyParts.has(rPath) && origBytes) {
      finalEntries.set(rPath, origBytes);
      repairedXml.set(rPath, opc.originalXml.get(rPath) ?? "");
    } else if (list.length > 0 || rPath === "_rels/.rels") {
      const xmlStr = serializeRels(list);
      repairedXml.set(rPath, xmlStr);
      finalEntries.set(rPath, encodeUtf8(xmlStr));
    }
  }

  // [Content_Types].xml: byte-for-byte preservation when untouched!
  const origCtBytes = entries.get("[Content_Types].xml");
  if (!opc.dirtyParts.has("[Content_Types].xml") && origCtBytes) {
    finalEntries.set("[Content_Types].xml", origCtBytes);
    repairedXml.set("[Content_Types].xml", opc.originalXml.get("[Content_Types].xml") ?? "");
  } else {
    const ctXml = serializeContentTypes(opc.contentTypes);
    repairedXml.set("[Content_Types].xml", ctXml);
    finalEntries.set("[Content_Types].xml", encodeUtf8(ctXml));
  }

  const fixedDocxBytes = await buildCanonicalZip(finalEntries);

  // Render high-fidelity HTML with exact computed PAGEREF / NUMPAGES numbers
  const renderedHtml = renderDocModelToHtml(model, {
    bookmarkPages: pdfResult.bookmarkPages,
    totalPages: pdfResult.pageCount,
  });
  const standaloneHtml = buildStandaloneDocumentHtml(model.metadata.title || filename, renderedHtml);

  // Record PDF export summary diagnostic (info)
  diagnostics.push({
    id: "PDF-001",
    severity: "info",
    layer: "pdf",
    rule: "ISO 32000-1 (PDF 1.7)",
    part: filename.replace(/\.docx$/i, "") + ".pdf",
    message: `Generated native vector PDF (${pdfResult.pageCount} page(s), ${pdfResult.externalLinkCount} external URI link(s), ${pdfResult.internalLinkCount} internal GoTo cross-ref link(s), ${pdfResult.outlineCount} PDF outline bookmark(s)).`,
    fixApplied: "Built selectable text streams, live /Annot /Link dictionaries, and /Outlines tree.",
    repaired: true,
  });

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
    repairedPdfBytes: pdfResult.pdfBytes.length,
    entryCount: finalEntries.size,
    xmlPartCount,
    mediaCount,
    paragraphCount: model.paragraphCount,
    tableCount: model.tableCount,
    bookmarkCount: wml.bookmarks.length,
    hyperlinkCount: wml.hyperlinks.length,
    crossRefCount: wml.crossRefs.length,
    footnoteCount: model.footnotes.length + model.endnotes.length,
    commentCount: model.comments.length,
    pageCount: pdfResult.pageCount,
    diagnosticsBySeverity: bySeverity,
    repairedCount,
    unrepairedCount,
    elapsedMs: Math.max(1, Math.round(t1 - t0)),
  };

  return {
    filename,
    mode,
    diagnostics,
    bookmarks: wml.bookmarks,
    hyperlinks: wml.hyperlinks,
    crossRefs: wml.crossRefs,
    stats,
    fixedDocxBytes,
    fixedPdfBytes: pdfResult.pdfBytes,
    renderedHtml,
    standaloneHtml,
    packageEntries: finalEntries,
    originalXml: opc.originalXml,
    repairedXml,
    rels: opc.rels,
    outline: model.outline,
  };
}
