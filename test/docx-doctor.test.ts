import { describe, expect, test } from "bun:test";
import { diagnoseAndRepairDocx } from "../src/engine";
import { buildTortureCorruptDocx, buildTruncatedZipDocx } from "../src/samples";
import { buildCanonicalZip, decodeUtf8, encodeUtf8 } from "../src/zip";

describe("docx-doctor forensic repair & export suite", () => {
  test("repairs full 20+ fault torture-test .docx autonomously and achieves idempotence", async () => {
    const corrupt = await buildTortureCorruptDocx();
    const res = await diagnoseAndRepairDocx(corrupt, "torture.docx");

    expect(res.stats.repairedCount).toBeGreaterThanOrEqual(20);
    expect(res.stats.unrepairedCount).toBe(0);
    expect(res.stats.pageCount).toBeGreaterThanOrEqual(2);
    expect(res.stats.tableCount).toBe(1);
    expect(res.stats.bookmarkCount).toBeGreaterThanOrEqual(3); // sec_overview, sec_metrics, + auto-created on Verification Results heading!
    expect(res.stats.hyperlinkCount).toBeGreaterThanOrEqual(5);
    expect(res.stats.crossRefCount).toBeGreaterThanOrEqual(3);

    // Verify stale Error! text is completely eliminated from repaired document.xml and rendered HTML
    const docXml = res.repairedXml.get("word/document.xml")!;
    expect(docXml).not.toContain("Error! Reference source not found");
    expect(docXml).not.toContain("Error! Bookmark not defined");
    expect(docXml).toContain("2. Forensic Metrics Table");
    expect(res.renderedHtml).toContain("fm-pilcrow");
    expect(res.renderedHtml).toContain("fm-sp");
    expect(res.renderedHtml).toContain("fm-tab");
    expect(res.renderedHtml).toContain("fm-page-break");
    expect(res.renderedHtml).toContain('href="https://ecma-international.org/publications-and-standards/standards/ecma-376/"');
    expect(res.renderedHtml).toContain('href="https://example.org/ooxml%20spec/repair%20guide%20%5Bv2%5D.html"');
    expect(res.renderedHtml).toContain('href="https://github.com/yujieteo"');
    expect(res.renderedHtml).toContain('href="#bm-sec_metrics"');

    // Verify native PDF structure: header, links, internal GoTo destinations, outlines, images, multi-page
    const pdfStr = decodeUtf8(res.fixedPdfBytes);
    expect(pdfStr.startsWith("%PDF-1.7")).toBe(true);
    expect(pdfStr).toContain("/Subtype /Link");
    expect(pdfStr).toContain("/S /URI");
    expect(pdfStr).toContain("https://ecma-international.org/publications-and-standards/standards/ecma-376/");
    expect(pdfStr).toContain("https://github.com/yujieteo");
    expect(pdfStr).toContain("/Dest [");
    expect(pdfStr).toContain("/Type /Outlines");
    expect(pdfStr).toContain("/Subtype /Image");
    expect(pdfStr).toContain("%%EOF");

    // CRITICAL IDEMPOTENCE TEST: re-running on the repaired .docx must find ZERO critical/error/warning issues!
    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "torture-fixed.docx");
    const nonInfo = round2.diagnostics.filter((d) => d.severity !== "info");
    if (nonInfo.length > 0) {
      console.error("Residual diagnostics on round 2:", nonInfo);
    }
    expect(nonInfo.length).toBe(0);
  });

  test("salvages truncated ZIP with completely missing Central Directory and EOCD", async () => {
    const truncated = await buildTruncatedZipDocx();
    const res = await diagnoseAndRepairDocx(truncated, "truncated.docx");

    expect(res.diagnostics.some((d) => d.layer === "zip" && d.message.includes("EOCD"))).toBe(true);
    expect(res.repairedXml.has("word/document.xml")).toBe(true);
    expect(res.repairedXml.has("[Content_Types].xml")).toBe(true);

    // Re-running on fixed .docx must have zero ZIP/XML/OPC/WML errors!
    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "truncated-fixed.docx");
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("handles prepended junk bytes, backslash ZIP paths, bad CRC, missing Content_Types & root rels", async () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Recovered from broken archive with no Content_Types or _rels/.rels!</w:t></w:r></w:p>
  </w:body>
</w:document>`;

    // Build zip with Windows backslash path & missing [Content_Types].xml and _rels/.rels
    const rawZip = await buildCanonicalZip(new Map([["word\\document.xml", encodeUtf8(docXml)]]));
    // Corrupt CRC byte inside LFH (offset 14) and prepend 16 junk bytes
    const mangled = new Uint8Array(rawZip.length + 16);
    mangled.set(encodeUtf8("JUNKHEADER123456"), 0);
    mangled.set(rawZip, 16);
    mangled[16 + 14] ^= 0xff; // flip CRC byte in LFH

    const res = await diagnoseAndRepairDocx(mangled, "mangled.docx");
    expect(res.diagnostics.some((d) => d.layer === "zip" && d.message.includes("prepended"))).toBe(true);
    expect(res.diagnostics.some((d) => d.layer === "opc" && d.part === "[Content_Types].xml")).toBe(true);
    expect(res.diagnostics.some((d) => d.layer === "opc" && d.part === "_rels/.rels")).toBe(true);
    expect(res.repairedXml.get("word/document.xml")).toContain("Recovered from broken archive");

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "mangled-fixed.docx");
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("recovers truncated XML stream mid-paragraph and misplaced mid-body sectPr", async () => {
    // Document literally cut off mid-sentence with no closing tags + mid-body sectPr!
    const truncatedDoc = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>First section paragraph.</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
    <w:p><w:r><w:t>Second section cut off mid-write without closing`;

    const zip = await buildCanonicalZip(new Map([["word/document.xml", encodeUtf8(truncatedDoc)]]));
    const res = await diagnoseAndRepairDocx(zip, "truncated-xml.docx");

    expect(res.diagnostics.some((d) => d.layer === "xml" && d.message.includes("unclosed element"))).toBe(true);
    expect(res.diagnostics.some((d) => d.layer === "wml" && d.message.includes("sectPr"))).toBe(true);
    const fixedXml = res.repairedXml.get("word/document.xml")!;
    expect(fixedXml).toContain("Second section cut off mid-write without closing");
    expect(fixedXml.trim().endsWith("</w:document>")).toBe(true);

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "truncated-xml-fixed.docx");
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("repairs settings.xml dangling attachedTemplate, duplicate footnote IDs, txbxContent, tracked changes, and emits PDF Named Dests", async () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:bookmarkStart w:id="0" w:name="ch1"/>
      <w:r><w:t>Chapter 1</w:t></w:r>
      <w:bookmarkEnd w:id="0"/>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:bookmarkStart w:id="1" w:name="ch1_1"/>
      <w:r><w:t>Section 1.1</w:t></w:r>
      <w:bookmarkEnd w:id="1"/>
    </w:p>
    <w:p>
      <w:ins w:author="Tester"><w:r><w:t>Inserted tracked text</w:t></w:r></w:ins>
      <w:r><w:txbxContent><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:txbxContent></w:r>
    </w:p>
  </w:body>
</w:document>`;
    const badSettings = `<?xml version="1.0" encoding="UTF-8"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:attachedTemplate r:id="rIdBroken"/>
</w:settings>`;
    const badFootnotes = `<?xml version="1.0" encoding="UTF-8"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>Note 1</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="1"><w:p><w:r><w:t>Duplicate Note 1</w:t></w:r></w:p></w:footnote>
</w:footnotes>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/settings.xml", encodeUtf8(badSettings)],
        ["word/footnotes.xml", encodeUtf8(badFootnotes)],
      ]),
    );
    const res = await diagnoseAndRepairDocx(zip, "advanced-edge.docx");

    expect(res.diagnostics.some((d) => d.part === "word/settings.xml" && d.message.includes("attachedTemplate"))).toBe(true);
    expect(res.diagnostics.some((d) => d.part === "word/footnotes.xml" && d.message.includes("Duplicate"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("txbxContent"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("Tracked change"))).toBe(true);

    const pdfStr = decodeUtf8(res.fixedPdfBytes);
    expect(pdfStr).toContain("/Names ");
    expect(pdfStr).toContain("/Dests ");
    expect(pdfStr).toContain("(ch1)");
    expect(pdfStr).toContain("(ch1_1)");

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "advanced-edge-fixed.docx");
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });
});
