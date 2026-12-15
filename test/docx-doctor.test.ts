import { describe, expect, test } from "bun:test";
import { diagnoseAndRepairDocx } from "../src/engine";
import { buildTortureCorruptDocx, buildTruncatedZipDocx } from "../src/samples";
import { buildCanonicalZip, decodeUtf8, encodeUtf8 } from "../src/zip";

describe("docx-doctor forensic repair & export suite", () => {
  test("repairs full 20+ fault torture-test .docx autonomously and achieves idempotence", async () => {
    const corrupt = await buildTortureCorruptDocx();
    const res = await diagnoseAndRepairDocx(corrupt, "torture.docx", { mode: "full" });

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
    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "torture-fixed.docx", { mode: "full" });
    const nonInfo = round2.diagnostics.filter((d) => d.severity !== "info");
    if (nonInfo.length > 0) {
      console.error("Residual diagnostics on round 2:", nonInfo);
    }
    expect(nonInfo.length).toBe(0);
  });

  test("salvages truncated ZIP with completely missing Central Directory and EOCD", async () => {
    const truncated = await buildTruncatedZipDocx();
    const res = await diagnoseAndRepairDocx(truncated, "truncated.docx", { mode: "full" });

    expect(res.diagnostics.some((d) => d.layer === "zip" && d.message.includes("EOCD"))).toBe(true);
    expect(res.repairedXml.has("word/document.xml")).toBe(true);
    expect(res.repairedXml.has("[Content_Types].xml")).toBe(true);

    // Re-running on fixed .docx must have zero ZIP/XML/OPC/WML errors!
    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "truncated-fixed.docx", { mode: "full" });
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
    const res = await diagnoseAndRepairDocx(zip, "advanced-edge.docx", { mode: "full" });

    expect(res.diagnostics.some((d) => d.part === "word/settings.xml" && d.message.includes("attachedTemplate"))).toBe(true);
    expect(res.diagnostics.some((d) => d.part === "word/footnotes.xml" && d.message.includes("Duplicate"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("txbxContent"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("Tracked change"))).toBe(true);

    const pdfStr = decodeUtf8(res.fixedPdfBytes);
    expect(pdfStr).toContain("/Names ");
    expect(pdfStr).toContain("/Dests ");
    expect(pdfStr).toContain("(ch1)");
    expect(pdfStr).toContain("(ch1_1)");

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "advanced-edge-fixed.docx", { mode: "full" });
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("repairs broken links (typos, bare domains, emails, empty links, HYPERLINK fields) and cross-part/caption/TOC broken references", async () => {
    const docRels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="htps://example.org/docs\\guide.html"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="doi.org/10.1000/test spec"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="help@example.org"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
</Relationships>`;

    const footnotesXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
  <w:footnote w:id="1">
    <w:p>
      <w:r><w:t xml:space="preserve">Cross-part link back to </w:t></w:r>
      <w:hyperlink w:anchor="sec_target"><w:r><w:t>Target Section</w:t></w:r></w:hyperlink>
    </w:p>
  </w:footnote>
</w:footnotes>`;

    // Includes:
    // - Deleted _Toc999 bookmark on Heading1 referenced inside nested Word TOC field
    // - Deleted _Ref888 bookmark on "Figure 1: System Diagram" referenced with stale "Figure 1" / "Error!"
    // - Stale out-of-sync REF on existing bookmark sec_target ("Old Section Name" -> "2. Target Section")
    // - SEQ Figure counter out of sync (says "9" -> repaired to "1")
    // - HYPERLINK field with typo "htp://broken.example.com/a b"
    // - Empty <w:hyperlink r:id="rId3"/> (populates mailto:help@example.org)
    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs></w:pPr>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:hyperlink w:anchor="_Toc999">
        <w:r><w:t>1. System Architecture</w:t></w:r>
        <w:r><w:tab/></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText xml:space="preserve"> PAGEREF _Toc999 \\h </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>Error! Bookmark not defined.</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:hyperlink>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>
    <w:p>
      <w:hyperlink r:id="rId1"><w:r><w:t>Typo Scheme Link</w:t></w:r></w:hyperlink>
      <w:r><w:t xml:space="preserve"> | </w:t></w:r>
      <w:hyperlink r:id="rId2"><w:r><w:t>Bare Domain Link</w:t></w:r></w:hyperlink>
      <w:r><w:t xml:space="preserve"> | </w:t></w:r>
      <w:hyperlink r:id="rId3"/>
      <w:r><w:t xml:space="preserve"> | </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> HYPERLINK "htp://broken.example.com/a b" </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>Field URL</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">See </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF _Ref888 \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>Figure 1</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:t xml:space="preserve"> and </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF sec_target \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>Old Outdated Heading</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:footnoteReference w:id="1"/></w:r>
    </w:p>
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1. System Architecture</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Figure </w:t></w:r>
      <w:fldSimple w:instr="SEQ Figure \\* ARABIC"><w:r><w:t>9</w:t></w:r></w:fldSimple>
      <w:r><w:t>: Pipeline Overview</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:bookmarkStart w:id="5" w:name="sec_target"/>
      <w:r><w:t>2. Target Section</w:t></w:r>
      <w:bookmarkEnd w:id="5"/>
    </w:p>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/footnotes.xml", encodeUtf8(footnotesXml)],
      ]),
    );
    const res = await diagnoseAndRepairDocx(zip, "links-and-refs.docx", { mode: "full" });

    const relsFixed = res.repairedXml.get("word/_rels/document.xml.rels")!;
    expect(relsFixed).toContain('Target="https://example.org/docs/guide.html" TargetMode="External"');
    expect(relsFixed).toContain('Target="https://doi.org/10.1000/test%20spec" TargetMode="External"');
    expect(relsFixed).toContain('Target="mailto:help@example.org" TargetMode="External"');

    const fixedDoc = res.repairedXml.get("word/document.xml")!;
    expect(fixedDoc).toContain('w:name="_Toc999"');
    expect(fixedDoc).toContain('w:name="_Ref888"');
    expect(fixedDoc).toContain("http://broken.example.com/a%20b");
    expect(fixedDoc).toContain('w:instr="SEQ Figure \\* ARABIC"><w:r><w:t xml:space="preserve">1</w:t>');
    // Nested PAGEREF _Toc999 inside TOC hyperlink must be stamped with exact page 2!
    expect(fixedDoc).toContain('PAGEREF _Toc999 \\h </w:instrText></w:r>\n        <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">2</w:t>');
    expect(fixedDoc).toContain("2. Target Section");
    expect(fixedDoc).not.toContain("Old Outdated Heading");
    expect(fixedDoc).not.toContain("Error! Bookmark not defined");

    // Cross-part footnote link must stay valid (not unwrapped!)
    const fnLink = res.hyperlinks.find((h) => h.part === "word/footnotes.xml");
    expect(fnLink?.status).toBe("valid");

    // PDF has both external links and internal GoTo links!
    const pdfStr = decodeUtf8(res.fixedPdfBytes);
    expect(pdfStr).toContain("https://example.org/docs/guide.html");
    expect(pdfStr).toContain("http://broken.example.com/a%20b");
    expect(pdfStr).toContain("mailto:help@example.org");
    expect(pdfStr).toContain("(_Toc999)");
    expect(pdfStr).toContain("(_Ref888)");

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "links-and-refs-fixed.docx", { mode: "full" });
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("handles large 200-row 10-column table, giant >1-page cell, vMerge across page break, hMerge, gridBefore, and nested tables cleanly", async () => {
    const giantText = Array.from({ length: 75 }, (_, i) => `Line ${i + 1}: Long specification text inside a giant table cell that exceeds a full page height and must split cleanly across PDF pages without clipping.`).join(" ");
    const dataRows = Array.from({ length: 180 }, (_, r) =>
      `<w:tr>${Array.from({ length: 10 }, (_, c) => `<w:tc><w:p><w:r><w:t>R${r + 1}C${c + 1}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`,
    ).join("");

    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        ${Array.from({ length: 10 }, (_, c) => `<w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Col ${c + 1}</w:t></w:r></w:p></w:tc>`).join("")}
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:hMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Legacy hMerge spanning 2 cols</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:hMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:gridSpan w:val="8"/></w:tcPr>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Nested table inside cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:gridBefore w:val="1"/></w:trPr>
        <w:tc><w:tcPr><w:gridSpan w:val="9"/></w:tcPr><w:p><w:r><w:t>${giantText}</w:t></w:r></w:p></w:tc>
      </w:tr>
      ${dataRows}
    </w:tbl>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(new Map([["word/document.xml", encodeUtf8(docXml)]]));
    const res = await diagnoseAndRepairDocx(zip, "large-table.docx", { mode: "full" });

    expect(res.stats.elapsedMs).toBeLessThan(5000);
    expect(res.stats.pageCount).toBeGreaterThanOrEqual(5);
    expect(res.diagnostics.some((d) => d.message.includes("hMerge"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("did not end with a <w:p>"))).toBe(true); // nested table cell!
    expect(res.renderedHtml).toContain("table-layout:fixed");
    const plainHtml = res.renderedHtml.replace(/<[^>]+>/g, "");
    expect(plainHtml).toContain("Nested table inside cell");

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "large-table-fixed.docx", { mode: "full" });
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("repairs bad figures: truncated PNG, corrupt 0-byte media, oversized extent, collapsed srcRect, incomplete wp:anchor, EMF placeholder", async () => {
    // Valid PNG with IEND chopped off (12 bytes removed)
    const validPng = Uint8Array.from(
      atob("iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAIAAABvFaqvAAAAf0lEQVR42mOU9bvBQA3AxEAlQDWDWOCsRxvVydAv53+TZi5Cs4EgQPPB4Atskg3CFSdMZJiC1SwmSqKcTIMgDsEVrUxEhgXB5MpETFjAGXhSGRP+UEB2CP60ykQwRPEHDVGBTXx2IRxrELOIMZGJvFRDOPeTVypRM9MyDt/CHwCCPit1tiBniQAAAABJRU5ErkJggg=="),
      (c) => c.charCodeAt(0),
    );
    const truncPng = validPng.subarray(0, validPng.length - 12);
    // Minimal EMF header (record type 1, bounds 0..200x0..100, " EMF" at offset 40)
    const emfBytes = new Uint8Array(64);
    const emfView = new DataView(emfBytes.buffer);
    emfView.setUint32(0, 1, true);
    emfView.setInt32(16, 200, true);
    emfView.setInt32(20, 100, true);
    emfBytes.set(encodeUtf8(" EMF"), 40);

    const docRels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/trunc.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/corrupt.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/vector.emf"/>
</Relationships>`;

    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:anchor>
            <wp:positionH relativeFrom="column"><wp:posOffset>99999999</wp:posOffset></wp:positionH>
            <wp:extent cx="18000000" cy="9000000"/>
            <wp:docPr id="1" name="HugeTrunc"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic>
                <pic:nvPicPr><pic:cNvPr id="1" name="p1"/></pic:nvPicPr>
                <pic:blipFill><a:blip r:embed="rId1"/><a:srcRect l="60000" r="50000" t="0" b="0"/></pic:blipFill>
                <pic:spPr><a:xfrm><a:ext cx="18000000" cy="9000000"/></a:xfrm></pic:spPr>
              </pic:pic>
            </a:graphicData></a:graphic>
          </wp:anchor>
        </w:drawing>
      </w:r>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="914400" cy="914400"/>
            <wp:docPr id="1" name="ZeroByteBad"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill></pic:pic>
            </a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="1828800" cy="914400"/>
            <wp:docPr id="1" name="VectorDiagram"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:blipFill><a:blip r:embed="rId3"/></pic:blipFill></pic:pic>
            </a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/media/trunc.png", truncPng],
        ["word/media/corrupt.png", new Uint8Array(0)],
        ["word/media/vector.emf", emfBytes],
      ]),
    );
    const res = await diagnoseAndRepairDocx(zip, "bad-figures.docx", { mode: "full" });

    expect(res.diagnostics.some((d) => d.message.includes("IEND"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("wp:anchor"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("Oversized figure"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("srcRect"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("posOffset"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("corrupt/unreadable"))).toBe(true);
    expect(res.renderedHtml).toContain("EMF Figure");
    expect(res.renderedHtml.replace(/<[^>]+>/g, "")).toContain("[Figure unavailable:");

    // Repaired trunc.png must now end with IEND!
    const fixedPng = res.packageEntries.get("word/media/trunc.png")!;
    expect(fixedPng.length).toBe(validPng.length);
  });

  test("repairs invalid enums (justify/middle/solid), missing shd w:val, empty w:tbl, duplicate revision IDs, and identifies OLE2 encrypted files", async () => {
    // 1. OLE2 / encrypted .docx detection
    const oleBytes = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
    const oleRes = await diagnoseAndRepairDocx(oleBytes, "encrypted.docx");
    expect(oleRes.diagnostics.some((d) => d.rule.includes("OLE2") && d.message.includes("password-encrypted"))).toBe(true);

    // 2. Script-generated invalid enums & empty table
    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr>
        <w:jc w:val="justify"/>
        <w:shd w:fill="F1F5F9"/>
        <w:pBdr><w:bottom w:val="solid" w:sz="4" w:color="334155"/></w:pBdr>
      </w:pPr>
      <w:ins w:id="5" w:author="A"><w:r><w:t>First</w:t></w:r></w:ins>
      <w:ins w:id="5" w:author="B"><w:r><w:t> Second</w:t></w:r></w:ins>
    </w:p>
    <w:tbl><w:tblPr><w:tblBorders><w:top w:val="solid" w:sz="4" w:color="000000"/></w:tblBorders></w:tblPr></w:tbl>
    <w:tbl><w:tr><w:tc><w:tcPr><w:vAlign w:val="middle"/><w:shd w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(new Map([["word/document.xml", encodeUtf8(docXml)]]));
    const res = await diagnoseAndRepairDocx(zip, "enums.docx", { mode: "full" });
    const fixedXml = res.repairedXml.get("word/document.xml")!;
    expect(fixedXml).toContain('w:val="both"');
    expect(fixedXml).toContain('w:val="center"');
    expect(fixedXml).toContain('w:val="single"');
    expect(fixedXml).toContain('w:val="clear"');
    expect(res.diagnostics.some((d) => d.message.includes("zero <w:tr> rows"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("Duplicate tracked change"))).toBe(true);

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "enums-fixed.docx", { mode: "full" });
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("preserves real Microsoft Word 365 formatting byte-for-byte in .docx and renders theme colors, table styles, style numbering, multi-paragraph TOC, percent-encoded media, embedded .xlsx, w14 extensions, and callouts with full fidelity", async () => {
    const validPng = Uint8Array.from(
      atob("iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAIAAABvFaqvAAAAf0lEQVR42mOU9bvBQA3AxEAlQDWDWOCsRxvVydAv53+TZi5Cs4EgQPPB4Atskg3CFSdMZJiC1SwmSqKcTIMgDsEVrUxEhgXB5MpETFjAGXhSGRP+UEB2CP60ykQwRPEHDVGBTXx2IRxrELOIMZGJvFRDOPeTVypRM9MyDt/CHwCCPit1tiBniQAAAABJRU5ErkJggg=="),
      (c) => c.charCodeAt(0),
    );
    // Build a real embedded .xlsx ZIP inside the .docx (uncompressed / stored inside outer ZIP to test carving safety!)
    const embeddedXlsx = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')],
        ["_rels/.rels", encodeUtf8('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')],
        ["xl/workbook.xml", encodeUtf8('<?xml version="1.0" encoding="UTF-8"?><workbook/>')],
      ]),
    );

    const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Corporate">
  <a:themeElements>
    <a:clrScheme name="Corporate">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1B365D"/></a:dk2>
      <a:lt2><a:srgbClr val="F2F4F8"/></a:lt2>
      <a:accent1><a:srgbClr val="1F4E79"/></a:accent1>
      <a:accent2><a:srgbClr val="C55A11"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Corporate">
      <a:majorFont><a:latin typeface="Georgia"/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <!-- Preserve this comment byte-for-byte! -->
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:keepNext/>
      <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
      <w:spacing w:before="240" w:after="80"/>
      <w:outlineLvl w:val="0"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>
      <w:b/>
      <w:color w:val="auto" w:themeColor="accent1" w:themeShade="BF"/>
      <w:sz w:val="32"/>
    </w:rPr>
  </w:style>
  <w:style w:type="table" w:styleId="GridTable4-Accent1">
    <w:name w:val="Grid Table 4 - Accent 1"/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:color="auto" w:themeColor="accent1"/>
        <w:bottom w:val="single" w:sz="4" w:color="auto" w:themeColor="accent1"/>
        <w:insideH w:val="single" w:sz="4" w:color="D9E2EC"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblStylePr w:type="firstRow">
      <w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>
      <w:tcPr><w:shd w:val="clear" w:fill="auto" w:themeFill="accent1"/></w:tcPr>
    </w:tblStylePr>
    <w:tblStylePr w:type="band1Horz">
      <w:tcPr><w:shd w:val="clear" w:fill="auto" w:themeFill="accent1" w:themeFillTint="33"/></w:tcPr>
    </w:tblStylePr>
  </w:style>
</w:styles>`;

    // Real Word numbering.xml with <w:numIdMacAtCleanup> AT THE END!
    const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:multiLevelType w:val="multilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="432" w:hanging="432"/></w:pPr>
      <w:rPr><w:b/><w:color w:val="auto" w:themeColor="accent2"/></w:rPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:numIdMacAtCleanup w:val="1"/>
</w:numbering>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/media/Figure%201.png" ContentType="image/png"/>
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

    const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/Figure%201.png"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/chart_data.xlsx"/>
</Relationships>`;

    const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Word 365 Fidelity Header</w:t></w:r></w:p></w:hdr>`;
    const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Word 365 Fidelity Footer</w:t></w:r></w:p></w:ftr>`;

    const makeDocXml = (injectBug: boolean) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    <w:p>
      <w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs></w:pPr>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:hyperlink w:anchor="_Toc101">
        <w:r><w:t>Executive Architecture</w:t></w:r><w:r><w:tab/></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF _Toc101 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:hyperlink>
    </w:p>
    <w:p>
      <w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs></w:pPr>
      <w:hyperlink w:anchor="_Toc102">
        <w:r><w:t>Performance Matrix</w:t></w:r><w:r><w:tab/></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF _Toc102 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:hyperlink>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:bookmarkStart w:id="1" w:name="_Toc101"/><w:r><w:t>Executive Architecture</w:t></w:r><w:bookmarkEnd w:id="1"/>
    </w:p>
    <w:p>
      <w:pPr><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:pPr>
      <w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w14:ligatures w:val="standard"/><w:rPrChange w:id="9" w:author="Editor" w:date="2025-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>${injectBug ? "Plain body R&D text" : "Plain body text"}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr>
        <w:pBdr><w:left w:val="single" w:sz="24" w:color="auto" w:themeColor="accent2"/></w:pBdr>
        <w:shd w:val="clear" w:fill="auto" w:themeFill="accent1" w:themeFillTint="33"/>
      </w:pPr>
      <w:r><w:t>Left-bordered theme callout quote</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Fig1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId4"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
      <w:r><w:drawing><wp:inline><wp:extent cx="3657600" cy="685800"/><wp:docPr id="2" name="CalloutBox"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:solidFill><a:srgbClr val="F0F7FF"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t>Rich Callout Box Title</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:bookmarkStart w:id="2" w:name="_Toc102"/><w:r><w:t>Performance Matrix</w:t></w:r><w:bookmarkEnd w:id="2"/>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblStyle w:val="GridTable4-Accent1"/>
        <w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>
      <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>Metric</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Result</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Lossless Styles</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>100%</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Theme Colors</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Resolved</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId5"/>
      <w:footerReference w:type="default" r:id="rId6"/>
      <w:headerReference w:type="first" r:id="rId5"/>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
    </w:sectPr>
  </w:body>
</w:document>`;

    // Sub-test A: Clean Word 365 document -> ZERO false positives & BYTE-FOR-BYTE XML preservation!
    const cleanEntries = new Map<string, Uint8Array>([
      ["[Content_Types].xml", encodeUtf8(contentTypesXml)],
      ["_rels/.rels", encodeUtf8(rootRelsXml)],
      ["word/_rels/document.xml.rels", encodeUtf8(docRelsXml)],
      ["word/document.xml", encodeUtf8(makeDocXml(false))],
      ["word/styles.xml", encodeUtf8(stylesXml)],
      ["word/numbering.xml", encodeUtf8(numberingXml)],
      ["word/theme/theme1.xml", encodeUtf8(themeXml)],
      ["word/header1.xml", encodeUtf8(headerXml)],
      ["word/footer1.xml", encodeUtf8(footerXml)],
      ["word/media/Figure 1.png", validPng],
      ["word/embeddings/chart_data.xlsx", embeddedXlsx],
    ]);
    const cleanZip = await buildCanonicalZip(cleanEntries);
    const cleanRes = await diagnoseAndRepairDocx(cleanZip, "word365-clean.docx");

    const cleanNonInfo = cleanRes.diagnostics.filter((d) => d.severity !== "info");
    expect(cleanNonInfo.length).toBe(0);

    // Byte-for-byte lossless preservation of every untouched XML, .rels, and embedded .xlsx part!
    expect(cleanRes.packageEntries.get("word/styles.xml")).toEqual(encodeUtf8(stylesXml));
    expect(cleanRes.packageEntries.get("word/numbering.xml")).toEqual(encodeUtf8(numberingXml));
    expect(cleanRes.packageEntries.get("word/theme/theme1.xml")).toEqual(encodeUtf8(themeXml));
    expect(cleanRes.packageEntries.get("word/document.xml")).toEqual(encodeUtf8(makeDocXml(false)));
    expect(cleanRes.packageEntries.get("word/embeddings/chart_data.xlsx")).toEqual(embeddedXlsx);
    expect(cleanRes.packageEntries.get("[Content_Types].xml")).toEqual(encodeUtf8(contentTypesXml));

    // HTML fidelity assertions:
    // 1. Theme majorFont (Georgia) + themeColor accent1 shaded BF (#173A5B) + style-inherited numbering ("1.", "2.")
    expect(cleanRes.renderedHtml).toContain("font-family:Georgia");
    expect(cleanRes.renderedHtml).toContain("color:#173A5B");
    expect(cleanRes.renderedHtml).toContain(">1.<");
    expect(cleanRes.renderedHtml).toContain(">2.<");
    // 2. Table style firstRow (#1F4E79 fill + #FFFFFF bold text) + band1Horz tint (#D2DCE4)
    expect(cleanRes.renderedHtml).toContain("background-color:#1F4E79");
    expect(cleanRes.renderedHtml).toContain("color:#FFFFFF");
    expect(cleanRes.renderedHtml).toContain("background-color:#D2DCE4");
    // 3. Paragraph-mark <w:pPr><w:rPr><w:b/><w:color FF0000/></w:rPr> MUST NOT leak onto body text!
    expect(cleanRes.renderedHtml).not.toContain("color:#FF0000");
    // 4. Percent-encoded image rendered + rich <w:txbxContent> callout rendered + left border accent2 (#C55A11)
    expect(cleanRes.renderedHtml).toContain("data:image/png;base64,");
    expect(cleanRes.renderedHtml).toContain("Rich");
    expect(cleanRes.renderedHtml).toContain("#C55A11");

    // Sub-test B: Same Word 365 document WITH a real XML bug in word/document.xml
    const dirtyEntries = new Map(cleanEntries);
    dirtyEntries.set("word/document.xml", encodeUtf8(makeDocXml(true)));
    const dirtyZip = await buildCanonicalZip(dirtyEntries);
    const dirtyRes = await diagnoseAndRepairDocx(dirtyZip, "word365-repaired.docx");

    expect(dirtyRes.diagnostics.some((d) => d.layer === "xml" && d.message.includes("unescaped ampersand"))).toBe(true);
    // Untouched formatting parts STILL preserved byte-for-byte!
    expect(dirtyRes.packageEntries.get("word/styles.xml")).toEqual(encodeUtf8(stylesXml));
    expect(dirtyRes.packageEntries.get("word/numbering.xml")).toEqual(encodeUtf8(numberingXml));
    expect(dirtyRes.packageEntries.get("word/theme/theme1.xml")).toEqual(encodeUtf8(themeXml));
    expect(dirtyRes.packageEntries.get("word/embeddings/chart_data.xlsx")).toEqual(embeddedXlsx);
    // Repaired document.xml keeps w14:ligatures BEFORE w:rPrChange and balanced multi-para TOC fldChar!
    const fixedDocXml = dirtyRes.repairedXml.get("word/document.xml")!;
    expect(fixedDocXml.indexOf("w14:ligatures")).toBeGreaterThan(0);
    expect(fixedDocXml.indexOf("w14:ligatures")).toBeLessThan(fixedDocXml.indexOf("w:rPrChange"));
    const begins = (fixedDocXml.match(/fldCharType="begin"/g) ?? []).length;
    const ends = (fixedDocXml.match(/fldCharType="end"/g) ?? []).length;
    expect(begins).toBe(ends);
    // Idempotence!
    const round2Word = await diagnoseAndRepairDocx(dirtyRes.fixedDocxBytes, "word365-repaired-2.docx");
    expect(round2Word.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });

  test("Critical-Only (Safe) default mode fixes ONLY critical errors (invalid external URI + unclosed field), ignores fields closed inside <w:ins>, preserves formatting untouched, and pinpoints exact Word location & associated text", async () => {
    const validPng = Uint8Array.from(
      atob("iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAIAAABvFaqvAAAAf0lEQVR42mOU9bvBQA3AxEAlQDWDWOCsRxvVydAv53+TZi5Cs4EgQPPB4Atskg3CFSdMZJiC1SwmSqKcTIMgDsEVrUxEhgXB5MpETFjAGXhSGRP+UEB2CP60ykQwRPEHDVGBTXx2IRxrELOIMZGJvFRDOPeTVypRM9MyDt/CHwCCPit1tiBniQAAAABJRU5ErkJggg=="),
      (c) => c.charCodeAt(0),
    );
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
</w:styles>`;

    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/Report [Final] v2.pdf" TargetMode="External"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/wide.png"/>
</Relationships>`;

    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1. Benchmarks</w:t></w:r></w:p>
    <w:p>
      <w:pPr><w:jc w:val="justify"/></w:pPr>
      <w:r><w:rPr><w:sz w:val="24"/><w:b/></w:rPr><w:t xml:space="preserve">As shown in the latency benchmark </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF _Ref123 \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>Figure 4</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Tracked change field closed inside w:ins: </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> CITATION Smith2025 </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:ins w:id="1" w:author="Reviewer"><w:r><w:t>(Smith, 2025)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins>
    </w:p>
    <w:p>
      <w:r><w:drawing><wp:inline><wp:extent cx="10972800" cy="3657600"/><wp:docPr id="1" name="WideDiagram"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId3"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
    </w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>2. References</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Full archive available at </w:t></w:r>
      <w:hyperlink r:id="rId2"><w:r><w:t>Download Final Report</w:t></w:r></w:hyperlink>
      <w:r><w:t>.</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/styles.xml", encodeUtf8(stylesXml)],
        ["word/media/wide.png", validPng],
      ]),
    );

    // Default mode MUST be "critical"!
    const res = await diagnoseAndRepairDocx(zip, "user-real-doc.docx");
    expect(res.mode).toBe("critical");

    // Exactly 2 critical errors repaired: invalid external URI + genuinely unclosed REF _Ref123!
    const crits = res.diagnostics.filter((d) => d.severity === "critical");
    expect(crits.length).toBe(2);

    const uriDiag = crits.find((d) => d.layer === "opc")!;
    expect(uriDiag).toBeDefined();
    expect(uriDiag.location).toContain('under "2. References"');
    expect(uriDiag.contextText).toContain("Download Final Report");
    expect(uriDiag.searchPhrase).toBe("Download Final Report");
    expect(uriDiag.wordFixHint).toContain("Edit Hyperlink");

    const fldDiag = crits.find((d) => d.layer === "crossref")!;
    expect(fldDiag).toBeDefined();
    expect(fldDiag.location).toContain('under "1. Benchmarks"');
    expect(fldDiag.contextText).toContain("REF _Ref123");
    expect(fldDiag.contextText).toContain("latency benchmark");
    expect(fldDiag.searchPhrase).toBeDefined();
    expect(fldDiag.wordFixHint).toContain("Alt+F9");

    // Formatting MUST be untouched:
    expect(res.packageEntries.get("word/styles.xml")).toEqual(encodeUtf8(stylesXml));
    const fixedDoc = res.repairedXml.get("word/document.xml")!;
    expect(fixedDoc).toContain("Figure 4");
    expect(fixedDoc).toContain('cx="10972800"');
    expect(fixedDoc).toContain('w:val="justify"');
    expect(fixedDoc).toContain('<w:sz w:val="24"/><w:b/>');
    expect((fixedDoc.match(/fldCharType="begin"/g) ?? []).length).toBe(2);
    expect((fixedDoc.match(/fldCharType="end"/g) ?? []).length).toBe(2);

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "user-real-doc-fixed.docx");
    expect(round2.diagnostics.filter((d) => d.severity === "critical").length).toBe(0);

    // Pick-and-Choose Test A: Apply ONLY the external URI fix (uriDiag.id) to .docx,
    // while applying BOTH critical fixes to .pdf!
    const pickRes = await diagnoseAndRepairDocx(zip, "user-real-doc.docx", {
      mode: "critical",
      docxRepairIds: [uriDiag.id],
      pdfRepairIds: [uriDiag.id, fldDiag.id],
    });
    expect(pickRes.modifiedDocxParts).toEqual(["word/_rels/document.xml.rels"]);
    // word/document.xml & word/styles.xml MUST be 100% byte-for-byte identical to original!
    expect(pickRes.packageEntries.get("word/document.xml")).toEqual(encodeUtf8(docXml));
    expect(pickRes.packageEntries.get("word/styles.xml")).toEqual(encodeUtf8(stylesXml));
    expect(pickRes.appliedDocxIds).toEqual([uriDiag.id]);
    expect(pickRes.appliedPdfIds).toEqual([uriDiag.id, fldDiag.id]);
    const pdfOut = decodeUtf8(pickRes.fixedPdfBytes);
    expect(pdfOut).toContain("https://example.org/Report%20%5BFinal%5D%20v2.pdf");

    // Pick-and-Choose Test B: Uncheck ALL repairs for .docx -> exported .docx is 100% byte-for-byte original input!
    const noneRes = await diagnoseAndRepairDocx(zip, "user-real-doc.docx", {
      mode: "critical",
      docxRepairIds: [],
      pdfRepairIds: [uriDiag.id],
    });
    expect(noneRes.modifiedDocxParts).toEqual([]);
    expect(noneRes.fixedDocxBytes).toEqual(zip);
    expect(noneRes.appliedDocxIds).toEqual([]);
    expect(noneRes.appliedPdfIds).toEqual([uriDiag.id]);
  });

  test("preserves embedded macOS Word PDF vector media losslessly without replacing drawings", async () => {
    const fakePdfMedia = encodeUtf8("%PDF-1.4\n1 0 obj<<>>endobj\n%%EOF\n");
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/vector.pdf"/>
</Relationships>`;
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="pdf" ContentType="application/pdf"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;
    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="MacPdfVec"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
  </w:body>
</w:document>`;
    const zip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/media/vector.pdf", fakePdfMedia],
      ]),
    );
    const res = await diagnoseAndRepairDocx(zip, "mac-word-pdf-figure.docx");
    expect(res.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
    expect(res.modifiedDocxParts).toEqual([]);
    expect(res.packageEntries.get("word/document.xml")).toEqual(encodeUtf8(docXml));
    expect(res.packageEntries.get("word/media/vector.pdf")).toEqual(fakePdfMedia);
  });

  test("None (0) guarantees 100% byte-for-byte original .docx even with every previously ungated fault, and picking 1 fix touches ONLY that part", async () => {
    const emptyRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`;
    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/Paper [Draft 1].pdf" TargetMode="External"/>
</Relationships>`;
    // Override intentionally missing leading '/' on word/document.xml
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`;
    const numXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="99"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>
  <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="999"/></w:num>
</w:numbering>`;
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p><w:r><w:t>Before mid-body sectPr</w:t></w:r></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="rIdMissing"/><w:pgSz w:w="500" w:h="500"/></w:sectPr>
    <w:tbl/>
    <w:p><w:r><wps:txbx><w:txbxContent><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:txbxContent></wps:txbx></w:r></w:p>
    <w:p><w:hyperlink r:id="rId2"><w:r><w:t>Draft Paper</w:t></w:r></w:hyperlink></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

    const baseZip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/_rels/header1.xml.rels", encodeUtf8(emptyRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/numbering.xml", encodeUtf8(numXml)],
      ]),
    );
    // Append trailing bytes after EOCD so even ZIP-layer diagnostic fires!
    const withTrailing = new Uint8Array(baseZip.length + 12);
    withTrailing.set(baseZip, 0);
    withTrailing.set(encodeUtf8("TRAILINGJUNK"), baseZip.length);

    // 1. None (0) in BOTH Critical-Only and Full Repair modes MUST return exact original bytes!
    for (const mode of ["critical", "full"] as const) {
      const noneRes = await diagnoseAndRepairDocx(withTrailing, `none-${mode}.docx`, {
        mode,
        docxRepairIds: [],
        pdfRepairIds: [],
      });
      expect(noneRes.modifiedDocxParts).toEqual([]);
      expect(noneRes.appliedDocxIds).toEqual([]);
      expect(noneRes.diagnostics.every((d) => !d.appliedToDocx)).toBe(true);
      expect(noneRes.fixedDocxBytes).toEqual(withTrailing);
      expect(noneRes.fixedDocxBytes.length).toBe(withTrailing.length);
    }

    // 2. Picking ONLY the external URI repair in Full Repair mode MUST touch ONLY word/_rels/document.xml.rels!
    const probe = await diagnoseAndRepairDocx(baseZip, "probe.docx", { mode: "full", docxRepairIds: [] });
    const uriDiag = probe.diagnostics.find((d) => d.part === "word/_rels/document.xml.rels" && d.message.includes("URI"))!;
    expect(uriDiag).toBeDefined();

    const oneFix = await diagnoseAndRepairDocx(baseZip, "one-fix.docx", {
      mode: "full",
      docxRepairIds: [uriDiag.id],
      pdfRepairIds: [uriDiag.id],
    });
    expect(oneFix.modifiedDocxParts).toEqual(["word/_rels/document.xml.rels"]);
    expect(oneFix.appliedDocxIds).toEqual([uriDiag.id]);
    // Untouched XML and empty .rels MUST be preserved byte-for-byte (never dropped or mutated)!
    expect(oneFix.packageEntries.get("word/document.xml")).toEqual(encodeUtf8(docXml));
    expect(oneFix.packageEntries.get("word/numbering.xml")).toEqual(encodeUtf8(numXml));
    expect(oneFix.packageEntries.get("[Content_Types].xml")).toEqual(encodeUtf8(ctXml));
    expect(oneFix.packageEntries.get("word/_rels/header1.xml.rels")).toEqual(encodeUtf8(emptyRels));
    expect(decodeUtf8(oneFix.packageEntries.get("word/_rels/document.xml.rels")!)).toContain("Paper%20%5BDraft%201%5D.pdf");
  });

  test("handles multi-MB payload + empty .rels + multiline XML attributes cleanly on both verbatim and repacked export", async () => {
    const bigBlob = new Uint8Array(2 * 1024 * 1024); // 2 MB binary media payload
    for (let i = 0; i < bigBlob.length; i += 4096) bigBlob[i] = (i >> 12) & 0xff;
    // Give it a valid PDF header so media forensics treats it as valid vector media
    bigBlob.set(encodeUtf8("%PDF-1.7\n"), 0);

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/Big Doc.pdf" TargetMode="External"/></Relationships>`;
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="pdf" ContentType="application/pdf"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
    // Multiline XML attribute value + unescaped bare ampersand to test XML attribute escaping on serialize
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p w:rsidR="00112233"><w:hyperlink r:id="rId1" w:tooltip="Line 1&#xA;Line 2"><w:r><w:t>Big & File</w:t></w:r></w:hyperlink></w:p>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/media/huge.pdf", bigBlob],
      ]),
    );

    // None(0) -> exact verbatim bytes
    const resNone = await diagnoseAndRepairDocx(zip, "huge.docx", { mode: "critical", docxRepairIds: [] });
    expect(resNone.fixedDocxBytes).toEqual(zip);

    // Critical repair -> repacks 2 MB archive losslessly, escapes &#xA; in attribute, and passes round-trip!
    const resFix = await diagnoseAndRepairDocx(zip, "huge.docx", { mode: "critical" });
    expect(resFix.repairedXml.get("word/document.xml")).toContain('w:tooltip="Line 1&#xA;Line 2"');
    const round2 = await diagnoseAndRepairDocx(resFix.fixedDocxBytes, "huge-fixed.docx", { mode: "critical" });
    expect(round2.diagnostics.filter((d) => d.severity === "critical").length).toBe(0);
    expect(round2.packageEntries.get("word/media/huge.pdf")).toEqual(bigBlob);
  });

  test("gates non-critical ZIP warnings in Critical-Only mode and preserves untouched ZIP streams surgically when 1 part is modified", async () => {
    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
    const docRelsClean = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/clean" TargetMode="External"/></Relationships>`;
    const docRelsDirty = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/Report [1].pdf" TargetMode="External"/></Relationships>`;
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:hyperlink r:id="rId1"><w:r><w:t>Report</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`;

    // 1. Clean doc + trailing ZIP bytes (warning): in Critical-Only mode, MUST NOT repack!
    const cleanZip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRelsClean)],
        ["word/document.xml", encodeUtf8(docXml)],
      ]),
    );
    const cleanWithTrailing = new Uint8Array(cleanZip.length + 16);
    cleanWithTrailing.set(cleanZip, 0);
    cleanWithTrailing.set(encodeUtf8("0123456789ABCDEF"), cleanZip.length);

    const critClean = await diagnoseAndRepairDocx(cleanWithTrailing, "trailing-only.docx", { mode: "critical" });
    expect(critClean.appliedDocxIds).toEqual([]);
    expect(critClean.modifiedDocxParts).toEqual([]);
    expect(critClean.fixedDocxBytes).toEqual(cleanWithTrailing);

    // 2. Dirty rels: surgical ZIP preserves exact untouched compressed stream + supports reusePdfFrom!
    const dirtyZip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRelsDirty)],
        ["word/document.xml", encodeUtf8(docXml)],
      ]),
    );
    const r0 = await diagnoseAndRepairDocx(dirtyZip, "surgical.docx", { mode: "critical", docxRepairIds: [], pdfRepairIds: [] });
    expect(r0.fixedDocxBytes).toEqual(dirtyZip);
    const uriId = r0.diagnostics.find((d) => d.part === "word/_rels/document.xml.rels")!.id;
    const r1 = await diagnoseAndRepairDocx(dirtyZip, "surgical.docx", {
      mode: "critical",
      docxRepairIds: [uriId],
      pdfRepairIds: [],
      reusePdfFrom: r0,
    });
    expect(r1.fixedPdfBytes).toBe(r0.fixedPdfBytes);
    expect(r1.modifiedDocxParts).toEqual(["word/_rels/document.xml.rels"]);
    expect(Math.abs(r1.fixedDocxBytes.length - dirtyZip.length)).toBeLessThan(64);
  });

  test("v2.0.0 PDF fidelity engine: calibrated Tz metrics, Symbol/ZapfDingbats Unicode, multi-column, titlePg, header tables, charts, borderless tables, and landscape MediaBox", async () => {
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>`;
    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFtrFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>
</Relationships>`;
    const hdrXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>RUNNING_HDR_TBL</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:hdr>`;
    const ftrFirstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>COVER_ONLY_FOOTER</w:t></w:r></w:p></w:ftr>`;
    const fnXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:t>PAGE_ONE_FOOTNOTE_BODY</w:t></w:r></w:p></w:footnote></w:footnotes>`;
    const chartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>UNIT_TEST_CHART_TITLE</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:tx><c:v>Series A</c:v></c:tx><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <w:body>
    <w:p><w:r><w:t>Greek &amp; Math: α + β ≤ Δ → ∞ ✓</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>
    <w:p><w:r><w:drawing><wp:inline><wp:extent cx="3657600" cy="1828800"/><wp:docPr id="1" name="Chart1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:footerReference w:type="first" r:id="rIdFtrFirst"/><w:titlePg/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr></w:p>
    <w:p><w:r><w:t>Landscape Page Body</w:t></w:r></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/><w:cols w:num="2" w:space="360" w:sep="1"/></w:sectPr>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/footnotes.xml", encodeUtf8(fnXml)],
        ["word/header1.xml", encodeUtf8(hdrXml)],
        ["word/footer1.xml", encodeUtf8(ftrFirstXml)],
        ["word/charts/chart1.xml", encodeUtf8(chartXml)],
      ]),
    );

    const res = await diagnoseAndRepairDocx(zip, "v2-fidelity.docx", { mode: "critical", docxRepairIds: [], pdfRepairIds: [] });
    expect(res.fixedDocxBytes).toEqual(zip);
    expect(res.stats.pageCount).toBe(2);
    const pdfStr = decodeUtf8(res.fixedPdfBytes);
    // Inflate FlateDecode page content streams to assert exact PDF operators!
    const { inflateSync } = await import("node:zlib");
    const rawBin = Buffer.from(res.fixedPdfBytes);
    const streams: string[] = [];
    let pos = 0;
    while (true) {
      const sIdx = rawBin.indexOf("stream\n", pos);
      if (sIdx < 0) break;
      const eIdx = rawBin.indexOf("\nendstream", sIdx + 7);
      if (eIdx < 0) break;
      try {
        streams.push(inflateSync(rawBin.subarray(sIdx + 7, eIdx)).toString("latin1"));
      } catch {
        streams.push(rawBin.subarray(sIdx + 7, eIdx).toString("latin1"));
      }
      pos = eIdx + 10;
    }
    const allOps = streams.join("\n");
    // Calibrated Calibri Tz horizontal scale + native Symbol (/F13) & ZapfDingbats (/F14)
    expect(allOps).toContain("89 Tz");
    expect(allOps).toContain("/F13 ");
    expect(allOps).toContain("/F14 ");
    expect(streams[0]).toContain("PAGE_ONE_FOOTNOTE_BODY");
    expect(streams[0]).toContain("COVER_ONLY_FOOTER");
    expect(streams[0]).not.toContain("RUNNING_HDR_TBL");
    expect(streams[1]).toContain("RUNNING_HDR_TBL");
    expect(streams[0]).toContain("UNIT_TEST_CHART_TITLE");
    expect(pdfStr).toContain("/BaseFont /Symbol");
    expect(pdfStr).toContain("/BaseFont /ZapfDingbats");
    // Portrait page 1 + Landscape page 2 MediaBox!
    expect(pdfStr).toContain("/MediaBox [0 0 612 792]");
    expect(pdfStr).toContain("/MediaBox [0 0 792 612]");
    // Standalone HTML has inline SVG chart + @media print @page rule
    expect(res.standaloneHtml).toContain("UNIT_TEST_CHART_TITLE");
    expect(res.standaloneHtml).toContain("<svg class=\"doc-chart\"");
    expect(res.standaloneHtml).toContain("@media print");
  });

  test("v2.1.0 PDF-vs-HTML parity fixes: anchor inside table cell, full-width wrapSquare, tall image height clamping, rowSpan>1 expansion, TableGrid borders, tall headers, and ligatures", async () => {
    const png1x1 = new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0x68, 0x60, 0xf8, 0x0f,
      0x00, 0x01, 0x04, 0x01, 0x00, 0x18, 0xdd, 0x8d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e,
      0x44, 0xae, 0x42, 0x60, 0x82,
    ]);
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`;
    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig.png"/>
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>`;
    // Tall 5-line banner header (> 72pt margin!) so auto-expansion must push body down!
    const hdrXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Banner Header Line 1</w:t></w:r></w:p>
  <w:p><w:r><w:t>Banner Header Line 2</w:t></w:r></w:p>
  <w:p><w:r><w:t>Banner Header Line 3</w:t></w:r></w:p>
  <w:p><w:r><w:t>Banner Header Line 4</w:t></w:r></w:p>
  <w:p><w:r><w:t>Banner Header Line 5</w:t></w:r></w:p>
</w:hdr>`;
    // Contains:
    // 1) Ligatures (ﬁ ﬂ) + zero-width space (\u200B)
    // 2) Full-width <wp:anchor wrapSquare> figure (440pt wide) — must NOT let text collide on top!
    // 3) Tall image (300pt x 1200pt) — must clamp proportionally to page height!
    // 4) TableGrid table (no styles.xml!) with an <wp:anchor> image INSIDE a cell (must NOT be dropped!) + tall vMerge rowSpan=2 cell!
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p><w:r><w:t>Ligatures: \uFB01le \uFB02ow\u200Btest</w:t></w:r></w:p>
    <w:p><w:r><w:drawing><wp:anchor behindDoc="0" distT="0" distB="0" distL="0" distR="0" simplePos="0"><wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="5588000" cy="1270000"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="FullWidthAnchor"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>
    <w:p><w:r><w:drawing><wp:inline><wp:extent cx="3810000" cy="15240000"/><wp:docPr id="2" name="UltraTallFig"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
    <w:tbl>
      <w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="400"/><w:gridCol w:w="8960"/></w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>RowSpan tall text line 1 line 2 line 3 line 4 line 5 line 6 line 7 line 8</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:drawing><wp:anchor behindDoc="0" distT="0" distB="0" distL="0" distR="0" simplePos="0"><wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="609600"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="3" name="CellAnchorImg"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>Second row right cell</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/header1.xml", encodeUtf8(hdrXml)],
        ["word/media/fig.png", png1x1],
      ]),
    );

    const res = await diagnoseAndRepairDocx(zip, "v21-parity.docx", { mode: "critical", docxRepairIds: [], pdfRepairIds: [] });
    expect(res.fixedDocxBytes).toEqual(zip);
    const { inflateSync } = await import("node:zlib");
    const rawBin = Buffer.from(res.fixedPdfBytes);
    const streams: string[] = [];
    let pos = 0;
    while (true) {
      const sIdx = rawBin.indexOf("stream\n", pos);
      if (sIdx < 0) break;
      const eIdx = rawBin.indexOf("\nendstream", sIdx + 7);
      if (eIdx < 0) break;
      try {
        streams.push(inflateSync(rawBin.subarray(sIdx + 7, eIdx)).toString("latin1"));
      } catch {
        streams.push(rawBin.subarray(sIdx + 7, eIdx).toString("latin1"));
      }
      pos = eIdx + 10;
    }
    const allOps = streams.join("\n");
    // Ligatures expanded cleanly to ASCII 'file flowtest' (zero-width space stripped!)
    expect(allOps).toContain("file flowtest");
    // ALL 3 images rendered (FullWidthAnchor + UltraTallFig + CellAnchorImg inside table cell!)
    expect((allOps.match(/\/Im1 Do/g) ?? []).length).toBe(3);
    // TableGrid fallback borders emitted!
    expect(allOps).toContain("0.75 0.75 0.75 RG");
  });

  test("v2.2.0 latest Microsoft 365 Word fixes: run-level mc:AlternateContent figures, w:object OLE figures, grouped blips, Aptos non-bold Heading1 with w:cs=Times New Roman, section header link-to-previous, and long-word-after-word-1 table cell containment", async () => {
    const png1x1 = new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0x68, 0x60, 0xf8, 0x0f,
      0x00, 0x01, 0x04, 0x01, 0x00, 0x18, 0xdd, 0x8d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e,
      0x44, 0xae, 0x42, 0x60, 0x82,
    ]);
    const fakePdfMedia = encodeUtf8("%PDF-1.4\n1 0 obj<<>>endobj\n%%EOF\n");
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="pdf" ContentType="application/pdf"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`;
    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rIdPdf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/vector1.pdf"/>
</Relationships>`;
    const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements>
    <a:clrScheme name="Office 2023">
      <a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="0E2841"/></a:dk2><a:lt2><a:srgbClr val="E8E8E8"/></a:lt2>
      <a:accent1><a:srgbClr val="0F4761"/></a:accent1>
    </a:clrScheme>
    <a:fontScheme name="Office 2023">
      <a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont>
      <a:minorFont><a:latin typeface="Aptos"/></a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>`;
    // Authentic Word 365 styles.xml: Heading1 is REGULAR (no <w:b/>!), Aptos Display 20pt #0F4761, WITH w:cs="Times New Roman"!
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:cs="Times New Roman"/><w:color w:val="0F4761" w:themeColor="accent1"/><w:sz w:val="40"/></w:rPr>
  </w:style>
</w:styles>`;
    const hdrXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>LINKED_SECTION_HEADER</w:t></w:r></w:p></w:hdr>`;
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:v="urn:schemas-microsoft-com:vml">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Word 365 Aptos Heading</w:t></w:r></w:p>
    <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="AltContentFig"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdPdf"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape style="width:144pt;height:72pt"><v:imagedata r:id="rIdPng"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>
    <w:p><w:r><w:object><v:shape style="width:144pt;height:72pt"><v:imagedata r:id="rIdPng"/></v:shape></w:object></w:r></w:p>
    <w:tbl>
      <w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="7920"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:t>See https://super-long-unbroken-url-identifier.example.org/deep/nested/resource/path/v220</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Right column content</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr></w:p>
    <w:p><w:r><w:t>Section 2 inherits linked header</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`;

    const zip = await buildCanonicalZip(
      new Map([
        ["[Content_Types].xml", encodeUtf8(ctXml)],
        ["_rels/.rels", encodeUtf8(rootRels)],
        ["word/_rels/document.xml.rels", encodeUtf8(docRels)],
        ["word/document.xml", encodeUtf8(docXml)],
        ["word/styles.xml", encodeUtf8(stylesXml)],
        ["word/theme/theme1.xml", encodeUtf8(themeXml)],
        ["word/header1.xml", encodeUtf8(hdrXml)],
        // Intentionally uppercase media filename to verify case-insensitive lookup!
        ["word/media/Image1.PNG", png1x1],
        ["word/media/vector1.pdf", fakePdfMedia],
      ]),
    );

    const res = await diagnoseAndRepairDocx(zip, "word365-v22.docx", { mode: "critical", docxRepairIds: [], pdfRepairIds: [] });
    expect(res.stats.pageCount).toBe(2);
    const { inflateSync } = await import("node:zlib");
    const rawBin = Buffer.from(res.fixedPdfBytes);
    const streams: string[] = [];
    let pos = 0;
    while (true) {
      const sIdx = rawBin.indexOf("stream\n", pos);
      if (sIdx < 0) break;
      const eIdx = rawBin.indexOf("\nendstream", sIdx + 7);
      if (eIdx < 0) break;
      try {
        streams.push(inflateSync(rawBin.subarray(sIdx + 7, eIdx)).toString("latin1"));
      } catch {
        streams.push(rawBin.subarray(sIdx + 7, eIdx).toString("latin1"));
      }
      pos = eIdx + 10;
    }
    const pageStreams = streams.filter((s) => s.includes("BT "));
    expect(pageStreams.length).toBe(2);
    // 1. Heading1 MUST be regular sans-serif /F1 (NOT /F2 bold and NOT /F5 Times!) at 20pt #0F4761!
    expect(pageStreams[0]).toContain("/F1 20 Tf 89 Tz");
    expect(pageStreams[0]).not.toContain("/F6 20 Tf");
    // 2. BOTH run-level mc:AlternateContent (picking PNG fallback over unrenderable PDF!) AND w:object OLE figure rendered!
    expect((pageStreams[0].match(/\/Im1 Do/g) ?? []).length).toBe(2);
    // 3. Long unbroken URL after "See " was split across multiple lines AND wrapped in cell clip `re W n`!
    expect(pageStreams[0]).toContain("re W n");
    expect(pageStreams[0]).not.toContain("(https://super-long-unbroken-url-identifier.example.org/deep/nested/resource/path/v220)");
    // 4. Section 2 inherited LINKED_SECTION_HEADER automatically via link-to-previous!
    expect(pageStreams[1]).toContain("LINKED_SECTION_HEADER");
  });
});
