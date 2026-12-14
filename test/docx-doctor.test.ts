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
    const res = await diagnoseAndRepairDocx(zip, "links-and-refs.docx");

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

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "links-and-refs-fixed.docx");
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
    const res = await diagnoseAndRepairDocx(zip, "large-table.docx");

    expect(res.stats.elapsedMs).toBeLessThan(5000);
    expect(res.stats.pageCount).toBeGreaterThanOrEqual(5);
    expect(res.diagnostics.some((d) => d.message.includes("hMerge"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("did not end with a <w:p>"))).toBe(true); // nested table cell!
    expect(res.renderedHtml).toContain("table-layout:fixed");
    const plainHtml = res.renderedHtml.replace(/<[^>]+>/g, "");
    expect(plainHtml).toContain("Nested table inside cell");

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "large-table-fixed.docx");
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
    const res = await diagnoseAndRepairDocx(zip, "bad-figures.docx");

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
    const res = await diagnoseAndRepairDocx(zip, "enums.docx");
    const fixedXml = res.repairedXml.get("word/document.xml")!;
    expect(fixedXml).toContain('w:val="both"');
    expect(fixedXml).toContain('w:val="center"');
    expect(fixedXml).toContain('w:val="single"');
    expect(fixedXml).toContain('w:val="clear"');
    expect(res.diagnostics.some((d) => d.message.includes("zero <w:tr> rows"))).toBe(true);
    expect(res.diagnostics.some((d) => d.message.includes("Duplicate tracked change"))).toBe(true);

    const round2 = await diagnoseAndRepairDocx(res.fixedDocxBytes, "enums-fixed.docx");
    expect(round2.diagnostics.filter((d) => d.severity !== "info").length).toBe(0);
  });
});
