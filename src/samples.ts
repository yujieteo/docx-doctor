import { buildCanonicalZip, crc32, encodeUtf8 } from "./zip";

// Valid 24x24 cobalt-blue checkmark PNG encoded directly as bytes so samples are 100% self-contained
function makeValidTinyPng(): Uint8Array {
  const b64 =
    "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAIAAABvFaqvAAAAf0lEQVR42mOU9bvBQA3AxEAlQDWDWOCsRxvVydAv53+TZi5Cs4EgQPPB4Atskg3CFSdMZJiC1SwmSqKcTIMgDsEVrUxEhgXB5MpETFjAGXhSGRP+UEB2CP60ykQwRPEHDVGBTXx2IRxrELOIMZGJvFRDOPeTVypRM9MyDt/CHwCCPit1tiBniQAAAABJRU5ErkJggg==";
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/**
 * Generates a realistic, heavily corrupted .docx torture-test fixture containing
 * 20+ real-world Microsoft Word / ECMA-376 failure modes across ZIP, XML, OPC,
 * WordprocessingML, Tables, DrawingML, Styles, Numbering, Hyperlinks, and Cross-References.
 */
export async function buildTortureCorruptDocx(): Promise<Uint8Array> {
  const pngBytes = makeValidTinyPng();

  // 1. Corrupt [Content_Types].xml: missing png default, stale Override for deleted part
  const badContentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/deletedPart.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`;

  // 2. Root _rels/.rels
  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  // 3. Corrupt word/_rels/document.xml.rels:
  //    - External hyperlink missing TargetMode="External"
  //    - External hyperlink with unescaped spaces in URL
  //    - Dangling internal image relationship rId99
  //    - Styles/numbering/footnotes omitted (orphaned parts in ZIP!)
  const badDocRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://ecma-international.org/publications-and-standards/standards/ecma-376/"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/ooxml spec/repair guide [v2].html" TargetMode="External"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/badge.png"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/does_not_exist.png"/>
</Relationships>`;

  // 4. Corrupt styles.xml with circular basedOn inheritance (CycleA -> CycleB -> CycleA)
  const badStyles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/><w:spacing w:before="240" w:after="80"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1E3A5F"/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="1"/><w:spacing w:before="200" w:after="60"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="0F766E"/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CycleA">
    <w:name w:val="CycleA"/>
    <w:basedOn w:val="CycleB"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CycleB">
    <w:name w:val="CycleB"/>
    <w:basedOn w:val="CycleA"/>
  </w:style>
</w:styles>`;

  // 5. Corrupt numbering.xml: <w:num> appears BEFORE <w:abstractNum> AND numId 2 points to missing abstractNum 99!
  const badNumbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="99"/></w:num>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
</w:numbering>`;

  // 6. Footnotes missing separator (-1) & continuationSeparator (0)
  const badFootnotes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1">
    <w:p><w:r><w:t>ECMA-376 Part 1 &amp; Part 2 govern WordprocessingML and Open Packaging Conventions.</w:t></w:r></w:p>
  </w:footnote>
</w:footnotes>`;

  // 7. Comments
  const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="OOXML Auditor" w:date="2026-12-14T10:00:00Z">
    <w:p><w:r><w:t>Verified cross-reference recovery and table cell closure.</w:t></w:r></w:p>
  </w:comment>
</w:comments>`;

  // 8. Header & Footer with PAGE / NUMPAGES fields
  const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t>OOXML Forensic Repair Verification — Torture Sample</w:t></w:r></w:p>
</w:hdr>`;

  const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r>
    <w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>
    <w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r>
    <w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple>
  </w:p>
</w:ftr>`;

  // 9. Corrupt docProps/core.xml (bad timestamp format, missing xsi:type)
  const badCore = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/">
  <dc:title>OOXML Forensic Repair Specification</dc:title>
  <dc:creator>docx-doctor Torture Suite</dc:creator>
  <dcterms:created>Dec 14, 2026</dcterms:created>
</cp:coreProperties>`;

  // 10. Heavily corrupted word/document.xml:
  //   - Illegal XML 1.0 control byte \x0B + &#x08;
  //   - Unescaped bare '&' ("R&D") and HTML entity &nbsp; &mdash;
  //   - Duplicate attribute w:val on <w:color>
  //   - Undeclared wp:/a:/pic: prefixes!
  //   - Out-of-order <w:pPr> children (<w:jc> before <w:pStyle>) & <w:rPr> (<w:sz> before <w:b>)
  //   - Duplicate wp:docPr id="1" on two images + zero wp:extent cx="0" cy="0" + broken blip rId99
  //   - Empty <w:tc/> missing mandatory trailing <w:p/> + missing <w:tblGrid>
  //   - Unclosed <w:bookmarkStart>, duplicate bookmark IDs, orphan <w:bookmarkEnd>
  //   - Broken cross-reference REF pointing to wrong case 'SEC_RESULTS' with stale "Error! Reference source not found."
  //   - Broken internal hyperlink w:anchor="results_section" matching Heading2 with no bookmark
  //   - Unclosed complex field (<w:fldChar begin> without end)
  //   - Dangling footnoteReference id="999" alongside valid id="1"
  //   - Dangling hyperlink rId="rIdMissing" whose text is https://github.com/yujieteo
  //   - Unclosed <w:t> inside a paragraph (tag balancing!)
  const badDocument = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:pStyle w:val="Heading1"/></w:pPr>
      <w:bookmarkStart w:id="1" w:name="sec_overview"/>
      <w:r><w:rPr><w:sz w:val="36"/><w:b/><w:color w:val="#1E3A5F" w:val="000000"/></w:rPr><w:t>1. OOXML Forensic Repair & Diagnostics\x0B&#x08;</w:t></w:r>
      <w:bookmarkEnd w:id="1"/>
    </w:p>

    <w:p>
      <w:commentRangeStart w:id="1"/>
      <w:r><w:t xml:space="preserve">This R&D document&nbsp;&mdash;&nbsp;packed with real Word-crashing bugs&mdash;exercises ZIP salvage, XML tag balancing, OPC graph healing, and live cross-references.</w:t></w:r>
      <w:r><w:footnoteReference w:id="1"/><w:footnoteReference w:id="999"/></w:r>
      <w:commentRangeEnd w:id="1"/>
      <w:r><w:commentReference w:id="1"/></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">External links: </w:t></w:r>
      <w:hyperlink r:id="rId1"><w:r><w:t>ECMA-376 Standard (missing TargetMode)</w:t></w:r></w:hyperlink>
      <w:r><w:t xml:space="preserve"> | </w:t></w:r>
      <w:hyperlink r:id="rId2"><w:r><w:t>Spaces &amp; Brackets URL</w:t></w:r></w:hyperlink>
      <w:r><w:t xml:space="preserve"> | </w:t></w:r>
      <w:hyperlink r:id="rIdMissing"><w:r><w:t>https://github.com/yujieteo</w:t></w:r></w:hyperlink>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">Cross-references: See </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF SEC_METRICS \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>Error! Reference source not found.</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:t xml:space="preserve"> (page </w:t></w:r>
      <w:fldSimple w:instr="PAGEREF sec_metrics \\h"><w:r><w:t>Error! Bookmark not defined.</w:t></w:r></w:fldSimple>
      <w:r><w:t xml:space="preserve">) and jump directly to </w:t></w:r>
      <w:hyperlink w:anchor="verification_results"><w:r><w:t>Verification Results</w:t></w:r></w:hyperlink>
      <w:r><w:t xml:space="preserve">.</w:t></w:r>
    </w:p>

    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:r><w:t>First numbered item (repaired numbering.xml XSD order)</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>
      <w:r><w:t>Second list item (repaired missing abstractNumId 99)</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">Formatting marks demo: spaces\u00A0NBSP</w:t><w:tab/><w:t>after tab</w:t><w:br/><w:t>after soft line break. </w:t></w:r>
      <w:r><w:rPr><w:vanish/></w:rPr><w:t>[Hidden diagnostic text visible in ¶ mode]</w:t></w:r>
      <w:r><w:t> Unclosed tag test</w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">Embedded images (duplicate docPr id=1 + zero extent + broken blip rId99): </w:t></w:r>
      <w:r>
        <w:drawing>
          <wp:inline><wp:extent cx="0" cy="0"/><wp:docPr id="1" name="Badge1" descr="Status Badge 1"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:blipFill><a:blip r:embed="rId3"/></pic:blipFill></pic:pic>
            </a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
      <w:r>
        <w:drawing>
          <wp:inline><wp:extent cx="381000" cy="381000"/><wp:docPr id="1" name="Badge2" descr="Status Badge 2"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:blipFill><a:blip r:embed="rId3"/></pic:blipFill></pic:pic>
            </a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
      <w:r>
        <w:drawing>
          <wp:inline><wp:extent cx="381000" cy="381000"/><wp:docPr id="1" name="BrokenImg"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:blipFill><a:blip r:embed="rId99"/></pic:blipFill></pic:pic>
            </a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>

    <w:p><w:r><w:br w:type="page"/></w:r></w:p>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:bookmarkStart w:id="1" w:name="sec_metrics"/>
      <w:r><w:t>2. Forensic Metrics Table</w:t></w:r>
    </w:p>

    <w:tbl>
      <w:tblPr>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="334155"/>
          <w:bottom w:val="single" w:sz="6" w:color="334155"/>
          <w:left w:val="single" w:sz="6" w:color="334155"/>
          <w:right w:val="single" w:sz="6" w:color="334155"/>
          <w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/>
          <w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Layer</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Fault Injected</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Autonomous Fix</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>PKZIP / OPC</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Trailing garbage, missing TargetMode, spaces in URI</w:t></w:r></w:p></w:tc>
        <w:tc/>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Table missing tblGrid &amp; empty cell above (spanned 2 cols)</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Repaired automatically</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>3. Verification Results</w:t></w:r>
    </w:p>
    <w:p>
      <w:bookmarkEnd w:id="999"/>
      <w:r><w:t xml:space="preserve">Return to </w:t></w:r>
      <w:hyperlink w:anchor="sec_overview"><w:r><w:t>Section 1 Overview</w:t></w:r></w:hyperlink>
      <w:r><w:t xml:space="preserve"> — and verify unclosed field repair: </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF sec_overview \\h </w:instrText></w:r>
    </w:p>

    <w:sectPr>
      <w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="540" w:footer="540"/>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:headerReference w:type="default" r:id="rId4"/>
      <w:footerReference w:type="default" r:id="rId5"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const entries = new Map<string, Uint8Array>([
    ["[Content_Types].xml", encodeUtf8(badContentTypes)],
    ["_rels/.rels", encodeUtf8(rootRels)],
    ["word/_rels/document.xml.rels", encodeUtf8(badDocRels)],
    ["word/document.xml", encodeUtf8(badDocument)],
    ["word/styles.xml", encodeUtf8(badStyles)],
    ["word/numbering.xml", encodeUtf8(badNumbering)],
    ["word/footnotes.xml", encodeUtf8(badFootnotes)],
    ["word/comments.xml", encodeUtf8(commentsXml)],
    ["word/header1.xml", encodeUtf8(headerXml)],
    ["word/footer1.xml", encodeUtf8(footerXml)],
    ["docProps/core.xml", encodeUtf8(badCore)],
    ["word/media/badge.png", pngBytes],
  ]);

  const cleanZip = await buildCanonicalZip(entries);

  // Also inject trailing garbage bytes after EOCD to exercise binary ZIP forensics!
  const withTrailing = new Uint8Array(cleanZip.length + 12);
  withTrailing.set(cleanZip, 0);
  withTrailing.set(encodeUtf8("TRAILINGJUNK"), cleanZip.length);
  void crc32;
  return withTrailing;
}

/**
 * Generates an even harsher binary-level truncated ZIP (EOCD + Central Directory
 * completely chopped off!) so users can test raw LFH carving salvage.
 */
export async function buildTruncatedZipDocx(): Promise<Uint8Array> {
  const full = await buildTortureCorruptDocx();
  // Find Central Directory signature 0x02014b50 and chop off the entire Central Directory + EOCD!
  const view = new DataView(full.buffer);
  for (let i = 0; i + 4 <= full.length; i++) {
    if (view.getUint32(i, true) === 0x02014b50) {
      return full.subarray(0, i);
    }
  }
  return full.subarray(0, Math.floor(full.length * 0.75));
}
