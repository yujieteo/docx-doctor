import { buildDocModel } from "../src/model";
import { repairOpcPackage, serializeContentTypes, serializeRels } from "../src/opc";
import { generateNativePdf } from "../src/pdf";
import { renderDocModelToHtml } from "../src/renderer";
import { repairWordprocessingML } from "../src/wml-repair";
import { serializeXml } from "../src/xml";
import { buildCanonicalZip, encodeUtf8, parseAndSalvageZip } from "../src/zip";

// Deterministic large-document benchmark: 2,050 paragraphs + 400x10 table (4,000 cells) + 150 broken links + 2,000 broken refs
const rels = ['<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'];
for (let i = 1; i <= 150; i++) {
  rels.push(`<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="htps://example.org/doc ${i}/page [${i}].html"/>`);
}
rels.push("</Relationships>");

const body: string[] = [];
for (let h = 1; h <= 50; h++) {
  body.push(`<w:p><w:pPr><w:jc w:val="left"/><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${h}" w:name="sec_${h}"/><w:r><w:rPr><w:sz w:val="28"/><w:b/></w:rPr><w:t>Section ${h}: Architecture &amp; Analysis</w:t></w:r><w:bookmarkEnd w:id="${h}"/></w:p>`);
  for (let p = 0; p < 40; p++) {
    const refIdx = ((h + p) % 50) + 1;
    const linkIdx = ((h * 3 + p) % 150) + 1;
    body.push(`<w:p><w:r><w:t xml:space="preserve">Paragraph ${h}.${p}: Detailed technical prose with R&D notes, references to </w:t></w:r><w:fldSimple w:instr="REF sec_${refIdx} \\h"><w:r><w:t>Error! Reference source not found.</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> and </w:t></w:r><w:hyperlink r:id="rId${linkIdx}"><w:r><w:t>External Link ${linkIdx}</w:t></w:r></w:hyperlink><w:r><w:t>.</w:t></w:r></w:p>`);
  }
}
const tblRows = [`<w:tr><w:trPr><w:tblHeader/></w:trPr>${Array.from({ length: 10 }, (_, c) => `<w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Col ${c + 1}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`];
for (let r = 0; r < 400; r++) {
  tblRows.push(`<w:tr>${Array.from({ length: 10 }, (_, c) => `<w:tc>${c === 9 ? "" : `<w:p><w:r><w:t>Row ${r + 1} Col ${c + 1} metric value</w:t></w:r></w:p>`}</w:tc>`).join("")}</w:tr>`);
}
body.push(`<w:tbl>${tblRows.join("")}</w:tbl>`);

const docXml = `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body.join("")}</w:body></w:document>`;
const rawZip = await buildCanonicalZip(
  new Map([
    ["word/document.xml", encodeUtf8(docXml)],
    ["word/_rels/document.xml.rels", encodeUtf8(rels.join(""))],
  ]),
);

const runOnce = async () => {
  const diags: import("../src/types").Diagnostic[] = [];
  const t0 = performance.now();
  const ze = await parseAndSalvageZip(rawZip, diags);
  const entries = new Map<string, Uint8Array>();
  for (const [k, v] of ze) entries.set(k, v.data);
  const t1 = performance.now();
  const opc = repairOpcPackage(entries, diags, "full");
  const t2 = performance.now();
  const wml = repairWordprocessingML(opc, entries, diags, "full");
  const t3 = performance.now();
  const model = buildDocModel(opc, entries, wml.bookmarks, wml.headingAnchors, wml.mediaInfo);
  const t4 = performance.now();
  const pdf = await generateNativePdf(model);
  const t5 = performance.now();
  const html = renderDocModelToHtml(model, { bookmarkPages: pdf.bookmarkPages, totalPages: pdf.pageCount });
  const t6 = performance.now();
  const outEntries = new Map<string, Uint8Array>();
  for (const [n, root] of opc.xmlDocs) {
    if (n !== "[Content_Types].xml" && !n.endsWith(".rels")) outEntries.set(n, encodeUtf8(serializeXml(root, true)));
  }
  for (const [rp, list] of opc.rels) outEntries.set(rp, encodeUtf8(serializeRels(list)));
  outEntries.set("[Content_Types].xml", encodeUtf8(serializeContentTypes(opc.contentTypes)));
  const fixedZip = await buildCanonicalZip(outEntries);
  const t7 = performance.now();
  const mem = process.memoryUsage();
  return {
    zipParse: +(t1 - t0).toFixed(1),
    xmlOpc: +(t2 - t1).toFixed(1),
    wmlRepair: +(t3 - t2).toFixed(1),
    model: +(t4 - t3).toFixed(1),
    pdf: +(t5 - t4).toFixed(1),
    html: +(t6 - t5).toFixed(1),
    zipWrite: +(t7 - t6).toFixed(1),
    total: +(t7 - t0).toFixed(1),
    diags: diags.length,
    pages: pdf.pageCount,
    heapMB: +(mem.heapUsed / 1048576).toFixed(1),
    fixedZipKB: +(fixedZip.length / 1024).toFixed(1),
    pdfKB: +(pdf.pdfBytes.length / 1024).toFixed(1),
    htmlKB: +(html.length / 1024).toFixed(1),
  };
};

await runOnce(); // JIT warmup
const runs = [];
for (let i = 0; i < 5; i++) {
  const r = await runOnce();
  runs.push(r);
  console.log(`Run ${i + 1}:`, JSON.stringify(r));
}
const median = (arr: number[]) => [...arr].sort((a, b) => a - b)[Math.floor(arr.length / 2)];
console.log(
  "MEDIAN:",
  JSON.stringify({
    zipParse: median(runs.map((r) => r.zipParse)),
    xmlOpc: median(runs.map((r) => r.xmlOpc)),
    wmlRepair: median(runs.map((r) => r.wmlRepair)),
    model: median(runs.map((r) => r.model)),
    pdf: median(runs.map((r) => r.pdf)),
    html: median(runs.map((r) => r.html)),
    zipWrite: median(runs.map((r) => r.zipWrite)),
    total: median(runs.map((r) => r.total)),
    heapMB: median(runs.map((r) => r.heapMB)),
  }),
);
