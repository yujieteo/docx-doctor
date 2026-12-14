# docx-doctor

`docx-doctor` diagnoses, autonomously repairs, renders, and exports `.docx` files directly in your browser. It is a single self-contained offline `.html` file (`docx-doctor.html`, ~320 KB) with inline JavaScript and CSS — no server, no CDN, no install, and your document never leaves the page.

Drop any `.docx` file onto the page and without any prompts it:

1. **Salvages and repairs the binary PKZIP container** (EOCD / Central Directory recovery, Local File Header carving when CD/EOCD are missing or truncated, ZIP64 support, prepended/trailing garbage removal, CRC-32 verification & recomputation, path/backslash/Zip-Slip normalization, duplicate entry resolution, and partial RFC 1951 Inflate salvage).
2. **Sanitizes and balances every XML part** (UTF-8/UTF-16 BOM normalization, XML 1.0 §2.2 illegal control character and numeric character reference stripping, bare `&` and HTML entity recovery, duplicate attribute removal, undeclared namespace prefix injection, `mc:Ignorable` repair, and stack-based tag balancing for truncated/mismatched XML streams).
3. **Repairs the ECMA-376 Part 2 OPC graph** (rebuilds/audits `[Content_Types].xml` defaults and overrides, removes stale overrides, repairs `_rels/.rels` and part `.rels`, fixes missing `TargetMode="External"`, percent-encodes illegal spaces/brackets in external URIs, deduplicates relationship IDs, recovers case-mismatched internal targets, cleans dangling internal links, and re-links orphaned WordprocessingML parts).
4. **Repairs ECMA-376 Part 1 WordprocessingML semantics** (canonical XSD `<xsd:sequence>` ordering for `w:pPr`/`w:rPr`/`w:tblPr`/`w:tcPr`/`w:sectPr`, mid-body `w:sectPr` relocation, mandatory trailing `<w:p>` inside `<w:tc>` and `<w:txbxContent>`, `<w:tblGrid>` reconstruction, `w:gridSpan`/`w:vMerge` repair, global unique `wp:docPr` IDs, binary PNG/JPEG/GIF/BMP dimension recovery for zero `wp:extent`, broken `a:blip`/`v:imagedata` cleanup, `styles.xml` `w:basedOn` cycle breaking, `numbering.xml` XSD ordering and missing `abstractNumId` synthesis, `settings.xml` dangling `attachedTemplate` cleanup, duplicate/missing footnote/endnote/comment IDs and ranges, bookmark ID/name/balance repair, nested/dangling hyperlink recovery, complex/simple field balancing, and live `REF`/`PAGEREF`/`HYPERLINK` cross-reference resolution clearing stale `"Error! Reference source not found."` text).
5. **Renders full-fidelity HTML** with toggleable Word-style formatting marks (`¶`, `·`, `°`, `→`, `↵`, `¤`, page/column/section breaks, bookmark brackets `[ ]`, hidden text, and `{ }` field codes), document outline sidebar, live clickable external hyperlinks, internal cross-reference jumps, tables with `colspan`/`rowspan`, embedded images, footnotes, endnotes, comments, and OMML math.
6. **Exports both a canonical fixed `.docx` and a native vector PDF 1.7 `.pdf`** (built directly in inline JS with selectable text streams, accurate Type-1 AFM font metrics, tables, embedded JPEG/PNG images, two-pass exact `PAGE`/`NUMPAGES`/`PAGEREF` pagination, clickable `/Annot /Subtype /Link` external `/URI` actions, clickable internal `/Dest` GoTo cross-reference links, hierarchical PDF `/Outlines`, and `/Names /Dests` named destinations).

## Use

- **Live in browser (GitHub Pages):** [https://yujieteo.github.io/docx-doctor/](https://yujieteo.github.io/docx-doctor/)
- **Offline single file:** Download [`docx-doctor.html`](https://github.com/yujieteo/docx-doctor/releases/latest/download/docx-doctor.html) (or open `docx-doctor.html` directly from this repository) in Chrome, Edge, Firefox, or Safari via `file://`.

Click **Open .docx** (or drag and drop any `.docx` onto the page), or click **Load Torture-Test Corrupt .docx** / **Load Truncated-ZIP Salvage .docx** to test immediately. Then click **Export Fixed .docx**, **Export Fixed .pdf**, **Export .html**, or **Report .json**.

## Script the page

The page exposes `window.docxDoctor` for automation and verification harnesses:

- `window.docxDoctor.diagnoseAndRepair(uint8ArrayOrFile, filename?)` — runs the complete repair, HTML render, and PDF build pipeline and returns `{ filename, diagnostics, bookmarks, hyperlinks, crossRefs, stats, fixedDocxBytes, fixedPdfBytes, renderedHtml, standaloneHtml, packageEntries, originalXml, repairedXml, rels, outline }`.
- `window.docxDoctor.openFile(file)` — loads a `File` into the UI and resolves with the `RepairResult`.
- `window.docxDoctor.loadSample("torture" | "truncated")` — loads a built-in corrupt fixture.
- `window.docxDoctor.setShowFormattingMarks(boolean)` / `window.docxDoctor.setShowFieldCodes(boolean)` — toggles formatting marks or field codes.

## Build & External Oracle Verification

Requires [Bun](https://bun.sh) for building and unit tests, plus `uv`, `unzip`, `xmllint`, `pdfinfo`, `pdftotext`, and Google Chrome for the external oracle suite:

```bash
bun run typecheck   # Strict TypeScript check
bun test            # Unit & adversarial idempotence tests
bun run build       # Bundles src/ into single offline docx-doctor.html + docs/index.html

# External oracle suite: runs docx-doctor.html in real headless Google Chrome via file://
# and validates outputs with unzip -t, xmllint, lxml, python-docx, pdfinfo, pdftotext, and pypdf strict=True
uv run --with lxml --with python-docx --with pypdf --with pillow --with websockets python3 scripts/verify-oracles.py
```

## Architecture

| File | Responsibility |
| --- | --- |
| `src/zip.ts` | Raw PKZIP binary parser, EOCD/CD/ZIP64 reader, LFH carver, pure-JS partial RFC 1951 Inflate, CRC-32, canonical ZIP writer |
| `src/xml.ts` | Encoding/BOM normalizer, XML 1.0 §2.2 sanitizer, entity/attribute repair, stack-based tag balancer, namespace injector, AST serializer |
| `src/opc.ts` | ECMA-376 Part 2 `[Content_Types].xml` and `.rels` graph validator/repairer, `TargetMode="External"` & RFC 3986 URI encoder |
| `src/wml-repair.ts` | ECMA-376 Part 1 XSD sequence ordering, tables, DrawingML, styles, numbering, settings, bookmarks, hyperlinks, complex/simple fields & cross-refs |
| `src/model.ts` | Shared resolved OOXML document model (style/table-style cascade, multi-level numbering counters, `vMerge`/`gridSpan`, tab stops, headers/footers, notes) |
| `src/renderer.ts` | High-fidelity HTML renderer with formatting marks overlay, live anchors, and standalone HTML exporter |
| `src/pdf.ts` | Two-pass native vector PDF 1.7 layout engine & binary writer (`/URI`, `/Dest` GoTo links, hierarchical `/Outlines`, `/Names /Dests`, JPEG/Flate images) |
| `src/engine.ts` | Autonomous 6-stage orchestrator |
| `src/samples.ts` | Built-in 20+ fault torture-test & truncated-ZIP `.docx` fixture generators |
| `src/main.ts`, `src/styles.css` | Offline UI & `window.docxDoctor` API |
| `build.ts` | Single-file inline bundler producing `docx-doctor.html` and `docs/index.html` |
