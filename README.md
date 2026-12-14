# docx-doctor

`docx-doctor` diagnoses, autonomously repairs, renders, and exports `.docx` files directly in your browser. It is a single self-contained offline `.html` file (`docx-doctor.html`, ~426 KB) with inline JavaScript and CSS — no server, no CDN, no install, and your document never leaves the page. The UI follows the light-only `teoyujie.org` / Emil Kowalski design system (mechanically verified by `test/style.test.ts`).

Drop any `.docx` file onto the page and without any prompts it:

1. **Salvages and repairs the binary PKZIP container** (EOCD / Central Directory recovery, Local File Header carving when CD/EOCD are missing or truncated, ZIP64 support, prepended/trailing garbage removal, CRC-32 verification & recomputation, path/backslash/Zip-Slip normalization, duplicate entry resolution, and partial RFC 1951 Inflate salvage).
2. **Sanitizes and balances every XML part** (UTF-8/UTF-16 BOM normalization, XML 1.0 §2.2 illegal control character and numeric character reference stripping, bare `&` and HTML entity recovery, duplicate attribute removal, undeclared namespace prefix injection, `mc:Ignorable` repair, and stack-based tag balancing for truncated/mismatched XML streams).
3. **Repairs the ECMA-376 Part 2 OPC graph** (rebuilds/audits `[Content_Types].xml` defaults and overrides, removes stale overrides, repairs `_rels/.rels` and part `.rels`, fixes missing `TargetMode="External"`, percent-encodes illegal spaces/brackets in external URIs, deduplicates relationship IDs, recovers case-mismatched internal targets, cleans dangling internal links, and re-links orphaned WordprocessingML parts).
4. **Repairs ECMA-376 Part 1 WordprocessingML semantics, large tables, broken links/references, and bad figures:**
   - **Broken links:** repairs scheme typos (`htp://`, `htps://`, `http:/`), bare domains (`doi.org/...`), bare email addresses (`mailto:`), backslashes and unescaped spaces/brackets in external URIs, missing `TargetMode="External"`, wrong relationship `Type` URIs, empty invisible hyperlinks, nested `<w:hyperlink>` flattening, and `HYPERLINK` field instructions (both external URLs and `\l` internal anchors).
   - **Broken references:** package-wide bookmark/heading/caption/footnote indexing across `document.xml`, headers, footers, footnotes, and endnotes; proper nested field stacks (handling real Word `TOC` containing `HYPERLINK` + `PAGEREF`); heals deleted `_Ref...` and `_Toc...` bookmarks by matching Figure/Table/Equation captions and headings and auto-inserting missing bookmarks; evaluates `SEQ` counters (`SEQ Figure`/`SEQ Table`), refreshes stale out-of-sync `REF` display text, supports `NOTEREF`/`STYLEREF`/`TITLE`/`AUTHOR`/`SUBJECT`, and stamps exact two-pass computed `PAGEREF` page numbers back into the repaired `.docx`.
   - **Large & complex tables:** mandatory trailing `<w:p>` inside `<w:tc>` and `<w:txbxContent>`, `<w:tblGrid>` reconstruction, legacy `<w:hMerge>` -> `<w:gridSpan>` normalization, `<w:gridBefore>`/`<w:gridAfter>` row offsets, `w:type="pct"` proportional widths, proportional wide-table scaling in HTML & PDF, recursive nested tables in PDF, page-break-safe `vMerge` clamping, multi-page splitting for giant (>1-page) table rows, and repeated `tblHeader` rows.
   - **Bad figures & binary media:** magic-byte format sniffing (fixes misnamed `.png`/`.jpg` MIME overrides), salvages truncated JPEGs (missing `0xFFD9` EOI) and truncated PNGs (missing `IEND`), detects 0-byte/corrupt media and replaces broken `a:blip`/`v:imagedata` safely, fixes incomplete `<wp:anchor>` required attributes and off-page `posOffset`, deduplicates `wp:docPr` IDs, scales oversized `wp:extent` proportionally and syncs `a:xfrm/a:ext`, resets collapsed `a:srcRect` crops, renders legacy VML `<w:pict>` figures, emits accurate PDF `/DeviceGray`/`/DeviceRGB`/`/DeviceCMYK` JPEG ColorSpaces, and renders crisp vector placeholder boxes for legacy EMF/WMF/TIFF figures (while preserving them losslessly in `.docx`).
5. **Preserves Word 365 formatting losslessly & renders full-fidelity HTML/PDF:** untouched valid XML, `.rels`, `styles.xml`, `theme1.xml`, `numbering.xml`, charts, and embedded `.xlsx` payloads are preserved **byte-for-byte** in the saved `.docx` (respecting `CT_Numbering` `<w:numIdMacAtCleanup>` ordering, Word 2010+ `w14:*`/`w15:*` extensions before `*PrChange`, multi-paragraph TOC `fldChar` stacks, percent-encoded OPC targets, and Strict OOXML). The shared layout engine resolves `word/theme/theme1.xml` theme colors (with ECMA-376 `themeTint`/`themeShade` & `pct` shading) and theme fonts (`majorHAnsi`/`minorHAnsi`), full conditional table styles (`<w:tblStylePr>` + `<w:tblLook>`), style-inherited `<w:numPr>` & `<w:lvl><w:rPr>` list styling, rich `<w:txbxContent>` callout boxes, paragraph left/right borders, and table cell `vAlign` — with toggleable Word-style formatting marks (`¶`, `·`, `°`, `→`, `↵`, `¤`, page/column/section breaks, bookmark brackets `[ ]`, hidden text, and `{ }` field codes).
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
bun test            # Unit, adversarial idempotence & Kowalski CSS invariant tests
bun run bench       # Stage-by-stage performance benchmark (1 MB XML / 6,050 paras / 4,000 cells / 164 PDF pages)
bun run build       # Bundles src/ into single offline docx-doctor.html + docs/index.html

# External oracle suite: runs docx-doctor.html in real headless Google Chrome via file://
# and validates outputs with unzip -t, xmllint, lxml XSD, python-docx, macOS textutil, pdfinfo, pdftotext, pypdf strict=True & PDFium
uv run --with lxml --with python-docx --with pypdf --with pillow --with websockets --with pypdfium2 python3 scripts/verify-oracles.py
```

## Pure TypeScript Performance

Measured via `bun run bench` on a synthetic 1.02 MB corrupt `word/document.xml` (2,050 body paragraphs, 400×10 = 4,000 table cells, 150 broken external links, 2,000 broken cross-references, 2,808 repairs, 164-page native vector PDF):

| Stage | Median Time | Key Pure-TS Optimizations |
| --- | ---: | --- |
| `zipParse` | 2.4 ms | Direct `DataView` header scan, CD-range-aware carving skip, OLE2/encrypted CFBF detection |
| `xmlOpc` | 5.6 ms | 128-byte ASCII LUT charCode tokenizer, cached `el.ln`, dirty-part tracking for byte-for-byte lossless pass-through |
| `wmlRepair` | 10.2 ms | Single-pass DFS collector, O(1) XSD sequence rank `Map`s, copy-on-write node walkers, story-level field stack |
| `model` | 3.5 ms | Pre-cached per-part relationship lookup maps, cached theme & conditional table style cascades |
| `pdf` (165 pg) | 42.1 ms | Zero-alloc ASCII AFM width & literal-string fast paths, coalesced `BT...Tj ET` runs, batched `re S` cell borders, parallel zlib stream compression |
| `html` | 8.5 ms | Delta-only inline styles + slice-based formatting-mark emitter |
| `zipWrite` | 7.3 ms | Canonical OPC-ordered writer with verbatim untouched XML pass-through |
| **Total** | **79.1 ms** | **10.5× faster** than initial baseline (830.2 ms) |

## Architecture

| File | Responsibility |
| --- | --- |
| `src/zip.ts` | Raw PKZIP binary parser, EOCD/CD/ZIP64 reader, LFH carver, pure-JS partial RFC 1951 Inflate, CRC-32, canonical ZIP writer |
| `src/xml.ts` | Encoding/BOM normalizer, XML 1.0 §2.2 sanitizer, entity/attribute repair, stack-based tag balancer, namespace injector, AST serializer |
| `src/opc.ts` | ECMA-376 Part 2 `[Content_Types].xml` and `.rels` graph validator/repairer, `TargetMode="External"` & RFC 3986 URI encoder |
| `src/media.ts` | Magic-byte binary image forensics, JPEG ColorSpace/SOF & EOI salvage, PNG chunk/IEND salvage, EMF/WMF/TIFF detection |
| `src/wml-repair.ts` | ECMA-376 Part 1 XSD ordering, large tables (`hMerge`/`gridBefore`), bad figures (`wp:anchor`/`srcRect`/extent), package-wide bookmarks/captions/`SEQ`/hyperlinks/nested fields |
| `src/model.ts` | Shared resolved OOXML document model (style/table-style cascade, multi-level numbering counters, `vMerge`/`gridSpan`, tab stops, headers/footers, notes) |
| `src/renderer.ts` | High-fidelity HTML renderer with formatting marks overlay, live anchors, and standalone HTML exporter |
| `src/pdf.ts` | Two-pass native vector PDF 1.7 layout engine & binary writer (`/URI`, `/Dest` GoTo links, hierarchical `/Outlines`, `/Names /Dests`, JPEG/Flate images) |
| `src/engine.ts` | Autonomous 6-stage orchestrator |
| `src/samples.ts` | Built-in 20+ fault torture-test & truncated-ZIP `.docx` fixture generators |
| `src/main.ts`, `src/styles.css` | Offline UI & `window.docxDoctor` API |
| `build.ts` | Single-file inline bundler producing `docx-doctor.html` and `docs/index.html` |
