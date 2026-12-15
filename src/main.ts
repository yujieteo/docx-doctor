import { diagnoseAndRepairDocx } from "./engine";
import { sanitizeAnchorId } from "./renderer";
import { buildTortureCorruptDocx, buildTruncatedZipDocx } from "./samples";
import type { Diagnostic, RepairMode, RepairOptions, RepairResult } from "./types";
import { crc32 } from "./zip";

const APP_VERSION = "2.2.0";

type TabId = "preview" | "diagnostics" | "links" | "package";

let activeRunSeq = 0;

function sameSet(a: ReadonlySet<string>, b: ReadonlySet<string>): boolean {
  if (a.size !== b.size) return false;
  for (const x of a) if (!b.has(x)) return false;
  return true;
}

function fmtExactBytes(n: number): string {
  return `${n.toLocaleString("en-US")} B`;
}

interface AppState {
  result: RepairResult | null;
  lastBytes: Uint8Array | null;
  lastFilename: string | null;
  repairMode: RepairMode;
  selectedDocxIds: Set<string>;
  selectedPdfIds: Set<string>;
  usingCustomSelection: boolean;
  busy: boolean;
  error: string | null;
  activeTab: TabId;
  showFormattingMarks: boolean;
  showFieldCodes: boolean;
  zoom: number;
  filterSeverity: string;
  filterLayer: string;
  selectedPart: string;
  toastMsg: string | null;
}

const state: AppState = {
  result: null,
  lastBytes: null,
  lastFilename: null,
  repairMode: "critical",
  selectedDocxIds: new Set<string>(),
  selectedPdfIds: new Set<string>(),
  usingCustomSelection: false,
  busy: false,
  error: null,
  activeTab: "preview",
  showFormattingMarks: true,
  showFieldCodes: false,
  zoom: 1,
  filterSeverity: "all",
  filterLayer: "all",
  selectedPart: "word/document.xml",
  toastMsg: null,
};

let toastTimer: ReturnType<typeof setTimeout> | null = null;
function showToast(msg: string) {
  state.toastMsg = msg;
  if (toastTimer) clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    state.toastMsg = null;
    const el = document.getElementById("toastHost");
    if (el) el.innerHTML = "";
  }, 2800);
  const el = document.getElementById("toastHost");
  if (el) el.innerHTML = `<div class="toast" role="status"><span class="toast-dot"></span><span>${esc(msg)}</span></div>`;
}

function esc(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / (1024 * 1024)).toFixed(2)} MB`;
}

function downloadBlob(bytes: Uint8Array | string, filename: string, mime: string) {
  const blob = new Blob([bytes as unknown as BlobPart], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.rel = "noopener";
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function printStandaloneHtml(html: string) {
  const existing = document.getElementById("docxDoctorPrintFrame");
  if (existing) existing.remove();
  const iframe = document.createElement("iframe");
  iframe.id = "docxDoctorPrintFrame";
  iframe.style.position = "fixed";
  iframe.style.right = "0";
  iframe.style.bottom = "0";
  iframe.style.width = "0";
  iframe.style.height = "0";
  iframe.style.border = "0";
  iframe.style.visibility = "hidden";
  document.body.appendChild(iframe);
  const doc = iframe.contentDocument ?? iframe.contentWindow?.document;
  if (!doc || !iframe.contentWindow) {
    iframe.remove();
    showToast("Print dialog unavailable in this browser context.");
    return;
  }
  doc.open();
  doc.write(html);
  doc.close();
  // Wait for embedded images/SVG to settle before triggering native Print / Save as PDF
  const triggerPrint = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(() => iframe.remove(), 60000);
    }
  };
  if (doc.readyState === "complete") {
    setTimeout(triggerPrint, 80);
  } else {
    iframe.onload = () => setTimeout(triggerPrint, 80);
  }
}

function formatXmlPretty(xml: string): string {
  // Light readable indentation for XML inspector without mutating text nodes
  return xml.replace(/(>)(<)(\/?)/g, "$1\n$2$3");
}

function baseNameNoExt(filename: string): string {
  return filename.replace(/\.docx$/i, "") || "document";
}

async function processBytes(bytes: Uint8Array, filename: string, options?: RepairOptions): Promise<RepairResult> {
  const runSeq = ++activeRunSeq;
  const mode = options?.mode ?? state.repairMode;
  state.repairMode = mode;
  state.lastBytes = bytes;
  state.lastFilename = filename;
  const hasExplicitIds = Boolean(options?.docxRepairIds || options?.pdfRepairIds);
  state.usingCustomSelection = hasExplicitIds;
  state.busy = true;
  state.error = null;
  render();
  try {
    const res = await diagnoseAndRepairDocx(bytes, filename, {
      mode,
      docxRepairIds: options?.docxRepairIds,
      pdfRepairIds: options?.pdfRepairIds,
      reusePdfFrom: options?.reusePdfFrom,
    });
    if (runSeq !== activeRunSeq) return res; // Discard stale out-of-order async run!
    state.result = res;
    state.selectedDocxIds = new Set(res.appliedDocxIds);
    state.selectedPdfIds = new Set(res.appliedPdfIds);
    state.selectedPart = res.repairedXml.has("word/document.xml")
      ? "word/document.xml"
      : Array.from(res.repairedXml.keys())[0] ?? "[Content_Types].xml";
    return res;
  } catch (err) {
    if (runSeq === activeRunSeq) {
      state.error = err instanceof Error ? err.message : String(err);
    }
    throw err;
  } finally {
    if (runSeq === activeRunSeq) {
      state.busy = false;
      render();
    }
  }
}

async function applyCustomSelection(nextDocxIds: Set<string>, nextPdfIds: Set<string>, toast?: string): Promise<RepairResult | null> {
  if (!state.lastBytes || !state.lastFilename) return null;
  const prevResult = state.result;
  const prevPdfIds = state.selectedPdfIds;
  const pdfUnchanged = prevResult !== null && sameSet(prevPdfIds, nextPdfIds);

  state.selectedDocxIds = new Set(nextDocxIds);
  state.selectedPdfIds = new Set(nextPdfIds);
  state.usingCustomSelection = true;

  // Instant (<1 ms) zero-reparse fast path when 0 .docx repairs are selected & .pdf selection is unchanged!
  if (nextDocxIds.size === 0 && pdfUnchanged && prevResult) {
    activeRunSeq++;
    const origBytes = state.lastBytes;
    const updatedDiags = prevResult.diagnostics.map((d) => {
      if (d.layer === "pdf") return d;
      const skippedMsg =
        d.selectable !== false && d.severity !== "info" && !d.fixApplied.startsWith("Skipped") && !d.fixApplied.startsWith("Audit")
          ? `Skipped (unchecked) — would apply: ${d.fixApplied}`
          : d.fixApplied;
      return {
        ...d,
        repaired: false,
        appliedToDocx: false,
        fixApplied: skippedMsg,
      };
    });
    const unchangedXml = new Map<string, string>(prevResult.originalXml);
    state.result = {
      ...prevResult,
      diagnostics: updatedDiags,
      modifiedDocxParts: [],
      appliedDocxIds: [],
      fixedDocxBytes: origBytes,
      repairedXml: unchangedXml,
      stats: {
        ...prevResult.stats,
        repairedDocxBytes: origBytes.byteLength,
        repairedCount: 0,
        unrepairedCount: updatedDiags.filter((d) => d.layer !== "pdf").length,
      },
    };
    state.busy = false;
    state.error = null;
    render();
    if (toast) showToast(toast);
    return state.result;
  }

  try {
    const res = await processBytes(state.lastBytes, state.lastFilename, {
      mode: state.repairMode,
      docxRepairIds: state.selectedDocxIds,
      pdfRepairIds: state.selectedPdfIds,
      reusePdfFrom: pdfUnchanged && prevResult ? prevResult : undefined,
    });
    if (toast) showToast(toast);
    return res;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    showToast(`Error applying selection: ${msg}`);
    return null;
  }
}

async function openFile(file: File): Promise<RepairResult> {
  const buf = await file.arrayBuffer();
  const bytes = new Uint8Array(buf);
  // Default on UI file open: 0 repairs applied (100% original bytes) until user explicitly declares repairs!
  return processBytes(bytes, file.name, {
    mode: state.repairMode,
    docxRepairIds: [],
    pdfRepairIds: [],
  });
}

function jumpToAnchor(anchorName: string) {
  state.activeTab = "preview";
  render();
  const id = anchorName.startsWith("bm-") || anchorName.startsWith("fn-") || anchorName.startsWith("en-") || anchorName.startsWith("fnref-") || anchorName.startsWith("enref-") || anchorName.startsWith("comment-")
    ? anchorName
    : sanitizeAnchorId(anchorName);
  const el = document.getElementById(id);
  if (el) {
    el.scrollIntoView({ behavior: "smooth", block: "center" });
    el.classList.remove("flash-target");
    void el.offsetWidth;
    el.classList.add("flash-target");
  }
}

function renderTopbar(): string {
  const r = state.result;
  const isZeroMode = Boolean(r && state.usingCustomSelection && r.appliedDocxIds.length === 0 && r.modifiedDocxParts.length === 0);
  return `
  <header class="topbar">
    <div class="brand">
      <h1>docx-doctor</h1>
      <span class="tag">v${APP_VERSION} · Offline OOXML Forensics · Surgical Repair · HTML &amp; Vector PDF</span>
    </div>
    <div class="actions">
      <div class="mode-switch" role="group" aria-label="Repair Mode">
        <button data-mode="none" data-active="${isZeroMode ? "true" : "false"}" ${state.busy ? "disabled" : ""} title="Inspect only — apply 0 repairs so exported .docx is 100% byte-for-byte identical to your original file">0 Repairs (Original)</button>
        <button data-mode="critical" data-active="${!isZeroMode && !state.usingCustomSelection && state.repairMode === "critical" ? "true" : "false"}" ${state.busy ? "disabled" : ""} title="Fix ONLY critical Word-crashing errors (invalid URIs, unclosed fields, fatal XML/ZIP/table bugs); zero formatting edits">Critical Only</button>
        <button data-mode="full" data-active="${!isZeroMode && !state.usingCustomSelection && state.repairMode === "full" ? "true" : "false"}" ${state.busy ? "disabled" : ""} title="Run full exhaustive repair including styling, table layout, figure scaling, and cross-reference rewriting">Full Repair</button>
      </div>
      <input id="fileInput" type="file" accept=".docx,.zip,application/vnd.openxmlformats-officedocument.wordprocessingml.document" style="display:none" />
      <button id="btnOpen" ${state.busy ? "disabled" : ""}>Open .docx</button>
      ${
        r
          ? `
        <button id="btnDlDocx" class="primary" ${state.busy ? "disabled" : ""}>${
          state.busy
            ? "Rebuilding .docx…"
            : r.appliedDocxIds.length === 0 && r.modifiedDocxParts.length === 0
              ? `Export Original .docx (unmodified · ${fmtBytes(r.stats.repairedDocxBytes)})`
              : `Export Fixed .docx (${fmtBytes(r.stats.repairedDocxBytes)})`
        }</button>
        <button id="btnDlPdf" class="accent" ${state.busy ? "disabled" : ""} title="Direct offline vector PDF 1.7 with calibrated Word font metrics, clickable links, outlines, charts, and page-bottom footnotes">Export Fixed .pdf (${fmtBytes(r.stats.repairedPdfBytes)})</button>
        <button id="btnPrintPdf" ${state.busy ? "disabled" : ""} title="Open native browser Print / Save as PDF using your installed system Word fonts (Calibri, Cambria, CJK) with exact @page dimensions">Print / System-Font PDF</button>
        <button id="btnDlHtml" ${state.busy ? "disabled" : ""}>Export .html</button>
        <button id="btnDlReport" ${state.busy ? "disabled" : ""}>Report .json</button>
      `
          : ""
      }
    </div>
  </header>`;
}

function renderDropScreen(): string {
  return `
  <main class="drop-screen">
    <div class="drop-card" id="dropZone">
      <h2>Drop any .docx file to diagnose, repair &amp; export</h2>
      <p>
        Runs 100% locally in your browser with zero server and zero user prompts.
        Recovers broken ZIP containers, repairs malformed XML &amp; OPC relationships, fixes Word-crashing WordprocessingML &amp; cross-references, renders with live formatting marks (¶), and writes native vector PDF with clickable hyperlinks and bookmarks.
      </p>
      <div class="drop-actions">
        <button id="btnDropPick" class="primary">Choose .docx File</button>
        <button id="btnSampleTorture">Load Torture-Test Corrupt .docx</button>
        <button id="btnSampleTruncated">Load Truncated-ZIP Salvage .docx</button>
      </div>
      ${state.busy ? `<p class="mono">Running 6-stage forensic repair &amp; PDF build...</p>` : ""}
      ${state.error ? `<p class="pill pill-crit">${esc(state.error)}</p>` : ""}
      <div class="pipeline-list">
        <div class="pipeline-item">
          <strong>1. Raw PKZIP Salvage</strong>
          <span>EOCD/CD recovery, LFH carving, CRC-32 verification, path &amp; Zip-Slip normalization, partial RFC 1951 inflate.</span>
        </div>
        <div class="pipeline-item">
          <strong>2. XML &amp; OPC Healing</strong>
          <span>Control char stripping, entity escaping, tag balancing, namespace injection, Content_Types &amp; TargetMode="External" repair.</span>
        </div>
        <div class="pipeline-item">
          <strong>3. WML &amp; Cross-Ref Repair</strong>
          <span>XSD child ordering, empty table cells, duplicate wp:docPr IDs, style cycles, bookmarks, hyperlinks &amp; REF/PAGEREF resolution.</span>
        </div>
        <div class="pipeline-item">
          <strong>4. HTML + Native PDF 1.7</strong>
          <span>Toggleable ¶ formatting marks, live internal/external links, two-pass page numbers, PDF /URI &amp; /Dest annotations &amp; /Outlines.</span>
        </div>
      </div>
    </div>
  </main>`;
}

function renderSummaryBar(r: RepairResult): string {
  const s = r.stats;
  const docxCount = r.appliedDocxIds.length;
  const pdfCount = r.appliedPdfIds.length;
  const isExactOriginal = docxCount === 0 && r.modifiedDocxParts.length === 0 && r.fixedDocxBytes.byteLength === s.originalBytes;
  const exactByteInfo = isExactOriginal
    ? `Exact Original: ${fmtExactBytes(s.originalBytes)} (0 B changed)`
    : `${fmtExactBytes(s.originalBytes)} → ${fmtExactBytes(s.repairedDocxBytes)} (${r.modifiedDocxParts.length} part${r.modifiedDocxParts.length === 1 ? "" : "s"} modified)`;
  const modeLabel =
    isExactOriginal
      ? "0 Repairs (Original)"
      : state.usingCustomSelection
        ? "Custom Selection"
        : r.mode === "critical"
          ? "Critical-Only"
          : "Full Repair";
  return `
  <section class="summary-bar">
    <div class="file-meta">
      <span class="file-name">${esc(r.filename)}</span>
      <span class="pill ${isExactOriginal || r.mode === "critical" || state.usingCustomSelection ? "pill-info" : "pill-neutral"}">${modeLabel}</span>
      <span class="pill pill-ok" title="${esc(r.modifiedDocxParts.join(", ") || "All parts 100% byte-for-byte original")}">.docx: ${docxCount} fix${docxCount === 1 ? "" : "es"} · ${exactByteInfo}</span>
      <span class="pill pill-info">.pdf: ${pdfCount} fix${pdfCount === 1 ? "" : "es"}</span>
      ${s.diagnosticsBySeverity.critical > 0 ? `<span class="pill pill-crit">${s.diagnosticsBySeverity.critical} critical</span>` : ""}
      ${s.diagnosticsBySeverity.error > 0 ? `<span class="pill pill-err">${s.diagnosticsBySeverity.error} error</span>` : ""}
      ${s.diagnosticsBySeverity.warning > 0 ? `<span class="pill pill-warn">${s.diagnosticsBySeverity.warning} warn</span>` : ""}
      ${state.error ? `<span class="pill pill-crit">Error: ${esc(state.error)}</span>` : ""}
      ${isExactOriginal && s.diagnosticsBySeverity.critical > 0 ? `<button type="button" class="btn-mini" id="btnApplyCritQuick" ${state.busy ? "disabled" : ""}>Apply ${s.diagnosticsBySeverity.critical} Critical Fix${s.diagnosticsBySeverity.critical === 1 ? "" : "es"}</button>` : ""}
      <button type="button" class="btn-mini" id="btnPickRepairs">Pick &amp; Choose Repairs</button>
    </div>
    <span class="elapsed-meta">${s.pageCount} pg · ${s.paragraphCount} ¶ · ${s.elapsedMs} ms</span>
  </section>`;
}

function renderTabsBar(r: RepairResult): string {
  const tab = (id: TabId, label: string) =>
    `<button class="tab-btn" data-active="${state.activeTab === id ? "true" : "false"}" data-tab="${id}">${label}</button>`;
  return `
  <nav class="tabs-bar">
    <div class="tabs">
      ${tab("preview", "Rendered Document")}
      ${tab("diagnostics", `Diagnostics (${r.diagnostics.length})`)}
      ${tab("links", `Links & Cross-Refs (${r.hyperlinks.length + r.crossRefs.length})`)}
      ${tab("package", `Package & XML (${r.packageEntries.size})`)}
    </div>
    ${
      state.activeTab === "preview"
        ? `
      <div class="preview-controls">
        <button id="btnToggleFm" data-active="${state.showFormattingMarks ? "true" : "false"}" title="Show/Hide Formatting Marks (¶, ·, →, ↵, ¤, bookmarks) [M]">¶ Marks</button>
        <button id="btnToggleFields" data-active="${state.showFieldCodes ? "true" : "false"}" title="Toggle Field Codes ({ REF ... } vs resolved text) [F]">{ } Fields</button>
        <button id="btnZoomOut" title="Zoom out">−</button>
        <span class="zoom-readout">${Math.round(state.zoom * 100)}%</span>
        <button id="btnZoomIn" title="Zoom in">+</button>
      </div>`
        : ""
    }
  </nav>`;
}

function renderPreviewTab(r: RepairResult): string {
  const outlineHtml =
    r.outline.length > 0
      ? `<ul class="outline-list">${r.outline
          .map(
            (o) =>
              `<li class="outline-item" style="padding-left:${(o.level - 1) * 10}px"><a href="#${esc(sanitizeAnchorId(o.anchorId))}" data-jump="${esc(o.anchorId)}"><span>${esc(o.text)}</span>${o.pageNumber ? `<span class="outline-page">p.${o.pageNumber}</span>` : ""}</a></li>`,
          )
          .join("")}</ul>`
      : `<p style="font-size:12px;color:var(--ink-soft);margin:0 0 14px">No headings detected.</p>`;

  const bmsHtml =
    r.bookmarks.length > 0
      ? `<ul class="outline-list">${r.bookmarks
          .map(
            (b) =>
              `<li class="outline-item"><a href="#${esc(sanitizeAnchorId(b.name))}" data-jump="${esc(b.name)}"><span class="mono">${esc(b.name)}</span></a></li>`,
          )
          .join("")}</ul>`
      : `<p style="font-size:12px;color:var(--ink-soft);margin:0">No bookmarks.</p>`;

  const rootClasses = [
    state.showFormattingMarks ? "show-fm" : "",
    state.showFieldCodes ? "show-fields" : "",
  ]
    .filter(Boolean)
    .join(" ");

  return `
  <div class="preview-shell">
    <aside class="outline-sidebar">
      <div class="sidebar-heading">Document Outline</div>
      ${outlineHtml}
      <div class="sidebar-heading">Bookmarks (${r.bookmarks.length})</div>
      ${bmsHtml}
    </aside>
    <div class="preview-canvas ${rootClasses}" id="previewCanvas">
      <div style="transform:scale(${state.zoom});transform-origin:top center;">
        ${r.renderedHtml}
      </div>
    </div>
  </div>`;
}

function severityPill(sev: Diagnostic["severity"]): string {
  const cls = sev === "critical" ? "pill-crit" : sev === "error" ? "pill-err" : sev === "warning" ? "pill-warn" : "pill-info";
  return `<span class="pill ${cls}">${sev}</span>`;
}

function renderDiagnosticsTab(r: RepairResult): string {
  const filtered = r.diagnostics.filter((d) => {
    if (state.filterSeverity !== "all" && d.severity !== state.filterSeverity) return false;
    if (state.filterLayer !== "all" && d.layer !== state.filterLayer) return false;
    return true;
  });

  const sevBtn = (s: string, label: string) =>
    `<button data-active="${state.filterSeverity === s ? "true" : "false"}" data-fsev="${s}">${label}</button>`;
  const layBtn = (l: string, label: string) =>
    `<button data-active="${state.filterLayer === l ? "true" : "false"}" data-flay="${l}">${label}</button>`;

  const modPartsLabel =
    r.modifiedDocxParts.length === 0
      ? `0 parts modified — exported .docx is 100% byte-for-byte original (${fmtExactBytes(r.stats.originalBytes)} · CRC 0x${crc32(r.fixedDocxBytes).toString(16).toUpperCase().padStart(8, "0")})`
      : `Exported .docx surgically modifies ONLY: ${r.modifiedDocxParts.join(", ")} (all untouched ZIP streams copied verbatim)`;

  const dis = state.busy ? "disabled" : "";
  return `
  <div class="panel-container">
    <div class="selection-bar">
      <div class="selection-group">
        <span class="filter-label">Apply to .docx (${r.appliedDocxIds.length}):</span>
        <button type="button" class="btn-mini" data-preset="docx-none" ${dis}>None (0)</button>
        <button type="button" class="btn-mini" data-preset="docx-critical" ${dis}>Critical Only</button>
        <button type="button" class="btn-mini" data-preset="docx-all" ${dis}>All</button>
      </div>
      <div class="selection-group">
        <span class="filter-label">Apply to .pdf (${r.appliedPdfIds.length}):</span>
        <button type="button" class="btn-mini" data-preset="pdf-sync" ${dis}>Match .docx</button>
        <button type="button" class="btn-mini" data-preset="pdf-none" ${dis}>None (0)</button>
        <button type="button" class="btn-mini" data-preset="pdf-critical" ${dis}>Critical Only</button>
        <button type="button" class="btn-mini" data-preset="pdf-all" ${dis}>All</button>
      </div>
      <div class="selection-parts mono">${esc(modPartsLabel)}</div>
    </div>
    <div class="filter-row">
      <span class="filter-label">Severity:</span>
      ${sevBtn("all", "All")}
      ${sevBtn("critical", "Critical")}
      ${sevBtn("error", "Error")}
      ${sevBtn("warning", "Warning")}
      ${sevBtn("info", "Info")}
      <span class="filter-label" style="margin-left:8px">Layer:</span>
      ${layBtn("all", "All")}
      ${layBtn("zip", "ZIP")}
      ${layBtn("xml", "XML")}
      ${layBtn("opc", "OPC")}
      ${layBtn("wml", "WML")}
      ${layBtn("crossref", "Cross-Ref")}
      ${layBtn("media", "Media")}
      ${layBtn("pdf", "PDF")}
    </div>
    <table class="diag-table">
      <thead>
        <tr>
          <th class="col-check" title="Apply this repair to Export Fixed .docx">.docx</th>
          <th class="col-check" title="Apply this repair to Preview &amp; Export Fixed .pdf">.pdf</th>
          <th>ID</th>
          <th>Severity</th>
          <th>Layer / Part</th>
          <th>Where in Word &amp; Issue</th>
          <th>Repair Status</th>
        </tr>
      </thead>
      <tbody>
        ${filtered
          .map((d) => {
            const canToggle = d.selectable !== false && d.layer !== "pdf" && d.severity !== "info";
            const inDocx = Boolean(d.appliedToDocx);
            const inPdf = Boolean(d.appliedToPdf);
            return `
          <tr class="${!inDocx && !inPdf && canToggle ? "diag-row-skipped" : ""}">
            <td class="col-check">
              ${
                canToggle
                  ? `<input type="checkbox" class="repair-chk" data-toggle-docx="${esc(d.id)}" ${inDocx ? "checked" : ""} ${dis} aria-label="Apply ${esc(d.id)} to .docx" />`
                  : `<span class="mono" style="color:var(--muted)">—</span>`
              }
            </td>
            <td class="col-check">
              ${
                canToggle
                  ? `<input type="checkbox" class="repair-chk" data-toggle-pdf="${esc(d.id)}" ${inPdf ? "checked" : ""} ${dis} aria-label="Apply ${esc(d.id)} to .pdf" />`
                  : `<span class="mono" style="color:var(--muted)">—</span>`
              }
            </td>
            <td class="mono" style="white-space:nowrap">${esc(d.id)}</td>
            <td>${severityPill(d.severity)}</td>
            <td>
              <span class="pill pill-neutral">${esc(d.layer.toUpperCase())}</span>
              <div class="mono" style="margin-top:4px">${esc(d.part)}</div>
            </td>
            <td>
              <div class="mono" style="color:var(--muted);margin-bottom:2px">${esc(d.rule)}</div>
              <div>${esc(d.message)}</div>
              ${
                d.location || d.contextText
                  ? `<div class="diag-context">
                      ${d.location ? `<div class="diag-loc"><strong>Where in Word:</strong> ${esc(d.location)}</div>` : ""}
                      ${d.contextText ? `<div class="diag-ctx-text">${esc(d.contextText)}</div>` : ""}
                      ${d.wordFixHint ? `<div class="diag-hint">${esc(d.wordFixHint)}</div>` : ""}
                      ${d.searchPhrase ? `<div class="diag-ctx-actions"><button type="button" class="btn-mini" data-copy-search="${esc(d.searchPhrase)}">Copy Ctrl/Cmd+F search text</button></div>` : ""}
                    </div>`
                  : ""
              }
              ${d.beforeSnippet ? `<div class="snippet">Before: ${esc(d.beforeSnippet)}</div>` : ""}
            </td>
            <td>
              <div class="status-pills">
                ${inDocx ? `<span class="pill pill-ok">.docx ✓</span>` : canToggle ? `<span class="pill pill-neutral">.docx off</span>` : ""}
                ${inPdf ? `<span class="pill pill-info">.pdf ✓</span>` : canToggle ? `<span class="pill pill-neutral">.pdf off</span>` : ""}
                ${!canToggle ? `<span class="pill pill-info">Info</span>` : ""}
              </div>
              <div style="margin-top:4px">${esc(d.fixApplied)}</div>
              ${d.afterSnippet ? `<div class="snippet">After: ${esc(d.afterSnippet)}</div>` : ""}
            </td>
          </tr>`;
          })
          .join("")}
      </tbody>
    </table>
  </div>`;
}

function renderLinksTab(r: RepairResult): string {
  return `
  <div class="panel-container">
    <h3 style="margin:0 0 10px">Hyperlinks (${r.hyperlinks.length})</h3>
    <table class="diag-table" style="margin-bottom:24px">
      <thead>
        <tr><th>Kind</th><th>Status</th><th>Display Text</th><th>Target</th><th>Notes</th></tr>
      </thead>
      <tbody>
        ${
          r.hyperlinks.length === 0
            ? `<tr><td colspan="5" style="color:var(--ink-soft)">No hyperlinks found.</td></tr>`
            : r.hyperlinks
                .map(
                  (h) => `
          <tr>
            <td class="mono">${esc(h.kind)}</td>
            <td><span class="pill ${h.status === "valid" ? "pill-ok" : h.status === "repaired" ? "pill-info" : "pill-warn"}">${esc(h.status)}</span></td>
            <td>${esc(h.displayText || "(empty)")}</td>
            <td class="mono">
              ${
                h.kind.includes("external") && h.status !== "unwrapped"
                  ? `<a href="${esc(h.target)}" target="_blank" rel="noopener noreferrer">${esc(h.target)}</a>`
                  : h.anchor && h.status !== "unwrapped"
                    ? `<a href="#${esc(sanitizeAnchorId(h.anchor))}" data-jump="${esc(h.anchor)}">${esc(h.target)}</a>`
                    : esc(h.target)
              }
            </td>
            <td>${esc(h.note ?? "")}</td>
          </tr>`,
                )
                .join("")
        }
      </tbody>
    </table>

    <h3 style="margin:0 0 10px">Cross-Reference Fields (${r.crossRefs.length})</h3>
    <table class="diag-table" style="margin-bottom:24px">
      <thead>
        <tr><th>Type</th><th>Status</th><th>Instruction</th><th>Target Bookmark</th><th>Original Text</th><th>Resolved Text</th></tr>
      </thead>
      <tbody>
        ${
          r.crossRefs.length === 0
            ? `<tr><td colspan="6" style="color:var(--ink-soft)">No cross-reference fields found.</td></tr>`
            : r.crossRefs
                .map(
                  (x) => `
          <tr>
            <td class="mono">${esc(x.fieldType)}</td>
            <td><span class="pill ${x.status === "valid" ? "pill-ok" : x.status === "repaired" ? "pill-info" : "pill-warn"}">${esc(x.status)}</span></td>
            <td class="mono">${esc(x.instruction)}</td>
            <td class="mono">${x.targetBookmark ? `<a href="#${esc(sanitizeAnchorId(x.targetBookmark))}" data-jump="${esc(x.targetBookmark)}">${esc(x.targetBookmark)}</a>` : "—"}</td>
            <td>${esc(x.originalDisplay || "(empty)")}</td>
            <td><strong>${esc(x.resolvedDisplay)}</strong></td>
          </tr>`,
                )
                .join("")
        }
      </tbody>
    </table>

    <h3 style="margin:0 0 10px">Bookmarks (${r.bookmarks.length})</h3>
    <table class="diag-table">
      <thead><tr><th>ID</th><th>Name</th><th>Part</th><th>Spanned / Paragraph Text</th></tr></thead>
      <tbody>
        ${
          r.bookmarks.length === 0
            ? `<tr><td colspan="4" style="color:var(--ink-soft)">No bookmarks found.</td></tr>`
            : r.bookmarks
                .map(
                  (b) => `
          <tr>
            <td class="mono">${esc(b.id)}</td>
            <td class="mono"><a href="#${esc(sanitizeAnchorId(b.name))}" data-jump="${esc(b.name)}">${esc(b.name)}</a></td>
            <td class="mono">${esc(b.part)}</td>
            <td>${esc(b.text.slice(0, 120))}</td>
          </tr>`,
                )
                .join("")
        }
      </tbody>
    </table>
  </div>`;
}

function renderPackageTab(r: RepairResult): string {
  const parts = Array.from(r.packageEntries.keys()).sort();
  const sel = state.selectedPart;
  const isXml = r.repairedXml.has(sel);
  const orig = r.originalXml.get(sel);
  const fixed = r.repairedXml.get(sel);
  const changed = isXml && orig !== fixed;

  return `
  <div class="panel-container">
    <div class="xml-grid">
      <div class="part-list">
        ${parts
          .map((p) => {
            const bytes = r.packageEntries.get(p)!;
            const mod = r.repairedXml.has(p) && r.originalXml.get(p) !== r.repairedXml.get(p);
            return `<button class="part-item" data-active="${p === sel ? "true" : "false"}" data-part="${esc(p)}">
              <span>${esc(p)}</span>
              <span class="pill ${mod ? "pill-info" : "pill-neutral"}">${fmtBytes(bytes.length)}</span>
            </button>`;
          })
          .join("")}
      </div>
      <div>
        ${
          isXml
            ? `
          <div class="xml-diff-panes">
            <div class="xml-pane">
              <div class="xml-pane-head"><span>Original XML</span><span class="mono">${orig ? fmtBytes(orig.length) : "synthesized"}</span></div>
              <pre>${esc(orig ? formatXmlPretty(orig) : "(Part did not exist in original archive — synthesized during repair)")}</pre>
            </div>
            <div class="xml-pane">
              <div class="xml-pane-head"><span>Repaired XML ${changed ? "(Modified)" : "(Unchanged)"}</span><span class="mono">${fmtBytes(fixed!.length)}</span></div>
              <pre>${esc(formatXmlPretty(fixed!))}</pre>
            </div>
          </div>`
            : `
          <div class="xml-pane">
            <div class="xml-pane-head"><span>Binary Media Part: ${esc(sel)}</span><span class="mono">${fmtBytes(r.packageEntries.get(sel)?.length ?? 0)}</span></div>
            <div style="padding:20px">Binary part preserved losslessly in repaired .docx archive.</div>
          </div>`
        }
      </div>
    </div>
  </div>`;
}

function render() {
  const app = document.getElementById("app");
  if (!app) return;

  const r = state.result;
  let body = "";
  if (!r) {
    body = renderDropScreen();
  } else {
    body = renderSummaryBar(r) + renderTabsBar(r) + `<div class="workspace">`;
    if (state.activeTab === "preview") body += renderPreviewTab(r);
    else if (state.activeTab === "diagnostics") body += renderDiagnosticsTab(r);
    else if (state.activeTab === "links") body += renderLinksTab(r);
    else body += renderPackageTab(r);
    body += `</div>`;
  }

  app.innerHTML =
    renderTopbar() +
    body +
    `<div id="toastHost">${state.toastMsg ? `<div class="toast" role="status"><span class="toast-dot"></span><span>${esc(state.toastMsg)}</span></div>` : ""}</div>`;
  bindEvents();
}

function bindEvents() {
  document.getElementById("btnPickRepairs")?.addEventListener("click", () => {
    state.activeTab = "diagnostics";
    render();
  });

  document.getElementById("btnApplyCritQuick")?.addEventListener("click", async () => {
    if (!state.result || state.busy) return;
    const critIds = new Set(
      state.result.diagnostics
        .filter((d) => d.selectable !== false && d.layer !== "pdf" && d.severity === "critical")
        .map((d) => d.id),
    );
    await applyCustomSelection(critIds, critIds, `Applied ${critIds.size} critical fix(es)`);
  });

  document.querySelectorAll<HTMLInputElement>("[data-toggle-docx]").forEach((chk) => {
    chk.addEventListener("change", async () => {
      const id = chk.dataset.toggleDocx!;
      const nextDocx = new Set(state.selectedDocxIds);
      if (chk.checked) nextDocx.add(id);
      else nextDocx.delete(id);
      await applyCustomSelection(nextDocx, state.selectedPdfIds, `${chk.checked ? "Enabled" : "Disabled"} ${id} for .docx`);
    });
  });

  document.querySelectorAll<HTMLInputElement>("[data-toggle-pdf]").forEach((chk) => {
    chk.addEventListener("change", async () => {
      const id = chk.dataset.togglePdf!;
      const nextPdf = new Set(state.selectedPdfIds);
      if (chk.checked) nextPdf.add(id);
      else nextPdf.delete(id);
      await applyCustomSelection(state.selectedDocxIds, nextPdf, `${chk.checked ? "Enabled" : "Disabled"} ${id} for .pdf`);
    });
  });

  document.querySelectorAll<HTMLButtonElement>("[data-preset]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      if (!state.result) return;
      const preset = btn.dataset.preset!;
      const selectable = state.result.diagnostics.filter((d) => d.selectable !== false && d.layer !== "pdf" && d.severity !== "info");
      const allIds = new Set(selectable.map((d) => d.id));
      const critIds = new Set(selectable.filter((d) => d.severity === "critical").map((d) => d.id));
      if (preset === "docx-none") await applyCustomSelection(new Set(), state.selectedPdfIds, ".docx: 0 repairs selected (original bytes)");
      else if (preset === "docx-critical") await applyCustomSelection(critIds, state.selectedPdfIds, `.docx: ${critIds.size} critical repair(s) selected`);
      else if (preset === "docx-all") await applyCustomSelection(allIds, state.selectedPdfIds, `.docx: all ${allIds.size} repair(s) selected`);
      else if (preset === "pdf-sync") await applyCustomSelection(state.selectedDocxIds, new Set(state.selectedDocxIds), ".pdf selection matched to .docx");
      else if (preset === "pdf-none") await applyCustomSelection(state.selectedDocxIds, new Set(), ".pdf: 0 repairs selected");
      else if (preset === "pdf-critical") await applyCustomSelection(state.selectedDocxIds, critIds, `.pdf: ${critIds.size} critical repair(s) selected`);
      else if (preset === "pdf-all") await applyCustomSelection(state.selectedDocxIds, allIds, `.pdf: all ${allIds.size} repair(s) selected`);
    });
  });

  document.querySelectorAll<HTMLButtonElement>("[data-mode]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      if (state.busy) return;
      const target = btn.dataset.mode!;
      if (target === "none") {
        if (state.lastBytes && state.lastFilename) {
          await applyCustomSelection(new Set(), state.selectedPdfIds, "0 repairs selected — exact original .docx bytes");
        } else {
          render();
        }
        return;
      }
      const nextMode = target as RepairMode;
      if (nextMode === state.repairMode && !state.usingCustomSelection) return;
      state.repairMode = nextMode;
      state.usingCustomSelection = false;
      if (state.lastBytes && state.lastFilename) {
        await processBytes(state.lastBytes, state.lastFilename, { mode: nextMode });
        showToast(nextMode === "critical" ? "Switched to Critical-Only mode" : "Switched to Full Repair mode");
      } else {
        render();
      }
    });
  });

  document.querySelectorAll<HTMLButtonElement>("[data-copy-search]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const phrase = btn.dataset.copySearch ?? "";
      if (!phrase) return;
      try {
        await navigator.clipboard.writeText(phrase);
        showToast(`Copied for Word search: "${phrase.slice(0, 42)}"`);
      } catch {
        showToast(`Search in Word for: "${phrase.slice(0, 42)}"`);
      }
    });
  });

  const fileInput = document.getElementById("fileInput") as HTMLInputElement | null;
  const triggerPick = () => fileInput?.click();

  document.getElementById("btnOpen")?.addEventListener("click", triggerPick);
  document.getElementById("btnDropPick")?.addEventListener("click", triggerPick);

  fileInput?.addEventListener("change", async () => {
    const f = fileInput.files?.[0];
    if (f) await openFile(f).catch(() => {});
  });

  document.getElementById("btnSampleTorture")?.addEventListener("click", async () => {
    const bytes = await buildTortureCorruptDocx();
    await processBytes(bytes, "torture-corrupt-sample.docx");
  });

  document.getElementById("btnSampleTruncated")?.addEventListener("click", async () => {
    const bytes = await buildTruncatedZipDocx();
    await processBytes(bytes, "truncated-zip-salvage.docx");
  });

  // Drag and drop on entire window
  const dropZone = document.getElementById("dropZone");
  const onDragOver = (e: DragEvent) => {
    e.preventDefault();
    dropZone?.classList.add("dragover");
  };
  const onDragLeave = () => {
    dropZone?.classList.remove("dragover");
  };
  const onDrop = async (e: DragEvent) => {
    e.preventDefault();
    dropZone?.classList.remove("dragover");
    const file = e.dataTransfer?.files?.[0];
    if (file) await openFile(file).catch(() => {});
  };
  window.ondragover = onDragOver;
  window.ondragleave = onDragLeave;
  window.ondrop = onDrop;

  const r = state.result;
  if (!r) return;

  document.getElementById("btnDlDocx")?.addEventListener("click", () => {
    if (state.busy) return;
    const isUnmodified =
      state.selectedDocxIds.size === 0 || (r.appliedDocxIds.length === 0 && r.modifiedDocxParts.length === 0);
    const bytesToExport = isUnmodified && state.lastBytes ? state.lastBytes : r.fixedDocxBytes;
    const outName = isUnmodified
      ? `${baseNameNoExt(r.filename)}-original.docx`
      : `${baseNameNoExt(r.filename)}-fixed.docx`;
    downloadBlob(
      bytesToExport,
      outName,
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    );
    showToast(
      isUnmodified
        ? `Exported ${outName} (${fmtExactBytes(bytesToExport.byteLength)} · 100% exact original bytes, 0 modifications)`
        : `Exported ${outName} (${fmtExactBytes(bytesToExport.byteLength)} · ${r.modifiedDocxParts.length} part(s) surgically modified)`,
    );
  });

  document.getElementById("btnDlPdf")?.addEventListener("click", () => {
    const outName = `${baseNameNoExt(r.filename)}-fixed.pdf`;
    downloadBlob(r.fixedPdfBytes, outName, "application/pdf");
    showToast(`Exported ${outName} (${fmtBytes(r.fixedPdfBytes.length)})`);
  });

  document.getElementById("btnPrintPdf")?.addEventListener("click", () => {
    printStandaloneHtml(r.standaloneHtml);
    showToast("Opened system-font Print / Save as PDF dialog");
  });

  document.getElementById("btnDlHtml")?.addEventListener("click", () => {
    const outName = `${baseNameNoExt(r.filename)}-rendered.html`;
    downloadBlob(r.standaloneHtml, outName, "text/html;charset=utf-8");
    showToast(`Exported ${outName}`);
  });

  document.getElementById("btnDlReport")?.addEventListener("click", () => {
    const outName = `${baseNameNoExt(r.filename)}-report.json`;
    const report = {
      version: APP_VERSION,
      filename: r.filename,
      stats: r.stats,
      modifiedDocxParts: r.modifiedDocxParts,
      appliedDocxIds: r.appliedDocxIds,
      appliedPdfIds: r.appliedPdfIds,
      diagnostics: r.diagnostics,
      bookmarks: r.bookmarks,
      hyperlinks: r.hyperlinks,
      crossRefs: r.crossRefs,
    };
    downloadBlob(JSON.stringify(report, null, 2), outName, "application/json");
    showToast(`Exported ${outName}`);
  });

  document.querySelectorAll<HTMLButtonElement>("[data-tab]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.tab as TabId;
      render();
    });
  });

  document.getElementById("btnToggleFm")?.addEventListener("click", () => {
    state.showFormattingMarks = !state.showFormattingMarks;
    render();
  });

  document.getElementById("btnToggleFields")?.addEventListener("click", () => {
    state.showFieldCodes = !state.showFieldCodes;
    render();
  });

  document.getElementById("btnZoomOut")?.addEventListener("click", () => {
    state.zoom = Math.max(0.5, Math.round((state.zoom - 0.1) * 10) / 10);
    render();
  });

  document.getElementById("btnZoomIn")?.addEventListener("click", () => {
    state.zoom = Math.min(1.6, Math.round((state.zoom + 0.1) * 10) / 10);
    render();
  });

  document.querySelectorAll<HTMLButtonElement>("[data-fsev]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.filterSeverity = btn.dataset.fsev!;
      render();
    });
  });

  document.querySelectorAll<HTMLButtonElement>("[data-flay]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.filterLayer = btn.dataset.flay!;
      render();
    });
  });

  document.querySelectorAll<HTMLButtonElement>("[data-part]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.selectedPart = btn.dataset.part!;
      render();
    });
  });

  // Smooth jump for internal links, outline items, bookmarks, footnotes
  document.querySelectorAll<HTMLAnchorElement>("[data-jump], a.doc-link-int, a.doc-fn-ref, a.doc-fn-back, a.doc-cm-badge").forEach((a) => {
    a.addEventListener("click", (e) => {
      e.preventDefault();
      const target = a.dataset.jump ?? a.dataset.anchor ?? (a.getAttribute("href") ?? "").replace(/^#/, "");
      if (target) jumpToAnchor(target);
    });
  });

  // Keyboard shortcuts (instant, no animation per Kowalski keyboard rules): M = marks, F = fields
  window.onkeydown = (e: KeyboardEvent) => {
    if (!state.result || e.metaKey || e.ctrlKey || e.altKey) return;
    const tag = (e.target as HTMLElement | null)?.tagName;
    if (tag === "INPUT" || tag === "TEXTAREA") return;
    if (e.key === "m" || e.key === "M") {
      state.showFormattingMarks = !state.showFormattingMarks;
      render();
    } else if (e.key === "f" || e.key === "F") {
      state.showFieldCodes = !state.showFieldCodes;
      render();
    }
  };
}

// Expose deterministic scripting & verification API on window.docxDoctor
declare global {
  interface Window {
    docxDoctor: {
      diagnoseAndRepair: (input: Uint8Array | ArrayBuffer | File, filename?: string, options?: RepairOptions) => Promise<RepairResult>;
      openFile: (file: File) => Promise<RepairResult>;
      loadSample: (kind?: "torture" | "truncated", options?: RepairOptions) => Promise<RepairResult>;
      setRepairMode: (mode: RepairMode) => Promise<RepairResult | null>;
      getResult: () => RepairResult | null;
      setShowFormattingMarks: (on: boolean) => void;
      setShowFieldCodes: (on: boolean) => void;
      buildTortureCorruptDocx: () => Promise<Uint8Array>;
      buildTruncatedZipDocx: () => Promise<Uint8Array>;
    };
  }
}

window.docxDoctor = {
  async diagnoseAndRepair(input, filename, options) {
    let bytes: Uint8Array;
    let name = filename ?? "document.docx";
    if (input instanceof File) {
      bytes = new Uint8Array(await input.arrayBuffer());
      name = filename ?? input.name;
    } else if (input instanceof ArrayBuffer) {
      bytes = new Uint8Array(input);
    } else {
      bytes = input;
    }
    return processBytes(bytes, name, options);
  },
  openFile,
  async loadSample(kind = "torture", options) {
    const bytes = kind === "truncated" ? await buildTruncatedZipDocx() : await buildTortureCorruptDocx();
    return processBytes(bytes, kind === "truncated" ? "truncated-zip-salvage.docx" : "torture-corrupt-sample.docx", options);
  },
  async setRepairMode(mode: RepairMode) {
    state.repairMode = mode;
    if (state.lastBytes && state.lastFilename) {
      return processBytes(state.lastBytes, state.lastFilename, { mode });
    }
    render();
    return null;
  },
  getResult: () => state.result,
  setShowFormattingMarks(on: boolean) {
    state.showFormattingMarks = on;
    render();
  },
  setShowFieldCodes(on: boolean) {
    state.showFieldCodes = on;
    render();
  },
  buildTortureCorruptDocx,
  buildTruncatedZipDocx,
};

render();
