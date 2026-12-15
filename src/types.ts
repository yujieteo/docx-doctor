export type Severity = "critical" | "error" | "warning" | "info";

export type Layer = "zip" | "xml" | "opc" | "wml" | "crossref" | "media" | "pdf";

export type RepairMode = "critical" | "full" | "custom";

export interface RepairOptions {
  mode?: RepairMode;
  /** Exact set of diagnostic IDs to apply to the exported .docx (overrides mode for .docx). */
  docxRepairIds?: ReadonlySet<string> | string[];
  /** Exact set of diagnostic IDs to apply to the rendered HTML & exported .pdf (defaults to same as .docx). */
  pdfRepairIds?: ReadonlySet<string> | string[];
  /** Optional previous result whose PDF & rendered HTML can be reused when only .docx selection changed. */
  reusePdfFrom?: RepairResult;
}

export interface Diagnostic {
  id: string;
  severity: Severity;
  layer: Layer;
  rule: string;
  part: string;
  location?: string;
  contextText?: string;
  searchPhrase?: string;
  wordFixHint?: string;
  message: string;
  fixApplied: string;
  repaired: boolean;
  /** Whether this diagnostic can be toggled on/off by the user (false for info summaries / unrepairable items). */
  selectable?: boolean;
  /** Whether this repair was applied to the exported .docx. */
  appliedToDocx?: boolean;
  /** Whether this repair was applied to the rendered HTML & exported .pdf. */
  appliedToPdf?: boolean;
  beforeSnippet?: string;
  afterSnippet?: string;
}

export interface ZipEntryInfo {
  name: string;
  originalName: string;
  method: number;
  crc32: number;
  computedCrc32: number;
  compressedSize: number;
  uncompressedSize: number;
  data: Uint8Array;
  source: "central-directory" | "lfh-carved" | "synthesized";
  corrupted: boolean;
  /** Original raw compressed slice for lossless surgical ZIP preservation on untouched parts. */
  rawCompressed?: Uint8Array;
  rawFlags?: number;
  rawDosTime?: number;
  rawDosDate?: number;
  originalIndex?: number;
}

export interface Relationship {
  id: string;
  type: string;
  target: string;
  targetMode?: "External" | "Internal";
}

export interface ContentTypes {
  defaults: Map<string, string>;
  overrides: Map<string, string>;
}

export interface DocxPackage {
  entries: Map<string, Uint8Array>;
  originalEntries: Map<string, Uint8Array>;
  entryMeta: Map<string, ZipEntryInfo>;
  xmlStrings: Map<string, string>;
  originalXmlStrings: Map<string, string>;
  contentTypes: ContentTypes;
  rels: Map<string, Relationship[]>;
}

export interface BookmarkInfo {
  id: string;
  name: string;
  part: string;
  paragraphIndex: number;
  text: string;
  isHeading?: boolean;
  headingLevel?: number;
}

export interface HyperlinkAudit {
  part: string;
  kind: "external" | "internal" | "field-external" | "field-internal";
  rId?: string;
  anchor?: string;
  target: string;
  displayText: string;
  status: "valid" | "repaired" | "unwrapped";
  note?: string;
}

export interface CrossRefAudit {
  part: string;
  fieldType: string;
  instruction: string;
  targetBookmark?: string;
  originalDisplay: string;
  resolvedDisplay: string;
  status: "valid" | "repaired" | "unresolved";
}

export interface PackageStats {
  originalBytes: number;
  repairedDocxBytes: number;
  repairedPdfBytes: number;
  entryCount: number;
  xmlPartCount: number;
  mediaCount: number;
  paragraphCount: number;
  tableCount: number;
  bookmarkCount: number;
  hyperlinkCount: number;
  crossRefCount: number;
  footnoteCount: number;
  commentCount: number;
  pageCount: number;
  diagnosticsBySeverity: Record<Severity, number>;
  repairedCount: number;
  unrepairedCount: number;
  elapsedMs: number;
}

export interface RepairResult {
  filename: string;
  mode: RepairMode;
  diagnostics: Diagnostic[];
  modifiedDocxParts: string[];
  appliedDocxIds: string[];
  appliedPdfIds: string[];
  bookmarks: BookmarkInfo[];
  hyperlinks: HyperlinkAudit[];
  crossRefs: CrossRefAudit[];
  stats: PackageStats;
  fixedDocxBytes: Uint8Array;
  fixedPdfBytes: Uint8Array;
  renderedHtml: string;
  standaloneHtml: string;
  packageEntries: Map<string, Uint8Array>;
  originalXml: Map<string, string>;
  repairedXml: Map<string, string>;
  rels: Map<string, Relationship[]>;
  outline: OutlineItem[];
}

export interface OutlineItem {
  level: number;
  text: string;
  anchorId: string;
  pageNumber?: number;
}

export interface RenderOptions {
  showFormattingMarks: boolean;
  showFieldCodes: boolean;
  pageView: boolean;
}
