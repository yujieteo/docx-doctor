import type {
  BorderSpec,
  BoxBorders,
  DocBlock,
  DocInline,
  DocModel,
  DocSection,
  ParagraphBlock,
  ResolvedRunStyle,
  TableBlock,
} from "./model";

function escHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function bytesToBase64(bytes: Uint8Array): string {
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

function borderToCss(b: BorderSpec | undefined): string {
  if (!b || b.style === "none" || b.widthPt <= 0) return "none";
  const st = b.style === "double" ? "double" : b.style === "dashed" ? "dashed" : b.style === "dotted" ? "dotted" : "solid";
  return `${b.widthPt.toFixed(2)}pt ${st} ${b.color}`;
}

function boxBordersCss(b: BoxBorders): string {
  const rules: string[] = [];
  if (b.top) rules.push(`border-top:${borderToCss(b.top)}`);
  if (b.bottom) rules.push(`border-bottom:${borderToCss(b.bottom)}`);
  if (b.left) rules.push(`border-left:${borderToCss(b.left)}`);
  if (b.right) rules.push(`border-right:${borderToCss(b.right)}`);
  return rules.join(";");
}

const DEFAULT_FONT_STR = "Calibri, -apple-system, BlinkMacSystemFont, 'Segoe UI', Helvetica, Arial, sans-serif";

function runStyleToCss(st: ResolvedRunStyle): string {
  const parts: string[] = [];
  if (st.fontFamily !== DEFAULT_FONT_STR) parts.push(`font-family:${st.fontFamily}`);
  if (st.fontSizePt !== 11) parts.push(`font-size:${Math.round(st.fontSizePt * 10) / 10}pt`);
  if (st.color !== "#111827") parts.push(`color:${st.color}`);
  if (st.bold) parts.push("font-weight:700");
  if (st.italic) parts.push("font-style:italic");
  if (st.underline || st.strike || st.dstrike) {
    const decors = st.underline && (st.strike || st.dstrike) ? "underline line-through" : st.underline ? "underline" : "line-through";
    parts.push(`text-decoration:${decors}`);
    if (st.underline === "double") parts.push("text-decoration-style:double");
    else if (st.underline === "dotted") parts.push("text-decoration-style:dotted");
    else if (st.underline === "dashed") parts.push("text-decoration-style:dashed");
    else if (st.underline === "wave") parts.push("text-decoration-style:wavy");
  }
  if (st.smallCaps) parts.push("font-variant:small-caps");
  if (st.vertAlign === "superscript") parts.push("vertical-align:super;font-size:0.72em");
  else if (st.vertAlign === "subscript") parts.push("vertical-align:sub;font-size:0.72em");
  if (st.highlight) parts.push(`background-color:${st.highlight}`);
  else if (st.shading) parts.push(`background-color:${st.shading}`);
  return parts.join(";");
}

function renderTextWithFormattingMarks(text: string): string {
  const len = text.length;
  let out = "";
  let segStart = 0;
  for (let i = 0; i < len; i++) {
    const c = text.charCodeAt(i);
    if (c === 32) {
      if (i > segStart) out += text.slice(segStart, i);
      out += '<span class="fm-sp"> </span>';
      segStart = i + 1;
    } else if (c === 160) {
      if (i > segStart) out += text.slice(segStart, i);
      out += '<span class="fm-nbsp">&nbsp;</span>';
      segStart = i + 1;
    } else if (c === 38) {
      if (i > segStart) out += text.slice(segStart, i);
      out += "&amp;";
      segStart = i + 1;
    } else if (c === 60) {
      if (i > segStart) out += text.slice(segStart, i);
      out += "&lt;";
      segStart = i + 1;
    } else if (c === 62) {
      if (i > segStart) out += text.slice(segStart, i);
      out += "&gt;";
      segStart = i + 1;
    } else if (c === 34) {
      if (i > segStart) out += text.slice(segStart, i);
      out += "&quot;";
      segStart = i + 1;
    }
  }
  if (segStart === 0) return text;
  if (segStart < len) out += text.slice(segStart);
  return out;
}

export function sanitizeAnchorId(name: string): string {
  return "bm-" + name.replace(/[^a-zA-Z0-9_-]/g, "_");
}

export interface HtmlRenderContext {
  bookmarkPages?: Map<string, number>;
  totalPages?: number;
}

export function renderDocModelToHtml(model: DocModel, ctx: HtmlRenderContext = {}): string {
  const imageDataUrlCache = new Map<string, string>();
  const getImgUrl = (path: string, mime: string, bytes: Uint8Array): string => {
    let url = imageDataUrlCache.get(path);
    if (!url) {
      url = `data:${mime};base64,${bytesToBase64(bytes)}`;
      imageDataUrlCache.set(path, url);
    }
    return url;
  };

  const renderInline = (inl: DocInline): string => {
    switch (inl.kind) {
      case "bookmark":
        if (inl.edge === "start") {
          return `<span id="${escHtml(sanitizeAnchorId(inl.name))}" class="fm-bm-start" data-bm="${escHtml(inl.name)}" title="Bookmark: ${escHtml(inl.name)}">[</span>`;
        }
        return `<span class="fm-bm-end" title="End bookmark">]</span>`;

      case "break":
        if (inl.breakType === "page") {
          return `<div class="fm-page-break" role="separator"><span>Page Break</span></div>`;
        }
        if (inl.breakType === "column") {
          return `<div class="fm-col-break" role="separator"><span>Column Break</span></div>`;
        }
        return `<span class="fm-br">↵</span><br/>`;

      case "tab": {
        const inner = `<span class="fm-tab">&#9;</span>`;
        if (inl.link?.kind === "external" && inl.link.url) {
          return `<a class="doc-link doc-link-ext" href="${escHtml(inl.link.url)}" target="_blank" rel="noopener noreferrer">${inner}</a>`;
        }
        if (inl.link?.kind === "internal" && inl.link.anchor) {
          return `<a class="doc-link doc-link-int" href="#${escHtml(sanitizeAnchorId(inl.link.anchor))}" data-anchor="${escHtml(inl.link.anchor)}">${inner}</a>`;
        }
        return inner;
      }

      case "footnoteRef": {
        const prefix = inl.noteType === "footnote" ? "fn" : "en";
        return `<sup><a class="doc-fn-ref" id="${prefix}ref-${escHtml(inl.id)}" href="#${prefix}-${escHtml(inl.id)}" title="${inl.noteType} ${escHtml(inl.label)}">${escHtml(inl.label)}</a></sup>`;
      }

      case "commentRef":
        return `<a class="doc-cm-badge" href="#comment-${escHtml(inl.id)}" title="Comment #${escHtml(inl.id)}">💬${escHtml(inl.id)}</a>`;

      case "math":
        return `<span class="doc-math" title="Office Math (OMML)">${escHtml(inl.text)}</span>`;

      case "image": {
        let imgTag: string;
        if (!inl.browserRenderable) {
          imgTag = `<span class="doc-img-placeholder" style="width:${Math.min(460, Math.max(110, inl.widthPt)).toFixed(1)}pt;min-height:${Math.min(260, Math.max(48, inl.heightPt)).toFixed(1)}pt;" title="${escHtml(inl.mediaPath)}"><strong>${escHtml(inl.format.toUpperCase())} Figure</strong><span>${escHtml(inl.alt)} (${Math.round(inl.widthPt)}×${Math.round(inl.heightPt)} pt — preserved in .docx)</span></span>`;
        } else {
          const src = getImgUrl(inl.mediaPath, inl.mime, inl.bytes);
          imgTag = `<img class="doc-img" src="${src}" alt="${escHtml(inl.alt)}" style="width:${inl.widthPt.toFixed(1)}pt;height:${inl.heightPt.toFixed(1)}pt;max-width:100%;height:auto;vertical-align:middle;" />`;
        }
        if (inl.link?.kind === "external" && inl.link.url) {
          return `<a class="doc-link doc-link-ext" href="${escHtml(inl.link.url)}" target="_blank" rel="noopener noreferrer">${imgTag}</a>`;
        }
        if (inl.link?.kind === "internal" && inl.link.anchor) {
          return `<a class="doc-link doc-link-int" href="#${escHtml(sanitizeAnchorId(inl.link.anchor))}" data-anchor="${escHtml(inl.link.anchor)}">${imgTag}</a>`;
        }
        return imgTag;
      }

      case "text": {
        let displayText = inl.text;
        // Inject exact computed page number for PAGEREF / NUMPAGES / STYLEREF if available
        if (inl.fieldKind === "PAGEREF" && inl.fieldTarget && ctx.bookmarkPages?.has(inl.fieldTarget)) {
          displayText = String(ctx.bookmarkPages.get(inl.fieldTarget)!);
        } else if (inl.fieldKind === "NUMPAGES" && ctx.totalPages) {
          displayText = String(ctx.totalPages);
        } else if (inl.fieldKind === "STYLEREF" && inl.fieldTarget && model.outline.length > 0 && (!displayText || /Error!/i.test(displayText))) {
          const hm = /(\d)/.exec(inl.fieldTarget);
          const lvl = hm ? parseInt(hm[1], 10) : 1;
          const match = model.outline.find((o) => o.level === lvl) ?? model.outline[0];
          if (match) displayText = match.text;
        }

        const css = runStyleToCss(inl.style);
        const contentHtml = renderTextWithFormattingMarks(displayText);
        let span: string;
        if (inl.fieldInstr || inl.style.vanish || (inl.commentIds && inl.commentIds.length > 0)) {
          const classes: string[] = ["doc-run"];
          if (inl.style.vanish) classes.push("doc-vanish");
          if (inl.fieldInstr) classes.push("doc-field");
          if (inl.commentIds && inl.commentIds.length > 0) classes.push("doc-commented");
          const fieldCodeHtml = inl.fieldInstr ? `<span class="fm-field-code">{ ${escHtml(inl.fieldInstr)} }</span>` : "";
          span = `<span class="${classes.join(" ")}"${css ? ` style="${css}"` : ""}${
            inl.fieldInstr ? ` data-field-instr="${escHtml(inl.fieldInstr)}" title="Field: { ${escHtml(inl.fieldInstr)} }"` : ""
          }>${fieldCodeHtml}${inl.fieldInstr ? `<span class="doc-field-val">${contentHtml}</span>` : contentHtml}</span>`;
        } else if (css) {
          span = `<span style="${css}">${contentHtml}</span>`;
        } else {
          span = contentHtml;
        }

        if (inl.link?.kind === "external" && inl.link.url) {
          span = `<a class="doc-link doc-link-ext" href="${escHtml(inl.link.url)}" target="_blank" rel="noopener noreferrer" title="${escHtml(inl.link.url)}">${span}</a>`;
        } else if (inl.link?.kind === "internal" && inl.link.anchor) {
          span = `<a class="doc-link doc-link-int" href="#${escHtml(sanitizeAnchorId(inl.link.anchor))}" data-anchor="${escHtml(inl.link.anchor)}" title="Jump to #${escHtml(inl.link.anchor)}">${span}</a>`;
        }
        return span;
      }
    }
  };

  const renderParagraph = (p: ParagraphBlock, isLastInTableCell = false): string => {
    const st = p.style;
    const tag = st.headingLevel && st.headingLevel >= 1 && st.headingLevel <= 6 ? `h${st.headingLevel}` : "p";
    const cssParts: string[] = [
      `text-align:${st.align}`,
      `margin-top:${st.spaceBeforePt.toFixed(1)}pt`,
      `margin-bottom:${st.spaceAfterPt.toFixed(1)}pt`,
      `line-height:${st.lineHeight.toFixed(2)}`,
    ];
    const leftPadExtra = st.borders.left && st.borders.left.style !== "none" && st.borders.left.widthPt > 0 ? 8 : 0;
    if (st.indentLeftPt !== 0 || leftPadExtra > 0) cssParts.push(`padding-left:${(st.indentLeftPt + leftPadExtra).toFixed(1)}pt`);
    if (st.indentRightPt !== 0) cssParts.push(`padding-right:${st.indentRightPt.toFixed(1)}pt`);
    if (st.firstLinePt !== 0 && !p.listMarker) cssParts.push(`text-indent:${st.firstLinePt.toFixed(1)}pt`);
    if (st.shading) cssParts.push(`background-color:${st.shading};padding:3pt 6pt`);
    const bCss = boxBordersCss(st.borders);
    if (bCss) cssParts.push(bCss);

    const anchorAttr = p.anchorId ? ` id="${escHtml(sanitizeAnchorId(p.anchorId))}"` : "";
    const pageBreakHtml = st.pageBreakBefore ? `<div class="fm-page-break" role="separator"><span>Page Break (Before)</span></div>` : "";
    const markerStyleCss = p.listMarker ? runStyleToCss(p.listMarkerStyle ?? st.runDefaults) : "";
    const listHtml = p.listMarker
      ? `<span class="doc-list-marker" style="margin-left:${Math.min(0, st.firstLinePt || -18).toFixed(1)}pt;min-width:${Math.abs(st.firstLinePt || 18).toFixed(1)}pt${markerStyleCss ? `;${markerStyleCss}` : ""}">${escHtml(p.listMarker)}</span>`
      : "";

    const bodyHtml = p.inlines.map(renderInline).join("");
    const endMark = isLastInTableCell
      ? `<span class="fm-cell-mark" title="End of cell">¤</span>`
      : `<span class="fm-pilcrow" title="End of paragraph">¶</span>`;

    const sectBreakHtml = p.sectionBreakAfter
      ? `<div class="fm-sect-break" role="separator"><span>Section Break (${escHtml(p.sectionBreakAfter)})</span></div>`
      : "";

    return `${pageBreakHtml}<${tag}${anchorAttr} class="doc-p${st.headingLevel ? ` doc-h${st.headingLevel}` : ""}" style="${cssParts.join(";")}">${listHtml}${bodyHtml}${endMark}</${tag}>${sectBreakHtml}`;
  };

  const renderTable = (tbl: TableBlock, availWidthPt = 468): string => {
    const isWide = tbl.totalWidthPt > availWidthPt || tbl.colWidthsPt.length >= 6;
    const widthScale = tbl.totalWidthPt > availWidthPt && tbl.totalWidthPt > 0 ? availWidthPt / tbl.totalWidthPt : 1;
    const tblCss: string[] = [
      "border-collapse:collapse",
      "margin:6pt 0",
      "width:100%",
      "max-width:100%",
      isWide ? "table-layout:fixed" : "table-layout:auto",
    ];
    if (tbl.align === "center") tblCss.push("margin-left:auto;margin-right:auto");
    else if (tbl.align === "right") tblCss.push("margin-left:auto");
    const tb = tbl.borders;
    const hasExplicitTblBorders = Boolean(tb.top || tb.bottom || tb.left || tb.right || tb.insideH || tb.insideV);
    const defaultBdr: BorderSpec | undefined = hasExplicitTblBorders ? undefined : { style: "single", widthPt: 0.5, color: "#D1D5DB" };

    const rowsHtml = tbl.rows
      .map((row, rIdx) => {
        const isFirstRow = rIdx === 0;
        const isLastRow = rIdx === tbl.rows.length - 1;
        const cellsHtml = row.cells
          .map((cell, cIdx) => {
            if (cell.skipped) return "";
            const isFirstCol = cIdx === 0;
            const isLastCol = cIdx === row.cells.length - 1;
            const topB = cell.borders.top ?? (isFirstRow ? tb.top : tb.insideH) ?? defaultBdr;
            const botB = cell.borders.bottom ?? (isLastRow ? tb.bottom : tb.insideH) ?? defaultBdr;
            const leftB = cell.borders.left ?? (isFirstCol ? tb.left : tb.insideV) ?? defaultBdr;
            const rightB = cell.borders.right ?? (isLastCol ? tb.right : tb.insideV) ?? defaultBdr;

            const scaledW = cell.widthPt * widthScale;
            const widthPct = tbl.totalWidthPt > 0 ? ((cell.widthPt / tbl.totalWidthPt) * 100).toFixed(2) : "";
            const cellCss: string[] = [
              isWide && widthPct ? `width:${widthPct}%` : `width:${scaledW.toFixed(1)}pt`,
              `vertical-align:${cell.vAlign === "center" ? "middle" : cell.vAlign}`,
              `padding:${cell.padTopPt.toFixed(1)}pt ${cell.padRightPt.toFixed(1)}pt ${cell.padBottomPt.toFixed(1)}pt ${cell.padLeftPt.toFixed(1)}pt`,
              `border-top:${borderToCss(topB)}`,
              `border-bottom:${borderToCss(botB)}`,
              `border-left:${borderToCss(leftB)}`,
              `border-right:${borderToCss(rightB)}`,
              "overflow-wrap:anywhere",
              "word-break:break-word",
            ];
            if (cell.bgColor) cellCss.push(`background-color:${cell.bgColor}`);

            const tag = row.isHeader ? "th" : "td";
            const attrs: string[] = [];
            if (cell.colSpan > 1) attrs.push(`colspan="${cell.colSpan}"`);
            if (cell.rowSpan > 1) attrs.push(`rowspan="${cell.rowSpan}"`);

            const innerHtml = cell.blocks
              .map((b, bIdx) => renderBlock(b, bIdx === cell.blocks.length - 1, Math.max(40, scaledW - cell.padLeftPt - cell.padRightPt)))
              .join("");

            return `<${tag} class="doc-td" ${attrs.join(" ")} style="${cellCss.join(";")}">${innerHtml}</${tag}>`;
          })
          .join("");
        return `<tr class="doc-tr">${cellsHtml}<td class="fm-row-mark" aria-hidden="true">¤</td></tr>`;
      })
      .join("");

    return `<table class="doc-table" style="${tblCss.join(";")}"><tbody>${rowsHtml}</tbody></table>`;
  };

  const renderBlock = (block: DocBlock, isLastInCell = false, availWidthPt = 468): string => {
    if (block.kind === "paragraph") return renderParagraph(block, isLastInCell);
    return renderTable(block, availWidthPt);
  };

  const renderSection = (sec: DocSection, sIdx: number): string => {
    const contentW = Math.max(120, sec.widthPt - sec.marginLeftPt - sec.marginRightPt);
    const pageCss = [
      `--page-w:${sec.widthPt.toFixed(1)}pt`,
      `--page-min-h:${sec.heightPt.toFixed(1)}pt`,
      `--pad-t:${sec.marginTopPt.toFixed(1)}pt`,
      `--pad-r:${sec.marginRightPt.toFixed(1)}pt`,
      `--pad-b:${sec.marginBottomPt.toFixed(1)}pt`,
      `--pad-l:${sec.marginLeftPt.toFixed(1)}pt`,
    ].join(";");

    const headerHtml =
      sec.headerBlocks.length > 0
        ? `<header class="doc-header" title="Document Header">${sec.headerBlocks.map((b) => renderBlock(b, false, contentW)).join("")}</header>`
        : "";
    const bodyHtml = sec.blocks.map((b) => renderBlock(b, false, contentW)).join("");
    const footerHtml =
      sec.footerBlocks.length > 0
        ? `<footer class="doc-footer" title="Document Footer">${sec.footerBlocks.map((b) => renderBlock(b, false, contentW)).join("")}</footer>`
        : "";

    return `<section class="doc-sheet" data-section="${sIdx + 1}" style="${pageCss}">${headerHtml}<div class="doc-body">${bodyHtml}</div>${footerHtml}</section>`;
  };

  let html = `<div class="doc-root">`;
  html += model.sections.map((s, idx) => renderSection(s, idx)).join("");

  if (model.footnotes.length > 0 || model.endnotes.length > 0) {
    html += `<section class="doc-sheet doc-notes-sheet">`;
    if (model.footnotes.length > 0) {
      html += `<div class="doc-notes-section"><div class="doc-notes-title">Footnotes</div>`;
      for (const fn of model.footnotes) {
        html += `<div class="doc-note-item" id="fn-${escHtml(fn.id)}"><span class="doc-note-num">${escHtml(fn.label)}.</span><div class="doc-note-body">${fn.blocks.map((b) => renderBlock(b)).join("")}</div><a class="doc-fn-back" href="#fnref-${escHtml(fn.id)}" title="Back to reference">↩</a></div>`;
      }
      html += `</div>`;
    }
    if (model.endnotes.length > 0) {
      html += `<div class="doc-notes-section"><div class="doc-notes-title">Endnotes</div>`;
      for (const en of model.endnotes) {
        html += `<div class="doc-note-item" id="en-${escHtml(en.id)}"><span class="doc-note-num">${escHtml(en.label)}.</span><div class="doc-note-body">${en.blocks.map((b) => renderBlock(b)).join("")}</div><a class="doc-fn-back" href="#enref-${escHtml(en.id)}" title="Back to reference">↩</a></div>`;
      }
      html += `</div>`;
    }
    html += `</section>`;
  }

  if (model.comments.length > 0) {
    html += `<section class="doc-sheet doc-comments-sheet"><div class="doc-notes-title">Comments (${model.comments.length})</div>`;
    for (const cm of model.comments) {
      html += `<div class="doc-comment-card" id="comment-${escHtml(cm.id)}"><div class="doc-comment-meta"><strong>#${escHtml(cm.id)} ${escHtml(cm.author)}</strong>${cm.date ? `<span>${escHtml(cm.date.slice(0, 10))}</span>` : ""}</div><div class="doc-comment-text">${escHtml(cm.text)}</div></div>`;
    }
    html += `</section>`;
  }

  html += `</div>`;
  return html;
}

export function buildStandaloneDocumentHtml(title: string, renderedHtml: string): string {
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escHtml(title || "Repaired Document")}</title>
<style>
  body { margin: 0; padding: 24px; background: #F1F5F9; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Helvetica, Arial, sans-serif; color: #111827; }
  .toolbar { max-width: 650pt; margin: 0 auto 14px; display: flex; gap: 10px; align-items: center; font-size: 13px; }
  .toolbar button { padding: 5px 10px; border: 1px solid #CBD5E1; background: #fff; border-radius: 6px; cursor: pointer; font-weight: 500; }
  .toolbar button.active { background: #1E3A8A; color: #fff; border-color: #1E3A8A; }
  .doc-root { display: flex; flex-direction: column; align-items: center; gap: 18px; }
  .doc-sheet { width: var(--page-w, 612pt); max-width: 100%; min-height: var(--page-min-h, 792pt); box-sizing: border-box; background: #fff; padding: var(--pad-t, 72pt) var(--pad-r, 72pt) var(--pad-b, 72pt) var(--pad-l, 72pt); box-shadow: 0 2px 12px rgba(15,23,42,.08); border: 1px solid #E2E8F0; position: relative; }
  .doc-notes-sheet, .doc-comments-sheet { min-height: auto; padding: 28pt 48pt; }
  .doc-header { border-bottom: 1px dashed #E2E8F0; padding-bottom: 8pt; margin-bottom: 14pt; opacity: .82; }
  .doc-footer { border-top: 1px dashed #E2E8F0; padding-top: 8pt; margin-top: 18pt; opacity: .82; }
  .doc-p { word-wrap: break-word; overflow-wrap: break-word; }
  .doc-list-marker { display: inline-block; padding-right: 4pt; }
  .doc-link { color: #1D4ED8; text-decoration: underline; }
  .doc-link-int { color: #0F766E; }
  .doc-fn-ref, .doc-fn-back { color: #1D4ED8; text-decoration: none; font-weight: 600; }
  .doc-cm-badge { display: inline-block; font-size: 10px; background: #FEF3C7; color: #92400E; border: 1px solid #F59E0B; border-radius: 4px; padding: 0 4px; margin-left: 3px; text-decoration: none; }
  .doc-commented { background: rgba(254, 243, 199, 0.55); border-bottom: 1px dashed #D97706; }
  .doc-math { font-family: "Cambria Math", Georgia, serif; font-style: italic; background: #F8FAFC; padding: 1px 4px; border-radius: 3px; }
  .doc-table { width: 100%; }
  .doc-img-placeholder { display: inline-flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px; border: 1.5px dashed #94A3B8; background: #F8FAFC; color: #475569; border-radius: 6px; padding: 8px 12px; font-size: 9pt; text-align: center; vertical-align: middle; max-width: 100%; }
  .doc-img-placeholder strong { font-size: 9.5pt; color: #1E3A5F; }
  .doc-notes-title { font-weight: 700; font-size: 11pt; color: #334155; border-bottom: 1px solid #CBD5E1; padding-bottom: 4pt; margin-bottom: 8pt; }
  .doc-note-item { display: flex; gap: 8px; align-items: baseline; margin-bottom: 6pt; font-size: 9.5pt; }
  .doc-note-body { flex: 1; }
  .doc-comment-card { background: #FFFBEB; border: 1px solid #FDE68A; border-radius: 6px; padding: 8px 10px; margin-bottom: 8px; font-size: 10pt; }
  .doc-comment-meta { display: flex; justify-content: space-between; font-size: 9pt; color: #78350F; margin-bottom: 3px; }
  /* Formatting Marks */
  .fm-pilcrow, .fm-cell-mark, .fm-row-mark, .fm-br, .fm-bm-start, .fm-bm-end, .fm-page-break, .fm-col-break, .fm-sect-break, .fm-field-code { display: none; }
  .doc-vanish { display: none; }
  .fm-tab { display: inline-block; width: 24pt; }
  .show-fm .fm-pilcrow, .show-fm .fm-cell-mark, .show-fm .fm-br { display: inline; color: #2563EB; opacity: .7; font-weight: 400; font-style: normal; user-select: none; margin-left: 1px; }
  .show-fm .fm-row-mark { display: table-cell; color: #2563EB; opacity: .65; font-size: 10pt; padding-left: 4px; vertical-align: middle; border: none !important; user-select: none; }
  .show-fm .fm-sp { position: relative; display: inline; }
  .show-fm .fm-sp::before { content: "·"; position: absolute; left: 0; right: 0; top: 50%; transform: translateY(-50%); text-align: center; color: #2563EB; opacity: .58; pointer-events: none; line-height: 1; }
  .show-fm .fm-nbsp { position: relative; display: inline; }
  .show-fm .fm-nbsp::before { content: "°"; position: absolute; left: 0; right: 0; top: 50%; transform: translateY(-50%); text-align: center; color: #2563EB; opacity: .8; pointer-events: none; line-height: 1; }
  .show-fm .fm-tab { position: relative; display: inline-block; width: 24pt; height: 1em; vertical-align: baseline; }
  .show-fm .fm-tab::before { content: "→"; position: absolute; left: 0; right: 0; top: 50%; transform: translateY(-50%); text-align: center; color: #2563EB; opacity: .72; pointer-events: none; line-height: 1; }
  .show-fm .fm-bm-start, .show-fm .fm-bm-end { display: inline; color: #0D9488; font-weight: 700; user-select: none; }
  .show-fm .fm-page-break, .show-fm .fm-col-break, .show-fm .fm-sect-break { display: flex; align-items: center; gap: 8px; margin: 10pt 0; color: #2563EB; font-size: 8.5pt; font-family: ui-monospace, monospace; user-select: none; }
  .show-fm .fm-page-break::before, .show-fm .fm-page-break::after, .show-fm .fm-col-break::before, .show-fm .fm-col-break::after { content: ""; flex: 1; border-top: 1px dotted #3B82F6; }
  .show-fm .fm-sect-break::before, .show-fm .fm-sect-break::after { content: ""; flex: 1; border-top: 3px double #2563EB; }
  .show-fm .doc-vanish { display: inline; border-bottom: 1px dotted #64748B; opacity: .7; }
  .show-fields .doc-field { background: #EFF6FF; border-radius: 3px; padding: 0 2px; }
  .show-fields .fm-field-code { display: inline; font-family: ui-monospace, monospace; font-size: 0.85em; color: #1D4ED8; }
  .show-fields .doc-field-val { display: none; }
  :target { animation: flashTarget 280ms cubic-bezier(0.23, 1, 0.32, 1); }
  @keyframes flashTarget { 0% { background: rgba(13, 116, 206, 0.16); } 100% { background: transparent; } }
</style>
</head>
<body>
<div class="toolbar">
  <button id="btnFm" class="active" onclick="document.getElementById('root').classList.toggle('show-fm');this.classList.toggle('active')">¶ Formatting Marks</button>
  <button id="btnFld" onclick="document.getElementById('root').classList.toggle('show-fields');this.classList.toggle('active')">{ } Field Codes</button>
</div>
<div id="root" class="show-fm">${renderedHtml}</div>
</body>
</html>`;
}
