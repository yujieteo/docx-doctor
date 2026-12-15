import type {
  BorderSpec,
  BoxBorders,
  ChartModel,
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
    if (st.underlineColor) parts.push(`text-decoration-color:${st.underlineColor}`);
  }
  if (st.smallCaps) parts.push("font-variant:small-caps");
  if (st.letterSpacingPt && Math.abs(st.letterSpacingPt) > 0.05) {
    parts.push(`letter-spacing:${st.letterSpacingPt.toFixed(2)}pt`);
  }
  if (st.positionPt && Math.abs(st.positionPt) > 0.1) {
    parts.push(`position:relative;top:${(-st.positionPt).toFixed(1)}pt`);
  }
  if (st.vertAlign === "superscript") parts.push("vertical-align:super;font-size:0.72em");
  else if (st.vertAlign === "subscript") parts.push("vertical-align:sub;font-size:0.72em");
  if (st.highlight) parts.push(`background-color:${st.highlight}`);
  else if (st.shading) parts.push(`background-color:${st.shading}`);
  return parts.join(";");
}

function renderChartSvg(chart: ChartModel, widthPt: number, heightPt: number): string {
  const w = Math.max(180, Math.min(540, widthPt));
  const h = Math.max(120, Math.min(360, heightPt));
  const padL = chart.chartType === "bar" ? 64 : 40;
  const padR = 16;
  const padT = chart.title ? 28 : 14;
  const padB = chart.series.length > 1 ? 42 : 28;
  const plotW = Math.max(40, w - padL - padR);
  const plotH = Math.max(40, h - padT - padB);
  const parts: string[] = [
    `<svg class="doc-chart" viewBox="0 0 ${w.toFixed(1)} ${h.toFixed(1)}" style="width:${widthPt.toFixed(1)}pt;max-width:100%;height:auto;display:inline-block;vertical-align:middle;" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="${escHtml(chart.title || "Chart")}">`,
    `<rect x="0.5" y="0.5" width="${(w - 1).toFixed(1)}" height="${(h - 1).toFixed(1)}" rx="3" fill="#FFFFFF" stroke="#D1D5DB" stroke-width="0.75"/>`,
  ];
  if (chart.title) {
    parts.push(`<text x="${(w / 2).toFixed(1)}" y="17" text-anchor="middle" font-size="10.5" font-weight="700" fill="#1F2937" font-family="Calibri,Helvetica,Arial,sans-serif">${escHtml(chart.title)}</text>`);
  }
  const allVals = chart.series.flatMap((s) => s.values);
  const maxVal = Math.max(1, ...allVals.map((v) => Math.abs(v)));
  const minVal = Math.min(0, ...allVals);
  const span = Math.max(1e-6, maxVal - minVal);
  const catCount = Math.max(1, chart.categories.length, ...chart.series.map((s) => s.values.length));

  if (chart.chartType === "pie") {
    const s = chart.series[0];
    const total = s ? s.values.reduce((a, b) => a + Math.max(0, b), 0) : 0;
    const cx = padL + plotW * 0.36;
    const cy = padT + plotH * 0.5;
    const r = Math.max(20, Math.min(plotW * 0.32, plotH * 0.44));
    const palette = ["#2F5597", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#7030A0", "#C00000"];
    if (s && total > 0) {
      let angle = -Math.PI / 2;
      for (let i = 0; i < s.values.length; i++) {
        const v = Math.max(0, s.values[i]);
        const frac = v / total;
        const nextAngle = angle + frac * Math.PI * 2;
        const x1 = cx + r * Math.cos(angle);
        const y1 = cy + r * Math.sin(angle);
        const x2 = cx + r * Math.cos(nextAngle);
        const y2 = cy + r * Math.sin(nextAngle);
        const largeArc = frac > 0.5 ? 1 : 0;
        const col = palette[i % palette.length];
        parts.push(`<path d="M ${cx.toFixed(1)} ${cy.toFixed(1)} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r.toFixed(1)} ${r.toFixed(1)} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z" fill="${col}" stroke="#FFFFFF" stroke-width="1"/>`);
        const ly = padT + 14 + i * 13;
        if (ly < h - 8) {
          const lx = cx + r + 16;
          const lbl = `${chart.categories[i] ?? `Slice ${i + 1}`} (${Math.round(frac * 100)}%)`;
          parts.push(`<rect x="${lx.toFixed(1)}" y="${(ly - 7).toFixed(1)}" width="8" height="8" rx="1.5" fill="${col}"/>`);
          parts.push(`<text x="${(lx + 11).toFixed(1)}" y="${ly.toFixed(1)}" font-size="8" fill="#374151" font-family="Calibri,Helvetica,Arial,sans-serif">${escHtml(lbl.slice(0, 24))}</text>`);
        }
        angle = nextAngle;
      }
    }
  } else if (chart.chartType === "bar") {
    for (let t = 0; t <= 4; t++) {
      const gx = padL + (plotW * t) / 4;
      const val = minVal + (span * t) / 4;
      parts.push(`<line x1="${gx.toFixed(1)}" y1="${padT}" x2="${gx.toFixed(1)}" y2="${(padT + plotH).toFixed(1)}" stroke="#E5E7EB" stroke-width="0.6"/>`);
      parts.push(`<text x="${gx.toFixed(1)}" y="${(padT + plotH + 11).toFixed(1)}" text-anchor="middle" font-size="7.5" fill="#6B7280" font-family="Calibri,Helvetica,Arial,sans-serif">${Math.round(val)}</text>`);
    }
    const groupH = plotH / catCount;
    const barH = Math.max(4, (groupH * 0.72) / Math.max(1, chart.series.length));
    for (let c = 0; c < catCount; c++) {
      const gy = padT + c * groupH;
      const cat = chart.categories[c] ?? String(c + 1);
      parts.push(`<text x="${(padL - 5).toFixed(1)}" y="${(gy + groupH / 2 + 2.5).toFixed(1)}" text-anchor="end" font-size="8" fill="#374151" font-family="Calibri,Helvetica,Arial,sans-serif">${escHtml(cat.slice(0, 12))}</text>`);
      chart.series.forEach((s, sIdx) => {
        const v = s.values[c] ?? 0;
        const bw = Math.max(1, ((v - minVal) / span) * plotW);
        const by = gy + groupH * 0.14 + sIdx * barH;
        parts.push(`<rect x="${padL}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(2, barH - 1).toFixed(1)}" fill="${s.color}"/>`);
      });
    }
  } else {
    // Column / line / area
    for (let t = 0; t <= 4; t++) {
      const gy = padT + plotH - (plotH * t) / 4;
      const val = minVal + (span * t) / 4;
      parts.push(`<line x1="${padL}" y1="${gy.toFixed(1)}" x2="${(padL + plotW).toFixed(1)}" y2="${gy.toFixed(1)}" stroke="#E5E7EB" stroke-width="0.6"/>`);
      parts.push(`<text x="${(padL - 5).toFixed(1)}" y="${(gy + 2.5).toFixed(1)}" text-anchor="end" font-size="7.5" fill="#6B7280" font-family="Calibri,Helvetica,Arial,sans-serif">${Math.round(val)}</text>`);
    }
    const zeroY = padT + plotH - ((0 - minVal) / span) * plotH;
    parts.push(`<line x1="${padL}" y1="${zeroY.toFixed(1)}" x2="${(padL + plotW).toFixed(1)}" y2="${zeroY.toFixed(1)}" stroke="#9CA3AF" stroke-width="0.9"/>`);
    const groupW = plotW / catCount;
    if (chart.chartType === "line" || chart.chartType === "area") {
      chart.series.forEach((s) => {
        const pts: string[] = [];
        for (let c = 0; c < Math.min(catCount, s.values.length); c++) {
          const px = padL + (c + 0.5) * groupW;
          const py = padT + plotH - ((s.values[c] - minVal) / span) * plotH;
          pts.push(`${px.toFixed(1)},${py.toFixed(1)}`);
        }
        if (pts.length > 0) {
          parts.push(`<polyline fill="none" stroke="${s.color}" stroke-width="1.8" points="${pts.join(" ")}"/>`);
          for (const pt of pts) {
            const [px, py] = pt.split(",");
            parts.push(`<circle cx="${px}" cy="${py}" r="2.4" fill="${s.color}"/>`);
          }
        }
      });
    } else {
      const barW = Math.max(4, (groupW * 0.72) / Math.max(1, chart.series.length));
      for (let c = 0; c < catCount; c++) {
        chart.series.forEach((s, sIdx) => {
          const v = s.values[c] ?? 0;
          const py = padT + plotH - ((v - minVal) / span) * plotH;
          const bx = padL + c * groupW + groupW * 0.14 + sIdx * barW;
          const topY = Math.min(py, zeroY);
          const bh = Math.max(1, Math.abs(zeroY - py));
          parts.push(`<rect x="${bx.toFixed(1)}" y="${topY.toFixed(1)}" width="${Math.max(2, barW - 1).toFixed(1)}" height="${bh.toFixed(1)}" fill="${s.color}"/>`);
        });
      }
    }
    for (let c = 0; c < catCount; c++) {
      const cx = padL + (c + 0.5) * groupW;
      const cat = chart.categories[c] ?? String(c + 1);
      parts.push(`<text x="${cx.toFixed(1)}" y="${(padT + plotH + 11).toFixed(1)}" text-anchor="middle" font-size="7.5" fill="#374151" font-family="Calibri,Helvetica,Arial,sans-serif">${escHtml(cat.slice(0, 11))}</text>`);
    }
    if (chart.series.length > 1) {
      let lx = padL;
      const ly = h - 8;
      for (const s of chart.series) {
        parts.push(`<rect x="${lx.toFixed(1)}" y="${(ly - 6.5).toFixed(1)}" width="7" height="7" rx="1" fill="${s.color}"/>`);
        parts.push(`<text x="${(lx + 10).toFixed(1)}" y="${ly.toFixed(1)}" font-size="7.5" fill="#374151" font-family="Calibri,Helvetica,Arial,sans-serif">${escHtml(s.name.slice(0, 16))}</text>`);
        lx += Math.min(95, 22 + s.name.length * 4.5);
      }
    }
  }
  parts.push(`</svg>`);
  return parts.join("");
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

      case "chart":
        return renderChartSvg(inl.chart, inl.chart.widthPt, inl.chart.heightPt);

      case "image": {
        let imgTag: string;
        const floatCss =
          inl.anchor && (inl.anchor.wrap === "square" || inl.anchor.wrap === "tight")
            ? inl.anchor.posHAlign === "right"
              ? `float:right;margin:0 0 ${(inl.anchor.distBPt || 6).toFixed(1)}pt ${(inl.anchor.distLPt || 10).toFixed(1)}pt;`
              : `float:left;margin:0 ${(inl.anchor.distRPt || 10).toFixed(1)}pt ${(inl.anchor.distBPt || 6).toFixed(1)}pt 0;`
            : "";
        if (!inl.browserRenderable) {
          imgTag = `<span class="doc-img-placeholder" style="${floatCss}width:${Math.min(460, Math.max(110, inl.widthPt)).toFixed(1)}pt;min-height:${Math.min(260, Math.max(48, inl.heightPt)).toFixed(1)}pt;" title="${escHtml(inl.mediaPath)}"><strong>${escHtml(inl.format.toUpperCase())} Figure</strong><span>${escHtml(inl.alt)} (${Math.round(inl.widthPt)}×${Math.round(inl.heightPt)} pt — preserved in .docx)</span></span>`;
        } else {
          const src = getImgUrl(inl.mediaPath, inl.mime, inl.bytes);
          if (inl.crop) {
            const visW = Math.max(0.05, 1 - inl.crop.left - inl.crop.right);
            const visH = Math.max(0.05, 1 - inl.crop.top - inl.crop.bottom);
            const innerW = (100 / visW).toFixed(2);
            const innerH = (100 / visH).toFixed(2);
            const offL = (-(inl.crop.left / visW) * 100).toFixed(2);
            const offT = (-(inl.crop.top / visH) * 100).toFixed(2);
            imgTag = `<span class="doc-img-crop" style="${floatCss}display:inline-block;overflow:hidden;position:relative;width:${inl.widthPt.toFixed(1)}pt;height:${inl.heightPt.toFixed(1)}pt;max-width:100%;vertical-align:middle;"><img class="doc-img" src="${src}" alt="${escHtml(inl.alt)}" style="position:absolute;left:${offL}%;top:${offT}%;width:${innerW}%;height:${innerH}%;max-width:none;" /></span>`;
          } else {
            imgTag = `<img class="doc-img" src="${src}" alt="${escHtml(inl.alt)}" style="${floatCss}width:${inl.widthPt.toFixed(1)}pt;height:${inl.heightPt.toFixed(1)}pt;max-width:100%;height:auto;vertical-align:middle;" />`;
          }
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
    const lineHeightCss =
      st.lineRule === "exact" && st.lineValPt
        ? `line-height:${st.lineValPt.toFixed(1)}pt`
        : `line-height:${st.lineHeight.toFixed(2)}`;
    const cssParts: string[] = [
      `text-align:${st.align}`,
      `margin-top:${st.spaceBeforePt.toFixed(1)}pt`,
      `margin-bottom:${st.spaceAfterPt.toFixed(1)}pt`,
      lineHeightCss,
    ];
    if (st.keepNext) cssParts.push("break-after:avoid;page-break-after:avoid");
    if (st.keepLines) cssParts.push("break-inside:avoid;page-break-inside:avoid");
    if (st.widowControl) cssParts.push("orphans:2;widows:2");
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
    let targetW = tbl.totalWidthPt;
    if (tbl.tableWidthPct && tbl.tableWidthPct > 0) {
      targetW = availWidthPt * (tbl.tableWidthPct / 100);
    } else if (tbl.tableWidthPt && tbl.tableWidthPt > 0) {
      targetW = Math.min(availWidthPt, tbl.tableWidthPt);
    }
    const isWide = targetW > availWidthPt || tbl.colWidthsPt.length >= 6;
    const widthScale = tbl.totalWidthPt > availWidthPt && tbl.totalWidthPt > 0 ? availWidthPt / tbl.totalWidthPt : 1;
    const tblCss: string[] = [
      tbl.roundedPt ? "border-collapse:separate;border-spacing:0" : "border-collapse:collapse",
      "margin:6pt 0",
      tbl.tableWidthPct
        ? `width:${Math.min(100, tbl.tableWidthPct).toFixed(1)}%`
        : tbl.isTextBox && tbl.tableWidthPt
          ? `width:${Math.min(availWidthPt, tbl.tableWidthPt).toFixed(1)}pt`
          : "width:100%",
      "max-width:100%",
      isWide ? "table-layout:fixed" : "table-layout:auto",
    ];
    if (tbl.indentLeftPt && tbl.align === "left") tblCss.push(`margin-left:${tbl.indentLeftPt.toFixed(1)}pt`);
    if (tbl.align === "center") tblCss.push("margin-left:auto;margin-right:auto");
    else if (tbl.align === "right") tblCss.push("margin-left:auto");
    if (tbl.roundedPt) tblCss.push(`border-radius:${tbl.roundedPt.toFixed(1)}pt;overflow:hidden`);
    const tb = tbl.borders;
    // Respect borderless Word layout tables — never invent gridlines when none exist!
    const defaultBdr: BorderSpec | undefined = undefined;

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
            if (tbl.roundedPt && isFirstRow && isLastRow && isFirstCol && isLastCol) {
              cellCss.push(`border-radius:${tbl.roundedPt.toFixed(1)}pt`);
            }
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
        const trCss: string[] = [];
        if (row.cantSplit) trCss.push("break-inside:avoid;page-break-inside:avoid");
        if (row.heightPt && row.heightPt > 0) trCss.push(`height:${row.heightPt.toFixed(1)}pt`);
        return `<tr class="doc-tr"${trCss.length ? ` style="${trCss.join(";")}"` : ""}>${cellsHtml}<td class="fm-row-mark" aria-hidden="true">¤</td></tr>`;
      })
      .join("");

    return `<table class="doc-table${tbl.isBorderless ? " doc-table-borderless" : ""}" style="${tblCss.join(";")}"><tbody>${rowsHtml}</tbody></table>`;
  };

  const renderBlock = (block: DocBlock, isLastInCell = false, availWidthPt = 468): string => {
    if (block.kind === "paragraph") return renderParagraph(block, isLastInCell);
    return renderTable(block, availWidthPt);
  };

  const renderSection = (sec: DocSection, sIdx: number): string => {
    const contentW = Math.max(120, sec.widthPt - sec.marginLeftPt - sec.marginRightPt);
    const pageCssParts = [
      `--page-w:${sec.widthPt.toFixed(1)}pt`,
      `--page-min-h:${sec.heightPt.toFixed(1)}pt`,
      `--pad-t:${sec.marginTopPt.toFixed(1)}pt`,
      `--pad-r:${sec.marginRightPt.toFixed(1)}pt`,
      `--pad-b:${sec.marginBottomPt.toFixed(1)}pt`,
      `--pad-l:${sec.marginLeftPt.toFixed(1)}pt`,
    ];
    if (model.pageBackgroundColor) pageCssParts.push(`background-color:${model.pageBackgroundColor}`);
    if (sec.pageBorders) {
      const pb = boxBordersCss(sec.pageBorders);
      if (pb) pageCssParts.push(pb);
    }

    const activeHeader = sec.titlePg ? sec.firstHeaderBlocks : sec.headerBlocks;
    const activeFooter = sec.titlePg ? sec.firstFooterBlocks : sec.footerBlocks;

    const headerHtml =
      activeHeader.length > 0
        ? `<header class="doc-header" title="Document Header">${activeHeader.map((b) => renderBlock(b, false, contentW)).join("")}</header>`
        : "";
    const bodyCssParts: string[] = [];
    if (sec.columns.count > 1) {
      bodyCssParts.push(`column-count:${sec.columns.count}`);
      bodyCssParts.push(`column-gap:${sec.columns.spacePt.toFixed(1)}pt`);
      if (sec.columns.sep) bodyCssParts.push(`column-rule:0.6pt solid #CBD5E1`);
    }
    const bodyHtml = sec.blocks.map((b) => renderBlock(b, false, sec.columns.count > 1 ? (contentW - sec.columns.spacePt * (sec.columns.count - 1)) / sec.columns.count : contentW)).join("");
    const footerHtml =
      activeFooter.length > 0
        ? `<footer class="doc-footer" title="Document Footer">${activeFooter.map((b) => renderBlock(b, false, contentW)).join("")}</footer>`
        : "";

    return `<section class="doc-sheet" data-section="${sIdx + 1}" style="${pageCssParts.join(";")}">${headerHtml}<div class="doc-body"${bodyCssParts.length ? ` style="${bodyCssParts.join(";")}"` : ""}>${bodyHtml}</div>${footerHtml}</section>`;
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

export interface PrintPageHint {
  widthPt: number;
  heightPt: number;
  marginTopPt: number;
  marginRightPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
}

export function buildStandaloneDocumentHtml(title: string, renderedHtml: string, pageHint?: PrintPageHint): string {
  const pw = pageHint ? `${pageHint.widthPt.toFixed(1)}pt` : "612pt";
  const ph = pageHint ? `${pageHint.heightPt.toFixed(1)}pt` : "792pt";
  const mt = pageHint ? `${pageHint.marginTopPt.toFixed(1)}pt` : "72pt";
  const mr = pageHint ? `${pageHint.marginRightPt.toFixed(1)}pt` : "72pt";
  const mb = pageHint ? `${pageHint.marginBottomPt.toFixed(1)}pt` : "72pt";
  const ml = pageHint ? `${pageHint.marginLeftPt.toFixed(1)}pt` : "72pt";
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escHtml(title || "Repaired Document")}</title>
<style>
  body { margin: 0; padding: 24px; background: #F1F5F9; font-family: Calibri, -apple-system, BlinkMacSystemFont, "Segoe UI", Helvetica, Arial, sans-serif; color: #111827; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  .toolbar { max-width: 650pt; margin: 0 auto 14px; display: flex; gap: 10px; align-items: center; font-size: 13px; }
  .toolbar button { padding: 5px 10px; border: 1px solid #CBD5E1; background: #fff; border-radius: 6px; cursor: pointer; font-weight: 500; }
  .toolbar button.active { background: #1E3A8A; color: #fff; border-color: #1E3A8A; }
  .doc-root { display: flex; flex-direction: column; align-items: center; gap: 18px; }
  .doc-sheet { width: var(--page-w, 612pt); max-width: 100%; min-height: var(--page-min-h, 792pt); box-sizing: border-box; background: #fff; padding: var(--pad-t, 72pt) var(--pad-r, 72pt) var(--pad-b, 72pt) var(--pad-l, 72pt); box-shadow: 0 2px 12px rgba(15,23,42,.08); border: 1px solid #E2E8F0; position: relative; }
  .doc-notes-sheet, .doc-comments-sheet { min-height: auto; padding: 28pt 48pt; }
  .doc-header { border-bottom: 1px dashed #E2E8F0; padding-bottom: 8pt; margin-bottom: 14pt; opacity: .88; }
  .doc-footer { border-top: 1px dashed #E2E8F0; padding-top: 8pt; margin-top: 18pt; opacity: .88; }
  .doc-body::after { content: ""; display: block; clear: both; }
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
  @page { size: ${pw} ${ph}; margin: ${mt} ${mr} ${mb} ${ml}; }
  @media print {
    body { margin: 0; padding: 0; background: #FFFFFF !important; }
    .toolbar { display: none !important; }
    .doc-root { display: block; gap: 0; }
    .doc-sheet { width: 100% !important; min-height: auto !important; padding: 0 !important; margin: 0 !important; border: none !important; box-shadow: none !important; break-after: page; page-break-after: always; }
    .doc-sheet:last-child { break-after: auto; page-break-after: auto; }
    .doc-header { border-bottom: none; opacity: 1; }
    .doc-footer { border-top: none; opacity: 1; }
    .fm-pilcrow, .fm-cell-mark, .fm-row-mark, .fm-br, .fm-bm-start, .fm-bm-end, .fm-field-code, .fm-sp::before, .fm-nbsp::before, .fm-tab::before { display: none !important; content: none !important; }
    .fm-page-break { display: block !important; height: 0; margin: 0; border: none; break-after: page; page-break-after: always; visibility: hidden; }
    .fm-page-break span { display: none !important; }
  }
</style>
</head>
<body>
<div class="toolbar">
  <button id="btnFm" class="active" onclick="document.getElementById('root').classList.toggle('show-fm');this.classList.toggle('active')">¶ Formatting Marks</button>
  <button id="btnFld" onclick="document.getElementById('root').classList.toggle('show-fields');this.classList.toggle('active')">{ } Field Codes</button>
  <button onclick="window.print()">Print / Save PDF</button>
</div>
<div id="root" class="show-fm">${renderedHtml}</div>
</body>
</html>`;
}
