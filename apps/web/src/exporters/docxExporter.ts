/**
 * Pure-MIT High-Fidelity `.docx` OOXML Exporter (powered by JSZip).
 * Preserves:
 *  - Embedded images (`docImage` -> `word/media/*` + DrawingML `<w:drawing>`)
 *  - External hyperlinks (`link` mark -> `<w:hyperlink r:id="...">`)
 *  - Tables with true 2D grid tracking (`colspan`/`gridSpan`, `rowspan`/`vMerge`, `tblGrid`, shading)
 *  - Multi-level nested bullet, ordered, and task lists (`word/numbering.xml`)
 *  - Semantic heading styles (`word/styles.xml`) + rich inline runs inside headings
 *  - Paragraph alignment, spacing, indents, lineHeight, blockquotes, code blocks, horizontal rules & page breaks
 */

interface MediaEntry {
  rId: string;
  fileName: string;
  ext: string;
  mimeType: string;
  bytes: Uint8Array;
  docPrId: number;
}

interface HyperlinkEntry {
  rId: string;
  url: string;
}

interface ExportContext {
  nextRId: number;
  nextDocPrId: number;
  media: MediaEntry[];
  hyperlinks: HyperlinkEntry[];
  mediaBySrc: Map<string, MediaEntry | null>;
}

function xmlEscape(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function cssColorToHex6(c: unknown): string | null {
  if (typeof c !== 'string') return null;
  const trimmed = c.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.slice(1).toUpperCase();
  if (/^#[0-9a-fA-F]{3}$/.test(trimmed)) {
    const [, r, g, b] = trimmed;
    return `${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  const rgb = trimmed.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0').toUpperCase())
      .join('');
  }
  return null;
}

function mimeToExt(mime: string): { ext: string; mimeType: string } {
  const clean = mime.split(';')[0].trim().toLowerCase();
  if (clean === 'image/jpeg' || clean === 'image/jpg') return { ext: 'jpeg', mimeType: 'image/jpeg' };
  if (clean === 'image/gif') return { ext: 'gif', mimeType: 'image/gif' };
  if (clean === 'image/webp') return { ext: 'png', mimeType: 'image/png' };
  if (clean === 'image/bmp') return { ext: 'bmp', mimeType: 'image/bmp' };
  return { ext: 'png', mimeType: 'image/png' };
}

function decodeBase64ToBytes(b64: string): Uint8Array {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function rasterizeToPngIfNeeded(bytes: Uint8Array, mime: string): Promise<{ bytes: Uint8Array; ext: string; mimeType: string }> {
  const clean = mime.split(';')[0].trim().toLowerCase();
  if (clean === 'image/png' || clean === 'image/jpeg' || clean === 'image/jpg' || clean === 'image/gif') {
    const info = mimeToExt(clean);
    return { bytes, ext: info.ext, mimeType: info.mimeType };
  }
  // Convert WebP / SVG to PNG via browser canvas so Microsoft Word renders reliably
  if (typeof document !== 'undefined' && typeof Image !== 'undefined') {
    try {
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: clean || 'image/png' });
      const url = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = reject;
          el.src = url;
        });
        const w = Math.max(1, img.naturalWidth || 400);
        const h = Math.max(1, img.naturalHeight || 260);
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/png');
          const b64 = dataUrl.split(',')[1];
          if (b64) {
            return { bytes: decodeBase64ToBytes(b64), ext: 'png', mimeType: 'image/png' };
          }
        }
      } finally {
        URL.revokeObjectURL(url);
      }
    } catch {
      // Fall through to raw bytes
    }
  }
  return { bytes, ext: 'png', mimeType: 'image/png' };
}

async function resolveImageMedia(src: string, ctx: ExportContext): Promise<MediaEntry | null> {
  if (!src) return null;
  if (ctx.mediaBySrc.has(src)) return ctx.mediaBySrc.get(src) ?? null;

  try {
    let rawBytes: Uint8Array;
    let rawMime = 'image/png';
    if (src.startsWith('data:')) {
      const match = src.match(/^data:([^;]+);base64,(.+)$/i);
      if (!match) {
        ctx.mediaBySrc.set(src, null);
        return null;
      }
      rawMime = match[1];
      rawBytes = decodeBase64ToBytes(match[2]);
    } else {
      const res = await fetch(src);
      if (!res.ok) {
        ctx.mediaBySrc.set(src, null);
        return null;
      }
      rawMime = res.headers.get('content-type') || 'image/png';
      rawBytes = new Uint8Array(await res.arrayBuffer());
    }
    if (rawBytes.byteLength === 0) {
      ctx.mediaBySrc.set(src, null);
      return null;
    }

    const normalized = await rasterizeToPngIfNeeded(rawBytes, rawMime);
    const rId = `rId${ctx.nextRId++}`;
    const docPrId = ctx.nextDocPrId++;
    const fileName = `image${docPrId}.${normalized.ext}`;
    const entry: MediaEntry = {
      rId,
      fileName,
      ext: normalized.ext,
      mimeType: normalized.mimeType,
      bytes: normalized.bytes,
      docPrId,
    };
    ctx.media.push(entry);
    ctx.mediaBySrc.set(src, entry);
    return entry;
  } catch {
    ctx.mediaBySrc.set(src, null);
    return null;
  }
}

async function preloadAllImages(node: any, ctx: ExportContext): Promise<void> {
  if (!node) return;
  if (node.type === 'docImage' && typeof node.attrs?.src === 'string') {
    await resolveImageMedia(node.attrs.src, ctx);
  }
  if (Array.isArray(node.content)) {
    for (const child of node.content) {
      await preloadAllImages(child, ctx);
    }
  }
}

function registerHyperlink(url: string, ctx: ExportContext): string {
  const existing = ctx.hyperlinks.find((h) => h.url === url);
  if (existing) return existing.rId;
  const rId = `rId${ctx.nextRId++}`;
  ctx.hyperlinks.push({ rId, url });
  return rId;
}

function buildRunPropsXml(marks: any[], extraRPr: string[] = []): string {
  const parts = [...extraRPr];
  for (const m of marks) {
    if (m.type === 'bold') parts.push('<w:b/>');
    else if (m.type === 'italic') parts.push('<w:i/>');
    else if (m.type === 'underline') parts.push('<w:u w:val="single"/>');
    else if (m.type === 'strike') parts.push('<w:strike/>');
    else if (m.type === 'code') {
      parts.push('<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>');
    } else if (m.type === 'superscript') parts.push('<w:vertAlign w:val="superscript"/>');
    else if (m.type === 'subscript') parts.push('<w:vertAlign w:val="subscript"/>');
    else if (m.type === 'textStyle' && m.attrs) {
      const hex = cssColorToHex6(m.attrs.color);
      if (hex) parts.push(`<w:color w:val="${hex}"/>`);
      const bgHex = cssColorToHex6(m.attrs.backgroundColor);
      if (bgHex) parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
      if (m.attrs.fontFamily) {
        const primaryFont = String(m.attrs.fontFamily).split(',')[0].replace(/['"]/g, '').trim();
        if (primaryFont) {
          const esc = xmlEscape(primaryFont);
          parts.push(`<w:rFonts w:ascii="${esc}" w:hAnsi="${esc}" w:eastAsia="${esc}"/>`);
        }
      }
      if (m.attrs.fontSize) {
        const px = parseFloat(String(m.attrs.fontSize));
        if (Number.isFinite(px) && px > 4) {
          const halfPts = Math.round(((px * 72) / 96) * 2);
          parts.push(`<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/>`);
        }
      }
    }
  }
  return parts.length > 0 ? `<w:rPr>${parts.join('')}</w:rPr>` : '';
}

function renderInlineRuns(content: any[] | undefined, ctx: ExportContext, defaultRPr: string[] = []): string {
  if (!Array.isArray(content)) return '';
  return content
    .map((node) => {
      if (node.type === 'hardBreak') return '<w:r><w:br/></w:r>';
      if (node.type !== 'text' || typeof node.text !== 'string' || node.text.length === 0) return '';
      const marks: any[] = Array.isArray(node.marks) ? node.marks : [];
      const linkMark = marks.find((m) => m.type === 'link' && typeof m.attrs?.href === 'string' && m.attrs.href.trim());
      const runExtras = linkMark
        ? [...defaultRPr, '<w:color w:val="2563EB"/>', '<w:u w:val="single"/>']
        : defaultRPr;
      const rPr = buildRunPropsXml(marks, runExtras);
      const runXml = `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(node.text)}</w:t></w:r>`;
      if (linkMark) {
        const href = String(linkMark.attrs.href).trim();
        if (/^(https?:|mailto:|tel:)/i.test(href)) {
          const rId = registerHyperlink(href, ctx);
          return `<w:hyperlink r:id="${rId}" w:history="1">${runXml}</w:hyperlink>`;
        }
      }
      return runXml;
    })
    .join('');
}

function buildParagraphPropsXml(attrs: any, extraParts: string[] = []): string {
  const parts = [...extraParts];
  const align = attrs?.textAlign;
  if (align === 'center' || align === 'right' || align === 'left') {
    parts.push(`<w:jc w:val="${align}"/>`);
  } else if (align === 'justify') {
    parts.push('<w:jc w:val="both"/>');
  }

  const spacingAttrs: string[] = [];
  if (typeof attrs?.marginTop === 'number' && Number.isFinite(attrs.marginTop)) {
    spacingAttrs.push(`w:before="${Math.max(0, Math.round(attrs.marginTop * 15))}"`);
  }
  if (typeof attrs?.marginBottom === 'number' && Number.isFinite(attrs.marginBottom)) {
    spacingAttrs.push(`w:after="${Math.max(0, Math.round(attrs.marginBottom * 15))}"`);
  }
  if (attrs?.lineHeight) {
    const lh = parseFloat(String(attrs.lineHeight));
    if (Number.isFinite(lh) && lh > 0.5 && lh < 5) {
      spacingAttrs.push(`w:line="${Math.round(lh * 240)}" w:lineRule="auto"`);
    }
  }
  if (spacingAttrs.length > 0) {
    parts.push(`<w:spacing ${spacingAttrs.join(' ')}/>`);
  }

  const indAttrs: string[] = [];
  if (typeof attrs?.indent === 'number' && attrs.indent > 0) {
    indAttrs.push(`w:left="${Math.round(attrs.indent * 15)}"`);
  }
  if (typeof attrs?.firstLineIndent === 'number' && attrs.firstLineIndent > 0) {
    indAttrs.push(`w:firstLine="${Math.round(attrs.firstLineIndent * 15)}"`);
  }
  if (indAttrs.length > 0) {
    parts.push(`<w:ind ${indAttrs.join(' ')}/>`);
  }

  return parts.length > 0 ? `<w:pPr>${parts.join('')}</w:pPr>` : '';
}

function renderImageBlock(node: any, ctx: ExportContext): string {
  const src = typeof node.attrs?.src === 'string' ? node.attrs.src : '';
  const media = ctx.mediaBySrc.get(src);
  const alt = xmlEscape(String(node.attrs?.alt || 'Image'));
  const align = node.attrs?.align;
  const jc = align === 'center' ? '<w:jc w:val="center"/>' : align === 'right' ? '<w:jc w:val="right"/>' : '';

  if (!media) {
    return `<w:p>${jc ? `<w:pPr>${jc}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">[图片: ${alt}]</w:t></w:r></w:p>`;
  }

  const rawW = Number(node.attrs?.width);
  const rawH = Number(node.attrs?.height);
  const maxWidthPx = 580; // ~6.04 inches inside A4 margins
  let pxW = Number.isFinite(rawW) && rawW > 0 ? Math.min(rawW, maxWidthPx) : 440;
  let pxH = Number.isFinite(rawH) && rawH > 0 ? rawH * (pxW / (rawW || pxW)) : Math.round(pxW * 0.62);
  pxW = Math.max(24, Math.round(pxW));
  pxH = Math.max(24, Math.round(pxH));
  const cx = pxW * 9525;
  const cy = pxH * 9525;

  return `<w:p>${jc ? `<w:pPr>${jc}</w:pPr>` : ''}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${media.docPrId}" name="${alt}" descr="${alt}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${media.docPrId}" name="${xmlEscape(media.fileName)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${media.rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}

function renderListBlocks(
  listNode: any,
  listKind: 'bullet' | 'ordered' | 'task',
  depth: number,
  ctx: ExportContext,
): string {
  const clampedDepth = Math.max(0, Math.min(8, depth));
  const out: string[] = [];

  for (const li of listNode.content || []) {
    if (!li) continue;
    const isChecked = Boolean(li.attrs?.checked);
    const children: any[] = Array.isArray(li.content) ? li.content : [];
    let firstParaRendered = false;

    for (const child of children) {
      if (child.type === 'bulletList') {
        out.push(renderListBlocks(child, 'bullet', clampedDepth + 1, ctx));
      } else if (child.type === 'orderedList') {
        out.push(renderListBlocks(child, 'ordered', clampedDepth + 1, ctx));
      } else if (child.type === 'taskList') {
        out.push(renderListBlocks(child, 'task', clampedDepth + 1, ctx));
      } else if (child.type === 'paragraph') {
        if (!firstParaRendered) {
          firstParaRendered = true;
          if (listKind === 'task') {
            const leftDxa = 360 * (clampedDepth + 1);
            const pPr = buildParagraphPropsXml(child.attrs, [`<w:ind w:left="${leftDxa}" w:hanging="240"/>`]);
            const prefix = `<w:r><w:t xml:space="preserve">${isChecked ? '☑ ' : '☐ '}</w:t></w:r>`;
            out.push(`<w:p>${pPr}${prefix}${renderInlineRuns(child.content, ctx)}</w:p>`);
          } else {
            const numId = listKind === 'ordered' ? 2 : 1;
            const pPr = buildParagraphPropsXml(child.attrs, [
              `<w:numPr><w:ilvl w:val="${clampedDepth}"/><w:numId w:val="${numId}"/></w:numPr>`,
            ]);
            out.push(`<w:p>${pPr}${renderInlineRuns(child.content, ctx)}</w:p>`);
          }
        } else {
          const leftDxa = 360 * (clampedDepth + 1);
          const pPr = buildParagraphPropsXml(child.attrs, [`<w:ind w:left="${leftDxa}"/>`]);
          out.push(`<w:p>${pPr}${renderInlineRuns(child.content, ctx)}</w:p>`);
        }
      } else {
        out.push(renderBlock(child, ctx));
      }
    }

    if (!firstParaRendered) {
      out.push('<w:p/>');
    }
  }

  return out.join('');
}

/**
 * Renders a TipTap table with true 2D occupancy tracking so `rowspan` emits proper
 * `<w:vMerge w:val="restart"/>` and `<w:vMerge/>` continuation cells on subsequent rows
 * without EVER shifting columns in Microsoft Word or WPS Writer.
 */
function renderTableBlock(tableNode: any, ctx: ExportContext): string {
  const rows: any[] = Array.isArray(tableNode.content) ? tableNode.content : [];
  if (rows.length === 0) return '';

  interface ActiveSpan {
    remainingRows: number;
    colspan: number;
    bgHex: string | null;
  }

  // First pass: measure max column count and colwidths
  const spanGrid = new Map<number, ActiveSpan>();
  let maxCols = 0;
  const colWidthsPx: number[] = [];

  for (const row of rows) {
    let col = 0;
    const cells: any[] = Array.isArray(row.content) ? row.content : [];
    for (const cell of cells) {
      while (spanGrid.has(col)) {
        col += spanGrid.get(col)!.colspan;
      }
      const colspan = Math.max(1, Number(cell.attrs?.colspan ?? 1));
      const rowspan = Math.max(1, Number(cell.attrs?.rowspan ?? 1));
      const cwArr: number[] | undefined = Array.isArray(cell.attrs?.colwidth) ? cell.attrs.colwidth : undefined;
      for (let k = 0; k < colspan; k++) {
        if (cwArr?.[k] && Number.isFinite(cwArr[k])) {
          colWidthsPx[col + k] = cwArr[k];
        }
      }
      if (rowspan > 1) {
        spanGrid.set(col, { remainingRows: rowspan, colspan, bgHex: null });
      }
      col += colspan;
    }
    while (spanGrid.has(col)) {
      col += spanGrid.get(col)!.colspan;
    }
    if (col > maxCols) maxCols = col;
    for (const [cIdx, sp] of Array.from(spanGrid.entries())) {
      sp.remainingRows -= 1;
      if (sp.remainingRows <= 0) spanGrid.delete(cIdx);
    }
  }

  maxCols = Math.max(1, maxCols);
  const totalTblDxa = 9026; // A4 usable width (11906 - 2*1440)
  const defaultColDxa = Math.floor(totalTblDxa / maxCols);
  const gridColsXml = Array.from({ length: maxCols }, (_, i) => {
    const dxa = colWidthsPx[i] ? Math.max(600, Math.round(colWidthsPx[i] * 15)) : defaultColDxa;
    return `<w:gridCol w:w="${dxa}"/>`;
  }).join('');

  // Second pass: emit OOXML rows with continuation <w:vMerge/> placeholders
  const activeSpans = new Map<number, ActiveSpan>();
  const rowsXml: string[] = [];

  for (const row of rows) {
    const cells: any[] = Array.isArray(row.content) ? row.content : [];
    const trParts: string[] = [];
    let col = 0;

    const emitPendingSpansAt = () => {
      while (activeSpans.has(col)) {
        const sp = activeSpans.get(col)!;
        const gs = sp.colspan > 1 ? `<w:gridSpan w:val="${sp.colspan}"/>` : '';
        const shd = sp.bgHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${sp.bgHex}"/>` : '';
        trParts.push(`<w:tc><w:tcPr>${gs}<w:vMerge/>${shd}</w:tcPr><w:p/></w:tc>`);
        sp.remainingRows -= 1;
        if (sp.remainingRows <= 0) activeSpans.delete(col);
        col += sp.colspan;
      }
    };

    for (const cell of cells) {
      emitPendingSpansAt();
      const colspan = Math.max(1, Number(cell.attrs?.colspan ?? 1));
      const rowspan = Math.max(1, Number(cell.attrs?.rowspan ?? 1));
      const bgHex =
        cssColorToHex6(cell.attrs?.backgroundColor) ?? (cell.type === 'tableHeader' ? 'F1F5F9' : null);

      const tcPrParts: string[] = [];
      if (colspan > 1) tcPrParts.push(`<w:gridSpan w:val="${colspan}"/>`);
      if (rowspan > 1) {
        tcPrParts.push('<w:vMerge w:val="restart"/>');
        activeSpans.set(col, { remainingRows: rowspan - 1, colspan, bgHex });
      }
      if (bgHex) tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
      tcPrParts.push('<w:vAlign w:val="center"/>');

      const innerXml = (cell.content || []).map((b: any) => renderBlock(b, ctx)).join('') || '<w:p/>';
      trParts.push(`<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr>${innerXml}</w:tc>`);
      col += colspan;
    }

    // Flush any remaining active vertical spans to the right of the last real cell
    while (col < maxCols) {
      if (activeSpans.has(col)) {
        emitPendingSpansAt();
      } else {
        break;
      }
    }

    const isHeaderRow = cells.length > 0 && cells.every((c) => c.type === 'tableHeader');
    const trPr = isHeaderRow ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
    rowsXml.push(`<w:tr>${trPr}${trParts.join('')}</w:tr>`);
  }

  return `<w:tbl><w:tblPr><w:tblW w:w="${totalTblDxa}" w:type="dxa"/><w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar><w:tblBorders><w:top w:val="single" w:sz="4" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr><w:tblGrid>${gridColsXml}</w:tblGrid>${rowsXml.join('')}</w:tbl>`;
}

function renderBlock(node: any, ctx: ExportContext): string {
  if (!node) return '';
  if (node.type === 'paragraph') {
    const pPr = buildParagraphPropsXml(node.attrs);
    return `<w:p>${pPr}${renderInlineRuns(node.content, ctx)}</w:p>`;
  }
  if (node.type === 'heading') {
    const lvl = Math.max(1, Math.min(6, Number(node.attrs?.level ?? 1)));
    const sz = lvl === 1 ? 40 : lvl === 2 ? 32 : lvl === 3 ? 26 : 22;
    const pPr = buildParagraphPropsXml(node.attrs, [
      `<w:pStyle w:val="Heading${lvl}"/>`,
      `<w:outlineLvl w:val="${lvl - 1}"/>`,
      '<w:spacing w:before="220" w:after="100"/>',
    ]);
    // Preserve ALL rich runs/marks/hyperlinks inside heading!
    const runs = renderInlineRuns(node.content, ctx, ['<w:b/>', `<w:sz w:val="${sz}"/>`, `<w:szCs w:val="${sz}"/>`]);
    return `<w:p>${pPr}${runs}</w:p>`;
  }
  if (node.type === 'docImage') {
    return renderImageBlock(node, ctx);
  }
  if (node.type === 'pageBreak') {
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  }
  if (node.type === 'horizontalRule') {
    return '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr></w:pPr></w:p>';
  }
  if (node.type === 'bulletList') return renderListBlocks(node, 'bullet', 0, ctx);
  if (node.type === 'orderedList') return renderListBlocks(node, 'ordered', 0, ctx);
  if (node.type === 'taskList') return renderListBlocks(node, 'task', 0, ctx);
  if (node.type === 'blockquote') {
    return (node.content || [])
      .map((inner: any) => {
        if (inner.type === 'paragraph') {
          const pPr = buildParagraphPropsXml(inner.attrs, [
            '<w:ind w:left="480"/>',
            '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="94A3B8"/></w:pBdr>',
          ]);
          return `<w:p>${pPr}${renderInlineRuns(inner.content, ctx, ['<w:color w:val="475569"/>'])}</w:p>`;
        }
        return renderBlock(inner, ctx);
      })
      .join('');
  }
  if (node.type === 'codeBlock') {
    const rawText = (node.content || []).map((c: any) => c.text || '').join('');
    const lines = rawText.split('\n');
    return lines
      .map(
        (line: string) =>
          `<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/><w:spacing w:before="20" w:after="20"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr><w:t xml:space="preserve">${xmlEscape(line)}</w:t></w:r></w:p>`,
      )
      .join('');
  }
  if (node.type === 'table') {
    return renderTableBlock(node, ctx);
  }
  return '';
}

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="heading 5"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="4"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading6"><w:name w:val="heading 6"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="5"/></w:pPr><w:rPr><w:b/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
</w:styles>`;

function buildNumberingXml(): string {
  const bulletChars = ['•', '◦', '▪', '•', '◦', '▪', '•', '◦', '▪'];
  const bulletLevels = bulletChars
    .map(
      (ch, lvl) =>
        `<w:lvl w:ilvl="${lvl}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${ch}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${360 * (lvl + 1)}" w:hanging="240"/></w:pPr></w:lvl>`,
    )
    .join('');
  const orderedLevels = Array.from({ length: 9 }, (_, lvl) => {
    const fmt = lvl % 3 === 0 ? 'decimal' : lvl % 3 === 1 ? 'lowerLetter' : 'lowerRoman';
    return `<w:lvl w:ilvl="${lvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${lvl + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${360 * (lvl + 1)}" w:hanging="240"/></w:pPr></w:lvl>`;
  }).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">${bulletLevels}</w:abstractNum>
  <w:abstractNum w:abstractNumId="1">${orderedLevels}</w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`;
}

export async function exportTipTapJsonToDocxBlob(docJson: any): Promise<Blob> {
  const { default: JSZip } = await import('jszip');
  const ctx: ExportContext = {
    nextRId: 3, // rId1 = styles.xml, rId2 = numbering.xml
    nextDocPrId: 1,
    media: [],
    hyperlinks: [],
    mediaBySrc: new Map(),
  };

  await preloadAllImages(docJson, ctx);

  const bodyXml = (docJson?.content || []).map((n: any) => renderBlock(n, ctx)).join('');
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
  <w:body>
    ${bodyXml || '<w:p/>'}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`;

  const docRels: string[] = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
  ];
  for (const m of ctx.media) {
    docRels.push(
      `<Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.fileName}"/>`,
    );
  }
  for (const h of ctx.hyperlinks) {
    docRels.push(
      `<Relationship Id="${h.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${xmlEscape(h.url)}" TargetMode="External"/>`,
    );
  }

  const extraExts = new Map<string, string>();
  for (const m of ctx.media) {
    extraExts.set(m.ext, m.mimeType);
  }
  const mediaDefaultsXml = Array.from(extraExts.entries())
    .map(([ext, mime]) => `  <Default Extension="${ext}" ContentType="${mime}"/>`)
    .join('\n');

  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
${mediaDefaultsXml}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', STYLES_XML);
  zip.file('word/numbering.xml', buildNumberingXml());
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${docRels.join('\n  ')}
</Relationships>`,
  );
  for (const m of ctx.media) {
    zip.file(`word/media/${m.fileName}`, m.bytes);
  }

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}
