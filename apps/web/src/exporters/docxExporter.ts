import type { DocPageSetup } from '@online-office/shared-schema';

/**
 * Pure-MIT High-Fidelity `.docx` OOXML Exporter (powered by JSZip).
 * Preserves:
 *  - Strict ECMA-376 `<w:pPr>` / `<w:rPr>` schema ordering with zero duplicate tags
 *  - Embedded images (`docImage` -> `word/media/*` + DrawingML `<w:drawing>`) with true aspect-ratio probing
 *  - External hyperlinks (`link` mark -> `<w:hyperlink r:id="...">`)
 *  - Tables with true 2D grid tracking (`colspan`/`gridSpan`, `rowspan`/`vMerge`, normalized `tblGrid`, `<w:tcW>`, per-cell `<w:tcBorders>`, `vAlign`, shading)
 *  - Multi-level nested bullet, ordered (decimal / alpha / roman), and task lists (`word/numbering.xml`)
 *  - Native `callout` blocks, semantic heading styles, paragraph shading/borders, exact lineHeight, page setup & header/footer parts
 */

export interface DocxExportOptions {
  pageSetup?: DocPageSetup;
}

interface MediaEntry {
  rId: string;
  fileName: string;
  ext: string;
  mimeType: string;
  bytes: Uint8Array;
  docPrId: number;
  naturalWidth?: number;
  naturalHeight?: number;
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
  usableWidthDxa: number;
}

interface RunPropsSpec {
  rFonts?: string;
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  color?: string;
  szHalfPts?: number;
  shdFill?: string;
  underline?: boolean;
  vertAlign?: 'superscript' | 'subscript';
}

interface ParaPropsSpec {
  pStyle?: string;
  numPr?: { ilvl: number; numId: number };
  pBdr?: {
    top?: string;
    bottom?: string;
    left?: string;
    right?: string;
  };
  shdFill?: string;
  spacing?: {
    before?: number;
    after?: number;
    line?: number;
    lineRule?: 'auto' | 'exact' | 'atLeast';
  };
  ind?: {
    left?: number;
    firstLine?: number;
    hanging?: number;
  };
  jc?: 'left' | 'center' | 'right' | 'both';
  outlineLvl?: number;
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

function cssBorderToOoxmlTag(side: 'top' | 'right' | 'bottom' | 'left', cssVal: unknown): string | null {
  if (typeof cssVal !== 'string') return null;
  const v = cssVal.trim();
  if (!v) return null;
  if (v === 'none' || v === '0' || v === '0px') {
    return `<w:${side} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
  }
  const pxMatch = v.match(/([\d.]+)\s*px/i);
  const px = pxMatch ? parseFloat(pxMatch[1]) : 1;
  const sz = Math.max(4, Math.min(48, Math.round(px * 6)));
  let style = 'single';
  if (/\bdouble\b/i.test(v)) style = 'double';
  else if (/\bdashed\b/i.test(v)) style = 'dashed';
  else if (/\bdotted\b/i.test(v)) style = 'dotted';
  const colorMatch = v.match(/(#[0-9a-fA-F]{3,6}|rgba?\([^)]+\))/i);
  const hex = cssColorToHex6(colorMatch?.[1]) ?? 'CBD5E1';
  return `<w:${side} w:val="${style}" w:sz="${sz}" w:space="0" w:color="${hex}"/>`;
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
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(b64, 'base64'));
  }
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Probe natural pixel dimensions directly from PNG/JPEG/GIF/BMP headers (browser + Node). */
export function probeImageDimensionsFromBytes(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    // PNG IHDR
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const w = dv.getUint32(16, false);
    const h = dv.getUint32(20, false);
    if (w > 0 && h > 0 && w < 30000 && h < 30000) return { width: w, height: h };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    // GIF87a / GIF89a
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const w = dv.getUint16(6, true);
    const h = dv.getUint16(8, true);
    if (w > 0 && h > 0) return { width: w, height: h };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    // JPEG SOF0/SOF1/SOF2
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) {
        offset++;
        continue;
      }
      while (offset < bytes.length && bytes[offset] === 0xff) offset++;
      if (offset >= bytes.length) break;
      const marker = bytes[offset++];
      if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
      if (offset + 2 > bytes.length) break;
      const segLen = (bytes[offset] << 8) | bytes[offset + 1];
      if (segLen < 2 || offset + segLen > bytes.length) break;
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        if (offset + 7 <= bytes.length) {
          const h = (bytes[offset + 3] << 8) | bytes[offset + 4];
          const w = (bytes[offset + 5] << 8) | bytes[offset + 6];
          if (w > 0 && h > 0) return { width: w, height: h };
        }
        break;
      }
      offset += segLen;
    }
  }
  return null;
}

async function rasterizeToPngIfNeeded(
  bytes: Uint8Array,
  mime: string,
): Promise<{ bytes: Uint8Array; ext: string; mimeType: string; naturalWidth?: number; naturalHeight?: number }> {
  const clean = mime.split(';')[0].trim().toLowerCase();
  if (clean === 'image/png' || clean === 'image/jpeg' || clean === 'image/jpg' || clean === 'image/gif') {
    const info = mimeToExt(clean);
    const dims = probeImageDimensionsFromBytes(bytes);
    return {
      bytes,
      ext: info.ext,
      mimeType: info.mimeType,
      naturalWidth: dims?.width,
      naturalHeight: dims?.height,
    };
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
            return {
              bytes: decodeBase64ToBytes(b64),
              ext: 'png',
              mimeType: 'image/png',
              naturalWidth: w,
              naturalHeight: h,
            };
          }
        }
      } finally {
        URL.revokeObjectURL(url);
      }
    } catch {
      // Fall through to raw bytes
    }
  }
  const dims = probeImageDimensionsFromBytes(bytes);
  return {
    bytes,
    ext: 'png',
    mimeType: 'image/png',
    naturalWidth: dims?.width,
    naturalHeight: dims?.height,
  };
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
      naturalWidth: normalized.naturalWidth,
      naturalHeight: normalized.naturalHeight,
    };
    ctx.media.push(entry);
    ctx.mediaBySrc.set(src, entry);
    return entry;
  } catch {
    ctx.mediaBySrc.set(src, null);
    return null;
  }
}

function collectImageSrcs(node: any, out: Set<string>): void {
  if (!node) return;
  if (node.type === 'docImage' && typeof node.attrs?.src === 'string' && node.attrs.src) {
    out.add(node.attrs.src);
  }
  if (Array.isArray(node.content)) {
    for (const child of node.content) {
      collectImageSrcs(child, out);
    }
  }
}

async function preloadAllImages(node: any, ctx: ExportContext): Promise<void> {
  const srcs = new Set<string>();
  collectImageSrcs(node, srcs);
  const queue = Array.from(srcs);
  const concurrency = 6;
  let cursor = 0;
  const worker = async () => {
    while (cursor < queue.length) {
      const src = queue[cursor++];
      await resolveImageMedia(src, ctx);
    }
  };
  await Promise.all(Array.from({ length: Math.min(concurrency, queue.length) }, () => worker()));
}

function registerHyperlink(url: string, ctx: ExportContext): string {
  const existing = ctx.hyperlinks.find((h) => h.url === url);
  if (existing) return existing.rId;
  const rId = `rId${ctx.nextRId++}`;
  ctx.hyperlinks.push({ rId, url });
  return rId;
}

/**
 * Emits `<w:rPr>` in strict ECMA-376 CT_RPr schema order with zero duplicate elements:
 * rFonts -> b -> i -> strike -> color -> sz -> szCs -> u -> shd -> vertAlign
 */
function buildRunPropsXml(marks: any[], baseSpec: RunPropsSpec = {}): string {
  const spec: RunPropsSpec = { ...baseSpec };
  for (const m of marks) {
    if (m.type === 'bold') spec.bold = true;
    else if (m.type === 'italic') spec.italic = true;
    else if (m.type === 'underline') spec.underline = true;
    else if (m.type === 'strike') spec.strike = true;
    else if (m.type === 'code') {
      spec.rFonts = spec.rFonts ?? 'Consolas';
      spec.shdFill = spec.shdFill ?? 'F1F5F9';
    } else if (m.type === 'superscript') spec.vertAlign = 'superscript';
    else if (m.type === 'subscript') spec.vertAlign = 'subscript';
    else if (m.type === 'textStyle' && m.attrs) {
      const hex = cssColorToHex6(m.attrs.color);
      if (hex) spec.color = hex;
      const bgHex = cssColorToHex6(m.attrs.backgroundColor);
      if (bgHex) spec.shdFill = bgHex;
      if (m.attrs.fontFamily) {
        const primaryFont = String(m.attrs.fontFamily).split(',')[0].replace(/['"]/g, '').trim();
        if (primaryFont) spec.rFonts = primaryFont;
      }
      if (m.attrs.fontSize) {
        const px = parseFloat(String(m.attrs.fontSize));
        if (Number.isFinite(px) && px > 4) {
          spec.szHalfPts = Math.round(((px * 72) / 96) * 2);
        }
      }
    }
  }

  const parts: string[] = [];
  if (spec.rFonts) {
    const esc = xmlEscape(spec.rFonts);
    parts.push(`<w:rFonts w:ascii="${esc}" w:hAnsi="${esc}" w:eastAsia="${esc}"/>`);
  }
  if (spec.bold) parts.push('<w:b/>');
  if (spec.italic) parts.push('<w:i/>');
  if (spec.strike) parts.push('<w:strike/>');
  if (spec.color) parts.push(`<w:color w:val="${spec.color}"/>`);
  if (spec.szHalfPts) parts.push(`<w:sz w:val="${spec.szHalfPts}"/><w:szCs w:val="${spec.szHalfPts}"/>`);
  if (spec.underline) parts.push('<w:u w:val="single"/>');
  if (spec.shdFill) parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${spec.shdFill}"/>`);
  if (spec.vertAlign) parts.push(`<w:vertAlign w:val="${spec.vertAlign}"/>`);
  return parts.length > 0 ? `<w:rPr>${parts.join('')}</w:rPr>` : '';
}

function renderInlineRuns(
  content: any[] | undefined,
  ctx: ExportContext,
  defaultSpec: RunPropsSpec = {},
): string {
  if (!Array.isArray(content)) return '';
  return content
    .map((node) => {
      if (node.type === 'hardBreak') return '<w:r><w:br/></w:r>';
      if (node.type !== 'text' || typeof node.text !== 'string' || node.text.length === 0) return '';
      const marks: any[] = Array.isArray(node.marks) ? node.marks : [];
      const linkMark = marks.find(
        (m) => m.type === 'link' && typeof m.attrs?.href === 'string' && m.attrs.href.trim(),
      );
      const runBase: RunPropsSpec = linkMark
        ? { ...defaultSpec, color: defaultSpec.color ?? '2563EB', underline: true }
        : defaultSpec;
      const rPr = buildRunPropsXml(marks, runBase);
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

/**
 * Emits `<w:pPr>` in strict ECMA-376 CT_PPr schema order with zero duplicate tags:
 * pStyle -> numPr -> pBdr -> shd -> spacing -> ind -> jc -> outlineLvl
 */
function buildParagraphPropsXml(attrs: any, baseSpec: ParaPropsSpec = {}): string {
  const spec: ParaPropsSpec = {
    ...baseSpec,
    pBdr: baseSpec.pBdr ? { ...baseSpec.pBdr } : undefined,
    spacing: baseSpec.spacing ? { ...baseSpec.spacing } : undefined,
    ind: baseSpec.ind ? { ...baseSpec.ind } : undefined,
  };

  if (attrs?.textAlign) {
    if (attrs.textAlign === 'center' || attrs.textAlign === 'right' || attrs.textAlign === 'left') {
      spec.jc = attrs.textAlign;
    } else if (attrs.textAlign === 'justify') {
      spec.jc = 'both';
    }
  }

  if (typeof attrs?.marginTop === 'number' && Number.isFinite(attrs.marginTop)) {
    spec.spacing = { ...(spec.spacing ?? {}), before: Math.max(0, Math.round(attrs.marginTop * 15)) };
  }
  if (typeof attrs?.marginBottom === 'number' && Number.isFinite(attrs.marginBottom)) {
    spec.spacing = { ...(spec.spacing ?? {}), after: Math.max(0, Math.round(attrs.marginBottom * 15)) };
  }
  if (attrs?.lineHeight) {
    const rawLh = String(attrs.lineHeight).trim();
    if (/px$/i.test(rawLh)) {
      const px = parseFloat(rawLh);
      if (Number.isFinite(px) && px >= 10 && px <= 120) {
        spec.spacing = {
          ...(spec.spacing ?? {}),
          line: Math.round(px * 15),
          lineRule: 'exact',
        };
      }
    } else {
      const lh = parseFloat(rawLh);
      if (Number.isFinite(lh) && lh > 0.5 && lh < 5) {
        spec.spacing = {
          ...(spec.spacing ?? {}),
          line: Math.round(lh * 240),
          lineRule: 'auto',
        };
      }
    }
  }

  if (typeof attrs?.indent === 'number' && Number.isFinite(attrs.indent) && attrs.indent > 0) {
    spec.ind = { ...(spec.ind ?? {}), left: Math.round(attrs.indent * 15) };
  }
  if (
    typeof attrs?.firstLineIndent === 'number' &&
    Number.isFinite(attrs.firstLineIndent) &&
    attrs.firstLineIndent > 0
  ) {
    spec.ind = { ...(spec.ind ?? {}), firstLine: Math.round(attrs.firstLineIndent * 15) };
  }

  const bgHex = cssColorToHex6(attrs?.backgroundColor);
  if (bgHex) spec.shdFill = bgHex;

  if (attrs?.borderBottom && attrs.borderBottom !== 'none') {
    const bottomTag = cssBorderToOoxmlTag('bottom', attrs.borderBottom);
    if (bottomTag) spec.pBdr = { ...(spec.pBdr ?? {}), bottom: bottomTag };
  }
  const boxHex = cssColorToHex6(attrs?.borderColor);
  if (boxHex) {
    spec.pBdr = {
      top: `<w:top w:val="single" w:sz="8" w:space="4" w:color="${boxHex}"/>`,
      left: `<w:left w:val="single" w:sz="8" w:space="8" w:color="${boxHex}"/>`,
      bottom: `<w:bottom w:val="single" w:sz="8" w:space="4" w:color="${boxHex}"/>`,
      right: `<w:right w:val="single" w:sz="8" w:space="8" w:color="${boxHex}"/>`,
      ...(spec.pBdr ?? {}),
    };
  }

  const parts: string[] = [];
  if (spec.pStyle) parts.push(`<w:pStyle w:val="${xmlEscape(spec.pStyle)}"/>`);
  if (spec.numPr) {
    parts.push(`<w:numPr><w:ilvl w:val="${spec.numPr.ilvl}"/><w:numId w:val="${spec.numPr.numId}"/></w:numPr>`);
  }
  if (spec.pBdr) {
    const bdrInner = [spec.pBdr.top, spec.pBdr.left, spec.pBdr.bottom, spec.pBdr.right].filter(Boolean).join('');
    if (bdrInner) parts.push(`<w:pBdr>${bdrInner}</w:pBdr>`);
  }
  if (spec.shdFill) parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${spec.shdFill}"/>`);
  if (spec.spacing) {
    const spAttrs: string[] = [];
    if (spec.spacing.before !== undefined) spAttrs.push(`w:before="${spec.spacing.before}"`);
    if (spec.spacing.after !== undefined) spAttrs.push(`w:after="${spec.spacing.after}"`);
    if (spec.spacing.line !== undefined) {
      spAttrs.push(`w:line="${spec.spacing.line}" w:lineRule="${spec.spacing.lineRule ?? 'auto'}"`);
    }
    if (spAttrs.length > 0) parts.push(`<w:spacing ${spAttrs.join(' ')}/>`);
  }
  if (spec.ind) {
    const indAttrs: string[] = [];
    if (spec.ind.left !== undefined) indAttrs.push(`w:left="${spec.ind.left}"`);
    if (spec.ind.hanging !== undefined) indAttrs.push(`w:hanging="${spec.ind.hanging}"`);
    else if (spec.ind.firstLine !== undefined) indAttrs.push(`w:firstLine="${spec.ind.firstLine}"`);
    if (indAttrs.length > 0) parts.push(`<w:ind ${indAttrs.join(' ')}/>`);
  }
  if (spec.jc) parts.push(`<w:jc w:val="${spec.jc}"/>`);
  if (spec.outlineLvl !== undefined) parts.push(`<w:outlineLvl w:val="${spec.outlineLvl}"/>`);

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
  const maxWidthPx = Math.max(360, Math.round(ctx.usableWidthDxa / 15) - 20);
  const natW = media.naturalWidth;
  const natH = media.naturalHeight;
  const naturalAspect = natW && natH && natW > 0 && natH > 0 ? natH / natW : 0.62;

  let pxW: number;
  let pxH: number;
  if (Number.isFinite(rawW) && rawW > 0) {
    pxW = Math.min(rawW, maxWidthPx);
    if (Number.isFinite(rawH) && rawH > 0) {
      pxH = rawH * (pxW / rawW);
    } else {
      pxH = pxW * naturalAspect;
    }
  } else if (natW && natH && natW > 0 && natH > 0) {
    pxW = Math.min(natW, maxWidthPx);
    pxH = natH * (pxW / natW);
  } else {
    pxW = Math.min(440, maxWidthPx);
    pxH = pxW * naturalAspect;
  }

  pxW = Math.max(24, Math.round(pxW));
  pxH = Math.max(24, Math.round(pxH));
  const cx = pxW * 9525;
  const cy = pxH * 9525;

  return `<w:p>${jc ? `<w:pPr>${jc}</w:pPr>` : ''}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${media.docPrId}" name="${alt}" descr="${alt}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${media.docPrId}" name="${xmlEscape(media.fileName)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${media.rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}

function orderedListNumId(listStyleType: unknown): number {
  const s = typeof listStyleType === 'string' ? listStyleType.toLowerCase() : '';
  if (s === 'lower-alpha' || s === 'lower-latin') return 3;
  if (s === 'upper-alpha' || s === 'upper-latin') return 4;
  if (s === 'lower-roman') return 5;
  if (s === 'upper-roman') return 6;
  return 2;
}

function renderListBlocks(
  listNode: any,
  listKind: 'bullet' | 'ordered' | 'task',
  depth: number,
  ctx: ExportContext,
): string {
  const clampedDepth = Math.max(0, Math.min(8, depth));
  const out: string[] = [];
  const numId = listKind === 'ordered' ? orderedListNumId(listNode.attrs?.listStyleType) : 1;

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
            const pPr = buildParagraphPropsXml(child.attrs, {
              ind: { left: leftDxa, hanging: 240 },
            });
            const prefix = `<w:r><w:t xml:space="preserve">${isChecked ? '☑ ' : '☐ '}</w:t></w:r>`;
            out.push(`<w:p>${pPr}${prefix}${renderInlineRuns(child.content, ctx)}</w:p>`);
          } else {
            const pPr = buildParagraphPropsXml(child.attrs, {
              numPr: { ilvl: clampedDepth, numId },
            });
            out.push(`<w:p>${pPr}${renderInlineRuns(child.content, ctx)}</w:p>`);
          }
        } else {
          const leftDxa = 360 * (clampedDepth + 1);
          const pPr = buildParagraphPropsXml(child.attrs, { ind: { left: leftDxa } });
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

const CALLOUT_STYLES: Record<string, { fill: string; border: string; label: string; color: string }> = {
  info: { fill: 'EFF6FF', border: '2563EB', label: '提示', color: '1E3A8A' },
  warning: { fill: 'FFFBEB', border: 'D97706', label: '注意', color: '78350F' },
  success: { fill: 'ECFDF5', border: '059669', label: '建议', color: '065F46' },
  danger: { fill: 'FEF2F2', border: 'DC2626', label: '重要', color: '991B1B' },
};

function renderCalloutBlock(node: any, ctx: ExportContext): string {
  const tone = typeof node.attrs?.tone === 'string' && node.attrs.tone in CALLOUT_STYLES ? node.attrs.tone : 'info';
  const style = CALLOUT_STYLES[tone];
  const inner = (node.content || []).map((b: any) => renderBlock(b, ctx)).join('') || '<w:p/>';
  const tblW = ctx.usableWidthDxa;
  return `<w:tbl><w:tblPr><w:tblW w:w="${tblW}" w:type="dxa"/><w:tblCellMar><w:top w:w="120" w:type="dxa"/><w:left w:w="180" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tblCellMar><w:tblBorders><w:top w:val="single" w:sz="4" w:color="${style.border}"/><w:right w:val="single" w:sz="4" w:color="${style.border}"/><w:bottom w:val="single" w:sz="4" w:color="${style.border}"/><w:left w:val="single" w:sz="24" w:color="${style.border}"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="${tblW}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${tblW}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${style.fill}"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>`;
}

/**
 * Renders a TipTap table with true 2D occupancy tracking, normalized `tblGrid` widths,
 * explicit `<w:tcW>` on every cell, per-cell `<w:tcBorders>` (including `val="none"`),
 * and proper `<w:vMerge w:val="restart"/>` / `<w:vMerge/>` continuation cells.
 */
function renderTableBlock(tableNode: any, ctx: ExportContext): string {
  const rows: any[] = Array.isArray(tableNode.content) ? tableNode.content : [];
  if (rows.length === 0) return '';

  interface ActiveSpan {
    remainingRows: number;
    colspan: number;
    bgHex: string | null;
    tcBordersXml: string;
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
        if (cwArr?.[k] && Number.isFinite(cwArr[k]) && cwArr[k] > 0) {
          colWidthsPx[col + k] = cwArr[k];
        }
      }
      if (rowspan > 1) {
        spanGrid.set(col, { remainingRows: rowspan, colspan, bgHex: null, tcBordersXml: '' });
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
  const totalTblDxa = ctx.usableWidthDxa;
  const defaultColDxa = Math.floor(totalTblDxa / maxCols);
  const rawColDxa = Array.from({ length: maxCols }, (_, i) =>
    colWidthsPx[i] ? Math.max(480, Math.round(colWidthsPx[i] * 15)) : defaultColDxa,
  );
  const rawSum = rawColDxa.reduce((acc, w) => acc + w, 0) || totalTblDxa;
  const normalizedColDxa = rawColDxa.map((w) => Math.max(400, Math.round((w / rawSum) * totalTblDxa)));
  const gridColsXml = normalizedColDxa.map((dxa) => `<w:gridCol w:w="${dxa}"/>`).join('');

  const spanWidthDxa = (startCol: number, span: number): number => {
    let total = 0;
    for (let k = 0; k < span; k++) {
      total += normalizedColDxa[startCol + k] ?? defaultColDxa;
    }
    return Math.max(400, total);
  };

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
        const wDxa = spanWidthDxa(col, sp.colspan);
        const gs = sp.colspan > 1 ? `<w:gridSpan w:val="${sp.colspan}"/>` : '';
        const shd = sp.bgHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${sp.bgHex}"/>` : '';
        trParts.push(
          `<w:tc><w:tcPr><w:tcW w:w="${wDxa}" w:type="dxa"/>${gs}<w:vMerge/>${sp.tcBordersXml}${shd}</w:tcPr><w:p/></w:tc>`,
        );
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
      const cellWidth = spanWidthDxa(col, colspan);

      const bdrTags = [
        cssBorderToOoxmlTag('top', cell.attrs?.borderTop),
        cssBorderToOoxmlTag('left', cell.attrs?.borderLeft),
        cssBorderToOoxmlTag('bottom', cell.attrs?.borderBottom),
        cssBorderToOoxmlTag('right', cell.attrs?.borderRight),
      ].filter(Boolean);
      const tcBordersXml = bdrTags.length > 0 ? `<w:tcBorders>${bdrTags.join('')}</w:tcBorders>` : '';

      const vAlignRaw = String(cell.attrs?.verticalAlign || 'center').toLowerCase();
      const vAlignVal = vAlignRaw === 'top' ? 'top' : vAlignRaw === 'bottom' ? 'bottom' : 'center';

      const tcPrParts: string[] = [`<w:tcW w:w="${cellWidth}" w:type="dxa"/>`];
      if (colspan > 1) tcPrParts.push(`<w:gridSpan w:val="${colspan}"/>`);
      if (rowspan > 1) {
        tcPrParts.push('<w:vMerge w:val="restart"/>');
        activeSpans.set(col, { remainingRows: rowspan - 1, colspan, bgHex, tcBordersXml });
      }
      if (tcBordersXml) tcPrParts.push(tcBordersXml);
      if (bgHex) tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
      tcPrParts.push(`<w:vAlign w:val="${vAlignVal}"/>`);

      const innerXml = (cell.content || []).map((b: any) => renderBlock(b, ctx)).join('') || '<w:p/>';
      trParts.push(`<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr>${innerXml}</w:tc>`);
      col += colspan;
    }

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

  return `<w:tbl><w:tblPr><w:tblW w:w="${totalTblDxa}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar><w:tblBorders><w:top w:val="single" w:sz="4" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr><w:tblGrid>${gridColsXml}</w:tblGrid>${rowsXml.join('')}</w:tbl>`;
}

function renderBlock(node: any, ctx: ExportContext): string {
  if (!node) return '';
  if (node.type === 'paragraph') {
    const pPr = buildParagraphPropsXml(node.attrs);
    return `<w:p>${pPr}${renderInlineRuns(node.content, ctx)}</w:p>`;
  }
  if (node.type === 'heading') {
    const lvl = Math.max(1, Math.min(6, Number(node.attrs?.level ?? 1)));
    const sz = lvl === 1 ? 40 : lvl === 2 ? 32 : lvl === 3 ? 26 : lvl === 4 ? 24 : 22;
    const pPr = buildParagraphPropsXml(node.attrs, {
      pStyle: `Heading${lvl}`,
      spacing: { before: 220, after: 100 },
      outlineLvl: lvl - 1,
    });
    const runs = renderInlineRuns(node.content, ctx, { bold: true, szHalfPts: sz });
    return `<w:p>${pPr}${runs}</w:p>`;
  }
  if (node.type === 'docImage') {
    return renderImageBlock(node, ctx);
  }
  if (node.type === 'callout') {
    return renderCalloutBlock(node, ctx);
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
          const pPr = buildParagraphPropsXml(inner.attrs, {
            pBdr: { left: '<w:left w:val="single" w:sz="18" w:space="8" w:color="94A3B8"/>' },
            ind: { left: 480 },
          });
          return `<w:p>${pPr}${renderInlineRuns(inner.content, ctx, { color: '475569' })}</w:p>`;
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
  <w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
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

  const buildOrderedAbstract = (abstractId: number, primaryFmt: string) => {
    const lvls = Array.from({ length: 9 }, (_, lvl) => {
      const fmt =
        lvl === 0 ? primaryFmt : lvl % 3 === 0 ? 'decimal' : lvl % 3 === 1 ? 'lowerLetter' : 'lowerRoman';
      return `<w:lvl w:ilvl="${lvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${lvl + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${360 * (lvl + 1)}" w:hanging="240"/></w:pPr></w:lvl>`;
    }).join('');
    return `<w:abstractNum w:abstractNumId="${abstractId}">${lvls}</w:abstractNum>`;
  };

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">${bulletLevels}</w:abstractNum>
  ${buildOrderedAbstract(1, 'decimal')}
  ${buildOrderedAbstract(2, 'lowerLetter')}
  ${buildOrderedAbstract(3, 'upperLetter')}
  ${buildOrderedAbstract(4, 'lowerRoman')}
  ${buildOrderedAbstract(5, 'upperRoman')}
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
  <w:num w:numId="4"><w:abstractNumId w:val="3"/></w:num>
  <w:num w:numId="5"><w:abstractNumId w:val="4"/></w:num>
  <w:num w:numId="6"><w:abstractNumId w:val="5"/></w:num>
</w:numbering>`;
}

export async function exportTipTapJsonToDocxBlob(
  docJson: any,
  options?: DocxExportOptions,
): Promise<Blob> {
  const { default: JSZip } = await import('jszip');
  const ps = options?.pageSetup;
  const pgW = ps?.pageWidthPx ? Math.max(7200, Math.round(ps.pageWidthPx * 15)) : 11906;
  const pgH = ps?.pageHeightPx ? Math.max(7200, Math.round(ps.pageHeightPx * 15)) : 16838;
  const marTop = ps?.marginTopPx !== undefined ? Math.max(360, Math.round(ps.marginTopPx * 15)) : 1440;
  const marRight = ps?.marginRightPx !== undefined ? Math.max(360, Math.round(ps.marginRightPx * 15)) : 1440;
  const marBottom = ps?.marginBottomPx !== undefined ? Math.max(360, Math.round(ps.marginBottomPx * 15)) : 1440;
  const marLeft = ps?.marginLeftPx !== undefined ? Math.max(360, Math.round(ps.marginLeftPx * 15)) : 1440;
  const usableWidthDxa = Math.max(4800, pgW - marLeft - marRight);

  const ctx: ExportContext = {
    nextRId: 3, // rId1 = styles.xml, rId2 = numbering.xml
    nextDocPrId: 1,
    media: [],
    hyperlinks: [],
    mediaBySrc: new Map(),
    usableWidthDxa,
  };

  await preloadAllImages(docJson, ctx);

  const headerText = ps?.headerText?.trim() || '';
  const footerText = ps?.footerText?.trim() || '';
  const headerRId = headerText ? `rId${ctx.nextRId++}` : null;
  const footerRId = footerText ? `rId${ctx.nextRId++}` : null;

  const bodyXml = (docJson?.content || []).map((n: any) => renderBlock(n, ctx)).join('');
  const sectRefs = [
    headerRId ? `<w:headerReference w:type="default" r:id="${headerRId}"/>` : '',
    footerRId ? `<w:footerReference w:type="default" r:id="${footerRId}"/>` : '',
  ].join('');
  const orientAttr = ps?.orientation === 'landscape' ? ' w:orient="landscape"' : '';

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
  <w:body>
    ${bodyXml || '<w:p/>'}
    <w:sectPr>${sectRefs}<w:pgSz w:w="${pgW}" w:h="${pgH}"${orientAttr}/><w:pgMar w:top="${marTop}" w:right="${marRight}" w:bottom="${marBottom}" w:left="${marLeft}" w:header="720" w:footer="720"/></w:sectPr>
  </w:body>
</w:document>`;

  const docRels: string[] = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
  ];
  if (headerRId) {
    docRels.push(
      `<Relationship Id="${headerRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`,
    );
  }
  if (footerRId) {
    docRels.push(
      `<Relationship Id="${footerRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>`,
    );
  }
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

  const extraOverrides: string[] = [];
  if (headerRId) {
    extraOverrides.push(
      '  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    );
  }
  if (footerRId) {
    extraOverrides.push(
      '  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
    );
  }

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
${extraOverrides.join('\n')}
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
  if (headerRId) {
    zip.file(
      'word/header1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${xmlEscape(headerText)}</w:t></w:r></w:p>
</w:hdr>`,
    );
  }
  if (footerRId) {
    zip.file(
      'word/footer1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${xmlEscape(footerText)}</w:t></w:r></w:p>
</w:ftr>`,
    );
  }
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
